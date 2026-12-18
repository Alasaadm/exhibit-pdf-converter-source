param(
    [string] $SdkTools = '.setup/sdk-tools',
    [string] $UpstreamSources = '.setup/package-sources',
    [string] $Identity = 'installer/msix/identity.json',
    [switch] $UseStaged
)

# Builds the Microsoft Store package from the Full (offline) edition. The package is
# unsigned: the Store signs it after certification. identity.json must hold the values
# from Partner Center > Product identity before you upload.

$ErrorActionPreference = 'Stop'
Set-Location (Split-Path -Parent $PSScriptRoot)
$root = (Get-Location).Path
$python = (Resolve-Path '.venv/Scripts/python.exe').Path
$env:PYTHONUTF8 = '1'

$match = Select-String -LiteralPath 'installer/Setup.cs' -Pattern 'const string Version = "([0-9.]+)"'
if (-not $match) { throw 'No version was found in installer/Setup.cs.' }
$version = $match.Matches[0].Groups[1].Value
# The Store needs four parts and keeps the last one for itself.
$parts = @($version.Split('.')) + @('0', '0', '0')
$packageVersion = "$($parts[0]).$($parts[1]).$($parts[2]).0"

function Find-Tool([string] $Name) {
    $tool = Get-ChildItem -Path $SdkTools -Recurse -Filter $Name -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Directory.Name -eq 'x64' } | Select-Object -First 1
    if (-not $tool) {
        throw "$Name was not found under $SdkTools. Unpack the Microsoft.Windows.SDK.BuildTools NuGet package there."
    }
    $tool.FullName
}
$makeAppx = Find-Tool 'makeappx.exe'
$makePri = Find-Tool 'makepri.exe'

$stage = Join-Path $root ".setup/installer-build/stage-v$version"
if (-not $UseStaged) {
    & (Join-Path $PSScriptRoot 'build-windows.ps1') -StageOnly
}
if (-not (Test-Path -LiteralPath (Join-Path $stage 'App/ExhibitPDFConverter.exe'))) {
    throw "No staged application was found in $stage. Run without -UseStaged."
}

$work = Join-Path $root ".setup/installer-build/msix-v$version"
$layout = Join-Path $work 'layout'
if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
New-Item -ItemType Directory -Force $layout | Out-Null
& robocopy.exe (Join-Path $stage 'App') (Join-Path $layout 'App') '/E' '/MT:8' '/NFL' '/NDL' '/NJH' '/NJS' '/NP'
if ($LASTEXITCODE -ge 8) { throw "Copying the application failed ($LASTEXITCODE)." }
& $python installer/msix/add-python-dlls.py (Join-Path $layout 'App/LibreOffice')
if ($LASTEXITCODE -ne 0) { throw 'LibreOffice could not be prepared for the package.' }
Copy-Item -LiteralPath 'installer/msix/Read me first.txt' -Destination $layout
& $python installer/package-materials.py (Join-Path $layout 'Source and licenses') (Resolve-Path $UpstreamSources).Path $root
if ($LASTEXITCODE -ne 0) { throw 'The source and third-party materials could not be staged.' }
& $python installer/msix/make-logos.py (Join-Path $layout 'Assets')
if ($LASTEXITCODE -ne 0) { throw 'The package logos could not be written.' }

$values = Get-Content -LiteralPath $Identity -Raw -Encoding UTF8 | ConvertFrom-Json
$manifest = Get-Content -LiteralPath 'installer/msix/AppxManifest.xml' -Raw -Encoding UTF8
foreach ($name in 'DisplayName', 'IdentityName', 'Publisher', 'PublisherDisplayName') {
    if (-not $values.$name) { throw "$Identity has no value for $name." }
    $manifest = $manifest.Replace("{$name}", [System.Security.SecurityElement]::Escape($values.$name))
}
$manifest = $manifest.Replace('{Version}', $packageVersion)
$manifestPath = Join-Path $layout 'AppxManifest.xml'
[System.IO.File]::WriteAllText($manifestPath, $manifest, (New-Object System.Text.UTF8Encoding $false))

# Index the logo sizes, looking only at the Assets folder.
$priRoot = Join-Path $work 'pri'
New-Item -ItemType Directory -Force $priRoot | Out-Null
Copy-Item -LiteralPath (Join-Path $layout 'Assets') -Destination $priRoot -Recurse
$priConfig = Join-Path $work 'priconfig.xml'
& $makePri createconfig /cf $priConfig /dq en-US /o
if ($LASTEXITCODE -ne 0) { throw 'makepri could not write its settings.' }
& $makePri new /pr $priRoot /cf $priConfig /mn $manifestPath /of (Join-Path $layout 'resources.pri') /o
if ($LASTEXITCODE -ne 0) { throw 'makepri could not index the logos.' }

$release = Join-Path $root "release/v$version"
New-Item -ItemType Directory -Force $release | Out-Null
$package = Join-Path $release "Exhibit-PDF-Converter-$packageVersion.msix"
& $makeAppx pack /d $layout /p $package /o
if ($LASTEXITCODE -ne 0) { throw 'makeappx could not build the package.' }
if ($values.Publisher -eq 'CN=LocalTest') {
    Write-Warning 'This package has test identity values. Put the Partner Center values in identity.json before uploading.'
}
Get-Item -LiteralPath $package | Select-Object FullName, Length
