param(
    [string] $Source = '.',
    [string] $Office = '.setup/LibreOffice',
    [string] $Browser = '.setup/package-browser/chromium_headless_shell-1259/chrome-headless-shell-win64',
    [string] $UpstreamSources = '.setup/package-sources',
    [switch] $StageOnly,
    [switch] $UseStaged,
    [switch] $Replace,
    [switch] $Lite
)

# -Source is the application folder to package: the project folder itself (the default)
# or a saved copy such as versions/v1.4. The version comes from that folder's
# installer/Setup.cs. The build tools, .venv and .setup payloads stay in the project folder.
# -Lite builds the small installer: the app only, which uses the Microsoft Edge and
# LibreOffice already on the computer. Without it the full offline installer bundles both.

$ErrorActionPreference = 'Stop'
Set-Location (Split-Path -Parent $PSScriptRoot)
$exhibitRoot = (Get-Location).Path
$exhibitSource = (Resolve-Path $Source).Path
$exhibitSetupSource = Join-Path $exhibitSource 'installer/Setup.cs'
$exhibitVersionMatch = Select-String -LiteralPath $exhibitSetupSource -Pattern 'const string Version = "([0-9.]+)"'
if (-not $exhibitVersionMatch) { throw "No version was found in $exhibitSetupSource." }
$exhibitVersion = $exhibitVersionMatch.Matches[0].Groups[1].Value
$exhibitReadMe = Join-Path $exhibitSource 'installer/Read me first.txt'
if ((Get-Content -LiteralPath $exhibitReadMe -TotalCount 1) -ne "EXHIBIT PDF CONVERTER $exhibitVersion") {
    throw "The first line of $exhibitReadMe must name version $exhibitVersion."
}
$exhibitEdition = if ($Lite) { 'Lite' } else { 'Full' }
$exhibitSuffix = if ($Lite) { '-lite' } else { '' }
$exhibitStage = Join-Path $exhibitRoot ".setup/installer-build/stage-v$exhibitVersion$exhibitSuffix"
$exhibitWork = Join-Path $exhibitRoot ".setup/installer-build/v$exhibitVersion$exhibitSuffix"
$exhibitRelease = Join-Path $exhibitRoot "release/v$exhibitVersion"
$exhibitInstaller = Join-Path $exhibitRelease "Exhibit-PDF-Converter-Setup-$exhibitEdition.exe"
$exhibitPython = (Resolve-Path '.venv/Scripts/python.exe').Path
$exhibitOffice = (Resolve-Path $Office).Path
$exhibitBrowser = (Resolve-Path $Browser).Path
$exhibitSources = (Resolve-Path $UpstreamSources).Path
$env:PYTHONUTF8 = '1'
Write-Host "Building the $exhibitEdition installer for version $exhibitVersion from $exhibitSource"

if ((Test-Path -LiteralPath $exhibitInstaller) -and -not $Replace -and -not $StageOnly) {
    throw "$exhibitInstaller already exists. Use -Replace to rebuild it."
}

function Copy-Payload([string] $Source, [string] $Target, [string[]] $Extra = @()) {
    & robocopy.exe $Source $Target '/E' '/MT:8' '/NFL' '/NDL' '/NJH' '/NJS' '/NP' @Extra
    if ($LASTEXITCODE -ge 8) { throw "Copying the installer payload failed: $Source ($LASTEXITCODE)" }
}

if (-not $Lite) {
    if (-not (Test-Path (Join-Path $exhibitOffice 'program/python.exe'))) {
        throw 'The LibreOffice payload must include its UNO Python executable.'
    }
    if (-not (Test-Path (Join-Path $exhibitBrowser 'chrome-headless-shell.exe'))) {
        throw 'The locally downloaded Chromium payload was not found.'
    }
}

New-Item -ItemType Directory -Force $exhibitWork, $exhibitRelease | Out-Null
if (-not $UseStaged) {
if (Test-Path -LiteralPath $exhibitStage) { Remove-Item -LiteralPath $exhibitStage -Recurse -Force }
New-Item -ItemType Directory -Force $exhibitStage | Out-Null
$exhibitUnoFile = Join-Path $exhibitSource 'exhibit_builder/office_uno.py'
$exhibitAssets = Join-Path $exhibitSource 'exhibit_builder/assets'
$exhibitIcon = Join-Path $exhibitAssets 'app.ico'
$exhibitFreeze = @(
    '-m', 'PyInstaller', '--noconfirm', '--clean', '--windowed', '--onedir', '--name', 'App',
    '--distpath', $exhibitStage, '--workpath', (Join-Path $exhibitWork 'pyinstaller'),
    '--specpath', $exhibitWork, '--paths', $exhibitSource, '--collect-data', 'playwright',
    '--collect-data', 'lark', '--copy-metadata', 'extract-msg',
    '--add-data', "$exhibitUnoFile;exhibit_builder", (Join-Path $exhibitSource 'launch.pyw')
)
# Versions from 2.0 have an app icon and the drag-and-drop add-on (bundled by its own PyInstaller hook).
if (Test-Path -LiteralPath $exhibitIcon) {
    $exhibitFreeze = @($exhibitFreeze[0..($exhibitFreeze.Count - 2)]) + @(
        '--icon', $exhibitIcon, '--add-data', "$exhibitAssets;exhibit_builder/assets", $exhibitFreeze[-1])
}
# Run from the source folder so its exhibit_builder package is the one that gets frozen.
Push-Location $exhibitSource
try {
    & $exhibitPython @exhibitFreeze
    if ($LASTEXITCODE -ne 0) { throw 'PyInstaller could not build the application.' }
} finally {
    Pop-Location
}

$exhibitApp = Join-Path $exhibitStage 'App'
Rename-Item -LiteralPath (Join-Path $exhibitApp 'App.exe') -NewName 'ExhibitPDFConverter.exe'
if (-not $Lite) {
    $exhibitPrivateOffice = Join-Path $exhibitApp 'LibreOffice'
    Copy-Payload $exhibitOffice $exhibitPrivateOffice @('/XF', '*.msi', '.~lock.*#')
    # The administrative image normally installs shared DLLs via Windows Installer.
    # Keep them beside the private Office executable for per-user installation.
    $exhibitPrivateProgram = Join-Path $exhibitPrivateOffice 'program'
    Get-ChildItem -LiteralPath (Join-Path $exhibitOffice 'System64') -Filter '*.dll' -File |
        Copy-Item -Destination $exhibitPrivateProgram
    Copy-Payload $exhibitBrowser (Join-Path $exhibitApp 'Chromium')
}
Copy-Item -LiteralPath $exhibitReadMe -Destination $exhibitStage
}
# The setup program reads this to word its messages for the edition being installed.
Set-Content -LiteralPath (Join-Path $exhibitStage 'Edition.txt') -Value $exhibitEdition -Encoding ascii

if (-not $StageOnly) {
    $exhibitMaterials = Join-Path $exhibitStage 'Source and licenses'
    if (Test-Path -LiteralPath $exhibitMaterials) { Remove-Item -LiteralPath $exhibitMaterials -Recurse -Force }
    & $exhibitPython installer/package-materials.py $exhibitMaterials $exhibitSources $exhibitSource
    if ($LASTEXITCODE -ne 0) { throw 'The source and third-party materials could not be staged.' }
    $exhibitCompiler = Join-Path $env:SystemRoot 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'
    $exhibitBootstrap = Join-Path $exhibitWork 'SetupBootstrap.exe'
    $exhibitManifest = Join-Path $PSScriptRoot 'setup-manifest.manifest'
    $exhibitCompileArgs = @(
        '/nologo', '/platform:x64', '/target:winexe', '/optimize+',
        '/r:System.Windows.Forms.dll', '/r:System.Drawing.dll',
        '/r:System.IO.Compression.dll', '/r:Microsoft.CSharp.dll',
        "/out:$exhibitBootstrap", "/win32manifest:$exhibitManifest",
        $exhibitSetupSource
    )
    $exhibitSetupIcon = Join-Path $exhibitSource 'exhibit_builder/assets/app.ico'
    if (Test-Path -LiteralPath $exhibitSetupIcon) {
        $exhibitCompileArgs = @("/win32icon:$exhibitSetupIcon") + $exhibitCompileArgs
    }
    & $exhibitCompiler @exhibitCompileArgs
    if ($LASTEXITCODE -ne 0) { throw 'The Windows setup program could not build.' }
    & $exhibitPython installer/pack-setup.py $exhibitBootstrap $exhibitStage $exhibitInstaller
    if ($LASTEXITCODE -ne 0) { throw 'The offline installer could not be assembled.' }
    Get-Item -LiteralPath $exhibitInstaller | Select-Object FullName, Length
}
