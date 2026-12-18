@echo off
setlocal
cd /d "%~dp0"
set PYTHONUTF8=1
echo Setting up Exhibit PDF Converter...

if not exist ".venv\Scripts\python.exe" (
    call :make_venv
    if errorlevel 1 (
        call :install Python.Python.3.11
        if errorlevel 1 goto failed
        call :make_venv
        if errorlevel 1 goto failed
    )
)
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r requirements.txt
if errorlevel 1 goto failed
".venv\Scripts\python.exe" -c "import olefile, xlsxwriter"
if errorlevel 1 goto failed
".venv\Scripts\python.exe" -c "from exhibit_builder.office import _find_soffice; assert _find_soffice().with_name('python.exe').is_file()"
if errorlevel 1 (
    call :install TheDocumentFoundation.LibreOffice
    if errorlevel 1 goto failed
    ".venv\Scripts\python.exe" -c "from exhibit_builder.office import _find_soffice; assert _find_soffice().with_name('python.exe').is_file()"
    if errorlevel 1 goto failed
)
".venv\Scripts\python.exe" -m exhibit_builder --check-edge
if errorlevel 1 (
    call :install Microsoft.Edge
    if errorlevel 1 goto failed
    ".venv\Scripts\python.exe" -m exhibit_builder --check-edge
    if errorlevel 1 goto failed
)
echo Setup is complete. Double-click Start Converter.bat to open the app.
pause
exit /b 0

:make_venv
py -3.11 -m venv .venv
if not errorlevel 1 exit /b 0
if not exist "%LOCALAPPDATA%\Programs\Python\Python311\python.exe" exit /b 1
"%LOCALAPPDATA%\Programs\Python\Python311\python.exe" -m venv .venv
exit /b %errorlevel%

:install
where winget >nul 2>nul
if errorlevel 1 (
    echo Windows Package Manager was not found. Install %~1, then run Setup.bat again.
    exit /b 1
)
winget install --id "%~1" --exact --source winget --accept-package-agreements --accept-source-agreements
exit /b %errorlevel%

:failed
echo Setup did not finish. Keep this window open to review the error above.
pause
exit /b 1
