@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>&1
if errorlevel 1 goto no_python

py -3.12 -c "import sys; assert sys.version_info >= (3, 10)" >nul 2>&1
if errorlevel 1 goto old_python

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build_addin.ps1"
if errorlevel 1 exit /b 1

echo Building TafqeetPro executable with PyInstaller...
py -3.12 -m PyInstaller --noconfirm --clean --windowed --onefile --name TafqeetPro --icon=TafqeetProicon.ico --add-data "TafqeetProicon.ico;." --hidden-import="reportlab" --hidden-import="docx" --hidden-import="openpyxl" --hidden-import="arabic_reshaper" --hidden-import="bidi" --hidden-import="sqlite3" app.py
if errorlevel 1 exit /b 1

echo Building Office bridge...
py -3.12 -m PyInstaller --noconfirm --clean --onefile --name TafqeetBridge --hidden-import="num2words" --hidden-import="linguistic_data" office_bridge.py
if errorlevel 1 exit /b 1

set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"
if exist "%ISCC%" goto build_installer
set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ISCC%" goto build_installer
set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if exist "%ISCC%" goto build_installer
set "ISCC=%ProgramFiles%\Inno Setup 7\ISCC.exe"
if exist "%ISCC%" goto build_installer

echo Created dist\TafqeetPro.exe.
echo Install Inno Setup 6 to also build the setup package.
exit /b 0

:build_installer
"%ISCC%" installer.iss
if errorlevel 1 exit /b 1
echo Created dist\installer\TafqeetPro-Setup.exe
exit /b 0

:no_python
echo Python Launcher (py) was not found. Install Python 3.10 or newer.
exit /b 1

:old_python
echo Python 3.10 or newer is required.
exit /b 1
