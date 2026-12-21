@echo off
setlocal
cd /d "%~dp0"

py -3 -m venv .venv
if errorlevel 1 goto :error
.venv\Scripts\python -m pip install --upgrade pip
if errorlevel 1 goto :error
.venv\Scripts\python -m pip install -r requirements-build.txt
if errorlevel 1 goto :error
.venv\Scripts\python -m PyInstaller --noconfirm --clean --onedir --windowed --name TexterFormatter app.py
if errorlevel 1 goto :error
.venv\Scripts\python -c "import shutil; shutil.make_archive('dist/TexterFormatter-Windows', 'zip', 'dist', 'TexterFormatter')"
if errorlevel 1 goto :error

echo.
echo Ready: dist\TexterFormatter-Windows.zip
pause
exit /b 0

:error
echo.
echo Build failed. Check that Python 3 and its Tcl/Tk component are installed.
pause
exit /b 1
