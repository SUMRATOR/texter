@echo off
setlocal
cd /d "%~dp0"

py -3 -m venv .venv
if errorlevel 1 goto :error
.venv\Scripts\python -m pip install --upgrade pip
if errorlevel 1 goto :error
.venv\Scripts\python -m pip install -r requirements-build.txt
if errorlevel 1 goto :error
.venv\Scripts\python -m nuitka --standalone --windows-console-mode=disable --enable-plugin=tk-inter --include-package-data=docx --msvc=latest --output-dir=dist --output-filename=TexterFormatter.exe app.py
if errorlevel 1 goto :error
powershell -NoProfile -Command "$bundle=Get-ChildItem dist -Directory -Filter '*.dist' | Select-Object -First 1; if (-not $bundle) { exit 1 }; Rename-Item -Path $bundle.FullName -NewName TexterFormatter"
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
