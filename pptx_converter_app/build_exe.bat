@echo off
setlocal
cd /d "%~dp0"

set "PY_CMD=python"
if exist ".venv\Scripts\python.exe" set "PY_CMD=.venv\Scripts\python.exe"

echo Checking PyInstaller...
%PY_CMD% -m PyInstaller --version >nul 2>&1
if %errorlevel% neq 0 (
    echo Installing PyInstaller...
    %PY_CMD% -m pip install pyinstaller
    if %errorlevel% neq 0 (
        echo [Error] Could not install PyInstaller.
        pause
        exit /b 1
    )
)

echo Building standalone Windows executable...
%PY_CMD% -m PyInstaller ^
    --noconfirm ^
    --clean ^
    --onefile ^
    --windowed ^
    --name "PPTX-Editable-Converter" ^
    --icon="assets\app.ico" ^
    --add-data "core;core" ^
    --add-data "assets;assets" ^
    --collect-submodules core ^
    --version-file="version_info.txt" ^
    app.py

if %errorlevel%==0 (
    echo.
    echo Build succeeded! Executable is at:
    echo   %~dp0dist\PPTX-Editable-Converter.exe
) else (
    echo.
    echo [Error] PyInstaller build failed.
)
pause
