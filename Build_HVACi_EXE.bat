@echo off
setlocal
title Build HVACi Windows Application

echo ============================================
echo HVACi - Windows EXE Build
echo ============================================
echo.

REM Run this BAT from the folder containing HVACiParsing.py.
cd /d "%~dp0"

if not exist "HVACiParsing.py" (
    echo ERROR: HVACiParsing.py was not found in:
    echo %CD%
    pause
    exit /b 1
)

if not exist "requirements.txt" (
    echo ERROR: requirements.txt was not found.
    pause
    exit /b 1
)

if not exist "extraction_rules.json" (
    echo ERROR: extraction_rules.json was not found.
    pause
    exit /b 1
)

REM Create a local build environment in this build folder.
if not exist ".venv\Scripts\python.exe" (
    echo Creating build virtual environment...
    python -m venv .venv
    if errorlevel 1 goto :error
)

call ".venv\Scripts\activate.bat"
if errorlevel 1 goto :error

echo Installing Python requirements...
python -m pip install --upgrade pip
if errorlevel 1 goto :error

python -m pip install -r requirements.txt
if errorlevel 1 goto :error

echo Installing PyInstaller...
python -m pip install pyinstaller
if errorlevel 1 goto :error

echo.
echo Building HVACiParsing.exe...
pyinstaller --noconfirm --clean --onedir --console --name HVACiParsing --collect-all pymupdf --collect-all fitz HVACiParsing.py
if errorlevel 1 goto :error

echo.
echo Copying runtime configuration files...
copy /Y "extraction_rules.json" "dist\HVACiParsing\extraction_rules.json" >nul
if errorlevel 1 goto :error

if exist "config.json" (
    copy /Y "config.json" "dist\HVACiParsing\config.json" >nul
    if errorlevel 1 goto :error
) else (
    echo WARNING: config.json was not found. Add it to the application folder before client use.
)

if not exist "dist\HVACiParsing\inputall" mkdir "dist\HVACiParsing\inputall"
if not exist "dist\HVACiParsing\output" mkdir "dist\HVACiParsing\output"

if exist "Run_HVACi.bat" (
    copy /Y "Run_HVACi.bat" "dist\HVACiParsing\Run_HVACi.bat" >nul
)

echo.
echo ============================================
echo BUILD COMPLETED
echo ============================================
echo Application folder:
echo %CD%\dist\HVACiParsing
echo.
echo Copy the ENTIRE HVACiParsing folder to the shared drive.
echo Do not copy only HVACiParsing.exe.
echo Test the EXE before client handover.
echo.
pause
exit /b 0

:error
echo.
echo BUILD FAILED. Review the error messages above.
pause
exit /b 1
