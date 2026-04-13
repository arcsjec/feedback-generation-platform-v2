@echo off
setlocal enabledelayedexpansion
title Feedback Report Generator - Setup

echo ===================================
echo FEEDBACK REPORT GENERATOR SETUP
echo ===================================
echo.

REM Try multiple Python locations
set "PYTHON_CMD="
set "PYTHON_FOUND=0"

echo [INFO] Searching for Python installation...

REM Try standard 'python' command
where python >nul 2>nul
if not errorlevel 1 (
    for /f "tokens=*" %%i in ('python --version 2^>^&1') do (
        echo [OK] Found: %%i
        set "PYTHON_CMD=python"
        set "PYTHON_FOUND=1"
    )
)

REM Try 'py' launcher (Windows Python Launcher)
if !PYTHON_FOUND! EQU 0 (
    where py >nul 2>nul
    if not errorlevel 1 (
        for /f "tokens=*" %%i in ('py --version 2^>^&1') do (
            echo [OK] Found: %%i via py launcher
            set "PYTHON_CMD=py"
            set "PYTHON_FOUND=1"
        )
    )
)

REM Try common installation paths
if !PYTHON_FOUND! EQU 0 (
    for %%p in (
        "C:\Python312\python.exe"
        "C:\Python311\python.exe"
        "C:\Python310\python.exe"
        "C:\Python39\python.exe"
        "C:\Python38\python.exe"
        "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
        "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
        "%LOCALAPPDATA%\Programs\Python\Python310\python.exe"
        "%LOCALAPPDATA%\Programs\Python\Python39\python.exe"
        "%USERPROFILE%\AppData\Local\Programs\Python\Python312\python.exe"
        "%USERPROFILE%\AppData\Local\Programs\Python\Python311\python.exe"
        "%USERPROFILE%\AppData\Local\Programs\Python\Python310\python.exe"
    ) do (
        if exist %%p (
            for /f "tokens=*" %%i in ('%%p --version 2^>^&1') do (
                echo [OK] Found: %%i at %%p
                set "PYTHON_CMD=%%p"
                set "PYTHON_FOUND=1"
                goto :python_found
            )
        )
    )
)

:python_found
if !PYTHON_FOUND! EQU 0 (
    echo.
    echo [ERROR] Python is not installed or not found!
    echo.
    echo Please install Python 3.8 or higher from:
    echo https://www.python.org/downloads/
    echo.
    echo IMPORTANT: During installation, check the box:
    echo [X] Add Python to PATH
    echo.
    echo After installation, run this setup again.
    echo.
    pause
    exit /b 1
)

echo.
echo -----------------------------------
echo Checking for pip...
echo -----------------------------------
%PYTHON_CMD% -m pip --version >nul 2>nul
if errorlevel 1 (
    echo [WARNING] pip is not installed. Attempting to install pip...
    %PYTHON_CMD% -m ensurepip --default-pip >nul 2>nul
    if errorlevel 1 (
        echo [INFO] ensurepip failed. Downloading get-pip.py...
        echo [INFO] Checking internet connection...
        ping -n 1 8.8.8.8 >nul 2>nul
        if errorlevel 1 (
            echo [ERROR] No internet connection detected.
            echo Please connect to internet and run setup again.
            pause
            exit /b 1
        )
        
        powershell -NoProfile -ExecutionPolicy Bypass -Command "try { Invoke-WebRequest -Uri 'https://bootstrap.pypa.io/get-pip.py' -OutFile 'get-pip.py' -UseBasicParsing; exit 0 } catch { exit 1 }"
        if errorlevel 1 (
            echo [ERROR] Failed to download get-pip.py.
            echo Please check internet connection or install pip manually.
            pause
            exit /b 1
        )
        
        if exist get-pip.py (
            %PYTHON_CMD% get-pip.py
            if errorlevel 1 (
                echo [ERROR] Failed to install pip. Please install manually.
                if exist get-pip.py del get-pip.py
                pause
                exit /b 1
            ) else (
                del get-pip.py
                echo [OK] pip installed successfully via get-pip.py.
            )
        )
    ) else (
        echo [OK] pip installed via ensurepip.
    )
) else (
    for /f "tokens=*" %%i in ('%PYTHON_CMD% -m pip --version 2^>^&1') do echo [OK] %%i
)

echo.
echo -----------------------------------
echo Installing required Python packages...
echo -----------------------------------
echo [INFO] Upgrading pip to latest version...
%PYTHON_CMD% -m pip install --upgrade pip --quiet
if errorlevel 1 (
    echo [WARNING] Failed to upgrade pip, continuing with current version...
) else (
    echo [OK] pip upgraded successfully.
)

echo.
echo [INFO] Installing python-docx...
%PYTHON_CMD% -m pip install python-docx --quiet
if errorlevel 1 (
    echo [ERROR] Failed to install python-docx.
    pause
    exit /b 1
) else (
    echo [OK] python-docx installed.
)

echo [INFO] Installing pandas...
%PYTHON_CMD% -m pip install pandas --quiet
if errorlevel 1 (
    echo [ERROR] Failed to install pandas.
    pause
    exit /b 1
) else (
    echo [OK] pandas installed.
)

echo [INFO] Installing openpyxl...
%PYTHON_CMD% -m pip install openpyxl --quiet
if errorlevel 1 (
    echo [ERROR] Failed to install openpyxl.
    pause
    exit /b 1
) else (
    echo [OK] openpyxl installed.
)

echo [INFO] Installing pyinstaller...
%PYTHON_CMD% -m pip install pyinstaller --quiet
if errorlevel 1 (
    echo [ERROR] Failed to install pyinstaller. Cannot build EXE.
    pause
    exit /b 1
) else (
    echo [OK] pyinstaller installed.
)

echo.
echo [OK] All required packages installed successfully!

echo.
echo -----------------------------------
echo Verifying required files...
echo -----------------------------------
if not exist "Feedback.py" (
    echo [ERROR] Feedback.py not found in current directory!
    echo Please ensure you are running this from the correct folder.
    pause
    exit /b 1
)
echo [OK] Feedback.py found.

if not exist "icon.ico" (
    echo [WARNING] icon.ico not found. EXE will use default icon.
    set "ICON_PARAM="
) else (
    echo [OK] icon.ico found.
    set "ICON_PARAM=--icon=icon.ico"
)

if not exist "SJEC Word File.docx" (
    echo [WARNING] SJEC Word File.docx not found!
    echo This file is REQUIRED for the application to work.
    echo Please add it to this folder before using the application.
) else (
    echo [OK] SJEC Word File.docx found.
)

echo.
echo -----------------------------------
echo Cleaning previous build files...
echo -----------------------------------
if exist dist (
    echo [INFO] Removing old dist folder...
    rmdir /s /q dist
)
if exist build (
    echo [INFO] Removing old build folder...
    rmdir /s /q build
)
if exist Feedback.spec (
    echo [INFO] Removing old spec file...
    del Feedback.spec
)
echo [OK] Cleanup complete.

echo.
echo -----------------------------------
echo Building EXE with PyInstaller...
echo -----------------------------------
echo [INFO] This may take a few minutes...
echo.

if defined ICON_PARAM (
    %PYTHON_CMD% -m PyInstaller --onefile --windowed %ICON_PARAM% --add-data "SJEC Word File.docx;." --add-data "icon.ico;." --name "Feedback" Feedback.py
) else (
    %PYTHON_CMD% -m PyInstaller --onefile --windowed --add-data "SJEC Word File.docx;." --name "Feedback" Feedback.py
)

if errorlevel 1 (
    echo.
    echo [ERROR] PyInstaller build failed. Please check errors above.
    pause
    exit /b 1
)

if not exist "dist\Feedback.exe" (
    echo [ERROR] Feedback.exe was not created. Build failed.
    pause
    exit /b 1
)
echo.
echo [OK] Feedback.exe created successfully!

echo.
echo -----------------------------------
echo Creating Desktop Shortcut...
echo -----------------------------------

REM Detect actual Desktop location (could be OneDrive\Desktop)
set "DESKTOP=%USERPROFILE%\Desktop"
for /f "tokens=3*" %%a in ('reg query "HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders" /v Desktop 2^>nul') do (
    set "DESKTOP=%%b"
)
REM Expand any environment variables in the path
call set "DESKTOP=%DESKTOP%"

REM Get absolute path to dist folder
set "INSTALL_DIR=%~dp0dist"
cd /d "%~dp0"
for %%F in ("%INSTALL_DIR%") do set "INSTALL_DIR_ABS=%%~fF"

set "SHORTCUT=%DESKTOP%\Feedback Report Generator.lnk"
echo [INFO] Desktop location: %DESKTOP%
echo [INFO] Target EXE: %INSTALL_DIR_ABS%\Feedback.exe

if not exist "%INSTALL_DIR_ABS%\Feedback.exe" (
    echo [ERROR] Feedback.exe not found in dist folder!
    pause
    exit /b 1
)

REM Create VBS script to create shortcut with absolute paths
echo Set oWS = WScript.CreateObject("WScript.Shell") > CreateShortcut.vbs
echo sLinkFile = "%SHORTCUT%" >> CreateShortcut.vbs
echo Set oLink = oWS.CreateShortcut(sLinkFile) >> CreateShortcut.vbs
echo oLink.TargetPath = "%INSTALL_DIR_ABS%\Feedback.exe" >> CreateShortcut.vbs
echo oLink.WorkingDirectory = "%INSTALL_DIR_ABS%" >> CreateShortcut.vbs
echo oLink.Description = "Feedback Report Generator" >> CreateShortcut.vbs
if exist "icon.ico" (
    set "ICON_PATH=%~dp0icon.ico"
    for %%F in ("!ICON_PATH!") do set "ICON_PATH_ABS=%%~fF"
    echo oLink.IconLocation = "!ICON_PATH_ABS!" >> CreateShortcut.vbs
)
echo oLink.Save >> CreateShortcut.vbs

cscript //nologo CreateShortcut.vbs
if errorlevel 1 (
    echo [WARNING] Failed to create desktop shortcut automatically.
    echo You can manually create a shortcut from: %INSTALL_DIR_ABS%\Feedback.exe
) else (
    echo [OK] Desktop shortcut created successfully at: %SHORTCUT%
)
del CreateShortcut.vbs 2>nul

echo.
echo ===================================
echo SETUP COMPLETE!
echo ===================================
echo.
echo Application Location:
echo   %INSTALL_DIR_ABS%\Feedback.exe
echo.
echo Desktop Shortcut:
echo   %SHORTCUT%
echo.
echo You can now:
echo   1. Double-click the desktop shortcut to run the application
echo   2. Or run directly from: %INSTALL_DIR_ABS%\Feedback.exe
echo.
echo NOTE: All required files (template, icon) are bundled inside the EXE!
echo ===================================
echo.
pause
