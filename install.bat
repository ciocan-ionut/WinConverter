@echo off
setlocal
cd /d "%~dp0"
title WinConverter installer
echo ============================================
echo   WinConverter installer
echo ============================================
echo.

rem --- 1. Python -------------------------------------------------------------
set "PY="
python -c "import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)" >nul 2>&1 && set "PY=python"
if not defined PY (
    py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)" >nul 2>&1 && set "PY=py -3"
)
if not defined PY (
    echo Python 3.9+ was not found.
    choice /c YN /m "Install Python 3.13 now with winget"
    if errorlevel 2 goto :nopython
    winget install -e --id Python.Python.3.13 --source winget --accept-package-agreements --accept-source-agreements
    echo.
    echo Python installed. Close this window and run install.bat again.
    pause
    exit /b 0
)
echo [ok] Python found: %PY%

rem --- 2. FFmpeg (audio / video) -------------------------------------------
where ffmpeg >nul 2>&1 && goto :ffmpegok
if exist "%LOCALAPPDATA%\Microsoft\WinGet\Packages\Gyan.FFmpeg*" goto :ffmpegok
echo.
echo FFmpeg was not found. It is needed for audio and video conversions.
choice /c YN /m "Install FFmpeg now with winget"
if errorlevel 2 (
    echo Skipping FFmpeg - audio/video conversions will not be added.
) else (
    winget install -e --id Gyan.FFmpeg --source winget --accept-package-agreements --accept-source-agreements
)
goto :packages
:ffmpegok
echo [ok] FFmpeg found

:packages

rem --- 3. Python packages --------------------------------------------------
echo.
echo Installing Python packages (Pillow, pillow-heif, pywin32)...
%PY% -m pip install --user --quiet --disable-pip-version-check -r requirements.txt
if errorlevel 1 (
    echo Failed to install Python packages.
    pause
    exit /b 1
)

rem --- 4. Register the right-click menu ------------------------------------
%PY% install.py
echo.
pause
exit /b 0

:nopython
echo Install Python from https://www.python.org/downloads/ and run install.bat again.
pause
exit /b 1
