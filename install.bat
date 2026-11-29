@echo off
setlocal
cd /d "%~dp0"
title WinConverter installer
echo ============================================
echo   WinConverter installer
echo ============================================
echo.

rem --- 1. Python -------------------------------------------------------------
rem Python 3.9+, but not the Microsoft Store one (it can't write the right-click menu)
set "PY="
set "PYCHECK=import sys; p=(sys.executable+sys.prefix).lower(); sys.exit(0 if sys.version_info >= (3, 9) and 'windowsapps' not in p and 'pythonsoftwarefoundation' not in p else 1)"
call :findpy
if defined PY goto :pyok

echo Python 3.9+ was not found.
echo Note: Python from the Microsoft Store can't be used, it can't add right-click menu entries.
choice /c YN /m "Install Python 3.13 now with winget"
if errorlevel 2 goto :nopython
winget install -e --id Python.Python.3.13 --source winget --accept-package-agreements --accept-source-agreements
echo.
rem this window's PATH is not refreshed yet, so look in the install folders directly
call :findpy
if defined PY goto :pyok
echo Python was installed, but this window can't see it yet. Close it and run install.bat again.
pause
exit /b 1

:pyok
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

rem --- 2b. Documents: Microsoft Office, or LibreOffice as a free alternative -----
reg query "HKCR\Word.Application\CLSID" >nul 2>&1 && goto :docsok
if exist "%ProgramFiles%\LibreOffice\program\soffice.exe" goto :docsok
if exist "%ProgramFiles(x86)%\LibreOffice\program\soffice.exe" goto :docsok
echo.
echo Neither Microsoft Office nor LibreOffice was found. One of them is needed for
echo Word, Excel and PowerPoint conversions. LibreOffice is free (about 350 MB).
choice /c YN /m "Install LibreOffice now with winget"
if errorlevel 2 (
    echo Skipping LibreOffice - document conversions will not be added.
) else (
    winget install -e --id TheDocumentFoundation.LibreOffice --source winget --accept-package-agreements --accept-source-agreements
)
goto :pypackages
:docsok
echo [ok] Microsoft Office or LibreOffice found

:pypackages

rem --- 3. Python packages --------------------------------------------------
echo.
echo Installing Python packages from requirements.txt...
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

rem --- Find a usable (non-Store) Python: PATH first, then the standard install folders
:findpy
python -c "%PYCHECK%" >nul 2>&1 && set "PY=python" && exit /b 0
py -3 -c "%PYCHECK%" >nul 2>&1 && set "PY=py -3" && exit /b 0
for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*" "%ProgramFiles%\Python3*") do (
    if exist "%%~D\python.exe" "%%~D\python.exe" -c "%PYCHECK%" >nul 2>&1 && set PY="%%~D\python.exe"
)
exit /b 0
