@echo off
cd /d "%~dp0"
set "PY=python"
python -c "import sys" >nul 2>&1 || set "PY=py -3"
%PY% install.py uninstall
pause
