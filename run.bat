@echo off
cd /d "%~dp0"
set PY=
where py >nul 2>nul
if %errorlevel%==0 set PY=py -3
if "%PY%"=="" (
  where python >nul 2>nul
  if %errorlevel%==0 set PY=python
)
if "%PY%"=="" (
  echo Python 3 was not found. Install it from https://www.python.org/downloads/ ^(tick "Add python.exe to PATH"^), then run this file again.
  goto :end
)
%PY% -c "import openpyxl" >nul 2>nul || %PY% -m pip install -r requirements.txt
%PY% dt_helper.py %*
:end
pause
