@echo off
setlocal EnableExtensions
title Mobilemandu Data Scraper by Shubham Sharma
cd /d "%~dp0"

set "VENV=%~dp0.venv"
set "PY=%VENV%\Scripts\python.exe"

if not exist "%PY%" (
  echo.
  echo  First run: setting up. This takes a few minutes and needs internet.
  echo.
  call :makeenv
  if errorlevel 1 goto fail
)

"%PY%" -c "import flask, pandas, requests, bs4, openpyxl" >nul 2>nul
if errorlevel 1 (
  echo  Installing components...
  call :install
  if errorlevel 1 goto fail
)

"%PY%" app.py %*
if errorlevel 1 goto fail
goto :eof


:makeenv
set "SYSPY="
for %%C in (py python) do (
  if not defined SYSPY (
    %%C -c "import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)" >nul 2>nul && set "SYSPY=%%C"
  )
)
if defined SYSPY (
  echo  Using the Python already on this computer...
  %SYSPY% -m venv "%VENV%"
  if errorlevel 1 exit /b 1
  exit /b 0
)
echo  Python was not found. Downloading a private copy for this tool, about 40 MB...
if not exist "%~dp0tools" mkdir "%~dp0tools"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ProgressPreference='SilentlyContinue'; Invoke-WebRequest -UseBasicParsing 'https://github.com/astral-sh/uv/releases/latest/download/uv-x86_64-pc-windows-msvc.zip' -OutFile '%~dp0tools\uv.zip'; Expand-Archive -Force '%~dp0tools\uv.zip' '%~dp0tools'"
if errorlevel 1 exit /b 1
"%~dp0tools\uv.exe" venv --python 3.12 "%VENV%"
if errorlevel 1 exit /b 1
exit /b 0


:install
if exist "%~dp0tools\uv.exe" (
  "%~dp0tools\uv.exe" pip install --python "%PY%" -r requirements.txt
) else (
  "%PY%" -m pip install --disable-pip-version-check -q -r requirements.txt
)
if errorlevel 1 exit /b 1
exit /b 0


:fail
echo.
echo  Something went wrong. Copy the messages above and send them to Shubham.
echo  To try the setup again from scratch, delete the ".venv" folder and open this file again.
echo.
pause
exit /b 1
