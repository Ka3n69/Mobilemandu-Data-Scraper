@echo off
setlocal
cd /d "%~dp0"
if not exist ".git" (
  echo This copy was not downloaded with Git, so it cannot update itself.
  echo Download the newest zip from GitHub and copy your "data" and "reports" folders into it
  echo to keep your saved results.
  pause
  exit /b 1
)
git pull
if errorlevel 1 (
  echo Update failed. Check your internet connection and that Git is installed.
  pause
  exit /b 1
)
if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt
)
echo Updated. Open run.bat to start.
pause
