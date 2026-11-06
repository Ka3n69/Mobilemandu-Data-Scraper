@echo off
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Mobilemandu Data Scraper.lnk'); $s.TargetPath='%~dp0run.bat'; $s.WorkingDirectory='%~dp0'; $s.Description='Mobilemandu Data Scraper by Shubham Sharma'; $s.Save()"
if errorlevel 1 (
  echo Could not create the shortcut.
) else (
  echo A shortcut named "Mobilemandu Data Scraper" is now on your Desktop.
)
pause
