@echo off
rem Same as run.bat, but other computers on the same Wi-Fi or network can open the page too.
rem The address to share is printed in the window. Windows may ask to allow network access: choose Allow.
call "%~dp0run.bat" --share
