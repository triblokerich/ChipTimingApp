@echo off
title ChipTiming Auto-Uploader (Keep Open)
if not DEFINED IS_MINIMIZED set IS_MINIMIZED=1 && start "" /min "%~dpnx0" %* && exit

:loop
"c:\Program Files (x86)\WinSCP\WinSCP.com" /ini=nul /log="%~dp0WinSCP.log" /script="%~dp0WinSCP.txt"
timeout /t 60 /nobreak >nul
goto loop
