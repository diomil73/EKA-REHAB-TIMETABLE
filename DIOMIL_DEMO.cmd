@echo off
setlocal
cd /d "%~dp0" || exit /b 1
echo DIOMIL - R08 - Fictional presentation
echo Checking the local demo files and preparing Excel...
python "Python\tools\start_fictional_live_master.py" --confirm-fictional-only --presentation
if errorlevel 1 (
    echo DIOMIL could not complete the session. See the message above.
    pause
    exit /b 1
)
endlocal
