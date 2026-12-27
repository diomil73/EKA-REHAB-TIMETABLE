@echo off
setlocal
cd /d "%~dp0" || exit /b 1
echo DIOMIL - Fictional workspace - Automatic save
python "Python\tools\diomil_app.py"
if errorlevel 1 (
    echo DIOMIL could not complete the session. See the message above.
    pause
    exit /b 1
)
endlocal
