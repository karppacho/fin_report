@echo off
setlocal
chcp 65001 >nul
set "PYTHONUTF8=1"
if "%~1"=="" goto gui
uv run --python 3.12 --script "%~dp0open_1c.py" %*
exit /b %errorlevel%
:gui
uv run --python 3.12 --script "%~dp0open_1c.py" --gui
set "launch_status=%errorlevel%"
if not "%launch_status%"=="0" pause
exit /b %launch_status%
