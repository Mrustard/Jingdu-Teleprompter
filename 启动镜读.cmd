@echo off
setlocal
set "RUNTIME=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
if exist "%RUNTIME%" goto cached
py -3 -c "import sys;sys.exit(sys.version_info<(3,9))" >nul 2>&1
if not errorlevel 1 goto launcher
python -c "import sys;sys.exit(sys.version_info<(3,9))" >nul 2>&1
if not errorlevel 1 goto python
echo Please install Python 3.9 or newer, then restart Jingdu.
pause
exit /b 1
:cached
"%RUNTIME%" "%~dp0Jingdu.py" %*
goto finish
:launcher
py -3 "%~dp0Jingdu.py" %*
goto finish
:python
python "%~dp0Jingdu.py" %*
:finish
if errorlevel 1 pause
