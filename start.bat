@echo off
setlocal
title Office Toolbox - Excel Word PDF
cd /d "%~dp0"
set "VPY=.venv\Scripts\python.exe"

if not exist "%VPY%" goto find_python
"%VPY%" -c "import sys" >nul 2>nul
if %errorlevel% equ 0 goto check_packages
echo The existing .venv does not work on this PC. Rebuilding it...
rmdir /s /q ".venv"

:find_python
set "PY=py -3.11"
%PY% -c "import sys" >nul 2>nul
if %errorlevel% equ 0 goto make_venv
set "PY=python"
%PY% -c "import sys; sys.exit(sys.version_info < (3, 11))" >nul 2>nul
if %errorlevel% equ 0 goto make_venv
echo [ERROR] Python 3.11 or newer was not found.
echo Install it from https://www.python.org/downloads/ and tick "Add python.exe to PATH".
goto failed

:make_venv
echo First run: creating the Python environment...
%PY% -m venv .venv
if %errorlevel% neq 0 goto venv_failed

:check_packages
fc /b requirements.txt ".venv\requirements.installed" >nul 2>nul
if %errorlevel% equ 0 goto ready
echo Installing packages. This needs internet and can take a few minutes...
"%VPY%" -m pip install --disable-pip-version-check -r requirements.txt
if %errorlevel% neq 0 goto pip_failed
copy /y requirements.txt ".venv\requirements.installed" >nul

:ready
if /i "%~1"=="--setup-only" goto setup_done
echo ========================================
echo   Office Toolbox
echo   Starting local server: http://127.0.0.1:5050
echo   Press Ctrl+C to stop server
echo ========================================
echo.
start "" cmd /c "timeout /t 3 >nul & start http://127.0.0.1:5050"
"%VPY%" app.py
pause
exit /b

:setup_done
echo Setup complete.
exit /b 0

:venv_failed
echo [ERROR] Could not create the Python environment.
goto failed

:pip_failed
echo [ERROR] Package installation failed. Check the internet connection or company proxy.

:failed
pause
exit /b 1
