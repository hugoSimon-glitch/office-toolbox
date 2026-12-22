@echo off
setlocal EnableExtensions EnableDelayedExpansion
title Office Toolbox - Excel Word PDF
cd /d "%~dp0"
set "ARG=%~1"
set "SAVED=python_choice.txt"
set "VPY=.venv\Scripts\python.exe"

rem ---- Python used last time (or the one the current .venv was made from)
set "LAST="
if exist "%SAVED%" set /p LAST=<"%SAVED%"
call :venv_home
if not defined LAST if defined VHOME if exist "!VHOME!\python.exe" set "LAST=!VHOME!\python.exe"

if /i "%ARG%"=="--setup-only" (
    if defined LAST (set "PY=!LAST!" & goto use_python)
    goto auto_find
)

:menu
cls
echo ==================================================
echo   Office Toolbox - choose Python
echo ==================================================
echo.
if defined LAST (echo   1. Last used: !LAST!) else (echo   1. Last used: none yet - same as 2)
echo   2. Find Python installed on this PC
echo   3. Find portable Python - this folder, USB, Desktop, Documents
echo   4. Type or drag in the path of python.exe
echo   5. Exit
echo.
set "SEL="
set /p "SEL=Choose 1-5 then press Enter. Enter alone = 1: "
if "!SEL!"=="" set "SEL=1"
if "!SEL!"=="1" (
    if defined LAST (set "PY=!LAST!" & goto use_python)
    goto auto_find
)
if "!SEL!"=="2" goto auto_find
if "!SEL!"=="3" goto portable
if "!SEL!"=="4" goto ask_path
if "!SEL!"=="5" exit /b 0
goto menu

:auto_find
set "PY="
for /f "delims=" %%p in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%p"
if not defined PY for /f "delims=" %%p in ('python -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%p"
if defined PY goto use_python
echo.
echo No installed Python found. Try 3 for portable Python, or 4 to type the path.
goto bad_choice

:portable
echo.
echo Searching for python.exe, please wait...
set "N=0"
for %%b in ("%~dp0." "%~dp0.." "%USERPROFILE%\Desktop" "%USERPROFILE%\Documents" "%USERPROFILE%\Downloads" "%USERPROFILE%" "%OneDrive%\Desktop" "%OneDrive%\Documents") do call :scan "%%~b"
for %%L in (C D E F G H I J K L M N O P Q R S T U V W X Y Z) do if exist "%%L:\" call :scan "%%L:"
if !N!==0 (
    echo No portable Python found. Choose 4 and type the path of python.exe.
    goto bad_choice
)
echo.
for /l %%i in (1,1,!N!) do echo   %%i. !P%%i!
echo.
set "SEL="
set /p "SEL=Choose a number then press Enter. Enter alone = back: "
if "!SEL!"=="" goto menu
set "PY="
for /l %%i in (1,1,!N!) do if "!SEL!"=="%%i" set "PY=!P%%i!"
if not defined PY goto menu
goto use_python

:ask_path
echo.
echo Type the full path of python.exe, or drag python.exe into this window, then press Enter.
echo Example: D:\WPy64-31241\python-3.12.4.amd64\python.exe
set "IN="
set /p "IN=Path: "
if not defined IN goto menu
set "IN=!IN:"=!"
if exist "!IN!\python.exe" set "IN=!IN!\python.exe"
set "PY=!IN!"
goto use_python

:use_python
for %%p in ("!PY!") do set "PY=%%~fp"
if not exist "!PY!" (
    echo [ERROR] File not found: !PY!
    goto bad_choice
)
"!PY!" -c "import sys; sys.exit(sys.version_info < (3, 11))" >nul 2>nul
if errorlevel 1 (
    echo [ERROR] This Python does not run, or is older than 3.11: !PY!
    goto bad_choice
)
(echo !PY!)>"%SAVED%"
echo Using: !PY!
for %%p in ("!PY!") do set "PYDIR=%%~dpp"
if "!PYDIR:~-1!"=="\" set "PYDIR=!PYDIR:~0,-1!"

rem ---- Already set up to use this Python directly
set "DONE_PY="
if exist ".direct_python.txt" set /p DONE_PY=<".direct_python.txt"
if /i "!DONE_PY!"=="!PY!" if not exist "%VPY%" goto direct

rem ---- Keep .venv if it was made from this Python and still works
if exist "%VPY%" if /i "!VHOME!"=="!PYDIR!" (
    "%VPY%" -c "import sys" >nul 2>nul && goto check_packages
)
if exist ".venv" (
    echo The Python environment was made with another Python. Rebuilding it...
    rmdir /s /q ".venv"
)
echo Creating the Python environment...
"!PY!" -m venv .venv >nul 2>nul
if exist "%VPY%" goto check_packages
if exist ".venv" rmdir /s /q ".venv"
goto direct

:check_packages
fc /b requirements.txt ".venv\requirements.installed" >nul 2>nul
if %errorlevel% equ 0 goto ready
echo Installing packages. This needs internet and can take a few minutes...
"%VPY%" -m pip install --disable-pip-version-check -r requirements.txt
if %errorlevel% neq 0 goto pip_failed
copy /y requirements.txt ".venv\requirements.installed" >nul
goto ready

rem ---- Python that cannot make a .venv (e.g. embeddable): install into it directly
:direct
echo This Python cannot make its own environment. Using it directly.
set "VPY=!PY!"
set "DONE_PY="
if exist ".direct_python.txt" set /p DONE_PY=<".direct_python.txt"
if /i "!DONE_PY!"=="!PY!" (
    fc /b requirements.txt ".direct_requirements.installed" >nul 2>nul && goto ready
)
"!PY!" -m pip --version >nul 2>nul
if errorlevel 1 (
    echo [ERROR] This Python has no pip, so packages cannot be installed.
    echo Use WinPython, or a Python that includes pip.
    goto bad_choice
)
echo Installing packages into this Python. This needs internet and can take a few minutes...
"!PY!" -m pip install --disable-pip-version-check -r requirements.txt
if %errorlevel% neq 0 goto pip_failed
copy /y requirements.txt ".direct_requirements.installed" >nul
(echo !PY!)>".direct_python.txt"

:ready
if /i "%ARG%"=="--setup-only" goto setup_done
echo ========================================
echo   Office Toolbox
echo   Python: !VPY!
echo   Starting local server: http://127.0.0.1:5050
echo   Press Ctrl+C to stop server
echo ========================================
echo.
start "" cmd /c "timeout /t 3 >nul & start http://127.0.0.1:5050"
rem runpy keeps this folder importable, also for embeddable Python
"!VPY!" -c "import sys, runpy; sys.path.insert(0, '.'); runpy.run_path('app.py', run_name='__main__')"
pause
exit /b

:setup_done
echo Setup complete.
exit /b 0

:bad_choice
if /i "%ARG%"=="--setup-only" goto failed
echo.
pause
goto menu

:pip_failed
echo [ERROR] Package installation failed. Check the internet connection or company proxy.

:failed
pause
exit /b 1

rem ================= helpers =================
:venv_home
set "VHOME="
if not exist ".venv\pyvenv.cfg" exit /b
for /f "usebackq tokens=1,* delims==" %%a in (".venv\pyvenv.cfg") do (
    set "K=%%a"
    if /i "!K: =!"=="home" set "VHOME=%%b"
)
if defined VHOME if "!VHOME:~0,1!"==" " set "VHOME=!VHOME:~1!"
if defined VHOME if "!VHOME:~-1!"=="\" set "VHOME=!VHOME:~0,-1!"
exit /b

:scan
if not exist "%~1\" exit /b
for /d %%d in ("%~1\*") do (
    if exist "%%d\python.exe" call :add "%%d\python.exe"
    for /d %%e in ("%%d\*") do if /i not "%%~nxe"=="Scripts" if exist "%%e\python.exe" call :add "%%e\python.exe"
)
exit /b

:add
if !N! geq 9 exit /b
set "C=%~f1"
for /l %%i in (1,1,!N!) do if /i "!P%%i!"=="!C!" exit /b
set /a N+=1
set "P!N!=!C!"
exit /b
