@echo off
setlocal EnableExtensions EnableDelayedExpansion
title Office Toolbox - Excel Word PDF
cd /d "%~dp0"
set "ARG=%~1"
set "SAVED=python_choice.txt"
set "VPY=.venv\Scripts\python.exe"
rem ---- Python 3.11.9 that comes with this toolbox (portable folder)
set "BZIP=%~dp0portable\python-3.11.9-embed-amd64.zip"
set "BDIR=%~dp0portable\python311"
set "BPY=%BDIR%\python.exe"
set "WHEELS=portable\wheels"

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
echo   5. Use the Python 3.11.9 that comes with this toolbox - no internet needed
echo   6. Exit
echo.
set "SEL="
set /p "SEL=Choose 1-6 then press Enter. Enter alone = 1: "
if "!SEL!"=="" set "SEL=1"
if "!SEL!"=="1" (
    if defined LAST (set "PY=!LAST!" & goto use_python)
    goto auto_find
)
if "!SEL!"=="2" goto auto_find
if "!SEL!"=="3" goto portable
if "!SEL!"=="4" goto ask_path
if "!SEL!"=="5" goto bundled
if "!SEL!"=="6" exit /b 0
goto menu

:auto_find
set "PY="
for /f "delims=" %%p in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%p"
if not defined PY for /f "delims=" %%p in ('python -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%p"
if defined PY goto use_python
echo.
if exist "%BZIP%" (
    echo No installed Python found. Using the one that comes with this toolbox.
    goto bundled
)
echo No installed Python found. Try 3 for portable Python, or 4 to type the path.
goto bad_choice

:bundled
set "PY=%BPY%"
if exist "%BPY%" "%BPY%" -c "import encodings, ssl" >nul 2>nul && goto use_python
if not exist "%BZIP%" (
    echo [ERROR] File not found: %BZIP%
    goto bad_choice
)
echo.
echo Unpacking Python 3.11.9 into portable\python311 ...
if not exist "%BDIR%" mkdir "%BDIR%"
if exist "%SystemRoot%\System32\tar.exe" "%SystemRoot%\System32\tar.exe" -xf "%BZIP%" -C "%BDIR%" >nul 2>nul
if not exist "%BPY%" powershell -NoProfile -Command "Add-Type -AssemblyName System.IO.Compression.FileSystem; [IO.Compression.ZipFile]::ExtractToDirectory($env:BZIP, $env:BDIR)"
if not exist "%BPY%" (
    echo [ERROR] Could not unpack Python. Unzip it by hand into portable\python311 and try again.
    goto bad_choice
)
if exist ".direct_python.txt" del ".direct_python.txt"
goto use_python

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
if not exist "!PY!" if /i "!PY!"=="%BPY%" if exist "%BZIP%" goto bundled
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

rem ---- The bundled Python never needs a .venv (an existing one is left alone)
if /i "!PY!"=="%BPY%" goto direct
if exist "!PYDIR!\python311._pth" goto direct
if exist "!PYDIR!\python311._pth.off" goto direct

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
if exist "%WHEELS%" (
    echo Installing packages from portable\wheels. This can take a minute...
    "%VPY%" -m pip install --disable-pip-version-check --quiet --no-index --find-links "%WHEELS%" -r requirements.txt 2>nul && goto venv_done
)
echo Installing packages. This needs internet and can take a few minutes...
"%VPY%" -m pip install --disable-pip-version-check -r requirements.txt
if %errorlevel% neq 0 goto pip_failed
:venv_done
copy /y requirements.txt ".venv\requirements.installed" >nul
goto ready

rem ---- Python that cannot make a .venv (e.g. embeddable): install into it directly
:direct
rem An unzipped embeddable Python ignores packages until its ._pth file is switched off
if exist "!PYDIR!\python311._pth" (
    move /y "!PYDIR!\python311._pth" "!PYDIR!\python311._pth.off" >nul 2>nul
    if exist "!PYDIR!\python311._pth" (
        echo [ERROR] Cannot change !PYDIR!\python311._pth. Copy Python to a folder you can write to.
        goto bad_choice
    )
)
if /i not "!PY!"=="%BPY%" echo This Python cannot make its own environment. Using it directly.
set "VPY=!PY!"
set "DONE_PY="
if exist ".direct_python.txt" set /p DONE_PY=<".direct_python.txt"
if /i "!DONE_PY!"=="!PY!" (
    fc /b requirements.txt ".direct_requirements.installed" >nul 2>nul && "!PY!" -c "import flask" >nul 2>nul && goto ready
)
set "USE_WHEELS="
if exist "%WHEELS%" "!PY!" -c "import sys; sys.exit(0 if sys.version_info[:2] == (3, 11) and sys.maxsize > 2**32 else 1)" >nul 2>nul && set "USE_WHEELS=1"
if defined USE_WHEELS (
    echo Installing packages from portable\wheels. This can take a minute...
    for %%w in ("%WHEELS%\pip-*.whl") do set "PYTHONPATH=%%~fw"
    "!PY!" -m pip install --disable-pip-version-check --quiet --no-warn-script-location --no-index --find-links "%WHEELS%" pip -r requirements.txt && goto direct_done
    set "PYTHONPATH="
    echo The packages in portable\wheels do not match requirements.txt. Trying the internet...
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
:direct_done
set "PYTHONPATH="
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
