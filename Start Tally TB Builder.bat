@echo off
setlocal
cd /d "%~dp0"

rem ---- first run: create a private Python environment and install what the app needs ----
if not exist ".venv\Scripts\pythonw.exe" (
    echo.
    echo  First-time setup: installing the app. This takes 1-2 minutes, only once.
    echo.
    set "PYEXE="
    where py >nul 2>nul && set "PYEXE=py -3"
    if not defined PYEXE ( where python >nul 2>nul && set "PYEXE=python" )
    if not defined PYEXE (
        echo  Python is not installed. Install Python 3.11 or newer from https://www.python.org
        echo  ^(tick "Add python.exe to PATH"^), then double-click this file again.
        pause
        exit /b 1
    )
    call %%PYEXE%% -m venv .venv
    if errorlevel 1 goto :fail
    ".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q --upgrade pip
    ".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r requirements.txt
    if errorlevel 1 goto :fail
    copy /y requirements.txt ".venv\requirements.installed" >nul
    echo. & echo  Setup complete.
)

rem ---- after an update: install what a newer version of the app needs (requirements.txt changed) ----
fc /b requirements.txt ".venv\requirements.installed" >nul 2>nul
if errorlevel 1 (
    echo.
    echo  Updating the app's components. This takes a minute, only once.
    ".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt
    if errorlevel 1 goto :fail_update
    copy /y requirements.txt ".venv\requirements.installed" >nul
)

rem ---- start the app (files dropped on this .bat are passed in) ----
start "" ".venv\Scripts\pythonw.exe" "%~dp0app.py" %*
exit /b 0

:fail_update
echo.
echo  The update could not be installed. Check the internet connection and try again.
pause
exit /b 1

:fail
echo.
echo  Setup failed. Check the internet connection and try again.
if exist ".venv" rmdir /s /q ".venv"
pause
exit /b 1
