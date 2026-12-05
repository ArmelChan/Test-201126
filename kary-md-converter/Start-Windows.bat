@echo off
rem KARY Markdown Converter - Windows launcher (double-click, or: Start-Windows.bat --port 8766)
rem First run, or after requirements.txt changes: installs dependencies into .venv (needs internet).
rem Daily conversion afterwards needs no internet.
setlocal
cd /d "%~dp0"
title KARY Markdown Converter

set "VENV=%~dp0.venv"
set "VPY=%VENV%\Scripts\python.exe"
set "STAMP=%VENV%\installed-requirements.txt"

if not exist "%VPY%" goto create
fc /b requirements.txt "%STAMP%" >nul 2>nul
if errorlevel 1 goto install
goto run

:create
echo ============================================================
echo  First-time setup: installing dependencies (about 450 MB).
echo  This needs internet and takes 1-5 minutes.
echo ============================================================
set "PY="
for %%V in (3.13 3.12 3.14) do (
  if not defined PY (
    py -%%V -c "pass" >nul 2>nul && set "PY=py -%%V"
  )
)
if not defined PY (
  python -c "import sys; sys.exit(0 if (3,12) <= sys.version_info[:2] <= (3,14) else 1)" >nul 2>nul && set "PY=python"
)
if not defined PY goto nopython
if exist "%VENV%" rmdir /s /q "%VENV%"
%PY% -m venv "%VENV%"
if errorlevel 1 goto setupfail

:install
echo Installing / updating dependencies...
"%VPY%" -m pip install --disable-pip-version-check --no-input -r requirements.txt
if errorlevel 1 goto setupfail
copy /y requirements.txt "%STAMP%" >nul

:run
"%VPY%" app.py %*
if errorlevel 1 pause
exit /b 0

:nopython
echo.
echo [ERROR] Python 3.12 / 3.13 / 3.14 was not found.
echo Install Python 3.13 from https://www.python.org/downloads/windows/
echo and tick "Add python.exe to PATH" during installation. Then run this file again.
pause
exit /b 1

:setupfail
echo.
echo [ERROR] Setup failed. Check the internet connection (or company proxy),
echo then run this file again.
pause
exit /b 1
