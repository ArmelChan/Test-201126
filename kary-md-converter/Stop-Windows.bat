@echo off
rem Stop the KARY Markdown Converter. Usage: Stop-Windows.bat [port]   (default 8765)
rem You can also simply close the converter window or press Ctrl+C in it.
setlocal
cd /d "%~dp0"
set "PORT=%~1"
if "%PORT%"=="" set "PORT=8765"
set "PIDFILE=.run\kary-%PORT%.pid"
if not exist "%PIDFILE%" (
  echo No converter started by this tool is running on port %PORT%.
  exit /b 0
)
set /p PID=<"%PIDFILE%"
taskkill /PID %PID% /F >nul 2>nul
if errorlevel 1 (
  echo Process %PID% was not running. Removing stale record.
) else (
  echo Stopped converter on port %PORT%.
)
del "%PIDFILE%" >nul 2>nul
exit /b 0
