@echo off
setlocal
cd /d "%~dp0"

REM ============================================================
REM  Review Workbench launcher (online edition) - fully automatic
REM ------------------------------------------------------------
REM  Double-click and go: locate Python -> check deps -> start
REM  server -> open browser. No manual confirmation needed.
REM
REM  On any error it writes the reason to start_error.log and
REM  exits automatically (no "press any key" hang), so you can
REM  check the log afterwards if the browser did not open.
REM
REM  [Service restart - cause & steps] Cheat sheet:
REM   Symptom: browser shows "cannot reach" for http://127.0.0.1:8000
REM   Cause  : python app.py is a long-running server. If it gets
REM            interrupted / killed / the terminal is closed, port 8000
REM            is no longer listening and the service stops
REM            (health check returns 000).
REM   Restart: just double-click this start.bat again.
REM   Verify :  curl http://127.0.0.1:8000/api/health  -> 200 means OK.
REM   Debug  :  netstat -ano | findstr :8000   to see if port is busy;
REM            if an old process holds it, run  taskkill /PID <PID> /F
REM            first, then restart.
REM ============================================================

set "LOGFILE=%~dp0start_error.log"

REM --- Locate a working Python interpreter ----------------------
REM The real Python (with all deps installed) is bundled with
REM WorkBuddy and is NOT on the system PATH. Double-clicking a .bat
REM uses the system PATH, where "python" may resolve to a Windows
REM Store stub (WindowsApps\python.exe) that silently fails.
set "PYEXE="

REM 1) WorkBuddy-bundled Python (has all project deps pre-installed)
for /d %%D in ("%USERPROFILE%\.workbuddy\binaries\python\versions\*") do (
  if exist "%%D\python.exe" if not defined PYEXE set "PYEXE=%%D\python.exe"
)

REM 2) Fall back to whatever "python" is on PATH
if not defined PYEXE (
  where python >nul 2>nul
  if not errorlevel 1 set "PYEXE=python"
)

if not defined PYEXE (
  echo [ERROR] Python not found. Please install Python 3.10+ and add it to PATH. > "%LOGFILE%"
  exit /b 1
)

REM --- Check / install dependencies ------------------------------
"%PYEXE%" -c "import fastapi, uvicorn, openpyxl, multipart, fitz" >nul 2>nul
if errorlevel 1 (
  "%PYEXE%" -m pip install -r requirements.txt > "%LOGFILE%" 2>&1
  if errorlevel 1 (
    echo [ERROR] pip install failed. See start_error.log for details. >> "%LOGFILE%"
    exit /b 1
  )
)

REM --- Start the server (this call blocks while the server runs) -
"%PYEXE%" app.py --open
