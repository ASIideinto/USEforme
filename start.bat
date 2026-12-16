@echo off
setlocal
cd /d "%~dp0"

REM ============================================================
REM  Review Workbench launcher (online edition)
REM ------------------------------------------------------------
REM  [Service restart - cause & steps] Cheat sheet:
REM   Symptom: browser shows "cannot reach" for http://127.0.0.1:8000
REM   Cause  : python app.py is a long-running server. If it gets
REM            interrupted / killed / the terminal is closed, port 8000
REM            is no longer listening and the service stops
REM            (health check returns 000).
REM   Restart (pick one):
REM     1) Double-click this start.bat and keep the window open;
REM     2) Manual:  python app.py --port 8000
REM   Verify :  curl http://127.0.0.1:8000/api/health  -> 200 means OK.
REM   Debug  :  netstat -ano | findstr :8000   to see if port is busy;
REM            if an old process holds it, run  taskkill /PID <PID> /F
REM            first, then restart.
REM   Note   : do NOT run this long-lived server as a "background task" -
REM            the framework may misjudge it as a crash (false
REM            "exit code 1"). Just double-click start.bat instead.
REM ============================================================

REM --- Locate a working Python interpreter ----------------------
REM On this machine the real Python (with all deps installed) is the
REM one bundled with WorkBuddy, and it is NOT on the system PATH.
REM Double-clicking a .bat uses the system PATH, where "python" may
REM resolve to a Windows Store stub (WindowsApps\python.exe) that
REM silently fails. So probe known locations first.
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
  echo [ERROR] Python not found. Please install Python 3.10+ and add it to PATH.
  pause
  exit /b 1
)

echo Using Python: %PYEXE%
echo.

REM --- Check / install dependencies ------------------------------
"%PYEXE%" -c "import fastapi, uvicorn, openpyxl, multipart, fitz" >nul 2>nul
if errorlevel 1 (
  echo Dependencies missing, installing from requirements.txt ...
  "%PYEXE%" -m pip install -r requirements.txt
  if errorlevel 1 (
    echo [ERROR] pip install failed. Check your network or proxy settings.
    pause
    exit /b 1
  )
)

REM --- Start the server -----------------------------------------
"%PYEXE%" app.py --open
if errorlevel 1 pause
