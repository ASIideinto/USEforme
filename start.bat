@echo off
setlocal
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
  echo [ERROR] Python not found. Please install Python 3.10+ and add it to PATH.
  pause
  exit /b 1
)

python -c "import fastapi, uvicorn, openpyxl, multipart, fitz" >nul 2>nul
if errorlevel 1 (
  echo Installing dependencies from requirements.txt ...
  python -m pip install -r requirements.txt
  if errorlevel 1 (
    echo [ERROR] pip install failed. Check your network or proxy settings.
    pause
    exit /b 1
  )
)

python app.py --open
if errorlevel 1 pause
