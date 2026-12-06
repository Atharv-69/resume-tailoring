@echo off
REM AI Resume Tailor — Windows startup script

echo.
echo ╔══════════════════════════════════════╗
echo ║       AI Resume Tailor               ║
echo ╚══════════════════════════════════════╝
echo.

REM Check if .env exists
if not exist "backend\.env" (
    echo [!] .env file not found. Copying from .env.example...
    copy "backend\.env.example" "backend\.env"
    echo [!] Please open backend\.env and add your API key, then run this script again.
    pause
    exit /b 1
)

REM Check if venv exists; create if not
if not exist "backend\venv" (
    echo [*] Creating virtual environment...
    python -m venv backend\venv
    if errorlevel 1 (
        echo [!] Failed to create virtual environment. Is Python 3.10+ installed?
        pause
        exit /b 1
    )
)

REM Activate venv
call backend\venv\Scripts\activate.bat

REM Install dependencies
echo [*] Installing dependencies...
pip install -r backend\requirements.txt --quiet --upgrade

echo.
echo [*] Starting server at http://localhost:8000
echo [*] Press Ctrl+C to stop.
echo.

REM Start FastAPI
cd backend
uvicorn app.main:app --host 0.0.0.0 --port 8000 --reload
