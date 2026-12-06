#!/usr/bin/env bash
# AI Resume Tailor — Unix startup script (Linux/macOS)
set -e

echo ""
echo "╔══════════════════════════════════════╗"
echo "║       AI Resume Tailor               ║"
echo "╚══════════════════════════════════════╝"
echo ""

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"

# Check .env
if [ ! -f "$SCRIPT_DIR/backend/.env" ]; then
    echo "[!] .env file not found. Copying from .env.example..."
    cp "$SCRIPT_DIR/backend/.env.example" "$SCRIPT_DIR/backend/.env"
    echo "[!] Please open backend/.env and add your API key, then run this script again."
    exit 1
fi

# Create venv if needed
if [ ! -d "$SCRIPT_DIR/backend/venv" ]; then
    echo "[*] Creating virtual environment..."
    python3 -m venv "$SCRIPT_DIR/backend/venv"
fi

# Activate
source "$SCRIPT_DIR/backend/venv/bin/activate"

# Install
echo "[*] Installing dependencies..."
pip install -r "$SCRIPT_DIR/backend/requirements.txt" --quiet --upgrade

echo ""
echo "[*] Starting server at http://localhost:8000"
echo "[*] Press Ctrl+C to stop."
echo ""

cd "$SCRIPT_DIR/backend"
uvicorn app.main:app --host 0.0.0.0 --port 8000 --reload
