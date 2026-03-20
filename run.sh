#!/bin/bash
# Estate Planning Intake — Startup Script
set -e
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"
echo ""
echo "=================================================="
echo "  ⚖  Estate Planning Intake — Nevada"
echo "=================================================="
if ! command -v node &>/dev/null; then echo "✗ Node.js not found. Install from https://nodejs.org"; exit 1; fi
if ! command -v python3 &>/dev/null; then echo "✗ Python 3 not found. Install from https://python.org"; exit 1; fi
if [ ! -d "node_modules/docx" ]; then
  echo "▶ Installing Node.js dependencies…"
  npm install
fi
echo "▶ Starting at http://localhost:5001"
echo "  Press Ctrl+C to stop"
echo ""
python3 app.py
