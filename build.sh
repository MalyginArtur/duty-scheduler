#!/usr/bin/env bash
cd "$(dirname "$0")"
source venv/bin/activate
pyinstaller --onefile --windowed --name DutyScheduler app.py
echo "Готово: $(pwd)/dist/DutyScheduler"
