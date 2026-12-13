#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"

echo "=================================================="
echo "  Thomas More ECTS Course Scraper"
echo "=================================================="
echo

if ! command -v python3 >/dev/null 2>&1; then
  echo "[ERROR] python3 was not found. Please install Python 3 from https://www.python.org/downloads/"
  exit 1
fi

if [ ! -f ".venv/bin/python" ]; then
  echo "First-time setup: creating virtual environment..."
  python3 -m venv .venv
  echo "Installing required packages..."
  .venv/bin/python -m pip install --upgrade pip
  .venv/bin/python -m pip install -r requirements.txt
  echo "Setup complete!"
  echo
fi

.venv/bin/python scrape_courses.py
echo
echo "Done! Check the 'exports' folder for your Word (.docx), Markdown (.md), and JSON files."
