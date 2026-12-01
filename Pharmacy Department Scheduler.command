#!/bin/bash
# Pharmacy Department Scheduler — double-click to start the app in your browser.
# Leave the Terminal window open while you use it; close the window to stop the app.

# ============================================================================
#  WHERE THE PROGRAM LIVES  — edit the path between the quotes to move it.
#  (The folder that contains app.py. Spaces in the path are fine.)
# ============================================================================
APP_DIR="/Users/johncompton/Desktop/BSW/Management/Scheduler/V2/pharm-scheduler"
# ============================================================================

PORT=8501
URL="http://localhost:$PORT"

# ---- check the folder above (no guessing, so an old copy is never started by mistake)
APP_DIR="${APP_DIR/#\~/$HOME}"     # allow ~/... in the path
APP_DIR="${APP_DIR%/}"              # ignore a trailing slash
if [ ! -f "$APP_DIR/app.py" ] || [ ! -d "$APP_DIR/scheduler" ]; then
  echo "Couldn't find the program (app.py and the scheduler folder) in:"
  echo "  $APP_DIR"
  echo ""
  echo "Open this launcher in TextEdit and fix the APP_DIR line near the top."
  read -n 1 -s -r -p "Press any key to close."; exit 1
fi
echo "Program folder: $APP_DIR"
cd "$APP_DIR" || exit 1

# ---- already running? just open the browser
if curl -s -o /dev/null "$URL"; then open "$URL"; exit 0; fi

# ---- find Python 3.11 or newer
ok_py() { "$1" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)' 2>/dev/null; }
PY=""
for p in python3.13 python3.12 python3.11 python3 \
         /Library/Frameworks/Python.framework/Versions/3.13/bin/python3 \
         /opt/homebrew/bin/python3 /usr/local/bin/python3; do
  if command -v "$p" >/dev/null 2>&1 && ok_py "$p"; then PY="$(command -v "$p")"; break; fi
done

# ---- make the private Python environment once (or rebuild it if it's broken/too old)
if [ ! -x .venv/bin/python ] || ! ok_py .venv/bin/python; then
  if [ -z "$PY" ]; then
    echo "Python 3.11 or newer isn't installed. Get it from https://www.python.org/downloads/"
    read -n 1 -s -r -p "Press any key to close."; exit 1
  fi
  echo "First-time setup (about a minute)..."
  rm -rf .venv && "$PY" -m venv .venv || { read -n 1 -s -r -p "Setup failed. Press any key."; exit 1; }
fi

# ---- install/update packages only when requirements.txt has changed
if ! cmp -s requirements.txt .venv/.installed-requirements; then
  echo "Installing packages..."
  .venv/bin/python -m pip install -q --upgrade pip &&
  .venv/bin/python -m pip install -q -r requirements.txt &&
  cp requirements.txt .venv/.installed-requirements ||
  { read -n 1 -s -r -p "Package install failed (check your internet). Press any key."; exit 1; }
fi

# ---- start the app, then open the browser when it's ready
echo "Starting the Pharmacy Department Scheduler..."
.venv/bin/python -m streamlit run app.py --server.headless true --server.port "$PORT" \
  --browser.gatherUsageStats false &
APP_PID=$!
trap 'kill $APP_PID 2>/dev/null' EXIT INT TERM
for _ in $(seq 1 60); do
  if curl -s -o /dev/null "$URL"; then break; fi
  sleep 0.5
done
open "$URL"
echo ""
echo "Running at $URL"
echo "Leave this window open while you use it. Close it (or press Ctrl+C) to stop."
wait $APP_PID
