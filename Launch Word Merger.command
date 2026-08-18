#!/bin/zsh

set -e
APP_DIR="${0:A:h}"
ENV_DIR="$APP_DIR/.venv"

find_compatible_python() {
  local candidate
  for candidate in /opt/homebrew/bin/python3 /usr/local/bin/python3 "$(command -v python3 2>/dev/null)"; do
    if [[ -n "$candidate" && -x "$candidate" ]] && "$candidate" - <<'PY' >/dev/null 2>&1
import tkinter
raise SystemExit(0 if tkinter.TkVersion >= 8.6 else 1)
PY
    then
      print -r -- "$candidate"
      return 0
    fi
  done
  return 1
}

BASE_PYTHON="$(find_compatible_python || true)"
if [[ -z "$BASE_PYTHON" ]]; then
  print -r -- "Word Document Merger needs Python with Tk 8.6 or newer."
  print -r -- "Install a current Python from python.org, then launch this file again."
  read -k 1 "?Press any key to close."
  exit 1
fi

# Rebuild environments made by Apple's legacy Tk 8.5 runtime, which can show
# an empty dark window on current macOS versions.
if [[ -x "$ENV_DIR/bin/python" ]] && ! "$ENV_DIR/bin/python" - <<'PY' >/dev/null 2>&1
import tkinter
raise SystemExit(0 if tkinter.TkVersion >= 8.6 else 1)
PY
then
  rm -rf "$ENV_DIR"
fi

if [[ ! -x "$ENV_DIR/bin/python" ]]; then
  "$BASE_PYTHON" -m venv "$ENV_DIR"
fi

if ! "$ENV_DIR/bin/python" -c 'import docx; from docxcompose.composer import Composer' >/dev/null 2>&1; then
  "$ENV_DIR/bin/python" -m pip install --quiet --disable-pip-version-check -r "$APP_DIR/requirements.txt"
fi

cd "$APP_DIR"
export TK_SILENCE_DEPRECATION=1
exec "$ENV_DIR/bin/python" "$APP_DIR/app.py"
