#!/usr/bin/env bash
# The desktop app on this Mac, without a build.
#   ./desktop.sh           open Imagen Batch from the source code
#   ./desktop.sh nh        open NH Dental from the source code
#   ./desktop.sh check     run everything before a Windows build
#   ./desktop.sh accept    save the current sample results as correct
set -euo pipefail
cd "$(dirname "$0")"
# The same Python version as the Windows build (.github/workflows/desktop-build.yml).
ENV=.venv-desktop
if [[ ! -x $ENV/bin/python ]]; then
  command -v python3.11 >/dev/null || { echo "Install Python 3.11 first." >&2; exit 1; }
  python3.11 -m venv "$ENV"
fi
if ! cat requirements.txt desktop/requirements.txt | cmp -s - "$ENV/installed.txt"; then
  echo "Installing packages..."
  "$ENV/bin/pip" install -q --disable-pip-version-check -r requirements.txt -r desktop/requirements.txt
  cat requirements.txt desktop/requirements.txt > "$ENV/installed.txt"
fi
command -v tesseract >/dev/null || { echo "Install Tesseract first: brew install tesseract" >&2; exit 1; }
case "${1:-}" in
  "") exec "$ENV/bin/python" desktop/app.py ;;
  nh) exec "$ENV/bin/python" desktop/nh_app.py ;;
  check | accept) exec "$ENV/bin/python" tools/check_desktop.py "$1" ;;
  *) sed -n '2,6p' "$0"; exit 1 ;;
esac
