#!/usr/bin/env bash
# Thai Doc Studio v2.2 — One-Click Installer for macOS / Linux (Antigravity)
set -euo pipefail

SOURCE_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
TARGET_ROOT="${HOME}/.gemini/config/plugins"
TARGET_DIR="${TARGET_ROOT}/thai-doc-studio"

echo "=== Installing Thai Doc Studio v2.2 ==="
mkdir -p "${TARGET_ROOT}"

if [ "${SOURCE_DIR}" != "${TARGET_DIR}" ]; then
  rm -rf "${TARGET_DIR}"
  cp -R "${SOURCE_DIR}" "${TARGET_DIR}"
  find "${TARGET_DIR}" -type d \( -name "__pycache__" -o -name ".venv" \) -exec rm -rf {} +
else
  echo "Running directly inside target directory (${TARGET_DIR}) — skipping file copy."
fi

# Create isolated plugin .venv (avoids PEP 668 externally-managed-environment errors)
VENV_DIR="${TARGET_DIR}/.venv"
if [ ! -x "${VENV_DIR}/bin/python" ]; then
  echo ""
  echo "Creating isolated virtual environment at ${VENV_DIR} ..."
  python3 -m venv "${VENV_DIR}"
fi

echo ""
echo "Installing Python dependencies..."
"${VENV_DIR}/bin/python" -m pip install --upgrade -r "${TARGET_DIR}/requirements.txt"

echo ""
echo "Running environment check (thaikit doctor)..."
PYTHONPATH="${TARGET_DIR}/skills/thai-doc-studio/scripts" "${VENV_DIR}/bin/python" -m thaikit doctor

echo ""
echo "[OK] Installed successfully at: ${TARGET_DIR}"
echo "Venv Python: ${VENV_DIR}/bin/python"
echo "Open Antigravity (or start a new turn) — 'Thai Doc Studio v2' will load automatically!"
