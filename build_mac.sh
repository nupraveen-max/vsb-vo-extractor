#!/usr/bin/env bash
# ==============================================================================
# Build "VSB VO Extractor.app" macOS Application Bundle via PyInstaller
# Produces:
#   - dist/VSB VO Extractor.app
#   - dist/VSB-VO-Extractor-macOS.zip
# Usage: ./build_mac.sh
# ==============================================================================
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$ROOT_DIR"

APP_NAME="VSB VO Extractor"
BUNDLE_ID="com.ansr.vsbvoextractor"
DIST_DIR="${ROOT_DIR}/dist"
BUILD_DIR="${ROOT_DIR}/build/mac"
APP_PATH="${DIST_DIR}/${APP_NAME}.app"
ZIP_PATH="${DIST_DIR}/VSB-VO-Extractor-macOS.zip"
ICON_PATH="${ROOT_DIR}/assets/AppIcon.icns"

# Resolve Python interpreter (use active/venv if ready, otherwise create .venv)
if [[ -x "${ROOT_DIR}/.venv/bin/python" ]]; then
  PYTHON_BIN="${ROOT_DIR}/.venv/bin/python"
elif command -v python3 >/dev/null 2>&1 && python3 -c "import docx, PySide6, PyInstaller" >/dev/null 2>&1; then
  PYTHON_BIN="$(command -v python3)"
else
  echo "Creating virtual environment in ${ROOT_DIR}/.venv..."
  python3 -m venv "${ROOT_DIR}/.venv"
  PYTHON_BIN="${ROOT_DIR}/.venv/bin/python"
  "${PYTHON_BIN}" -m pip install --upgrade pip
  "${PYTHON_BIN}" -m pip install -r "${ROOT_DIR}/requirements.txt"
fi

if [[ ! -f "${ICON_PATH}" ]]; then
  echo "Generating macOS app icon..."
  "${PYTHON_BIN}" "${ROOT_DIR}/windows/generate_ico.py"
fi

echo "Building ${APP_NAME}.app with PyInstaller (--windowed)..."
rm -rf "${BUILD_DIR}" "${APP_PATH}" "${DIST_DIR}/${APP_NAME}" "${ZIP_PATH}"

export PYINSTALLER_CONFIG_DIR="${ROOT_DIR}/build/.pyinstaller_cache_mac"
mkdir -p "${PYINSTALLER_CONFIG_DIR}"

"${PYTHON_BIN}" -m PyInstaller \
  --noconfirm \
  --clean \
  --windowed \
  --name "${APP_NAME}" \
  --icon "${ICON_PATH}" \
  --osx-bundle-identifier "${BUNDLE_ID}" \
  --workpath "${BUILD_DIR}" \
  --distpath "${DIST_DIR}" \
  --collect-data docx \
  --hidden-import lxml.etree \
  --hidden-import lxml._elementpath \
  --exclude-module tkinter \
  --exclude-module matplotlib \
  --exclude-module scipy \
  --exclude-module pandas \
  --exclude-module numpy \
  --exclude-module pytest \
  --exclude-module PySide6.QtWebEngineCore \
  --exclude-module PySide6.QtWebEngineWidgets \
  --exclude-module PySide6.QtWebEngineQuick \
  --exclude-module PySide6.Qt3DCore \
  --exclude-module PySide6.Qt3DRender \
  --exclude-module PySide6.QtQuick \
  --exclude-module PySide6.QtQml \
  --exclude-module PySide6.QtMultimedia \
  --exclude-module PySide6.QtSql \
  --exclude-module PySide6.QtCharts \
  --exclude-module PySide6.QtPdf \
  "${ROOT_DIR}/app.py"

if [[ ! -d "${APP_PATH}" ]]; then
  echo "ERROR: Expected app bundle was not created at ${APP_PATH}" >&2
  exit 1
fi

echo "Packaging ${ZIP_PATH}..."
ditto -c -k --sequesterRsrc --keepParent "${APP_PATH}" "${ZIP_PATH}"

echo ""
echo "Successfully built:"
echo "  - ${APP_PATH}"
echo "  - ${ZIP_PATH}"
