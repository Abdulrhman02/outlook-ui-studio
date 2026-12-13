#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
VERSION="$(node -p "require('${ROOT_DIR}/manifest.json').version")"
OUT_DIR="${ROOT_DIR}/dist"
OUT_ZIP="${OUT_DIR}/outlook-ui-studio-v${VERSION}.zip"

mkdir -p "${OUT_DIR}"
rm -f "${OUT_ZIP}"

cd "${ROOT_DIR}"
zip -r -q "${OUT_ZIP}" manifest.json src icons LICENSE -x "*.DS_Store"

echo "Packaged: ${OUT_ZIP}"
unzip -l "${OUT_ZIP}"
