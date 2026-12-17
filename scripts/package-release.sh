#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
cd "${ROOT_DIR}"

VERSION="$(node -e "const fs = require('fs'); console.log(JSON.parse(fs.readFileSync('package.json','utf8')).version);")"
STAGE_PARENT="${ROOT_DIR}/release"
STAGE_DIR="${STAGE_PARENT}/antigravity-doc-preview"
ZIP_NAME="antigravity-doc-preview-v${VERSION}.zip"

npm run build

rm -rf "${STAGE_PARENT}"
mkdir -p "${STAGE_DIR}/dist" "${STAGE_DIR}/scripts"

cp plugin.json mcp_config.json package.json package-lock.json install.sh README.md LICENSE "${STAGE_DIR}/"
cp dist/app.html dist/server.mjs "${STAGE_DIR}/dist/"
cp scripts/doc_helper.py scripts/build.mjs "${STAGE_DIR}/scripts/"
cp -R assets rules skills src tests "${STAGE_DIR}/"
chmod +x "${STAGE_DIR}/install.sh"

cd "${STAGE_PARENT}"
zip -rq "${ZIP_NAME}" "antigravity-doc-preview"

if command -v sha256sum >/dev/null 2>&1; then
  sha256sum "${ZIP_NAME}" > SHA256SUMS.txt
else
  shasum -a 256 "${ZIP_NAME}" > SHA256SUMS.txt
fi

echo "Created ${STAGE_PARENT}/${ZIP_NAME} and ${STAGE_PARENT}/SHA256SUMS.txt"
cat "${STAGE_PARENT}/SHA256SUMS.txt"
