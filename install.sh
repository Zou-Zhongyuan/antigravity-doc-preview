#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
TARGET_DIR="${HOME}/.gemini/config/plugins/doc-preview"

echo "Installing antigravity-doc-preview into ${TARGET_DIR}..."
mkdir -p "${TARGET_DIR}"

for item in plugin.json mcp_config.json package.json package-lock.json README.md LICENSE; do
  if [ -f "${SCRIPT_DIR}/${item}" ]; then
    cp "${SCRIPT_DIR}/${item}" "${TARGET_DIR}/"
  fi
done

for dir in assets rules skills scripts src; do
  if [ -d "${SCRIPT_DIR}/${dir}" ]; then
    rm -rf "${TARGET_DIR}/${dir}"
    cp -R "${SCRIPT_DIR}/${dir}" "${TARGET_DIR}/${dir}"
  fi
done

if [ -d "${SCRIPT_DIR}/dist" ]; then
  rm -rf "${TARGET_DIR}/dist"
  cp -R "${SCRIPT_DIR}/dist" "${TARGET_DIR}/dist"
fi

AGY_NODE="${HOME}/Library/Application Support/Antigravity/bin/agy-node"
if [ -x "${AGY_NODE}" ]; then
  export PATH="$(dirname "${AGY_NODE}"):${PATH}"
fi

cd "${TARGET_DIR}"
if command -v npm >/dev/null 2>&1; then
  npm ci --omit=dev || npm install --omit=dev
  if [ -f "scripts/build.mjs" ] && [ ! -f "dist/server.mjs" ]; then
    npm install
    npm run build
  fi
else
  echo "Warning: npm not found on PATH. Install Node.js 20+ and run 'npm ci && npm run build' inside ${TARGET_DIR}."
fi

echo "Done! Toggle doc-preview off/on in Antigravity Customizations (or restart Antigravity) to load the plugin."
