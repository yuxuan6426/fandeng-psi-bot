#!/usr/bin/env bash
set -euo pipefail
WORKSPACE_ROOT="$(cd "$(dirname "$0")/.." && pwd)"
APP_DIR="${WORKSPACE_ROOT}"
if [ -f "${WORKSPACE_ROOT}/app/server/index.ts" ]; then
  APP_DIR="${WORKSPACE_ROOT}/app"
fi
PORT="${BOT_PORT:-8801}"

if [ -f "${WORKSPACE_ROOT}/.env" ]; then
  set -a
  # shellcheck disable=SC1090
  source "${WORKSPACE_ROOT}/.env"
  set +a
fi

export FANDENG_PSI_BOT_WORKSPACE_ROOT="${WORKSPACE_ROOT}"
export BOT_WORKSPACE_ROOT="${WORKSPACE_ROOT}"
export OMB_DATA_DIR="${WORKSPACE_ROOT}/.runtime/fandeng-psi-bot-data"
export OMB_PORT="${PORT}"
export OMB_STATIC_DIR="${APP_DIR}/dist"
export BOT_ONLINE_SANDBOX="${BOT_ONLINE_SANDBOX:-0}"

mkdir -p "${OMB_DATA_DIR}"
cd "${APP_DIR}"
if [ "${OMB_DEV_TRUST_LOCAL_BROWSER:-0}" = "1" ] && [ -f "${APP_DIR}/server/index.ts" ]; then
  exec node --experimental-strip-types server/index.ts
elif [ -f "${APP_DIR}/dist-server/index.js" ]; then
  exec node "${APP_DIR}/dist-server/index.js"
else
  exec node --experimental-strip-types server/index.ts
fi
