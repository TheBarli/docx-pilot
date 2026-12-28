#!/usr/bin/env bash
set -euo pipefail

HOST="${LO_UNO_HOST:-127.0.0.1}"
PORT="${LO_UNO_PORT:-2002}"
SOFFICE_BIN="$(command -v soffice || command -v libreoffice || true)"

if [[ -z "${SOFFICE_BIN}" ]]; then
  echo "Error: libreoffice/soffice not found in PATH." >&2
  exit 1
fi

ACCEPT_ARG="socket,host=${HOST},port=${PORT};urp;StarOffice.ServiceManager"
exec "${SOFFICE_BIN}" --writer --accept="${ACCEPT_ARG}" "$@"
