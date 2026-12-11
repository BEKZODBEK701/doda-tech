#!/usr/bin/env bash
set -Eeuo pipefail
umask 077
cd -- "$(dirname -- "$0")"
PY=/opt/doda-tech-bot/.venv/bin/python
[[ -x "$PY" ]] || { echo 'Eski bot Python muhiti topilmadi.'; exit 1; }
exec "$PY" cloud_preview.py "$@"
