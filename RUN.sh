#!/usr/bin/env bash
set -euo pipefail
source "$(dirname -- "${BASH_SOURCE[0]}")/linux-common.sh"
[[ -n "${DISPLAY:-}${WAYLAND_DISPLAY:-}" ]] || fail 'Cần phiên desktop có màn hình để chạy ứng dụng Tkinter.'
prepare
exec "$PY" "$ROOT/app.py" "$@"
