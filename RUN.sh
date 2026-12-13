#!/usr/bin/env bash
set -euo pipefail
source "$(dirname -- "${BASH_SOURCE[0]}")/linux-common.sh"
[[ -n "${DISPLAY:-}${WAYLAND_DISPLAY:-}" ]] || fail 'Cần phiên desktop có màn hình để chạy ứng dụng Tkinter.'
prepare
if command -v cargo >/dev/null && ! build_native; then
    printf 'Không build được trình quét Rust. Sẽ dùng trình đọc Excel tương thích nếu cần.\n' >&2
fi
exec "$PY" "$ROOT/app.py" "$@"
