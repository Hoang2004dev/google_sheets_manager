#!/usr/bin/env bash
set -euo pipefail
source "$(dirname -- "${BASH_SOURCE[0]}")/linux-common.sh"
prepare
"$PY" "$ROOT/desktop_entry.py" "$ROOT"
printf 'Đã thêm Excel Sheets Manager vào Menu. Không di chuyển thư mục project sau khi cài menu (hoặc chạy lại script).\n'
