#!/usr/bin/env bash
# Source from the launch scripts; never install system packages implicitly.
set -euo pipefail
ROOT="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
cd "$ROOT"
VENV="$ROOT/.venv-linux"
PY="$VENV/bin/python"
SYSTEM_PYTHON="${PYTHON_BIN:-/usr/bin/python3}"
fail() { printf 'Lỗi: %s\n' "$*" >&2; exit 1; }
build_native() {
    cargo build --release --locked --manifest-path "$ROOT/native/Cargo.toml" --target-dir "$ROOT/native/target"
}
prepare() (
    command -v "$SYSTEM_PYTHON" >/dev/null || fail 'Thiếu Python hệ thống. Chạy bash CAI_DAT_LINUX.sh.'
    "$SYSTEM_PYTHON" -c 'import sys, tkinter, venv; assert sys.version_info >= (3, 11)' || fail 'Cần Python >= 3.11 có Tk và venv. Chạy bash CAI_DAT_LINUX.sh.'
    if [[ ! -x "$PY" ]]; then
        "$SYSTEM_PYTHON" -m venv "$VENV" || fail 'Không tạo được venv. Chạy bash CAI_DAT_LINUX.sh.'
    fi
    "$PY" -c 'import tkinter' || fail 'Venv thiếu Tk. Kiểm tra python3-tk và phiên bản Python.'
    local digest previous attempt
    digest="$(sha256sum requirements.txt | cut -d ' ' -f1)"
    previous="$(cat "$VENV/.requirements_sha256" 2>/dev/null || true)"
    if [[ "$digest" != "$previous" ]] || ! "$PY" -c 'import googleapiclient.discovery, google_auth_oauthlib.flow, google_auth_httplib2, openpyxl, xlrd' >/dev/null 2>&1; then
        printf 'Đang cài thư viện Python (cần Internet lần đầu)...\n'
        # pip reports Ctrl+C as an installation error.
        trap 'exit 130' INT
        for attempt in 1 2 3; do
            if "$PY" -m pip install --disable-pip-version-check --timeout "${PIP_TIMEOUT:-60}" -r requirements.txt; then
                break
            fi
            if (( attempt == 3 )); then
                fail 'Không cài được thư viện Python sau 3 lần. Xem thông báo lỗi pip ở trên.'
            fi
            printf 'pip gặp lỗi. Thử lại sau 3 giây (lần %s/3)...\n' "$((attempt + 1))" >&2
            sleep 3
        done
        printf '%s\n' "$digest" > "$VENV/.requirements_sha256"
    fi
)
