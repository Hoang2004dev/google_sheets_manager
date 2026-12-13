#!/usr/bin/env bash
set -euo pipefail
source "$(dirname -- "${BASH_SOURCE[0]}")/linux-common.sh"
command -v cargo >/dev/null || fail 'Cần Rust stable (cargo) để đóng gói trình quét Excel.'
build_native
prepare
"$PY" -m pip install --disable-pip-version-check 'pyinstaller>=6.12,<7'
"$PY" -m PyInstaller --noconfirm --clean --onedir --windowed --name ExcelSheetsManager --distpath "$ROOT/dist-linux" --workpath "$ROOT/build-linux" --collect-all googleapiclient --collect-all google_auth_oauthlib --collect-data certifi --hidden-import xlrd --add-binary "$ROOT/native/target/release/excel-scan:." app.py
printf '\nBản Linux: %s/dist-linux/ExcelSheetsManager/ExcelSheetsManager\nGiữ nguyên toàn bộ thư mục onedir khi phân phối.\n' "$ROOT"
