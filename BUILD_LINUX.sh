#!/usr/bin/env bash
set -euo pipefail
source "$(dirname -- "${BASH_SOURCE[0]}")/linux-common.sh"
prepare
"$PY" -m pip install --disable-pip-version-check 'pyinstaller>=6.12,<7'
"$PY" -m PyInstaller --noconfirm --clean --onedir --windowed --name ExcelSheetsManager --distpath "$ROOT/dist-linux" --workpath "$ROOT/build-linux" --collect-all googleapiclient --collect-all google_auth_oauthlib --collect-data certifi --hidden-import xlrd app.py
printf '\nBản Linux: %s/dist-linux/ExcelSheetsManager/ExcelSheetsManager\nGiữ nguyên toàn bộ thư mục onedir khi phân phối.\n' "$ROOT"
