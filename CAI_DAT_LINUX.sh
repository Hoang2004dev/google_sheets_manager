#!/usr/bin/env bash
set -euo pipefail
source "$(dirname -- "${BASH_SOURCE[0]}")/linux-common.sh"
command -v apt-get >/dev/null || fail 'Script này dành cho Linux Mint/Ubuntu/Debian.'
sudo apt-get update
sudo apt-get install -y python3 python3-venv python3-tk xdg-utils ca-certificates fonts-dejavu-core binutils
prepare
printf '\nCài đặt xong. Chạy bash RUN.sh hoặc bash CAI_MENU.sh.\n'
