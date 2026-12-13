#!/usr/bin/env bash
set -euo pipefail
source "$(dirname -- "${BASH_SOURCE[0]}")/linux-common.sh"
prepare
"$PY" -m pip install --disable-pip-version-check 'pytest>=8,<10'
# Never read or alter the user's OAuth or checkpoints during tests.
TEST_DATA="$(mktemp -d)"
trap 'rm -rf -- "$TEST_DATA"' EXIT
export XDG_DATA_HOME="$TEST_DATA"
if [[ -n "${DISPLAY:-}${WAYLAND_DISPLAY:-}" ]]; then
    "$PY" -m pytest -q
elif command -v xvfb-run >/dev/null; then
    xvfb-run -a "$PY" -m pytest -q
else
    "$PY" -m pytest -q
fi
