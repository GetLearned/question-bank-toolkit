#!/usr/bin/env bash
set -euo pipefail
tool="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
if [[ ! -x "$tool/.venv/bin/qbank" ]]; then
    printf '请先运行 bash %q\n' "$tool/scripts/setup.sh" >&2
    exit 1
fi
exec "$tool/.venv/bin/qbank" "$@"
