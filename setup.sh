#!/usr/bin/env sh
# cyppt one-shot setup for macOS / Linux.
#   git clone https://github.com/yuzisama224/cyppt && cd cyppt && sh setup.sh
# Extra arguments go to setup.py, e.g.  sh setup.sh --agents kimi-code-cli
set -e
ROOT="$(cd "$(dirname "$0")" && pwd)"
PY=""
for c in python3 python; do
  if command -v "$c" >/dev/null 2>&1 && "$c" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)'; then
    PY="$c"; break
  fi
done
[ -n "$PY" ] || { echo "Python 3.9+ not found." >&2; exit 1; }
command -v npx >/dev/null 2>&1 || { echo "Node.js (npx) not found. Install Node 18+ and re-run." >&2; exit 1; }
exec "$PY" "$ROOT/skills/cyppt/scripts/setup.py" --self "$ROOT" "$@"
