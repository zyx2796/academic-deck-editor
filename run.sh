#!/bin/sh
# POSIX sh entry, for a harness that only runs shell.
#
#   sh run.sh [input_dir] [output_dir] [work_dir]
#   defaults: /input  /app/output  /app/work
#
# Does exactly what `python3 main.py` does; see main.py for why the three stages
# are ordered this way.  No bash-isms: the execution image ships `sh`, and
# "${BASH_SOURCE[0]}" under `set -u` is a one-line way to never start at all.
HERE=$(cd "$(dirname "$0")" && pwd)
IN=${1:-/input}
OUT=${2:-/app/output}
WORK=${3:-/app/work}

PY=
for candidate in python3 python; do
  if command -v "$candidate" >/dev/null 2>&1; then PY=$candidate; break; fi
done
if [ -z "$PY" ]; then
  echo "run.sh: no python interpreter on PATH" >&2
  exit 3
fi

"$PY" "$HERE/main.py" "$IN" "$OUT" "$WORK"
code=$?
if [ -f "$OUT/result.json" ]; then
  exit 0
fi
exit "$code"
