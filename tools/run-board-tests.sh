#!/bin/bash
# Price board reader and layout checks in LibreOffice (VBA mode). Design section 6.
# usage: tools/run-board-tests.sh [canary]
# Prints ONE summary line: "BOARDS PASS n/n" or "BOARDS FAIL k of n" and up to 5 failing lines.
# With "canary": one check is wrong on purpose and must be reported as a failure.
set -u
HERE="$(cd "$(dirname "$0")/.." && pwd)"
WORK="$(mktemp -d)"
trap 'pkill -9 -f "UserInstallation=file://'"$WORK"'" 2>/dev/null; rm -rf "$WORK"' EXIT
python3 "$HERE/tools/make-fixtures.py" >/dev/null || { echo "BOARDS FAIL: make-fixtures.py failed"; exit 1; }
FN=BoardReaderChecksRun; [ "${1:-}" = canary ] && FN=BoardReaderChecksCanary
OUT="$(python3 -I "$HERE/tools/lo_run.py" "$WORK" "$FN" \
   "$HERE/PriceBoardReader.bas+$HERE/tools/BoardReaderChecks.bas" "$HERE/PriceBoardTestData.bas" 2>&1)"
echo "$OUT" | grep -E '^(BOARDS|FAIL)' || { echo "BOARDS FAIL: no result from LibreOffice"; echo "$OUT" | tail -5; exit 1; }
echo "$OUT" | grep -q '^BOARDS PASS' && exit 0 || exit 1
