#!/bin/bash
# Price board checks (design section 6): reader and BoardLines checks in LibreOffice (VBA
# mode), a dry compile of the Word and self-test modules there, and a static check of the
# layout constants (tools/check-board-layout.py). The Word build itself needs Word: Ctrl+Shift+B.
# usage: tools/run-board-tests.sh [canary]
# Prints ONE summary line: "BOARDS PASS n/n" or "BOARDS FAIL k of n" and up to 5 failing lines.
# With "canary": checks are wrong on purpose and must be reported as failures.
set -u
HERE="$(cd "$(dirname "$0")/.." && pwd)"
WORK="$(mktemp -d)"
trap 'pkill -9 -f "UserInstallation=file://'"$WORK"'" 2>/dev/null; rm -rf "$WORK"' EXIT
python3 "$HERE/tools/make-fixtures.py" >/dev/null || { echo "BOARDS FAIL: make-fixtures.py failed"; exit 1; }
FN=BoardReaderChecksRun; [ "${1:-}" = canary ] && FN=BoardReaderChecksCanary
OUT="$(python3 -I "$HERE/tools/lo_run.py" "$WORK" "$FN" \
   "$HERE/PriceBoardReader.bas+$HERE/PriceBoardLayout.bas+$HERE/PriceBoardWord.bas+$HERE/PriceBoardSelfTest.bas+$HERE/PriceBoardFinder.bas+$HERE/PriceBoardSort.bas+$HERE/PriceBoardSince.bas+$HERE/tools/BoardReaderChecks.bas" \
   "$HERE/PriceBoardTestData.bas" "$HERE/PriceBoardNetFake.bas" "$HERE/PriceBoardNet.bas" "$HERE/PriceBoardCache.bas" 2>&1)"
LO="$(echo "$OUT" | grep -E '^(BOARDS|FAIL)')"
[ -n "$LO" ] || { echo "BOARDS FAIL: no result from LibreOffice (compile error in a board module?)"; echo "$OUT" | tail -5; exit 1; }
ST="$(python3 -I "$HERE/tools/check-board-layout.py" ${1:-})"
# LO line: "BOARDS PASS n/n" or "BOARDS FAIL k of n"; static line: "STATIC k n"
read -r lk ln <<<"$(echo "$LO" | head -1 | sed -E 's/^BOARDS PASS ([0-9]+)\/.*/0 \1/; s/^BOARDS FAIL ([0-9]+) of ([0-9]+).*/\1 \2/')"
read -r _ sk sn <<<"$(echo "$ST" | head -1)"
k=$((lk+sk)); n=$((ln+sn))
if [ "$k" -eq 0 ]; then echo "BOARDS PASS $n/$n"; exit 0; fi
echo "BOARDS FAIL $k of $n"
{ echo "$LO" | tail -n +2; echo "$ST" | tail -n +2; } | grep '^FAIL' | head -5
exit 1
