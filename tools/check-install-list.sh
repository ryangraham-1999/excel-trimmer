#!/bin/bash
# Checks install.ps1's $modules list against the repo (price boards stage 1, step c):
# every PriceBoard*.bas file is listed, and every listed name exists as a file.
# Prints "INSTALL LIST PASS n modules" or "INSTALL LIST FAIL" and the problems.
set -u
HERE="$(cd "$(dirname "$0")/.." && pwd)"
LISTED="$(awk '/\$modules *= *@\(/{f=1} f{print} f&&/\)/{exit}' "$HERE/install.ps1" | grep -oE "'[^']+'" | tr -d "'")"
bad=0
[ -n "$LISTED" ] || { echo "INSTALL LIST FAIL: no \$modules list found in install.ps1"; exit 1; }
for f in "$HERE"/PriceBoard*.bas; do
  n="$(basename "$f")"
  echo "$LISTED" | grep -qx "$n" || { echo "FAIL: $n is in the repo but not in install.ps1"; bad=$((bad+1)); }
done
while read -r n; do
  [ -f "$HERE/$n" ] || { echo "FAIL: $n is in install.ps1 but not a file in the repo"; bad=$((bad+1)); }
done <<<"$LISTED"
cnt="$(echo "$LISTED" | wc -l)"
if [ "$bad" -eq 0 ]; then echo "INSTALL LIST PASS $cnt modules"; else echo "INSTALL LIST FAIL $bad problem(s)"; exit 1; fi
