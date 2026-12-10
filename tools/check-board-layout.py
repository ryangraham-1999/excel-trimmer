#!/usr/bin/env python3
"""Static checks for the price board Word modules (design 8b, 6): LibreOffice cannot run
Word, so this proves that every layout constant of 4.6 is defined exactly once, in
PriceBoardLayout.bas, and that the Word and self-test modules take their values from
those names and hold no layout literal of their own.

usage: check-board-layout.py [canary]   prints "STATIC <fails> <checks>" then FAIL lines.
canary: a second definition of one constant is added in memory; it must be reported."""
import os, re, sys
here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
def src(n): return open(os.path.join(here, n), encoding="ascii", newline="").read().replace("\r\n", "\n")
files = {n: src(n) for n in ("PriceBoardLayout.bas", "PriceBoardWord.bas", "PriceBoardSelfTest.bas")}
if len(sys.argv) > 1 and sys.argv[1] == "canary":
    files["PriceBoardWord.bas"] += "\nPublic Const BOARD_PRICE_PT As Double = 61\n"
fails, n = [], 0
def check(ok, msg):
    global n
    n += 1
    if not ok: fails.append("FAIL " + msg)
consts = re.findall(r"^Public Const (BOARD_\w+)\b", files["PriceBoardLayout.bas"], re.M)
check(len(consts) >= 19, "layout block has %d constants, expected at least 19" % len(consts))
alltext = "\n".join(files.values())
for c in consts:
    defs = len(re.findall(r"\bConst " + c + r"\b", alltext))
    check(defs == 1, "%s defined %d times (want exactly once, in PriceBoardLayout.bas)" % (c, defs))
    used = len(re.findall(r"\b" + c + r"\b", alltext)) - 1
    check(used >= 1, "%s is never used" % c)
for f in ("PriceBoardWord.bas", "PriceBoardSelfTest.bas"):
    code = "\n".join(l.split("'")[0] for l in files[f].split("\n"))   # drop comments
    check("Calibri" not in code, f + " holds the font name itself")
    lit = re.findall(r"\.(Size|Color|TopMargin|BottomMargin|LeftMargin|RightMargin|SpaceBefore|SpaceAfter|PaperSize|Orientation|Alignment|VerticalAlignment)\s*=\s*(?!0\b)[\d(]", code)
    check(not lit, f + " sets a layout value from a literal: " + ",".join(lit))
    for m in re.finditer(r"RGB\(([^)]*)\)", code):
        ok = all(not re.fullmatch(r"\s*\d+\s*", a) for a in m.group(1).split(",")) or (f.endswith("SelfTest.bas") and m.group(1).replace(" ", "") == "0,0,255")
        check(ok, f + " has RGB(" + m.group(1) + ") with literal numbers")
print("STATIC %d %d" % (len(fails), n))
for l in fails[:5]: print(l)
sys.exit(1 if fails else 0)
