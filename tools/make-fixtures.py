#!/usr/bin/env python3
"""Generate PriceBoardTestData.bas from fixtures/ (design 3, 6, 7). Never edit the .bas by hand.

Each fixtures/<name>.html is an extract; fixtures/<name>.expected is typed by hand
from the live page. For every real fixture the generator also makes 5 damaged copies
(price-now removed, description removed (fallback), description and title removed,
Registration row removed, mileage block removed) and, for ONE fixture, a copy with
its reg- tag changed. Damaged copies are stored as cuts of their real extract, so the
generated module stays small; their expected text is composed from the hand-typed
expected file of the real fixture.
"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))
import pieces

ROOT = Path(__file__).resolve().parent.parent
FIX = ROOT / "fixtures"
OUT = ROOT / "PriceBoardTestData.bas"
NOTICE = "name taken from the page title: check it"
MISMATCH = "reg on page does not match the page tag"
ORDER = ["price", "name", "reg", "mileage"]


def vb_str(s):
    """A VBA expression for s: ASCII only, quotes doubled, others as ChrW, LF as vbLf."""
    parts, cur = [], ""
    def flush():
        nonlocal cur
        if cur:
            parts.append('"' + cur + '"')
            cur = ""
    for ch in s:
        if ch == "\n":
            flush(); parts.append("vbLf")
        elif ch == '"':
            cur += '""'
        elif ord(ch) > 126 or (ord(ch) < 32):
            flush(); parts.append("ChrW(%d)" % ord(ch))
        else:
            cur += ch
        if len(cur) > 150:
            flush()
    flush()
    return " & ".join(parts) if parts else '""'


def vb_build(fn, text):
    lines = ["Private Function %s() As String" % fn, "    Dim s As String"]
    chunk = []
    for line in text.split("\n"):
        chunk.append(line)
    # one append per source line (each line may itself be split by vb_str)
    for i, line in enumerate(text.split("\n")):
        tail = "\n" if i < len(text.split("\n")) - 1 else ""
        lines.append("    s = s & " + vb_str(line + tail))
    lines += ["    %s = s" % fn, "End Function", ""]
    return lines


def parse_expected(path):
    d = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            d[k] = v
    return d


def dump(d, keys):
    return "\n".join("%s=%s" % (k, d[k]) for k in keys if k in d)


def problem_items(d):
    p = d.get("problem", "")
    if not p:
        return []
    assert p.startswith("Could not read: ") and p.endswith(".")
    return p[len("Could not read: "):-1].split(", ")


def sort_items(items):
    def key(it):
        for i, f in enumerate(ORDER):
            if it == f or (f == "reg" and it == MISMATCH):
                return i
        return 99
    return sorted(set(items), key=key)


def make_variant(base_html, base_exp, kind):
    found = pieces.find_pieces(base_html)
    def cut(name):
        s, e = found[name]
        e += 0
        # include the suffix text and the line break that follows the piece
        end = e
        suf = pieces.SUFFIX.get(name, "")
        if suf and base_html[end:end + len(suf)] == suf:
            end += len(suf)
        if base_html[end:end + 1] == "\n":
            end += 1
        return (s, end, "")
    exp = dict(base_exp)
    items = problem_items(base_exp)
    if kind == "no-price":
        cuts = [cut("price-now")]; items.append("price")
    elif kind == "no-description":
        cuts = [cut("description")]
        exp["name"] = base_exp["titlename"]; exp["notice"] = NOTICE
        if "line2" in exp:
            exp["line2"] = (exp["year"] + " " if exp.get("year") else "") + exp["name"]
    elif kind == "no-name-at-all":
        cuts = [cut("title"), cut("description")]; items.append("name")
    elif kind == "no-reg":
        cuts = [cut("registration")]; items.append("reg")
    elif kind == "no-mileage":
        cuts = [cut("mileage")]; items.append("mileage")
    elif kind == "tag-mismatch":
        s, e = found["body"]
        old = base_html[s:e]

        reg = old.split("reg-")[1].split('"')[0]
        new = old.replace("reg-" + reg, "reg-" + reg[:-1] + ("Z" if reg[-1] != "Z" else "Y"))
        cuts = [(s, e, new)]; items.append(MISMATCH)
    else:
        raise SystemExit("unknown kind " + kind)
    cuts.sort()
    if kind in ("no-price", "no-name-at-all", "no-reg", "no-mileage", "tag-mismatch"):
        for k in ("price", "year", "name", "reg", "mileage", "notice", "vatnote", "line1", "line2", "line3"):
            exp.pop(k, None)
        exp["problem"] = "Could not read: " + ", ".join(sort_items(items)) + "."
    else:  # fallback: reading stays good unless the base itself fails
        if items:
            for k in ("price", "year", "name", "reg", "mileage", "notice", "vatnote", "line1", "line2", "line3"):
                exp.pop(k, None)
            exp["problem"] = base_exp["problem"]
    return cuts, exp


def main():
    names = sorted(p.stem for p in FIX.glob("*.html"))
    if not names:
        raise SystemExit("no fixtures")
    keys = ["price", "vatnote", "year", "name", "notice", "reg", "mileage", "line1", "line2", "line3",
            "titlename", "problem"]
    reals = []
    for n in names:
        html = (FIX / (n + ".html")).read_text(encoding="utf-8")
        assert "\r" not in html
        exp = parse_expected(FIX / (n + ".expected"))
        reals.append((n, html, exp))
    entries = []   # (name, base index, cuts, expected dict)
    for i, (n, _, exp) in enumerate(reals):
        entries.append((n, i, None, exp))
    kinds = ["no-price", "no-description", "no-name-at-all", "no-reg", "no-mileage"]
    for i, (n, html, exp) in enumerate(reals):
        for k in kinds:
            cuts, e2 = make_variant(html, exp, k)
            entries.append(("%s [%s]" % (n, k), i, cuts, e2))
    # one reg-tag mismatch, on the first fixture
    cuts, e2 = make_variant(reals[0][1], reals[0][2], "tag-mismatch")
    entries.append(("%s [tag-mismatch]" % reals[0][0], 0, cuts, e2))

    out = ['Attribute VB_Name = "PriceBoardTestData"', "Option Explicit",
           "' GENERATED by tools/make-fixtures.py from fixtures/. Do not edit by hand.",
           "' %d real fixtures, %d entries in all (damaged copies are cuts of a real extract)." % (len(reals), len(entries)),
           "", "Public Function FixtureCount() As Long", "    FixtureCount = %d" % len(entries),
           "End Function", "", "Public Function RealFixtureCount() As Long",
           "    RealFixtureCount = %d" % len(reals), "End Function", ""]
    out += ["Public Function FixtureName(ByVal i As Long) As String", "    Select Case i"]
    for i, e in enumerate(entries):
        out.append("    Case %d: FixtureName = %s" % (i, vb_str(e[0])))
    out += ["    End Select", "End Function", ""]
    out += ["Public Function FixtureHtml(ByVal i As Long) As String", "    Select Case i"]
    for i, e in enumerate(entries):
        base = "Html%d()" % e[1]
        if e[2] is None:
            out.append("    Case %d: FixtureHtml = %s" % (i, base))
        else:
            expr = base
            # apply cuts from the last to the first so offsets stay valid
            for (s, en, rep) in sorted(e[2], reverse=True):
                expr = "Splice(%s, %d, %d, %s)" % (expr, s + 1, en - s, vb_str(rep))
            out.append("    Case %d: FixtureHtml = %s" % (i, expr))
    out += ["    End Select", "End Function", ""]
    out += ["Public Function FixtureExpected(ByVal i As Long) As String", "    Select Case i"]
    for i, e in enumerate(entries):
        out.append("    Case %d: FixtureExpected = %s" % (i, vb_str(dump(e[3], keys))))
    out += ["    End Select", "End Function", ""]
    out += ["' Replaces len characters of h from position start (1-based) with rep.",
            "Private Function Splice(ByVal h As String, ByVal start As Long, ByVal n As Long, ByVal rep As String) As String",
            "    Splice = Left$(h, start - 1) & rep & Mid$(h, start + n)", "End Function", ""]
    # stage 2 (design 7): list page extracts in fixtures/lists/<name>.html + .expected
    lists = sorted(p.stem for p in (FIX / "lists").glob("*.html"))
    out += ["Public Function ListPageCount() As Long", "    ListPageCount = %d" % len(lists),
            "End Function", ""]
    for fn, ext in (("ListPageName", None), ("ListPageHtml", ".html"), ("ListPageExpected", ".expected")):
        out += ["Public Function %s(ByVal i As Long) As String" % fn, "    Select Case i"]
        for i, n in enumerate(lists):
            val = n if ext is None else (FIX / "lists" / (n + ext)).read_text(encoding="utf-8").rstrip("\n")
            out.append("    Case %d: %s = %s" % (i, fn, vb_str(val)))
        out += ["    End Select", "End Function", ""]
    for i, (n, html, exp) in enumerate(reals):
        out += vb_build("Html%d" % i, html)
    OUT.write_text("\r\n".join(out) + "\r\n", encoding="ascii", newline="")
    print("wrote %s: %d real fixtures, %d entries" % (OUT.name, len(reals), len(entries)))


main()
