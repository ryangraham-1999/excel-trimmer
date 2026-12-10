#!/usr/bin/env python3
"""Cut an extract out of ONE saved Shelbourne car page (design 7.1).

usage: take-extract.py saved-page.html fixtures/<short-name>.html

Keeps only: the body open tag cut down to its reg-XXXX class, the title h3, the
price-now and price-was blocks, the description block, the Registration row and
the mileage statistic, in page order. Nothing else is written. It reads a saved
file; it never fetches anything.
"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))
import pieces

src, dst = sys.argv[1], sys.argv[2]
text = Path(src).read_text(encoding="utf-8", errors="replace")
found = pieces.find_pieces(text)
parts = []
for name, (s, e) in sorted(found.items(), key=lambda kv: kv[1][0]):
    kept = text[s:e] + pieces.SUFFIX.get(name, "")
    if name == "body":
        reg = pieces.PIECES[0][1].search(text).group(1)
        kept = '<body class="%s">' % reg
    parts.append(kept)
Path(dst).write_text("\n".join(parts) + "\n", encoding="utf-8")
print("%s: kept %s; missing %s" % (dst, ",".join(n for n, _ in pieces.PIECES if n in found),
      ",".join(n for n, _ in pieces.PIECES if n not in found) or "none"))
