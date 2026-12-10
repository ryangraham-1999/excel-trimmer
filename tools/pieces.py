"""The pieces of a Shelbourne car page that a fixture keeps (design 7.1).

Shared by tools/take-extract.py (cuts an extract out of a saved page) and
tools/make-fixtures.py (finds a piece in an extract to make a damaged copy).
Every piece is found by its own marker, in page order.
"""
import re

D = re.DOTALL

# name -> (regex, optional suffix added to make the kept text well-formed)
PIECES = [
    ("body", re.compile(r'<body class="[^"]*?\b(reg-[A-Za-z0-9]+)\b[^"]*"[^>]*>')),
    ("title", re.compile(r'<h3>(?:(?!</h3>).)*?<span class="make">.*?</h3>', D)),
    ("price-now", re.compile(r'<div class="price-now">.*?</div>', D)),
    ("price-was", re.compile(r'<div class="price-was">.*?</div>', D)),
    ("description", re.compile(
        r'<div class="description module[^"]*"><div class="inner">\s*<p>.*?</p>\s*</div></div>', D)),
    ("registration", re.compile(
        r'<span class="label">Registration</span>\s*<span class="value">\s*'
        r'<span class="value__field">.*?</span>', D)),
    ("mileage", re.compile(
        r'<div class="[^"]*statistic-mileage"><div class="custom-html module icon"></div>'
        r'<div class="custom-html module value"><span class="value__field">.*?</span>', D)),
]
SUFFIX = {"registration": "</span>", "mileage": "</div></div>"}


def find_pieces(text):
    """Return {name: (start, end)} for each piece found in text (kept text = text[start:end] + SUFFIX)."""
    out = {}
    for name, rx in PIECES:
        m = rx.search(text)
        if m:
            out[name] = (m.start(), m.end())
    return out
