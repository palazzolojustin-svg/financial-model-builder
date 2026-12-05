"""Minimal PDF writer for plain "build notes" documents (standard library only).

Entry point: ``write_pdf(path, doc, created=None) -> {"pages": n, "bytes": size}``.

Document format (a plain dict; every key except ``blocks`` is optional)::

    {
      "title":    "Model Build Notes",   # top of page 1, footer of every page, /Title
      "subtitle": "4 December 2026",     # under the title
      "author":   "Analyst Name",        # /Author
      "blocks": [
        {"type": "h1", "text": "Section"},
        {"type": "h2", "text": "Sub-section"},
        {"type": "p", "text": "Wrapped text.\\nNew line.", "bold": False, "italic": False},
        {"type": "bullets", "items": ["one", "two"]},
        {"type": "kv", "rows": [["Label", "value"], ...]},
        {"type": "table",
         "columns": [{"title": "Driver", "width": 0.3, "align": "left"},
                     {"title": "FY27", "width": 0.1, "align": "right"}],
         "rows": [["text", "1.5"], ...]},   # widths are shares, normalised
        {"type": "rule"}, {"type": "space", "pts": 6}, {"type": "pagebreak"}
      ]
    }

Pages are US Letter portrait with 0.9 inch margins, set in the four standard
Times faces (WinAnsi encoding, nothing embedded). Line breaks use the real
advance widths of those faces. Any Unicode input is accepted: characters that
cp1252 cannot hold are replaced by an ASCII form (or "?") before measuring.
Unknown block types are skipped. Output is byte-for-byte reproducible for the
same document and ``created`` value.
"""
from __future__ import annotations

import unicodedata
import zlib
from datetime import datetime
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

PAGE_W, PAGE_H = 612.0, 792.0
MARGIN = 64.8                      # 0.9 inch
LEFT, RIGHT = MARGIN, PAGE_W - MARGIN
TEXT_W = RIGHT - LEFT
TOP, BOTTOM = PAGE_H - MARGIN, MARGIN
FOOTER_Y = 38.0

NAVY = (0x26 / 255, 0x37 / 255, 0x8C / 255)
BLACK = (0.0, 0.0, 0.0)
GREY_TEXT = (0.4, 0.4, 0.4)
GREY_RULE = (0.72, 0.72, 0.72)

ROMAN, BOLD, ITALIC, BOLD_ITALIC = 0, 1, 2, 3
FONT_NAMES = ("Times-Roman", "Times-Bold", "Times-Italic", "Times-BoldItalic")

BODY_SIZE, BODY_LEAD = 10.5, 14.0
TABLE_SIZE, TABLE_LEAD, CELL_PAD = 9.5, 11.5, 3.0
PARA_GAP, BULLET_GAP = 6.0, 3.0

# Advance widths (1/1000 em) for cp1252 codes 32..255, taken from the Adobe
# Core 14 AFM files; the five codes WinAnsi leaves undefined are 0.
_WIDTHS: Tuple[Tuple[int, ...], ...] = (
    # Times-Roman
    (
        250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278,
        500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444,
        921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722,
        556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500,
        333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500,
        500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541, 0,
        500, 0, 333, 500, 444, 1000, 500, 500, 333, 1000, 556, 333, 889, 0, 611, 0,
        0, 333, 333, 444, 444, 350, 500, 1000, 333, 980, 389, 333, 722, 0, 444, 722,
        250, 333, 500, 500, 500, 500, 200, 500, 333, 760, 276, 500, 564, 333, 760, 333,
        400, 564, 300, 300, 333, 500, 453, 250, 333, 300, 310, 500, 750, 750, 750, 444,
        722, 722, 722, 722, 722, 722, 889, 667, 611, 611, 611, 611, 333, 333, 333, 333,
        722, 722, 722, 722, 722, 722, 722, 564, 722, 722, 722, 722, 722, 722, 556, 500,
        444, 444, 444, 444, 444, 444, 667, 444, 444, 444, 444, 444, 278, 278, 278, 278,
        500, 500, 500, 500, 500, 500, 500, 564, 500, 500, 500, 500, 500, 500, 500, 500,
    ),
    # Times-Bold
    (
        250, 333, 555, 500, 500, 1000, 833, 278, 333, 333, 500, 570, 250, 333, 250, 278,
        500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 570, 570, 570, 500,
        930, 722, 667, 722, 722, 667, 611, 778, 778, 389, 500, 778, 667, 944, 722, 778,
        611, 778, 722, 556, 667, 722, 722, 1000, 722, 722, 667, 333, 278, 333, 581, 500,
        333, 500, 556, 444, 556, 444, 333, 500, 556, 278, 333, 556, 278, 833, 556, 500,
        556, 556, 444, 389, 333, 556, 500, 722, 500, 500, 444, 394, 220, 394, 520, 0,
        500, 0, 333, 500, 500, 1000, 500, 500, 333, 1000, 556, 333, 1000, 0, 667, 0,
        0, 333, 333, 500, 500, 350, 500, 1000, 333, 1000, 389, 333, 722, 0, 444, 722,
        250, 333, 500, 500, 500, 500, 220, 500, 333, 747, 300, 500, 570, 333, 747, 333,
        400, 570, 300, 300, 333, 556, 540, 250, 333, 300, 330, 500, 750, 750, 750, 500,
        722, 722, 722, 722, 722, 722, 1000, 722, 667, 667, 667, 667, 389, 389, 389, 389,
        722, 722, 778, 778, 778, 778, 778, 570, 778, 722, 722, 722, 722, 722, 611, 556,
        500, 500, 500, 500, 500, 500, 722, 444, 444, 444, 444, 444, 278, 278, 278, 278,
        500, 556, 500, 500, 500, 500, 500, 570, 500, 556, 556, 556, 556, 500, 556, 500,
    ),
    # Times-Italic
    (
        250, 333, 420, 500, 500, 833, 778, 214, 333, 333, 500, 675, 250, 333, 250, 278,
        500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 675, 675, 675, 500,
        920, 611, 611, 667, 722, 611, 611, 722, 722, 333, 444, 667, 556, 833, 667, 722,
        611, 722, 611, 500, 556, 722, 611, 833, 611, 556, 556, 389, 278, 389, 422, 500,
        333, 500, 500, 444, 500, 444, 278, 500, 500, 278, 278, 444, 278, 722, 500, 500,
        500, 500, 389, 389, 278, 500, 444, 667, 444, 444, 389, 400, 275, 400, 541, 0,
        500, 0, 333, 500, 556, 889, 500, 500, 333, 1000, 500, 333, 944, 0, 556, 0,
        0, 333, 333, 556, 556, 350, 500, 889, 333, 980, 389, 333, 667, 0, 389, 556,
        250, 389, 500, 500, 500, 500, 275, 500, 333, 760, 276, 500, 675, 333, 760, 333,
        400, 675, 300, 300, 333, 500, 523, 250, 333, 300, 310, 500, 750, 750, 750, 500,
        611, 611, 611, 611, 611, 611, 889, 667, 611, 611, 611, 611, 333, 333, 333, 333,
        722, 667, 722, 722, 722, 722, 722, 675, 722, 722, 722, 722, 722, 556, 611, 500,
        500, 500, 500, 500, 500, 500, 667, 444, 444, 444, 444, 444, 278, 278, 278, 278,
        500, 500, 500, 500, 500, 500, 500, 675, 500, 500, 500, 500, 500, 444, 500, 444,
    ),
    # Times-BoldItalic
    (
        250, 389, 555, 500, 500, 833, 778, 278, 333, 333, 500, 570, 250, 333, 250, 278,
        500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 570, 570, 570, 500,
        832, 667, 667, 667, 722, 667, 667, 722, 778, 389, 500, 667, 611, 889, 722, 722,
        611, 722, 667, 556, 611, 722, 667, 889, 667, 611, 611, 333, 278, 333, 570, 500,
        333, 500, 500, 444, 500, 444, 333, 500, 556, 278, 278, 500, 278, 778, 556, 500,
        500, 500, 389, 389, 278, 556, 444, 667, 500, 444, 389, 348, 220, 348, 570, 0,
        500, 0, 333, 500, 500, 1000, 500, 500, 333, 1000, 556, 333, 944, 0, 611, 0,
        0, 333, 333, 500, 500, 350, 500, 1000, 333, 1000, 389, 333, 722, 0, 389, 611,
        250, 389, 500, 500, 500, 500, 220, 500, 333, 747, 266, 500, 606, 333, 747, 333,
        400, 570, 300, 300, 333, 576, 500, 250, 333, 300, 300, 500, 750, 750, 750, 500,
        667, 667, 667, 667, 667, 667, 944, 667, 667, 667, 667, 667, 389, 389, 389, 389,
        722, 722, 722, 722, 722, 722, 722, 570, 722, 722, 722, 722, 722, 611, 611, 500,
        500, 500, 500, 500, 500, 500, 722, 444, 444, 444, 444, 444, 278, 278, 278, 278,
        500, 556, 500, 500, 500, 500, 500, 570, 500, 556, 556, 556, 556, 444, 500, 444,
    ),
)

_REPLACEMENTS = {
    "Δ": "Delta ", "∆": "Delta ", "→": "->", "←": "<-",
    "↔": "<->", "⇒": "=>", "−": "-", "‐": "-", "‑": "-",
    "‒": "-", "≥": ">=", "≤": "<=", "≠": "!=", "≈": "~",
    "­": "", "​": "", "‌": "", "‍": "", "﻿": "",
    "⁠": "",
}


def text_width(s: str, font: int, size: float) -> float:
    """Width in points of an already-sanitised string."""
    table = _WIDTHS[font]
    return sum(table[b - 32] for b in s.encode("cp1252") if b >= 32) * size / 1000.0


def sanitize(value: Any) -> str:
    """Turn any value into text that cp1252 can hold (newlines are kept)."""
    if value is None:
        return ""
    s = value if isinstance(value, str) else str(value)
    s = s.replace("\r\n", "\n").replace("\r", "\n").replace("\t", " ")
    out: List[str] = []
    for ch in s:
        if ch == "\n":
            out.append(ch)
        elif ch in _REPLACEMENTS:
            out.append(_REPLACEMENTS[ch])
        elif ord(ch) < 32 or ord(ch) == 127:
            out.append(" ")
        else:
            try:
                ch.encode("cp1252")
                out.append(ch)
                continue
            except UnicodeEncodeError:
                pass
            plain = "".join(c for c in unicodedata.normalize("NFKD", ch)
                            if not unicodedata.combining(c))
            try:
                plain.encode("cp1252")
                out.append(plain if plain else "?")
            except UnicodeEncodeError:
                out.append("?")
    return "".join(out)


def wrap(text: Any, font: int, size: float, width: float) -> List[str]:
    """Greedy wrap; ``\\n`` forces a break, spaces collapse, long words split."""
    lines: List[str] = []
    for raw in sanitize(text).split("\n"):
        words = [w for w in raw.split(" ") if w]
        cur = ""
        for word in words:
            if text_width(word, font, size) > width:
                if cur:
                    lines.append(cur)
                    cur = ""
                piece = ""
                for ch in word:
                    if piece and text_width(piece + ch, font, size) > width:
                        lines.append(piece)
                        piece = ""
                    piece += ch
                word = piece
            trial = word if not cur else cur + " " + word
            if text_width(trial, font, size) <= width:
                cur = trial
            else:
                lines.append(cur)
                cur = word
        lines.append(cur)
    while lines and lines[-1] == "":
        lines.pop()
    return lines


def _num(v: float) -> str:
    return ("%.2f" % v).rstrip("0").rstrip(".") or "0"


def _lit(s: str) -> bytes:
    """PDF literal string for sanitised text, in WinAnsi."""
    out = bytearray(b"(")
    for b in s.encode("cp1252"):
        if b in (40, 41, 92):
            out += b"\\" + bytes([b])
        elif b < 32 or b > 126:
            out += b"\\%03o" % b
        else:
            out.append(b)
    return bytes(out + b")")


def _info_string(s: str) -> bytes:
    """Document-info text string: ASCII literal, otherwise UTF-16BE hex."""
    s = "".join(c for c in s if c >= " " and c != "\x7f")
    if s.isascii():
        return _lit(s)
    return b"<" + (b"\xfe\xff" + s.encode("utf-16-be", "replace")).hex().upper().encode() + b">"


def _pdf_date(dt: datetime) -> str:
    out = dt.strftime("D:%Y%m%d%H%M%S")
    off = dt.utcoffset()
    if off is None:
        return out
    mins = int(off.total_seconds() // 60)
    if mins == 0:
        return out + "Z"
    sign = "+" if mins > 0 else "-"
    return out + "%s%02d'%02d'" % (sign, abs(mins) // 60, abs(mins) % 60)


def _text_op(x: float, top: float, lead: float, s: str, font: int, size: float,
             color: Tuple[float, ...] = BLACK, right: bool = False) -> str:
    """Content-stream operators for one line whose line box starts at ``top``."""
    if right:
        x -= text_width(s, font, size)
    base = top - (lead - size) / 2 - 0.78 * size
    return "BT %s rg /F%d %s Tf %s %s Td %s Tj ET" % (
        " ".join(_num(c) for c in color), font + 1, _num(size), _num(x), _num(base),
        _lit(s).decode("latin-1"))


class _Layout:
    """Cursor-based page layout; collects one content-stream list per page."""

    def __init__(self) -> None:
        self.pages: List[List[str]] = [[]]
        self.y = TOP
        self.fresh = True                      # nothing drawn on this page yet
        self.page_hook: Optional[Callable[[], None]] = None   # redraws a table header
        self.body_top: Optional[float] = None                 # top of table rows on this page

    # -- primitives ---------------------------------------------------
    def new_page(self) -> None:
        self.pages.append([])
        self.y, self.fresh = TOP, True
        if self.page_hook is not None:
            hook, self.page_hook = self.page_hook, None
            hook()
            self.page_hook = hook
            self.body_top = self.y

    def emit(self, op: str) -> None:
        self.pages[-1].append(op)
        self.fresh = False

    def room(self) -> float:
        return self.y - BOTTOM + 1e-6

    def text(self, x: float, top: float, lead: float, s: str, font: int, size: float,
             color: Tuple[float, ...] = BLACK, right: bool = False) -> None:
        if s:
            self.emit(_text_op(x, top, lead, s, font, size, color, right))

    def hline(self, y: float, width: float, color: Tuple[float, ...],
              x0: float = LEFT, x1: float = RIGHT) -> None:
        self.emit("%s RG %s w %s %s m %s %s l S" % (
            " ".join(_num(c) for c in color), _num(width), _num(x0), _num(y), _num(x1), _num(y)))

    # -- flowing text -------------------------------------------------
    def flow_lines(self, lines: Sequence[str], x: float, font: int, size: float, lead: float,
                   bullet_x: Optional[float] = None) -> None:
        """Place lines, breaking pages without leaving single orphan lines."""
        n, i = len(lines), 0
        while i < n:
            avail, rem = int(self.room() // lead), n - i
            if rem <= avail:
                k = rem
            else:
                k = avail
                if rem < 4 or k < 2:
                    k = 0
                elif rem - k < 2:
                    k = rem - 2
                if k == 0 and self.fresh:
                    k = max(1, avail)
            if k == 0:
                self.new_page()
                continue
            for j in range(k):
                top = self.y - j * lead
                if i == 0 and j == 0 and bullet_x is not None:
                    self.text(bullet_x, top, lead, "•", ROMAN, size)
                self.text(x, top, lead, lines[i + j], font, size)
            self.y -= k * lead
            i += k
            if i < n:
                self.new_page()

    def row(self, cells: Sequence[Tuple[float, float, List[str], int, str]], size: float,
            lead: float, vpad: float, hpad: float,
            rule: Optional[Tuple[float, Tuple[float, ...]]]) -> None:
        """One table/list row. cells = (x0, width, lines, font, align)."""
        total, i = max([len(c[2]) for c in cells] + [1]), 0
        while True:
            rem, avail = total - i, int((self.room() - 2 * vpad) // lead)
            if rem <= avail:
                k = rem
            elif i == 0 and not self.fresh and (self.body_top is None or self.y < self.body_top - 1e-6):
                self.new_page()
                continue
            else:
                k = max(1, avail)
            for x0, w, lines, font, align in cells:
                for j, s in enumerate(lines[i:i + k]):
                    top = self.y - vpad - j * lead
                    if align == "right":
                        self.text(x0 + w - hpad, top, lead, s, font, size, right=True)
                    elif align == "center":
                        self.text(x0 + (w - text_width(s, font, size)) / 2, top, lead, s, font, size)
                    else:
                        self.text(x0 + hpad, top, lead, s, font, size)
            self.y -= k * lead + 2 * vpad
            i += k
            if i >= total:
                if rule:
                    self.hline(self.y, rule[0], rule[1])
                return
            self.new_page()


def _font_for(block: Dict[str, Any]) -> int:
    return (1 if block.get("bold") else 0) + (2 if block.get("italic") else 0)


def _first_chunk(blocks: List[Any], i: int) -> float:
    """Height that must stay together with a heading placed just before block i."""
    if i >= len(blocks) or not isinstance(blocks[i], dict):
        return 0.0
    b, t = blocks[i], blocks[i].get("type")
    if t == "p":
        n = len(wrap(b.get("text"), _font_for(b), BODY_SIZE, TEXT_W))
        return (n if n < 4 else 2) * BODY_LEAD
    if t == "bullets" and isinstance(b.get("items"), (list, tuple)) and b["items"]:
        n = len(wrap(b["items"][0], ROMAN, BODY_SIZE, TEXT_W - 22))
        return (n if n < 4 else 2) * BODY_LEAD
    if t == "kv":
        return 2 * BODY_LEAD
    if t == "table":
        return 2 * TABLE_LEAD + 6 * CELL_PAD
    if t in ("h1", "h2"):
        size, lead, before, after = _HEADINGS[t]
        n = len(wrap(b.get("text"), BOLD, size, TEXT_W))
        return before + n * lead + after + _first_chunk(blocks, i + 1)
    return 14.0 if t in ("rule", "space") else 0.0


_HEADINGS = {"h1": (13.0, 16.0, 16.0, 4.0), "h2": (11.0, 14.0, 9.0, 2.0)}


def _heading(lay: _Layout, blocks: List[Any], i: int) -> None:
    b = blocks[i]
    size, lead, before, after = _HEADINGS[b["type"]]
    lines = wrap(b.get("text"), BOLD, size, TEXT_W)
    if not lines:
        return
    need = before + len(lines) * lead + after + min(_first_chunk(blocks, i + 1), TOP - BOTTOM)
    if not lay.fresh and lay.room() < need:
        lay.new_page()
    if not lay.fresh:
        lay.y -= before
    for j, s in enumerate(lines):
        lay.text(LEFT, lay.y - j * lead, lead, s, BOLD, size, NAVY if b["type"] == "h1" else BLACK)
    lay.y -= len(lines) * lead + after
    lay.fresh = False


def _table(lay: _Layout, b: Dict[str, Any]) -> None:
    cols = [c if isinstance(c, dict) else {"title": c} for c in (b.get("columns") or [])]
    if not cols:
        return
    weights = []
    for c in cols:
        try:
            w = float(c.get("width", 1))
        except (TypeError, ValueError):
            w = 1.0
        weights.append(w if w > 0 else 1.0)
    xs, x = [], LEFT
    for w in weights:
        xs.append(x)
        x += TEXT_W * w / sum(weights)
    widths = [xs[k + 1] - xs[k] if k + 1 < len(xs) else RIGHT - xs[k] for k in range(len(xs))]
    aligns = [str(c.get("align", "left")).lower() for c in cols]

    def cells(values: Sequence[Any], font: int) -> List[Tuple[float, float, List[str], int, str]]:
        return [(xs[k], widths[k],
                 wrap(values[k] if k < len(values) else "", font, TABLE_SIZE, widths[k] - 2 * CELL_PAD),
                 font, aligns[k]) for k in range(len(cols))]

    header = cells([c.get("title", "") for c in cols], BOLD)
    rows = [r if isinstance(r, (list, tuple)) else [r] for r in (b.get("rows") or [])]

    def draw_header() -> None:
        lay.row(header, TABLE_SIZE, TABLE_LEAD, CELL_PAD, CELL_PAD, (0.8, NAVY))

    hh = max(len(c[2]) for c in header) * TABLE_LEAD + 2 * CELL_PAD
    first = 0.0
    if rows:
        first = min(max(len(c[2]) for c in cells(rows[0], ROMAN)) * TABLE_LEAD + 2 * CELL_PAD, 120.0)
    if not lay.fresh and lay.room() < hh + first:
        lay.new_page()
    draw_header()
    lay.body_top, lay.page_hook = lay.y, draw_header
    for r in rows:
        lay.row(cells(r, ROMAN), TABLE_SIZE, TABLE_LEAD, CELL_PAD, CELL_PAD, (0.3, GREY_RULE))
    lay.body_top = lay.page_hook = None
    lay.y -= PARA_GAP


def _layout(doc: Dict[str, Any]) -> _Layout:
    lay = _Layout()
    title, subtitle = doc.get("title"), doc.get("subtitle")
    for s, font, size, lead, color in ((title, BOLD, 18.0, 22.0, NAVY), (subtitle, ROMAN, 11.0, 15.0, GREY_TEXT)):
        for line in wrap(s, font, size, TEXT_W):
            lay.text(LEFT, lay.y, lead, line, font, size, color)
            lay.y -= lead
            lay.fresh = False
    if not lay.fresh:
        lay.y -= 4
        lay.hline(lay.y, 1.2, NAVY)
        lay.y -= 12
    blocks = [b for b in (doc.get("blocks") or [])]
    for i, b in enumerate(blocks):
        if not isinstance(b, dict):
            continue
        t = b.get("type")
        if t in _HEADINGS:
            _heading(lay, blocks, i)
        elif t == "p":
            lines = wrap(b.get("text"), _font_for(b), BODY_SIZE, TEXT_W)
            if lines:
                lay.flow_lines(lines, LEFT, _font_for(b), BODY_SIZE, BODY_LEAD)
                lay.y -= PARA_GAP
        elif t == "bullets":
            for item in (b.get("items") or []):
                lines = wrap(item, ROMAN, BODY_SIZE, TEXT_W - 22)
                if lines:
                    lay.flow_lines(lines, LEFT + 22, ROMAN, BODY_SIZE, BODY_LEAD, bullet_x=LEFT + 8)
                    lay.y -= BULLET_GAP
            lay.y -= PARA_GAP - BULLET_GAP
        elif t == "kv":
            label_w = TEXT_W * 0.28
            for r in (b.get("rows") or []):
                r = r if isinstance(r, (list, tuple)) else [r]
                lab = wrap(r[0] if r else "", BOLD, BODY_SIZE, label_w - 8)
                val = wrap(r[1] if len(r) > 1 else "", ROMAN, BODY_SIZE, TEXT_W - label_w)
                lay.row([(LEFT, label_w, lab, BOLD, "left"), (LEFT + label_w, TEXT_W - label_w, val, ROMAN, "left")],
                        BODY_SIZE, BODY_LEAD, 1.5, 0.0, None)
            lay.y -= PARA_GAP
        elif t == "table":
            _table(lay, b)
        elif t == "rule":
            if not lay.fresh:
                lay.y -= 4
                lay.hline(lay.y, 0.5, GREY_RULE)
                lay.y -= 6
        elif t == "space":
            try:
                pts = max(0.0, float(b.get("pts", 6)))
            except (TypeError, ValueError):
                pts = 6.0
            if not lay.fresh:
                lay.y -= pts
                if lay.y < BOTTOM:
                    lay.new_page()
        elif t == "pagebreak":
            if not lay.fresh:
                lay.new_page()
    if len(lay.pages) > 1 and lay.fresh:
        lay.pages.pop()
    return lay


def _footers(lay: _Layout, title: str) -> None:
    n = len(lay.pages)
    for k, ops in enumerate(lay.pages, 1):
        right = "Page %d of %d" % (k, n)
        room = TEXT_W - text_width(right, ROMAN, 8.5) - 18
        left = title
        while left and text_width(left, ROMAN, 8.5) > room:
            left = left[:-1]
        if left:
            ops.append(_text_op(LEFT, FOOTER_Y + 4, 8.5, left, ROMAN, 8.5, GREY_TEXT))
        ops.append(_text_op(RIGHT, FOOTER_Y + 4, 8.5, right, ROMAN, 8.5, GREY_TEXT, True))


def write_pdf(path: str, doc: dict, created: "Optional[datetime]" = None) -> dict:
    """Render ``doc`` (see module docstring) to ``path``; returns page and byte counts."""
    doc = doc if isinstance(doc, dict) else {}
    lay = _layout(doc)
    _footers(lay, sanitize(doc.get("title")).replace("\n", " "))
    npages = len(lay.pages)
    objs: Dict[int, bytes] = {
        1: b"<< /Type /Catalog /Pages 2 0 R >>",
        2: ("<< /Type /Pages /Count %d /Kids [%s] >>" % (
            npages, " ".join("%d 0 R" % (8 + 2 * k) for k in range(npages)))).encode(),
    }
    for f, name in enumerate(FONT_NAMES):
        objs[3 + f] = ("<< /Type /Font /Subtype /Type1 /BaseFont /%s /Encoding /WinAnsiEncoding >>" % name).encode()
    info = b"<< /Title " + _info_string(str(doc.get("title") or ""))
    if doc.get("author"):
        info += b" /Author " + _info_string(str(doc["author"]))
    info += b" /CreationDate (" + _pdf_date(created or datetime.now()).encode() + b") >>"
    objs[7] = info
    for k, ops in enumerate(lay.pages):
        data = zlib.compress("\n".join(ops).encode("latin-1"), 9)
        objs[8 + 2 * k] = ("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents %d 0 R "
                           "/Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R >> >> >>"
                           % (9 + 2 * k)).encode()
        objs[9 + 2 * k] = (b"<< /Length %d /Filter /FlateDecode >>\nstream\n" % len(data)) + data + b"\nendstream"
    out = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets: Dict[int, int] = {}
    for num in sorted(objs):
        offsets[num] = len(out)
        out += b"%d 0 obj\n" % num + objs[num] + b"\nendobj\n"
    xref = len(out)
    size = max(objs) + 1
    out += b"xref\n0 %d\n0000000000 65535 f \n" % size
    for num in range(1, size):
        out += b"%010d 00000 n \n" % offsets[num]
    out += b"trailer\n<< /Size %d /Root 1 0 R /Info 7 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (size, xref)
    with open(path, "wb") as fh:
        fh.write(out)
    return {"pages": npages, "bytes": len(out)}
