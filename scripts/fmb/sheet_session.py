"""The part of an Excel session that `verify` and `cases` use, for a computer that has no Excel.

    with open_session(path) as xl:
        xl.app.CalculateFullRebuild(); xl.save()

open_session gives an ExcelSession on Windows and a SheetSession elsewhere. A SheetSession answers to the
same names (Worksheets, UsedRange, Range, Value2, CircularReference ...), works the formulas out with
calc.py, and saves the way ExcelSession does: on a copy, which takes the original's place in one step.
A session that fails, or that meets something it cannot calculate, leaves the original as it was.

A saved workbook carries its numbers: each result is written into the value of its cell in the finished
file, a cell typed by the session is written with what was typed, and nothing else in the file is touched, so
formulas, styles, validations, conditional formats, groups, notes and the what-if table stay as they were.
The workbook also asks Excel to calculate it afresh when it is opened, so on the analyst's computer every
figure is Excel's own.
"""
from __future__ import annotations

import os
import re
import shutil
import sys
import tempfile
import time
import zipfile
from copy import copy
from pathlib import Path
from typing import Callable, Dict, List, NamedTuple, Optional
from xml.etree import ElementTree
from xml.parsers import expat

from openpyxl import load_workbook
from openpyxl.styles.colors import Color
from openpyxl.utils import column_index_from_string, get_column_letter

from .calc import Calculator, Error

ENGINE = "the skill's own calculator (there is no Excel on this machine)"
# what Excel hands back for a cell that shows an error
ERROR_NUMBERS = {"#NULL!": -2146826288, "#DIV/0!": -2146826281, "#VALUE!": -2146826273, "#REF!": -2146826265,
                 "#NAME?": -2146826259, "#NUM!": -2146826252, "#N/A": -2146826246}


def uses_excel() -> bool:
    """Excel on Windows, the calculator elsewhere. FMB_ENGINE=python takes the calculator on Windows too, for the tests."""
    return sys.platform.startswith("win") and os.environ.get("FMB_ENGINE") != "python"


def open_session(path: str, read_only: bool = False):
    if uses_excel():
        from .excel import ExcelSession
        return ExcelSession(path, read_only=read_only)
    return SheetSession(path, read_only=read_only)


# ------------------------------------------------------------------ the workbook as verify and cases see it

class _Font:
    def __init__(self, session, cell):
        self._session, self._cell = session, cell

    def _set(self, **change):
        font = copy(self._cell.font)
        for k, v in change.items():
            setattr(font, k, v)
        self._session.keep(self._cell)
        self._cell.font = font

    @property
    def Bold(self) -> bool:
        return bool(self._cell.font.b)

    @Bold.setter
    def Bold(self, on):
        self._set(b=bool(on))

    @property
    def Color(self) -> int:
        colour = self._cell.font.color
        rgb = colour.rgb if colour is not None and colour.type == "rgb" else "FF000000"
        return int(rgb[6:8] + rgb[4:6] + rgb[2:4], 16)

    @Color.setter
    def Color(self, bgr: int):                         # Excel counts blue-green-red
        self._set(color=Color(rgb=f"FF{bgr & 0xFF:02X}{bgr >> 8 & 0xFF:02X}{bgr >> 16 & 0xFF:02X}"))


class _Range:
    """One cell, with what the two steps do to it."""

    def __init__(self, session, ws, a1: str):
        self._session, self._ws, self._cell = session, ws, ws[a1.replace("$", "")]

    @property
    def Value2(self):
        return self._session.figure(self._ws, self._cell.row, self._cell.column)

    @Value2.setter
    def Value2(self, v):
        self._session.put(self._cell, v)

    @property
    def HasFormula(self) -> bool:
        return self._cell.data_type == "f"

    @property
    def Formula(self) -> str:
        v = self._cell.value
        return "" if v is None else str(v)

    @Formula.setter
    def Formula(self, v):
        was = self._session.before(self._cell)
        if was is not None and not str(v).startswith("=") and str(was) == str(v):
            v = was                                    # the typed figure goes back as the number it was, not as a text
        self._session.put(self._cell, v)

    def ClearContents(self):
        self._session.put(self._cell, None)

    @property
    def Font(self):
        return _Font(self._session, self._cell)


class _UsedRange:
    Row = Column = 1

    def __init__(self, session, ws):
        self._session, self._ws = session, ws

    @property
    def Value2(self):
        rows, cols = self._ws.max_row, self._ws.max_column
        return tuple(tuple(self._session.figure(self._ws, r, c) for c in range(1, cols + 1)) for r in range(1, rows + 1))


class _Address:
    def __init__(self, cells: List[str]):
        self.Address = ",".join(cells)


class _Sheet:
    def __init__(self, session, ws):
        self._session, self._ws, self.Name = session, ws, ws.title

    @property
    def UsedRange(self):
        return _UsedRange(self._session, self._ws)

    def Range(self, a1: str):
        return _Range(self._session, self._ws, a1)

    @property
    def CircularReference(self) -> Optional[_Address]:
        """The cells of this sheet that are on a circular reference, None when there are none."""
        mine = [c.split("!")[-1] for ring in self._session.calculator().loops for c in ring if c.rsplit("!", 1)[0] == self.Name]
        return _Address(mine) if mine else None


class _Sheets:
    def __init__(self, session):
        self._session = session

    def __call__(self, name: str):
        for ws in self._session.book.worksheets:
            if ws.title.lower() == name.lower():
                return _Sheet(self._session, ws)
        raise KeyError(f"there is no sheet {name!r} in {Path(self._session.path).name}")

    def __iter__(self):
        return iter([_Sheet(self._session, ws) for ws in self._session.book.worksheets])


class _Book:
    def __init__(self, session):
        self.Worksheets = _Sheets(session)


class _App:
    def __init__(self, session):
        self._session = session

    def CalculateFullRebuild(self):
        self._session.calculator(afresh=True)


# ------------------------------------------------------------------ the session

class SheetSession:
    """ExcelSession's counterpart: `.app` and `.wb` offer what verify and cases ask of Excel, nothing more."""

    def __init__(self, path: str, timeout: float = 90.0, read_only: bool = False):
        self.path = str(Path(path).resolve())
        self.read_only = read_only
        self.book = None
        self.app = None
        self.wb = None
        self._dir = None
        self._calculator: Optional[Calculator] = None
        self._was: Dict[tuple, tuple] = {}             # what a changed cell held when the workbook was opened
        self._saved = None

    def __enter__(self):
        name = Path(self.path).name
        if not os.path.isfile(self.path):
            raise RuntimeError(f"there is no workbook at {self.path}")
        if not self.read_only:
            try:
                with open(self.path, "r+b"):
                    pass
            except PermissionError:
                raise RuntimeError(f"{name} cannot be written: it is open in another program or is marked read-only") from None
        self.book = load_workbook(self.path)
        self.app, self.wb = _App(self), _Book(self)
        return self

    def __exit__(self, exc_type, exc, tb):
        self.close()

    # ---- cells
    def calculator(self, afresh: bool = False) -> Calculator:
        if afresh or self._calculator is None:
            self._calculator = Calculator(self.book).calculate()
        return self._calculator

    def figure(self, ws, row: int, col: int):
        """A cell's value the way Excel hands it back: an error as its number, a date as its day number."""
        v = self.calculator().value(ws.title, row, col)
        return ERROR_NUMBERS[v.code] if isinstance(v, Error) else v

    def keep(self, cell):
        self._was.setdefault((cell.parent.title, cell.row, cell.column), (cell.value, copy(cell._style)))

    def before(self, cell):
        return self._was.get((cell.parent.title, cell.row, cell.column), (cell.value,))[0]

    def put(self, cell, v):
        self.keep(cell)
        cell.value = v
        self._calculator = None                        # the next figure asked for is worked out with the change in it

    def typed(self) -> Dict[str, dict]:
        """The cells that differ from the file that was opened, by sheet. A stand-in figure that was put in
        and taken out again is not among them."""
        out: Dict[str, dict] = {}
        for (title, row, col), (value, style) in self._was.items():
            cell = self.book[title].cell(row, col)
            restyled = cell._style != style
            if cell.value == value and type(cell.value) is type(value) and not restyled:
                continue
            if cell.data_type == "f":
                raise RuntimeError(f"{title}!{cell.coordinate}: only typed figures and texts can be written here, not formulas")
            colour = cell.font.color
            look = (bool(cell.font.b), colour.rgb if colour is not None and colour.type == "rgb" else None) if restyled else None
            out.setdefault(title, {})[(row, col)] = _Entry(cell.value, True, look)
        return out

    # ---- saving
    def save(self):
        """Write the workbook with every result in its cell, as a copy; closing the session puts it in place."""
        if self.read_only:
            raise RuntimeError(f"{Path(self.path).name} was opened to be read only")
        self._dir = self._dir or tempfile.mkdtemp()
        work = os.path.join(self._dir, Path(self.path).name)
        write_figures(self.path, work, self.calculator(), self.typed())
        self._saved = work

    def close(self):
        saved, self._saved = self._saved, None
        self.book = self.app = self.wb = self._calculator = None
        try:
            if saved:
                self._put_back(saved)
        finally:
            if self._dir:
                shutil.rmtree(self._dir, ignore_errors=True)
            self._dir = None

    def _put_back(self, work: str):
        """The saved copy takes the original's place in one step: written beside it first, then renamed over it."""
        name = Path(self.path).name
        with zipfile.ZipFile(work) as z:
            if z.testzip() is not None:
                raise RuntimeError(f"the new copy of {name} is damaged, so {name} was left as it was")
        fd, tmp = tempfile.mkstemp(suffix=".tmp", dir=str(Path(self.path).parent))
        os.close(fd)
        try:
            shutil.copyfile(work, tmp)
            shutil.copymode(self.path, tmp)            # a file made by mkstemp is private to its owner
            for i in range(20):                        # another program may hold the file for a moment
                try:
                    os.replace(tmp, self.path)
                    return
                except PermissionError:
                    if i == 19:
                        raise RuntimeError(f"{name} could not be replaced with the saved copy: it is open in another program") from None
                    time.sleep(0.5)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)


# ------------------------------------------------------------------ results into the finished file

_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_OFFICE_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


class _Entry(NamedTuple):
    """What goes into a cell of the file: a formula's result, or something typed in place of what was there."""
    value: object
    typed: bool = False
    look: Optional[tuple] = None                       # (bold, colour) of a cell whose font was changed


def _tag_end(data: bytes, start: int) -> int:
    """Just past the > that ends the tag at `start`; a > inside an attribute's quotes does not count."""
    end = data.index(b">", start) + 1
    while data.count(b'"', start, end) % 2 or (b"'" in data[start:end] and re.sub(rb'"[^"]*"', b"", data[start:end]).count(b"'") % 2):
        end = data.index(b">", end) + 1
    return end


def _walk(data: bytes, on_start: Callable, on_end: Callable):
    """The elements of an XML part with the place of each in the bytes: on_start(name, attributes, start, end of
    the opening tag), on_end(name, start of the closing tag, end). Names come without their namespace prefix."""
    parser = expat.ParserCreate()
    opened: List[tuple] = []

    def start(name, attrs):
        at = parser.CurrentByteIndex
        end = _tag_end(data, at)
        opened.append((end, data[end - 2:end] == b"/>"))
        on_start(name.split(":")[-1], attrs, at, end)

    def finish(name):
        end, empty = opened.pop()
        at = end if empty else parser.CurrentByteIndex
        on_end(name.split(":")[-1], at, end if empty else _tag_end(data, at))

    parser.StartElementHandler, parser.EndElementHandler = start, finish
    parser.Parse(data, True)


def _spliced(data: bytes, changes: List[tuple]) -> bytes:
    """The bytes with each (from, to, new) put in; the changes come in the order of the file."""
    out, i = [], 0
    for a, b, new in changes:
        out += [data[i:a], new]
        i = b
    return b"".join(out + [data[i:]])


def _xml_text(s: str) -> bytes:
    s = re.sub(r"_x(?=[0-9A-Fa-f]{4}_)", "_x005F_x", s)                      # a text that looks like Excel's own escape
    s = re.sub("[\x00-\x08\x0b-\x1f]", lambda m: f"_x{ord(m.group(0)):04X}_", s)
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").encode("utf-8")


def _written(v) -> tuple:
    """(the t attribute, the text of the value) of a cell; both None for a cell that shows nothing."""
    if v is None:
        return None, None
    if isinstance(v, bool):
        return b"b", b"1" if v else b"0"
    if isinstance(v, Error):
        return b"e", v.code.encode()
    if isinstance(v, str):
        return b"str", _xml_text(v)
    v = float(v)
    return None, (str(int(v)) if v == int(v) and abs(v) < 1e15 else repr(v)).encode()


def _with_attribute(tag: bytes, name: bytes, value: Optional[bytes]) -> bytes:
    """An opening tag with one attribute set, or taken out."""
    tag = re.sub(rb"\s" + name + rb"""\s*=\s*(?:"[^"]*"|'[^']*')""", b"", tag)
    if value is None:
        return tag
    cut = len(tag) - (2 if tag.endswith(b"/>") else 1)
    return tag[:cut].rstrip() + b" " + name + b'="' + value + b'"' + tag[cut:]


def _cell(tag: bytes, inner: bytes, entry: _Entry, styles: dict) -> bytes:
    """A cell written again: its opening tag as it was but for the kind of value, its formula, the new value."""
    kind, text = _written(entry.value)
    tag = _with_attribute(tag, b"t", kind)
    if entry.look:
        tag = _with_attribute(tag, b"s", str(styles[(_style_of(tag), entry.look)]).encode())
    prefix = re.match(rb"<((?:[\w.-]+:)?)", tag).group(1)
    inner = b"" if entry.typed else inner
    if text is not None:
        inner += b"<" + prefix + b"v>" + text + b"</" + prefix + b"v>"
    head = tag[:-2].rstrip() if tag.endswith(b"/>") else tag[:-1]
    return head + (b">" + inner + b"</" + prefix + b"c>" if inner else b"/>")


def _style_of(tag: bytes) -> int:
    m = re.search(rb"""\ss\s*=\s*["'](\d+)["']""", tag)
    return int(m.group(1)) if m else 0


def _sheet_with(data: bytes, entries: Dict[tuple, _Entry], name: str, styles: dict) -> bytes:
    """A worksheet part with the entries in their cells. Everything but those cells keeps its very bytes."""
    left: Dict[int, dict] = {}
    for (row, col), entry in sorted(entries.items()):
        left.setdefault(row, {})[col] = entry
    changes: List[tuple] = []
    at_row = {"row": 0, "col": 0, "prefix": b""}
    cell: dict = {}

    def unlisted(before: int, at: int):
        """Entries of this row for cells the file does not list, as they had neither a value nor a style."""
        row = left.get(at_row["row"]) or {}
        for col in [c for c in row if c < before]:
            blank = b"<" + at_row["prefix"] + b'c r="' + f"{get_column_letter(col)}{at_row['row']}".encode() + b'"/>'
            entry = row.pop(col)
            if entry.value is not None:
                changes.append((at, at, _cell(blank, b"", entry, styles)))

    def on_start(tag, attrs, at, end):
        if tag == "row":
            at_row.update(row=int(attrs.get("r") or at_row["row"] + 1), col=0, prefix=data[at + 1:data.index(b"row", at)])
        elif tag == "c":
            m = re.match(r"([A-Z]+)\d+$", attrs.get("r") or "")
            at_row["col"] = column_index_from_string(m.group(1)) if m else at_row["col"] + 1
            unlisted(at_row["col"], at)
            cell.update(at=at, body=end, kept=b"", upto=end)
        elif tag in ("v", "is") and cell:
            cell["kept"] += data[cell["upto"]:at]

    def on_end(tag, at, end):
        if tag in ("v", "is") and cell:
            cell["upto"] = end
        elif tag == "c":
            entry = (left.get(at_row["row"]) or {}).pop(at_row["col"], None)
            if entry is not None:
                inner = cell["kept"] + data[cell["upto"]:max(at, cell["upto"])]
                changes.append((cell["at"], end, _cell(data[cell["at"]:cell["body"]], inner, entry, styles)))
            cell.clear()
        elif tag == "row" and at < end:                # an empty row element, <row .../>, has no place to put a cell
            unlisted(1 << 30, at)

    _walk(data, on_start, on_end)
    lost = [f"{get_column_letter(c)}{r}" for r, row in left.items() for c, e in row.items() if e.value is not None]
    if lost:
        raise RuntimeError(f"{name}: the file has no row for {', '.join(lost[:8])}")
    return _spliced(data, changes)


def _styles_with(data: bytes, wanted: List[tuple]):
    """The styles part with a style for each (style of a cell, look) wanted: that style, with the font's weight
    and colour changed. Returns the part and the number of each new style."""
    parts: Dict[str, List[tuple]] = {"fonts": [], "cellXfs": []}
    lists: Dict[str, tuple] = {}
    path: List[str] = []
    inside: List[tuple] = []                           # the parts of the font being read
    fonts: List[list] = []

    def on_start(tag, attrs, at, end):
        path.append(tag)
        if len(path) == 2 and tag in parts:
            lists[tag] = (at, end)
        elif len(path) == 3 and path[1] in parts:
            parts[path[1]].append((at, end))
            inside.clear()
        elif len(path) == 4 and path[1] == "fonts":
            inside.append((tag, at))

    def on_end(tag, at, end):
        if len(path) == 4 and path[1] == "fonts":
            inside[-1] += (end,)
        elif len(path) == 3 and path[1] in parts:
            parts[path[1]][-1] += (at, end)
            if path[1] == "fonts":
                fonts.append(list(inside))
        elif len(path) == 2 and tag in parts:
            lists[tag] += (at,)
        path.pop()

    _walk(data, on_start, on_end)
    prefix = re.match(rb"<((?:[\w.-]+:)?)", data[lists["fonts"][0]:]).group(1)
    new_fonts, new_xfs, number = [], [], {}
    for old, look in wanted:
        if (old, look) in number:
            continue
        bold, colour = look
        at, tag_end, _, end = parts["cellXfs"][old]
        xf = data[at:tag_end]
        font = int(re.search(rb"""\sfontId\s*=\s*["'](\d+)["']""", xf).group(1))
        f_at, f_tag, f_close, _ = parts["fonts"][font]
        kept, i = b"", f_tag
        for tag, a, b in fonts[font]:
            if tag == "b" or tag == "color" and colour:
                kept, i = kept + data[i:a], b
        kept += data[i:f_close] if f_close > i else b""
        new_fonts.append(b"<" + prefix + b"font>" + (b"<" + prefix + b"b/>" if bold else b"") + kept
                         + (b"<" + prefix + b'color rgb="' + colour.encode() + b'"/>' if colour else b"") + b"</" + prefix + b"font>")
        xf = _with_attribute(_with_attribute(xf, b"fontId", str(len(parts["fonts"]) + len(new_fonts) - 1).encode()), b"applyFont", b"1")
        new_xfs.append(xf + data[tag_end:end])
        number[(old, look)] = len(parts["cellXfs"]) + len(new_xfs) - 1
    changes = []
    for name, new in (("fonts", new_fonts), ("cellXfs", new_xfs)):
        at, end, close = lists[name]
        changes += [(at, end, _with_attribute(data[at:end], b"count", str(len(parts[name]) + len(new)).encode())), (close, close, b"".join(new))]
    return _spliced(data, sorted(changes)), number


# what may follow calcPr in a workbook part, in the order the format sets
_AFTER_CALC = {"oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"}


def _calculates_on_opening(data: bytes) -> bytes:
    """The workbook part with the request for a full calculation when the file is opened."""
    found: dict = {}
    path: List[str] = []

    def on_start(tag, attrs, at, end):
        path.append(tag)
        if len(path) == 1:
            found["prefix"] = re.match(rb"<((?:[\w.-]+:)?)", data[at:end]).group(1)
        elif len(path) == 2 and tag == "calcPr":
            found["calc"] = (at, end)
        elif len(path) == 2 and tag in _AFTER_CALC:
            found.setdefault("next", at)

    def on_end(tag, at, end):
        path.pop()
        if not path:
            found.setdefault("next", at)

    _walk(data, on_start, on_end)
    if "calc" in found:
        at, end = found["calc"]
        return _spliced(data, [(at, end, _with_attribute(data[at:end], b"fullCalcOnLoad", b"1"))])
    return _spliced(data, [(found["next"], found["next"], b"<" + found["prefix"] + b'calcPr fullCalcOnLoad="1"/>')])


def _without(data: bytes, test: Callable) -> bytes:
    """An XML part without the empty elements whose attributes pass the test."""
    changes: List[tuple] = []

    def on_start(tag, attrs, at, end):
        if test(attrs):
            changes.append((at, end, b""))
    _walk(data, on_start, lambda *a: None)
    return _spliced(data, changes)


def _sheet_parts(z: zipfile.ZipFile) -> Dict[str, str]:
    """Which part of the package holds each sheet."""
    rels = {r.get("Id"): r.get("Target") for r in ElementTree.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
    out = {}
    for s in ElementTree.fromstring(z.read("xl/workbook.xml")).iter(_MAIN + "sheet"):
        target = rels[s.get(_OFFICE_REL)]
        out[target.lstrip("/") if target.startswith("/") else "xl/" + target] = s.get("name")
    return out


_CHAIN = "xl/calcChain.xml"                            # Excel's list of formula cells; it writes a new one when there is none


def write_figures(path: str, out_path: str, calculator: Calculator, typed: Optional[Dict[str, dict]] = None):
    """Write the workbook at `path` to `out_path` with every result in its cell and the typed cells as typed."""
    entries: Dict[str, Dict[tuple, _Entry]] = {}
    for title, row, col, v in calculator.results():
        entries.setdefault(title, {})[(row, col)] = _Entry(v)
    typed = typed or {}
    for title, cells in typed.items():
        entries.setdefault(title, {}).update(cells)
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        titles = _sheet_parts(zin)
        # a typed figure may stand where a formula was, and Excel calls a file damaged whose list still names that cell
        drop_chain = bool(typed) and _CHAIN in zin.namelist()
        parts = {i.filename: zin.read(i.filename) for i in zin.infolist() if not (drop_chain and i.filename == _CHAIN)}
        wanted, styles = [], {}
        for part, title in titles.items():
            looks = {key: e.look for key, e in entries.get(title, {}).items() if e.look}
            if looks:
                wanted += [(_cell_style(parts[part], key), look) for key, look in sorted(looks.items())]
        if wanted:
            parts["xl/styles.xml"], styles = _styles_with(parts["xl/styles.xml"], wanted)
        for part, title in titles.items():
            if entries.get(title):
                parts[part] = _sheet_with(parts[part], entries[title], title, styles)
        parts["xl/workbook.xml"] = _calculates_on_opening(parts["xl/workbook.xml"])
        if drop_chain:
            for part, name in (("xl/_rels/workbook.xml.rels", "Target"), ("[Content_Types].xml", "PartName")):
                parts[part] = _without(parts[part], lambda attrs: (attrs.get(name) or "").endswith("calcChain.xml"))
        for item in zin.infolist():
            if item.filename in parts:
                zout.writestr(item, parts[item.filename])


def _cell_style(sheet: bytes, key: tuple) -> int:
    found = [0]
    want = f"{get_column_letter(key[1])}{key[0]}"

    def on_start(tag, attrs, at, end):
        if tag == "c" and attrs.get("r") == want:
            found[0] = int(attrs.get("s") or 0)
    _walk(sheet, on_start, lambda *a: None)
    return found[0]
