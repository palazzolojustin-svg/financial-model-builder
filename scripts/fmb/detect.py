"""Find a company's data files in a folder, sorted into the order the model reads them.

  bloomberg    Bloomberg consensus printouts (Markdown or text) and Bloomberg Excel exports: read first
  other        any other spreadsheet or CSV with period columns, with a look at what is in it:
               read where Bloomberg has no number, once someone has judged it to be company data
  capiq        CapIQ exports: the last resort, they only fill what the others lack
  models       workbooks already in the model's layout: never parsed
  old_inputs   inputs workbooks from the older flow: never parsed (`inputs --from` carries one over)
  unreadable   spreadsheets and printouts that could not be opened (damaged, password-protected, too large),
               with why: nothing is taken from them, so say so

Only the top of each file is read. With a ticker, a file counts when its path names the ticker
(as a whole word) or its first rows do ("ILMN US Equity", "NasdaqGS:ILMN"). A second copy of a
file already listed is left out.
"""
from __future__ import annotations

import csv
import hashlib
import os
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from . import capiq
from .parse_data import md_tables, parse_grid, period_from_label, split_br_rows

SPREADSHEETS = {".xlsx", ".xlsm", ".xls", ".csv", ".tsv"}
TEXTS = {".md", ".txt"}
SKIP_DIRS = {"_Build", "_Archive", "node_modules", "skills", "__pycache__"}
MODEL_TABS = {"drivers & casing", "revenue build", "margin build", "tearsheet"}
INPUT_TABS = {"driver grid", "revenue tree", "cost tree", "statement mapping"}
HEAD_ROWS = 60
HEAD_CHARS = 16000
MAX_BYTES = 80 * 1024 * 1024
TICKER_LINE = re.compile(r"Ticker:\s*[A-Z0-9 .]+?Equity")


def _names(text: str, ticker: Optional[str]) -> bool:
    """Whether text names the ticker as a whole word (ILMN_Consensus.md, Sources/ILMN/, NasdaqGS:ILMN)."""
    if not ticker:
        return True
    return re.search(r"(?<![A-Za-z0-9])" + re.escape(ticker) + r"(?![A-Za-z0-9])", text, re.I) is not None


def _period_table(head: str) -> bool:
    """Whether a Markdown file has a table row of at least three Bloomberg period headers
    (2025 Q1, 2026 Q3 Est, 2023 Y)."""
    for table in md_tables(head):
        for raw in table:
            for row in split_br_rows(raw):
                if sum(1 for c in row[1:] if period_from_label(c)) >= 3:
                    return True
    return False


def _head_grids(path: Path) -> Tuple[List[str], List[Tuple[str, List[List[object]]]]]:
    """(sheet names, [(sheet, first rows)]) of a spreadsheet or CSV, reading only the top of it."""
    ext = path.suffix.lower()
    if ext in (".csv", ".tsv"):
        rows = []
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
            for i, r in enumerate(csv.reader(f, csv.excel_tab if ext == ".tsv" else csv.excel)):
                if i >= HEAD_ROWS:
                    break
                rows.append(list(r))
        return [], [(path.stem, rows)]
    if ext == ".xls":
        import io
        import xlrd
        book = xlrd.open_workbook(str(path), logfile=io.StringIO(), on_demand=True)
        try:
            grids = []
            for name in book.sheet_names()[:20]:
                sh = book.sheet_by_name(name)
                grids.append((name, [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(min(sh.nrows, HEAD_ROWS))]))
            return list(book.sheet_names()), grids
        finally:
            book.release_resources()
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        names = list(wb.sheetnames)
        low = {n.strip().lower() for n in names}
        if len(low & MODEL_TABS) >= 2 or len(low & INPUT_TABS) >= 2:
            return names, []            # a model or an inputs workbook: its cells are not looked at
        grids = []
        for ws in wb.worksheets[:20]:
            rows = []
            for i, r in enumerate(ws.iter_rows(values_only=True)):
                if i >= HEAD_ROWS:
                    break
                rows.append(list(r))
            grids.append((ws.title, rows))
        return names, grids
    finally:
        wb.close()


def classify(path: Path) -> Tuple[Optional[str], str, dict]:
    """(kind, text from the top of the file, a look inside) where kind is
    bloomberg / other / capiq / models / old_inputs / unreadable / None."""
    ext = path.suffix.lower()
    try:
        if path.name.startswith("~$"):
            return None, "", {}
        if path.stat().st_size > MAX_BYTES:
            if ext in TEXTS:
                return None, "", {}
            return "unreadable", "", {"why": f"over {MAX_BYTES // (1024 * 1024)} MB, too large to look inside"}
        if ext in TEXTS:
            with open(path, encoding="utf-8", errors="replace") as f:
                head = f.read(HEAD_CHARS)
            if not _period_table(head):
                return None, "", {}
            if TICKER_LINE.search(head):
                return "bloomberg", head[:3000], {}
            first = next((ln.strip("# ").strip() for ln in head.splitlines() if ln.strip()), "")
            return "other", head[:3000], {"starts": first[:140],
                                          "note": "Markdown tables with Bloomberg-style period columns but no Bloomberg ticker line: "
                                                  "a notes file, or a printout page that lost its header"}
        if ext not in SPREADSHEETS:
            return None, "", {}
        names, grids = _head_grids(path)
    except Exception as e:
        return "unreadable", "", {"why": f"could not be opened ({type(e).__name__}: {str(e)[:120]})"}
    low = {n.strip().lower() for n in names}
    if len(low & INPUT_TABS) >= 2 or "_model_inputs" in path.name.lower():
        return "old_inputs", "", {}
    if len(low & MODEL_TABS) >= 2:
        return "models", "", {}
    text = " ".join(str(c) for _, rows in grids for r in rows[:15] for c in r if isinstance(c, str))[:4000]
    if capiq.looks_like_capiq(grids):
        return "capiq", text, {}
    kinds, labels = set(), []
    for name, rows in grids:
        try:
            g = parse_grid(name, rows, path.name)
        except Exception:
            g = None
        if g and g.get("lines"):
            kinds.add(g.get("source"))
            labels += [str(l["label"])[:40] for l in g["lines"][:4]]
    if "capiq" in kinds:
        return "capiq", text, {}
    if "bloomberg_xlsx" in kinds:
        return "bloomberg", text, {}
    if not kinds:
        return None, "", {}
    return "other", text, {"sheets": names[:8], "lines": labels[:10]}


def _digest(path: Path) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def find_files(folder: str = ".", ticker: Optional[str] = None) -> Dict[str, object]:
    """Data files under `folder` by kind, each list in path order, and the files to hand to `parse`."""
    root = Path(folder)
    ticker = (str(ticker).split() or [""])[0].upper() if ticker else None
    kinds = ("bloomberg", "other", "capiq", "models", "old_inputs")
    found: Dict[str, list] = {k: [] for k in kinds}
    unmatched: Dict[str, list] = {k: [] for k in ("bloomberg", "other", "capiq")}
    unreadable: List[dict] = []
    seen = set()
    for here, dirs, files in os.walk(root):
        dirs[:] = sorted(d for d in dirs if not d.startswith(".") and d not in SKIP_DIRS)
        for fn in sorted(files):
            p = Path(here) / fn
            if p.suffix.lower() not in TEXTS and p.suffix.lower() not in SPREADSHEETS:
                continue
            kind, text, look = classify(p)
            if not kind:
                continue
            if kind == "unreadable":
                if _names(os.path.relpath(p, root), ticker):       # nothing inside it can be read, so only its name can say whose it is
                    unreadable.append({"file": str(p), "why": look.get("why", "")})
                continue
            try:
                mark = (p.stat().st_size, _digest(p))
            except OSError:
                mark = (str(p), "")
            if mark in seen:
                continue                 # the same file again under another folder
            seen.add(mark)
            entry = {"file": str(p), **look} if kind == "other" else str(p)
            named = _names(os.path.relpath(p, root), ticker) or (kind in unmatched and _names(text, ticker))
            if named:
                found[kind].append(entry)
            elif kind in unmatched:
                unmatched[kind].append(entry)
    out: Dict[str, object] = {"ticker": ticker, **found}
    # Bloomberg first; CapIQ only fills what is left. A file under "other" joins this list (between the two) once it
    # has been looked at and is the company's own data, not a model, a valuation or a notes file.
    out["parse"] = found["bloomberg"] + found["capiq"]
    if unreadable:
        out["unreadable"] = unreadable
    if ticker and not found["bloomberg"] and not found["capiq"] and any(unmatched.values()):
        out["not_named_for_the_ticker"] = unmatched     # data files that do not name the ticker: look before using any
    return out
