"""Parse Bloomberg consensus and CapIQ exports into one normalised data file.

Supported inputs
  * Bloomberg "Company Financials" printouts saved as Markdown (tables with a period
    header row such as `2025Q1 | 2026Q3 Est` or `2023 Y | 2026 Y Est`, period-end dates
    on the next row, section rows with no values, and `<br>`-merged rows)
  * Bloomberg Excel exports with the same table shape
  * CapIQ Excel exports (Income Statement, Balance Sheet, Cash Flow, Key Stats) whose
    headers read "12 months Dec-31-2023" / "3 months Mar-30-2025"
  * any xlsx/csv grid with recognisable period headers

Output (JSON)
  {"files": [...], "fy_end_month": 12, "periods": {pid: {"end": "2025-03-30", "estimate": false}},
   "lines": [{"file", "sheet", "section", "label", "values": {pid: number}, "pct": bool, "suspect": bool}],
   "last_actual_quarter": "2Q26", "last_estimate_quarter": "4Q28", "ticker": "ILMN US Equity", "currency": "USD"}

Period ids follow the model convention: 1Q25, FY2025.
"""
from __future__ import annotations

import csv
import datetime as dt
import json
import math
import re
import sys
from collections import Counter
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from .periods import fiscal_quarter_end, parse_pid, pid_of

BB_Q = re.compile(r"^(\d{4})\s*Q([1-4])(\s*Est)?$", re.I)
BB_Y = re.compile(r"^(\d{4})\s*Y(\s*Est)?$", re.I)
BB_H = re.compile(r"^(\d{4})\s*H([12])(\s*Est)?$", re.I)
# period headers other files use: 1Q25, 1Q2025E, Q1 2025, Q1'25, Q1 FY25, FY2025 Q1, FY2025, FY25E, CY2025, 2025A, 2025E
GEN_Q = re.compile(r"^(?:([1-4])Q|Q([1-4]))[\s'’\-/]*(?:FY|CY)?[\s'’]*(\d{4}|\d{2})\s*(A|E|Est\.?)?$", re.I)
GEN_YQ = re.compile(r"^(?:FY|CY)[\s'’]*(\d{4}|\d{2})[\s\-/]*Q([1-4])\s*(A|E|Est\.?)?$", re.I)
GEN_Y = re.compile(r"^(?:FY|CY)[\s'’\-]*(\d{4}|\d{2})\s*(A|E|Est\.?)?$", re.I)
GEN_YM = re.compile(r"^((?:19|20)\d{2})\s*(A|E|Est\.?)$", re.I)
BARE_Y = re.compile(r"^((?:19|20)\d{2})$")
BLOOMBERG_NAMES = ("consensus", "bloomberg", "bbg")
DATE_US = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})$")
CAPIQ_HDR = re.compile(r"(\d+)\s*months?\W*(?:ending)?\W*([A-Za-z]{3})-(\d{1,2})-(\d{4})", re.I)
CAPIQ_LTM = re.compile(r"\bLTM\b", re.I)
MONTHS = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
NUM = re.compile(r"^\(?-?\$?[\d,]*\.?\d+\)?%?$")
SECTION_HINTS = ("highlights", "segment revenue", "business breakdown", "regional breakdown", "income statement", "gaap results",
                 "company specific adjustments", "balance sheet", "assets", "liabilities & equity", "cash flow", "cash from",
                 "changes in working capital", "special company reference items", "prior disclosures")


# ----------------------------------------------------------------------------- helpers
def to_number(cell) -> Tuple[Optional[float], bool]:
    """Return (value, suspect). Suspect = an integer that looks like it lost its decimal point."""
    if cell is None:
        return None, False
    if isinstance(cell, bool):
        return None, False
    if isinstance(cell, (int, float)):
        return float(cell), False
    s = str(cell).strip()
    if "<br>" in s:
        parts = [p for p in s.split("<br>") if p.strip() not in ("", ".", ",")]
        s = parts[-1].strip() if parts else ""
    s = s.replace("−", "-").replace("—", "").replace("–", "-")
    if s in ("", "-", "--", "N/A", "NA", "n/a", "NM", "n.m.", "."):
        return None, False
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()").replace("$", "").replace("%", "").replace(",", "").strip()
    if not re.fullmatch(r"-?\d*\.?\d+", s):
        return None, False
    v = float(s)
    if neg:
        v = -v
    suspect = "." not in s and len(s.lstrip("-")) >= 3
    return v, suspect


def period_from_label(label: str) -> Optional[Tuple[str, bool]]:
    s = str(label).strip()
    m = BB_Q.match(s)
    if m:
        return pid_of("Q", int(m.group(1)), int(m.group(2))), bool(m.group(3))
    m = BB_Y.match(s)
    if m:
        return pid_of("FY", int(m.group(1))), bool(m.group(2))
    m = BB_H.match(s)
    if m:
        return f"{m.group(2)}H{int(m.group(1)) % 100:02d}", bool(m.group(3))
    return None


def generic_period(label) -> Optional[Tuple[str, Optional[bool]]]:
    """A period header as files other than the Bloomberg and CapIQ exports write it. Returns
    (period id, estimate) where estimate is True for a trailing E or Est, False for a trailing A,
    and None when the header does not say."""
    s = str(label).strip()

    def flag(mark):
        return None if not mark else mark.upper().startswith("E")

    def year(y):
        y = int(y)
        return y + 2000 if y < 100 else y

    m = GEN_Q.match(s)
    if m:
        return pid_of("Q", year(m.group(3)), int(m.group(1) or m.group(2))), flag(m.group(4))
    m = GEN_YQ.match(s)
    if m:
        return pid_of("Q", year(m.group(1)), int(m.group(2))), flag(m.group(3))
    m = GEN_Y.match(s)
    if m:
        return pid_of("FY", year(m.group(1))), flag(m.group(2))
    m = GEN_YM.match(s)
    if m:
        return pid_of("FY", int(m.group(1))), flag(m.group(2))
    return None


def _cell_text(c) -> str:
    """A grid cell as header text (a year typed as a number reads 2025, not 2025.0)."""
    if c is None:
        return ""
    if isinstance(c, float) and c.is_integer():
        return str(int(c))
    return str(c).strip()


def bare_year_run(row: List[object]) -> Optional[List[Optional[int]]]:
    """The year in each cell where a row is a run of at least three consecutive years, in either
    direction (2023 | 2024 | 2025); None for any other row."""
    years = []
    for c in row:
        m = None if isinstance(c, bool) else BARE_Y.match(_cell_text(c))
        years.append(int(m.group(1)) if m else None)
    got = [y for y in years if y is not None]
    if len(got) < 3:
        return None
    steps = {b - a for a, b in zip(got, got[1:])}
    return years if steps in ({1}, {-1}) else None


def _bloomberg_named(fname: str, head_rows: List[List[object]]) -> bool:
    """Whether a grid with Bloomberg-style headers says it is a Bloomberg export: by its file name,
    or by a ticker line ('ILMN US Equity') above the header."""
    if any(k in str(fname).lower() for k in BLOOMBERG_NAMES):
        return True
    for r in head_rows:
        for c in r:
            t = _cell_text(c)
            if "bloomberg" in t.lower() or re.search(r"\b[A-Z0-9.]{1,8} [A-Z]{2} Equity\b", t):
                return True
    return False


def parse_us_date(s: str) -> Optional[dt.date]:
    m = DATE_US.match(str(s).strip())
    if not m:
        return None
    mo, d, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return dt.date(y, mo, d)
    except ValueError:
        return None


# ----------------------------------------------------------------------------- markdown
def md_tables(text: str) -> List[List[List[str]]]:
    """Split markdown into tables (lists of rows of cells). `<br>` kept for later splitting."""
    tables, cur = [], []
    for line in text.splitlines():
        if line.startswith("|"):
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if all(re.fullmatch(r"-*", c) for c in cells):
                continue
            cur.append(cells)
        else:
            if cur:
                tables.append(cur); cur = []
    if cur:
        tables.append(cur)
    return tables


def split_br_rows(row: List[str]) -> List[List[str]]:
    """Rows whose cells contain `<br>` are two (or more) rows merged by the PDF export.
    Empty parts are dropped; when the label cell has more parts than the value cells
    (a section title printed above a data line) the values belong to the last labels."""
    if not any("<br>" in c for c in row):
        return [row]
    parts = [[x.strip() for x in c.split("<br>") if x.strip() not in ("", ".", ",")] for c in row]
    label_parts = parts[0]
    value_parts = parts[1:]
    n_vals = max((len(p) for p in value_parts), default=0)
    if len(label_parts) <= 1 and n_vals <= 1:
        return [[label_parts[0] if label_parts else ""] + [p[0] if p else "" for p in value_parts]]
    out = []
    n_lab = len(label_parts)
    # section titles come first in the label cell and carry no values
    lead = max(0, n_lab - n_vals)
    for i in range(lead):
        out.append([label_parts[i]] + [""] * len(value_parts))
    rows_n = max(n_vals, n_lab - lead)
    for j in range(rows_n):
        lab = label_parts[lead + j] if lead + j < n_lab else ""
        out.append([lab] + [(p[j] if j < len(p) else "") for p in value_parts])
    return [r for r in out if any(c for c in r)]


def parse_bloomberg_md(path: Path) -> dict:
    text = path.read_text(encoding="utf-8", errors="replace")
    meta = {"ticker": None, "currency": None, "periodicity": None}
    m = re.search(r"Ticker:\s*([A-Z0-9 .]+?Equity)", text)
    if m:
        meta["ticker"] = m.group(1).strip()
    m = re.search(r"Currency:\s*([A-Z]{2,3})\|?([A-Z])?", text)
    if m:
        meta["currency"] = (m.group(1) + (m.group(2) or "")).strip()[:3]
    periods: Dict[str, dict] = {}
    lines: List[dict] = []
    cols: List[Optional[str]] = []   # pid per value column of the current table
    section = None
    for table in md_tables(text):
        for raw in table:
            for row in split_br_rows(raw):
                if not row:
                    continue
                label = row[0].strip()
                vals = row[1:]
                # header rows
                if label.lower().startswith("ticker:"):
                    continue
                pids = [period_from_label(v) for v in vals]
                if any(pids) and sum(1 for p in pids if p) >= max(2, len(vals) // 2):
                    cols = [p[0] if p else None for p in pids]
                    for p in pids:
                        if p:
                            periods.setdefault(p[0], {"end": None, "estimate": p[1]})
                            periods[p[0]]["estimate"] = p[1]
                    continue
                dates = [parse_us_date(v) for v in vals]
                if any(dates) and sum(1 for d in dates if d) >= max(2, len(vals) // 2) and cols:
                    for pid, d in zip(cols, dates):
                        if pid and d:
                            periods[pid]["end"] = d.isoformat()
                    continue
                if re.match(r"^(in (millions|thousands|billions)|multiple periods|i milli|n ons o)", label.lower()) or not cols:
                    continue
                nums = [to_number(v) for v in vals]
                has_vals = any(v is not None for v, _ in nums)
                if not has_vals:
                    # a section title has no values at all; a data line printed with dashes
                    # ("—" for not available) keeps the current section
                    raw_blank = all(str(v).strip() in ("", ".", ",") for v in vals)
                    if label and (raw_blank or label.lower().startswith(SECTION_HINTS)):
                        section = label
                    elif label:
                        lines.append({"source": "bloomberg_md", "file": path.name, "sheet": None, "section": section, "label": label, "values": {},
                                      "pct": False, "suspect": False, "suspect_pids": [], "est": {}})
                    continue
                if not label:
                    # values without a label (a split artefact): attach them to the previous line if it has none
                    if lines and not lines[-1]["values"] and lines[-1]["section"] == section:
                        label = lines.pop()["label"]
                    else:
                        continue
                pct = "(%)" in label or label.lower().startswith("as % of") or label.lower().endswith("(%)")
                values, est, suspect_pids = {}, {}, []
                for pid, (v, sus) in zip(cols, nums):
                    if pid is None or v is None:
                        continue
                    values[pid] = v / 100.0 if pct else v
                    est[pid] = bool(periods.get(pid, {}).get("estimate"))
                    if sus:
                        suspect_pids.append(pid)
                lines.append({"source": "bloomberg_md", "file": path.name, "sheet": None, "section": section, "label": label, "values": values,
                              "pct": pct, "suspect": bool(suspect_pids), "suspect_pids": suspect_pids, "est": est})
    meta["periods"] = periods
    meta["lines"] = lines
    meta["source"] = "bloomberg_md"
    return meta


# ----------------------------------------------------------------------------- grids (xlsx / csv)
def load_grids(path: Path) -> List[Tuple[str, List[List[object]]]]:
    if path.suffix.lower() == ".xls":
        try:
            import xlrd  # noqa: F401
        except ImportError:
            raise ValueError(f"{path.name} is a legacy .xls export; save it as .xlsx in Excel (or pip install xlrd) and parse again")
        import io
        import xlrd
        book = xlrd.open_workbook(str(path), logfile=io.StringIO())
        out = []
        for sh in book.sheets():
            rows = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    v = sh.cell_value(r, c)
                    if sh.cell_type(r, c) == xlrd.XL_CELL_DATE:
                        try:
                            v = xlrd.xldate_as_datetime(v, book.datemode).date()
                        except Exception:
                            pass
                    row.append(v)
                rows.append(row)
            out.append((sh.name, rows))
        return out
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True, read_only=True)
        try:
            out = []
            for ws in wb.worksheets:
                rows = [list(r) for r in ws.iter_rows(values_only=True)]
                out.append((ws.title, rows))
            return out
        finally:
            wb.close()          # a read-only workbook keeps the file open until closed
    if path.suffix.lower() in (".csv", ".tsv"):
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
            dialect = csv.excel_tab if path.suffix.lower() == ".tsv" else csv.excel
            rows = [list(r) for r in csv.reader(f, dialect)]
        return [(path.stem, rows)]
    raise ValueError(f"unsupported file type {path.suffix}")


def capiq_period(header) -> Optional[Tuple[int, dt.date, bool]]:
    """'12 months Dec-31-2023' -> (12, date, is_ltm)"""
    if header is None:
        return None
    s = str(header).replace("\n", " ")
    if CAPIQ_LTM.search(s):
        return None
    m = CAPIQ_HDR.search(s)
    if not m:
        return None
    months = int(m.group(1))
    mon = MONTHS.get(m.group(2).lower()[:3])
    if not mon:
        return None
    try:
        d = dt.date(int(m.group(4)), mon, int(m.group(3)))
    except ValueError:
        return None
    return months, d, False


def _snap(d: dt.date) -> dt.date:
    """A period end a few days into a month (52/53-week calendars: Jan-03-2027) belongs to
    the previous month for fiscal-period arithmetic."""
    return d - dt.timedelta(days=7) if d.day <= 7 else d


def grid_fy_end_month(rows: List[List[object]]) -> Optional[int]:
    """Fiscal year end month from 12-month CapIQ headers on a grid, if any."""
    years = []
    for r in rows[:60]:
        for c in r:
            p = capiq_period(c)
            if p and p[0] == 12:
                years.append(_snap(p[1]).month)
    return Counter(years).most_common(1)[0][0] if years else None


def parse_grid(name: str, rows: List[List[object]], fname: str, fy_hint: Optional[int] = None) -> Optional[dict]:
    """Find a period header row in a grid and read the labelled rows under it. fy_hint is
    the fiscal year end month learnt from 12-month columns elsewhere (another sheet or file)."""
    header_idx, cols, fy_end_month = None, [], None
    bloomberg = False
    # 1) Bloomberg-style labels (2025 Q1, 2026 Q3 Est, 2023 Y) and the forms other files use (1Q25, FY2025E).
    #    A grid is a Bloomberg export when its headers are Bloomberg's and it says so (an Est column, a ticker
    #    line, or its name); any other grid is "another file in the folder", whose unmarked columns do not say
    #    whether they are reported or estimated.
    for i, r in enumerate(rows[:40]):
        cells = [_cell_text(c) for c in r]
        bb = [period_from_label(c) for c in cells]
        gen = [None if b else generic_period(c) for b, c in zip(bb, cells)]
        if sum(1 for b, g in zip(bb, gen) if b or g) >= 3:
            header_idx = i
            bloomberg = sum(1 for b in bb if b) >= 3 and (any(b and b[1] for b in bb) or _bloomberg_named(fname, rows[:i]))
            cols = [((b[0], b[1] if bloomberg else (True if b[1] else None)) if b else g) for b, g in zip(bb, gen)]
            break
    capiq = False
    if header_idx is None:
        # 2) CapIQ-style "12 months Dec-31-2023"
        best = None
        for i, r in enumerate(rows[:60]):
            per = [capiq_period(c) for c in r]
            n = sum(1 for p in per if p)
            if n >= 3 and (best is None or n > best[1]):
                best = (i, n, per)
        if best:
            header_idx, _, per = best
            capiq = True
            years = [p for p in per if p and p[0] == 12]
            if years:
                fy_end_month = Counter(_snap(p[1]).month for p in years).most_common(1)[0][0]
            elif fy_hint:
                fy_end_month = fy_hint
            else:
                # quarterly-only sheet with no fiscal year evidence anywhere: assume December and say so
                fy_end_month = 12
            cols = []
            for p in per:
                if not p:
                    cols.append(None); continue
                months, d, _ = p
                ds = _snap(d)
                fy = ds.year + (1 if ds.month > fy_end_month else 0)
                if months == 12:
                    cols.append((pid_of("FY", fy), False, d))
                elif months == 3:
                    after = (ds.month - fy_end_month) % 12
                    q = 4 if after == 0 else after // 3
                    if after % 3 != 0:
                        cols.append(None); continue
                    cols.append((pid_of("Q", fy, q), False, d))
                else:
                    cols.append(None)
    if header_idx is None:
        # 3) a row of plain years (2023 | 2024 | 2025)
        for i, r in enumerate(rows[:40]):
            years = bare_year_run(r)
            if years:
                header_idx = i
                cols = [(pid_of("FY", y), None) if y else None for y in years]
                break
    if header_idx is None:
        return None
    source = "capiq" if capiq else ("bloomberg_xlsx" if bloomberg else "grid")
    periods, lines, section = {}, [], None
    for c in cols:
        if c:
            periods[c[0]] = {"end": c[2].isoformat() if len(c) > 2 else None, "estimate": c[1]}
    # Bloomberg xlsx may carry a date row right under the header
    nxt = rows[header_idx + 1] if header_idx + 1 < len(rows) else []
    if not capiq and nxt:
        ds = [parse_us_date(str(c)) if c is not None and not isinstance(c, (dt.date, dt.datetime)) else (c.date() if isinstance(c, dt.datetime) else c) for c in nxt]
        if sum(1 for d in ds if d) >= 3:
            for col, d in zip(cols, ds):
                if col and d:
                    periods[col[0]]["end"] = d.isoformat()
            header_idx += 1
    label_col = 0
    for r in rows[header_idx + 1:]:
        if not r or all(c is None or str(c).strip() == "" for c in r):
            continue
        label = r[label_col]
        if label is None or str(label).strip() == "":
            continue
        label = str(label).strip()
        nums = [to_number(c) for c in r]
        values, est = {}, {}
        for col, (v, _) in zip(cols, nums):
            if col and v is not None:
                values[col[0]] = v
                if col[1] is not None:
                    est[col[0]] = bool(col[1])
        if not values:
            section = label
            continue
        pct = "(%)" in label or label.lower().startswith("as % of") or label.lower().endswith("%")
        # a percentage printed as 25.3 becomes 0.253; one a spreadsheet already holds as 0.253 stays
        if pct and not capiq and (bloomberg or any(abs(v) > 1.5 for v in values.values())):
            values = {k: v / 100.0 for k, v in values.items()}
        # a spreadsheet or CSV keeps its decimal points: nothing here is a lost-decimal suspect (that is the PDF printout's fault)
        lines.append({"source": source, "file": fname, "sheet": name, "section": section, "label": label, "values": values, "pct": pct,
                      "suspect": False, "suspect_pids": [], "est": est})
    return {"periods": periods, "lines": lines, "fy_end_month": fy_end_month, "source": source,
            "fy_end_assumed": capiq and not any(p and p[0] == 12 for p in (best[2] if best else [])) and not fy_hint}


# ----------------------------------------------------------------------------- driver
def parse_file(path: str, fy_hint: Optional[int] = None) -> dict:
    p = Path(path)
    if p.suffix.lower() in (".md", ".txt"):
        return parse_bloomberg_md(p)
    out = {"periods": {}, "lines": [], "source": None, "fy_end_month": None, "fy_end_assumed": False}
    grids = load_grids(p)
    from . import capiq
    if capiq.looks_like_capiq(grids):
        return capiq.parse_workbook(grids, p.name, fy_hint)
    # learn the fiscal year end from any 12-month columns in the workbook before keying quarters
    hint = fy_hint
    for name, rows in grids:
        hint = hint or grid_fy_end_month(rows)
    for name, rows in grids:
        g = parse_grid(name, rows, p.name, fy_hint=hint)
        if not g:
            continue
        out["periods"].update(g["periods"])
        out["lines"].extend(g["lines"])
        out["source"] = out["source"] or g["source"]
        out["fy_end_month"] = out["fy_end_month"] or g.get("fy_end_month")
        out["fy_end_assumed"] = out["fy_end_assumed"] or bool(g.get("fy_end_assumed"))
    return out


def _year_end_month(periods: Dict[str, dict]) -> Optional[int]:
    """The month a fiscal year ends in, from the end dates of the year columns and fourth quarters; None when none is dated."""
    ends = [_snap(dt.date.fromisoformat(v["end"])) for k, v in periods.items() if k.startswith(("FY", "4Q")) and v.get("end")]
    return Counter(e.month for e in ends).most_common(1)[0][0] if ends else None


def parse_files(paths: List[str]) -> List[dict]:
    """Parse several files, sharing the fiscal-year-end evidence across them."""
    hint = None
    for f in paths:
        p = Path(f)
        if p.suffix.lower() in (".xlsx", ".xlsm", ".xls", ".csv", ".tsv"):
            try:
                for _, rows in load_grids(p):
                    hint = hint or grid_fy_end_month(rows)
            except Exception:
                pass
    read: Dict[str, dict] = {}
    for f in paths:
        # a text printout dates its own periods: read first, it tells an export with quarters only where the year ends
        if Path(f).suffix.lower() in (".md", ".txt"):
            read[str(f)] = parse_file(f, fy_hint=hint)
            hint = hint or _year_end_month(read[str(f)].get("periods") or {})
    out = []
    for f in paths:
        d = read.get(str(f)) or parse_file(f, fy_hint=hint)
        d["_file"] = str(f)
        try:
            d["_saved"] = Path(f).stat().st_mtime
        except OSError:
            d["_saved"] = 0.0
        out.append(d)
    return out


def _year_is_sum(line: dict, kin: List[dict]) -> bool:
    """Whether the printed figures show this line's year to be the sum of its quarters (a flow) and not its
    last quarter (a balance): for a year with all four quarters on the line and a clean annual figure for the
    label, the quarters' sum is the year times a power of ten (the lost decimal point) and the fourth quarter
    is not. With nothing to judge by, False."""
    def power_of_ten(r: float) -> bool:
        return r > 0 and abs(math.log10(r) - round(math.log10(r))) < 0.02

    annual = {}
    for o in kin:
        for pid, v in o["values"].items():
            if pid.startswith("FY") and v and pid not in o.get("suspect_pids", []):
                annual.setdefault(pid, abs(v))
    flow = level = 0
    for pid, a in annual.items():
        qs = [line["values"].get(f"{q}Q{pid[-2:]}") for q in (1, 2, 3, 4)]
        if any(q is None for q in qs) or not qs[3]:
            continue
        of_sum, of_last = power_of_ten(abs(sum(qs)) / a), power_of_ten(abs(qs[3]) / a)
        flow += of_sum and not of_last
        level += of_last and not of_sum
    return flow > level


def fix_suspects(lines: List[dict]) -> Tuple[List[dict], List[dict]]:
    """Repair values whose decimal point the export dropped (7300 printed for 73.00) when
    the same label elsewhere gives an unambiguous scale; return (corrections, unresolved).
    A quarter is measured against the label's clean quarters and a year against its clean years.
    Where the label only has the other kind, the figure is used as it stands (right for a balance),
    or as a quarter of the year when the printed figures show the year to be the sum of its quarters."""
    by_label: Dict[str, List[dict]] = {}
    for l in lines:
        by_label.setdefault(_norm(l["label"]), []).append(l)
    corrections, unresolved = [], []

    def middle(xs):
        return sorted(xs)[len(xs) // 2] if xs else None

    for l in lines:
        if not l.get("suspect_pids"):
            continue
        # references come from the same section first (the balance-sheet level, not the
        # working-capital change of the same name), any section only when there are none
        same_label = by_label.get(_norm(l["label"]), [])
        same_sec = [o for o in same_label if _norm(o.get("section") or "") == _norm(l.get("section") or "")]

        def clean(group):
            quarters, years = [], []
            for other in group:
                for pid, v in other["values"].items():
                    if pid not in other.get("suspect_pids", []) and v:
                        (years if pid.startswith("FY") else quarters).append(abs(v))
            return quarters, years

        kin = same_sec
        quarters, years = clean(kin)
        if not quarters and not years:
            kin = same_label
            quarters, years = clean(kin)
        per_year = 4.0 if (not quarters or not years) and _year_is_sum(l, kin) else 1.0
        ref_q = middle(quarters) or (middle(years) / per_year if years else None)
        ref_y = middle(years) or (middle(quarters) * per_year if quarters else None)
        for pid in list(l["suspect_pids"]):
            v = l["values"].get(pid)
            if v is None:
                continue
            ref = ref_y if pid.startswith("FY") else ref_q
            fixed = None
            if ref:
                for factor in (100.0, 10.0, 1000.0):
                    cand = v / factor
                    if 0.2 <= abs(cand) / ref <= 5.0:
                        fixed = cand
                        break
            if fixed is not None:
                corrections.append({"file": l["file"], "label": l["label"], "period": pid, "was": v, "now": fixed})
                l["values"][pid] = fixed
                l.setdefault("corrected_pids", []).append(pid)
            else:
                unresolved.append({"file": l["file"], "label": l["label"], "period": pid, "value": v})
    return corrections, unresolved


def source_rank(source: Optional[str], fname: Optional[str] = None) -> int:
    """Where a number is taken from first: 0 Bloomberg consensus, 1 any other file found in
    the folder, 2 a CapIQ export (the last resort)."""
    s = (source or "").lower()
    if s.startswith("bloomberg"):
        return 0
    if "capiq" in s or "capital iq" in s:
        return 2
    if not s and fname and str(fname).lower().endswith((".md", ".txt")):
        return 0          # data parsed before lines carried a source: a text printout is the Bloomberg one
    return 1


def _line_rank(line: dict) -> int:
    return source_rank(line.get("source"), line.get("file"))


def _newest_first(d: dict) -> Tuple:
    """Order of two files from the same source: the one reporting the later period first, then the
    one saved later, so a fresh printout beats an old one left in the folder."""
    acts = [parse_pid(p) for p, i in d.get("periods", {}).items() if i.get("estimate") is False]
    last = max(((t[1], t[2] or 4) for t in acts if t), default=(0, 0))
    return (-last[0], -last[1], -float(d.get("_saved") or 0.0), str(d.get("_file") or ""))


def _dated_apart(parsed: List[dict]) -> List[str]:
    """Bloomberg files that give different estimates for the same line and period: printouts taken on
    different dates. `parsed` is in the order the files are read, so the first of a pair is the one used."""
    seen: Dict[Tuple[str, str, str], Tuple[float, str]] = {}
    apart: Dict[Tuple[str, str], List[Tuple[str, str, float, float]]] = {}
    # a label printed more than once in a section of a file ("As % of Revenue" under each line) names no one line: left out
    times = Counter((l.get("file"), _norm(l["label"]), _norm(l.get("section") or "")) for d in parsed for l in d.get("lines", []))
    for d in parsed:
        for l in d.get("lines", []):
            if _line_rank(l) != 0 or times[(l.get("file"), _norm(l["label"]), _norm(l.get("section") or ""))] > 1:
                continue
            for pid, v in l["values"].items():
                if not (l.get("est") or {}).get(pid):
                    continue
                key = (_norm(l["label"]), _norm(l.get("section") or ""), pid)
                if key not in seen:
                    seen[key] = (v, l["file"])
                    continue
                v0, f0 = seen[key]
                if f0 != l["file"] and abs(v - v0) > max(0.005, 0.005 * abs(v0)):
                    apart.setdefault((f0, l["file"]), []).append((l["label"], pid, v0, v))
    out = []
    for (used, other), items in apart.items():
        label, pid, v0, v = items[0]
        out.append(f"{used} and {other} give different estimates for {len(items)} figures (for example {label} {pid}: {v0:,.2f} "
                   f"against {v:,.2f}); they look like printouts taken on different dates, and {used} is the one used")
    return out


def merge(parsed: List[dict]) -> dict:
    periods: Dict[str, dict] = {}
    lines: List[dict] = []
    ticker = currency = None
    fy_end = None
    assumed = False
    # Bloomberg first, CapIQ last, and within a source the newest file first, whatever order the files were named in
    parsed = sorted(parsed, key=lambda d: (source_rank(d.get("source"), next((l.get("file") for l in d.get("lines", [])), None)),) + _newest_first(d))
    for d in parsed:
        for pid, info in d.get("periods", {}).items():
            # None: this file's column does not say whether it is reported or estimated (see parse_grid)
            said = info.get("estimate", False)
            cur = periods.setdefault(pid, {"end": None, "estimate": said})
            # the first file to give a period end keeps it, unless its date came from an estimate column
            # and this one is reported (CapIQ's filed balance-sheet date beats a projected Bloomberg date)
            if info.get("end") and (not cur.get("end") or (cur.get("_end_est") and said is False)):
                cur["end"] = info["end"]
                cur["_end_est"] = bool(said)
            # an actual in any file wins over an estimate flag elsewhere; a file that does not say changes nothing
            if said is not None:
                cur["estimate"] = said if cur["estimate"] is None else (cur["estimate"] and said)
        lines.extend(d.get("lines", []))
        ticker = ticker or d.get("ticker")
        currency = currency or d.get("currency")
        if d.get("fy_end_month") and not d.get("fy_end_assumed"):
            fy_end = fy_end or d["fy_end_month"]
    guessed = [d for d in parsed if d.get("fy_end_month") and d.get("fy_end_assumed")]
    if fy_end is None:
        # a fiscal year ends where its year column ends, or its fourth quarter; a month a file only assumed counts last
        dated = [d.get("periods") or {} for d in parsed if not d.get("fy_end_assumed")]
        fy_end = _year_end_month({k: v for ps in dated for k, v in ps.items()})
        if fy_end is None:
            fy_end, assumed = (guessed[0]["fy_end_month"] if guessed else 12), True          # nothing in any file dates a fiscal year
    misread = [Path(str(d.get("_file") or next((l.get("file") for l in d.get("lines", [])), "") or "a file")).name
               for d in guessed if d["fy_end_month"] != fy_end]
    _settle_unmarked(periods, fy_end)
    held_back = _balance_sheet_only(parsed, periods)
    corrections, unresolved = fix_suspects(lines)
    qs = sorted([k for k in periods if "Q" in k], key=_qkey)
    actual_q = [k for k in qs if not periods[k]["estimate"]]
    est_q = [k for k in qs if periods[k]["estimate"]]
    out = {"periods": periods, "lines": lines, "ticker": ticker, "currency": currency, "fy_end_month": fy_end,
           "fy_end_assumed": assumed,
           "last_actual_quarter": actual_q[-1] if actual_q else None,
           "first_quarter": qs[0] if qs else None,
           "last_estimate_quarter": est_q[-1] if est_q else None,
           "n_lines": len(lines), "corrections": corrections, "unresolved_suspects": unresolved}
    warnings = _dated_apart(parsed)             # after the lost decimals are repaired, so a repaired figure is not a difference
    if misread:
        month = dt.date(2000, fy_end, 1).strftime("%B")
        warnings.append(f"{', '.join(misread)} has quarters only and was read as if the fiscal year ended in December, but the other files end it in "
                        f"{month}: its quarters are numbered wrongly. Parse the files together in one command, so the year end is shared")
    if assumed:
        warnings.append("no file says in which month the fiscal year ends, so December was taken. If the year ends in another month the "
                        "quarter dates are off (and the quarters of a CapIQ export may be numbered wrongly): Setup on the page takes the month")
    for pid, names in held_back:
        warnings.append(f"{', '.join(names)} has a balance sheet for {pid}, but no file has reported revenue for it, so {pid} stays an estimate "
                        f"quarter. If {pid} has been reported, the consensus printouts were taken before the report: a fresh printout brings it in")
    if held_back:
        out["held_back"] = [pid for pid, _ in held_back]
    if warnings:
        out["warnings"] = warnings
    return out


REVENUE_LABELS = ("revenue", "total revenue", "total revenues", "revenues", "net revenue", "net revenues", "total net revenue",
                  "net sales", "sales", "total net sales", "turnover")


def _reported_revenue(d: dict) -> set:
    """Quarters for which a file carries reported revenue: an income statement, not just a balance-sheet date."""
    out = set()
    periods = d.get("periods") or {}
    for l in d.get("lines", []):
        if _norm(l.get("label") or "") not in REVENUE_LABELS:
            continue
        ests = l.get("est") or {}
        for pid, v in (l.get("values") or {}).items():
            if v is not None and "Q" in pid and ests.get(pid, (periods.get(pid) or {}).get("estimate")) is False:
                out.add(pid)
    return out


def _balance_sheet_only(parsed: List[dict], periods: Dict[str, dict]) -> List[Tuple[str, List[str]]]:
    """Quarters one file reports and another still estimates, where the file that reports them has no
    revenue for them: an annual CapIQ export carries the latest balance sheet on its own, and that
    date alone does not make the quarter a reported one. They go back to being estimates.
    Returns [(quarter, the files that had only a balance sheet for it)]."""
    flows = [(_reported_revenue(d), d) for d in parsed]
    if not any(f for f, _ in flows):
        return []                     # no file has reported revenue at all: nothing to judge by
    out = []
    for pid in sorted((k for k in periods if "Q" in k), key=_qkey):
        if periods[pid].get("estimate") is not False:
            continue
        acts = [(f, d) for f, d in flows if ((d.get("periods") or {}).get(pid) or {}).get("estimate") is False]
        ests = [d for _, d in flows if ((d.get("periods") or {}).get(pid) or {}).get("estimate") is True]
        if acts and ests and not any(pid in f for f, _ in acts):
            periods[pid]["estimate"] = True
            out.append((pid, [Path(str(d.get("_file") or next((l.get("file") for l in d.get("lines", [])), "") or "a file")).name for _, d in acts]))
    return out


def _settle_unmarked(periods: Dict[str, dict], fy_end_month: int, today: Optional[dt.date] = None) -> None:
    """Periods no file marked as reported or estimated: one that ends after the last period another
    file reports is an estimate; with nothing reported anywhere, one that has not ended yet is."""
    def end_of(pid: str) -> Optional[dt.date]:
        t = parse_pid(pid)
        if not t:
            return None
        return fiscal_quarter_end(fy_end_month, 31, t[1], t[2] or 4)

    open_ = [pid for pid, v in periods.items() if v.get("estimate") is None]
    if not open_:
        return
    reported = [e for e in (end_of(pid) for pid, v in periods.items() if v.get("estimate") is False) if e]
    cut = max(reported) if reported else (today or dt.date.today())
    for pid in open_:
        e = end_of(pid)
        periods[pid]["estimate"] = bool(e and (e > cut if reported else e >= cut))


def _qkey(pid: str):
    m = re.match(r"(\d)Q(\d{2})", pid)
    return (2000 + int(m.group(2)), int(m.group(1))) if m else (0, 0)


def find_line(data: dict, label: str, section: Optional[str] = None, prefer_file: Optional[str] = None) -> Optional[dict]:
    """First line whose label matches (case-insensitive, punctuation-insensitive)."""
    key = _norm(label)
    cands = [l for l in data["lines"] if _norm(l["label"]) == key and (section is None or _norm(l.get("section") or "") == _norm(section))]
    if prefer_file:
        cands.sort(key=lambda l: 0 if prefer_file in l["file"] else 1)
    return cands[0] if cands else None


def merged_series(data: dict, label: str, section: Optional[str] = None, exclude_sections: Optional[List[str]] = None,
                  source: Optional[str] = None) -> Tuple[Dict[str, float], Dict[str, Tuple[str, str]]]:
    """Values for a label merged across files, and for each period the (source, file) it came from
    (see _merged for the order)."""
    out, owner, _ = _merged(data, label, section, exclude_sections, source)
    return out, owner


def estimate_only(data: dict, label: str, section: Optional[str] = None, exclude_sections: Optional[List[str]] = None) -> List[str]:
    """Reported periods for which the only figure a line has comes from an estimate column: the file it
    sits in was saved before the period was reported, and no other file has the reported figure."""
    out, _, is_est = _merged(data, label, section, exclude_sections, None)
    periods = data.get("periods") or {}
    return [pid for pid in out if is_est.get(pid) and (periods.get(pid) or {}).get("estimate") is False]


def stale_periods(data: dict) -> List[str]:
    """Reported periods that at least one file still carries as an estimate (a printout taken before the report)."""
    periods = data.get("periods") or {}
    found = set()
    for l in data.get("lines", []):
        for pid, e in (l.get("est") or {}).items():
            if e and (periods.get(pid) or {}).get("estimate") is False and pid in (l.get("values") or {}):
                found.add(pid)

    def when(pid: str) -> Tuple[int, int]:
        t = parse_pid(pid)
        return (t[1], t[2] or 5) if t else (0, 0)
    return sorted(found, key=when)


def _merged(data: dict, label: str, section: Optional[str], exclude_sections: Optional[List[str]],
            source: Optional[str]) -> Tuple[Dict[str, float], Dict[str, Tuple[str, str]], Dict[str, bool]]:
    """Values for a label merged across files, for each period the (source, file) it came from, and
    whether that figure sits in an estimate column.
    Within one file only the first line with that label counts (Bloomberg repeats balance-sheet
    labels in the working-capital block, after the statement line), unless a section is named.
    Across files a value from an actual column beats one from an estimate column; otherwise
    Bloomberg consensus wins, then any other file, and a CapIQ export only fills what is left."""
    key = _norm(label)
    excl = [_norm(s) for s in (exclude_sections or [])]
    out: Dict[str, float] = {}
    owner: Dict[str, Tuple[str, str]] = {}
    is_est: Dict[str, bool] = {}
    seen_files = set()
    for l in sorted(data["lines"], key=_line_rank):
        if _norm(l["label"]) != key:
            continue
        sec = _norm(l.get("section") or "")
        if section and sec != _norm(section):
            continue
        if excl and any(sec.startswith(e) for e in excl):
            continue
        if source and (l.get("source") or "") != source:
            continue
        if not l["values"]:
            continue                # a row with no figure (dashes) does not stand in for the line of the same name below it
        if not section:
            fkey = (l["file"], l.get("sheet"))
            if fkey in seen_files:
                continue
            seen_files.add(fkey)
        ests = l.get("est") or {}
        for pid, v in l["values"].items():
            e = ests.get(pid, data["periods"].get(pid, {}).get("estimate", False))
            if pid not in out or (is_est.get(pid, True) and not e):
                out[pid] = v
                is_est[pid] = e
                owner[pid] = (l.get("source") or "", l.get("file") or "")
    return out, owner, is_est


def series(data: dict, label: str, section: Optional[str] = None, exclude_sections: Optional[List[str]] = None,
           source: Optional[str] = None) -> Dict[str, float]:
    """Values for a label merged across files (see merged_series for the order of the sources)."""
    return merged_series(data, label, section, exclude_sections, source)[0]


GIVEN = "given"         # the source of a figure the decisions give for a data line (see DataView in spec_builder)


def source_name(source: Optional[str], fname: Optional[str] = None) -> str:
    """What a source is called in the build notes."""
    if source == GIVEN:
        return "Given during the build"
    return ("Bloomberg consensus", "Other file in the folder", "CapIQ export")[source_rank(source, fname)]


def sections_in(data: dict) -> List[str]:
    """Distinct section names in order of first appearance."""
    out: List[str] = []
    for l in data["lines"]:
        sec = l.get("section") or ""
        if sec and sec not in out:
            out.append(sec)
    return out


def series_pref(data: dict, label: str, prefs: List[str], exclude_sections: Optional[List[str]] = None) -> Tuple[Dict[str, float], Optional[str]]:
    """Series for a label read from the first preferred section (prefix match, in order) that
    has it; otherwise the plain lookup with the exclusions. Returns (values, section used)."""
    secs = sections_in(data)
    has_q = lambda s: any(pid[1:2] == "Q" for pid in s)
    first = None
    for pref in prefs:
        key = _norm(pref)
        for sec in secs:
            if _norm(sec).startswith(key):
                s = series(data, label, sec)
                if s and has_q(s):
                    return s, sec
                if s and first is None:
                    first = (s, sec)
    # a preferred section with annual values only (a CapIQ annual export) loses to a quarterly
    # series found anywhere else that is not excluded
    fb = series(data, label, None, exclude_sections)
    if fb and (has_q(fb) or first is None):
        return fb, None
    return first if first else (fb, None)


def _norm(s: str) -> str:
    return re.sub(r"[^a-z0-9%]+", " ", str(s).lower()).strip()


def main(argv: List[str]):
    if not argv:
        print(__doc__); return
    out_path = None
    files = []
    i = 0
    while i < len(argv):
        a = argv[i]
        if a.startswith("--out="):
            out_path = a[6:]
        elif a == "--out" and i + 1 < len(argv):
            out_path = argv[i + 1]; i += 1
        elif not a.startswith("--"):
            files.append(a)
        i += 1
    parsed = parse_files(files)
    per_file = []
    for f, d in zip(files, parsed):
        acts = [p for p, i in d.get("periods", {}).items() if p[1:2] == "Q" and i.get("estimate") is False]
        ests = [p for p, i in d.get("periods", {}).items() if p[1:2] == "Q" and i.get("estimate") is True]
        key = lambda p: parse_pid(p)[1:]
        per_file.append((Path(f).name, max(acts, key=key) if acts else None, max(ests, key=key) if ests else None, d.get("source")))
    merged = merge(parsed)
    held = set(merged.get("held_back") or [])
    if held:
        redo = []
        for (n, a, e, s), d in zip(per_file, parsed):
            acts = [p for p, i in d.get("periods", {}).items() if p[1:2] == "Q" and i.get("estimate") is False and p not in held]
            redo.append((n, max(acts, key=lambda p: parse_pid(p)[1:]) if acts else None, e, s))
        per_file = redo
    merged["per_file"] = [{"file": n, "last_actual_quarter": a, "last_estimate_quarter": e, "source": s} for n, a, e, s in per_file]
    distinct = {a for _, a, _, _ in per_file if a}
    if len(distinct) > 1:
        merged["warnings"] = merged.get("warnings", []) + [
            "files disagree on the last reported quarter: " + ", ".join(f"{n} -> {a}" for n, a, _, _ in per_file if a)
            + f"; {merged.get('last_actual_quarter')} is taken as reported. A line that only an older file carries keeps that file's estimate "
              "for it until a fresh printout or the reported figure is given (the build lists those lines)"]
    merged["files"] = [Path(f).name for f in files]
    if out_path:
        Path(out_path).write_text(json.dumps(merged, indent=1, default=str), encoding="utf-8")
        print("wrote", out_path)
    print(json.dumps({k: merged[k] for k in ("ticker", "currency", "fy_end_month", "fy_end_assumed", "first_quarter",
                                             "last_actual_quarter", "last_estimate_quarter", "n_lines")}, indent=1))
    for pf in merged["per_file"]:
        print(f"  {pf['file']}: source={pf['source']} last actual={pf['last_actual_quarter']} last estimate={pf['last_estimate_quarter']}")
    for w in merged.get("warnings", []):
        print("WARNING:", w)
    secs = Counter((l["section"] or "-") for l in merged["lines"])
    print("sections:", dict(secs.most_common(30)))
    if merged["corrections"]:
        print("lost decimal points put back (the build notes list the lines the model reads):")
        for c in merged["corrections"]:
            print(f"  {c['file']} | {c['label']} | {c['period']}: {c['was']} -> {c['now']}")
    if merged["unresolved_suspects"]:
        print("suspect values left as printed (a lost decimal point with nothing to say where it belongs; the build notes list the lines the model reads):")
        for u in merged["unresolved_suspects"]:
            print(f"  {u['file']} | {u['label']} | {u['period']}: {u['value']}")


if __name__ == "__main__":
    main(sys.argv[1:])
