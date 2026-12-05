"""Side-build tabs (ARPU bridge, margin bridge, ...): free-form sheets rendered from a
small cell/table spec so the house style is kept without hand-formatting.

spec = {
  "name": "ARPU Bridge", "zoom": 70, "widths": {"B": 59.9, "C": 9.4, ...},
  "cells": [ {"cell": "B2", "value": "27E Pricing ARPU Bridge", "bold": true},
             {"cell": "C3", "value": 170, "fmt": "bps"},
             {"cell": "C7", "value": "=(C3-C4+C5)*3/C6", "fmt": "bps", "bold": true, "fill": "E8E8E8"} ],
  "period_tables": [ {"anchor": "B13", "from": "1Q26", "lines": {
        "samples": {"label": "Clinical samples (k)", "fmt": "amount", "values": {"1Q26": 410, ...}, "dsl": "=[samples@py]*1.12", "fy": "sum"},
        "price":   {"label": "Revenue per sample", "fmt": "number1", "dsl": "={Revenue Build!clin_cons}/[samples]*1000"},
        "rev":     {"label": "Clinical consumables", "fmt": "amount", "dsl": "=[samples]*[price]/1000", "fy": "sum"} } } ]
}

A period table is a block of rows across the model's periods: the period labels in the anchor row
from the column after the anchor, one row per line beneath, the line's label in the anchor column.
A cell takes the line's own figure or formula for that period ("values"), else the line's formula
for every period ("dsl"), else stays empty. Inside a table formula:

  [key]          the cell of line `key` of the same table in this period's column
  [key@pq]       the same in the column before; [key@py] the same period a year earlier
  {Sheet!line}   a model line in this period, as on the build sheets (tokens of the engine)

A cell whose formula points at a column the table does not have is left empty. "fy" on a line
makes the total column of a year that has its quarters in the table "sum", "avg" or "last" of them.

Other sheets link to side-build cells by address (e.g. ='ARPU Bridge'!F3/10000 typed in a
driver's Base row), so keep output cells at stable addresses; a driver links to a table row
with {side:<tab>!<key>}, which the spec builder turns into the cell of each period.
Values are written as given: numbers blue, formulas black, cross-sheet formulas green.
"""
from __future__ import annotations

import re
from typing import Dict, Optional, Tuple

from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

from .. import styles as S
from ..engine import BS, CFS, DCF, DRIVERS, IS, MARGIN, REV, TEARSHEET, ModelContext
from ..periods import PeriodAxis

LOCAL = re.compile(r"\[([A-Za-z_][A-Za-z0-9_]*)(?:@(pq|py))?\]")


def build_side_build(ctx: ModelContext, spec: dict):
    ws = ctx.wb.create_sheet(spec["name"])
    ws.sheet_view.showGridLines = False
    if spec.get("zoom"):
        ws.sheet_view.zoomScale = spec["zoom"]
    ws.column_dimensions["A"].width = 2.0
    ws.column_dimensions["B"].width = 56.0
    for k, v in (spec.get("widths") or {}).items():
        ws.column_dimensions[k].width = v
    from ..engine import SheetBuilder
    res = SheetBuilder.resolver(ctx, spec["name"])
    anchor = ctx.axis.first()
    for c in spec.get("cells") or []:
        cell = ws[c["cell"]]
        v = c.get("value")
        if isinstance(v, str) and v.startswith("=") and "{" in v:
            v = res.formula(v, anchor)
        color = c.get("color")
        if color is None and v is not None:
            color = S.color_for(v)
        fill_rgb = c.get("fill")
        if fill_rgb and len(fill_rgb) == 6:
            fill_rgb = "FF" + fill_rgb
        S.style_cell(cell, v, fmt=c.get("fmt"), bold=c.get("bold", False), italic=c.get("italic", False),
                     color=color or S.BLACK, fill_rgb=fill_rgb, top=c.get("top", False), bottom=c.get("bottom", False),
                     align=c.get("align"))
        if c.get("note"):
            ctx.notes.append((spec["name"], c["cell"], c["note"]))
    for m in spec.get("merge") or []:
        ws.merge_cells(m)
    for t in spec.get("period_tables") or []:
        _period_table(ctx, ws, t, res)
    return ws


def table_layout(axis: PeriodAxis, t: dict) -> Tuple[PeriodAxis, int, int, Dict[str, int]]:
    """Where a period table sits: (its periods with their columns on the tab, the label column,
    the header row, {line key: row})."""
    col_letter, row = coordinate_from_string(t["anchor"])
    col0 = column_index_from_string(col_letter)
    sub = axis.sub_axis(t.get("from") or axis.first().pid, start_col=col0 + 1)
    lines = t.get("lines") or t.get("line_ids") or {}
    return sub, col0, row, {key: row + 1 + i for i, key in enumerate(lines)}


def table_cells(axis: PeriodAxis, spec: dict) -> Dict[str, Dict[str, str]]:
    """{line key: {period id: cell address}} for the period-table cells of one side build that hold
    something (a figure, or a formula whose own columns are all in the table)."""
    out: Dict[str, Dict[str, str]] = {}
    for t in spec.get("period_tables") or []:
        try:
            sub, _, _, rows = table_layout(axis, t)
            plan = cell_plan(axis, t, sub, rows)
        except Exception:
            continue
        for (key, pid), v in plan.items():
            if v is not None:
                out.setdefault(key, {})[pid] = f"{sub.by_id[pid].letter}{rows[key]}"
    return out


def cell_plan(axis: PeriodAxis, t: dict, sub: PeriodAxis, rows: Dict[str, int]) -> Dict[Tuple[str, str], object]:
    """What each cell of a period table takes, as {(line key, period id): number, formula or None}: the line's
    own entry for the period, else the year rule for a total column, else the line's formula; with [key]
    references written as cells of the table. None where a formula asks for a column the table does not have.
    Model tokens ({Sheet!line}) are still in the formulas; the build resolves them."""
    return _plan(axis, t, sub, rows)[0]


def _plan(axis: PeriodAxis, t: dict, sub: PeriodAxis, rows: Dict[str, int]):
    """cell_plan, with the table's own cells each cell reads: (plan, {(key, pid): {(key, pid), ...}})."""
    lines = t.get("lines") or t.get("line_ids") or {}
    reads: Dict[Tuple[str, str], set] = {}

    def local(formula: str, p, me) -> Optional[str]:
        missing = False
        seen = set()

        def ref(m):
            nonlocal missing
            key, rel = m.group(1), m.group(2)
            if key not in rows:
                raise KeyError(f"no line {key!r} in the table (asked for by {formula})")
            main = axis.by_id.get(p.pid)
            q = p
            if rel:
                prev = None if main is None else (axis.prior_period(main) if rel == "pq" else axis.prior_year(main))
                q = sub.by_id.get(prev.pid) if prev is not None else None
            if q is None:
                missing = True
                return "#MISSING"
            seen.add((key, q.pid))
            return f"{get_column_letter(q.col)}{rows[key]}"

        out = LOCAL.sub(ref, formula)
        if missing:
            return None
        reads[me] = seen
        return out

    plan: Dict[Tuple[str, str], object] = {}
    for key, line in lines.items():
        r = rows[key]
        vals = line.get("values") or {}
        for p in sub.periods:
            v = vals.get(p.pid)
            if v is None:
                qs = sub.quarters_of(p.fy) if (p.kind == "FY" and line.get("fy")) else []
                if qs:
                    first, last = f"{get_column_letter(qs[0].col)}{r}", f"{get_column_letter(qs[-1].col)}{r}"
                    how = str(line["fy"]).lower()
                    # an average of quarters that hold nothing yet is an error in Excel, so it shows nothing until they do
                    v = f"={last}" if how == "last" else (f'=IFERROR(AVERAGE({first}:{last}),"")' if how.startswith("av") else f"=SUM({first}:{last})")
                    reads[(key, p.pid)] = {(key, qs[-1].pid)} if how == "last" else {(key, q.pid) for q in qs}
                else:
                    v = line.get("dsl")
                    if isinstance(v, str) and v.startswith("="):
                        v = local(v, p, (key, p.pid))
            elif isinstance(v, str) and v.startswith("="):
                v = local(v, p, (key, p.pid))
            plan[(key, p.pid)] = v
    return plan, reads


def _loops(reads: Dict[Tuple[str, str], set]) -> list:
    """Groups of table cells that read each other in a circle (a cell that reads itself included)."""
    index: Dict[Tuple[str, str], int] = {}
    low: Dict[Tuple[str, str], int] = {}
    on: set = set()
    stack: list = []
    found: list = []
    n = 0
    for root in list(reads):
        if root in index:
            continue
        work = [(root, iter(sorted(reads.get(root) or ())))]
        index[root] = low[root] = n
        n += 1
        stack.append(root)
        on.add(root)
        while work:
            node, it = work[-1]
            step = None
            for nxt in it:
                if nxt not in index:
                    step = nxt
                    break
                if nxt in on:
                    low[node] = min(low[node], index[nxt])
            if step is not None:
                index[step] = low[step] = n
                n += 1
                stack.append(step)
                on.add(step)
                work.append((step, iter(sorted(reads.get(step) or ()))))
                continue
            work.pop()
            if work:
                parent = work[-1][0]
                low[parent] = min(low[parent], low[node])
            if low[node] == index[node]:
                group = []
                while True:
                    x = stack.pop()
                    on.discard(x)
                    group.append(x)
                    if x == node:
                        break
                if len(group) > 1 or node in (reads.get(node) or ()):
                    found.append(group)
    return found


OWN_TABS = (DRIVERS, REV, MARGIN, IS, BS, CFS, DCF, TEARSHEET, "Variance", "Cover", "|", "||", "|||", "History")
KEY = re.compile(r"[A-Za-z_][A-Za-z0-9_]*")


def name_problems(specs: list, own=OWN_TABS) -> list:
    """What is wrong with the tab names of the side builds, in words: no name, a name Excel does not
    take (over 31 characters, one of [ ] : * ? / \\, an apostrophe or a space at either end), the name of
    one of the model's own tabs, or one name twice."""
    out, seen = [], set()
    taken = {str(n).strip().lower() for n in own}
    for i, s in enumerate(specs or []):
        if not isinstance(s, dict):
            out.append(f"side build {i + 1}: it must be a spec with a \"name\" (and \"cells\" or \"period_tables\")")
            continue
        name = s.get("name")
        if not isinstance(name, str) or not name.strip():
            out.append(f"side build {i + 1}: it needs a \"name\", the name of its tab")
            continue
        where = f"side build \"{name}\""
        if len(name) > 31:
            out.append(f"{where}: the name has {len(name)} characters and a tab name takes 31 at most")
        if any(ch in name for ch in "[]:*?/\\"):
            out.append(f"{where}: a tab name cannot hold any of [ ] : * ? / \\")
        if name != name.strip() or name.startswith("'") or name.endswith("'"):
            out.append(f"{where}: a tab name cannot start or end with a space or an apostrophe")
        low = name.strip().lower()
        if low in taken:
            out.append(f"{where}: that is the name of one of the model's own tabs; give the side build another")
        elif low in seen:
            out.append(f"{where}: two side builds have this name; each needs its own")
        seen.add(low)
    return out


def table_problems(axis: PeriodAxis, spec: dict) -> list:
    """What is wrong with the period tables of one side build, in words: a table without lines or an
    anchor, a start that is not a period of the model, a year rule or a formula written wrongly, a formula
    that names a line the table does not have, lines that are formulas of each other in the same periods
    (Excel would open the model with a circular-reference warning)."""
    out = []
    name = spec.get("name") or "side build"
    for t in spec.get("period_tables") or []:
        if not isinstance(t, dict):
            out.append(f"{name}: a period table must be {{\"anchor\", \"from\", \"lines\"}}")
            continue
        where = f"{name}, period table at {t.get('anchor') or '?'}"
        lines = t.get("lines") or t.get("line_ids") or {}
        if not t.get("anchor") or not isinstance(lines, dict) or not lines:
            out.append(f"{where}: it needs an \"anchor\" cell and \"lines\"")
            continue
        start = t.get("from")
        if start and start not in axis.by_id:
            out.append(f"{where}: \"from\" is {start!r}, which is not a period of the model "
                       f"(its periods run from {axis.first().pid} to {axis.periods[-1].pid})")
            continue
        bad = False
        for key, line in lines.items():
            if not isinstance(line, dict):
                out.append(f"{where}: line \"{key}\" must be {{\"label\", \"fmt\", \"values\", \"dsl\", \"fy\"}}")
                bad = True
                continue
            if not KEY.fullmatch(str(key)):
                out.append(f"{where}: the line key \"{key}\" must be letters, digits and _ (no spaces), starting with a letter, "
                           f"so that formulas and links can name it")
            fy = line.get("fy")
            if fy not in (None, "") and not (str(fy).lower() in ("sum", "last") or str(fy).lower().startswith("av")):
                out.append(f"{where}: line \"{key}\" has \"fy\": {fy!r}; it takes \"sum\", \"avg\" or \"last\"")
            dsl = line.get("dsl")
            if isinstance(dsl, str) and dsl.strip() and not dsl.startswith("="):
                out.append(f"{where}: the formula of line \"{key}\" must start with = (it is {dsl[:40]!r})")
            if "values" in line and line["values"] is not None and not isinstance(line["values"], dict):
                out.append(f"{where}: \"values\" of line \"{key}\" must be {{period: figure or formula}}")
                bad = True
        if bad:
            continue
        try:
            sub, _, _, rows = table_layout(axis, t)
            plan, reads = _plan(axis, t, sub, rows)
        except Exception as e:
            out.append(f"{where}: {e.args[0] if e.args else e}")
            continue
        left = {}
        for (key, pid), v in plan.items():
            m = re.search(r"\[[^\[\]]*\]", v) if isinstance(v, str) and v.startswith("=") else None
            if m and key not in left:
                left[key] = m.group(0)
        for key, what in left.items():
            out.append(f"{where}: the formula of line \"{key}\" holds {what}, which is not a line of the table written "
                       f"[key], [key@pq] or [key@py]")
        order = {p.pid: i for i, p in enumerate(sub.periods)}
        seen = {}
        for group in _loops(reads):
            keys = tuple(k for k in lines if any(k == g[0] for g in group))
            pids = seen.setdefault(keys, [])
            for _, pid in group:
                if pid not in pids:
                    pids.append(pid)
        for keys, pids in seen.items():
            pids.sort(key=lambda pid: order.get(pid, 0))
            who = " and ".join(f"\"{k}\"" for k in keys)
            how = "is a formula of itself" if len(keys) == 1 else "are formulas of each other"
            out.append(f"{where}: {who} {how} in {', '.join(pids)}; one of them needs a figure, or a formula that does not come back to it, in those periods")
    return out


def _period_table(ctx: ModelContext, ws, t: dict, res):
    """A labelled set of rows across a period header, starting at `anchor` (the label column)."""
    lines = t.get("lines") or t.get("line_ids") or {}
    if not lines:
        raise ValueError(f"period table at {t['anchor']} has no 'lines'")
    sub, col0, row, rows = table_layout(ctx.axis, t)
    plan = cell_plan(ctx.axis, t, sub, rows)
    for p in sub.periods:
        S.style_cell(ws.cell(row=row, column=p.col), p.label, bold=True, color=S.BLACK, align="right")
    if t.get("title"):
        S.style_cell(ws.cell(row=row, column=col0), t["title"], bold=True, color=S.BLACK)
    for key, line in lines.items():
        r = rows[key]
        bold = line.get("bold", False)
        S.style_cell(ws.cell(row=r, column=col0), line.get("label", key), bold=bold, italic=line.get("italic", False), color=S.BLACK)
        fill_rgb = line.get("fill")
        if fill_rgb and len(fill_rgb) == 6:
            fill_rgb = "FF" + fill_rgb
        for p in sub.periods:
            v = plan.get((key, p.pid))
            if isinstance(v, str) and v.startswith("=") and "{" in v:
                main = ctx.axis.by_id.get(p.pid)
                v = res.formula(v, main) if main is not None else None
            if v is None:
                if not line.get("dsl"):
                    # a row typed by hand: a cell with no figure is an input waiting for one, so it is styled as an input
                    S.style_cell(ws.cell(row=r, column=p.col), None, fmt=line.get("fmt"), bold=bold, italic=line.get("italic", False),
                                 color=line.get("color") or S.BLUE, fill_rgb=fill_rgb, top=line.get("top", False), bottom=line.get("bottom", False))
                continue
            S.style_cell(ws.cell(row=r, column=p.col), v, fmt=line.get("fmt"), bold=bold, italic=line.get("italic", False),
                         color=line.get("color") or S.color_for(v), fill_rgb=fill_rgb, top=line.get("top", False), bottom=line.get("bottom", False))
