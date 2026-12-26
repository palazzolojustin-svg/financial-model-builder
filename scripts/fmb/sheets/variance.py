"""Variance tab: one block per cased driver, Street | Mine for every projected period.

Each block flexes one driver and holds every other cased driver at Base, so the
tab shows how that driver alone moves revenue, gross profit, EBITDA, EBIT and EPS
against the Street, period by period. The line under the header is the driver
itself; under it sits one case toggle per projected period. A fiscal year that
has quarters carries a toggle too: its quarters follow it until a case is picked
on a quarter. Nothing on this tab moves with the main case selector.

How it calculates
    A Scenario cell on this tab rests at 0. The Active row of every cased driver
    on Drivers & Casing reads the main selector only while Scenario is 0. A
    what-if data table sets Scenario to 1, 2, 3 ... in turn and recalculates the
    model each time: in scenario k, driver k takes its own line on this tab and
    every other cased driver is held at Base. The "Mine" cells read that table.
    The table sits under the last block, folded away under its title row.

The layout is computed before any sheet is written (VarianceLayout), because the
Active rows on Drivers & Casing point at cells of this tab.
"""
from __future__ import annotations

from typing import Dict, List, Optional

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import DataTableFormula

from .. import styles as S
from ..engine import DRIVERS, IS, ModelContext

VARIANCE = "Variance"
NAVY, GREY, YELLOW = "FF26378C", "FFF2F2F2", "FFFDFFC9"
RED = "FFFF0000"
FONT, SIZE = "Garamond", 14
CASE_FMT = "0;-0;;@"          # a toggle shows a case name; a text-only format would store a re-typed =link as text
PCT_FMT = "0.0%;(0.0%)"
DELTA_FMT = '0.0%;[Red](0.0%);[Color16]"-"'
BPS_DELTA_FMT = '0" bps";[Red](0" bps");[Color16]"-"'
ROW_H, THIN_H = 21.0, 5.0
CASE_RANK = ["Blowout", "Bull", "Base", "Bear", "Disaster"]

_thin = Side(style="thin", color="FF000000")
_dot = Side(style="dotted", color="FF000000")
_CENTER = Alignment(horizontal="center", vertical="center")
_ACROSS = Alignment(horizontal="centerContinuous", vertical="center")


def _left(indent: int = 0) -> Alignment:
    return Alignment(horizontal="left", vertical="center", indent=indent)


def _font(bold: bool = False, italic: bool = False, color: str = S.BLACK, underline: Optional[str] = None) -> Font:
    return Font(name=FONT, size=SIZE, bold=bold, italic=italic, color=color, underline=underline)


def _edge(c, **sides):
    b = c.border
    c.border = Border(left=sides.get("left", b.left), right=sides.get("right", b.right),
                      top=sides.get("top", b.top), bottom=sides.get("bottom", b.bottom))


def _put(ws, col: int, row: int, value=None, font: Optional[Font] = None, fmt: Optional[str] = None,
         fill: Optional[str] = None, align: Optional[Alignment] = _CENTER):
    c = ws.cell(row=row, column=col)
    if value is not None:
        c.value = S.as_filed(value)
    if font is not None:
        c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if align is not None:
        c.alignment = align
    return c


def _short(p) -> str:
    """Period label as the tab writes it: 4Q26E, FY26A, FY29E."""
    if p.kind == "Q":
        return f"{p.q}Q{p.fy % 100:02d}{'E' if p.estimate else ''}"
    return f"FY{p.fy % 100:02d}{'E' if p.estimate else 'A'}"


def driver_number_format(fmt: Optional[str]) -> str:
    return {"pct_plain": PCT_FMT, "pct": PCT_FMT, "pct_s": PCT_FMT, "amount_s": "#,##0.0;(#,##0.0)", "amount": "#,##0.0;(#,##0.0)",
            "shares": "#,##0.00;(#,##0.00)", "mult": '0.0"x"', "bps": '0"bps";(0"bps")',
            "price": S.NUMBER_FORMATS.get("price", "0.00")}.get(fmt or "pct_plain", S.NUMBER_FORMATS.get(fmt or "", PCT_FMT))


class VarianceLayout:
    """Where everything sits on the Variance tab."""

    def __init__(self, ctx: ModelContext, cfg: dict, drivers: List[dict]):
        ax = ctx.axis
        self.cfg = cfg
        self.base = "Base" if "Base" in ctx.cases else ctx.cases[len(ctx.cases) // 2]
        self.case_names = [c for c in CASE_RANK if c in ctx.cases] + [c for c in ctx.cases if c not in CASE_RANK]
        # one block per cased driver; a single-constant driver (a price point) has no period line to flex
        self.drivers = [d for d in drivers if d.get("cased", True) and not d.get("single")]
        self.k = {d["id"]: i for i, d in enumerate(self.drivers, 1)}
        self.proj = [p for p in ax.periods if p.estimate]                    # every projection column, year totals included
        self.fyq = [p for p in self.proj if p.kind == "FY" and not p.annual_only]
        self.driven = {p.pid for p in self.proj if p.kind == "Q" or p.annual_only}
        act_q = ax.actual_quarters()[-4:]
        act_fy = ax.last_actual_fy() or next((p for p in reversed(ax.periods) if p.kind == "FY" and not p.estimate), None)
        self.act = act_q + ([act_fy] if act_fy is not None else [])
        self.groups = [g for g in (cfg.get("rows") or []) if g.get("line")]
        first = 3 + len(self.act)
        self.acol = {p.pid: 3 + i for i, p in enumerate(self.act)}
        self.scol = {p.pid: first + 2 * j for j, p in enumerate(self.proj)}   # Street
        self.mcol = {p.pid: first + 2 * j + 1 for j, p in enumerate(self.proj)}   # Mine
        self.margin = first + 2 * len(self.proj)                             # narrow column closing the dotted boxes
        self.off: Dict[str, int] = {"hdr1": 0, "hdr2": 1, "driver": 2, "case": 3, "thin0": 4}
        o = 6
        for g in self.groups:
            key = g["key"]
            self.off[key] = o
            o += 1
            if g.get("margin"):
                self.off[key + "_m"] = o
                o += 1
            if g.get("kind") != "pct":
                self.off[key + "_g"] = o
                o += 1
            self.off[key + "_d"] = o
            self.off[key + "_thin"] = o + 1
            o += 3
        self.block_h = o + 2
        n = len(self.drivers)
        self.top = {k: 2 + (k - 1) * self.block_h for k in range(1, n + 1)}
        e0 = 2 + n * self.block_h
        self.e_title, self.idx_row = e0, e0 + 1
        self.e_metric, self.e_period, self.e_head = e0 + 3, e0 + 4, e0 + 5
        self.scen = f"$C${self.idx_row}"

    @property
    def active(self) -> bool:
        return bool(self.drivers) and bool(self.proj) and bool(self.groups)

    def row(self, k: int, name: str) -> int:
        return self.top[k] + self.off[name]

    def ecol(self, m: int, j: int) -> int:                       # scenario-table column of group m, projection j
        return 4 + m * len(self.proj) + j

    def tcol(self, k: int, f: int) -> int:                       # driver k's own line in full-year column f
        return 4 + len(self.groups) * len(self.proj) + (k - 1) * len(self.fyq) + f

    @property
    def last_ecol(self) -> int:
        if self.fyq:
            return self.tcol(len(self.drivers), len(self.fyq) - 1)
        return self.ecol(len(self.groups) - 1, len(self.proj) - 1)

    def erow(self, k: int) -> int:
        return self.e_head + k

    def toggle(self, k: int, pid: str) -> str:
        return f"{L(self.mcol[pid])}{self.row(k, 'case')}"

    def year_toggle(self, k: int, p) -> Optional[str]:
        """The full-year toggle a quarter follows, or None."""
        if p.kind != "Q":
            return None
        fy = next((f for f in self.fyq if f.fy == p.fy), None)
        return self.toggle(k, fy.pid) if fy is not None else None

    def driver_cell(self, k: int, pid: str) -> str:
        return f"{L(self.mcol[pid])}{self.row(k, 'driver')}"

    def case_ref(self) -> str:
        """The case every cased formula should read: the main selector, or Base while the table runs."""
        return f"IF('{VARIANCE}'!{self.scen}=0,'{DRIVERS}'!$B$5,\"{self.base}\")"

    def active_formula(self, driver_id: str, pid: str, first_row: int, last_row: int) -> str:
        """Active-row formula of a cased driver on Drivers & Casing ({col} is filled in by the engine)."""
        scen = f"'{VARIANCE}'!{self.scen}"
        pick = (f"SUMIF($B${first_row}:$B${last_row},IF({scen}=0,$B$5,\"{self.base}\"),"
                f"{{col}}{first_row}:{{col}}{last_row})")
        k = self.k.get(driver_id)
        if k is None or pid not in self.driven:
            return "=" + pick
        return f"=IF({scen}={k},'{VARIANCE}'!{self.driver_cell(k, pid)},{pick})"


def _line_cell(ctx: ModelContext, sheet: str, token: str, pid: str) -> Optional[str]:
    """'Sheet'!A1 of a model line (or line.sub) in a period, or None when it is not there."""
    row = ctx.registry.get((sheet, token))
    p = ctx.sheet_axis(sheet).by_id.get(pid)
    if row is None or p is None:
        return None
    return f"'{sheet}'!{p.letter}{row}"


def _target_cell(ctx: ModelContext, d: dict, pid: str) -> Optional[str]:
    """Cell of the build row a driver lands on (its realised history and implied full-year figure)."""
    t = d.get("target") or {}
    if not t.get("line"):
        return None
    token = t["line"] + ("." + t["sub"] if t.get("sub") else "")
    found = ctx.find(token)
    if not found:
        return None
    return _line_cell(ctx, found[0], token, pid)


def build_variance(ctx: ModelContext, lay: VarianceLayout, ws) -> dict:
    """Write the tab. Call after every other sheet is laid out, so line rows are known."""
    cfg = lay.cfg
    ax = ctx.axis
    amount_fmt = cfg.get("amount_fmt") or "#,##0;(#,##0)"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    ws.column_dimensions["A"].width = 1.5
    ws.column_dimensions["B"].width = 44
    last_col = lay.margin - 1
    for col in range(3, last_col + 1):
        ws.column_dimensions[L(col)].width = 10.5
    ws.column_dimensions[L(lay.margin)].width = 1.2
    names_list = ",".join(lay.case_names)
    dv = DataValidation(type="list", formula1=f'"{names_list}"', allow_blank=False, showErrorMessage=True,
                        errorTitle="Case", error="Pick one of: " + ", ".join(lay.case_names) + ".")
    ws.add_data_validation(dv)

    def height(r: int, h: float = ROW_H):
        ws.row_dimensions[r].height = h

    def fmt_of(g: dict) -> str:
        if g.get("fmt"):
            return g["fmt"]
        return {"eps": "0.00;(0.00)", "pct": PCT_FMT}.get(g.get("kind") or "amount", amount_fmt)

    def model_cell(g: dict, pid: str) -> Optional[str]:
        token = g["line"] + ("." + g["sub"] if g.get("sub") else "")
        return _line_cell(ctx, g.get("sheet") or IS, token, pid)

    def year_ago(g: dict, p, kind: str, row: int) -> Optional[str]:
        """Cell holding the same line one year earlier, for a display column of `kind` (street or mine)."""
        pp = ax.prior_year(p)
        if pp is None:
            return None
        if pp.estimate and pp.pid in lay.mcol:
            if kind == "street":
                return f"{L(lay.scol[pp.pid])}{row}" if (g.get("street") or {}).get(pp.pid) is not None else None
            return f"{L(lay.mcol[pp.pid])}{row}"
        if pp.pid in lay.acol:
            return f"{L(lay.acol[pp.pid])}{row}"
        return model_cell(g, pp.pid)

    first_m, last_m = L(lay.mcol[lay.proj[0].pid]), L(lay.mcol[lay.proj[-1].pid])
    cells: dict = {"sheet": VARIANCE, "scenario": f"C{lay.idx_row}", "blocks": {}, "toggles": {}, "driver_cells": {},
                   "street_cols": {pid: L(c) for pid, c in lay.scol.items()}, "mine_cols": {pid: L(c) for pid, c in lay.mcol.items()},
                   "act_cols": {pid: L(c) for pid, c in lay.acol.items()}, "rows": {}}
    rev_key = lay.groups[0]["key"]

    for d in lay.drivers:
        k = lay.k[d["id"]]
        dfmt = driver_number_format(d.get("fmt"))
        first_case = ctx.registry[(DRIVERS, f"drv:{d['id']}:{ctx.cases[0]}")]
        last_case = ctx.registry[(DRIVERS, f"drv:{d['id']}:{ctx.cases[-1]}")]
        first_case, last_case = min(first_case, last_case), max(first_case, last_case)
        R = lambda name, _k=k: lay.row(_k, name)
        cells["blocks"][d["id"]] = {"k": k, "top": R("hdr1"), "driver_row": R("driver"), "case_row": R("case")}
        cells["toggles"][d["id"]] = {p.pid: lay.toggle(k, p.pid) for p in lay.proj}
        cells["driver_cells"][d["id"]] = {p.pid: lay.driver_cell(k, p.pid) for p in lay.proj}
        # ---- header: navy band, period labels, Street | Mine
        h1, h2 = R("hdr1"), R("hdr2")
        height(h1)
        height(h2)
        for col in range(3, last_col + 1):
            ws.cell(row=h1, column=col).fill = PatternFill("solid", fgColor=NAVY)
            ws.cell(row=h2, column=col).fill = PatternFill("solid", fgColor=NAVY)
        _edge(ws.cell(row=h2, column=2), bottom=_thin)
        for p in lay.act:
            _put(ws, lay.acol[p.pid], h1, _short(p), _font(True, color=S.WHITE, underline="single"))
        for p in lay.proj:
            s, m = lay.scol[p.pid], lay.mcol[p.pid]
            _put(ws, s, h1, _short(p), _font(True, color=S.WHITE, underline="single"), align=_ACROSS)
            ws.cell(row=h1, column=m).alignment = _ACROSS
            _put(ws, s, h2, "Street", _font(True, color=S.WHITE))
            c = _put(ws, m, h2, "Mine", _font(True), fill=S.WHITE)
            _edge(c, top=_thin, left=_thin, right=_thin)
        # ---- the driver line and its per-period case toggles
        r_d, r_c, r_t = R("driver"), R("case"), R("thin0")
        height(r_d)
        height(r_c)
        height(r_t, THIN_H)
        height(r_t + 1, THIN_H)
        _put(ws, 2, r_d, d.get("label") or d["id"], _font(True), align=_left())
        _put(ws, 2, r_c, "Case", _font(italic=True), align=_left(1))
        for p in lay.act:
            # realised value: the build row the driver lands on (blank where the build has no figure yet,
            # such as growth in the first year of history)
            ref = _target_cell(ctx, d, p.pid)
            if ref:
                _put(ws, lay.acol[p.pid], r_d, f'=IF({ref}="","",{ref})', _font(True), dfmt)
        names = f"'{DRIVERS}'!$B${first_case}:$B${last_case}"
        for p in lay.proj:
            m = lay.mcol[p.pid]
            for r in (r_d, r_c, r_t):
                _edge(ws.cell(row=r, column=m), left=_thin, right=_thin)
            _edge(ws.cell(row=r_t, column=m), bottom=_thin)
            tog = f"{L(m)}{r_c}"
            dv.add(tog)
            if p.pid not in lay.driven:
                # a full year has no input of its own: its toggle sets its quarters, and the driver's
                # line shows what those quarters add up to
                _put(ws, m, r_c, lay.base, _font(color=S.BLUE), CASE_FMT)
                if _target_cell(ctx, d, p.pid):
                    _put(ws, m, r_d, f"=${L(lay.tcol(k, lay.fyq.index(p)))}${lay.erow(k)}", _font(True), dfmt)
                continue
            year = lay.year_toggle(k, p)
            _put(ws, m, r_c, ("=" + year) if year else lay.base, _font(color=S.BLUE), CASE_FMT)
            dcol = ctx.drv_axis.by_id[p.pid].letter
            # the case the toggle names; an empty or unknown toggle counts as Base
            _put(ws, m, r_d, f'=SUMIF({names},IF(COUNTIF({names},{tog})=0,"{lay.base}",{tog}),'
                             f"'{DRIVERS}'!{dcol}${first_case}:{dcol}${last_case})", _font(True), dfmt)
        # a toggle that still follows its year shows in black, a picked one in blue
        ws.conditional_formatting.add(f"{first_m}{r_c}:{last_m}{r_c}",
                                      FormulaRule(formula=[f"_xlfn.ISFORMULA({first_m}{r_c})"], font=Font(color=S.BLACK)))
        # ---- one group per line: value, margin, % yoy, delta against Street
        rev_row = R(rev_key)
        for m_i, g in enumerate(lay.groups):
            key, pct = g["key"], g.get("kind") == "pct"
            margin = g.get("margin")
            fmt = fmt_of(g)
            r_v = R(key)
            r_m = R(key + "_m") if margin else None
            r_g = R(key + "_g") if not pct else None
            r_x, r_n = R(key + "_d"), R(key + "_thin")
            body = [r for r in (r_v, r_m, r_g, r_x) if r is not None]
            for r in body:
                height(r)
            height(r_n, THIN_H)
            height(r_n + 1, THIN_H)
            _put(ws, 2, r_v, g.get("label") or key, _font(True), align=_left())
            if margin:
                _put(ws, 2, r_m, margin, _font(italic=True), align=_left(1))
            if r_g:
                _put(ws, 2, r_g, "% yoy", _font(italic=True), align=_left(1))
            _put(ws, 2, r_x, "Δ vs Street", _font(True), align=_left(1))
            street = g.get("street") or {}
            for p in lay.act:
                col = lay.acol[p.pid]
                ref = model_cell(g, p.pid)
                if not ref:
                    continue
                # a row under a line (a growth rate, a margin) has no figure in its first years: blank, not zero
                _put(ws, col, r_v, f'=IF({ref}="","",{ref})' if g.get("sub") else "=" + ref, _font(True), fmt)
                if margin:
                    _put(ws, col, r_m, f'=IFERROR({L(col)}{r_v}/{L(col)}{rev_row},"")', _font(italic=True), PCT_FMT)
                pp = ax.prior_year(p)
                prior = model_cell(g, pp.pid) if pp is not None else None
                if r_g and prior:
                    _put(ws, col, r_g, f'=IFERROR({L(col)}{r_v}/{prior}-1,"")', _font(italic=True), PCT_FMT)
            for j, p in enumerate(lay.proj):
                s, m = lay.scol[p.pid], lay.mcol[p.pid]
                sv = street.get(p.pid)
                # Street: the consensus figure, typed. Grey even when the Street has no number for the period.
                for r in (r_v, r_m, r_g):
                    if r is not None:
                        ws.cell(row=r, column=s).fill = PatternFill("solid", fgColor=GREY)
                if sv is not None:
                    _put(ws, s, r_v, sv, _font(True), fmt)
                _put(ws, m, r_v, f"=${L(lay.ecol(m_i, j))}${lay.erow(k)}", _font(True), fmt)
                if margin:
                    if sv is not None and (lay.groups[0].get("street") or {}).get(p.pid) is not None:
                        _put(ws, s, r_m, f'=IFERROR({L(s)}{r_v}/{L(s)}{rev_row},"")', _font(italic=True), PCT_FMT)
                    _put(ws, m, r_m, f'=IFERROR({L(m)}{r_v}/{L(m)}{rev_row},"")', _font(italic=True), PCT_FMT)
                if r_g:
                    ya = year_ago(g, p, "street", r_v)
                    if sv is not None and ya:
                        _put(ws, s, r_g, f'=IFERROR({L(s)}{r_v}/{ya}-1,"")', _font(italic=True), PCT_FMT)
                    ya = year_ago(g, p, "mine", r_v)
                    if ya:
                        _put(ws, m, r_g, f'=IFERROR({L(m)}{r_v}/{ya}-1,"")', _font(italic=True), PCT_FMT)
                if pct:
                    delta = f'=IF({L(s)}{r_v}="","",ROUND(({L(m)}{r_v}-{L(s)}{r_v})*10000,0))'
                    _put(ws, m, r_x, delta, _font(True), BPS_DELTA_FMT, YELLOW)
                else:
                    _put(ws, m, r_x, f'=IFERROR(ROUND({L(m)}{r_v}/{L(s)}{r_v}-1,3),"")', _font(True), DELTA_FMT, YELLOW)
                # the Mine column of the group sits in its own box
                _edge(ws.cell(row=r_v, column=m), top=_thin)
                for r in body + [r_n]:
                    _edge(ws.cell(row=r, column=m), left=_thin, right=_thin)
                _edge(ws.cell(row=r_n, column=m), bottom=_thin)
            # dotted box round the delta line, from the label to the narrow closing column
            mine_cols = set(lay.mcol.values())
            for col in range(2, lay.margin + 1):
                if col not in mine_cols:
                    _edge(ws.cell(row=r_x, column=col), top=_dot, bottom=_dot)
            _edge(ws.cell(row=r_x, column=2), left=_dot)
            _edge(ws.cell(row=r_x, column=lay.margin), right=_dot)
    cells["rows"] = dict(lay.off)

    # ---- the scenario table that feeds every Mine column
    e = lay
    scen = e.scen
    _put(ws, 2, e.e_title, f'="Scenario Table"&IF({scen}=0,""," - set the Scenario cell back to 0")', _font(True), align=_left())
    _put(ws, 2, e.idx_row, "Scenario (keep at 0)", _font(), align=_left())
    _put(ws, 3, e.idx_row, 0, _font(True))
    alarm = dict(formula=[f"{scen}<>0"], font=Font(color=RED, bold=True))
    ws.conditional_formatting.add(f"B{e.e_title}", FormulaRule(**alarm))
    ws.conditional_formatting.add(f"B{e.idx_row}:C{e.idx_row}", FormulaRule(**alarm))
    zero = DataValidation(type="whole", operator="equal", formula1="0", allow_blank=False, showErrorMessage=True,
                          errorTitle="Scenario", error="Keep this cell at 0. The table below sets it while it calculates.")
    ws.add_data_validation(zero)
    zero.add(f"C{e.idx_row}")
    n = len(lay.drivers)
    for m_i, g in enumerate(lay.groups):
        tfmt = {"eps": "0.00", "pct": "0.0%"}.get(g.get("kind") or "amount", "#,##0.0")
        _put(ws, e.ecol(m_i, 0), e.e_metric, g.get("label") or g["key"], _font(True), align=_left())
        for j, p in enumerate(lay.proj):
            col = e.ecol(m_i, j)
            if col > lay.margin:
                ws.column_dimensions[L(col)].width = 10.5
            _put(ws, col, e.e_period, _short(p), _font(True, underline="single"))
            ref = model_cell(g, p.pid)
            _put(ws, col, e.e_head, ("=" + ref) if ref else None, _font(italic=True), tfmt)
            for k in range(1, n + 1):
                _put(ws, col, e.erow(k), None, _font(), tfmt)
    for d in lay.drivers:
        k = lay.k[d["id"]]
        dfmt = driver_number_format(d.get("fmt"))
        _put(ws, 2, e.erow(k), d.get("label") or d["id"], _font(), align=_left())
        _put(ws, 3, e.erow(k), k, _font())
        if not lay.fyq:
            continue
        _put(ws, e.tcol(k, 0), e.e_metric, d.get("label") or d["id"], _font(True), align=_left())
        for f, p in enumerate(lay.fyq):
            col = e.tcol(k, f)
            ws.column_dimensions[L(col)].width = 10.5
            _put(ws, col, e.e_period, _short(p), _font(True, underline="single"))
            ref = _target_cell(ctx, d, p.pid)
            _put(ws, col, e.e_head, ("=" + ref) if ref else None, _font(italic=True), dfmt)
            for kk in range(1, n + 1):
                _put(ws, col, e.erow(kk), None, _font(), dfmt)
    first, lastc = L(e.ecol(0, 0)), L(e.last_ecol)
    ref = f"{first}{e.erow(1)}:{lastc}{e.erow(n)}"
    ws[f"{first}{e.erow(1)}"] = DataTableFormula(ref=ref, dt2D=False, dtr=False, r1=f"C{e.idx_row}")
    cells["table"] = ref
    # the table is machinery: fold it under its title row
    height(e.e_title)
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.row_dimensions.group(e.idx_row, e.erow(n), outline_level=1, hidden=True)
    ws.row_dimensions[e.e_title].collapsed = True
    ws.freeze_panes = "C1"
    return cells
