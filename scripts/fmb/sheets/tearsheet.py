"""Tearsheet: per-case price targets for one or more target blocks, a weighted
blended price target per block, risk/reward, the current price and bridge, the
multiples grid, and (to the right of the blended blocks) one Tactical R/R table
per target block.

A Tactical R/R table steps the valuation multiple up and down from the selected
case's own multiple (the boxed centre row) and prices every step off the selected
case's metric. % Up and % Down weigh the case price targets against each row's
price by the case weights; R/R is their ratio; % Move is the row's price against
today's price.

The valuation bridge follows the multiple: "ev" (EV/EBITDA, EV/EBIT, EV/Sales) adds
cash and takes off debt before dividing by the share count, "per_share" (P/E) is
the metric times the multiple, "equity" (P/FCF) divides by the share count only.
"""
from __future__ import annotations

import datetime as dt
import math
from typing import Dict, List, Optional

from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .. import styles as S
from ..engine import DCF, DRIVERS, IS, TEARSHEET, ModelContext

CASE_BLOCK_ORDER = ["Base", "Bull", "Bear", "Blowout", "Disaster"]
CASE_RANK = ["Blowout", "Bull", "Base", "Bear", "Disaster"]  # best to worst


def _ordered(cases: List[str], order: List[str]) -> List[str]:
    return [c for c in order if c in cases] + [c for c in cases if c not in order]


T_UP, T_DOWN = 14, 15                    # Tactical R/R rows above and below the selected case's own multiple
T_NAVY = "FF001F5F"
T_COL0, T_GAP = 20, 7                    # first table starts in column T; the next one seven columns on
MULT_SHORT = {"ev": "EV/EBITDA", "per_share": "P/E", "equity": "P/FCF"}


def px_of(bridge: str, metric: str, mult: str, cash: str, debt: str, shares: str, fx: str) -> str:
    """Share price implied by a multiple on a metric (an expression, no leading '=')."""
    if bridge == "per_share":
        return f"{metric}*{mult}*{fx}"
    if bridge == "equity":
        return f"{metric}*{mult}/{shares}*{fx}"
    return f"({metric}*{mult}+{cash}-{debt})/{shares}*{fx}"


def price_formula(cfg: dict, fallback_cell: str) -> object:
    src = (cfg.get("source") or "hardcode").lower()
    code = cfg.get("ticker_code") or ""
    if src == "bloomberg":
        live = f'BDP("{code}","PX_LAST")'
    elif src == "capiq":
        live = f'CIQ("{code}","IQ_LASTSALEPRICE")'
    elif src == "factset":
        live = f'FDS("{code}","P_PRICE")'
    else:
        return cfg.get("value")
    return f"=IFERROR({live},{fallback_cell})"


def build_tearsheet(ctx: ModelContext, cfg: dict):
    ws = ctx.wb.create_sheet(TEARSHEET)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 71
    widths = {"A": 9.0, "B": 2.25, "C": 22.25, "D": 9.25, "E": 12.0, "F": 9.0, "G": 4.75, "H": 22.25, "I": 3.75,
              "J": 10.375, "K": 9.0, "L": 4.75, "M": 9.0, "N": 9.0, "O": 9.0, "P": 9.0, "Q": 10.375, "R": 9.0, "S": 2.25}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    cases = ctx.cases
    blocks = cfg.get("blocks") or []
    metric_label = cfg.get("metric_label", "Adj. EBITDA")
    metric_line = cfg.get("metric_line", "ebitda")
    metric_sheet = cfg.get("metric_sheet") or IS
    mult_label = cfg.get("multiple_label", "NTM Multiple")
    bridge = (cfg.get("bridge") or "ev").lower()
    if bridge not in MULT_SHORT:
        bridge = "ev"
    mult_short = cfg.get("multiple_short") or MULT_SHORT[bridge]
    metric_fmt = cfg.get("metric_fmt") or ("0.00" if bridge == "per_share" else "#,##0.0")
    tc = ctx.trading_ccy
    rc = ctx.reporting_ccy
    dcf = getattr(ctx, "dcf_cells", {}) or {}
    px_fmt = S.px_format(tc)
    ws.row_dimensions[4].height = 17.25

    # ---- current price and bridge (rows 39+) -------------------------------------------
    r0 = 39
    S.style_cell(ws[f"C{r0}"], "Current Px", bold=True, color=S.BLACK)
    pcfg = cfg.get("price") or {}
    S.style_cell(ws[f"F{r0}"], pcfg.get("value"), fmt=px_fmt, color=S.BLUE)
    if pcfg.get("date"):
        pd = pcfg["date"]
        if isinstance(pd, str):
            pd = dt.datetime.fromisoformat(pd).date()
        elif isinstance(pd, dt.datetime):
            pd = pd.date()
        # in H: column G is a narrow gutter, where a date would show as ####
        S.style_cell(ws[f"H{r0}"], pd, fmt="date", color=S.BLUE, align="left")
    pf = price_formula(pcfg, f"F{r0}")
    S.style_cell(ws[f"D{r0}"], pf, fmt=S.px_acct_format(tc), color=S.BLUE)
    cur = f"$D${r0}"
    r = r0 + 2
    S.style_cell(ws[f"C{r}"], f"Equity Value ({rc})" if rc != tc else "Equity Value", color=S.BLACK)
    fx_cell = f"E{r + 1}"
    S.style_cell(ws[f"E{r}"], f"=D{r0}/{fx_cell}*DCF!{dcf.get('shares', 'D67')}", fmt="number1", bold=True, color=S.GREEN)
    r_eq = r; r += 1
    S.style_cell(ws[f"C{r}"], f"{rc}/{tc}", color=S.BLACK)
    if dcf.get("fx"):
        S.style_cell(ws[f"E{r}"], f"=DCF!{dcf['fx']}", fmt="number4", color=S.GREEN)
    else:
        S.style_cell(ws[f"E{r}"], 1, fmt="number4", color=S.BLUE)
    r += 1
    S.style_cell(ws[f"C{r}"], "(-) Cash & Investments", color=S.BLACK)
    S.style_cell(ws[f"E{r}"], f"=DCF!{dcf.get('cash', 'D62')}", fmt="number1", color=S.GREEN)
    r_cash = r; r += 1
    S.style_cell(ws[f"C{r}"], "(+) Debt & Lease Liabilities", color=S.BLACK)
    S.style_cell(ws[f"E{r}"], f"=-DCF!{dcf.get('debt', 'D63')}", fmt="number1", color=S.GREEN)
    r_debt = r; r += 1
    S.style_cell(ws[f"C{r}"], "Enterprise Value", color=S.BLACK)
    S.style_cell(ws[f"E{r}"], f"=E{r_eq}+E{r_debt}-E{r_cash}", fmt="number1", bold=True, color=S.BLACK)
    r_ev = r; r += 2
    # current implied multiple on the next fiscal year's metric
    ref_pid = cfg.get("current_multiple_period")
    S.style_cell(ws[f"C{r}"], f"{_short(ref_pid)} {metric_label} (Active Case)", color=S.BLACK)
    is_row = ctx.registry.get((metric_sheet, metric_line))
    ref_p = ctx.sheet_axis(metric_sheet).by_id.get(ref_pid) if ref_pid else None
    if is_row and ref_p:
        S.style_cell(ws[f"E{r}"], f"='{metric_sheet}'!{ref_p.letter}{is_row}", fmt=metric_fmt, color=S.GREEN)
    r_m = r; r += 2
    S.style_cell(ws[f"C{r}"], f"{_short(ref_pid)} {metric_label} Multiple", color=S.BLACK)
    # what today's price pays for the metric: enterprise value, the share price or the equity value over it
    cur_mult = {"ev": f"=E{r_ev}/E{r_m}", "per_share": f"=D{r0}/{fx_cell}/E{r_m}", "equity": f"=E{r_eq}/E{r_m}"}[bridge]
    S.style_cell(ws[f"E{r}"], cur_mult, fmt="mult", bold=True, color=S.BLACK, fill_rgb=S.LIGHT_YELLOW)
    ws[f"E{r}"].border = S.border(True, True, True, True)
    r += 2
    # multiples grid: rows = cases, columns = blocks
    S.style_cell(ws[f"C{r}"], f"{mult_label}s (x)", bold=True, color=S.BLACK)
    grid_hdr = r
    for j, b in enumerate(blocks):
        S.style_cell(ws.cell(row=r, column=5 + j), b["label"], bold=True, color=S.BLACK, align="center")
    r += 1
    mult_cells: Dict[str, Dict[str, str]] = {}
    mults = cfg.get("multiples") or {}
    mnotes = cfg.get("multiple_notes") or {}
    for case in _ordered(cases, CASE_RANK):
        S.style_cell(ws[f"C{r}"], case, color=S.BLACK)
        mult_cells[case] = {}
        for j, b in enumerate(blocks):
            cell = ws.cell(row=r, column=5 + j)
            v = (mults.get(case) or {}).get(b["label"])
            S.style_cell(cell, v, fmt="mult", color=S.BLUE, fill_rgb=S.LIGHT_YELLOW)
            cell.border = S.border(True, True, True, True)
            mult_cells[case][b["label"]] = f"${get_column_letter(5 + j)}${r}"
            note = (mnotes.get(case) or {}).get(b["label"])
            if note:
                ctx.notes.append((TEARSHEET, cell.coordinate, note))
        r += 1
    bridge_cash, bridge_debt = f"$E${r_cash}", f"$E${r_debt}"
    shares_ref = f"DCF!{dcf.get('shares', '$D$67')}".replace("DCF!D", "DCF!$D$")
    fx_ref = f"$E${r_eq + 1}"
    # inputs of the Tactical R/R tables
    r += 1
    S.style_cell(ws[f"C{r}"], "Position", color=S.BLACK)
    position = "Short" if str(cfg.get("position") or "Long").strip().lower().startswith("s") else "Long"
    S.style_cell(ws[f"E{r}"], position, color=S.BLUE, fill_rgb=S.LIGHT_YELLOW, align="center")
    ws[f"E{r}"].border = S.border(True, True, True, True)
    pos_dv = DataValidation(type="list", formula1='"Long,Short"', allow_blank=False, showErrorMessage=True,
                            errorTitle="Position", error="Pick Long or Short.")
    ws.add_data_validation(pos_dv)
    pos_dv.add(f"E{r}")
    pos_cell = f"$E${r}"
    r += 1
    S.style_cell(ws[f"C{r}"], "Multiple Step (x)", color=S.BLACK)
    S.style_cell(ws[f"E{r}"], float(cfg.get("multiple_step") or 0.1), fmt='0.0#"x"', color=S.BLUE, fill_rgb=S.LIGHT_YELLOW)
    ws[f"E{r}"].border = S.border(True, True, True, True)
    step_cell = f"$E${r}"
    tactical: Dict[str, dict] = {}

    # ---- per-block case columns (C/E and H/J) and blended blocks (M..R) ----------------------
    block_cols = [("C", "D", "E", "F"), ("H", "I", "J", "K")]
    blended_rows = []
    px_cells: Dict[str, Dict[str, str]] = {c: {} for c in cases}
    metric_cells: Dict[str, Dict[str, str]] = {c: {} for c in cases}
    mult_in_block: Dict[str, Dict[str, str]] = {c: {} for c in cases}
    snapshot = cfg.get("case_metric_values") or {}
    for j, b in enumerate(blocks[:2]):
        c0, c1, cv, c3 = block_cols[j]
        label = b["label"]
        metric_period = b.get("metric_period")
        mp = ctx.sheet_axis(metric_sheet).by_id.get(metric_period) if metric_period else None
        S.style_cell(ws[f"{c0}3"], f"{label} Target", bold=True, color=S.WHITE, fill_rgb=S.GREEN_TS, align="center")
        ws.merge_cells(f"{c0}3:{c3}3")
        rr = 4
        for case in _ordered(cases, CASE_BLOCK_ORDER):
            S.style_cell(ws[f"{c0}{rr}"], f"{case} - {label}", bold=True, color=S.BLACK, align="center")
            ws.merge_cells(f"{c0}{rr}:{c3}{rr}")
            ws.row_dimensions[rr].height = 17.25
            rr += 1
            S.style_cell(ws[f"{c0}{rr}"], f"{metric_label} ({_short(metric_period)})", bold=True, color=S.BLACK)
            ws.merge_cells(f"{c0}{rr}:{c1}{rr}")
            snap = (snapshot.get(case) or {}).get(label)
            if snap is not None:
                S.style_cell(ws[f"{cv}{rr}"], snap, fmt=metric_fmt, bold=True, color=S.BLUE)
            elif is_row and mp:
                S.style_cell(ws[f"{cv}{rr}"], f"='{metric_sheet}'!{mp.letter}{is_row}", fmt=metric_fmt, bold=True, color=S.GREEN)
            metric_cells[case][label] = f"{cv}{rr}"
            rr += 1
            S.style_cell(ws[f"{c0}{rr}"], f"(x) {mult_label}", color=S.BLACK)
            ws[f"{c0}{rr}"].alignment = Alignment(horizontal="left", indent=1)
            ws.merge_cells(f"{c0}{rr}:{c1}{rr}")
            S.style_cell(ws[f"{cv}{rr}"], f"={mult_cells[case][label]}", fmt="mult", color=S.BLACK)
            mult_in_block[case][label] = f"{cv}{rr}"
            rr += 1
            S.style_cell(ws[f"{c0}{rr}"], "Px Tgt", bold=True, color=S.BLACK, fill_rgb=S.GREY_PT, top=True)
            ws.merge_cells(f"{c0}{rr}:{c1}{rr}")
            S.style_cell(ws[f"{cv}{rr}"], "=" + px_of(bridge, f"{cv}{rr - 2}", f"{cv}{rr - 1}", bridge_cash, bridge_debt, shares_ref, fx_ref),
                         fmt=px_fmt, bold=True, color=S.BLACK, fill_rgb=S.GREY_PT, top=True)
            ws[f"{c1}{rr}"].fill = S.fill(S.GREY_PT)
            px_cells[case][label] = f"{cv}{rr}"
            rr += 1
            S.style_cell(ws[f"{c0}{rr}"], "% upside/(downside)", italic=True, color=S.BLACK)
            S.style_cell(ws[f"{cv}{rr}"], f"={cv}{rr - 1}/{cur}-1", fmt="pct_plain", italic=True, color=S.BLACK)
            rr += 1
            S.style_cell(ws[f"{c0}{rr}"], "% IRR", italic=True, color=S.BLACK)
            td = b.get("target_date")
            if td:
                d = dt.date.fromisoformat(td) if isinstance(td, str) else td
                S.style_cell(ws[f"{cv}{rr}"], _irr(f"{cv}{rr - 2}", cur, f"DCF!{dcf.get('val_date', '$D$40')}", d),
                             fmt="pct_plain", italic=True, color=S.BLACK)
            rr += 2
        # blended block
        top = 3 + j * 12
        S.style_cell(ws[f"M{top}"], f"Blended Px Tgt/Cases - {label}", bold=True, color=S.WHITE, fill_rgb=S.GREEN_TS, align="center")
        ws.merge_cells(f"M{top}:R{top}")
        hdr = top + 1
        for col, text in zip("NOPQR", ["Wt", "Mult", metric_label.split()[-1], "Px", "%"]):
            S.style_cell(ws[f"{col}{hdr}"], text, bold=True, color=S.BLACK)
        rr = hdr + 1
        weights = cfg.get("weights") or {}
        first = rr
        ranked = _ordered(cases, CASE_RANK)
        up_cells = []
        for case in ranked:
            S.style_cell(ws[f"M{rr}"], case, color=S.BLACK)
            if j == 0:
                S.style_cell(ws[f"N{rr}"], weights.get(case), fmt="weight", color=S.BLUE)
            else:
                S.style_cell(ws[f"N{rr}"], f"=N{rr - 12}", fmt="weight", color=S.BLACK)
            S.style_cell(ws[f"O{rr}"], f"={mult_in_block[case][label]}", fmt="mult", color=S.BLACK)
            S.style_cell(ws[f"P{rr}"], f"={metric_cells[case][label]}", fmt=metric_fmt, color=S.BLACK)
            S.style_cell(ws[f"Q{rr}"], f"={px_cells[case][label]}", fmt=px_fmt, color=S.BLACK)
            S.style_cell(ws[f"R{rr}"], f"=Q{rr}/{cur}-1", fmt="pct_plain", color=S.BLACK)
            up_cells.append(f"R{rr}")
            rr += 1
        last = rr - 1
        S.style_cell(ws[f"M{rr}"], f"Blended Px Tgt - {b.get('blended_label', label)}", bold=True, color=S.BLACK, fill_rgb=S.GREY_PT)
        for col in "NOP":
            ws[f"{col}{rr}"].fill = S.fill(S.GREY_PT)
        S.style_cell(ws[f"Q{rr}"], f"=SUMPRODUCT(N{first}:N{last},Q{first}:Q{last})", fmt=px_fmt, bold=True, color=S.BLACK, fill_rgb=S.GREY_PT)
        r_bl = rr; rr += 1
        S.style_cell(ws[f"M{rr}"], "% upside/(downside)", italic=True, color=S.BLACK)
        S.style_cell(ws[f"Q{rr}"], f"=Q{r_bl}/{cur}-1", fmt="pct_plain", italic=True, color=S.BLACK)
        rr += 1
        S.style_cell(ws[f"M{rr}"], "% IRR", italic=True, color=S.BLACK)
        td = b.get("target_date")
        if td:
            d = dt.date.fromisoformat(td) if isinstance(td, str) else td
            S.style_cell(ws[f"Q{rr}"], _irr(f"Q{r_bl}", cur, f"DCF!{dcf.get('val_date', '$D$40')}", d),
                         fmt="pct_plain", italic=True, color=S.BLACK)
        rr += 1
        S.style_cell(ws[f"M{rr}"], "R/R", bold=True, color=S.BLACK)
        n_up = max(1, math.ceil(len(ranked) / 2))
        # a long's reward is the better half of the cases and its risk the worst one; a short's is the mirror image
        long_rr = f"AVERAGE({up_cells[0]}:{up_cells[n_up - 1]})/{up_cells[-1]}*-1"
        short_rr = f"AVERAGE({up_cells[-n_up]}:{up_cells[-1]})/{up_cells[0]}*-1"
        S.style_cell(ws[f"Q{rr}"], f'=IF({pos_cell}="Short",{short_rr},{long_rr})', fmt="mult", bold=True, color=S.BLACK)
        blended_rows.append(rr)
        # Tactical R/R table to the right, reading this blended block
        rng = lambda col: f"${col}${first}:${col}${last}"
        tactical[label] = _tactical(ws, T_COL0 + j * T_GAP, 3, label, mult_short, f"'{DRIVERS}'!$B$5",
                                    rng("M"), rng("N"), rng("O"), rng("P"), rng("Q"),
                                    lambda mult, metric: px_of(bridge, metric, mult, bridge_cash, bridge_debt, shares_ref, fx_ref),
                                    cur, pos_cell, step_cell, px_fmt)
    if len(blended_rows) == 2:
        rr = blended_rows[1] + 2
        S.style_cell(ws[f"M{rr}"], "Blended R/R", bold=True, italic=True, color=S.BLACK)
        S.style_cell(ws[f"Q{rr}"], f"=AVERAGE(Q{blended_rows[0]},Q{blended_rows[1]})", fmt="mult", bold=True, italic=True, color=S.BLACK)
        for col in "MNOPQR":   # boxed, as in the reference
            ws[f"{col}{rr}"].border = S.border(top=True, bottom=True, left=(col == "M"), right=(col == "R"))
    ctx.tearsheet_cells = {"metric_cells": metric_cells, "px_cells": px_cells, "price": f"D{r0}", "multiples": mult_cells,
                           "position": pos_cell.replace("$", ""), "multiple_step": step_cell.replace("$", ""), "tactical": tactical,
                           "bridge": bridge, "metric_sheet": metric_sheet}
    return ws


def _irr(px: str, cur: str, val_date: str, d: dt.date) -> str:
    """Annualised return from today's price to a price target at its date. A target at or below zero
    (a low multiple on a company with net debt, or a multiple not typed in yet) has no such return: NM."""
    return f'=IFERROR(({px}/{cur})^(1/YEARFRAC({val_date},DATE({d.year},{d.month},{d.day})))-1,"NM")'


def _short(pid: Optional[str]) -> str:
    if not pid:
        return ""
    s = pid.replace("FY", "")
    if s.isdigit():
        return f"FY{s[-2:]}E"
    return pid


def _tactical(ws, c0: int, top: int, label: str, mult_short: str, sel: str, names: str, wts: str, mults: str, metric: str,
              pxs: str, price_of, cur: str, pos: str, step: str, px_fmt: str) -> dict:
    """One Tactical R/R table: six columns from c0, title at `top`. Returns its cell map.

    names / wts / mults / metric / pxs are the blended block's columns (case names, weights, multiples,
    metric and price targets); `sel` is the main case selector; price_of(mult, metric) gives a price.
    """
    cols = [get_column_letter(c0 + i) for i in range(6)]
    P, U, D, R, M, X = cols
    thin = Side(style="thin", color=S.BLACK)
    right = Alignment(horizontal="right", vertical="center")
    center = Alignment(horizontal="center", vertical="center")

    def put(ref: str, value, fmt: Optional[str] = None, bold: bool = False):
        c = ws[ref]
        c.value = value
        c.font = S.font(S.BLACK, bold)
        if fmt:
            c.number_format = fmt
        c.alignment = right
        return c

    pick = lambda rng: f"INDEX({rng},MATCH({sel},{names},0))"       # the selected case's own number
    ws.merge_cells(f"{P}{top}:{X}{top}")
    t = ws[f"{P}{top}"]
    t.value = f'="Tactical R/R - {label} - "&{sel}&" Case"'
    t.font = S.font(S.WHITE, True)
    t.fill = PatternFill("solid", fgColor=T_NAVY)
    t.alignment = center
    for col, h in zip(cols, ("Price", "% Up", "% Down", "R/R", "% Move", mult_short)):
        c = ws[f"{col}{top + 1}"]
        c.value = h
        c.font = Font(name=S.FONT_NAME, size=S.FONT_SIZE, bold=True, color=S.BLACK, underline="singleAccounting")
        c.alignment = center
    first = top + 2
    mid = first + T_UP
    last = mid + T_DOWN
    money = px_fmt + "_)"
    for r in range(first, last + 1):
        if r == mid:
            mult = "=" + pick(mults)                        # anchor: the selected case's multiple
        elif r < mid:
            mult = f"={X}{r + 1}+{step}"
        else:
            mult = f"={X}{r - 1}-{step}"
        ret = f"({pxs}/{P}{r}-1)"                           # each case's price target against this row's price
        b = r == mid
        put(f"{P}{r}", "=" + price_of(f"{X}{r}", pick(metric)), money, b)
        put(f"{U}{r}", f"=SUMPRODUCT({wts},{ret}*({ret}>0))", "0.0%_)", b)
        put(f"{D}{r}", f"=SUMPRODUCT({wts},{ret}*({ret}<0))", "0.0%_);(0.0%)", b)
        put(f"{R}{r}", f'=IFERROR(IF({pos}="Short",-{D}{r}/{U}{r},-{U}{r}/{D}{r}),"NM")', '0.0"x"_)', b)
        put(f"{M}{r}", f"={P}{r}/{cur}-1", '0.0%_);(0.0%);"-%"_)', b)
        put(f"{X}{r}", mult, '0.0"x"_)', b)
    ws.conditional_formatting.add(
        f"{R}{first}:{R}{last}",
        ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50,
                       mid_color="FFFFFF", end_type="max", end_color="63BE7B"))
    # the only box is the one round the selected case's own multiple
    for i, col in enumerate(cols):
        ws[f"{col}{mid}"].border = Border(left=thin if i == 0 else None, right=thin if i == 5 else None, top=thin, bottom=thin)
    ws.row_dimensions[top + 1].height = 19
    for col in cols:
        ws.column_dimensions[col].width = 11.5
    ws.column_dimensions[get_column_letter(c0 + 6)].width = 4.0
    return {"top": top, "first": first, "mid": mid, "last": last, "cols": cols}
