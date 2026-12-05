"""Per-case values for the Tearsheet.

The statements compute only the active case. The reference model therefore holds each
case's valuation metric (for example FY28E Adj. EBITDA under Bull) as a typed value
in the Tearsheet. This module reproduces that: it flips the case cell on Drivers &
Casing through Excel, recalculates, reads the metric for every target block, types
the values into the Tearsheet metric cells (blue, as inputs), restores the active
case and saves. Everything happens inside Excel, so the workbook keeps exactly what
Excel wrote (the Variance tab's table, validations, conditional formats, groups).
Needs the model map written next to the model at build time.
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Dict

BLUE_BGR = 0xFF0000          # Excel's Font.Color is blue-green-red
# what Excel hands back for a cell that shows an error
EXCEL_ERRORS = {-2146826288: "#NULL!", -2146826281: "#DIV/0!", -2146826273: "#VALUE!", -2146826265: "#REF!",
                -2146826259: "#NAME?", -2146826252: "#NUM!", -2146826246: "#N/A"}


def snapshot_cases(model_path: str, spec_path: str, map_path: str | None = None) -> Dict[str, Dict[str, float]]:
    from .excel import ExcelSession
    spec = json.loads(Path(spec_path).read_text(encoding="utf-8"))
    map_path = map_path or str(Path(model_path).with_suffix(".map.json"))
    mp = json.loads(Path(map_path).read_text(encoding="utf-8"))
    ts_cfg = spec["tearsheet"]
    metric_sheet = ts_cfg.get("metric_sheet") or "Income Statement"
    metric_row = (mp["lines"].get(metric_sheet) or {}).get(ts_cfg["metric_line"])
    cols = mp["columns"]
    blocks = ts_cfg["blocks"]
    cases = spec["cases"]
    cells = (mp.get("tearsheet") or {}).get("metric_cells") or {}
    scenario = (mp.get("variance") or {}).get("scenario")
    values: Dict[str, Dict[str, float]] = {}
    # a target whose metric cell cannot be found is said, not passed over: its case cells on the Tearsheet stay empty
    not_filled: Dict[str, str] = {}
    for b in blocks:
        if not metric_row:
            not_filled[b["label"]] = f"the line {ts_cfg['metric_line']!r} is not on {metric_sheet}"
        elif not cols.get(b.get("metric_period")):
            not_filled[b["label"]] = f"the model has no column for {b.get('metric_period')}"
    with ExcelSession(model_path) as xl:
        drv = xl.wb.Worksheets("Drivers & Casing")
        src = xl.wb.Worksheets(metric_sheet)
        ts = xl.wb.Worksheets("Tearsheet")
        if scenario:
            # the Variance tab's Scenario cell must rest at 0, or the model would not follow the selector
            var = xl.wb.Worksheets("Variance")
            if var.Range(scenario).Value2 not in (0, 0.0):
                var.Range(scenario).Value2 = 0
            var = None
        original = drv.Range("B5").Value2
        for case in cases:
            drv.Range("B5").Value2 = case
            xl.app.CalculateFullRebuild()
            values[case] = {}
            for b in blocks:
                col = cols.get(b.get("metric_period"))
                if col and metric_row:
                    v = src.Range(f"{col}{metric_row}").Value2
                    if isinstance(v, int) and v in EXCEL_ERRORS:           # an error cell comes back as its code
                        not_filled[f"{b['label']}, {case}"] = f"{metric_sheet}!{col}{metric_row} shows {EXCEL_ERRORS[v]}"
                        v = None
                    values[case][b["label"]] = v
        drv.Range("B5").Value2 = original
        for case, per_block in values.items():
            for label, v in per_block.items():
                cell = (cells.get(case) or {}).get(label)
                if cell and isinstance(v, (int, float)):
                    rng = ts.Range(cell)
                    rng.Value2 = v
                    rng.Font.Color = BLUE_BGR
                    rng.Font.Bold = True
                    rng = None
        xl.app.CalculateFullRebuild()
        xl.save()
        drv = src = ts = None
    if not_filled:
        values["not_filled"] = not_filled
    return values
