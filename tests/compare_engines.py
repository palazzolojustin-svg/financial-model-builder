"""Both engines on the same workbook, for a Windows computer with Excel. Run by hand, not with the tests:

    python tests/compare_engines.py model.xlsx [another.xlsx ...]

A copy of each workbook is calculated and saved by the skill's own calculator (what happens where there is no
Excel). Excel then opens that copy, calculates it in full, and every formula and what-if cell is compared with
what the calculator wrote into the file. The workbooks named are only read. Exit code 1 when a cell differs.
"""
import os
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))

from openpyxl import load_workbook  # noqa: E402

from fmb.excel import ExcelSession  # noqa: E402
from fmb.sheet_session import ERROR_NUMBERS, SheetSession  # noqa: E402

CLOSE = 1e-9                             # the last digits of a long chain of sums may differ, nothing more


def written(path):
    """{sheet: {(row, col): value}} of the formula and what-if cells of a saved workbook, as they stand in the file."""
    formulas, values = load_workbook(path), load_workbook(path, data_only=True)
    out = {}
    for ws in formulas.worksheets:
        cells = {}
        for row in ws.iter_rows():
            for c in row:
                if type(c.value).__name__ == "DataTableFormula":
                    cells.update({(x.row, x.column): None for line in ws[c.value.ref] for x in line})
                elif c.data_type == "f":
                    cells[(c.row, c.column)] = None
        got = values[ws.title]
        for r, k in cells:
            c = got.cell(r, k)
            cells[(r, k)] = ERROR_NUMBERS[c.value] if c.data_type == "e" else c.value
        out[ws.title] = cells
    return out


def in_excel(path, wanted):
    out = {}
    with ExcelSession(path, read_only=True) as xl:
        xl.app.CalculateFullRebuild()
        for name, cells in wanted.items():
            if not cells:
                continue
            used = xl.wb.Worksheets(name).UsedRange
            top, left, grid = used.Row, used.Column, used.Value2
            grid = grid if isinstance(grid, tuple) else ((grid,),)
            out[name] = {(r, k): grid[r - top][k - left] for r, k in cells}
            used = None
    return out


def differences(mine, excel):
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.datetime import to_excel
    out, n = [], 0
    for name, cells in mine.items():
        for (r, k), a in cells.items():
            b = excel[name][(r, k)]
            a = float(to_excel(a)) if hasattr(a, "year") else a
            a, b = (None if v == "" else v for v in (a, b))
            n += 1
            number = all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in (a, b))
            if (abs(a - b) > CLOSE * max(abs(a), abs(b))) if number else (a != b or type(a) is not type(b)):
                out.append(f"{name}!{get_column_letter(k)}{r}: {a!r} in the file, {b!r} in Excel")
    return n, out


def compare(path):
    """(cells compared, differences) of one workbook."""
    folder = tempfile.mkdtemp()
    try:
        copy = os.path.join(folder, Path(path).name)
        shutil.copyfile(path, copy)
        with SheetSession(copy) as xl:
            xl.app.CalculateFullRebuild()
            xl.save()
        mine = written(copy)
        return differences(mine, in_excel(copy, mine))
    finally:
        shutil.rmtree(folder, ignore_errors=True)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    bad = 0
    for p in sys.argv[1:]:
        n, out = compare(p)
        bad += len(out)
        print(f"{Path(p).name}: {n} cells compared, {len(out)} different")
        for line in out[:20]:
            print("   ", line)
    sys.exit(1 if bad else 0)
