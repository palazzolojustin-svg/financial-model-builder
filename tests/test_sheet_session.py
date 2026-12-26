"""verify and cases on the skill's own calculator, on a small made-up company, without Excel.

Run: python tests/test_sheet_session.py   (or pytest)
"""
import json
import os
import re
import stat
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path
from xml.etree import ElementTree

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import small_company as C  # noqa: E402
from fmb import sheet_session as S  # noqa: E402
from fmb.calc import ERRORS, CannotCalculate  # noqa: E402
from fmb.cases import snapshot_cases  # noqa: E402
from fmb.verify import verify  # noqa: E402

os.environ["FMB_ENGINE"] = "python"                       # the calculator on Windows too, here and in the commands started below
CLI = Path(__file__).resolve().parents[1] / "scripts" / "fmb_cli.py"
TABLE_CELL = re.compile(rb"<v>[^<]*</v>|<v ?/>")


BUILT = {}                                               # what a build wrote, so that the same model is not built for every test


def built(folder, change=None, **setup):
    """(model path, spec path): the company with a growth of its own in each case, so that the cases differ."""
    key = (change, tuple(sorted(setup.items())))
    if key not in BUILT:
        with tempfile.TemporaryDirectory() as t:
            _build(t, change, setup)
            BUILT[key] = {n: (Path(t) / n).read_bytes() for n in os.listdir(t)}
    for name, data in BUILT[key].items():
        (Path(folder) / name).write_bytes(data)
    return Path(folder) / "TEST_model.xlsx", Path(folder) / "spec.json"


def _build(folder, change, setup, decisions=None, apart=True):
    data = C.company(lambda lines: (C.tying(lines), change and change(lines)))
    st = C.state(data, **setup)
    cases = ["Bear", "Base", "Bull"] if st["setup"]["cases"] == "3" else ["Disaster", "Bear", "Base", "Bull", "Blowout"]
    for d in st["drivers"][:2] if apart else []:
        d["vals"] = {f"{c}|{p}": str(2 + 3 * i) for i, c in enumerate(cases) for p in C.page_periods(st["setup"])}
    spec, model_data = C.spec_of(C.answers_of(st), data, decisions)
    C.workbook(spec, model_data, folder)
    (Path(folder) / "spec.json").write_text(json.dumps(spec), encoding="utf-8")


def recalculated(folder, change=None, decisions=None):
    """(verify's report, the build's points, {label: [the reported figures from 1Q24, years included]} of a sheet) for a model built from changed data."""
    _build(folder, change, {}, decisions)
    spec = Path(folder) / "spec.json"
    path = Path(folder) / "TEST_model.xlsx"
    rep = verify(str(path), spec_path=str(spec))
    wb = load_workbook(path, data_only=True)

    def row(sheet, label):
        ws = wb[sheet]
        at = max(r for r in range(1, ws.max_row + 1) if ws.cell(r, 2).value == label)                 # a band above the line may have its name
        return [ws.cell(at, c).value for c in range(4, 16)]
    return rep, " ".join(json.loads(spec.read_text(encoding="utf-8")).get("points") or []), row


def without(*labels):
    def change(lines):
        for key in [k for k in lines if k[1] in labels]:
            del lines[key]
    return change


def parts(path):
    with zipfile.ZipFile(path) as z:
        assert z.testzip() is None
        return {i.filename: z.read(i.filename) for i in z.infolist()}


def put(path, sheet, **cells):
    """Cells written into a built model, the way a side build would have them."""
    wb = load_workbook(path)
    for a1, v in cells.items():
        wb[sheet][a1] = v
    wb.save(path)


def test_verify_checks_the_model_and_leaves_its_numbers_in_the_file():
    with tempfile.TemporaryDirectory() as t:
        path, spec = built(t)
        before = parts(path)
        rep = verify(str(path), spec_path=str(spec))
        assert rep["ok"] is True and rep["recalculated"] is True and "calculator" in rep["engine"], rep
        assert rep["recalc"]["errors"] == [] and rep["recalc"]["circular"] == [] and len(rep["recalc"]["checks"]) == 3, rep["recalc"]
        assert rep["static"]["fingerprints"] == [] and rep["package"]["fingerprints"] == [] and rep["variance_tab"]["issues"] == []
        assert "values" not in rep["variance_tab"] and "selected_case" not in rep                      # Mine was compared with the model
        after = parts(path)
        assert list(before) == list(after) and sorted(os.listdir(t)) == ["TEST_model.map.json", "TEST_model.xlsx", "spec.json"]
        for name in before:                      # nothing but the figures of formula cells has changed
            if before[name] != after[name]:
                assert name.startswith("xl/worksheets/sheet"), name
                bare = [TABLE_CELL.sub(b"", re.sub(rb' t="(?:str|b|e|n)"', b"", x[name])) for x in (before, after)]
                assert bare[0] == bare[1], name
                ElementTree.fromstring(after[name])
        assert b'fullCalcOnLoad="1"' in after["xl/workbook.xml"]
        formulas, values = load_workbook(path), load_workbook(path, data_only=True)
        cells = [c for name, data in after.items() if name.startswith("xl/worksheets/sheet") for c in ElementTree.fromstring(data).iter(S._MAIN + "c")
                 if c.find(S._MAIN + "f") is not None]
        assert len(cells) > 5000 and not [c.get("r") for c in cells if c.find(S._MAIN + "v") is None]     # "" counts: it is a text of no letters
        table = next(c for row in formulas["Variance"].iter_rows() for c in row if type(c.value).__name__ == "DataTableFormula")
        shown = [c.value for row in values["Variance"][table.value.ref] for c in row]
        assert len(shown) > 100 and all(isinstance(v, (int, float)) for v in shown), shown[:5]


def test_cases_types_each_cases_own_figure():
    with tempfile.TemporaryDirectory() as t:
        path, spec = built(t, cases="3")
        look = load_workbook(path)["Tearsheet"]
        mp = json.loads(path.with_suffix(".map.json").read_text(encoding="utf-8"))["tearsheet"]["metric_cells"]
        assert verify(str(path), spec_path=str(spec))["case_metrics"]["typed"] is False
        got = snapshot_cases(str(path), str(spec))
        assert list(got) == ["Bear", "Base", "Bull"] and all(set(v) == {"YE2027", "YE2028"} for v in got.values()), got
        assert got["Bear"]["YE2028"] < got["Base"]["YE2028"] < got["Bull"]["YE2028"], got
        ts = load_workbook(path)["Tearsheet"]
        for case, by_target in mp.items():
            for label, a1 in by_target.items():
                c, was = ts[a1], look[a1]
                assert c.value == got[case][label] and c.font.b and c.font.color.rgb == "FF0000FF", (a1, c.value, c.font.color.rgb)
                assert (c.number_format, c.font.name, c.font.sz, c.fill.fgColor.rgb, c.alignment.horizontal, c.border.top.style) == (
                    was.number_format, was.font.name, was.font.sz, was.fill.fgColor.rgb, was.alignment.horizontal, was.border.top.style)
        assert load_workbook(path)["Drivers & Casing"]["B5"].value == "Base"                             # the toggle is back where it was
        # the case shown by the model gives the figure typed for it
        rep = verify(str(path), spec_path=str(spec))
        assert rep["ok"] is True and rep["case_metrics"] == {"typed": True}, rep
        assert not rep["package"]["fingerprints"] and not rep["static"]["fingerprints"]
        assert snapshot_cases(str(path), str(spec)) == got                                               # run again, the same


def test_a_model_without_a_price_says_which_cell_takes_it():
    with tempfile.TemporaryDirectory() as t:
        path, spec = built(t, fallbackPrice="")
        rep = verify(str(path), spec_path=str(spec))
        assert rep["ok"] is True and rep["recalc"]["price_blank"] == "Tearsheet!F39" and rep["recalc"]["price_pending"], rep["recalc"]
        assert "Tearsheet!F39" in rep["price"]
        ts = load_workbook(path)["Tearsheet"]
        assert ts["F39"].value is None and str(ts["D39"].value).startswith("=")                          # the stand-in is out again
        assert load_workbook(path, data_only=True)["Tearsheet"]["D39"].value in ("#NAME?", 0, None, "")


def test_what_cannot_be_calculated_is_named_and_nothing_is_saved():
    with tempfile.TemporaryDirectory() as t:
        path, spec = built(t)
        put(path, "DCF", Z3="=IRR(A1:A3)")
        was = path.read_bytes()
        rep = verify(str(path), spec_path=str(spec))
        assert rep["ok"] is False and rep["recalculated"] is False and "DCF!Z3" in rep["not_recalculated"] and "IRR" in rep["not_recalculated"], rep
        try:
            snapshot_cases(str(path), str(spec))
            raise AssertionError("cases went on")
        except CannotCalculate as e:
            assert "DCF!Z3" in str(e) and "IRR" in str(e)
        assert path.read_bytes() == was and sorted(os.listdir(t)) == ["TEST_model.map.json", "TEST_model.xlsx", "spec.json"]
        res = subprocess.run([sys.executable, "-X", "utf8", str(CLI), "cases", str(path), str(spec)], capture_output=True, text=True, encoding="utf-8")
        out = json.loads(res.stdout)
        assert res.returncode == 1 and "DCF!Z3" in out["python"] and "IRR" in out["python"], out


def test_a_loop_is_named_cell_by_cell():
    with tempfile.TemporaryDirectory() as t:
        path, spec = built(t)
        put(path, "DCF", Z3="=Z4+1", Z4="='Tearsheet'!Z9", Z6="=Z3*2")
        put(path, "Tearsheet", Z9="='DCF'!Z3")
        rep = verify(str(path), spec_path=str(spec))
        assert rep["ok"] is False and set(rep["recalc"]["circular"]) == {"DCF!Z3,Z4", "Tearsheet!Z9"}, rep["recalc"]["circular"]
        assert "There is a circular reference" in rep["circular"] and "Excel" not in rep["circular"], rep["circular"]


def test_a_selector_that_names_no_case_is_not_ok():
    with tempfile.TemporaryDirectory() as t:
        path, spec = built(t)
        put(path, "Drivers & Casing", B5="Upside")
        rep = verify(str(path), spec_path=str(spec))
        assert rep["ok"] is False and "'Upside'" in rep["selected_case"] and "Base" in rep["selected_case"], rep
        put(path, "Drivers & Casing", B5="bull")                                       # Excel matches the name whatever its capitals
        assert "selected_case" not in verify(str(path), spec_path=str(spec))


def test_the_reported_quarters_do_not_loop_through_the_adjusted_tax_rate():
    """Adjusted operating income without adjusted net income: the rate had no history, and the income statement and the
    driver each read it off the other. The same held for share counts and for the tax line when the data has none."""
    adj = "Income Statement (Adjusted)"

    def only_operating_income(lines):
        lines[("Highlights", "Adjusted Operating Income")] = dict(lines[(adj, "Operating Income")])

    def and_net_income(lines):
        only_operating_income(lines)
        lines[("Highlights", "Adjusted Net Income")] = dict(lines[(adj, "Net Income")])

    def no_share_counts(lines):
        for label in ("Basic Weighted Avg. Shares", "Diluted Weighted Avg. Shares"):
            del lines[(adj, label)]

    def no_tax(lines):
        for key in [k for k in lines if k[1] in ("Income Tax Expense", "Tax Rate (%)")]:
            del lines[key]

    for change, said in ((None, True), (only_operating_income, True), (and_net_income, False), (no_share_counts, True), (no_tax, True)):
        with tempfile.TemporaryDirectory() as t:
            path, spec = built(t, change)
            rep = verify(str(path), spec_path=str(spec))
            assert rep["recalc"]["circular"] == [], (change, rep["recalc"]["circular"])
            points = " ".join(json.loads(spec.read_text(encoding="utf-8")).get("points") or [])
            assert ("no adjusted net income" in points) is said, points
            if change not in (no_share_counts, no_tax):
                ws = load_workbook(path, data_only=True)["Income Statement"]
                row = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 2).value == "% Adjusted Tax Rate")
                assert abs(ws.cell(row, 4).value - 0.2) < 1e-4, ws.cell(row, 4).value               # the first reported quarter: 20% either way


def test_cases_that_come_to_one_figure_are_told():
    """In a chat nobody sees that the grids were left empty, so the command says it; with figures of their own it says nothing."""
    with tempfile.TemporaryDirectory() as t:
        _build(t, None, {"cases": "3"}, apart=False)
        path, spec = Path(t) / "TEST_model.xlsx", Path(t) / "spec.json"
        got = snapshot_cases(str(path), str(spec))
        assert "YE2027, YE2028" in got["cases_equal"] and got["Bear"] == got["Bull"], got
        kept = S.uses_excel, S.open_session                            # with Excel the output is what it was; the session opened here is still the calculator
        S.uses_excel, S.open_session = lambda: True, S.SheetSession
        try:
            assert list(snapshot_cases(str(path), str(spec))) == ["Bear", "Base", "Bull"]
        finally:
            S.uses_excel, S.open_session = kept
        path, spec = built(t, cases="3")
        assert "cases_equal" not in snapshot_cases(str(path), str(spec))


def test_reported_tax_when_the_data_has_no_tax_line():
    taxes = ("Income Tax Expense", "Tax Rate (%)")
    fy24 = 4                                                                                         # 1Q24 to 4Q24, then the year
    with tempfile.TemporaryDirectory() as t:
        lines = C.figures()
        rep, points, row = recalculated(t, without(*taxes))
        assert rep["ok"] is True and "pre-tax income less net income" in points, (rep["recalc"], points)
        assert abs(row("Income Statement", "Net Income")[fy24] - lines[("GAAP Results", "Net Income")]["FY2024"]) < 1e-3
        assert abs(row("Income Statement", "Diluted EPS")[fy24] - lines[("GAAP Results", "Diluted EPS")]["FY2024"]) < 1e-4
    with tempfile.TemporaryDirectory() as t:                                                        # nothing to work it out from: said, not guessed
        rep, points, row = recalculated(t, without(*taxes, "Net Income"))
        assert rep["recalc"]["circular"] == [] and "are before tax" in points and "less net income" not in points, points
    with tempfile.TemporaryDirectory() as t:
        assert "income tax" not in recalculated(t)[1]


def test_reported_cost_when_the_data_has_no_cost_line():
    """The driver's reported cells link to the line, so a line worked out from its driver there was a circle."""
    with tempfile.TemporaryDirectory() as t:
        rep, points, row = recalculated(t, without("Cost of Revenue"))
        assert rep["ok"] is True and rep["recalc"]["circular"] == [] and "revenue less gross profit" in points, (rep["recalc"], points)
        assert abs(row("Margin Build", "Cost of Revenue")[0] - 0.41 * 500) < 1e-3 and abs(row("Margin Build", "GM %")[0] - 0.59) < 1e-6
    with tempfile.TemporaryDirectory() as t:
        rep, points, row = recalculated(t, without("Cost of Revenue", "Gross Profit"))
        assert rep["recalc"]["circular"] == [] and rep["recalc"]["errors"] == [] and "neither a cost of revenue nor a gross profit" in points, (rep["recalc"], points)
        assert row("Margin Build", "Cost of Revenue")[0] is None
    refunds = {"cost_tree_add": [{"id": "refunds", "label": "Refunds", "section": "Opex"}],
               "extra_drivers": [{"id": "refunds_pct", "label": "Refunds % of revenue", "section": "Cost", "target": "refunds", "target_sub": "pct_of",
                                  "type": "pct_of_base", "cased": "Y", "format": "%"}], "values": {"refunds_pct": {"Base": {"3Q26": 0.02}}}}
    with tempfile.TemporaryDirectory() as t:                                                        # a cost line of the analyst's, with no history anywhere
        rep, points, row = recalculated(t, None, refunds)
        assert rep["ok"] is True and rep["recalc"]["circular"] == [] and row("Margin Build", "Refunds")[0] is None, rep["recalc"]


def test_newer_functions_written_by_their_plain_names():
    """A file holds IFS as _xlfn.IFS; under the bare name Excel and the calculator both show #NAME?."""
    cells = {"B2": "Sites", "C2": 4, "C3": 6, "C4": '=IFS(C2>3,1,TRUE,2)', "C5": '=MAXIFS(C2:C3,C2:C3,">1")+DAYS(45,40)',
             "C6": '=IF(ISNUMBER(C2),SWITCH(C3,6,"IFS(","no"),"")'}
    side = {"name": "Unit Build", "cells": [{"cell": a1, "value": v} for a1, v in cells.items()],
            "period_tables": [{"anchor": "B9", "from": "1Q26", "lines": {"units": {"label": "Units", "dsl": "=IFNA(STDEV.P(1,3),0)*5", "fy": "sum"}}}]}
    with tempfile.TemporaryDirectory() as t:
        _build(t, None, {}, {"side_builds_specs": [side], "settled": {"side:link": "the tab stands on its own"}})
        path, spec = Path(t) / "TEST_model.xlsx", Path(t) / "spec.json"
        rep = verify(str(path), spec_path=str(spec))
        assert rep["ok"] is True, rep
        ws, shown = load_workbook(path)["Unit Build"], load_workbook(path, data_only=True)["Unit Build"]
        assert [ws[a].value for a in ("C4", "C5")] == ["=_xlfn.IFS(C2>3,1,TRUE,2)", '=_xlfn.MAXIFS(C2:C3,C2:C3,">1")+_xlfn.DAYS(45,40)']
        assert ws["C6"].value == '=IF(ISNUMBER(C2),_xlfn.SWITCH(C3,6,"IFS(","no"),"")' and "_xlfn.IFNA(_xlfn.STDEV.P(1,3),0)" in ws["C10"].value, ws["C10"].value
        assert [shown[a].value for a in ("C4", "C5", "C6", "C10")] == [1, 11, "IFS(", 5]


def test_a_save_that_fails_leaves_the_model_as_it_was():
    with tempfile.TemporaryDirectory() as t:
        path, spec = built(t)
        was, kept = path.read_bytes(), (S.write_figures, os.replace, time.sleep)

        def broken(source, out, *a, **k):
            Path(out).write_bytes(b"half a file")
            raise OSError("the disk is full")

        def held(a, b):
            raise PermissionError(13, "held", str(b))

        for name, patch, words in (("write", broken, "disk is full"), ("replace", held, "open in another program")):
            S.write_figures, os.replace, time.sleep = patch if name == "write" else kept[0], patch if name == "replace" else kept[1], lambda s: None
            try:
                snapshot_cases(str(path), str(spec))
                raise AssertionError(name + " went through")
            except (OSError, RuntimeError) as e:
                assert words in str(e), e
            finally:
                S.write_figures, os.replace, time.sleep = kept
            assert path.read_bytes() == was and sorted(os.listdir(t)) == ["TEST_model.map.json", "TEST_model.xlsx", "spec.json"], name
        if os.name == "nt" or os.getuid() != 0:                # root writes to a read-only file all the same
            os.chmod(path, stat.S_IREAD)
            try:
                rep = verify(str(path), spec_path=str(spec))
                assert "cannot be written" in rep["not_recalculated"] and rep["ok"] is False, rep
            finally:
                os.chmod(path, stat.S_IREAD | stat.S_IWRITE)
            assert path.read_bytes() == was


def test_which_engine_is_used():
    kept = sys.platform
    try:
        del os.environ["FMB_ENGINE"]
        for platform, excel in (("win32", True), ("linux", False), ("darwin", False)):
            sys.platform = platform
            assert S.uses_excel() is excel, platform
        assert isinstance(S.open_session("model.xlsx"), S.SheetSession)                                  # not opened yet, only chosen
        sys.platform = "win32"
        os.environ["FMB_ENGINE"] = "python"
        assert S.uses_excel() is False
    finally:
        sys.platform = kept
        os.environ["FMB_ENGINE"] = "python"


# ---- the finished file, part by part
SHEET = (b'<?xml version="1.0" encoding="UTF-8"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
         b'<row r="1" spans="1:3"><c r="A1" s="3" t="s"><v>0</v></c><c r="B1" s="1"><f>A1&gt;"x &lt; y"</f><v>5</v></c><c r="C1" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>'
         b'<row r="2"><c r="B2" s="7"/><c r="D2"><f t="shared" ref="D2:D3" si="0">A1</f></c></row><row r="3"/>'
         b'</sheetData><pageMargins left="0.7" right="0.7"/></worksheet>')


def test_results_go_into_the_cells_and_nothing_else_moves():
    E = S._Entry
    out = S._sheet_with(SHEET, {(1, 2): E("R&D < 5"), (1, 3): E(True), (2, 4): E(ERRORS["#N/A"])}, "S", {})
    assert b'<c r="B1" s="1" t="str"><f>A1&gt;"x &lt; y"</f><v>R&amp;D &lt; 5</v></c>' in out
    assert b'<c r="C1" t="b"><f>1/0</f><v>1</v></c>' in out
    assert b'<c r="D2" t="e"><f t="shared" ref="D2:D3" si="0">A1</f><v>#N/A</v></c>' in out
    assert out.startswith(SHEET[:SHEET.index(b'<c r="B1"')]) and out.endswith(b'<row r="3"/></sheetData><pageMargins left="0.7" right="0.7"/></worksheet>')
    out = S._sheet_with(SHEET, {(1, 2): E(0.1 + 0.2), (1, 3): E(None), (2, 4): E(1e22)}, "S", {})
    assert b"<v>0.30000000000000004</v>" in out and b'<c r="C1"><f>1/0</f></c>' in out and b"<v>1e+22</v>" in out
    # a typed figure takes the place of what the cell held, and finds a place where the file lists no cell
    out = S._sheet_with(SHEET, {(1, 1): E(12.5, True), (1, 3): E(4.0, True), (2, 1): E("a", True), (2, 2): E(7.0, True), (2, 5): E(2.0, True)}, "S", {})
    root = ElementTree.fromstring(out)
    cells = {c.get("r"): (c.get("t"), c.get("s"), [x.tag.split("}")[1] for x in c], c[-1].text if len(c) else None) for c in root.iter(S._MAIN + "c")}
    assert cells["A1"] == (None, "3", ["v"], "12.5") and cells["C1"] == (None, None, ["v"], "4") and cells["B2"] == (None, "7", ["v"], "7"), cells
    assert cells["A2"] == ("str", None, ["v"], "a") and cells["E2"][3] == "2" and [c for c in cells] == ["A1", "B1", "C1", "A2", "B2", "D2", "E2"]
    try:
        S._sheet_with(SHEET, {(9, 1): E(1.0)}, "Sheet S", {})
        raise AssertionError("a figure was lost without a word")
    except RuntimeError as e:
        assert "Sheet S" in str(e) and "A9" in str(e)


def test_the_calculation_request_and_the_formula_list():
    head = b'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/>'
    assert S._calculates_on_opening(head + b'<calcPr calcId="191029"/></workbook>') == head + b'<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'
    assert S._calculates_on_opening(head + b"<extLst/></workbook>") == head + b'<calcPr fullCalcOnLoad="1"/><extLst/></workbook>'
    assert S._calculates_on_opening(head + b"</workbook>") == head + b'<calcPr fullCalcOnLoad="1"/></workbook>'
    with tempfile.TemporaryDirectory() as t:                  # a figure typed over a formula: Excel's own list of formula cells must go
        path, _ = built(t)
        extra = {"xl/calcChain.xml": b'<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="E5" i="1"/></calcChain>'}
        old = parts(path)
        old["[Content_Types].xml"] = old["[Content_Types].xml"].replace(
            b"</Types>", b'<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>')
        old["xl/_rels/workbook.xml.rels"] = old["xl/_rels/workbook.xml.rels"].replace(
            b"</Relationships>", b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>')
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in {**old, **extra}.items():
                z.writestr(name, data)
        with S.SheetSession(str(path)) as xl:
            xl.app.CalculateFullRebuild()
            xl.save()
        assert "xl/calcChain.xml" in parts(path)
        with S.SheetSession(str(path)) as xl:
            rng = xl.wb.Worksheets("Tearsheet").Range("E5")
            assert rng.HasFormula
            rng.Value2 = 5.0
            xl.save()
        now = parts(path)
        assert "xl/calcChain.xml" not in now and b"calcChain" not in now["[Content_Types].xml"] + now["xl/_rels/workbook.xml.rels"]
        assert load_workbook(path)["Tearsheet"]["E5"].value == 5


def test_a_cell_hands_back_what_excel_would():
    with tempfile.TemporaryDirectory() as t:
        path, _ = built(t)
        was = path.read_bytes()
        put(path, "DCF", Z1="=1/0", Z2=None, Z3="text", Z4=True)
        was = path.read_bytes()
        with S.SheetSession(str(path), read_only=True) as xl:
            ws = xl.wb.Worksheets("dcf")                               # Excel finds a sheet whatever its capitals
            assert ws.Name == "DCF" and ws.Range("$Z$1").Value2 == -2146826281 and ws.Range("Z2").Value2 is None
            assert ws.Range("Z3").Value2 == "text" and ws.Range("Z4").Value2 is True and ws.Range("Z2").Formula == ""
            ws.Range("Z2").Value2 = 4
            assert ws.Range("Z2").Value2 == 4.0
            ws.Range("Z2").ClearContents()
            assert ws.Range("Z2").Value2 is None and xl.typed() == {}  # put in and taken out again
            try:
                xl.save()
                raise AssertionError("a read-only session saved")
            except RuntimeError as e:
                assert "read only" in str(e)
        assert path.read_bytes() == was


if __name__ == "__main__":
    failed = 0
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            try:
                fn()
                print("ok  ", name)
            except AssertionError as e:
                failed += 1
                print("FAIL", name, e)
    print(f"{failed} failed" if failed else "all passed")
    sys.exit(1 if failed else 0)
