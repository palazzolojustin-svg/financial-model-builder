"""A whole model for a small made-up company, from the page's answers to the workbook, with neither
Excel nor a browser: what the build does with a memo line, a missing cash line, annual history
columns, a driver taken off the page, annual-only years with a gap, and decisions written loosely.

Run: python tests/test_small_build.py   (or pytest)
"""
import copy
import json
import sys
import tempfile
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import small_company as C  # noqa: E402
from fmb import verify as V  # noqa: E402
from fmb.build_notes import case_blocks, compose, empty_side_inputs  # noqa: E402
from fmb.spec_builder import build_spec  # noqa: E402


def lines_of(spec: dict, sheet: str) -> dict:
    return {b["line"]["id"]: b["line"] for b in spec["sheets"][sheet]["blocks"] if "line" in b}


def driver(spec: dict, did: str) -> dict:
    return next(d for d in spec["drivers"] if d["id"] == did)


def test_an_untouched_page_builds_a_workbook_with_nothing_of_a_tool_in_it():
    data = C.company()
    res = C.resolve(C.answers(data), data)
    assert C.blocking(res) == [] and set(C.items(res, "open")) == set(), C.items(res, "open")
    spec, model_data = build_spec(res["inputs"], data)
    with tempfile.TemporaryDirectory() as tmp:
        path = C.workbook(spec, model_data, tmp)
        static = V.static_checks(str(path))
        assert static["issues"] == [] and static["fingerprints"] == [], static
        assert static["creator"] == "A. Analyst" and static["lastModifiedBy"] == "A. Analyst"
        assert V.package_checks(str(path)) == {"fingerprints": [], "recorded_path": False}
        with zipfile.ZipFile(path) as z:
            app = z.read("docProps/app.xml").decode("utf-8")
        assert "<Application>Microsoft Excel</Application>" in app and "AppVersion" not in app, app
        # as built, every case block reads the selected case through a link: the check says so, and so do the notes
        found = V.case_metric_checks(str(path))
        assert found["typed"] is False and found["live"] and "Tearsheet!" in found["live"][0], found
        assert case_blocks(str(path)) == "live"
        doc = compose(spec, model=str(path), date="2026-12-01")
        said = " ".join(i for b in doc["blocks"] if b.get("type") == "bullets" for i in b["items"])
        assert "still read the selected case" in said
        assert V.revenue_tie(str(path)) == []                    # nothing is calculated without Excel, so there is nothing to compare yet


def test_a_memo_line_is_not_revenue():
    data = C.company()
    # a memo line in the model's own currency (part of Product, shown on its own), and one that is a count
    dec = {"revenue_tree_add": [{"id": "consumables", "label": "Consumables (memo)", "parent": "", "kind": "kpi", "format": "amount"},
                                {"id": "units", "label": "Units Shipped", "parent": "", "kind": "kpi"}],
           "kpi_history": {"Consumables (memo)": {"1Q25": 210, "2Q25": 215, "3Q25": 220, "4Q25": 225, "1Q26": 230, "2Q26": 235},
                           "Units Shipped": {"1Q25": 40, "2Q25": 42, "3Q25": 44, "4Q25": 46, "1Q26": 48, "2Q26": 50}}}
    spec, model_data = C.spec_of(C.answers(data), data, dec)
    build = lines_of(spec, "Revenue Build")
    assert "units" in build and "consumables" in build                          # both lines are on the build
    statement = lines_of(spec, "Income Statement")
    assert "is_product" in statement and "is_service" in statement and "is_units" not in statement and "is_consumables" not in statement
    for sheet in ("Revenue Build", "Income Statement"):
        total = lines_of(spec, sheet)["total_rev"]
        formulas = " ".join(str(total.get(k) or "") for k in ("dsl", "proj_dsl", "hist_dsl"))
        assert "units" not in formulas and "consumables" not in formulas, (sheet, formulas)
        assert "product" in formulas and "service" in formulas, (sheet, formulas)
    revenue = next(r for r in spec["variance"]["rows"] if r["label"] == "Revenue")
    assert revenue["street_from"]["gap"] < 1e-6, revenue["street_from"]         # the model's revenue history is the Street's: no memo line in it


def test_the_revenue_tie_reads_the_two_totals():
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "m.xlsx"
        wb = Workbook()
        a, b = wb.active, wb.create_sheet("Revenue Build")
        a.title = "Income Statement"
        for col, (x, y) in {"D": (500.0, 500.0), "E": (560.0, 510.0), "F": (520.2, 520.0)}.items():
            a[f"{col}10"], b[f"{col}15"] = x, y
        wb.save(path)
        mp = {"columns": {"1Q26": "D", "2Q26": "E", "3Q26": "F"}, "lines": {"Income Statement": {"total_rev": 10}, "Revenue Build": {"total_rev": 15}}}
        path.with_suffix(".map.json").write_text(json.dumps(mp), encoding="utf-8")
        assert V.revenue_tie(str(path)) == ["2Q26: Income Statement 560.0 against Revenue Build 510.0"]      # a rounding difference is not a gap


def test_no_cash_line_among_the_balance_sheet_figures():
    data = C.company(lambda lines: lines.pop(("Assets", "Cash & Cash Equivalents")))
    spec, model_data = C.spec_of(C.answers(data), data)
    assert any("No cash line was found" in p for p in spec["points"]), spec.get("points")
    assert "cash_check" not in lines_of(spec, "Cash Flow Statement")
    with tempfile.TemporaryDirectory() as tmp:
        C.workbook(spec, model_data, tmp)
    whole, _ = C.spec_of(C.answers(C.company()), C.company())
    assert "cash_check" in lines_of(whole, "Cash Flow Statement")


def test_annual_history_columns_from_the_consensus_files_alone():
    data = C.company()
    spec, model_data = C.spec_of(C.answers(data, historyStarts="1Q25", annualHistory="2024"), data)
    assert spec["horizon"]["annual_hist_years"] == [2024] and spec["horizon"]["first_hist_quarter"] == "1Q25"
    with tempfile.TemporaryDirectory() as tmp:
        path = C.workbook(spec, model_data, tmp)
        cols = json.loads(path.with_suffix(".map.json").read_text(encoding="utf-8"))["columns"]
        assert list(cols)[:2] == ["FY2024", "1Q25"] and "1Q24" not in cols, list(cols)[:6]
    # years no file has a figure for: the columns are there and empty, and the build still goes through
    spec, model_data = C.spec_of(C.answers(data, annualHistory="2022, 2023"), data)
    assert spec["horizon"]["annual_hist_years"] == [2022, 2023]
    with tempfile.TemporaryDirectory() as tmp:
        path = C.workbook(spec, model_data, tmp)
        assert V.static_checks(str(path))["issues"] == []


def test_a_proposed_driver_taken_off_the_page_is_kept_for_its_line():
    data = C.company()
    ans = C.answers(data)
    ans["drivers"] = [d for d in ans["drivers"] if d["ref"] != "product_g"]
    res = C.resolve(ans, data)
    item = C.items(res)["drv:product_g"]
    assert item["status"] == "auto" and not item.get("blocking") and "cannot be projected without it" in item["about"], item
    spec, model_data = build_spec(res["inputs"], data)
    kept = driver(spec, "product_g")
    assert kept["cased"] is False and len(kept["values"]["Active"]) == 12, kept          # one line, its blanks filled like any other
    with tempfile.TemporaryDirectory() as tmp:
        C.workbook(spec, model_data, tmp)


def test_a_driver_dropped_in_the_decisions_is_kept_for_its_line():
    data = C.company()
    res = C.resolve(C.answers(data), data, {"drivers": {"d2": "drop"}})          # "drop" is taken as {"drop": true}
    assert "dec:shape" not in C.items(res) and C.items(res)["drv:service_g"]["status"] == "auto"
    spec, _ = build_spec(res["inputs"], data)
    assert driver(spec, "service_g")["cased"] is False and driver(spec, "product_g")["cased"] is True


def test_a_line_with_no_driver_in_the_inputs_gets_one_line_of_its_own():
    data = C.company()
    inputs = copy.deepcopy(C.resolve(C.answers(data), data)["inputs"])
    inputs["drivers"] = [d for d in inputs["drivers"] if d["id"] != "service_g"]
    inputs["driver_grid"] = {k: v for k, v in (inputs.get("driver_grid") or {}).items() if k != "service_g"}
    spec, model_data = build_spec(inputs, data)
    made = driver(spec, "service_g")
    assert made["cased"] is False and made["label"] == "Service Growth y/y" and len(made["values"]["Active"]) == 12, made
    assert any("No driver was given for Service" in p for p in spec["points"]), spec["points"]
    with tempfile.TemporaryDirectory() as tmp:
        C.workbook(spec, model_data, tmp)
    # a line typed as a level takes a level driver
    inputs["revenue_tree"] = [dict(r, kind="direct") if r["id"] == "service" else r for r in inputs["revenue_tree"]]
    spec, _ = build_spec(inputs, data)
    level = driver(spec, "service_lvl")
    assert level["fmt"].startswith("amount") and abs(level["values"]["Active"]["4Q27"] - 100.0 * 1.03 ** 15) < 0.01, level


def test_annual_only_years_run_on_without_a_gap():
    data = C.company()
    spec, _ = C.spec_of(C.answers(data, annualYears="2030"), data)
    assert spec["horizon"]["annual_only_years"] == [2029, 2030]
    assert any("FY2029 was added" in p for p in spec["points"]), spec["points"]
    spec, _ = C.spec_of(C.answers(data, annualYears="2029, 2030"), data)
    assert not any("added to the years given" in p for p in spec.get("points") or [])


def test_a_company_nothing_names():
    data = C.company()
    inputs = copy.deepcopy(C.resolve(C.answers(data), data)["inputs"])
    nameless = dict(data, ticker=None)
    inputs["setup"]["company_name"] = ""
    spec, _ = build_spec(inputs, nameless)                       # the ticker typed on the page stands in for the name
    assert spec["company"]["name"] == "TEST" and spec["company"]["ticker"] == "TEST"
    inputs["setup"]["ticker"] = ""
    try:
        build_spec(inputs, nameless)
    except ValueError as e:
        assert "name the company" in str(e), e
    else:
        raise AssertionError("a model nothing names must stop with the reason")


def test_a_driver_moved_to_another_line_takes_its_own_id():
    data = C.company()
    ans = C.answers(data)
    moved = next(d for d in ans["drivers"] if d["ref"] == "product_g")
    moved["name"], moved["how_it_shows_up"] = "Service growth", "yoy growth rate driver for Service revenue"
    ans["drivers"] = [d for d in ans["drivers"] if d["ref"] != "service_g"]
    res = C.resolve(ans, data)
    rows = {d["id"]: d for d in res["inputs"]["drivers"]}
    on_service = [d for d in rows.values() if d.get("target") == "service"]
    assert len(on_service) == 1 and on_service[0]["id"] not in ("product_g", "service_g"), on_service
    assert rows["product_g"]["target"] == "product" and rows["product_g"]["cased"] == "N"        # Product keeps a driver of its own
    assert C.items(res)["drv:product_g"]["status"] == "auto"


def test_multiples_and_weights_are_matched_to_the_models_names():
    data = C.company()
    ans = C.answers(data, cases="3")
    res = C.resolve(ans, data, {"multiples": {"base": {"ye 2027": 12.0}, " BULL": {"YE2028": 15.0}}, "weights": {"bear": 0.25, "Base": 0.5, "BULL": 0.25}})
    assert "dec:names" not in C.items(res)
    ts = res["inputs"]["tearsheet"]
    assert ts["multiples"]["Base"]["YE2027"] == 12.0 and ts["multiples"]["Bull"]["YE2028"] == 15.0, ts["multiples"]
    assert ts["weights"] == {"Bear": 0.25, "Base": 0.5, "Bull": 0.25}, ts["weights"]
    res = C.resolve(ans, data, {"multiples": {"Upside": {"YE2027": 10.0}, "Base": {"FY27": 11.0}}, "weights": {"Blowout": 0.1}})
    item = C.items(res)["dec:names"]
    assert item["status"] == "open" and item["blocking"] is True
    for words in ("multiples: no case is called Upside", "multiples, Base: no price target is called FY27", "weights: no case is called Blowout"):
        assert words in item["text"], item["text"]
    assert "cases: Bear, Base, Bull" in item["about"] and "YE2027, YE2028" in item["about"], item["about"]


def test_decisions_written_in_the_wrong_shape_stop_the_build():
    data = C.company()
    res = C.resolve(C.answers(data), data, {"driver_fill": {"capex": {"base": {"from": "magic"}}, "dep": "hold"}, "weights": [0.2, 0.6, 0.2]})
    item = C.items(res)["dec:shape"]
    assert item["status"] == "open" and item["blocking"] is True
    assert "driver_fill.capex (no fill rule is called 'magic')" in item["text"] and "weights (an object is expected" in item["text"], item["text"]
    assert res["inputs"]["driver_fill"]["dep"] == {"base": {"from": "hold"}}             # a rule given as the name of its source is taken as meant


def test_setup_periods_in_the_decisions():
    data = C.company()
    res = C.resolve(C.answers(data), data, {"setup": {"last_quarterly_estimate": "Q4 2027"}})
    assert res["inputs"]["setup"]["last_quarterly_estimate"] == "4Q27" and "setup:last_quarterly_estimate" not in C.items(res)
    res = C.resolve(C.answers(data), data, {"setup": {"last_quarterly_estimate": "FY2028"}})
    item = C.items(res)["setup:last_quarterly_estimate"]
    assert item["status"] == "open", item
    assert res["inputs"]["setup"]["last_quarterly_estimate"] == "4Q28"                    # what is not a quarter is not used


def test_a_typed_number_too_long_to_be_a_figure_is_none():
    from fmb import inputs_page
    assert inputs_page.num("12") == 12.0 and inputs_page.num("(1,250)") == -1250.0 and inputs_page.num("5.2%") == 5.2
    # digits past what a number can hold are no figure, typed or given as a number
    for given in ("9" * 400, "(" + "9" * 400 + ")", "-" + "9" * 400, 10 ** 400, float("inf"), float("nan"), "inf", "nan", "1e999"):
        assert inputs_page.num(given) is None, str(given)[:12]


def test_the_fiscal_year_end_month_is_a_month_or_an_open_item():
    data = C.company()
    ans = C.answers(data)
    month = lambda res: res["inputs"]["setup"]["fiscal_year_end_month"]                    # noqa: E731
    for given, want in ((6, 6), ("6", 6), ("June", 6), ("jun", 6), ("Sept.", 9), (12.0, 12)):
        res = C.resolve(ans, data, {"setup": {"fiscal_year_end_month": given}})
        assert month(res) == want and "setup:fiscal_year_end_month" not in C.items(res), (given, month(res))
    # what is not a month is not used, and is an open item in place of an error that stops the reading
    for given in ("notamonth", 13, 0, 6.5, "Ju", True, [6], float("nan"), float("inf"), -float("inf"), 10 ** 400, "nan", "inf"):
        res = C.resolve(ans, data, {"setup": {"fiscal_year_end_month": given}})
        item = C.items(res)["setup:fiscal_year_end_month"]
        assert month(res) == 12 and item["status"] == "open" and item["text"] == str(given), (given, item)
        assert item["about"] == ("fiscal year end month in the decisions is not a month (a number from 1 to 12, or the month's name), so it is "
                                 "not used: the model's years end in December"), item
    # the same on the page, where the box takes anything typed; a month in the decisions then settles it
    typed = C.answers(data)
    typed["setup"]["fyEnd"] = "13"
    res = C.resolve(typed, data, {})
    item = C.items(res)["setup:fiscal_year_end_month"]
    assert month(res) == 12 and item["text"] == "13" and item["about"].startswith("fiscal year end month is not a month"), item
    res = C.resolve(typed, data, {"setup": {"fiscal_year_end_month": 9}})
    assert month(res) == 9 and "setup:fiscal_year_end_month" not in C.items(res)
    typed["setup"]["fyEnd"] = "September"
    res = C.resolve(typed, data, {})
    assert month(res) == 9 and "setup:fiscal_year_end_month" not in C.items(res)


def test_a_line_added_under_another_spelling_of_its_id_is_the_same_line():
    data = C.company()
    ans = C.answers(data)
    plain = C.resolve(ans, data, {"revenue_tree_add": [{"id": "service", "label": "Services"}]})
    loose = C.resolve(ans, data, {"revenue_tree_add": [{"id": " Service ", "label": "Services"}]})
    assert loose["inputs"]["revenue_tree"] == plain["inputs"]["revenue_tree"]             # one line, replaced; not a second line of that name
    assert [r["label"] for r in loose["inputs"]["revenue_tree"] if r["id"] == "service"] == ["Services"]
    # a new line under a parent spelt another way goes under that parent, and names it the way the tree does
    res = C.resolve(ans, data, {"revenue_tree_add": [{"id": "memo", "label": "Memo line", "parent": "PRODUCT", "kind": "kpi"}]})
    tree = res["inputs"]["revenue_tree"]
    at = [r["id"] for r in tree]
    assert at.index("memo") == at.index("product") + 1 and tree[at.index("memo")]["parent"] == "product", at


SIDE = {"name": "Unit Build", "period_tables": [{"anchor": "B4", "from": "1Q26", "lines": {
    "units": {"label": "Units (k)", "fmt": "amount", "values": {"1Q26": 48, "2Q26": 50}, "fy": "sum"},
    "price": {"label": "Revenue per unit", "values": {pid: 8.0 for pid in ("1Q26", "2Q26", "3Q26", "4Q26")}, "fy": "avg"},
    "rev": {"label": "Revenue", "dsl": "=IF(COUNT([units],[price])<2,\"\",[units]*[price])", "fy": "sum"},
    "growth": {"label": "% y/y", "fmt": "pct_plain", "dsl": "=IFERROR([rev]/[rev@py]-1,\"\")"}}}]}


def test_a_year_of_blank_driver_cells_averages_to_nothing_not_an_error():
    from openpyxl import load_workbook
    data = C.company()
    dec = {"revenue_tree_add": [{"id": "take_rate", "label": "Take rate", "parent": "", "kind": "kpi", "format": "pct"}],
           "extra_drivers": [{"id": "take_rate_d", "label": "Take rate", "section": "Revenue", "target": "take_rate", "type": "pct_level",
                              "cased": "N", "format": "%"}]}
    spec, model_data = C.spec_of(C.answers(data), data, dec)
    drv = next(d for d in spec["drivers"] if d["id"] == "take_rate_d")
    assert drv["fy"] == "avg" and not any(v is not None for v in (drv["values"].get("Active") or {}).values())       # nothing fills it
    with tempfile.TemporaryDirectory() as t:
        path = C.workbook(spec, model_data, t)
        mp = json.loads(Path(path).with_suffix(".map.json").read_text(encoding="utf-8"))
        ws = load_workbook(path)["Drivers & Casing"]
        row, col = mp["drivers"]["take_rate_d"], mp["drivers_columns"]
        assert ws.cell(row, 2).value == "Active"
        assert ws[f"{col['FY2027']}{row}"].value == f'=IFERROR(AVERAGE({col["1Q27"]}{row}:{col["4Q27"]}{row}),"")'      # nothing typed in 2027
        assert ws[f"{col['FY2026']}{row}"].value == f"=AVERAGE({col['1Q26']}{row}:{col['4Q26']}{row})"                  # its reported quarters link to the line


def test_typed_rows_of_a_side_build_that_hold_no_figure_are_listed():
    data = C.company()
    ans = C.answers(data)
    ans["side_builds"] = [{"tab": "Unit Build", "what": "units times revenue per unit, by quarter"}]
    spec, _ = C.spec_of(ans, data, {"side_builds_specs": [SIDE], "settled": {"side:link": "the tab stands on its own"}})
    found = empty_side_inputs(spec)
    assert len(found) == 2, found
    assert found[0].startswith("Unit Build: Units (k) has no figure for 3Q26 to FY2030 (12).")
    assert found[1].startswith("Unit Build: Revenue per unit has no figure for 1Q27 to FY2030 (10).")
    doc = compose(spec, date="2026-12-01")
    at = next(i for i, b in enumerate(doc["blocks"]) if b.get("text") == "Left for you to fill")
    assert any("Unit Build: Units (k) has no figure" in i for i in doc["blocks"][at + 1]["items"])
    full = copy.deepcopy(SIDE)
    for key in ("units", "price"):
        full["period_tables"][0]["lines"][key]["dsl"] = f"=[{key}@pq]"
    spec, _ = C.spec_of(ans, data, {"side_builds_specs": [full], "settled": {"side:link": "the tab stands on its own"}})
    assert empty_side_inputs(spec) == []


def test_an_empty_typed_cell_of_a_side_build_is_an_input_cell():
    from openpyxl import load_workbook
    from fmb import styles as S
    data = C.company()
    ans = C.answers(data)
    ans["side_builds"] = [{"tab": "Unit Build", "what": "units times revenue per unit, by quarter"}]
    spec, model_data = C.spec_of(ans, data, {"side_builds_specs": [SIDE], "settled": {"side:link": "the tab stands on its own"}})
    with tempfile.TemporaryDirectory() as t:
        path = C.workbook(spec, model_data, t)
        ws = load_workbook(path)["Unit Build"]
        rows = {str(ws.cell(r, 2).value): r for r in range(1, ws.max_row + 1) if ws.cell(r, 2).value}
        head = {str(ws.cell(4, c).value): c for c in range(3, ws.max_column + 1) if ws.cell(4, c).value}
        typed, empty = ws.cell(rows["Units (k)"], head["2Q26"]), ws.cell(rows["Units (k)"], head["1Q27E"])
        assert typed.value == 50 and empty.value is None
        assert empty.font.color.rgb == S.BLUE and empty.number_format == typed.number_format            # ready for the figure
        assert str(ws.cell(rows["Units (k)"], head["FY 2026E"]).value).startswith("=SUM(")               # the year adds its quarters up
        year = str(ws.cell(rows["Revenue per unit"], head["FY 2027E"]).value)
        assert year.startswith("=IFERROR(AVERAGE(") and year.endswith(',"")'), year                     # an average of nothing shows nothing
        rev = str(ws.cell(rows["Revenue"], head["1Q27E"]).value)
        assert rev.startswith("=IF(COUNT(") and "#" not in rev, rev                                     # blank until both inputs are typed
        assert V.static_checks(str(path))["issues"] == []


def test_the_tearsheet_ends_at_the_blended_tables():
    """Nothing stands to the right of the blended price targets, the R/R lines still read the Position
    cell, and a multiple step saved with an older model's answers or decisions is passed over."""
    from openpyxl import load_workbook
    data = C.company()
    for cases, side in (("5", "Long"), ("3", "Short")):
        ans = C.answers(data)
        ans["setup"].update({"cases": cases, "position": side, "multiple_step": "0.25"})
        spec, model_data = C.spec_of(ans, data, {"setup": {"multiple_step": 0.25}, "tearsheet": {"multiple_step": 0.25}})
        assert "multiple_step" not in spec["tearsheet"], spec["tearsheet"]
        with tempfile.TemporaryDirectory() as tmp:
            path = C.workbook(spec, model_data, tmp)
            ws = load_workbook(path)["Tearsheet"]
            cells = {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None}
            assert ws.max_column <= 19, ws.dimensions                                                  # column S closes the sheet
            assert not [v for v in cells.values() if "tactical" in str(v).lower() or "multiple step" in str(v).lower()]
            assert len(ws.conditional_formatting) == 0 and ws.row_dimensions[4].height == 17.25
            pos = next(k for k, v in cells.items() if v == "Position").replace("C", "E")
            assert cells[pos] == side and any(pos in str(dv.sqref) for dv in ws.data_validations.dataValidation)
            ratios = [cells["Q" + k[1:]] for k, v in cells.items() if v == "R/R"]
            assert len(ratios) == 2 and all(f'=IF($E${pos[1:]}="Short",' in f for f in ratios), ratios
            assert "Blended R/R" in cells.values()
            assert V.static_checks(str(path))["issues"] == []


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok", name)
    print("all passed")
