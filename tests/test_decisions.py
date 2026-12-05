"""The decisions file read strictly: a part in the wrong shape, a name that matches nothing in the
model and a cut-off that cannot apply are each reported, and none of them is half-used or ends in a
Python error.

Run: python tests/test_decisions.py   (or pytest)
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import small_company as C  # noqa: E402
from fmb.inputs_page import decisions_in_shape  # noqa: E402

QUARTERS_28 = ("1Q28", "2Q28", "3Q28", "4Q28")

FIGURES = {
    "multiples": {"Base": {"YE2027": "24x", "YE2028": "ten", "NTM": None}, "Bull": {"YE2027": " 30 "}},
    "values": {"product_g": {"Base": {"3Q26": "0.05", "4Q26": "={drv:service_g:Base}", "1Q27": [1], "2Q27": "5%"}, "3Q26": 0.05},
               "service_g": {"Bear": [1, 2]}},
    "driver_links": {"product_g": {"3Q26": "='Tab'!F3", "4Q26": "Tab!F3", "*": 5}},
    "dcf": {"exit_multiples": {"Base": "22x", "Bull": "high"}, "tax_rate": "0.21", "beta": "one", "cash_lines": "cash", "debt_lines": ["st_debt"]},
    "data_fixes": {"Revenue": {"3Q26": "912.0", "4Q26": "n/a", "_from": "the 10-Q"}, "Capex": 5},
    "kpi_history": {"Units": {"1Q25": 410, "2Q25": "many"}}}

ENTRIES = {
    "extra_drivers": ["x", None, {"label": "No id"}, {"id": "kept", "type": "yoy_pct"}],
    "revenue_tree": [{"id": "a"}, "b"], "cost_tree": [{"id": "c"}], "tearsheet_blocks": [{"basis": "YE"}],
    "revenue_tree_add": [{"id": "n1"}, 7], "mapping": {"interest_income": "Interest Income"}, "side_builds_specs": ["x"],
    "driver_fill": {"a": {"base": {"from": "flat", "value": "0.1"}}, "b": {"base": {"from": "flat", "value": [0.1]}}, "c": {"base": {"from": "flat"}},
                    "d": {"base": {"from": "values", "values": [1, 2]}}, "e": {"base": {"from": "values", "values": {"4Q26": "0.07", "1Q27": None}}},
                    "f": {"base": {"from": "formula", "formula": "{drv:x}*2"}}, "g": {"base": {"from": "growth", "rate": "x"}},
                    "h": {"base": {"from": "prior_year", "add": "0.005"}}, "i": {"base": {"from": "hold"}, "cases": {"offsets": [1]}},
                    "j": {"base": {"from": "hold"}, "cases": {"offsets": {"Bear": "x"}}}, "k": {"base": {"from": "hold"}, "cases": {"step": "abc"}},
                    "l": {"base": {"from": "hold"}, "cases": {"scale": {"Bear": "0.95", "Bull": None}, "step": "0.01"}},
                    "m": {"base": {"from": "consensus", "then": {"from": "flat", "value": "abc"}}}},
    "variance_tab": {"extra_rows": ["x", {"name": "A", "street": [1]}, {"name": "B", "street": {"4Q26": "1.2", "FY2027": None}},
                                    {"name": "C", "street": {"4Q26": "high"}}],
                     "street_series": {"ebitda": {"label": "Adjusted EBITDA"}, "revenue": {"label": "Revenue"}, "eps": "EPS", "gp": {"section": "IS"}}}}


def test_a_figure_in_quotes_is_made_a_number_and_words_are_reported():
    before = repr(FIGURES)
    dec, wrong = decisions_in_shape(FIGURES)
    assert repr(FIGURES) == before                                              # what was read is not touched
    assert dec["multiples"] == {"Base": {"YE2027": 24.0}, "Bull": {"YE2027": 30.0}}, dec["multiples"]
    assert dec["values"] == {"product_g": {"Base": {"3Q26": 0.05, "4Q26": "={drv:service_g:Base}"}}, "service_g": {}}, dec["values"]
    assert dec["driver_links"] == {"product_g": {"3Q26": "='Tab'!F3", "*": 5}}, dec["driver_links"]
    assert dec["dcf"] == {"exit_multiples": {"Base": 22.0}, "tax_rate": 0.21, "debt_lines": ["st_debt"]}, dec["dcf"]
    assert dec["data_fixes"] == {"Revenue": {"3Q26": 912.0, "_from": "the 10-Q"}} and dec["kpi_history"] == {"Units": {"1Q25": 410}}
    said = " | ".join(wrong)
    for words in ("multiples.Base.YE2028 (a number is expected: 24 for 24x)", "values.product_g.Base.1Q27 (a number, or a formula",
                  "values.product_g.Base.2Q27 (a number", "values.product_g.3Q26 (under the driver comes the case", "values.service_g.Bear (under the driver",
                  "driver_links.product_g.4Q26 (a formula starting with = is expected)", "dcf.exit_multiples.Bull (a number is expected: 22 for 22x)",
                  "dcf.beta (a number is expected)", "dcf.cash_lines (a list of balance sheet line ids", "data_fixes.Revenue.4Q26 (a number is expected)",
                  "data_fixes.Capex (an object of period: figure", "kpi_history.Units.2Q25 (a number is expected)"):
        assert words in said, (words, said)
    assert len(wrong) == 12, wrong


def test_the_entries_of_lists_and_the_fields_of_fill_rules_are_checked():
    dec, wrong = decisions_in_shape(ENTRIES)
    assert dec["extra_drivers"] == [{"id": "kept", "type": "yoy_pct"}] and dec["revenue_tree_add"] == [{"id": "n1"}]
    assert "revenue_tree" not in dec and "tearsheet_blocks" not in dec and "mapping" not in dec and dec["cost_tree"] == [{"id": "c"}]
    assert dec["side_builds_specs"] == ["x"]                                    # a side build is checked when it is built
    fills = dec["driver_fill"]
    assert set(fills) == {"a", "e", "h", "l"}, sorted(fills)                     # a rule with a field that is not read is left out whole
    assert fills["a"]["base"]["value"] == 0.1 and fills["e"]["base"]["values"] == {"4Q26": 0.07} and fills["h"]["base"]["add"] == 0.005
    assert fills["l"]["cases"] == {"scale": {"Bear": 0.95}, "step": 0.01}
    assert dec["variance_tab"]["extra_rows"] == [{"name": "B", "street": {"4Q26": 1.2}}]
    assert dec["variance_tab"]["street_series"] == {"ebitda": {"label": "Adjusted EBITDA"}}
    said = " | ".join(wrong)
    for words in ("extra_drivers, entry 1 (an object with \"id\"", "extra_drivers, entry 2", "extra_drivers, entry 3", "revenue_tree, entry 2 (an object with \"id\"",
                  "tearsheet_blocks, entry 1 (an object with \"label\"", "revenue_tree_add, entry 2", "mapping (a list of lines",
                  "driver_fill.b (flat takes \"value\", a number)", "driver_fill.c (flat takes \"value\"", "driver_fill.d (values takes \"values\"",
                  "driver_fill.f (formula takes \"formula\", starting with =)", "driver_fill.g (\"rate\" is a number)",
                  "driver_fill.i (cases.offsets is an object of case: number)", "driver_fill.j (cases.offsets.Bear is not a number)",
                  "driver_fill.k (cases.step is a number)", "driver_fill.m (flat takes \"value\"",
                  "variance_tab.extra_rows, entry 1 (an object is expected)", "variance_tab.extra_rows, entry 2 (\"street\" is an object",
                  "variance_tab.extra_rows, entry 4 (the \"street\" figure for 4Q26 is not a number)",
                  "variance_tab.street_series.revenue (the rows are rev, gp, ebitda, ebit, eps)", "variance_tab.street_series.eps (an object with \"label\"",
                  "variance_tab.street_series.gp (an object with \"label\""):
        assert words in said, (words, said)


def test_no_shape_ends_in_a_python_error():
    data = C.company()
    for given in (FIGURES, ENTRIES):
        res = C.resolve(C.answers(data), data, given)
        assert "dec:shape" in C.blocking(res), C.blocking(res)
    res = C.resolve(C.answers(data), data, ENTRIES)
    assert "side:spec" in C.blocking(res)                                       # the side build that is not a spec is named by the build itself
    # a line given without a label is shown under its id
    res = C.resolve(C.answers(data), data, {"revenue_tree_add": [{"id": "units_sold", "parent": "", "kind": "kpi", "format": "amount"}]})
    assert next(r for r in res["inputs"]["revenue_tree"] if r["id"] == "units_sold")["label"] == "units_sold"


def test_names_that_match_nothing_stop_the_build():
    data = C.company()
    ans = C.answers(data, cases="3")
    res = C.resolve(ans, data, {
        "values": {"product_g": {"base": {"4Q26": 0.07}, "Upside": {"4Q26": 0.09}}, "no_such_driver": {"Base": {"4Q26": 1}}},
        "driver_fill": {"ghost": {"base": {"from": "hold"}}, "service_g": {"base": {"from": "hold"}, "cases": {"offsets": {"bear": -0.01, "Blowout": 0.02}}}},
        "driver_links": {"phantom": {"4Q26": "=1"}}, "dcf": {"exit_multiples": {"base": 20, "Upside": 30}}})
    item = C.items(res)["dec:names"]
    assert item["status"] == "open" and item["blocking"] is True
    for words in ("values, product_g: no case is called Upside", "values: no driver is called no_such_driver", "driver_fill: no driver is called ghost",
                  "driver_fill, service_g: no case is called Blowout", "driver_links: no driver is called phantom", "dcf.exit_multiples: no case is called Upside"):
        assert words in item["text"], (words, item["text"])
    inputs = res["inputs"]
    assert inputs["driver_grid"]["product_g"]["Base"]["4Q26"] == 0.07            # "base" is Base
    assert inputs["driver_fill"]["service_g"]["cases"]["offsets"] == {"Bear": -0.01} and inputs["dcf"]["exit_multiples"]["Base"] == 20
    assert "no_such_driver" not in inputs["driver_grid"] and "phantom" not in inputs["driver_grid"]


def test_a_driver_with_one_line_takes_base_or_active():
    data = C.company()
    ans = C.answers(data)
    res = C.resolve(ans, data, {"values": {"tax_rate": {"Base": {"4Q26": 0.2}}, "product_g": {"Active": {"4Q26": 0.07}}}})
    assert "dec:names" not in C.items(res), C.items(res).get("dec:names")
    grid = res["inputs"]["driver_grid"]
    assert grid["tax_rate"] == {"Active": {"4Q26": 0.2}} and grid["product_g"]["Base"]["4Q26"] == 0.07, (grid["tax_rate"], grid["product_g"])
    res = C.resolve(ans, data, {"values": {"tax_rate": {"Bull": {"4Q26": 0.2}}}})
    assert "values, tax_rate: the driver has one line (Active), so it has no Bull row" in C.items(res)["dec:names"]["text"]


def test_a_driver_the_decisions_add_takes_its_fill_rule_and_its_own_id():
    data = C.company()
    dec = {"revenue_tree_add": [{"id": "take_rate", "label": "Take rate", "parent": "", "kind": "kpi", "format": "pct"}],
           "extra_drivers": [{"id": "take_rate_d", "label": "Take rate", "section": "Revenue", "target": "take_rate", "type": "pct_level",
                              "cased": "N", "format": "%"}],
           "driver_fill": {"take_rate_d": {"base": {"from": "flat", "value": 0.12}}}}
    spec, _ = C.spec_of(C.answers(data), data, dec)
    row = next(d for d in spec["drivers"] if d["id"] == "take_rate_d")["values"]["Active"]
    assert row["4Q26"] == 0.12 and row["FY2029"] == 0.12, row
    res = C.resolve(C.answers(data), data, {"extra_drivers": [{"id": "product_g", "label": "Mine", "section": "Revenue", "target": "product", "type": "yoy_pct"}]})
    assert "extra_drivers: product_g is already the id of another driver" in C.items(res)["dec:names"]["text"]


def test_a_cut_off_that_is_not_after_the_last_reported_quarter_comes_back():
    data = C.company()
    res = C.resolve(C.answers(data), data, {"driver_fill": {"product_g": {"base": {"from": "consensus", "through": "FY2020", "then": {"from": "hold"}}},
                                                           "service_g": {"base": {"from": "consensus", "through": "FY2026", "then": {"from": "hold"}}}}})
    item = C.items(res)["dec:periods"]
    assert item["status"] == "open" and not item.get("blocking")
    assert "driver_fill, product_g: through FY2020 is not after the last reported quarter" in item["text"] and "service_g" not in item["text"], item["text"]
    # the same words typed beside the grid are handed back, not read
    st = C.state(data)
    first = st["drivers"][0]["id"]
    st["drivers"][0]["instr"] = "consensus through 2020, then flat"
    assert C.items(C.resolve(C.answers_of(st), data))[f"fill:{first}"]["status"] == "open"
    st["drivers"][0]["instr"] = "consensus through 2027, then flat"
    assert C.items(C.resolve(C.answers_of(st), data))[f"fill:{first}"]["status"] == "auto"


def test_a_key_that_is_not_a_period_under_values_or_links_is_reported():
    data = C.company()
    res = C.resolve(C.answers(data), data, {"values": {"product_g": {"Base": {"soon": 0.07, "4Q26E": 0.06}}}, "driver_links": {"service_g": {"later": "=1"}}})
    item = C.items(res)["dec:periods"]
    assert "values, product_g, Base: soon" in item["text"] and "driver_links, service_g: later" in item["text"], item["text"]
    assert res["inputs"]["driver_grid"]["product_g"]["Base"]["4Q26"] == 0.06     # the page's spelling of a period is read


def test_a_street_line_named_by_its_label_alone_is_that_line_or_nothing():
    data = C.company()
    spec, _ = C.spec_of(C.answers(data), data, {"variance_tab": {"street_series": {"ebitda": {"label": "No such line"}}}})
    row = next(r for r in spec["variance"]["rows"] if r["key"] == "ebitda")
    assert not row.get("street") and "street_from" not in row, row
    assert any("the consensus line named for it, 'No such line', was not found, so the Street column is empty" in w for w in spec["variance"]["warnings"])


def test_an_annual_only_year_the_model_has_by_quarter_is_left_out_and_said():
    data = C.company()
    spec, _ = C.spec_of(C.answers(data, annualYears="2028, 2030"), data)
    points = " | ".join(spec.get("points") or [])
    assert "FY2028 was given as annual-only, but the model's quarters run through 4Q28, so it stays by quarter" in points, points
    spec, _ = C.spec_of(C.answers(data, through="2Q27", annualYears="2027, 2028"), data)       # the last year is carried whole, whatever quarter was typed
    assert "FY2027 was given as annual-only, but the model's quarters run through 4Q27, so it stays by quarter" in " | ".join(spec.get("points") or [])
    assert "FY2029 was added to the years given" in points, points
    spec, _ = C.spec_of(C.answers(data, annualYears="2027, 2028"), data)
    assert "FY2027 and FY2028 were given as annual-only" in " | ".join(spec.get("points") or []), spec.get("points")


def test_hold_on_net_adds_takes_the_four_quarters_of_the_year_before():
    data = C.company()
    spec, _ = C.spec_of(C.answers(data), data, {"drivers": {"d1": {"type": "net_adds", "target": "product", "format": "amount"}},
                                                "driver_fill": {"d1": {"base": {"from": "hold"}}}})
    drv = next(d for d in spec["drivers"] if d["id"] == "product_g")
    row = drv["values"]["Base"]
    quarters = [row[p] for p in QUARTERS_28]
    assert all(isinstance(v, float) for v in quarters) and len(set(quarters)) == 1, quarters
    assert abs(row["FY2029"] - sum(quarters)) < 1e-9 and row["FY2030"] == row["FY2029"], (row["FY2029"], sum(quarters), row["FY2030"])
    said = {(e["case"], pid): e["detail"] for e in spec["fill_log"] if e["driver"] == "product_g" for pid in e["periods"]}
    assert said[("Base", "FY2029")] == "held at the prior year's level", said[("Base", "FY2029")]


def test_a_weight_in_quotes_is_the_number_and_one_that_is_no_number_is_reported():
    data = C.company()
    ans = C.answers(data)
    res = C.resolve(ans, data, {"weights": {"Disaster": "0.1", "Bear": "0.2", "Base": "0.4", "Bull": "0.2", "Blowout": "0.1"}})
    assert not C.blocking(res), C.items(res)
    assert res["inputs"]["tearsheet"]["weights"] == {"Disaster": 0.1, "Bear": 0.2, "Base": 0.4, "Bull": 0.2, "Blowout": 0.1}
    res = C.resolve(ans, data, {"weights": {"Base": 0.6, "Bull": float("nan")}})
    assert C.blocking(res) == ["dec:shape"] and "weights.Bull (a number is expected" in C.items(res)["dec:shape"]["text"]


def test_a_driver_of_the_page_is_named_by_its_page_id_its_name_or_its_model_id():
    data = C.company()
    ans = C.answers(data)
    how = {"type": "qoq_pct", "target": "product", "format": "%"}
    one = lambda res, page="d1": next(x for x in res["drivers"] if x.get("page") == page)
    by_page = C.resolve(ans, data, {"drivers": {"d1": how}})
    assert one(by_page)["read_as"].startswith("Product = the prior quarter"), one(by_page)
    by_id = C.resolve(ans, data, {"drivers": {"product_g": how}})
    assert not C.blocking(by_id) and one(by_id) == one(by_page)
    assert one(C.resolve(ans, data, {"drivers": {one(by_page)["name"]: how}})) == one(by_page)
    assert one(C.resolve(ans, data, {"drivers": {"rd_pct": "drop"}}), "d5")["status"] == "dropped"
    # a name that is no driver of the page is said, and so are two names for one driver
    res = C.resolve(ans, data, {"drivers": {"prodct_g": "drop"}})
    assert C.blocking(res) == ["dec:names"] and "drivers: no driver on the page is called prodct_g" in C.items(res)["dec:names"]["text"]
    assert all(x["status"] != "dropped" for x in res["drivers"])
    res = C.resolve(ans, data, {"drivers": {"d1": how, "product_g": "drop"}})
    assert C.blocking(res) == ["dec:names"] and "product_g and d1 are the same driver" in C.items(res)["dec:names"]["text"]
    assert one(res)["status"] == "ok" and one(res) == one(by_page)
    res = C.resolve(ans, data, {"drivers": {"tax_rate": "drop"}})               # a statement driver is not a driver of the page
    assert C.blocking(res) == ["dec:names"] and "drivers: no driver on the page is called tax_rate" in C.items(res)["dec:names"]["text"]


def test_an_id_or_a_label_that_is_not_a_name_is_reported():
    data = C.company()
    ans = C.answers(data)
    for dec, words in (({"extra_drivers": [{"id": ["a"], "type": "yoy_pct"}]}, 'extra_drivers, entry 1 (an object with "id"'),
                       ({"extra_drivers": [{"id": {}, "type": "yoy_pct"}]}, "extra_drivers, entry 1"),
                       ({"revenue_tree_add": [{"id": ["a"]}]}, "revenue_tree_add, entry 1"),
                       ({"cost_tree_add": [{"id": {"a": 1}}]}, "cost_tree_add, entry 1"),
                       ({"revenue_tree": [{"id": ["a"]}]}, "revenue_tree, entry 1"),
                       ({"tearsheet_blocks": [{"label": ["a"], "basis": "YE"}]}, 'tearsheet_blocks, entry 1 (an object with "label"'),
                       ({"mapping": [{"id": ["a"]}]}, "mapping (a list of lines")):
        res = C.resolve(ans, data, dec)                                          # none of these ends in a Python error
        assert C.blocking(res) == ["dec:shape"] and words in C.items(res)["dec:shape"]["text"], (dec, C.items(res).get("dec:shape"))
    dec, wrong = decisions_in_shape({"revenue_tree_add": [{"id": 7, "label": "Seven"}]})
    assert not wrong and dec["revenue_tree_add"][0]["id"] == "7"                # a whole number is the name it spells
    # the other names and words of an entry: a list or an object in their place is reported, and neither resolve nor spec ends in a Python error
    for dec, words in (({"revenue_tree_add": [{"id": "n", "label": ["x"]}]}, 'revenue_tree_add, entry 1 ("label" is a name or words'),
                       ({"revenue_tree_add": [{"id": "n", "label": 1.5}]}, 'revenue_tree_add, entry 1 ("label"'),
                       ({"revenue_tree_add": [{"id": "n", "label": True}]}, 'revenue_tree_add, entry 1 ("label"'),
                       ({"extra_drivers": [{"id": "n", "label": "N", "section": "Revenue", "target": ["x"], "type": "yoy_pct"}]}, 'extra_drivers, entry 1 ("target"'),
                       ({"revenue_tree": [{"id": "product", "parent": ["x"]}]}, 'revenue_tree, entry 1 ("parent"'),
                       ({"cost_tree_add": [{"id": "n", "section": {"a": 1}}]}, 'cost_tree_add, entry 1 ("section"'),
                       ({"tearsheet_blocks": [{"label": "YE2027", "metric_period": ["FY2028"]}]}, 'tearsheet_blocks, entry 1 ("metric_period"'),
                       ({"drivers": {"d1": {"type": ["qoq_pct"], "target": "product"}}}, 'drivers.d1 ("type" is a name or words'),
                       ({"mapping": {"interest_income": {"data_label": ["Interest Income"]}}}, "mapping (a list of lines")):
        res = C.resolve(ans, data, dec)
        assert C.blocking(res) == ["dec:shape"] and words in C.items(res)["dec:shape"]["text"], (dec, C.items(res).get("dec:shape"))
    dec, wrong = decisions_in_shape({"tearsheet_blocks": [{"label": 2027, "metric_period": 2028}], "revenue_tree_add": [{"id": "n", "label": 2027}]})
    assert not wrong and dec["tearsheet_blocks"] == [{"label": "2027", "metric_period": "2028"}] and dec["revenue_tree_add"][0]["label"] == "2027"


def test_the_keys_of_a_fill_rule_are_read_whatever_their_capitals_and_growth_takes_its_rate():
    data = C.company()
    ans = C.answers(data)
    rule = {"base": {"from": "flat", "value": 0.3}, "cases": {"offsets": {"Bear": -0.02, "Bull": 0.02}}, "better": "higher"}
    plain, _ = C.spec_of(ans, data, {"driver_fill": {"product_g": rule}})
    capitals, _ = C.spec_of(ans, data, {"driver_fill": {"product_g": {"Base": rule["base"], "Cases": rule["cases"], "Better": rule["better"]}}})
    drv = lambda spec: next(x for x in spec["drivers"] if x["id"] == "product_g")
    assert drv(plain)["values"]["Base"]["4Q26"] == 0.3 and drv(capitals) == drv(plain)
    res = C.resolve(ans, data, {"driver_fill": {"product_g": {"base": {"from": "growth"}}}})
    assert C.blocking(res) == ["dec:shape"] and 'growth takes "rate"' in C.items(res)["dec:shape"]["text"]
    res = C.resolve(ans, data, {"driver_fill": {"product_g": {"base": {"from": "flat", "value": 0.3}, "Base": {"from": "flat", "value": 0.9}}}})
    assert C.blocking(res) == ["dec:shape"] and '"Base" and "base" are both given' in C.items(res)["dec:shape"]["text"]
    assert not C.blocking(C.resolve(ans, data, {"driver_fill": {"product_g": {"base": {"from": "growth", "rate": "0.05"}}}}))


def test_a_driver_the_decisions_add_is_reported_cased_when_its_rows_are():
    data = C.company()
    ans = C.answers(data)
    added = {"id": "tr", "label": "Take rate", "section": "Revenue", "target": "product", "type": "pct_level", "format": "%"}
    for cased in (True, "true", 1, "x", "Y", "N", False, "no"):
        dec = {"extra_drivers": [dict(added, cased=cased)]}
        said = next(x for x in C.resolve(ans, data, dec)["drivers"] if x.get("id") == "tr")["casing"]
        spec, _ = C.spec_of(ans, data, dec)
        built = next(x for x in spec["drivers"] if x["id"] == "tr")["cased"]
        assert (said == "cased") == bool(built), (cased, said, built)


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok", name)
    print("all passed")
