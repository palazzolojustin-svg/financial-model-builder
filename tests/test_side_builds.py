"""Side-build period tables: where their cells sit, what each cell takes, loops caught before the
build, and the links a driver takes from a table row.

Run: python tests/test_side_builds.py   (or pytest)
"""
import copy
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from fmb.periods import PeriodAxis  # noqa: E402
from fmb.sheets import side_builds as SB  # noqa: E402
from fmb.spec_builder import expand_side_links  # noqa: E402


def axis() -> PeriodAxis:
    # history from 1Q25, 2Q26 the last reported quarter, quarters to 4Q28, then two annual-only years
    return PeriodAxis.build("1Q25", "2Q26", "4Q28", [2029, 2030])


TABLE = {"anchor": "B4", "from": "1Q26", "lines": {
    "samples": {"label": "Samples (k)", "values": {"1Q26": 780, "2Q26": 800}, "dsl": "=[samples@pq]*1.025", "fy": "sum"},
    "price": {"label": "Revenue per sample", "dsl": "=[rev]/[samples]*1000",
              "values": {pid: 600 for pid in ("3Q26", "4Q26", "1Q27", "2Q27", "3Q27", "4Q27", "1Q28", "2Q28", "3Q28", "4Q28", "FY2029", "FY2030")}},
    "rev": {"label": "Revenue", "values": {"1Q26": "={Revenue Build!clin}", "2Q26": "={Revenue Build!clin}"},
            "dsl": "=[samples]*[price]/1000", "fy": "sum"},
    "growth": {"label": "% y/y", "dsl": "=[rev]/[rev@py]-1"}}}
SPEC = {"name": "Clinical Build", "period_tables": [TABLE]}


def test_where_a_table_sits():
    ax = axis()
    sub, col0, row, rows = SB.table_layout(ax, TABLE)
    assert (col0, row) == (2, 4)                                   # the labels in column B, the period header in row 4
    assert rows == {"samples": 5, "price": 6, "rev": 7, "growth": 8}
    assert [p.pid for p in sub.periods][:6] == ["1Q26", "2Q26", "3Q26", "4Q26", "FY2026", "1Q27"]
    assert sub.by_id["1Q26"].letter == "C" and sub.by_id["FY2026"].letter == "G" and sub.by_id["1Q27"].letter == "H"


def test_what_each_cell_takes():
    ax = axis()
    sub, _, _, rows = SB.table_layout(ax, TABLE)
    plan = SB.cell_plan(ax, TABLE, sub, rows)
    assert plan[("samples", "1Q26")] == 780                         # the line's own figure
    assert plan[("samples", "3Q26")] == "=D5*1.025"                 # its formula, [samples@pq] the column before
    assert plan[("samples", "FY2026")] == "=SUM(C5:F5)"             # the year rule over the year's quarters
    assert plan[("samples", "1Q27")] == "=F5*1.025"                 # the quarter before 1Q27 is 4Q26, not the year column
    assert plan[("rev", "1Q26")] == "={Revenue Build!clin}"         # a model token is left for the build to resolve
    assert plan[("rev", "3Q26")] == "=E5*E6/1000"
    assert plan[("price", "FY2026")] == "=G7/G5*1000"               # no year rule: the line's formula in the year column
    assert plan[("growth", "1Q26")] is None                         # a year earlier is not in the table: the cell stays empty
    assert plan[("growth", "1Q27")] == "=H7/C7-1"
    assert plan[("samples", "FY2029")] == "=Q5*1.025"               # an annual-only year: the period before it is FY2028 (column Q)
    cells = SB.table_cells(ax, SPEC)
    assert cells["growth"]["1Q27"] == "H8" and "1Q26" not in cells["growth"]
    assert cells["samples"]["1Q26"] == "C5"


def test_a_table_that_works_has_no_problems():
    assert SB.table_problems(axis(), SPEC) == []
    assert SB.table_problems(axis(), {"name": "Notes only", "cells": [{"cell": "B2", "value": "text"}]}) == []


def test_lines_that_are_formulas_of_each_other_are_named():
    spec = copy.deepcopy(SPEC)
    vals = spec["period_tables"][0]["lines"]["price"]["values"]
    del vals["FY2029"], vals["FY2030"]         # price = rev / samples and rev = samples x price, with nothing typed for those years
    found = SB.table_problems(axis(), spec)
    assert len(found) == 1, found
    msg = found[0]
    assert "Clinical Build" in msg and "B4" in msg and '"price"' in msg and '"rev"' in msg
    assert "FY2029, FY2030" in msg and "FY2028" not in msg and "each other" in msg


def test_a_line_that_is_a_formula_of_itself_is_named():
    spec = {"name": "Loop", "period_tables": [{"anchor": "B2", "from": "1Q26", "lines": {"a": {"dsl": "=[a]*2"}}}]}
    found = SB.table_problems(axis(), spec)
    assert len(found) == 1 and '"a" is a formula of itself' in found[0], found
    ok = {"name": "Chain", "period_tables": [{"anchor": "B2", "from": "1Q26", "lines": {"a": {"values": {"1Q26": 1}, "dsl": "=[a@pq]*2"}}}]}
    assert SB.table_problems(axis(), ok) == []                     # the column before is not the cell itself


def test_a_formula_naming_a_missing_line_and_a_table_without_lines():
    spec = {"name": "Typo", "period_tables": [{"anchor": "B2", "from": "1Q26", "lines": {"a": {"dsl": "=[b]*2"}}}]}
    found = SB.table_problems(axis(), spec)
    assert len(found) == 1 and "no line 'b'" in found[0], found
    found = SB.table_problems(axis(), {"name": "Empty", "period_tables": [{"anchor": "B2"}]})
    assert len(found) == 1 and "lines" in found[0], found


def test_loops_are_found_in_a_plain_graph():
    reads = {("a", "1"): {("b", "1")}, ("b", "1"): {("c", "1")}, ("c", "1"): {("a", "1")},      # a -> b -> c -> a
             ("d", "1"): {("a", "1")},                                                             # reads the loop, is not in it
             ("e", "1"): {("e", "1")},                                                             # reads itself
             ("f", "1"): {("g", "1")}, ("g", "1"): set()}
    groups = sorted(sorted(g) for g in SB._loops(reads))
    assert groups == [[("a", "1"), ("b", "1"), ("c", "1")], [("e", "1")]], groups


def test_a_driver_links_to_a_table_row():
    drivers = [{"id": "clin", "label": "Clinical growth", "values": {"Base": {
        "1Q27": "={side:Clinical Build!growth}", "2Q27": "={side:clinical build!growth}/1", "1Q26": "={side:Clinical Build!growth}",
        "3Q27": 0.1}}}]
    dropped = expand_side_links(drivers, [SPEC], axis())
    base = drivers[0]["values"]["Base"]
    assert base["1Q27"] == "='Clinical Build'!H8"
    assert base["2Q27"] == "='Clinical Build'!I8/1"                 # the tab is found whatever its case
    assert base["3Q27"] == 0.1                                      # a typed figure is left alone
    assert "1Q26" not in base                                       # the table has no cell there: the link goes, the cell is filled like a blank
    assert dropped == ["Clinical growth, Base, 1Q26"], dropped


def test_a_link_to_a_tab_or_a_row_that_is_not_there_stops_the_build():
    for link, said in (("={side:Other Tab!growth}", "names a tab that is not a side build (side builds: Clinical Build)"),
                       ("={side:Clinical Build!grwth}", "names a row the period tables of that tab do not have (rows: growth, price, rev, samples)")):
        drivers = [{"id": "clin", "label": "Clinical growth", "values": {"Base": {"1Q27": link}}}]
        try:
            expand_side_links(drivers, [SPEC], axis())
        except ValueError as e:
            assert str(e).startswith("driver_links: driver \"Clinical growth\": ") and said in str(e), e
        else:
            raise AssertionError("a link that finds nothing must not pass")


def test_tab_names_excel_will_not_take():
    bad = SB.name_problems([{"name": "Tearsheet"}, {"name": "A/B"}, {"name": "x" * 32}, {"name": "Dup"}, {"name": "dup"},
                            {"name": " lead"}, {}, "words", {"name": "Clinical Build"}])
    assert len(bad) == 7, bad
    assert "one of the model's own tabs" in bad[0] and "cannot hold any of" in bad[1] and "31 at most" in bad[2]
    assert "two side builds have this name" in bad[3] and "start or end with a space" in bad[4]
    assert "needs a \"name\"" in bad[5] and "must be a spec" in bad[6]
    assert SB.name_problems([SPEC, {"name": "Mgmt's Build"}]) == []


def test_a_table_written_wrongly_is_named():
    def said(change):
        spec = copy.deepcopy(SPEC)
        change(spec["period_tables"][0])
        return SB.table_problems(axis(), spec)

    assert "\"from\" is '1Q2S', which is not a period of the model" in said(lambda t: t.update({"from": "1Q2S"}))[0]
    assert "has \"fy\": 'mean'; it takes \"sum\", \"avg\" or \"last\"" in said(lambda t: t["lines"]["rev"].update(fy="mean"))[0]
    assert "must start with =" in said(lambda t: t["lines"]["growth"].update(dsl="[rev]/[rev@py]-1"))[0]
    assert "holds [unit price], which is not a line of the table" in said(lambda t: t["lines"]["growth"].update(dsl="=[rev]/[unit price]"))[0]
    assert "must be letters, digits and _" in said(lambda t: t["lines"].update({"unit price": {"label": "x", "dsl": "=1"}}))[0]
    assert said(lambda t: t["lines"]["rev"].update(fy="Average")) == [] and said(lambda t: t["lines"]["rev"].update(fy="LAST")) == []


def test_a_tab_name_with_an_apostrophe():
    spec = {"name": "Mgmt's Build", "period_tables": [dict(TABLE)]}
    drivers = [{"id": "x", "values": {"Base": {"1Q27": "={side:Mgmt's Build!growth}"}}}]
    assert expand_side_links(drivers, [spec], axis()) == []
    assert drivers[0]["values"]["Base"]["1Q27"] == "='Mgmt''s Build'!H8"


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok", name)
    print("all passed")
