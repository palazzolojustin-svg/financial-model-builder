"""A revenue line split into its parts: a driver left on the line that now adds up its parts stops the build, and so
does a part that is a share of that line; the build notes say where the parts (or the revenue lines together) do not
come to what was reported, and they name a driver no line reads. A dry build that fails for a reason of its own is a
blocking item, and so are a formula that reads a driver the model does not have and a revenue line whose parent is
no line of the tree.

Run: python tests/test_revenue_parts.py   (or pytest)
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import small_company as C  # noqa: E402

SEG = "Segment Revenue"
PARTS = [{"id": "product", "kind": "sum"},
         {"id": "product_a", "label": "Product A", "parent": "product", "kind": "growth", "data_label": "Product A", "data_section": SEG},
         {"id": "product_b", "label": "Product B", "parent": "product", "kind": "growth", "data_label": "Product B", "data_section": SEG}]
GUIDE = {"name": "Revenue (buyside)", "line": "total_rev", "street": {"FY2027": 2700.0}}


def split(a: float, b: float) -> dict:
    """The company with Product also reported in two parts, which come to a and b of it."""
    def change(lines):
        whole = lines[(SEG, "Product")]
        lines[(SEG, "Product A")] = {p: round(a * v, 4) for p, v in whole.items()}
        lines[(SEG, "Product B")] = {p: round(b * v, 4) for p, v in whole.items()}
    return C.company(change)


def said(spec: dict, words: str) -> list:
    return [p for p in spec.get("points") or [] if words in p]


REPORTED = ["1Q24", "2Q24", "3Q24", "4Q24", "1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26"]      # the company's reported quarters
SHORT = "a part is missing from the build, or the parts are on another basis than the line"


def part_b_from(first: str, a: float = 0.6, b: float = 0.4) -> dict:
    """The company with Product B reported only from the quarter `first` on."""
    def change(lines):
        whole = lines[(SEG, "Product")]
        lines[(SEG, "Product A")] = {p: round(a * v, 4) for p, v in whole.items()}
        lines[(SEG, "Product B")] = {p: round(b * v, 4) for p, v in whole.items() if p not in REPORTED or REPORTED.index(p) >= REPORTED.index(first)}
    return C.company(change)


def test_a_driver_left_on_a_line_that_adds_up_its_parts_stops_the_build():
    data = split(0.6, 0.4)
    ans = C.answers(data)
    # the page still carries the driver proposed for Product, which is now the sum of its parts
    res = C.resolve(ans, data, {"revenue_tree_add": PARTS})
    assert C.blocking(res) == ["drv:d1"], C.blocking(res)
    item = C.items(res)["drv:d1"]
    assert item["about"] == "Product adds up its parts (Product A, Product B), so no line would read this driver", item
    assert 'drivers["d1"] = {"type", "target", "format"}' in item["needs"] and 'drivers["d1"] = {"drop": true}' in item["needs"], item
    assert next(d for d in res["drivers"] if d["page"] == "d1")["status"] == "open"
    # it is the same however the driver came to the line: decided for it, or added in the decisions
    res = C.resolve(ans, data, {"revenue_tree_add": PARTS, "drivers": {"d1": {"type": "yoy_pct", "target": "product", "format": "%"}},
                                "settled": {"drv:d1": "left as it is"}})
    assert C.blocking(res) == ["drv:d1"], C.blocking(res)
    push = {"id": "product_push", "label": "Product push", "section": "Revenue", "target": "product", "type": "yoy_pct", "cased": "N", "format": "%"}
    res = C.resolve(ans, data, {"revenue_tree_add": PARTS, "drivers": {"d1": {"drop": True}}, "extra_drivers": [push]})
    assert C.blocking(res) == ["drv:product_push"] and "Product adds up its parts" in C.items(res)["drv:product_push"]["about"], C.items(res)
    # a part that names its parent in capitals or with spaces round it is a part all the same, as it is for the build
    for spelt in ("Product", " product "):
        loose = [PARTS[0]] + [dict(p, parent=spelt) for p in PARTS[1:]]
        assert C.blocking(C.resolve(ans, data, {"revenue_tree_add": loose})) == ["drv:d1"], spelt
    # a memo line under a line is not a part of it: the line is still driven
    memo = [{"id": "product_units", "label": "Product units", "parent": "product", "kind": "kpi", "format": "count"}]
    assert not C.blocking(C.resolve(ans, data, {"revenue_tree_add": memo}))
    # dropped, or aimed at a part, the model builds; parts that come to the line leave nothing to say in the notes
    aimed = {"type": "yoy_pct", "target": "product_a", "format": "%"}
    for ways in ({"d1": {"drop": True}}, {"d1": aimed, "d3": {"drop": True}}):       # d3 is the driver the page proposed for Product A
        spec, _ = C.spec_of(ans, data, {"revenue_tree_add": PARTS, "drivers": ways})
        assert not said(spec, "add up") and not said(spec, "reads the driver"), spec.get("points")
        product = next(b["line"] for b in spec["sheets"]["Revenue Build"]["blocks"] if "line" in b and b["line"]["id"] == "product")
        assert product["proj_dsl"] == "={product_a}+{product_b}" and product["hist"] == "product", product
    # two drivers aimed at one part: the line reads the first, and the notes name the other
    spec, _ = C.spec_of(ans, data, {"revenue_tree_add": PARTS, "drivers": {"d1": aimed}})
    assert said(spec, "reads the driver") == ["No line of the model reads the driver Product A Growth y/y: Product A is projected off the driver "
                                              "Product Growth y/y, so the driver's figures change nothing"], spec.get("points")


def test_the_notes_say_when_the_parts_do_not_come_to_the_line():
    split_up = {"revenue_tree_add": PARTS, "drivers": {"d1": {"drop": True}}}
    data = split(0.3, 0.2)                                  # the parts given come to half of Product
    ans = C.answers(data)
    spec, _ = C.spec_of(ans, data, split_up)
    points = said(spec, "add up")
    assert points == ["Product is projected as the sum of its parts (Product A and Product B), but the parts do not add up to it in 3Q25, 4Q25, "
                      "1Q26 and 2Q26: 239 against 478 reported in 2Q26, 50.0% apart. Its projection builds on these quarters, so it starts from "
                      "another level than its history: " + SHORT], points
    # the line's own figures taken away, it is the sum of its parts throughout: then it is total revenue that no longer comes to what was reported
    bare = [dict(PARTS[0], data_label="")] + PARTS[1:]
    spec, _ = C.spec_of(ans, data, {"revenue_tree_add": bare, "drivers": {"d1": {"drop": True}}})
    points = said(spec, "add up")
    assert points == ["The revenue lines do not add up to the total revenue reported in 3Q25, 4Q25, 1Q26 and 2Q26: 369 against 609 reported in "
                      "2Q26, 39.3% apart. A revenue line is missing from the build, or the lines are on another basis than the reported total"], points
    # parts that come to more than the line are not called a missing part
    over = split(0.6, 0.5)
    spec, _ = C.spec_of(C.answers(over), over, split_up)
    points = said(spec, "add up")
    assert len(points) == 1 and "526 against 478 reported in 2Q26, 10.0% apart" in points[0], points
    assert points[0].endswith("the parts overlap or take in something the line does not, or they are on another basis than the line"), points
    # within one percent nothing is said
    close = split(0.6, 0.395)
    spec, _ = C.spec_of(C.answers(close), close, split_up)
    assert not said(spec, "add up"), spec.get("points")


def test_the_notes_look_at_the_quarters_a_projection_builds_on():
    split_up = {"revenue_tree_add": PARTS, "drivers": {"d1": {"drop": True}}}
    # a part reported only for the last four quarters ties in every quarter the projection builds on: nothing to say,
    # however far apart the older quarters are
    late = part_b_from("3Q25")
    spec, _ = C.spec_of(C.answers(late), late, split_up)
    assert not said(spec, "add up"), spec.get("points")
    # reported for the last two only, growth year on year has nothing to build on in the two before them
    later = part_b_from("1Q26")
    spec, _ = C.spec_of(C.answers(later), later, split_up)
    assert said(spec, "add up") == ["Product is projected as the sum of its parts (Product A and Product B), but the parts do not add up to it in "
                                    "3Q25 and 4Q25: 276 against 459 reported in 4Q25, 40.0% apart. Its projection builds on these quarters, so it "
                                    "starts from another level than its history: " + SHORT], spec.get("points")

    # a part that goes missing in the latest quarter alone is said, at the line and at the total
    def newest(lines):
        whole = lines[(SEG, "Product")]
        lines[(SEG, "Product A")] = {p: round(0.6 * v, 4) for p, v in whole.items()}
        lines[(SEG, "Product B")] = {p: round(0.4 * v, 4) for p, v in whole.items() if p != "2Q26"}
    recent = C.company(newest)
    spec, _ = C.spec_of(C.answers(recent), recent, split_up)
    points = said(spec, "add up")
    assert len(points) == 1 and "do not add up to it in 2Q26: 287 against 478 reported in 2Q26, 40.0% apart" in points[0], points


def test_parts_that_differ_by_rounding_alone_are_not_said():
    from fmb.periods import PeriodAxis
    from fmb.spec_builder import Reported, addup_points
    axis = PeriodAxis.build("1Q25", "2Q26", "4Q27", [], {}, 12)
    line = lambda **k: {"line": dict(k)}                                         # noqa: E731

    def points(whole, a, b):
        blocks = [line(id="total_rev", dsl="={p}"), line(id="p", label="Niche", hist="p", proj_dsl="={a}+{b}"),
                  line(id="a", label="A", hist="a"), line(id="b", label="B", hist="b")]
        DATA = {"p": {"2Q26": whole}, "a": {"2Q26": a}, "b": {"2Q26": b}}
        return addup_points(blocks, Reported({"Revenue Build": blocks}, DATA, axis), axis, {})

    assert points(5.0, 2.4, 2.5) == []                      # printed to one decimal, 4.9 against 5.0 is what rounding alone can do
    assert points(30, 10, 19) == []                         # and so is 29 against 30 in whole numbers
    assert points(5.0, 2.4, 2.2) == ["Niche is projected as the sum of its parts (A and B), but the parts do not add up to it in 2Q26: 4.6 against 5 "
                                     "reported in 2Q26, 8.0% apart. Its projection builds on these quarters, so it starts from another level than "
                                     "its history: " + SHORT]
    assert len(points(30, 10, 17)) == 1                     # three apart in whole numbers is more than rounding


def test_the_notes_name_a_driver_no_line_reads():
    data = C.company()
    ans = C.answers(data)
    spec, _ = C.spec_of(ans, data)
    assert not said(spec, "reads the driver"), spec.get("points")
    # Service made a line that is carried flat (a sum with nothing under it) while its driver stays on the page
    spec, _ = C.spec_of(ans, data, {"revenue_tree_add": [{"id": "service", "kind": "sum"}]})
    assert said(spec, "reads the driver") == ["No line of the model reads the driver Service Growth y/y: Service is projected another way, "
                                              "so the driver's figures change nothing"], spec.get("points")
    assert any(d["id"] == "service_g" for d in spec["drivers"])        # its rows are still on Drivers & Casing
    # a driver a formula names is read, whatever line it was aimed at
    own = {"revenue_tree_add": [{"id": "service", "kind": "custom", "formula": "={service@py}*(1+{drv:service_g})"}]}
    spec, _ = C.spec_of(ans, data, own)
    assert not said(spec, "reads the driver"), spec.get("points")
    # so is a driver that the cells of a driver in use name, though the formula comes from a fill rule and not from a typed cell
    helper = {"id": "helper", "label": "Helper rate", "section": "Revenue", "target": "", "type": "single", "cased": "N", "format": "%"}
    spec, _ = C.spec_of(ans, data, {"extra_drivers": [helper], "driver_fill": {"d2": {"base": {"from": "formula", "formula": "={drv:helper}*0.5"}}}})
    assert not said(spec, "reads the driver"), spec.get("points")
    cells = next(d for d in spec["drivers"] if d["id"] == "service_g")["values"]["Base"]
    assert set(cells.values()) == {"={drv:helper}*0.5"}, cells
    # a driver named only in the cells of a driver nothing reads is not read either: both are named
    lonely = dict(helper, id="lonely", label="Lonely")
    spec, _ = C.spec_of(ans, data, {"extra_drivers": [helper, lonely], "values": {"lonely": {"Active": {"FY2027": "={drv:helper}*2"}}}})
    assert said(spec, "reads the driver") == ["No line of the model reads the driver Helper rate, so the driver's figures change nothing",
                                              "No line of the model reads the driver Lonely, so the driver's figures change nothing"], spec.get("points")


def test_a_statement_driver_typed_for_but_not_read_is_named():
    data = C.company()
    ans = C.answers(data)
    # the page offers depreciation and amortization, each and together; on this data the model projects them each on its own
    spec, _ = C.spec_of(ans, data)
    assert not said(spec, "reads the driver") and "da" not in [d["id"] for d in spec["drivers"]], spec.get("points")
    for row in ans["statement_drivers"]:
        if row["id"] == "da":
            row["values"] = {"Active": {"3Q26E": "30", "4Q26E": "31"}}
    spec, _ = C.spec_of(ans, data)
    assert said(spec, "reads the driver") == ["No line of the model reads the driver Depreciation & Amortization, so the figures typed for it "
                                              "change nothing: on this data the model projects depreciation and amortization separately, off the "
                                              "drivers Depreciation and Amortization of Intangibles"], spec.get("points")


def test_a_share_of_a_line_that_adds_up_its_parts_stops_the_build():
    data = split(0.6, 0.4)
    ans = C.answers(data)
    shared = [PARTS[0], PARTS[1], dict(PARTS[2], kind="share")]
    res = C.resolve(ans, data, {"revenue_tree_add": shared, "drivers": {"d1": {"drop": True}}})
    assert C.blocking(res) == ["dec:build"], C.blocking(res)
    assert C.items(res)["dec:build"]["text"] == (
        "revenue_tree: Product B is a share of Product, and Product adds up its lines, Product B among them, so the two would be formulas of "
        "each other. A share is taken of a line that is projected on its own (a parent of kind growth, direct, volume_price or custom); "
        "otherwise give Product B a kind of its own (growth or direct)"), C.items(res)["dec:build"]
    # a line at the top is a part of total revenue
    res = C.resolve(ans, data, {"revenue_tree_add": [{"id": "service", "kind": "share"}]})
    assert C.blocking(res) == ["dec:build"] and C.items(res)["dec:build"]["text"].startswith("revenue_tree: Service is a share of total revenue"), C.items(res)
    # under a line that is projected on its own, shares build
    driven = [{"id": "product", "kind": "growth"}, dict(PARTS[1], kind="share"), dict(PARTS[2], kind="share")]
    assert not C.blocking(C.resolve(ans, data, {"revenue_tree_add": driven}))


def test_a_dry_build_that_fails_for_its_own_reason_is_a_blocking_item():
    data = C.company()
    ans = C.answers(data)
    dec = {"variance_tab": {"extra_rows": [GUIDE]}, "setup": {"fx_rate": "not a number"}}
    res = C.resolve(ans, data, dec)
    assert C.blocking(res) == ["dec:build"], C.blocking(res)
    item = C.items(res)["dec:build"]
    assert item["text"].startswith("ValueError: ") and "not a number" in item["text"], item
    assert "It stays open until the model builds" in item["needs"], item
    assert "take the parts of the decisions out one at a time" in item["needs"], item      # the text here does not name the part
    assert C.blocking(C.resolve(ans, data, dict(dec, settled={"dec:build": "seen"}))) == ["dec:build"]
    # with another blocking item open it waits its turn: one cause at a time
    res = C.resolve(ans, data, dict(dec, weights={"Base": "most of it"}))
    assert C.blocking(res) == ["dec:shape"], C.blocking(res)
    assert not C.blocking(C.resolve(ans, data, {"variance_tab": {"extra_rows": [GUIDE]}}))
    # the build is tried whatever the decisions hold: no side build, link or extra row is needed for it
    res = C.resolve(ans, data, {"setup": {"fx_rate": "not a number"}})
    assert C.blocking(res) == ["dec:build"] and C.items(res)["dec:build"]["text"].startswith("ValueError: "), C.blocking(res)
    # what the build itself refuses comes in its own words, without the kind of error in front
    nameless = C.company(lambda lines: None)
    nameless["ticker"] = nameless["company_name"] = ""
    bare = C.answers(nameless)
    bare["setup"]["ticker"] = bare["setup"]["company"] = ""
    res = C.resolve(bare, nameless, {})
    assert C.blocking(res) == ["dec:build"], C.blocking(res)
    assert C.items(res)["dec:build"]["text"].startswith("setup: neither the inputs nor the data name the company"), C.items(res)["dec:build"]
    assert not C.blocking(C.resolve(bare, nameless, {"setup": {"ticker": "TEST", "company_name": "Test Company Inc"}}))


def test_a_driver_named_in_a_cell_of_a_driver_in_use_stays_on_the_sheet():
    import tempfile
    data = C.company()
    ans = C.answers(data)
    assert "da" not in [d["id"] for d in C.spec_of(ans, data)[0]["drivers"]]        # on this data no line reads it, so it is left off
    # a typed cell of a driver in use names it, or the rule that fills that driver's blanks does: it stays, and the workbook builds
    for dec in ({"values": {"service_g": {"Active": {"1Q27": "={drv:da}/1000"}}}},
                {"values": {"service_g": {"Active": {"1Q27": "={ drv:da }/1000"}}}},              # read as the build reads it, spaces and all
                {"driver_fill": {"d2": {"base": {"from": "formula", "formula": "={drv:da}/1000"}}}}):
        spec, md = C.spec_of(ans, data, dec)
        assert "da" in [d["id"] for d in spec["drivers"]] and not said(spec, "reads the driver"), (dec, spec.get("points"))
        with tempfile.TemporaryDirectory() as t:
            assert C.workbook(spec, md, t).exists()


def test_a_formula_that_reads_a_driver_the_model_does_not_have_is_a_blocking_item():
    data = C.company()
    ans = C.answers(data)
    tail = (". A driver is read by its id, {drv:<id>} for the row in force and {drv:<id>:<Case>} for one case of a driver that carries cases; "
            "resolve lists the ids under drivers and statement_drivers. Put the formula right where it was written: the driver's cell on "
            "the page, or values, "
            "driver_fill, driver_links, a line's formula or the side build in the decisions")

    def stopped(dec) -> str:
        res = C.resolve(ans, data, dec)
        assert C.blocking(res) == ["dec:build"], C.blocking(res)
        text = C.items(res)["dec:build"]["text"]
        assert text.startswith("formulas: ") and text.endswith(tail), text
        return text[len("formulas: "):-len(tail)]

    cell = lambda formula: {"values": {"service_g": {"Active": {"1Q27": formula}}}}          # noqa: E731
    assert stopped(cell("={drv:nope}/1000")) == "the driver Service Growth y/y (Base, 1Q27) reads {drv:nope}, and the model has no driver 'nope'"
    # a rule that fills the blanks writes the formula into many cells: the fault is said once
    assert stopped({"driver_fill": {"d2": {"base": {"from": "formula", "formula": "={drv:nope}*0.5"}}}}) == (
        "the driver Service Growth y/y (Base, 3Q26 and 11 more of its cells) reads {drv:nope}, and the model has no driver 'nope'")
    # a line's own formula, and a side build
    assert stopped({"revenue_tree_add": [{"id": "service", "kind": "custom", "formula": "={service@py}*(1+{drv:nope})"}]}) == (
        "the line Service on Revenue Build reads {drv:nope}, and the model has no driver 'nope'")
    side = {"name": "Check Build", "period_tables": [{"anchor": "B4", "from": "1Q26", "lines": {"rate": {"label": "Rate", "dsl": "={drv:nope}"}}}]}
    assert stopped({"side_builds_specs": [side]}) == "the side build Check Build reads {drv:nope}, and the model has no driver 'nope'"
    # a case row of a driver that carries no cases, and a case the model does not have
    helper = {"id": "helper", "label": "Helper rate", "section": "Revenue", "target": "", "type": "single", "cased": "N", "format": "%"}
    assert stopped(dict(cell("={drv:helper:Base}*2"), extra_drivers=[helper])) == (
        "the driver Service Growth y/y (Base, 1Q27) reads {drv:helper:Base}, but the driver Helper rate carries no cases, so it has no Base "
        "row: read it as {drv:helper}")
    assert stopped(cell("={drv:product_g:Upside}*2")) == (
        "the driver Service Growth y/y (Base, 1Q27) reads {drv:product_g:Upside}, and 'Upside' is not a case of the model (Disaster, Bear, "
        "Base, Bull, Blowout)")
    # every fault is named at once
    both = stopped(cell("={drv:nope}+{drv:nada@py}"))
    assert both.count(" | ") == 1 and "no driver 'nope'" in both and "reads {drv:nada@py}, and the model has no driver 'nada'" in both, both
    # what is there is read: the row in force of any driver, one case of a driver that carries cases
    for formula in ("={drv:product_g}*2", "={drv:product_g:Base}*2", "={drv:helper}*2", "={ drv:product_g }*2"):
        assert not C.blocking(C.resolve(ans, data, dict(cell(formula), extra_drivers=[helper]))), formula
    # a reference is read the way the build reads it, the spaces inside its braces taken off
    assert stopped(cell("={ drv:nope }/1000")) == "the driver Service Growth y/y (Base, 1Q27) reads { drv:nope }, and the model has no driver 'nope'"
    # words are not formulas: a label, a title or a note that holds braces is left alone, and so is a cell of a side build typed as text
    words = {"name": "Check Build", "cells": [{"cell": "B2", "value": "see {drv:zzz}", "note": "about {drv:zzz}"}],
             "period_tables": [{"anchor": "B4", "from": "1Q26", "title": "Rates {drv:zzz}",
                                "lines": {"rate": {"label": "Rate {drv:zzz}", "dsl": "={drv:product_g}"}}}]}
    assert not C.blocking(C.resolve(ans, data, {"side_builds_specs": [words]}))
    assert not C.blocking(C.resolve(ans, data, {"revenue_tree_add": [{"id": "svc2", "label": "Svc2 see {drv:zzz}", "kind": "growth"}]}))
    # while a formula typed into a cell of a side build, or in a line of it that happens to be called "title", is read
    typed = dict(words, cells=[{"cell": "B3", "value": "={drv:nope}*2"}])
    assert stopped({"side_builds_specs": [typed]}) == "the side build Check Build reads {drv:nope}, and the model has no driver 'nope'"
    named = dict(words, period_tables=[{"anchor": "B4", "from": "1Q26", "lines": {"title": {"label": "T", "dsl": "={drv:nope}"}}}])
    assert stopped({"side_builds_specs": [named]}) == "the side build Check Build reads {drv:nope}, and the model has no driver 'nope'"
    # notes held by period are words as well, while a line of a side build that happens to be called "notes" is read
    from fmb import spec_builder as SB
    assert list(SB._texts({"dsl": "={a}", "notes": {"1Q27": "see {drv:zzz}"}, "comments": {"1Q27": "and {drv:zzz}"}})) == ["={a}"]
    noted = dict(words, period_tables=[{"anchor": "B4", "from": "1Q26", "lines": {"notes": {"label": "N", "dsl": "={drv:nope}"}}}])
    assert stopped({"side_builds_specs": [noted]}) == "the side build Check Build reads {drv:nope}, and the model has no driver 'nope'"
    # a formula typed with a space in front of its "=" is the formula it is: read here, and written without the space
    assert stopped(cell("  ={drv:nope}/1000")) == "the driver Service Growth y/y (Base, 1Q27) reads {drv:nope}, and the model has no driver 'nope'"
    assert stopped({"driver_fill": {"d2": {"base": {"from": "formula", "formula": " ={drv:nope}*0.5"}}}}) == (
        "the driver Service Growth y/y (Base, 3Q26 and 11 more of its cells) reads {drv:nope}, and the model has no driver 'nope'")
    assert stopped({"driver_fill": {"d2": {"base": {"from": "values", "values": {"1Q27": " ={drv:nope}*0.5"}}}}}).endswith(
        "reads {drv:nope}, and the model has no driver 'nope'")
    import json
    for dec in (cell("  ={drv:product_g}*2 "), {"driver_fill": {"d2": {"base": {"from": "formula", "formula": " ={drv:product_g}*2 "}}}}):
        written = json.dumps(C.spec_of(ans, data, dec)[0])
        assert '"={drv:product_g}*2"' in written and ' ={drv:product_g}' not in written and '*2 "' not in written, dec
    assert SB._eq(" ={a}*2 ") == "={a}*2" and SB._eq("{a}*2") == "={a}*2"


def test_a_revenue_line_whose_parent_is_no_line_of_the_tree_is_a_blocking_item():
    data = C.company()
    ans = C.answers(data)
    tail = (" would be left out of the model. Give a parent as the id of a line of the tree, or leave it out for a line that stands at the top "
            "(one of the lines total revenue adds up)")
    new = {"id": "svc2", "label": "Svc2", "kind": "growth"}
    under = {"id": "svc3", "label": "Svc3", "kind": "growth", "parent": "svc2"}

    def stopped(*lines) -> str:
        res = C.resolve(ans, data, {"revenue_tree_add": list(lines)})
        assert C.blocking(res) == ["dec:build"], C.blocking(res)
        text = C.items(res)["dec:build"]["text"]
        assert text.startswith("revenue_tree: ") and text.endswith(tail), text
        return text[len("revenue_tree: "):-len(tail)]

    assert stopped(dict(new, parent="nonexistent")) == "the parent of Svc2 is given as 'nonexistent', which is not a line of the tree. Svc2"
    assert stopped(dict(new, parent="svc2")) == "Svc2 is given as its own parent. Svc2"
    assert stopped(dict(new, parent="svc3"), under) == "Svc2 and Svc3 are given as each other's parents. Svc2 and Svc3"
    # the lines under a line that hangs nowhere go with it, and are named
    assert stopped(dict(new, kind="sum", parent="nowhere"), under) == (
        "the parent of Svc2 is given as 'nowhere', which is not a line of the tree. Svc2 and Svc3")
    # a parent written as total revenue itself is no parent: the line stands at the top, and total revenue adds it up
    for top in ("total_rev", "Total Revenue", ""):
        dec = {"revenue_tree_add": [dict(new, parent=top)]}
        res = C.resolve(ans, data, dec)
        assert not C.blocking(res), (top, C.blocking(res))
        assert [(r["id"], r.get("parent") or "") for r in res["inputs"]["revenue_tree"]] == [("product", ""), ("service", ""), ("svc2", "")], top
        spec, _ = C.spec_of(ans, data, dec)
        total = next(b["line"] for b in spec["sheets"]["Revenue Build"]["blocks"] if "line" in b and b["line"]["id"] == "total_rev")
        assert total["dsl"] == "={product}+{service}+{svc2}", (top, total["dsl"])
    # so a share written under it is a share of total revenue, and is refused as one
    res = C.resolve(ans, data, {"revenue_tree_add": [dict(new, kind="share", parent="Total Revenue")]})
    assert C.blocking(res) == ["dec:build"] and C.items(res)["dec:build"]["text"].startswith("revenue_tree: Svc2 is a share of total revenue"), C.items(res)
    # a line without a label is named by its id
    assert stopped(dict(new, label=None, parent="nonexistent")) == "the parent of svc2 is given as 'nonexistent', which is not a line of the tree. svc2"
    # the total's own id is not a line's to carry
    res = C.resolve(ans, data, {"revenue_tree_add": [{"id": "total_rev", "label": "All revenue", "kind": "sum"}]})
    assert C.blocking(res) == ["dec:build"], C.blocking(res)
    assert C.items(res)["dec:build"]["text"] == (
        "revenue_tree: the id total_rev is the model's own total revenue line, so no line of the tree can carry it (All revenue). Give the line "
        "another id; a line that stands at the top of the tree is added into total revenue without a parent"), C.items(res)["dec:build"]["text"]
    # two lines of one id: the later one would be built and the earlier one left out without a word
    tree = C.resolve(ans, data, {})["inputs"]["revenue_tree"]
    res = C.resolve(ans, data, {"revenue_tree": tree + [dict(tree[0], id="Product ", label="Product again")]})
    assert C.blocking(res) == ["dec:build"], C.blocking(res)
    assert C.items(res)["dec:build"]["text"] == (
        "revenue_tree: 2 lines carry the id product (Product and Product again). An id is read without regard to capitals, spaces or "
        "punctuation, so give each line an id of its own"), C.items(res)["dec:build"]["text"]
    # a label left blank is the id
    spec, _ = C.spec_of(ans, data, {"revenue_tree_add": [dict(new, label="  ")]})
    assert next(b["line"] for b in spec["sheets"]["Revenue Build"]["blocks"] if "line" in b and b["line"]["id"] == "svc2")["label"] == "svc2"


def test_two_labels_that_read_as_one_id_get_ids_of_their_own():
    def change(lines):
        lines[(SEG, "Service.")] = {p: round(0.1 * v, 4) for p, v in lines[(SEG, "Service")].items()}
    data = C.company(change)
    res = C.resolve(C.answers(data), data, {})
    assert [(r["id"], r["label"]) for r in res["inputs"]["revenue_tree"]] == [("product", "Product"), ("service", "Service"), ("service_2", "Service.")], (
        res["inputs"]["revenue_tree"])
    assert "dec:build" not in C.blocking(res), C.items(res).get("dec:build")


def test_a_cost_line_that_names_no_revenue_line_is_a_blocking_item():
    import tempfile
    data = C.company()
    ans = C.answers(data)

    def stopped(dec) -> str:
        res = C.resolve(ans, data, dec)
        assert C.blocking(res) == ["dec:build"], C.blocking(res)
        text = C.items(res)["dec:build"]["text"]
        assert text.startswith("cost_tree: "), text
        return text[len("cost_tree: "):]

    # a segment is the revenue line a cost of revenue is held against: one that names no line is said, not taken for total revenue
    assert stopped({"cost_tree_add": [{"id": "cogs_total", "segment": "servce"}]}) == (
        "the segment of Cost of Revenue is given as 'servce', which is not a line of the revenue tree. Give a segment as the id of a top-level "
        "revenue line (product, service), whose revenue the cost is then held against, or leave it out for a cost held against total revenue")
    # nor is a line of the tree the sheet carries no revenue for (a kpi line, a line under another): its name would stand over total revenue
    kpi = {"revenue_tree_add": [{"id": "units", "label": "Units", "kind": "kpi"}]}
    assert stopped(dict(kpi, cost_tree_add=[{"id": "cogs_total", "segment": "units"}])).startswith(
        "the segment of Cost of Revenue is given as 'units', which is a kpi line of the revenue tree (Units), and a kpi line is not revenue. Give a ")
    parts = split(0.6, 0.4)
    res = C.resolve(C.answers(parts), parts, {"revenue_tree_add": PARTS, "drivers": {"d1": {"drop": True}},
                                              "cost_tree_add": [{"id": "cogs_total", "segment": "product_a"}]})
    assert C.blocking(res) == ["dec:build"], C.blocking(res)
    assert C.items(res)["dec:build"]["text"].startswith(
        "cost_tree: the segment of Cost of Revenue is given as 'product_a', which is a line of the revenue tree (Product A) that stands under "
        "another line, not at the top of the tree. Give a segment as the id of a top-level revenue line (product, service), "), C.items(res)["dec:build"]
    # a top-level revenue line, in any capitals; nothing, or total revenue written out, for total revenue
    for seg, base, label in (("Service", "m_service", "% of Service"), ("", "m_total_rev", "% of Total Revenue"),
                             ("Total Revenue", "m_total_rev", "% of Total Revenue"), ("total_rev", "m_total_rev", "% of Total Revenue")):
        dec = {"cost_tree_add": [{"id": "cogs_total", "segment": seg}]}
        assert not C.blocking(C.resolve(ans, data, dec)), seg
        spec, _ = C.spec_of(ans, data, dec)
        cogs = next(b["line"] for b in spec["sheets"]["Margin Build"]["blocks"] if "line" in b and b["line"]["id"] == "cogs_total")
        assert "{" + base + "}" in cogs["proj_dsl"], (seg, cogs["proj_dsl"])
        assert cogs["subs"][0]["label"] == label and cogs["subs"][0]["dsl"] == "={id}/{" + base + "}", (seg, cogs["subs"][0])
    # a cost per unit is the units times the cost of one: the line that counts the units is a line of the revenue tree
    per_unit = {"drivers": {"gm_pct": {"type": "cost_per_unit"}}}
    assert stopped(per_unit) == ("Cost of Revenue is a cost per unit, and its volume_id is not given. Give volume_id as the id of the line of the "
                                 "revenue tree that counts the units (a kpi line)")
    # not given is not given, whatever the lines of the tree are called
    assert stopped(dict(per_unit, revenue_tree_add=[{"id": "line", "label": "Line", "kind": "kpi"}])).startswith(
        "Cost of Revenue is a cost per unit, and its volume_id is not given. ")
    units = dict(per_unit, cost_tree_add=[{"id": "cogs_total", "volume_id": "units"}])
    assert stopped(units).startswith("Cost of Revenue is a cost per unit, and its volume_id is given as 'units', which is not a line of the revenue tree. ")
    dec = dict(units, revenue_tree_add=[{"id": "units", "label": "Units", "kind": "kpi"}])
    assert not C.blocking(C.resolve(ans, data, dec))
    spec, md = C.spec_of(ans, data, dec)
    with tempfile.TemporaryDirectory() as t:
        assert C.workbook(spec, md, t).exists()
    # and a line that counts units, not a revenue line: revenue times a cost per unit is no cost
    assert stopped(dict(per_unit, cost_tree_add=[{"id": "cogs_total", "volume_id": "Service"}])) == (
        "Cost of Revenue is a cost per unit, and its volume_id is given as 'Service', which is a revenue line (Service), not a line that counts "
        "units. Give volume_id as the id of the line of the revenue tree that counts the units (a kpi line)")
    # two lines of one id
    cost = C.resolve(ans, data, {})["inputs"]["cost_tree"]
    again = dict(next(r for r in cost if r["id"] == "cogs_total"), id="COGS Total", label="Cost again")
    assert stopped({"cost_tree": cost + [again]}) == (
        "2 lines carry the id cogs_total (Cost of Revenue and Cost again). An id is read without regard to capitals, spaces or punctuation, "
        "so give each line an id of its own")
    # a label left blank is the id
    spec, _ = C.spec_of(ans, data, {"cost_tree_add": [{"id": "cogs_total", "label": " "}]})
    assert next(b["line"] for b in spec["sheets"]["Margin Build"]["blocks"] if "line" in b and b["line"]["id"] == "cogs_total")["label"] == "cogs_total"


def test_one_cost_of_revenue_is_held_against_each_revenue_line():
    import tempfile
    data = C.company()
    ans = C.answers(data)
    second = {"id": "cogs_b", "label": "Cost B", "section": "COGS"}
    tail = (". The Margin Build holds one cost of revenue against each revenue line, since the gross profit and the margin shown under it are "
            "that revenue less that one cost. Give each a segment of its own (product, service), or keep one cost of revenue line for that "
            "revenue: a side build can work out its parts and feed the line's driver")

    def stopped(*rows, **setup) -> str:
        res = C.resolve(ans, data, {"cost_tree_add": list(rows), "setup": setup})
        assert C.blocking(res) == ["dec:build"], C.blocking(res)
        text = C.items(res)["dec:build"]["text"]
        assert text.startswith("cost_tree: ") and text.endswith(tail), text
        return text[len("cost_tree: "):-len(tail)]

    # the gross profit under a cost of revenue is its revenue less that one cost: two against one revenue line show neither's
    for first, other, held in (("", "", "total revenue"), ("Total Revenue", "", "total revenue"), ("product", "Product", "Product")):
        for blocks in ("Y", "N"):                                                  # whatever the incremental blocks are set to
            assert stopped({"id": "cogs_total", "segment": first}, dict(second, segment=other), incremental_blocks=blocks) == (
                f"Cost of Revenue and Cost B are both held against {held}"), (first, other, blocks)
    assert stopped(second, {"id": "cogs_c", "label": "Cost C", "section": "COGS"}) == (
        "Cost of Revenue, Cost B and Cost C are all held against total revenue")
    # each against a revenue line of its own builds
    for blocks in ("Y", "N"):
        dec = {"cost_tree_add": [{"id": "cogs_total", "segment": "product"}, dict(second, segment="service")], "setup": {"incremental_blocks": blocks}}
        assert not C.blocking(C.resolve(ans, data, dec)), blocks
        spec, md = C.spec_of(ans, data, dec)
        ids = [b["line"]["id"] for b in spec["sheets"]["Margin Build"]["blocks"] if "line" in b]
        assert len(ids) == len(set(ids)) and ("m_product_chg" in ids) == (blocks == "Y"), (blocks, ids)
        with tempfile.TemporaryDirectory() as t:
            assert C.workbook(spec, md, t).exists()


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok", name)
    print("all passed")
