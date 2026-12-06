"""Extra rows of the Variance tab: the Street column and the model row hold the same measure, or the
row is refused and the refusal says how to write it.

Run: python tests/test_variance_rows.py   (or pytest)
"""
import json
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import small_company as C  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from fmb.spec_builder import DecisionError, build_spec  # noqa: E402

IS = "Income Statement"
GUIDE = {"name": "Revenue growth (guidance)", "sheet": IS, "line": "total_rev", "kind": "pct", "street": {"FY2026": 0.055}}


def rows_of(*rows) -> dict:
    return {"variance_tab": {"extra_rows": list(rows)}}


def extra(spec: dict, name: str) -> dict:
    return next(r for r in spec["variance"]["rows"] if r["label"] == name)


def refusal(ans: dict, data: dict, *rows) -> str:
    """The text of the blocking item the rows end in."""
    res = C.resolve(ans, data, rows_of(*rows))
    assert C.blocking(res) == ["vrow:spec"], (C.blocking(res), [r.get("name") for r in rows])
    item = C.items(res)["vrow:spec"]
    assert item["status"] == "open" and "variance_tab.extra_rows" in item["needs"], item
    return item["text"]


def test_a_rate_beside_a_line_that_holds_amounts_stops_the_build_and_says_how_to_write_it():
    data = C.company()
    ans = C.answers(data)
    text = refusal(ans, data, GUIDE)
    for words in ("extra row 'Revenue growth (guidance)'", 'it is given as a rate ("kind": "pct")', "total_rev on Income Statement holds amounts",
                  'name the rate row under the line ("sub": "pct_yoy" is its ', 'with "kind": "pct"', 'leave "kind" out and compare amounts'):
        assert words in text, (words, text)
    # it stays open until the row is put right: listing it under settled does nothing
    res = C.resolve(ans, data, dict(rows_of(GUIDE), settled={"vrow:spec": "it is fine as it is"}))
    assert C.blocking(res) == ["vrow:spec"]
    # the build refuses the same inputs with the same words
    try:
        build_spec(res["inputs"], data)
    except DecisionError as e:
        assert str(e) == "variance_tab: " + text
    else:
        raise AssertionError("a rate beside an amount was built")
    # every row that is wrong is named at once, and a line with no rate row under it says so
    both = refusal(ans, data, GUIDE, {"name": "EPS growth (guidance)", "line": "adj_eps", "kind": "pct", "street": {"FY2027": 0.08}})
    assert " | extra row 'EPS growth (guidance)'" in both and "adj_eps on Income Statement holds per-share figures" in both, both
    assert "The model has no rate row under this line" in both and "say the rate in the row's name" in both, both


def test_figures_the_size_of_rates_are_not_taken_for_amounts():
    data = C.company()
    ans = C.answers(data)
    for kind in (None, "amount", "Amount"):
        row = {k: v for k, v in dict(GUIDE, kind=kind).items() if v is not None}
        text = refusal(ans, data, row)
        assert "the Street figures given (0.055 at most) read as rates" in text and "holds amounts of about " in text, text
        assert '"sub": "pct_yoy"' in text and "give the figures as amounts in the model's units" in text, text
        assert text.endswith('if the figures are amounts as they stand, add "as_given": true'), text
    # consensus growth beside the line itself is the same mistake by another door
    text = refusal(ans, data, {"name": "Revenue growth (Street)", "line": "total_rev", "street_label": "Revenue", "street_measure": "growth"})
    assert 'it is given as a rate ("street_measure": "growth")' in text and 'leave "street_measure" out and compare amounts' in text, text
    assert 'For growth, name the line\'s growth row ("sub": "pct_yoy")' in text and "pct_of" not in text, text
    # a line guided to nothing is no rate: zeros are the same in any measure and stand with nothing said, beside amounts and beside a rate
    gone = {"name": "Revenue (wind-down)", "line": "total_rev", "street": {"FY2027": 0}}
    flat = {"name": "Revenue growth (flat)", "line": "total_rev", "sub": "pct_yoy", "street": {"FY2027": 0}}
    none = {"name": "No buyback", "sheet": "Cash Flow Statement", "line": "buybacks", "street": {"FY2027": 0, "FY2028": 0.0}}
    spec, _ = C.spec_of(ans, data, rows_of(gone, flat, none))
    assert extra(spec, "Revenue (wind-down)")["street"] == {"FY2027": 0} and extra(spec, "Revenue (wind-down)")["kind"] == "amount"
    assert extra(spec, "Revenue growth (flat)")["street"] == {"FY2027": 0} and extra(spec, "No buyback")["street"] == {"FY2027": 0, "FY2028": 0.0}
    assert not [w for w in spec["variance"]["warnings"] if "extra row" in w], spec["variance"]["warnings"]
    # figures the size of rates stand beside amounts only on the row's own plain word
    small = {"name": "Revenue (in billions)", "line": "total_rev", "street": {"FY2027": 0.9}}
    for word in ("yes", 1, "true"):
        res = C.resolve(ans, data, rows_of(dict(small, as_given=word)))
        assert C.blocking(res) == ["dec:shape"] and '"as_given" is true or false, without quotes' in C.items(res)["dec:shape"]["text"], C.items(res)
        try:                                                                     # the build itself takes anything but true as not said
            build_spec(dict(C.resolve(ans, data)["inputs"], variance_tab={"extra_rows": [dict(small, as_given=word)]}), data)
        except DecisionError as e:
            assert "(0.9 at most) read as rates" in str(e)
        else:
            raise AssertionError(f"as_given given as {word!r} was taken as true")
    spec, _ = C.spec_of(ans, data, rows_of(dict(small, as_given=True)))
    assert extra(spec, "Revenue (in billions)")["street"] == {"FY2027": 0.9} and extra(spec, "Revenue (in billions)")["kind"] == "amount"
    said = [w for w in spec["variance"]["warnings"] if "extra row" in w]
    assert len(said) == 1 and "(about 0.9) are far from the line's own" in said[0] and "they are shown as given" in said[0], said


def test_consensus_growth_sits_beside_growth_only():
    data = C.company()
    ans = C.answers(data)
    grow = {"street_label": "Revenue", "street_measure": "growth"}
    # beside a line that holds amounts, the way out is the line's growth row: where the line has none, the refusal says so
    # and never points at a margin
    text = refusal(ans, data, dict(grow, name="GP growth", line="gp", street_label="Gross Profit"))
    assert text.endswith('The model has no growth row under this line: leave "street_measure" out and compare the amounts, '
                         "which carry the growth the Street expects") and "pct_of" not in text, text
    text = refusal(ans, data, dict(grow, name="Revenue growth", sheet="Revenue Build", line="total_rev"))
    assert 'For growth, read the line where it has a growth row ("sheet": "Income Statement", "sub": "pct_yoy")' in text, text
    # a line that holds a rate of its own takes consensus growth only when it is growth by its name, or on the row's word
    text = refusal(ans, data, dict(grow, name="Tax (Street)", line="tax_rate"))
    assert "tax_rate on Income Statement holds a rate of its own (% Tax Rate) whose name does not say growth" in text, text
    assert text.endswith('or give it under "street"; if the line is itself growth year on year, add "as_given": true'), text
    lines = {"revenue_tree_add": [{"id": "organic", "label": "Organic growth y/y", "parent": "", "kind": "kpi", "format": "pct"},
                                  {"id": "attach", "label": "Attach rate", "parent": "", "kind": "kpi", "format": "pct"}]}
    res = C.resolve(ans, data, dict(lines, **rows_of(dict(grow, name="Attach (Street)", sheet="Revenue Build", line="attach"))))
    assert C.blocking(res) == ["vrow:spec"] and "attach on Revenue Build holds a rate of its own (Attach rate)" in C.items(res)["vrow:spec"]["text"]
    spec, _ = C.spec_of(ans, data, dict(lines, **rows_of(dict(grow, name="Organic (Street)", sheet="Revenue Build", line="organic"),
                                                         dict(grow, name="Attach (Street)", sheet="Revenue Build", line="attach", as_given=True))))
    for name in ("Organic (Street)", "Attach (Street)"):
        row = extra(spec, name)
        assert row["kind"] == "pct" and abs(row["street"]["FY2027"] - 0.0917) < 0.002, row
    assert not [w for w in spec["variance"]["warnings"] if "extra row" in w], spec["variance"]["warnings"]


def test_a_row_of_basis_points_takes_basis_points():
    data = C.company()
    ans = C.answers(data)
    row = {"name": "Incremental margin change", "sheet": "Margin Build", "line": "gp_total_inc_gm", "sub": "bps_yoy"}
    where = "gp_total_inc_gm.bps_yoy on Margin Build holds a change in basis points"
    text = refusal(ans, data, dict(row, street_label="Gross Profit"))
    assert "the consensus line 'Gross Profit' holds levels (amounts, rates or per-share figures), but " + where in text, text
    assert 'under "street" (120 for 1.2 points), in place of the consensus line' in text, text
    # the way out of growth asked for beside basis points names the figures to give, not the consensus line left as it is
    text = refusal(ans, data, dict(row, street_label="Gross Profit", street_measure="growth"))
    assert text.endswith('leave "street_measure" out and give the Street figures in basis points under "street", in place of the consensus line'), text
    text = refusal(ans, data, dict(row, street={"FY2027": 0.012}))
    assert "the Street figures given (0.012 at most) read as rates, but " + where in text, text
    text = refusal(ans, data, dict(row, street={"FY2027": 1200000}))
    assert "the Street figures given (about 1,200,000) read as amounts, but " + where in text, text
    assert text.endswith('if the figures are basis points as they stand, add "as_given": true'), text
    spec, _ = C.spec_of(ans, data, rows_of(dict(row, street={"FY2027": 120, "FY2028": -50}),
                                           dict(row, name="Half a basis point", street={"FY2027": 0.5}, as_given=True)))
    assert extra(spec, "Incremental margin change")["street"] == {"FY2027": 120, "FY2028": -50}
    assert extra(spec, "Half a basis point")["street"] == {"FY2027": 0.5}
    assert not [w for w in spec["variance"]["warnings"] if "extra row" in w], spec["variance"]["warnings"]


def test_the_growth_row_under_the_line_takes_the_rate():
    data = C.company()
    ans = C.answers(data)
    typed = dict(GUIDE, sub="pct_yoy")
    street = {"name": "Revenue growth (Street)", "line": "total_rev", "sub": "pct_yoy", "kind": "pct", "street_label": "Revenue", "street_measure": "growth"}
    spec, model_data = C.spec_of(ans, data, rows_of(typed, street))
    row = extra(spec, "Revenue growth (guidance)")
    assert (row["sheet"], row["line"], row["sub"], row["kind"], row["street"]) == (IS, "total_rev", "pct_yoy", "pct", {"FY2026": 0.055}), row
    grown = extra(spec, "Revenue growth (Street)")["street"]
    assert grown and all(abs(v) < 1 for v in grown.values()) and abs(grown["FY2027"] - 0.0917) < 0.002, grown
    assert not [w for w in spec["variance"]["warnings"] if "extra row" in w], spec["variance"]["warnings"]
    with tempfile.TemporaryDirectory() as t:
        path = C.workbook(spec, model_data, t)
        mp = json.loads(Path(path).with_suffix(".map.json").read_text(encoding="utf-8"))
        var, ws = mp["variance"], load_workbook(path)["Variance"]
        top = next(b["top"] for b in var["blocks"].values() if b["k"] == 1)
        r_v, r_d = top + var["rows"]["x1"], top + var["rows"]["x1_d"]
        assert "x1_g" not in var["rows"] and r_d == r_v + 1                      # a rate has no growth row of its own under it
        assert ws.cell(r_v, 2).value == "Revenue growth (guidance)" and ws.cell(r_d, 2).value == "Δ vs Street"
        s, m = var["street_cols"]["FY2026"], var["mine_cols"]["FY2026"]
        assert ws[f"{s}{r_v}"].value == 0.055 and ws[f"{s}{r_v}"].number_format.startswith("0.0%")
        assert ws[f"{m}{r_d}"].value == f'=IF({s}{r_v}="","",ROUND(({m}{r_v}-{s}{r_v})*10000,0))'      # the gap in basis points
        # the reported columns and the scenario table read the growth row of the income statement
        grow = mp["lines"][IS]["total_rev.pct_yoy"]
        a = var["act_cols"]["FY2025"]
        ref = f"'{IS}'!{mp['columns']['FY2025']}{grow}"
        assert ws[f"{a}{r_v}"].value == f'=IF({ref}="","",{ref})', ws[f"{a}{r_v}"].value          # blank where the model has no growth yet


def test_a_row_is_shown_as_what_the_model_row_holds():
    data = C.company()
    ans = C.answers(data)
    spec, _ = C.spec_of(ans, data, rows_of(
        {"name": "Tax rate (guidance)", "line": "tax_rate", "kind": "amount", "street": {"FY2027": 21, "FY2028": 0.5}},
        {"name": "Tax rate (as a fraction)", "line": "tax_rate", "street": {"FY2027": 0.21}},
        {"name": "Tax rate (as typed)", "line": "tax_rate", "street": {"FY2027": 2.5}, "as_given": True},
        {"name": "Gross margin (buyside)", "line": "gp", "sub": "pct_of", "street": {"4Q26": 61.5}},
        {"name": "EPS (buyside)", "line": "adj_eps", "street": {"4Q26": 1.21, "FY2027": 5.4}},
        {"name": "Revenue (buyside)", "line": "total_rev", "street": {"4Q26": 640.0, "FY2027": 2700.0}}))
    tax = extra(spec, "Tax rate (guidance)")
    assert tax["kind"] == "pct" and tax["street"] == {"FY2027": 0.21, "FY2028": 0.005}, tax        # one figure over 1.5: all were typed as percentages
    assert extra(spec, "Tax rate (as a fraction)")["street"] == {"FY2027": 0.21} and extra(spec, "Tax rate (as a fraction)")["kind"] == "pct"
    assert extra(spec, "Tax rate (as typed)")["street"] == {"FY2027": 2.5} and extra(spec, "Tax rate (as typed)")["kind"] == "pct"     # 250%, on the row's word
    gm = extra(spec, "Gross margin (buyside)")
    assert gm["kind"] == "pct" and gm["sub"] == "pct_of" and abs(gm["street"]["4Q26"] - 0.615) < 1e-9, gm
    assert extra(spec, "EPS (buyside)")["kind"] == "eps" and extra(spec, "EPS (buyside)")["street"] == {"4Q26": 1.21, "FY2027": 5.4}
    rev = extra(spec, "Revenue (buyside)")
    assert rev["kind"] == "amount" and rev["street"] == {"4Q26": 640.0, "FY2027": 2700.0} and "sub" not in rev, rev
    said = [w for w in spec["variance"]["warnings"] if "extra row" in w]
    assert len(said) == 2 and all("read as percentages and are taken as such" in w for w in said), said
    assert "'Tax rate (guidance)'" in said[0] and "(21 as 21.0%)" in said[0] and "'Gross margin (buyside)'" in said[1], said
    assert all(w.endswith('and "as_given": true keeps the figures as typed') for w in said), said


def test_figures_far_from_the_line_are_shown_and_said():
    data = C.company()
    ans = C.answers(data)
    spec, _ = C.spec_of(ans, data, rows_of(
        {"name": "Revenue in billions", "line": "total_rev", "street": {"FY2027": 2.7}},
        {"name": "Revenue in thousands", "line": "total_rev", "street": {"FY2027": 2700000.0}},
        {"name": "EPS in cents", "line": "adj_eps", "street": {"4Q26": 121}}))
    assert extra(spec, "Revenue in billions")["street"] == {"FY2027": 2.7} and extra(spec, "EPS in cents")["street"] == {"4Q26": 121}
    said = [w for w in spec["variance"]["warnings"] if "extra row" in w]
    assert len(said) == 3 and all("so they may be in other units; they are shown as given" in w for w in said), said
    assert "(about 2.7) are far from the line's own (about " in said[0] and "(about 2,700,000)" in said[1], said


def test_a_line_that_holds_a_rate_takes_one_and_a_line_with_no_reported_figures_is_not_judged_by_size():
    data = C.company()
    ans = C.answers(data)
    dec = {"revenue_tree_add": [{"id": "attach", "label": "Attach rate", "parent": "", "kind": "kpi", "format": "pct"},
                                {"id": "backlog", "label": "Backlog", "parent": "", "kind": "kpi", "format": "amount"}]}
    dec.update(rows_of({"name": "Attach rate (guidance)", "sheet": "Revenue Build", "line": "attach", "kind": "pct", "street": {"FY2027": 0.4}},
                       {"name": "Backlog (guidance)", "sheet": "Revenue Build", "line": "backlog", "street": {"FY2027": 0.9}}))
    spec, _ = C.spec_of(ans, data, dec)
    row = extra(spec, "Attach rate (guidance)")
    assert row["kind"] == "pct" and row["street"] == {"FY2027": 0.4}, row
    # a line with no reported figures (a memo line nothing was reported for) is not judged by its size: the amount given stands, with nothing said
    assert extra(spec, "Backlog (guidance)")["street"] == {"FY2027": 0.9} and not [w for w in spec["variance"]["warnings"] if "extra row" in w]
    # a line the model does not have is still left out with a warning, as before
    spec, _ = C.spec_of(ans, data, rows_of({"name": "Bookings", "line": "bookings", "kind": "pct", "street": {"FY2027": 0.1}}))
    assert not [r for r in spec["variance"]["rows"] if r["label"] == "Bookings"]
    assert any("extra row 'Bookings': no model line 'bookings' on Income Statement; left out" in w for w in spec["variance"]["warnings"])


def test_a_line_worked_out_from_other_lines_is_judged_by_size_like_any_other():
    data = C.company()
    ans = C.answers(data)
    # net income is a formula of other lines on the income statement, cash from operations a sum of a run of them: neither has typed figures
    text = refusal(ans, data, {"name": "Net income (guidance)", "line": "ni", "street": {"FY2027": 0.9}})
    assert "the Street figures given (0.9 at most) read as rates, but ni on Income Statement holds amounts of about 97.3" in text, text
    assert '"sub": "pct_of" is its % Net Margin row' in text, text
    text = refusal(ans, data, {"name": "Cash conversion", "sheet": "Cash Flow Statement", "line": "cfo", "street": {"FY2027": 0.2}})
    assert "cfo on Cash Flow Statement holds amounts of about 137" in text and "Give the amounts the rates imply" in text, text
    spec, _ = C.spec_of(ans, data, rows_of({"name": "Net income (buyside)", "line": "ni", "street": {"FY2027": 520.0}},
                                           {"name": "Revenue growth typed on the line", "line": "total_rev", "street": {"FY2027": 12}}))
    assert extra(spec, "Net income (buyside)")["street"] == {"FY2027": 520.0}
    said = [w for w in spec["variance"]["warnings"] if "extra row" in w]
    # figures ten times under the line's own get a word (a percentage typed beside amounts), and are shown as given
    assert len(said) == 1 and "'Revenue growth typed on the line'" in said[0] and "(about 12) are far from the line's own (about 570" in said[0], said


def test_the_figure_a_line_shows_is_worked_out_the_way_the_workbook_shows_it():
    from fmb.periods import PeriodAxis
    from fmb.spec_builder import Reported
    axis = PeriodAxis.build("1Q24", "2Q26", "4Q27", [], {}, 12)
    line = lambda **k: {"line": dict(k)}                                         # noqa: E731
    sheets = {"Revenue Build": [line(id="a", hist="a"), line(id="b", hist="b", subs=["pct_yoy"]), line(id="c", hist="c"), line(id="d", hist="a"),
                                line(id="total_rev", dsl="={a}+{b}+{c}"), line(id="run", dsl="=SUM({a}:{c})"), line(id="tail", dsl="=SUM({c}:{d})"),
                                line(id="lag", dsl="={a}-{a@py}"), line(id="first", dsl="={a@-12}"), line(id="per_month", dsl="={a}/{months}"),
                                line(id="typed", hist="a", values={"2Q26": 7.0, "1Q26": "={b}*2"}), line(id="late", hist="a", start="1Q26"),
                                line(id="driven", dsl="={a}*{drv:x}"), line(id="rate", dsl="={a.pct_yoy}"), line(id="func", dsl="=MAX({a},{b})"),
                                line(id="loop", dsl="={loop2}+1"), line(id="loop2", dsl="={loop}+1"), line(id="none", hist="nothing"),
                                line(id="over_nothing", dsl="={a}/{none}"), line(id="power", dsl="={a}**2"), line(id="link", dsl="={Income Statement!ni}")],
              "Income Statement": [line(id="total_rev", dsl="={total_rev}"), line(id="cogs", hist="cogs"), line(id="ni", dsl="=({total_rev}-{cogs})*0.8")]}
    DATA = {"a": {"2Q26": 10.0, "2Q25": 4.0, "1Q26": 9.0, "4Q25": 8.0}, "b": {"2Q26": 20.0, "1Q26": 18.0}, "c": {"2Q26": 30.0}, "cogs": {"2Q26": 40.0}}
    rep = Reported(sheets, DATA, axis)
    got = {lid: rep.value("Revenue Build", lid, "2Q26") for lid in rep.order["Revenue Build"]}
    assert (got["total_rev"], got["tail"], got["lag"], got["per_month"], got["typed"]) == (60.0, 40.0, 6.0, 10.0 / 3, 7.0), got
    assert got["run"] is None                                   # a row under a line sits inside the run, so more than its lines would be summed
    assert got["first"] == 0.0 and got["none"] == 0.0           # a period before the model begins, a quarter with nothing typed: an empty cell
    assert rep.value("Revenue Build", "typed", "1Q26") == 36.0 and rep.value("Revenue Build", "late", "4Q25") == 0.0 and got["late"] == 10.0
    for lid in ("driven", "rate", "func", "loop", "loop2", "over_nothing", "power"):          # not told: never guessed
        assert got[lid] is None, (lid, got[lid])
    # a line that names itself reads the line of that name on another sheet; a sheet spelt out is that sheet
    assert rep.value("Income Statement", "total_rev", "2Q26") == 60.0 and abs(rep.value("Income Statement", "ni", "2Q26") - 16.0) < 1e-9
    assert abs(got["link"] - 16.0) < 1e-9
    assert rep.value("Revenue Build", "a", "3Q26") is None and rep.value("Revenue Build", "a", "FY2025") is None      # only a reported quarter
    assert rep.value("Revenue Build", "nowhere", "2Q26") is None


def test_a_consensus_line_is_held_to_the_row_it_sits_beside():
    data = C.company()
    ans = C.answers(data)
    # amounts beside a rate row, told by the years being the sum of their quarters whatever the size of the figures
    text = refusal(ans, data, {"name": "Revenue growth (Street)", "line": "total_rev", "sub": "pct_yoy", "street_label": "Revenue"})
    assert "the consensus line 'Revenue' holds amounts (about 710; its years are the sum of their quarters), but total_rev.pct_yoy" in text, text
    assert 'add "street_measure": "growth" for the line\'s growth year on year' in text and 'leave "sub" out to compare the amounts' in text, text
    text = refusal(ans, data, {"name": "Service growth (Street)", "sheet": "Revenue Build", "line": "service", "sub": "pct_yoy",
                               "street_label": "Service", "street_section": "Segment Revenue"})
    assert "the consensus line 'Service' holds amounts (about 160" in text and "service.pct_yoy on Revenue Build holds a rate" in text, text
    text = refusal(ans, data, {"name": "Net margin (Street)", "line": "ni", "sub": "pct_of", "street_label": "Net Income"})
    assert "ni.pct_of on Income Statement holds a rate" in text and "street_measure" not in text, text      # growth is offered only on the growth row
    # consensus growth belongs on the growth row, not on another rate
    text = refusal(ans, data, {"name": "Gross margin (Street)", "line": "gp", "sub": "pct_of", "street_label": "Gross Profit", "street_measure": "growth"})
    assert "gp.pct_of on Income Statement holds another rate (% Gross Margin)" in text and 'leave "street_measure" out' in text, text
    # a consensus line marked as a percentage is never set beside amounts, whatever the row says of itself
    for more in ({}, {"as_given": True}):
        text = refusal(ans, data, dict({"name": "Tax (Street)", "line": "ni", "street_label": "Tax Rate (%)"}, **more))
        assert "the consensus line 'Tax Rate (%)' holds a rate, but ni on Income Statement holds amounts" in text, text
        assert '"sub": "pct_of" is its % Net Margin row' in text and "name a consensus line that holds amounts" in text, text
    # a balance beside a line that adds its quarters up to the year: the years are not put together the same way
    cash = {"name": "Cash (Street)", "line": "total_rev", "street_label": "Cash & Cash Equivalents"}
    text = refusal(ans, data, cash)
    assert "the consensus line 'Cash & Cash Equivalents' gives years the size of its quarters" in text and "adds its quarters up to the year" in text, text
    assert text.endswith('if the line is the right one all the same, add "as_given": true'), text
    # like beside like goes through with nothing said: a rate printed in percent is held as a fraction, an amount as it is
    spec, _ = C.spec_of(ans, data, rows_of({"name": "Tax rate (Street)", "line": "tax_rate", "street_label": "Tax Rate (%)"},
                                           {"name": "Net income (Street)", "line": "ni", "street_label": "Net Income"},
                                           dict(cash, as_given=True)))
    assert extra(spec, "Tax rate (Street)")["kind"] == "pct" and set(extra(spec, "Tax rate (Street)")["street"].values()) == {0.2}
    assert abs(extra(spec, "Net income (Street)")["street"]["3Q26"] - 125.9979) < 1e-3
    assert extra(spec, "Cash (Street)")["street"] and not [w for w in spec["variance"]["warnings"] if w.startswith("extra row")]
    # a flow beside a balance, the other way round: a subtotal of the balance sheet and the ending cash are balances like any other
    for sheet, line in (("Balance Sheet", "cash"), ("Balance Sheet", "total_assets"), ("Cash Flow Statement", "end_cash")):
        text = refusal(ans, data, {"name": "A flow (Street)", "sheet": sheet, "line": line, "street_label": "Revenue"})
        assert (f"the consensus line 'Revenue' gives years that are the sum of their quarters (a flow), but {line} on {sheet} does not add "
                "its quarters up to the year") in text, text
    spec, _ = C.spec_of(ans, data, rows_of({"name": "Assets (Street)", "sheet": "Balance Sheet", "line": "total_assets",
                                            "street_label": "Cash & Cash Equivalents"}))
    assert extra(spec, "Assets (Street)")["street"] and not [w for w in spec["variance"]["warnings"] if w.startswith("extra row")]


def test_a_rate_given_another_way_than_the_row_holds_it_is_said():
    data = C.company()
    ans = C.answers(data)
    growth = {"line": "total_rev", "sub": "pct_yoy"}
    spec, _ = C.spec_of(ans, data, rows_of(dict(growth, name="Growth of one", street={"FY2026": 1}),
                                           dict(growth, name="Growth of a third", street={"FY2026": 0.3}),
                                           {"name": "Margin", "line": "gp", "sub": "pct_of", "street": {"FY2026": 0.9}},
                                           {"name": "Tax of one", "line": "tax_rate", "street": {"FY2026": 1}},
                                           dict(growth, name="Growth, mixed", street={"FY2026": 0.055, "FY2027": 7}),
                                           {"name": "Revenue (mine)", "line": "total_rev", "street": {"FY2027": 2700.0}, "street_label": "Revenue"}))
    # a figure of 1.5 or less is kept as a fraction; where that is five times the row's own or more, the row is told what it was read as
    assert extra(spec, "Growth of one")["street"] == {"FY2026": 1} and extra(spec, "Tax of one")["street"] == {"FY2026": 1}
    # one figure over 1.5 and all are taken as percentages: the smallest is named when it sits far below the largest
    assert extra(spec, "Growth, mixed")["street"] == {"FY2026": 0.00055, "FY2027": 0.07}
    # figures given with the row are the ones shown; a consensus line named with them is not read, and the row says so
    assert extra(spec, "Revenue (mine)")["street"] == {"FY2027": 2700.0} and "street_from" not in extra(spec, "Revenue (mine)")
    said = [w for w in spec["variance"]["warnings"] if "extra row" in w]
    assert said == [
        "extra row 'Growth of one': the Street figures given (1 at most) are read as fractions, 1 as 100%, far above the row's own (about "
        "9.125% in its recent quarters); if they are percentages, give them as fractions (0.01 for 1%)",
        "extra row 'Tax of one': the Street figures given (1 at most) are read as fractions, 1 as 100%, far above the row's own (about "
        "20% in its recent quarters); if they are percentages, give them as fractions (0.01 for 1%)",
        "extra row 'Growth, mixed': the Street figures given (7 at most) read as percentages and are taken as such (7 as 7.0%, and the "
        "smallest, 0.055, as 0.055%: if fractions and percentages are mixed in the row, give every figure as a fraction); a rate is "
        'otherwise given as a fraction, 0.055 for 5.5%, and "as_given": true keeps the figures as typed',
        "extra row 'Revenue (mine)': the figures given with the row (\"street\") are shown, so the consensus line 'Revenue' named with "
        "them is not read"], said


def test_amounts_given_for_a_rate_row_are_refused():
    data = C.company()
    ans = C.answers(data)
    row = dict(GUIDE, sub="pct_yoy", street={"FY2026": 2650.0})
    text = refusal(ans, data, row)
    assert "the Street figures given (about 2,650) read as amounts, but total_rev.pct_yoy on Income Statement holds a rate" in text, text
    assert "give the rate itself (0.055 for 5.5%)" in text and 'leave "sub" out to compare the amounts' in text, text
    text = refusal(ans, data, {"name": "Tax (guidance)", "line": "tax_rate", "street": {"FY2026": 1450.0}})
    assert "tax_rate on Income Statement holds a rate" in text and "name a line that holds amounts to compare them" in text, text
    spec, _ = C.spec_of(ans, data, rows_of(dict(row, as_given=True)))
    assert extra(spec, "Revenue growth (guidance)")["street"] == {"FY2026": 2650.0}


def test_a_row_is_looked_for_on_the_sheet_it_names_and_its_words_are_checked():
    data = C.company()
    ans = C.answers(data)
    # the $ change row of total revenue is on the Revenue Build only: on the income statement there is no such row to read
    spec, _ = C.spec_of(ans, data, rows_of({"name": "Revenue $ change", "line": "total_rev", "sub": "usd_yoy", "street": {"FY2027": 200.0}},
                                           {"name": "Revenue (other sheet)", "sheet": "Income statement", "line": "total_rev", "street": {"FY2027": 2700.0}}))
    assert not [r for r in spec["variance"]["rows"] if r["label"] in ("Revenue $ change", "Revenue (other sheet)")]
    said = [w for w in spec["variance"]["warnings"] if w.startswith("extra row")]
    assert said == ["extra row 'Revenue $ change': no model line 'total_rev.usd_yoy' on Income Statement; left out (the model has it on Revenue Build)",
                    "extra row 'Revenue (other sheet)': no model line 'total_rev' on Income statement; left out "
                    "(the model has it on Income Statement and Revenue Build)"], said
    text = refusal(ans, data, {"name": "Revenue (buyside)", "line": "total_rev", "kind": "percent", "street": {"FY2027": 2700.0}})
    assert text == 'extra row \'Revenue (buyside)\': "kind" is \'percent\'; it is "amount", "pct" or "eps", or left out to take what the model row holds'
    text = refusal(ans, data, {"name": "Revenue growth (Street)", "line": "total_rev", "sub": "pct_yoy", "street_label": "Revenue", "street_measure": "yoy"})
    assert '"street_measure" is \'yoy\'; the one measure it takes is "growth"' in text, text
    # a field that is not text is the decisions file's shape: the row is not used and the build waits
    for field, value in (("sub", ["pct_yoy"]), ("street_measure", True), ("sheet", 3), ("kind", {"is": "pct"})):
        res = C.resolve(ans, data, rows_of({**GUIDE, "sub": "pct_yoy", field: value}))
        assert C.blocking(res) == ["dec:shape"], (field, C.blocking(res))
        assert f'variance_tab.extra_rows, entry 1 ("{field}" is a name or words in quotes)' in C.items(res)["dec:shape"]["text"], C.items(res)["dec:shape"]
        try:                                                                     # and the build refuses it in words, should it get that far
            build_spec(dict(C.resolve(ans, data)["inputs"], variance_tab={"extra_rows": [{**GUIDE, "sub": "pct_yoy", field: value}]}), data)
        except DecisionError as e:
            assert str(e) == f'variance_tab: extra row 1: "{field}" is given as text in quotes', e
        else:
            raise AssertionError(f"{field} given as {value!r} was built")


def margins_that_move() -> dict:
    """The company with a gross margin that climbs a little every quarter, so that the incremental margin changes by
    a hundred basis points and more from year to year."""
    adj = "Income Statement (Adjusted)"

    def change(lines):
        rev = lines[(adj, "Total Revenue")]
        for label, share in (("Gross Profit", lambda i: 0.60 + 0.004 * i), ("Cost of Revenue", lambda i: 0.40 - 0.004 * i)):
            vals = {q: round(share(i) * rev[q], 4) for i, q in enumerate(C.QUARTERS)}
            for y in C.YEARS:
                vals[f"FY{y}"] = round(sum(vals[q] for q in C.QUARTERS if C._year_of(q) == y), 4)
            lines[(adj, label)] = vals
    return C.company(change)


def test_a_line_is_growth_by_its_name_or_its_id_and_the_change_of_a_ratio_is_not():
    data = C.company()
    ans = C.answers(data)
    grow = {"street_label": "Revenue", "street_measure": "growth", "sheet": "Revenue Build"}

    def taken(lid: str, label: str) -> bool:
        line = {"revenue_tree_add": [{"id": lid, "label": label, "parent": "", "kind": "kpi", "format": "pct"}]}
        res = C.resolve(ans, data, dict(line, **rows_of(dict(grow, name=label + " (Street)", line=lid))))
        if C.blocking(res):
            text = C.items(res)["vrow:spec"]["text"]
            assert C.blocking(res) == ["vrow:spec"] and f"{lid} on Revenue Build holds a rate of its own ({label}) whose name does not say growth" in text, text
        return not C.blocking(res)

    # the id says it as well as the label does (an underscore reads as a space), and "growth" says it whatever else the name holds
    for lid, label in (("rev_chg", "Core revenue"), ("organic_yoy", "Organic"), ("underlying", "Underlying Y-o-Y"),
                       ("like_for_like", "Like for like, year over year"), ("organic_growth_rate", "Organic growth rate")):
        assert taken(lid, label), (lid, label)
    # the change of a ratio is not growth in an amount
    for lid, label in (("gm_move", "Gross margin change"), ("tax_move", "Tax rate change"), ("margin_bps", "Margin change (bps)"),
                       ("mix_pts", "Mix y/y (pts)"), ("attach", "Attach rate")):
        assert not taken(lid, label), (lid, label)


def test_points_given_for_basis_points_and_rates_mixed_with_them_are_said():
    data = margins_that_move()
    ans = C.answers(data)
    row = {"sheet": "Margin Build", "line": "gp_total_inc_gm", "sub": "bps_yoy"}
    spec, _ = C.spec_of(ans, data, rows_of(dict(row, name="Points", street={"FY2027": 1.2, "FY2028": 2.0}),
                                           dict(row, name="Mixed", street={"FY2027": 120, "FY2028": 0.012}),
                                           dict(row, name="Fine", street={"FY2027": 120, "FY2028": -50}),
                                           dict(row, name="Kept", street={"FY2027": 1.2, "FY2028": 2.0}, as_given=True)))
    # the figures are shown as they were given: the warning says what they were read as
    assert extra(spec, "Points")["street"] == {"FY2027": 1.2, "FY2028": 2.0} and extra(spec, "Mixed")["street"] == {"FY2027": 120, "FY2028": 0.012}
    said = [w for w in spec["variance"]["warnings"] if "extra row" in w]
    assert said == [
        "extra row 'Points': the Street figures given (2 at most) are read as basis points, far below the row's own (about 155 bps in its "
        "recent quarters); if they are percentage points, give them in basis points (120 for 1.2 points)",
        "extra row 'Mixed': the Street figures given (120 at most) are read as basis points, and the smallest, 0.012, as 0.012 bps: if rates "
        "and basis points are mixed in the row, give every figure in basis points (120 for 1.2 points)"], said


def test_the_build_notes_get_the_warnings_without_the_words_of_the_decisions():
    from fmb.build_notes import compose
    data = C.company()
    ans = C.answers(data)
    growth = {"line": "total_rev", "sub": "pct_yoy"}
    spec, _ = C.spec_of(ans, data, rows_of(dict(growth, name="Growth of one", street={"FY2026": 1}),
                                           dict(growth, name="Growth, mixed", street={"FY2026": 0.055, "FY2027": 7}),
                                           {"name": "Revenue (mine)", "line": "total_rev", "street": {"FY2027": 2700.0}, "street_label": "Revenue"},
                                           {"name": "Not there", "line": "nope", "sub": "pct_yoy", "street": {"FY2027": 0.05}}))
    var = spec["variance"]
    assert len(var["for_notes"]) == len(var["warnings"])                 # one for one, in the same order
    assert "extra row 'Not there': no model line 'nope.pct_yoy' on Income Statement; left out" in var["warnings"], var["warnings"]
    notes = [w for w in var["for_notes"] if "extra row" in w]
    assert notes == [
        "extra row 'Growth of one': the Street figures given (1 at most) are read as fractions, 1 as 100%, far above the row's own (about "
        "9.125% in its recent quarters); if they are percentages, they are a hundred times too large",
        "extra row 'Growth, mixed': the Street figures given (7 at most) read as percentages and are taken as such (7 as 7.0%, and the "
        "smallest, 0.055, as 0.055%: if fractions and percentages are mixed in the row, give every figure as a fraction)",
        "extra row 'Revenue (mine)': the figures given with the row are shown, so the consensus line 'Revenue' named with them is not read",
        "extra row 'Not there': the model has no such row on Income Statement, so the row was left out"], notes
    assert not [w for w in var["for_notes"] if '"street"' in w or "as_given" in w or "nope" in w], var["for_notes"]
    # a warning that says nothing of how the decisions are written is the same in both
    assert [w for w in var["warnings"] if "extra row" not in w] == [w for w in var["for_notes"] if "extra row" not in w]

    def texts(obj):
        if isinstance(obj, str):
            yield obj
        elif isinstance(obj, dict):
            for v in obj.values():
                yield from texts(v)
        elif isinstance(obj, (list, tuple)):
            for v in obj:
                yield from texts(v)

    # the notes show those words, and a spec written before they were kept still shows its warnings
    printed = " ".join(texts(compose(spec, date="2026-12-05")))
    assert "they are a hundred times too large" in printed and "figures given with the row are shown" in printed, printed[:400]
    assert '"street"' not in printed and "as_given" not in printed, [t for t in texts(compose(spec, date="2026-12-05")) if "as_given" in t or '"street"' in t]
    assert "the model has no such row on Income Statement" in printed and "nope.pct_yoy" not in printed      # no id of a line in the notes
    older = dict(spec, variance={k: v for k, v in var.items() if k != "for_notes"})
    assert "give them as fractions (0.01 for 1%)" in " ".join(texts(compose(older, date="2026-12-05")))


def test_a_formula_line_is_a_balance_or_a_flow_by_what_it_adds_and_takes_away():
    from fmb.spec_builder import _year_kinds
    L = lambda **kw: {"line": kw}                                              # noqa: E731
    sheets = {"CF": [L(id="net_change", fy="sum"), L(id="capex", fy="sum"), L(id="beg_cash", fy="first"),
                     L(id="end_cash", fy="formula", dsl="={net_change}+{beg_cash}"),          # the start plus the flows: the end
                     L(id="change", fy="formula", dsl="={end_cash}-{beg_cash}"),              # the end less the start: the change over the period
                     L(id="change_bs", fy="formula", dsl="={BS!cash} - {beg_cash}"),
                     L(id="check", fy="formula", dsl="={end_cash}-{BS!cash}"),                # two balances at the same point
                     L(id="both", fy="formula", dsl="={end_cash}+{beg_cash}"),                # neither a balance nor a change
                     L(id="fcf", fy="formula", dsl="={net_change}-{capex}"),
                     L(id="ratio", fy="formula", dsl="={net_change}/{capex}")],
              "BS": [L(id="cash", fy="last"), L(id="debt", fy="last"), L(id="avg_debt", fy="avg"),
                     L(id="net_debt", fy="formula", dsl="={debt}-{cash}"),
                     L(id="total", fy="formula", dsl="=SUM({cash}:{debt})"),
                     L(id="mixed", fy="formula", dsl="={debt}+{avg_debt}")]}
    got = {line: kind for (_, line), kind in _year_kinds(sheets).items()}
    assert got == {"net_change": "sum", "capex": "sum", "beg_cash": "level", "end_cash": "level", "change": "sum", "change_bs": "sum",
                   "check": "level", "both": None, "fcf": "sum", "ratio": None, "cash": "level", "debt": "level", "avg_debt": "level",
                   "net_debt": "level", "total": "level", "mixed": None}, got


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok", name)
    print("all passed")
