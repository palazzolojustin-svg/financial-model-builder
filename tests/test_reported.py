"""Which quarters count as reported, what a line takes for a quarter its printout still estimates,
figures the decisions give for a data line, lines the decisions add to a tree, and a quarterly
driver filled from history the data has by year only.

Run: python tests/test_reported.py   (or pytest)
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from fmb import fill  # noqa: E402
from fmb import parse_data as P  # noqa: E402
from fmb.inputs_page import _with_added  # noqa: E402
from fmb.periods import PeriodAxis  # noqa: E402
from fmb.spec_builder import DataView  # noqa: E402


def parsed(name, source, periods, lines):
    """A parsed file. periods: {pid: True for an estimate column, False for a reported one};
    lines: (label, {pid: value}) or (label, section, {pid: value})."""
    out = []
    for l in lines:
        label, section, values = l if len(l) == 3 else (l[0], "", l[1])
        out.append({"label": label, "section": section, "source": source, "file": name, "values": dict(values),
                    "est": {pid: periods[pid] for pid in values}})
    return {"source": source, "_file": name, "periods": {pid: {"end": None, "estimate": e} for pid, e in periods.items()},
            "lines": out, "ticker": "TEST", "currency": "USD", "fy_end_month": 12}


def printout():
    """A consensus printout taken before 3Q26 was reported."""
    return parsed("TEST_Consensus.md", "bloomberg_md", {"1Q26": False, "2Q26": False, "3Q26": True, "4Q26": True}, [
        ("Revenue", {"1Q26": 1000.0, "2Q26": 1100.0, "3Q26": 1150.0, "4Q26": 1200.0}),
        ("Gross Profit", {"1Q26": 650.0, "2Q26": 700.0, "3Q26": 784.0, "4Q26": 800.0}),
        ("Operating Income", {"1Q26": 200.0, "2Q26": 220.0, "3Q26": 240.0, "4Q26": 260.0}),
        ("Cash & Cash Equivalents", "Balance Sheet", {"1Q26": 500.0, "2Q26": 520.0})])


def annual_export():
    """An annual export with the latest balance sheet beside it: 3Q26 appears, as a balance-sheet date only."""
    return parsed("financials.xls", "capiq", {"FY2025": False, "3Q26": False}, [
        ("Revenue", "Income Statement", {"FY2025": 4300.0}),
        ("Cash And Equivalents", "Balance Sheet", {"FY2025": 480.0, "3Q26": 530.0})])


def test_a_balance_sheet_date_alone_does_not_make_a_quarter_reported():
    data = P.merge([annual_export(), printout()])
    assert data["periods"]["3Q26"]["estimate"] is True
    assert data["last_actual_quarter"] == "2Q26" and data["held_back"] == ["3Q26"]
    assert any("financials.xls" in w and "3Q26" in w and "stays an estimate" in w for w in data["warnings"]), data["warnings"]
    assert P.stale_periods(data) == []


def test_a_quarter_one_file_reports_with_revenue_is_reported():
    tenq = parsed("tenq.csv", "grid", {"3Q26": False}, [("Revenue", {"3Q26": 1162.0}), ("Gross Profit", {"3Q26": 790.0})])
    data = P.merge([annual_export(), printout(), tenq])
    assert data["periods"]["3Q26"]["estimate"] is False
    assert data["last_actual_quarter"] == "3Q26" and "held_back" not in data
    assert P.stale_periods(data) == ["3Q26"]                               # the printout still carries it as an estimate
    assert P.estimate_only(data, "Revenue") == [] and P.estimate_only(data, "Gross Profit") == []
    assert P.estimate_only(data, "Operating Income") == ["3Q26"]           # only the old printout has this line
    assert P.series(data, "Revenue")["3Q26"] == 1162.0                     # a reported figure beats Bloomberg's estimate
    assert P.series(data, "Revenue")["4Q26"] == 1200.0


def test_with_no_reported_revenue_anywhere_nothing_is_held_back():
    bs_only = parsed("bs.md", "bloomberg_md", {"1Q26": False, "2Q26": True}, [("Total Assets", {"1Q26": 9000.0, "2Q26": 9100.0})])
    newer = parsed("bs2.csv", "grid", {"2Q26": False}, [("Total Assets", {"2Q26": 9150.0})])
    data = P.merge([bs_only, newer])
    assert data["periods"]["2Q26"]["estimate"] is False and "held_back" not in data


def test_a_stale_line_takes_the_reported_figure_from_another_export_or_is_listed():
    tenq = parsed("tenq.csv", "grid", {"3Q26": False}, [("Revenue", {"3Q26": 1162.0}), ("Gross Profit", {"3Q26": 790.0})])
    data = P.merge([printout(), tenq])
    dv = DataView(data)
    assert dv.series("Gross Profit")["3Q26"] == 790.0 and not dv.stale
    took = dv.used["gross profit|"]["from"]
    assert took[("grid", "tenq.csv")] == {"3Q26"} and "3Q26" not in took[("bloomberg_md", "TEST_Consensus.md")]
    assert dv.series("Operating Income")["3Q26"] == 240.0                  # nothing better: the estimate stays, and is remembered
    assert dv.stale == {"operating income|": {"label": "Operating Income", "section": "", "pids": {"3Q26"}}}


def test_a_figure_the_decisions_give_for_a_data_line():
    tenq = parsed("tenq.csv", "grid", {"3Q26": False}, [("Revenue", {"3Q26": 1162.0})])
    data = P.merge([printout(), tenq])
    dv = DataView(data, fixes={"Operating Income": {"3Q26": 251.0, "_from": "the 10-Q"}, "Gross Profit|": {"3Q26": 788.0, "9Z99": 1.0, "4Q26": "n/a"}})
    assert dv.series("Operating Income")["3Q26"] == 251.0 and dv.series("Operating Income")["2Q26"] == 220.0
    assert dv.series("Gross Profit")["3Q26"] == 788.0 and dv.series("Gross Profit")["4Q26"] == 800.0      # what is not a period or a number is ignored
    assert not dv.stale
    assert dv.used["operating income|"]["from"][(P.GIVEN, "the 10-Q")] == {"3Q26"}
    assert P.source_name(P.GIVEN) == "Given during the build"


def test_lines_the_decisions_add_to_a_tree():
    rows = [{"id": "total", "label": "Total", "parent": ""}, {"id": "prod", "label": "Product", "parent": "total"},
            {"id": "svc", "label": "Service", "parent": "total"}, {"id": "memo", "label": "Memo", "parent": ""}]
    out = _with_added(rows, [{"id": "svc", "label": "Service & Other"},                    # same id: the line is replaced, in place
                             {"id": "lic", "label": "Licences", "parent": "total"},         # new: after its parent's last child
                             {"id": "kpi", "label": "Units", "parent": ""},                 # no parent: at the end
                             {"label": "no id"}, "not a line"])
    assert [r["id"] for r in out] == ["total", "prod", "svc", "lic", "memo", "kpi"]
    assert out[2]["label"] == "Service & Other" and out[2]["parent"] == "total"
    assert [r["label"] for r in rows] == ["Total", "Product", "Service", "Memo"]            # the proposal itself is untouched
    assert _with_added(rows, None) == rows


def test_a_quarterly_driver_filled_from_history_the_data_has_by_year_only():
    axis = PeriodAxis.build("1Q25", "2Q26", "4Q27", [], annual_hist_years=[2023, 2024])
    DATA = {"interest_expense": {"FY2023": -72.0, "FY2024": -80.0}, "tax_rate": {"FY2024": 0.2}, "shares_dil": {"FY2024": 160.0},
            "deferred_rev": {"FY2024": 300.0}, "dep": {"1Q26": 50.0, "2Q26": 54.0, "FY2024": 400.0}, "capex": {}}
    history = {"total_rev": {"FY2024": 4000.0}}
    f = fill.Filler({"lines": [], "periods": {}}, None, axis, ["Base"], DATA, [], [], history, lambda s: s)
    v, words = f.from_history({"id": "interest_expense", "fmt": "amount"})
    assert v == -20.0 and "a quarter of the FY2024 figure" in words, (v, words)             # a flow: a quarter of the year
    v, words = f.from_history({"id": "tax_rate", "fmt": "pct_plain"})
    assert v == 0.2 and "the FY2024 level" in words                                         # a rate: the year's own level
    assert f.from_history({"id": "shares_dil", "fmt": "amount"})[0] == 160.0                # a share count: likewise
    assert f.from_history({"id": "defrev_pct", "fmt": "pct_plain"})[0] is None              # a balance ratio needs the reported balance
    assert f.from_history({"id": "dep", "fmt": "amount"})[0] == 54.0                        # quarterly history comes first
    assert f.from_history({"id": "capex", "fmt": "amount"}) == (None, "no reported history to go on")


def test_figures_printed_without_their_decimal_point_reach_the_build_notes():
    from fmb.spec_builder import decimal_points

    class View:
        used = {"stock-based compensation|": {"label": "Stock-Based Compensation", "section": ""},
                "goodwill|balance sheet": {"label": "Goodwill", "section": "Balance Sheet"}}

    data = {"corrections": [{"file": "a.md", "label": "Stock-Based Compensation", "period": "1Q25", "was": 7300.0, "now": 73.0},
                            {"file": "a.md", "label": "Stock-Based Compensation", "period": "2Q25", "was": 6900.0, "now": 69.0},
                            {"file": "a.md", "label": "Other Assets", "period": "1Q25", "was": 37300.0, "now": 373.0}],   # not a line the model reads
            "unresolved_suspects": [{"file": "b.md", "label": "Goodwill", "period": p, "value": 128400.0} for p in ("4Q26", "3Q26", "1Q27", "2Q27")]}
    out = decimal_points(data, View())
    assert len(out) == 2, out
    assert "Stock-Based Compensation (2 figures; 7,300 read as 73 in 1Q25)" in out[0] and "Other Assets" not in out[0], out[0]
    assert "Goodwill in 3Q26 to 2Q27 (128,400)" in out[1], out[1]
    assert decimal_points({}, View()) == [] and decimal_points(data, object()) == []


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok", name)
    print("all passed")
