"""How blank driver cells are filled when a rule is given for them: a rule that stops at a period
("consensus through 2027, then flat"), a rule that speaks for annual-only years too, and a rule off
the history of a driver of the builds (the growth its line showed, the margin its line ran at).

Run: python tests/test_fill_rules.py   (or pytest)
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import small_company as C  # noqa: E402
from fmb.inputs_page import decisions_in_model_periods, read_instruction, rule_words  # noqa: E402

GROWTH = 1.02 ** 4 - 1          # what Product grows year on year in every reported quarter of the made-up company
QUARTERS_28 = ("1Q28", "2Q28", "3Q28", "4Q28")


def faster_in_2028(lines):
    """Consensus has both segments 10% higher in 2028, so a figure taken from consensus there is not the one held from 2027."""
    for label in ("Product", "Service"):
        vals = lines[("Segment Revenue", label)]
        for pid in QUARTERS_28 + ("FY2028",):
            vals[pid] *= 1.10


def filled(decisions, change=faster_in_2028, **setup):
    data = C.company(change)
    spec, _ = C.spec_of(C.answers(data, **setup), data, decisions)
    rows = {d["id"]: d["values"] for d in spec["drivers"]}
    said = {}
    for e in spec["fill_log"]:
        for pid in e["periods"]:
            said[(e["driver"], e["case"], pid)] = (e["how"], e["detail"])
    return rows, said


def close(a, b, tol=1e-9):
    return abs(a - b) < tol


def test_consensus_through_a_year_then_held():
    rows, said = filled({"driver_fill": {"product_g": {"base": {"from": "consensus", "through": "FY2027", "then": {"from": "hold"}}}}})
    base = rows["product_g"]["Base"]
    assert said[("product_g", "Base", "4Q27")][0] == "consensus" and close(base["4Q27"], GROWTH, 1e-6)
    for pid in QUARTERS_28:
        assert said[("product_g", "Base", pid)] == ("rule", "held at the level of the period before"), said[("product_g", "Base", pid)]
        assert base[pid] == base["4Q27"]
    for pid in ("FY2029", "FY2030"):
        assert said[("product_g", "Base", pid)] == ("rule", "held at the prior year's level") and close(base[pid], base["4Q27"])
    # without the cut-off the same quarters follow consensus, which has 2028 well above the 2027 rate
    rows, said = filled({})
    assert said[("product_g", "Base", "1Q28")][0] == "consensus" and close(rows["product_g"]["Base"]["1Q28"], (1 + GROWTH) * 1.10 - 1, 1e-6)


def test_a_rule_that_stops_at_a_quarter():
    rows, said = filled({"driver_fill": {"product_g": {"base": {"from": "consensus", "through": "2Q27", "then": {"from": "flat", "value": 0.05}}}}})
    base = rows["product_g"]["Base"]
    assert said[("product_g", "Base", "2Q27")][0] == "consensus" and close(base["2Q27"], GROWTH, 1e-6)
    assert [base[p] for p in ("3Q27", "4Q27", "1Q28", "4Q28", "FY2029", "FY2030")] == [0.05] * 6           # a rate is the same for a year carried by year only
    # a period before the cut-off that consensus has nothing for still takes what comes after
    def no_2026(lines):
        for pid in ("3Q26", "4Q26", "FY2026"):
            lines[("Segment Revenue", "Product")].pop(pid)
    rows, said = filled({"driver_fill": {"product_g": {"base": {"from": "consensus", "through": "FY2027", "then": {"from": "flat", "value": 0.05}}}}}, no_2026)
    assert rows["product_g"]["Base"]["3Q26"] == 0.05 and said[("product_g", "Base", "3Q26")][0] == "rule"


def test_the_cut_off_however_it_is_written():
    out, unread = decisions_in_model_periods({"driver_fill": {"a": {"base": {"from": "consensus", "through": "FY27E", "then": {"from": "hold"}}},
                                                               "b": {"base": {"from": "consensus", "through": "Q4 2027", "then": {"from": "hold"}}},
                                                               "c": {"base": {"from": "consensus", "through": "next spring", "then": {"from": "hold"}}}}})
    assert out["driver_fill"]["a"]["base"]["through"] == "FY2027" and out["driver_fill"]["b"]["base"]["through"] == "4Q27"
    assert len(unread) == 1 and "next spring" in unread[0] and "c" in unread[0], unread


def test_the_words_for_a_rule_that_stops():
    assert read_instruction("consensus through 2027, then flat", "%") == {"base": {"from": "consensus", "through": "FY2027", "then": {"from": "hold"}}}
    assert read_instruction("Bloomberg consensus until 4Q27, then hold flat", "%") == {"base": {"from": "consensus", "through": "4Q27", "then": {"from": "hold"}}}
    assert read_instruction("consensus through the end of 2028 then flat", "%") == {"base": {"from": "consensus", "through": "FY2028", "then": {"from": "hold"}}}
    assert read_instruction("use consensus, then hold flat", "%") == {"base": {"from": "consensus", "then": {"from": "hold"}}}       # no period named: no cut-off
    assert read_instruction("consensus through next spring, then flat", "%") is None                     # a cut-off that is not a period is not guessed
    words = rule_words({"base": {"from": "consensus", "through": "FY2027", "then": {"from": "hold"}}})
    assert "through FY2027" in words and "held" in words, words


def test_a_figure_for_every_quarter_is_four_of_them_for_a_year():
    rows, said = filled({"driver_fill": {"capex": {"base": {"from": "flat", "value": -30}}, "buybacks": {"base": {"from": "zero"}},
                                         "shares_dil": {"base": {"from": "flat", "value": 102}}, "tax_rate": {"base": {"from": "flat", "value": 0.21}},
                                         "dep": {"base": {"from": "last_actual"}}}})
    capex = rows["capex"]["Active"]
    assert capex["4Q28"] == -30 and capex["FY2029"] == -120 and capex["FY2030"] == -120            # an amount: four quarters of it
    assert said[("capex", "Active", "FY2029")] == ("rule", "one figure across the blank periods")
    assert rows["buybacks"]["Active"]["FY2029"] == 0 and rows["buybacks"]["Active"]["3Q26"] == 0
    assert rows["shares_dil"]["Active"]["FY2029"] == 102                                            # a share count is a level, not a flow
    assert rows["tax_rate"]["Active"]["FY2030"] == 0.21                                             # so is a rate
    dep = rows["dep"]["Active"]
    assert said[("dep", "Active", "3Q26")] == ("history", "the last reported quarter, held flat")
    assert close(dep["FY2029"], 4 * dep["3Q26"]) and dep["3Q26"] == dep["4Q28"]


def test_held_flat_reaches_the_annual_only_years():
    rows, said = filled({"driver_fill": {"capex": {"base": {"from": "hold"}}, "gm_pct": {"base": {"from": "hold"}}}})
    capex = rows["capex"]["Active"]
    assert capex["3Q26"] == capex["4Q28"] and close(capex["FY2029"], 4 * capex["4Q28"]) and close(capex["FY2030"], capex["FY2029"])
    assert said[("capex", "Active", "FY2029")] == ("rule", "held at the prior year's level")
    gm = rows["gm_pct"]["Base"]
    assert close(gm["3Q26"], 0.60, 1e-6) and gm["4Q28"] == gm["3Q26"] and close(gm["FY2030"], 0.60, 1e-6)      # the margin the line ran at, held
    assert said[("gm_pct", "Base", "3Q26")] == ("rule", "held at the level of the period before")


def test_a_rule_off_the_history_of_a_driver_of_the_builds():
    rows, said = filled({"driver_fill": {"service_g": {"base": {"from": "avg4"}}, "product_g": {"base": {"from": "last_actual"}},
                                         "sga_pct": {"base": {"from": "median4"}}}})
    service = rows["service_g"]["Base"]
    assert said[("service_g", "Base", "1Q28")] == ("history", "the average of the last 4 reported quarters")
    assert all(close(service[p], 1.03 ** 4 - 1, 1e-6) for p in ("3Q26", "1Q28", "FY2029", "FY2030")), service      # not the consensus for 2028
    product = rows["product_g"]["Base"]
    assert said[("product_g", "Base", "4Q28")] == ("history", "the last reported quarter, held flat") and close(product["4Q28"], GROWTH, 1e-6)
    assert said[("sga_pct", "Base", "FY2029")] == ("history", "the median of the last 4 reported quarters")
    assert close(rows["sga_pct"]["Base"]["FY2029"], 0.22, 1e-6)                                     # the share of revenue the cost line ran at


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok", name)
    print("all passed")
