"""Whether stock compensation is one of the company's adjustments, read off its reported figures.

Run: python tests/test_adjusted_block.py   (or pytest)
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from fmb.spec_builder import sbc_added_back, tie_depreciation  # noqa: E402

Q = ["1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26", "4Q26"]


def series(vals):
    return dict(zip(Q, vals))


OP = series([200, 210, 220, 230, 240, 250, 260, 270])
SBC = series([70, 72, 74, 76, 78, 80, 82, 84])
AMORT = series([15] * 8)


def test_added_back_when_the_gap_is_about_one_quarter_of_stock_compensation():
    adj = {q: OP[q] + SBC[q] + AMORT[q] + 3 for q in Q}
    assert sbc_added_back(adj, OP, SBC, AMORT, Q) == (True, None)


def test_kept_as_an_expense_when_the_gap_is_close_to_nothing():
    adj = {q: OP[q] + AMORT[q] + 3 for q in Q}
    back, said = sbc_added_back(adj, OP, SBC, AMORT, Q)
    assert back is False
    assert "keep stock compensation as an expense" in said and "8 reported quarters" in said


def test_a_one_off_charge_in_two_quarters_does_not_swing_it():
    adj = {q: OP[q] + AMORT[q] + 3 for q in Q}
    adj["2Q25"] += 400      # a legal charge added back
    adj["3Q26"] += 150      # a restructuring quarter
    assert sbc_added_back(adj, OP, SBC, AMORT, Q)[0] is False
    adj = {q: OP[q] + SBC[q] + AMORT[q] for q in Q}
    adj["1Q26"] -= 300      # a gain taken out
    assert sbc_added_back(adj, OP, SBC, AMORT, Q)[0] is True


def test_no_amortization_line_and_negative_stock_compensation_signs():
    adj = {q: OP[q] + SBC[q] for q in Q}
    assert sbc_added_back(adj, OP, SBC, {}, Q)[0] is True
    assert sbc_added_back(adj, OP, {q: -v for q, v in SBC.items()}, {}, Q)[0] is True
    assert sbc_added_back(dict(OP), OP, SBC, {}, Q)[0] is False


def test_too_little_to_go_on_is_taken_as_added_back():
    assert sbc_added_back({}, OP, SBC, AMORT, Q) == (True, None)
    assert sbc_added_back({"4Q26": OP["4Q26"]}, OP, SBC, AMORT, Q) == (True, None)
    assert sbc_added_back({q: OP[q] for q in Q}, OP, {}, AMORT, Q) == (True, None)


def test_depreciation_that_does_not_tie_to_the_total_is_rebuilt_from_it():
    dep = {"1Q25": 69.0, "2Q25": 34.0, "3Q25": 50.0, "4Q25": 51.0, "FY2025": 204.0}
    amort = {"1Q25": 17.0, "2Q25": 17.0, "3Q25": 16.0, "4Q25": 16.0, "FY2025": 66.0}
    total = {"1Q25": 69.0, "2Q25": 68.0, "3Q25": 67.0, "4Q25": 66.0, "FY2025": 270.0}
    out, said = tie_depreciation(dep, amort, total)
    assert out == {"1Q25": 52.0, "2Q25": 51.0, "3Q25": 50.0, "4Q25": 51.0, "FY2025": 204.0}     # 3Q, 4Q and the year tie within a unit
    assert "1Q25 and 2Q25" in said and "34.0 plus 17.0" in said and "68.0" in said
    assert dep["1Q25"] == 69.0                                                                # the input is left alone


def test_depreciation_that_ties_is_left_alone():
    dep = {"1Q25": 52.0, "2Q25": 51.4}
    amort = {"1Q25": 17.0, "2Q25": 17.0}
    total = {"1Q25": 69.0, "2Q25": 68.0, "3Q25": 67.0}
    assert tie_depreciation(dep, amort, total) == (dep, None)
    assert tie_depreciation({"1Q25": 5.0}, {"1Q25": 80.0}, {"1Q25": 69.0}) == ({"1Q25": 5.0}, None)   # a total below amortization settles nothing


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
    sys.exit(1 if failed else 0)
