"""The plain-English boxes on the inputs page: what is read without help, and what is left open.

Run: python tests/test_read_words.py   (or pytest)
A wording the reader does not fully understand must come back as None, never as a guess.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from fmb.inputs_page import read_instruction, read_source, rule_words  # noqa: E402


def close(a, b):
    return abs(a - b) < 1e-9


def test_case_spreads_in_words():
    r = read_instruction("Bear 3 points below Base, Bull 2 points above, Disaster 6 below, Blowout 4 above", "%")
    off = r["cases"]["offsets"]
    assert close(off["Bear"], -0.03) and close(off["Bull"], 0.02) and close(off["Disaster"], -0.06) and close(off["Blowout"], 0.04)
    assert "base" not in r
    r = read_instruction("Bear -3, Bull +2", "%")
    assert close(r["cases"]["offsets"]["Bear"], -0.03) and close(r["cases"]["offsets"]["Bull"], 0.02)
    r = read_instruction("Bear 2.5 pts below, Bull 1.5 pts above.", "%")
    assert close(r["cases"]["offsets"]["Bear"], -0.025) and close(r["cases"]["offsets"]["Bull"], 0.015)
    r = read_instruction("Bear 50 bps below base and Bull 50 bps above base", "%")
    assert close(r["cases"]["offsets"]["Bear"], -0.005) and close(r["cases"]["offsets"]["Bull"], 0.005)
    r = read_instruction("Bear 20 below, Bull 20 above", "amount")                  # an amount driver: the spread is in its own units
    assert r["cases"]["offsets"] == {"Bear": -20.0, "Bull": 20.0}


def test_steps_and_same():
    assert close(read_instruction("cases 100 bps apart", "%")["cases"]["step"], 0.01)
    assert close(read_instruction("cases 1.5 points apart", "%")["cases"]["step"], 0.015)
    assert read_instruction("all cases the same", "%") == {"cases": {"same_as_base": True}}


def test_where_the_blanks_come_from():
    assert read_instruction("consensus", "%") == {"base": {"from": "consensus"}}
    assert read_instruction("Use Bloomberg consensus for the rest.", "%") == {"base": {"from": "consensus"}}
    assert read_instruction("hold flat", "%") == {"base": {"from": "hold"}}
    assert read_instruction("Hold the last typed level.", "%") == {"base": {"from": "hold"}}
    assert read_instruction("consensus through 2028, then flat", "%") == {"base": {"from": "consensus", "through": "FY2028", "then": {"from": "hold"}}}
    assert read_instruction("use consensus, then hold flat", "%") == {"base": {"from": "consensus", "then": {"from": "hold"}}}
    assert read_instruction("same as last year", "amount") == {"base": {"from": "prior_year"}}


def test_both_parts_together():
    r = read_instruction("hold the last typed level; cases 100 bps apart", "%")
    assert r["base"] == {"from": "hold"} and close(r["cases"]["step"], 0.01)
    r = read_instruction("keep it flat and all cases the same", "%")
    assert r == {"base": {"from": "hold"}, "cases": {"same_as_base": True}}
    assert "held" in rule_words(r) and "same as Base" in rule_words(r)


def test_anything_else_is_left_open():
    for words in ("grow 5% a year after 2027", "flat at 68%", "ramp to 70% by 2028", "y/y growth of 5%", "Bear 3 points below and then some",
                  "in line with guidance", "Bear - 3 points below", "half of last year's step-up", "Bear 3 Bull 2"):
        assert read_instruction(words, "%") is None, words
    assert read_instruction("", "%") is None


def test_three_cases_only_know_their_own_names():
    three = ["Bear", "Base", "Bull"]
    assert read_instruction("Bear 2 points below, Bull 2 above", "%", three)["cases"]["offsets"].keys() == {"Bear", "Bull"}
    assert read_instruction("Disaster 5 below", "%", three) is None


def test_statement_boxes():
    assert read_source("Bloomberg consensus", "amount") == {"from": "consensus"}
    assert read_source("", "amount") == {"from": "consensus"}
    assert read_source("Zero", "amount") == {"from": "flat", "value": 0.0}
    assert read_source("Recent history", "%") == {"from": "history"}
    assert read_source("21%", "%") == {"from": "flat", "value": 0.21}
    assert read_source("21% a year", "%") == {"from": "flat", "value": 0.21}
    assert read_source("150 a quarter", "amount") == {"from": "flat", "value": 150.0}
    assert read_source("600 a year", "amount") == {"from": "flat", "value": 150.0}
    assert read_source("guide to 3% of revenue", "%") is None
    assert read_source("in line with the 10-K", "amount") is None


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
