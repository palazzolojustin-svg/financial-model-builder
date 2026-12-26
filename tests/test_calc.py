"""The skill's own calculator (calc.py): figures Excel gave, figures worked out by hand, and where it must stop.

Run: python tests/test_calc.py   (or pytest)
"""
import json
import math
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from fmb.calc import CannotCalculate, Calculator, Error  # noqa: E402


def sheet(cells, title="S", wb=None):
    if wb is None:
        wb = Workbook()
        wb.remove(wb.active)
    ws = wb.create_sheet(title)
    for a1, v in cells.items():
        ws[a1] = v
    return wb


def values(cells, *wanted, wb=None):
    """What the cells wanted come to, an error as its code."""
    wb = sheet(cells, wb=wb)
    book = Calculator(wb).calculate()
    out = []
    for a1 in wanted:
        title, _, a1 = a1.rpartition("!")
        c = wb[title or "S"][a1]
        v = book.value(title or "S", c.row, c.column)
        out.append(v.code if isinstance(v, Error) else v)
    return out[0] if len(out) == 1 else out


def of(formula, **cells):
    return values(dict(cells, Z99=formula), "Z99")


def stopped(cells, wb=None):
    try:
        values(cells, wb=wb, *["A1"])
    except CannotCalculate as e:
        return e
    raise AssertionError("nothing stopped the calculation")


def test_the_figures_excel_gave():
    """Formulas asked of Excel once, over blanks, text, dates, errors, loops and long decimals; the answers are in calc_cases.json."""
    groups = json.loads((Path(__file__).with_name("calc_cases.json")).read_text(encoding="utf-8"))["groups"]
    n, wrong = 0, []
    for g in groups:
        wb = sheet(g["cells"])
        for at, formula, _ in g["formulas"]:
            wb["S"][at] = formula
        book = Calculator(wb).calculate()
        for at, formula, want in g["formulas"]:
            c = wb["S"][at]
            got = book.value("S", c.row, c.column)
            got = {"error": got.code} if isinstance(got, Error) else got
            number = all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in (got, want))
            n += 1
            if not (math.isclose(got, want, rel_tol=1e-12, abs_tol=0) if number else type(got) is type(want) and got == want):
                wrong.append((formula, "Excel", want, "here", got))
    assert not wrong, (len(wrong), wrong[:5])
    assert n > 2500, n


def test_the_order_of_operations():
    assert of("=-2^2") == 4.0                                    # a leading minus comes before ^
    assert of("=0-2^2") == -4.0
    assert of("=2^3^2") == 64.0                                  # left to right
    assert of("=2^-1") == 0.5
    assert of("=50%*200") == 100.0
    assert of("=10-4-3") == 3.0
    assert of("=1+2*3-8/4") == 5.0
    assert of('=1+2&"x"') == "3x"                                # & after the sums
    assert of('="a"&1=2') is False                               # and before comparisons
    assert of("=-A1%", A1=5) == -0.05


def test_blanks_text_and_true_in_sums_and_comparisons():
    assert of("=A1+1") == 1.0 and of("=A1=0") is True and of('=A1=""') is True and of("=A1") == 0.0
    assert of('="12"+1') == 13.0 and of('="x"+1') == "#VALUE!" and of("=TRUE+1") == 2.0
    assert of("=SUM(A1:A4)", A1=1, A2="5", A3=True, A4=2) == 3.0            # in a range only numbers count
    assert of("=AVERAGE(A1:A3)", A1=2, A3=4) == 3.0 and of("=AVERAGE(A1:A3)") == "#DIV/0!"
    assert of('="bull"="BULL"') is True and of('="a"<"b"') is True
    assert of('="a">99') is True and of('=TRUE>"z"') is True                # numbers, then text, then TRUE
    assert of("=0.1+0.2=0.3") is True and of("=1/3*3=1") is True


def test_errors_travel_until_something_catches_them():
    assert of("=A1+1", A1="=1/0") == "#DIV/0!"
    assert of("=SUM(A1:A2)", A1=1, A2="=NA()") == "#N/A"
    assert of("=IFERROR(A1/0,7)", A1=1) == 7.0 and of("=IFERROR(A1,7)", A1="=NA()") == 7.0
    assert of("=IF(TRUE,1,1/0)") == 1.0
    assert of('=IF(A1="Base",1,2)', A1="=1/0") == "#DIV/0!"


def test_the_functions_the_build_writes():
    casing = {"B1": "Bear", "B2": "Base", "B3": "Bull", "D1": 0.01, "D2": 0.02, "D3": 0.05, "B5": "bULL"}
    assert of("=SUMIF($B$1:$B$3,$B$5,D1:D3)", **casing) == 0.05                           # the case pick; capitals do not matter
    assert of('=SUMIF(B1:B3,"none",D1:D3)', **casing) == 0.0
    assert of("=SUMPRODUCT(A1:A2,B1:B2)", A1=2, A2=3, B1=10, B2=100) == 320.0
    assert of('=COUNTIF(A1:A3,">1")', A1=1, A2=2, A3=3) == 2.0
    assert of("=ROUND(2.5,0)") == 3.0 and of("=ROUND(-2.5,0)") == -3.0 and of("=ROUND(1.005,2)") == 1.01
    assert of("=ROUND(1250,-2)") == 1300.0
    assert of("=DATE(2024,2,29)") == 45351.0 and of("=DATE(1900,3,1)") == 61.0
    assert of("=YEARFRAC(DATE(2026,1,1),DATE(2027,7,1))") == 1.5                          # 30/360 when no basis is given
    assert of("=YEARFRAC(DATE(2026,1,1),DATE(2026,7,2),3)") == 182 / 365
    assert of("=YEARFRAC(DATE(2026,1,1),DATE(2026,7,2),2)") == 182 / 360
    assert abs(of("=NPV(0.1,110,121)") - 200.0) < 1e-12
    assert of("=INDEX(A1:C1,MATCH(5,A1:C1,0))", A1=3, B1=5, C1=8) == 5.0


def test_a_range_on_another_sheet():
    wb = sheet({"A1": 1.5, "A2": 2.5, "B1": "=A1*2"}, title="P&L 'x'")
    assert values({"A1": "=SUM('P&L ''x'''!A1:A2)+'P&L ''x'''!B1"}, "A1", wb=wb) == 7.0


def test_a_price_feed_gives_an_error_as_in_an_excel_without_it():
    assert of('=BDP("TEST US Equity","PX_LAST")') == "#NAME?"
    assert of('=IFERROR(BDP("TEST US Equity","PX_LAST"),F39)', F39=50) == 50.0
    assert of('=IFERROR(_xll.CIQ("TEST","IQ_CLOSEPRICE"),F39)', F39=50) == 50.0
    assert of('=IFERROR(FDS("TEST","P_PRICE(0)"),F39)', F39=50) == 50.0


def test_what_it_does_not_know_stops_it_and_is_named():
    e = stopped({"A1": 1, "C7": "=IRR(A1:A3)", "D8": "=A1+CUBEVALUE(1)"})
    assert e.items[0][0] == "S!C7" and "IRR" in e.items[0][1] and e.items[1][0] == "S!D8" and "CUBEVALUE" in e.items[1][1], e.items
    assert "S!C7" in str(e) and "IRR" in str(e) and "without Excel" in str(e)
    assert "NOSUCHTHING" in str(stopped({"B2": "=NOSUCHTHING(1)"}))
    assert "net_debt" in str(stopped({"B2": "=net_debt*2"}))                                 # a defined name
    assert "S!B2" in str(stopped({"B2": "='[Other.xlsx]Sheet1'!A1"}))                         # another workbook
    assert "S!B2" in str(stopped({"B2": "=SUM({1,2,3})"}))
    assert "S!B2" in str(stopped({"B2": ArrayFormula("B2:B3", "=A1:A2*2")}))
    # said even where IFERROR would have hidden it, and where Excel would not have read it
    assert "IRR" in str(stopped({"B2": "=IFERROR(IRR(A1:A3),0)"}))


def test_loops_are_found_and_their_cells_named():
    wb = sheet({"A1": "=B1+1", "B1": "=C1", "C1": "=A1", "D1": "=A1*2", "E1": 5, "F1": "=E1", "G1": "=IF(TRUE,1,G1)"})
    book = Calculator(wb).calculate()
    assert [sorted(ring) for ring in book.loops] == [["S!A1", "S!B1", "S!C1"]], book.loops
    assert book.value("S", 1, 4) is None                         # what rests on a loop has no figure
    assert book.value("S", 1, 6) == 5.0 and book.value("S", 1, 7) == 1.0          # a branch that is not read is no loop
    wb = sheet({"A1": "=A1+1"})
    assert Calculator(wb).calculate().loops == [["S!A1"]]


def test_a_long_chain_does_not_run_out_of_room():
    cells = {"A1": 1}
    cells.update({f"A{i}": f"=A{i - 1}+1" for i in range(2, 6001)})
    assert values(cells, "A6000") == 6000.0


def test_the_what_if_table():
    """One column of scenario numbers, each put into the input cell in turn, with the headers read each time."""
    wb = sheet({"A1": 0, "B1": 10, "C1": "=CHOOSE(A1+1,B1,B1*2,B1*3)",
                "D5": "=C1", "E5": "=C1+100", "C6": 1, "C7": 2})
    wb["S"]["D6"] = DataTableFormula(ref="D6:E7", dt2D=False, dtr=False, r1="A1")
    book = Calculator(wb).calculate()
    at = lambda r, c: book.value("S", r, c)
    assert [at(5, 4), at(5, 5)] == [10.0, 110.0]
    assert [at(6, 4), at(6, 5), at(7, 4), at(7, 5)] == [20.0, 120.0, 30.0, 130.0]
    assert {(r, c) for _, r, c, _ in book.results() if r in (6, 7)} == {(6, 4), (6, 5), (7, 4), (7, 5)}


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
