"""A calculator for the workbooks this skill builds, for a computer that has no Excel.

It reads the formulas of an openpyxl workbook and works out every one of them the way Excel does:
the same order of operations (a leading minus before ^), blanks, text and TRUE/FALSE in sums and
comparisons, error values that travel, comparisons at fifteen digits, dates with Excel's 29 February
1900, and the what-if table of the Variance tab. The rules were each measured in Excel; the figures
are kept in tests/calc_cases.json.

What it does not know it does not guess. A function, a name or a piece of syntax outside the list
below stops the calculation with CannotCalculate, which names the cell and the thing it met.
A price-feed call (BDP, CIQ, FDS) gives #NAME?, as it does in Excel without the feed.

    book = Calculator(load_workbook("model.xlsx"))
    book.calculate()
    book.value("Tearsheet", 39, 4)      # number, text, True/False, an Error, or None for a blank cell
    book.loops                          # circular references, as lists of cells
"""
from __future__ import annotations

import datetime as dt
import math
import re
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal
from functools import lru_cache
from typing import Dict, List, Optional, Tuple

from openpyxl.formula import Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from .styles import NEWER_FUNCTIONS

MAX_ROW, MAX_COL = 1048576, 16384
MAX_DATE = 2958465                                   # 31 December 9999


class CannotCalculate(Exception):
    """Something here is outside what this calculator knows. `items` holds (cell, what was met)."""

    def __init__(self, items: List[Tuple[str, str]]):
        self.items = items
        shown = "; ".join(f"{cell}: {what}" for cell, what in items[:12])
        more = f"; and {len(items) - 12} more" if len(items) > 12 else ""
        super().__init__(f"cannot be calculated without Excel - {shown}{more}")


class Error:
    """An Excel error value. There is one object for each, so `is` compares them."""
    __slots__ = ("code",)

    def __init__(self, code: str):
        self.code = code

    def __repr__(self):
        return self.code


ERRORS = {c: Error(c) for c in ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")}
NULL, DIV0, VALUE, REF, NAME, NUM, NA = ERRORS.values()


class _Stop(Exception):
    """Raised while a formula is worked out; the cell is added where it is caught."""


class _Travels(Exception):
    """An error value met where a number or a text was needed: it becomes the result."""

    def __init__(self, error: Error):
        self.error = error


class _Need(Exception):
    """The formula needs a cell that has not been worked out yet."""

    def __init__(self, key):
        self.key = key


class _OnLoop(Exception):
    """The formula rests on a circular reference, so it has no value."""


class _Missing:
    """An argument left empty between two commas: IF(A1,,2)."""


MISSING = _Missing()
LOOP = object()                                      # the remembered "value" of a cell on, or resting on, a loop
_NOT_YET = object()


class Ref:
    """A block of cells. Kept as a block until a value is needed, as OFFSET, ROWS and SUMIF need the block."""
    __slots__ = ("sheet", "r1", "c1", "r2", "c2")

    def __init__(self, sheet, r1, c1, r2, c2):
        self.sheet, self.r1, self.c1, self.r2, self.c2 = sheet, r1, c1, r2, c2

    @property
    def rows(self):
        return self.r2 - self.r1 + 1

    @property
    def cols(self):
        return self.c2 - self.c1 + 1

    @property
    def single(self):
        return self.r1 == self.r2 and self.c1 == self.c2


class Grid:
    """Values worked out over a block (inside SUMPRODUCT, for one), as a list of rows."""
    __slots__ = ("data",)

    def __init__(self, data):
        self.data = data

    @property
    def rows(self):
        return len(self.data)

    @property
    def cols(self):
        return len(self.data[0])


# ------------------------------------------------------------------ reading a formula

_COMPARE = {"=", "<", ">", "<=", ">=", "<>"}
_POWER_OF = {**{o: 1 for o in _COMPARE}, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}
_SHEET = re.compile(r"^(?:'((?:[^']|'')+)'|([^'!\s]+))!(.+)$", re.S)
_CELL = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$")
_COLS = re.compile(r"^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$")
_ROWS = re.compile(r"^\$?(\d{1,7}):\$?(\d{1,7})$")
# the calls of the price add-ins; without the add-in Excel shows #NAME?, whatever they are asked for
_FEED = re.compile(r"^(?:_XLL\..+|BDP|BDH|BDS|BQL|CIQ[A-Z]*|FDS[A-Z]*)$")


def _reference(text: str):
    """The block a reference names, as (sheet or None, r1, c1, r2, c2); None when it is not a reference."""
    sheet, rest = None, text
    m = _SHEET.match(text)
    if m:
        sheet = m.group(1).replace("''", "'") if m.group(1) is not None else m.group(2)
        rest = m.group(3)
        if "[" in sheet or (m.group(1) is None and ":" in sheet):
            return None
    m = _CELL.match(rest)
    if m:
        c1, r1 = column_index_from_string(m.group(1).upper()), int(m.group(2))
        c2, r2 = (column_index_from_string(m.group(3).upper()), int(m.group(4))) if m.group(3) else (c1, r1)
    elif _COLS.match(rest):
        m = _COLS.match(rest)
        c1, c2, r1, r2 = column_index_from_string(m.group(1).upper()), column_index_from_string(m.group(2).upper()), 1, MAX_ROW
    elif _ROWS.match(rest):
        m = _ROWS.match(rest)
        r1, r2, c1, c2 = int(m.group(1)), int(m.group(2)), 1, MAX_COL
    else:
        return None
    r1, r2, c1, c2 = min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)
    return (sheet, r1, c1, r2, c2) if r1 >= 1 and r2 <= MAX_ROW and c2 <= MAX_COL else None


def _typed_number(text: str) -> float:
    """Excel keeps fifteen digits of a number typed into a formula and drops the rest."""
    d = Decimal(text)
    if d == 0:
        return 0.0
    return float(d.quantize(Decimal(1).scaleb(d.adjusted() - 14), rounding=ROUND_DOWN)) if len(d.as_tuple().digits) > 15 else float(d)


class _Parser:
    def __init__(self, formula: str):
        items = Tokenizer(formula).items
        # a space is only layout, except between two references, where it asks for their overlap;
        # two operands in a row are caught below, so it can go
        self.toks = [t for t in items if t.type != "WHITE-SPACE"]
        self.i = 0

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else None

    def take(self):
        t = self.peek()
        if t is None:
            raise _Stop("a formula that breaks off")
        self.i += 1
        return t

    def whole(self):
        node = self.expression(1)
        if self.peek() is not None:
            raise _Stop(f"formula syntax at {self.peek().value!r}")
        return node

    def expression(self, floor: int):
        left = self.operand()
        while True:
            t = self.peek()
            if t is None or t.type != "OPERATOR-INFIX":
                return left
            power = _POWER_OF.get(t.value)
            if power is None:
                raise _Stop(f"operator {t.value!r}")
            if power < floor:
                return left
            self.i += 1
            left = ("op", t.value, left, self.expression(power + 1))         # every operator, ^ too, works from the left

    def operand(self):
        t = self.take()
        if t.type == "OPERATOR-PREFIX":
            if t.value not in "+-":
                raise _Stop(f"operator {t.value!r}")
            node = (("neg" if t.value == "-" else "pos"), self.operand())     # before ^, so -2^2 is 4
        elif t.type == "OPERAND":
            node = self.constant(t)
        elif t.type == "PAREN" and t.subtype == "OPEN":
            node = ("par", self.expression(1))
            end = self.take()
            if end.type != "PAREN" or end.subtype != "CLOSE":
                raise _Stop("two blocks joined with a comma" if end.type == "SEP" else f"formula syntax at {end.value!r}")
        elif t.type == "FUNC" and t.subtype == "OPEN":
            node = self.function(t.value[:-1])
        elif t.type == "ARRAY":
            raise _Stop("a list in curly brackets")
        else:
            raise _Stop(f"formula syntax at {t.value!r}")
        while self.peek() is not None and self.peek().type == "OPERATOR-POSTFIX":
            self.i += 1
            node = ("pct", node)
        return node

    def constant(self, t):
        if t.subtype == "NUMBER":
            v = _typed_number(t.value)
            if math.isinf(v):
                raise _Stop(f"number {t.value}")
            return ("val", v)
        if t.subtype == "TEXT":
            return ("val", t.value[1:-1].replace('""', '"'))
        if t.subtype == "LOGICAL":
            return ("val", t.value.upper() == "TRUE")
        if t.subtype == "ERROR":
            if t.value.upper() not in ERRORS:
                raise _Stop(t.value)
            return ("val", ERRORS[t.value.upper()])
        if t.value.upper().endswith("#REF!"):
            return ("val", REF)
        ref = _reference(t.value)
        if ref is None:
            raise _Stop(f"the name or reference {t.value}")
        return ("ref",) + ref

    def function(self, name: str):
        args = []
        while True:
            t = self.peek()
            if t is None:
                raise _Stop(f"{name}( without its closing bracket")
            if t.type == "FUNC" and t.subtype == "CLOSE":
                self.i += 1
                if args:
                    args.append(MISSING)                                      # IF(A1,1,) has a third, empty argument
                break
            if t.type == "SEP":
                self.i += 1
                args.append(MISSING)
                continue
            args.append(self.expression(1))
            t = self.take()
            if t.type == "FUNC" and t.subtype == "CLOSE":
                break
            if t.type != "SEP" or t.subtype != "ARG":
                raise _Stop(f"formula syntax at {t.value!r}")
        return self.known(name, args)

    @staticmethod
    def known(name: str, args: list):
        up = name.upper()
        if _FEED.match(up):
            return ("val", NAME)
        bare = up[6:] if up.startswith("_XLFN.") else up
        if bare in NEWER_FUNCTIONS and not up.startswith("_XLFN."):
            return ("val", NAME)                       # Excel knows its newer functions in a file only by their prefixed name
        if bare not in _FUNCTIONS and bare not in _LAZY:
            raise _Stop(f"function {name}")
        low, high = _FUNCTIONS[bare][2:4] if bare in _FUNCTIONS else _LAZY[bare][1:3]
        if not low <= len(args) <= high:
            raise _Stop(f"{name} with {len(args)} arguments")
        return ("fn", bare, args)


@lru_cache(maxsize=65536)
def _parse(formula: str):
    return _Parser(formula).whole()


# ------------------------------------------------------------------ values

_NUMBER = re.compile(r"^ *([+-]?) *(\$?) *([+-]?)((?:[0-9]+(?:,[0-9]{3,})*(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?) *(%?) *$")
_BRACKETS = re.compile(r"^ *\$?\( *\$?([0-9]+(?:,[0-9]{3,})*(?:\.[0-9]*)?|\.[0-9]+) *(%?) *\) *$")
_MONTHS = "jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?"
_MAYBE_OTHER = re.compile(                             # a date, a time, a fraction, or a currency or digit of another alphabet
    rf"\d\s*[/:]\s*\d|^\s*\d{{1,4}}-\d{{1,2}}(-\d{{1,4}})?\b|(?<![a-z])(?:{_MONTHS})(?![a-z])|(?<!\d)\d{{1,2}}\s*[ap]m?\s*$|^\s*%|^[\W\d]*[^\x00-\x7f][\W\d]*$", re.I)


def text_number(s: str) -> Optional[float]:
    """The number a text stands for in arithmetic ("12", "5%", "$1,200", "(3)"), or None when it is not one."""
    m = _NUMBER.match(s)
    if m and not ((m.group(1) and m.group(3)) or (m.group(2) and m.group(5)) or (m.group(3) and not m.group(2))):
        v = float(m.group(4).replace(",", "")) * (-1 if "-" in (m.group(1), m.group(3)) else 1)
        return (v / 100 if m.group(5) else v) if not math.isinf(v) and (v or not re.search("[1-9]", re.split("[eE]", m.group(4))[0])) else None
    m = _BRACKETS.match(s)
    if m and not ("$" in s and m.group(2)):
        v = -float(m.group(1).replace(",", ""))
        return v / 100 if m.group(2) else v
    if re.search(r"\d", s) and _MAYBE_OTHER.search(s):
        raise _Stop(f"the text {s!r} used as a number (Excel may read it as a date or a currency)")
    return None


def to_number(v) -> float:
    if type(v) is float:
        return v
    if v is None or v is MISSING:
        return 0.0
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, Error):
        raise _Travels(v)
    n = text_number(v)
    if n is None:
        raise _Travels(VALUE)
    return n


def to_text(v) -> str:
    if isinstance(v, str):
        return v
    if v is None or v is MISSING:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, Error):
        raise _Travels(v)
    return number_text(v)


def to_bool(v) -> bool:
    if isinstance(v, bool):
        return v
    if isinstance(v, str):
        if v.upper() in ("TRUE", "FALSE"):
            return v.upper() == "TRUE"
        raise _Travels(VALUE)
    return to_number(v) != 0


def number_text(x: float) -> str:
    """A number joined to a text: fifteen digits, written out unless that takes more than twenty characters."""
    if x == 0:
        return "0"
    mantissa, exponent = ("%.14E" % abs(x)).split("E")
    sign, digits, power = "-" if x < 0 else "", mantissa.replace(".", "").rstrip("0"), int(exponent)
    if power >= len(digits) - 1:
        plain = digits + "0" * (power - len(digits) + 1)
    elif power >= 0:
        plain = digits[:power + 1] + "." + digits[power + 1:]
    else:
        plain = "0." + "0" * (-power - 1) + digits
    if len(plain) <= 20:
        return sign + plain
    return f"{sign}{digits[0]}{'.' + digits[1:] if len(digits) > 1 else ''}E{'-' if power < 0 else '+'}{abs(power):02d}"


def _clean(x: float):
    """A result as Excel keeps it: no minus zero, no figure below the smallest it stores, #NUM! when too large."""
    if x != x or x in (math.inf, -math.inf):
        return NUM
    return x if abs(x) >= 2.2250738585072014e-308 else 0.0


def _settle(a: float, b: float, total: float) -> float:
    """What a sum leaves when its two parts all but cancel: Excel puts 0 there (0.3 - 0.2 - 0.1 is 0)."""
    if total != 0 and math.frexp(max(abs(a), abs(b)))[1] - math.frexp(total)[1] >= 50:
        return 0.0
    return total


def _fifteen(x: float) -> float:
    return float("%.15g" % x)


def _same_number(a: float, b: float) -> bool:
    return a == b or (abs(a - b) <= 1e-13 * max(abs(a), abs(b)) and "%.15g" % a == "%.15g" % b)


def _same_text(a: str, b: str) -> bool:
    if a.lower() == b.lower():
        return True
    if a.casefold() == b.casefold():
        raise _Stop(f"whether {a!r} and {b!r} are the same text")
    return False


_ORDER = {c: i for i, c in enumerate(" 0123456789abcdefghijklmnopqrstuvwxyz")}


def _text_order(a: str, b: str) -> int:
    """-1, 0 or 1. Excel sorts by the language's rules, which are certain only for letters, digits and spaces."""
    if _same_text(a, b):
        return 0
    try:
        ka, kb = [_ORDER[c] for c in a.lower()], [_ORDER[c] for c in b.lower()]
    except KeyError:
        raise _Stop(f"which of {a!r} and {b!r} comes first") from None
    return -1 if ka < kb else 1


def compare(a, b) -> int:
    """-1, 0 or 1, by Excel's order: numbers before text before TRUE/FALSE; a blank takes the other side's kind."""
    for v in (a, b):
        if isinstance(v, Error):
            raise _Travels(v)
    a = None if a is MISSING else a
    b = None if b is MISSING else b
    if a is None and b is None:
        return 0
    if a is None:
        a = "" if isinstance(b, str) else False if isinstance(b, bool) else 0.0
    if b is None:
        b = "" if isinstance(a, str) else False if isinstance(a, bool) else 0.0
    ka, kb = [2 if isinstance(v, bool) else 1 if isinstance(v, str) else 0 for v in (a, b)]
    if ka != kb:
        return -1 if ka < kb else 1
    if ka == 1:
        return _text_order(a, b)
    if ka == 2:
        return int(a) - int(b)
    return 0 if _same_number(a, b) else -1 if a < b else 1


def _equal(a, b) -> bool:
    if isinstance(a, str) and isinstance(b, str):
        return _same_text(a, b)
    return compare(a, b) == 0


_OPERATORS = {
    "=": _equal, "<>": lambda a, b: not _equal(a, b),
    "<": lambda a, b: compare(a, b) < 0, ">": lambda a, b: compare(a, b) > 0,
    "<=": lambda a, b: compare(a, b) <= 0, ">=": lambda a, b: compare(a, b) >= 0,
    "&": lambda a, b: to_text(a) + to_text(b),
    "+": lambda a, b: to_number(a) + to_number(b), "-": lambda a, b: to_number(a) - to_number(b),
    "*": lambda a, b: to_number(a) * to_number(b),
}


def _divide(a, b):
    a, b = to_number(a), to_number(b)
    if b == 0:
        return DIV0
    return a / b


def _raised(a: float, b: float) -> float:
    """a to the power b in the steps Excel takes, so that the last digit is the same too."""
    if b < 0:
        try:
            return 1 / _raised(a, -b)
        except OverflowError:
            return 0.0
    if b == math.floor(b) and b < 1e9:
        out, n = 1.0, int(b)
        while n:
            if n & 1:
                out *= a
            a, n = a * a, n >> 1
        return out
    return math.sqrt(a) if b == 0.5 else math.exp(b * math.log(a))


def _power(a, b):
    a, b = to_number(a), to_number(b)
    if a == 0:
        return NUM if b == 0 else DIV0 if b < 0 else 0.0
    if a < 0 and b != math.floor(b):
        root = round(1 / b)                           # the cube root of -8 is -2; an even root of it is #NUM!
        return -_raised(-a, b) if root % 2 and 1 / root == b else NUM
    try:
        return _raised(a, b)
    except ZeroDivisionError:                          # one over a power too small to store
        return DIV0


_OPERATORS["/"], _OPERATORS["^"] = _divide, _power


# ------------------------------------------------------------------ dates

def _serial(y: int, m: int, d: int) -> int:
    """The day number of a date; month and day may run over. Excel counts a 29 February 1900 that never was."""
    y, m = y + (m - 1) // 12, (m - 1) % 12 + 1
    if y > 9999 or y < 1900:
        raise _Travels(NUM)
    first = dt.date(y, m, 1).toordinal() - 693594
    n = (first if first >= 61 else first - 1) + d - 1
    if n < 0 or n > MAX_DATE:
        raise _Travels(NUM)
    return n


def _date(serial) -> Tuple[int, int, int]:
    x = to_number(serial)
    if x < 0 or x >= MAX_DATE + 1:
        raise _Travels(NUM)
    if x - math.floor(x) > 0.99999:
        raise _Stop(f"the day of {x!r}, a moment before midnight")
    n = int(x)
    if n == 0:
        return 1900, 1, 0
    if n == 60:
        return 1900, 2, 29
    d = dt.date.fromordinal(n + (693594 if n > 60 else 693595))
    return d.year, d.month, d.day


def _leap(y):
    return y % 4 == 0 and (y % 100 != 0 or y % 400 == 0)


def _month_end(y, m):
    return 28 + _leap(y) if m == 2 else 30 if m in (4, 6, 9, 11) else 31


def _strict(v) -> float:
    """A number for the functions that came to Excel as an add-in: they take no TRUE or FALSE for one."""
    if isinstance(v, bool):
        raise _Travels(VALUE)
    return to_number(v)


def _year_fraction(book, start, end, basis=0.0):
    if start is MISSING or end is MISSING:
        return NA
    a = math.floor(_strict(start))
    if a < 0:
        return NUM
    basis = int(_strict(basis))
    b = math.floor(_strict(end))
    if b < 0 or basis not in (0, 1, 2, 3, 4):
        return NUM
    if a > b:
        a, b = b, a
    (y1, m1, d1), (y2, m2, d2) = _date(float(a)), _date(float(b))
    if basis in (0, 4):
        if basis == 4:
            d1, d2 = min(d1, 30), min(d2, 30)
        else:
            feb1, feb2 = (m == 2 and d == _month_end(y, 2) for y, m, d in ((y1, m1, d1), (y2, m2, d2)))
            if feb1 and feb2:
                d2 = 30
            if feb1:
                d1 = 30
            if d2 == 31 and d1 >= 30:
                d2 = 30
            d1 = min(d1, 30)
        return ((y2 - y1) * 360 + (m2 - m1) * 30 + d2 - d1) / 360
    if basis in (2, 3):
        return (b - a) / (360 if basis == 2 else 365)
    if a == b:
        return 0.0
    if y1 == y2 or (y2 == y1 + 1 and (m1, d1) >= (m2, d2)):                 # a year or less
        if y1 == y2:
            days = 366 if _leap(y1) else 365
        else:
            days = 366 if (_leap(y1) and (m1, d1) <= (2, 29)) or (_leap(y2) and (m2, d2) >= (2, 29)) else 365
        return (b - a) / days
    return (b - a) / (sum(366 if _leap(y) else 365 for y in range(y1, y2 + 1)) / (y2 - y1 + 1))


# ------------------------------------------------------------------ rounding and number formats

def _rounded(x: float, digits: int, how) -> float:
    """Excel rounds the fifteen digits it shows, so 1.005 goes to 1.01 although it is stored a shade below."""
    if x == 0 or digits > 300:
        return x
    d = Decimal("%.15g" % x)
    if -digits > d.adjusted() + 1:
        return 0.0
    return float(d.quantize(Decimal(1).scaleb(-digits), rounding=how)) if d.as_tuple().exponent < -digits else float(d)


def _round_up(x, digits):
    x, n = to_number(x), int(to_number(digits))
    if x == 0:
        return 0.0
    down = _rounded(abs(x), n, ROUND_DOWN)
    # Excel adds one step to the part it keeps, which can show in the last digit: ROUNDUP(870.065,2)
    up = down if down == _fifteen(abs(x)) else down + float(Decimal(1).scaleb(-n))
    return math.copysign(up, x)


def _step(x, step, how):
    """CEILING, FLOOR and MROUND count whole steps, then multiply."""
    return how(x / step) * step


_SECTION = re.compile(r'^(?P<pre>(?:"[^"]*"|\\.|_.|[$ ()+-])*)(?P<int>#,##0|0,000|#*0+)(?P<dec>\.0+)?(?P<thou>,*)(?P<post>(?:"[^"]*"|\\.|_.|[% ()x+-])*)$')
_DATE_PART = re.compile(r'(yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d)|("[^"]*")|\\(.)|([-/ ,.\'])')


def _literal(s: str) -> str:
    return re.sub(r'"([^"]*)"|\\(.)|_(.)', lambda m: " " if m.group(3) else m.group(1) if m.group(1) is not None else m.group(2), s)


def number_format(v, code: str) -> str:
    """TEXT(): the plain number and date formats; anything more involved stops."""
    if isinstance(v, bool):
        return to_text(v)
    if isinstance(v, str):
        n = text_number(v)
        if n is None:
            return v
        v = n
    x = to_number(v)
    if code.lower() == "general":
        s = number_text(x)
        if len(s) > 11:
            raise _Stop('TEXT with the format "General" on a long number')
        return s
    sections = code.split(";")
    if re.fullmatch(rf"(?:{_DATE_PART.pattern})+", code) and re.search("[ymd]", re.sub('"[^"]*"', "", code)):
        if x < 0:
            raise _Travels(VALUE)
        y, m, d = _date(x)
        name = dt.date(2000, m, 1).month
        months = "January February March April May June July August September October November December".split()
        days = "Saturday Sunday Monday Tuesday Wednesday Thursday Friday".split()
        day = days[int(x) % 7]
        out = {"yyyy": f"{y:04d}", "yy": f"{y % 100:02d}", "mmmm": months[name - 1], "mmm": months[name - 1][:3], "mm": f"{m:02d}", "m": str(m),
               "dddd": day, "ddd": day[:3], "dd": f"{d:02d}", "d": str(d)}
        return "".join(out[p[1]] if p[1] else p[2][1:-1] if p[2] else p[3] or p[4] for p in _DATE_PART.finditer(code))
    marks = [_SECTION.match(s) for s in sections]
    if len(sections) > 3 or not marks[0] or any(s and not m and not re.fullmatch(r'(?:"[^"]*"|\\.|[- ])+', s) for s, m in zip(sections, marks)):
        raise _Stop(f'TEXT with the format "{code}"')
    pick = 1 if x < 0 and len(sections) > 1 else 2 if x == 0 and len(sections) > 2 else 0
    m = marks[pick]
    if m is None:
        return _literal(sections[pick])
    percent = re.sub(r'"[^"]*"|\\.', "", m.group("post")).count("%")
    places = len(m.group("dec") or ".") - 1
    d = abs(Decimal("%.15g" % x)) * 100 ** percent / 1000 ** len(m.group("thou"))
    d = d.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    whole, _, part = f"{d:f}".partition(".")
    whole = whole.rjust(4 if m.group("int") == "0,000" else m.group("int").count("0"), "0")
    if "," in m.group("int"):
        whole = re.sub(r"(?<=\d)(?=(\d{3})+$)", ",", whole)
    minus = "-" if x < 0 and pick == 0 and d != 0 else ""
    return minus + _literal(m.group("pre")) + whole + ("." + part if places else "") + _literal(m.group("post"))


# ------------------------------------------------------------------ conditions (SUMIF, COUNTIF and the rest)

def _pattern(text: str):
    """A text with Excel's wildcards as a test on another text; ~ takes the next mark as it is written."""
    out, i = "", 0
    while i < len(text):
        c = text[i]
        if c == "~" and i + 1 < len(text) and text[i + 1] in "*?~":
            i += 1
            out += re.escape(text[i])
        else:
            out += ".*" if c == "*" else "." if c == "?" else re.escape(c)
        i += 1
    if not re.search(r"[*?~]", text):
        return lambda s: _same_text(s, text)
    test = re.compile(out, re.I | re.S)
    return lambda s: test.fullmatch(s) is not None


def condition(v):
    """The test that a condition such as 5, "Base", ">=3" or "<>" puts to each cell of a range."""
    if isinstance(v, Error):
        return lambda c: c is v
    op, rest = "", v
    if isinstance(v, str):
        op, rest = re.match(r"(?s)(>=|<=|<>|>|<|=)?(.*)", v).groups()
        op = op or ""
        if rest == "":
            if op == "":
                return lambda c: c is None or c == ""
            if op == "=":
                return lambda c: c is None
            if op == "<>":
                return lambda c: c is not None
            raise _Stop(f"the condition {v!r}")
        if rest.upper() in ERRORS:
            if op not in ("", "=", "<>"):
                raise _Stop(f"the condition {v!r}")
            err = ERRORS[rest.upper()]
            return (lambda c: c is not err) if op == "<>" else (lambda c: c is err)
        if rest.upper() in ("TRUE", "FALSE"):
            rest = rest.upper() == "TRUE"
        else:
            n = text_number(rest)
            rest = rest if n is None else n
    elif v is None or v is MISSING:
        rest = 0.0                                     # an empty cell as the condition asks for zero
    if isinstance(rest, str):
        if op in ("", "=", "<>"):
            test = _pattern(rest)
            return (lambda c: not (isinstance(c, str) and test(c))) if op == "<>" else (lambda c: isinstance(c, str) and test(c))
        if re.search(r"[*?~]", rest):
            raise _Stop(f"the condition {v!r}")
        hit = _OPERATORS[op]
        return lambda c: isinstance(c, str) and hit(c, rest)
    kind = type(rest)
    if op == "<>":
        return lambda c: not (type(c) is kind and compare(c, rest) == 0)
    if op in ("", "="):
        if kind is float:                              # a number kept as text counts as that number here, though not for <>
            return lambda c: _same_number(c, rest) if type(c) is float else isinstance(c, str) and _text_is(c, rest)
        return lambda c: type(c) is kind and c == rest
    hit = _OPERATORS[op]
    return lambda c: type(c) is kind and hit(c, rest)


def _text_is(s: str, number: float) -> bool:
    if not re.search(r"\d", s):
        return False
    n = text_number(s)
    return n is not None and _same_number(n, number)


# ------------------------------------------------------------------ the functions

def _figures(book, args, count_only=False) -> List[float]:
    """The numbers a SUM-like function sees: in a range only numbers; typed into the call also TRUE and "3"."""
    for a in args:
        if not isinstance(a, (Ref, Grid)):
            if count_only and (isinstance(a, Error) or isinstance(a, str) and text_number(a) is None):
                continue
            to_number(a)                               # an error or a text that is no number among the typed arguments comes first
    out = []
    for a in args:
        if isinstance(a, (Ref, Grid)):
            for v in book.values(a):
                if type(v) is float:
                    out.append(v)
                elif isinstance(v, Error) and not count_only:
                    raise _Travels(v)
        elif not (count_only and (isinstance(a, Error) or isinstance(a, str) and text_number(a) is None)):
            out.append(to_number(a))
    return out


def _add(figures) -> float:
    total = 0.0
    for x in figures:
        total = _settle(total, x, total + x)
    return total


def _average(book, *args):
    f = _figures(book, args)
    return _add(f) / len(f) if f else DIV0


def _product(book, *args):
    out = _figures(book, args)
    return math.prod(out) if out else 0.0


def _median(book, *args):
    f = sorted(_figures(book, args))
    if not f:
        return NUM
    half = len(f) // 2
    return f[half] if len(f) % 2 else (f[half - 1] + f[half]) / 2


def _spread(sample: bool, root: bool):
    def run(book, *args):
        f = _figures(book, args)
        if len(f) < (2 if sample else 1):
            return DIV0
        mean = math.fsum(f) / len(f)
        v = math.fsum((x - mean) ** 2 for x in f) / (len(f) - sample)
        return math.sqrt(v) if root else v
    return run


def _nth(largest: bool):
    def run(book, block, k):
        k = to_number(k)
        if k != math.floor(k):
            raise _Stop(f"LARGE or SMALL asked for place {k}")
        f = sorted(_figures(book, [block]), reverse=largest)
        return f[int(k) - 1] if 1 <= k <= len(f) else NUM
    return run


def _rank(book, x, block, order=0.0):
    x, f = to_number(x), _figures(book, [block])
    if x not in f:
        return NA
    return float(1 + sum(v < x if to_number(order) else v > x for v in f))


def _count_values(book, *args):
    return float(sum(sum(v is not None for v in book.values(a)) if isinstance(a, (Ref, Grid)) else 1 for a in args))


def _count_blank(book, block):
    _is_block(block)
    return float(block.rows * block.cols - sum(v is not None and v != "" for v in book.values(block)))


def _is_block(*blocks):
    if any(not isinstance(b, Ref) for b in blocks):
        raise _Stop("a condition put to something that is not a range of cells")


def _matching(book, pairs, target=None) -> List[Tuple[int, int]]:
    """Places (row, column within the block) at which every condition holds."""
    blocks = pairs[0::2]
    _is_block(*blocks)
    first = blocks[0]
    if any((b.rows, b.cols) != (first.rows, first.cols) for b in blocks):
        raise _Travels(VALUE)
    tests = [condition(c) for c in pairs[1::2]]
    rows, cols = book.used(blocks + (target,) if target else blocks)
    return [(r, c) for r in range(rows) for c in range(cols) if all(t(book.at(b, r, c)) for b, t in zip(blocks, tests))]


def _count_ifs(book, *pairs):
    if len(pairs) % 2:
        raise _Stop("COUNTIFS with a range that has no condition")
    hits = float(len(_matching(book, pairs)))
    blocks = pairs[0::2]
    rows, cols = book.used(blocks)
    if rows * cols < blocks[0].rows * blocks[0].cols and all(condition(c)(None) for c in pairs[1::2]):
        hits += blocks[0].rows * blocks[0].cols - rows * cols                  # the empty cells below the last used row
    return hits


def _picked(book, block, places) -> List[float]:
    out = []
    for r, c in places:
        v = book.at(block, r, c)
        if isinstance(v, Error):
            raise _Travels(v)
        if type(v) is float:
            out.append(v)
    return out


def _if_block(book, block, test, target):
    """SUMIF takes the shape of its first range, whatever the size of the one it adds up."""
    _is_block(block)
    if target is None:
        target = block
    _is_block(target)
    wide = Ref(target.sheet, target.r1, target.c1, target.r1 + block.rows - 1, target.c1 + block.cols - 1)
    return _picked(book, wide, _matching(book, (block, test), wide))


def _ifs_block(book, target, *pairs):
    if len(pairs) % 2:
        raise _Stop("a range that has no condition")
    _is_block(target)
    if (target.rows, target.cols) != (pairs[0].rows, pairs[0].cols) if isinstance(pairs[0], Ref) else False:
        return None
    return _picked(book, target, _matching(book, pairs, target))


def _plain_sum(figures):
    total = 0.0                                        # these do not put a near-cancelled sum at 0 as SUM does
    for x in figures:
        total += x
    return total


def _of_ifs(finish):
    def run(book, target, *pairs):
        figures = _ifs_block(book, target, *pairs)
        return VALUE if figures is None else finish(figures)
    return run


def _mean(figures):
    return _plain_sum(figures) / len(figures) if figures else DIV0


def _sum_product(book, *args):
    grids = [book.grid(a) for a in args]
    if any(g.rows == g.cols == 1 and g.data[0][0] is None for g in grids):
        return VALUE                                   # a single empty cell is an error here, an empty cell in a range is 0
    if any((g.rows, g.cols) != (grids[0].rows, grids[0].cols) for g in grids):
        return VALUE
    total = 0.0
    for rows in zip(*(g.data for g in grids)):
        for vs in zip(*rows):
            p = None
            for v in vs:
                if isinstance(v, Error):
                    raise _Travels(v)
                x = v if type(v) is float else 0.0
                p = x if p is None else p * x
            total += p
    return total


def _logical(book, args) -> List[bool]:
    out = []
    for a in args:
        if isinstance(a, Error):                       # typed into the call, it comes before one in a range
            raise _Travels(a)
    for a in args:
        if isinstance(a, (Ref, Grid)):
            for v in book.values(a):
                if isinstance(v, Error):
                    raise _Travels(v)
                if v is not None and not isinstance(v, str):
                    out.append(bool(v))
        elif isinstance(a, str) and a.upper() not in ("TRUE", "FALSE"):
            continue
        else:
            out.append(to_bool(a))
    if not out:
        raise _Travels(VALUE)
    return out


def _mod(a, b):
    a, b = to_number(a), to_number(b)
    if b == 0:
        return DIV0
    if abs(a / b) > 1e12:
        raise _Stop("MOD of a very large number")
    return a % b


def _log(book, x, base=10.0):
    x, base = to_number(x), to_number(base)
    if x <= 0 or base <= 0:
        return NUM
    if base == 1:
        return DIV0
    return math.log10(x) if base == 10 else math.log2(x) if base == 2 else math.log(x) / math.log(base)


def _positive(run, zero_ok=False):
    return lambda book, x: run(to_number(x)) if to_number(x) > 0 or (zero_ok and to_number(x) == 0) else NUM


def _exp(book, x):
    x = to_number(x)
    return NUM if x > 709.782712893384 else math.exp(x)


def _ceiling(book, x, step):
    x, step = to_number(x), to_number(step)
    if x == 0 or step == 0:
        return 0.0
    return NUM if x > 0 > step else _step(x, step, lambda n: math.ceil(_fifteen(n)))


def _floor(book, x, step):
    x, step = to_number(x), to_number(step)
    if x == 0:
        return 0.0
    if step == 0:
        return DIV0
    return NUM if x > 0 > step else _step(x, step, lambda n: math.floor(_fifteen(n)))


def _quotient(x, y):
    return DIV0 if y == 0 else float(math.trunc(x / y))


def _mround(book, x, step):
    x, step = _strict(x), _strict(step)
    if x == 0 or step == 0:
        return 0.0
    return NUM if (x > 0) != (step > 0) else _step(x, step, lambda n: math.floor(n + 0.5))


def _date_of(book, y, m, d):
    y, m, d = (math.floor(to_number(v)) for v in (y, m, d))
    if y < 0 or y > 9999:
        return NUM
    if abs(m) > 32767 or abs(d) > 32767:
        raise _Stop("DATE with a month or day beyond 32767")
    return float(_serial(y + 1900 if y < 1900 else y, m, d))


def _shift(end: bool):
    def run(book, start, months):
        y, m, d = _date(float(math.floor(_strict(start))))
        months = math.trunc(_strict(months))
        first = _serial(y, m + months, 1)
        ny, nm = y + (m + months - 1) // 12, (m + months - 1) % 12 + 1
        return float(first - 1 + (_month_end(ny, nm) if end else min(d, _month_end(ny, nm))))
    return run


def _weekday(book, x, kind=1.0):
    _date(x)
    day, kind = int(to_number(x)) % 7, int(to_number(kind))                    # 0 is a Saturday
    if kind not in (1, 2, 3):
        raise _Stop(f"WEEKDAY of type {kind}")
    return float((day - 1) % 7 + 1 if kind == 1 else (day - 2) % 7 + 1 if kind == 2 else (day - 2) % 7)


def _line(book, block):
    """The cells of a one-row or one-column block, one by one, as Excel reads no further than it must."""
    if not isinstance(block, (Ref, Grid)):
        raise _Stop("a lookup in something that is not a range of cells")
    if block.rows > 1 and block.cols > 1:
        return None
    rows, cols = book.used([block]) if isinstance(block, Ref) else (block.rows, block.cols)
    return (book.at(block, r, c) for r in range(rows) for c in range(cols))


def _kind(v):
    return "error" if isinstance(v, Error) else "bool" if isinstance(v, bool) else "text" if isinstance(v, str) else "blank" if v is None else "number"


def _find(what, line, how: int, wild=True, binary=True) -> Optional[int]:
    """Place (from 0) of a value in a line: exact (0), the last not above it (1), the last not below it (-1)."""
    what = 0.0 if what is None or what is MISSING else what
    kind = _kind(what)
    if how == 0:
        if kind == "text":
            test = _pattern(what) if wild else (lambda s: _same_text(s, what))
        else:
            test = lambda v: v == what                 # a lookup compares the stored figures, not fifteen digits of them
        return next((i for i, v in enumerate(line) if _kind(v) == kind and test(v)), None)
    if how == -1:
        last = None
        for i, v in enumerate(line):
            if _kind(v) != kind:
                continue
            order = compare(v, what)
            if order == 0:
                return i
            if order < 0:
                break
            last = i
        return last
    last = before = None
    for i, v in enumerate(line):
        if _kind(v) != kind:
            continue
        if before is not None and compare(before, v) > 0:
            raise _Stop("a nearest-match lookup in a list that is not in rising order")
        before = v
        if compare(v, what) <= 0:
            last = i
    return last


def _match(book, what, block, how=1.0):
    if isinstance(what, Error):
        return what
    how = to_number(how)
    line = _line(book, block) if isinstance(block, Ref) else None
    if line is None:
        if not isinstance(block, Ref):
            raise _Stop("MATCH in something that is not a range of cells")
        return NA
    i = _find(what, line, 0 if how == 0 else 1 if how > 0 else -1)
    return NA if i is None else float(i + 1)


def _index(book, block, row=None, col=None):
    one = not isinstance(block, (Ref, Grid))
    block = Grid([[block]]) if one else block
    r, c = (0 if v is None else math.trunc(to_number(v)) for v in (row, col))
    if col is None and block.rows == 1 and row is not None:
        r, c = 1, r
    elif col is None and block.cols > 1:
        return REF                                     # one number does not say where in a block of rows and columns
    elif col is None:
        c = 1
    if r < 0 or c < 0:
        return VALUE
    if r > block.rows or c > block.cols:
        return REF
    r1, r2 = (1, block.rows) if r == 0 else (r, r)
    c1, c2 = (1, block.cols) if c == 0 else (c, c)
    if isinstance(block, Ref):
        return Ref(block.sheet, block.r1 + r1 - 1, block.c1 + c1 - 1, block.r1 + r2 - 1, block.c1 + c2 - 1)
    cut = Grid([row_[c1 - 1:c2] for row_ in block.data[r1 - 1:r2]])
    return cut if cut.rows * cut.cols > 1 else cut.data[0][0]


def _table_lookup(across: bool):
    def run(book, what, block, place, near=True):
        if isinstance(what, Error):
            return what
        if not isinstance(block, Ref):
            raise _Stop("VLOOKUP or HLOOKUP in something that is not a range of cells")
        place, near = math.trunc(to_number(place)), to_bool(near)
        if place < 1:
            return VALUE
        if place > (block.rows if across else block.cols):
            return REF
        keys = Ref(block.sheet, block.r1, block.c1, block.r1 if across else block.r2, block.c2 if across else block.c1)
        i = _find(what, _line(book, keys), 1 if near else 0)
        if i is None:
            return NA
        r, c = (place - 1, i) if across else (i, place - 1)
        return Ref(block.sheet, block.r1 + r, block.c1 + c, block.r1 + r, block.c1 + c)
    return run


def _lookup(book, what, block, result=None):
    if isinstance(what, Error):
        return what
    if result is None:                                 # the older form looks along the longer side and answers from the far edge
        if not isinstance(block, Ref):
            raise _Stop("LOOKUP in something that is not a range of cells")
        wide = block.cols > block.rows
        result = Ref(block.sheet, block.r2 if wide else block.r1, block.c1 if wide else block.c2, block.r2, block.c2)
        block = Ref(block.sheet, block.r1, block.c1, block.r1 if wide else block.r2, block.c2 if wide else block.c1)
    line = _line(book, block)
    if line is None or not isinstance(result, Ref) or (result.rows > 1 and result.cols > 1):
        raise _Stop("LOOKUP with a block of rows and columns")
    i = _find(what, line, 1)
    if i is None:
        return NA
    r, c = (0, i) if result.rows == 1 and result.cols > 1 else (i, 0)
    return Ref(result.sheet, result.r1 + r, result.c1 + c, result.r1 + r, result.c1 + c)


def _offset(book, base, rows, cols, height=None, width=None):
    if not isinstance(base, Ref):
        raise _Stop("OFFSET from something that is not a cell")
    r, c = base.r1 + math.trunc(to_number(rows)), base.c1 + math.trunc(to_number(cols))
    h = base.rows if height is None or height is MISSING else math.trunc(to_number(height))
    w = base.cols if width is None or width is MISSING else math.trunc(to_number(width))
    if h == 0 or w == 0:
        return REF
    r1, r2 = (r, r + h - 1) if h > 0 else (r + h + 1, r)
    c1, c2 = (c, c + w - 1) if w > 0 else (c + w + 1, c)
    return Ref(base.sheet, r1, c1, r2, c2) if r1 >= 1 and c1 >= 1 and r2 <= MAX_ROW and c2 <= MAX_COL else REF


def _where(row: bool):
    def run(book, block=None):
        if block is None:
            return float(book.here[1 if row else 2])
        if not isinstance(block, Ref):
            raise _Stop("ROW or COLUMN of something that is not a cell")
        first, n = (block.r1, block.rows) if row else (block.c1, block.cols)
        if n == 1 or not book.over_blocks:
            return float(first)
        return Grid([[float(first + i)] for i in range(n)] if row else [[float(first + i) for i in range(n)]])
    return run


def _size(row: bool):
    def run(book, block):
        if not isinstance(block, (Ref, Grid)):
            return 1.0
        return float(block.rows if row else block.cols)
    return run


def _whole(v) -> int:
    n = math.floor(to_number(v))
    if n < 0:
        raise _Travels(VALUE)
    return n


def _mid(book, s, start, n):
    s, start, n = to_text(s), _whole(start), _whole(n)
    return s[start - 1:start - 1 + n] if start >= 1 else VALUE


def _right(book, s, n=1.0):
    s, n = to_text(s), _whole(n)
    return s[max(0, len(s) - n):]


def _find_text(book, what, s, start=1.0):
    what, s, start = to_text(what), to_text(s), math.trunc(to_number(start))
    if start < 1 or start > len(s) + 1:
        return VALUE
    i = s.find(what, start - 1)
    return float(i + 1) if i >= 0 else VALUE


def _search_text(book, what, s, start=1.0):
    what = to_text(what)
    if re.search(r"[*?~]", what):
        raise _Stop("SEARCH with a wildcard")
    return _find_text(book, what.lower(), to_text(s).lower(), start)


def _substitute(book, s, old, new, which=None):
    s, old, new = to_text(s), to_text(old), to_text(new)
    if which is None:
        return s.replace(old, new) if old else s
    n = math.trunc(to_number(which))
    if n < 1:
        return VALUE
    parts = s.split(old) if old else [s]
    return s if len(parts) <= n else old.join(parts[:n]) + new + old.join(parts[n:])


def _joined(book, args) -> List[str]:
    out = []
    for a in args:
        out += [to_text(v) for v in (book.grid_values(a) if isinstance(a, (Ref, Grid)) else [a])]
    return out


def _text_join(book, between, skip, *args):
    between, skip = to_text(between), to_bool(skip)
    return between.join(t for t in _joined(book, args) if t or not skip)


def _value_of(book, v):
    if isinstance(v, bool):
        return VALUE
    return to_number(v)


def _npv(book, rate, *args):
    rate = to_number(rate)
    if rate == -1:
        return DIV0
    total, flows = 0.0, []
    for a in args:
        flows += _figures(book, [a])
    for i, x in enumerate(flows, 1):
        total += x / (1 + rate) ** i
    return total


def _annuity(solve: str):
    def run(book, rate, n, a, b=0.0, due=0.0):
        rate, n, a, b, due = (to_number(v) for v in (rate, n, a, b, due))
        due = 1.0 if due else 0.0
        if solve == "PMT" and n == 0:
            return NUM
        if rate == 0:
            return -(a + b) / n if solve == "PMT" else -(b + a * n)
        grow = (1 + rate) ** n
        factor = (1 + rate * due) * (grow - 1) / rate
        if solve == "PMT":                             # a is what is owed today, b what is left at the end
            return -(a * grow + b) / factor
        return -(b + a * factor) / grow if solve == "PV" else -(b * grow + a * factor)
    return run


def _num(run):
    return lambda book, *a: run(*(to_number(v) for v in a))


def _is(test):
    return lambda book, v: test(v)


_ANY = 255
# name: (how it is worked out, kinds of arguments, fewest, most). A kind is v for one value, r for a range,
# a for values worked out over a range, s for one value that is never spread over a range. The part after
# the bar repeats. An error value among the arguments travels out when the function turns it into a number or a text.
_FUNCTIONS: Dict[str, tuple] = {
    "SUM": (lambda b, *a: _add(_figures(b, a)), "|r", 1, _ANY),
    "SUMIF": (lambda b, r, t, s=None: _plain_sum(_if_block(b, r, t, s)), "rvr", 2, 3),
    "SUMIFS": (_of_ifs(_plain_sum), "r|rv", 3, _ANY),
    "SUMPRODUCT": (_sum_product, "|a", 1, _ANY),
    "SUMSQ": (lambda b, *a: _add([x * x for x in _figures(b, a)]), "|r", 1, _ANY),
    "PRODUCT": (_product, "|r", 1, _ANY),
    "COUNT": (lambda b, *a: float(len(_figures(b, a, count_only=True))), "|r", 1, _ANY),
    "COUNTA": (_count_values, "|r", 1, _ANY),
    "COUNTBLANK": (_count_blank, "r", 1, 1),
    "COUNTIF": (_count_ifs, "rv", 2, 2),
    "COUNTIFS": (_count_ifs, "|rv", 2, _ANY),
    "AVERAGE": (_average, "|r", 1, _ANY),
    "AVERAGEIF": (lambda b, r, t, s=None: _mean(_if_block(b, r, t, s)), "rvr", 2, 3),
    "AVERAGEIFS": (_of_ifs(_mean), "r|rv", 3, _ANY),
    "MAX": (lambda b, *a: max(_figures(b, a), default=0.0), "|r", 1, _ANY),
    "MIN": (lambda b, *a: min(_figures(b, a), default=0.0), "|r", 1, _ANY),
    "MAXIFS": (_of_ifs(lambda f: max(f, default=0.0)), "r|rv", 3, _ANY),
    "MINIFS": (_of_ifs(lambda f: min(f, default=0.0)), "r|rv", 3, _ANY),
    "MEDIAN": (_median, "|r", 1, _ANY),
    "LARGE": (_nth(True), "rv", 2, 2), "SMALL": (_nth(False), "rv", 2, 2),
    "RANK": (_rank, "vrv", 2, 3), "RANK.EQ": (_rank, "vrv", 2, 3),
    **{n: (_spread(sample, root), "|r", 1, _ANY) for n, sample, root in (
        ("STDEV", 1, 1), ("STDEV.S", 1, 1), ("STDEVP", 0, 1), ("STDEV.P", 0, 1),
        ("VAR", 1, 0), ("VAR.S", 1, 0), ("VARP", 0, 0), ("VAR.P", 0, 0))},
    "ABS": (_num(abs), "v", 1, 1),
    "SIGN": (_num(lambda x: float((x > 0) - (x < 0))), "v", 1, 1),
    "ROUND": (lambda b, x, n: _rounded(to_number(x), int(to_number(n)), ROUND_HALF_UP), "vv", 2, 2),
    "ROUNDDOWN": (lambda b, x, n: _rounded(to_number(x), int(to_number(n)), ROUND_DOWN), "vv", 2, 2),
    "TRUNC": (lambda b, x, n=0.0: _rounded(to_number(x), int(to_number(n)), ROUND_DOWN), "vv", 1, 2),
    "ROUNDUP": (lambda b, x, n: _round_up(x, n), "vv", 2, 2),
    "INT": (_num(lambda x: float(math.floor(_fifteen(x)))), "v", 1, 1),
    "MOD": (lambda b, x, y: _mod(x, y), "vv", 2, 2),
    "QUOTIENT": (lambda b, x, y: _quotient(_strict(x), _strict(y)), "ss", 2, 2),
    "CEILING": (_ceiling, "vv", 2, 2), "FLOOR": (_floor, "vv", 2, 2), "MROUND": (_mround, "ss", 2, 2),
    "SQRT": (_positive(math.sqrt, zero_ok=True), "v", 1, 1),
    "EXP": (_exp, "v", 1, 1), "LN": (_positive(math.log), "v", 1, 1),
    "LOG10": (_positive(math.log10), "v", 1, 1), "LOG": (_log, "vv", 1, 2),
    "POWER": (lambda b, x, y: _power(x, y), "vv", 2, 2),
    "PI": (lambda b: math.pi, "", 0, 0),
    "DATE": (_date_of, "vvv", 3, 3),
    "YEAR": (lambda b, x: float(_date(x)[0]), "v", 1, 1),
    "MONTH": (lambda b, x: float(_date(x)[1]), "v", 1, 1),
    "DAY": (lambda b, x: float(_date(x)[2]), "v", 1, 1),
    "WEEKDAY": (_weekday, "vv", 1, 2),
    "DAYS": (_num(lambda end, start: float(math.floor(end) - math.floor(start))), "vv", 2, 2),
    "EDATE": (_shift(False), "ss", 2, 2), "EOMONTH": (_shift(True), "ss", 2, 2),
    "YEARFRAC": (_year_fraction, "sss", 2, 3),
    "TODAY": (lambda b: float(_serial(*dt.date.today().timetuple()[:3])), "", 0, 0),
    "AND": (lambda b, *a: all(_logical(b, a)), "|r", 1, _ANY),
    "OR": (lambda b, *a: any(_logical(b, a)), "|r", 1, _ANY),
    "NOT": (lambda b, v: not to_bool(v), "v", 1, 1),
    "TRUE": (lambda b: True, "", 0, 0), "FALSE": (lambda b: False, "", 0, 0), "NA": (lambda b: NA, "", 0, 0),
    "ISBLANK": (_is(lambda v: v is None), "v", 1, 1),
    "ISNUMBER": (_is(lambda v: type(v) is float), "v", 1, 1),
    "ISTEXT": (_is(lambda v: isinstance(v, str)), "v", 1, 1),
    "ISLOGICAL": (_is(lambda v: isinstance(v, bool)), "v", 1, 1),
    "ISERROR": (_is(lambda v: isinstance(v, Error)), "v", 1, 1),
    "ISERR": (_is(lambda v: isinstance(v, Error) and v is not NA), "v", 1, 1),
    "ISNA": (_is(lambda v: v is NA), "v", 1, 1),
    "N": (lambda b, v: v if isinstance(v, (Error, float)) else 1.0 if v is True else 0.0, "s", 1, 1),
    "MATCH": (_match, "vrv", 2, 3), "INDEX": (_index, "avv", 2, 3), "OFFSET": (_offset, "rssss", 3, 5),
    "VLOOKUP": (_table_lookup(False), "srss", 3, 4), "HLOOKUP": (_table_lookup(True), "srss", 3, 4),
    "LOOKUP": (_lookup, "sar", 2, 3),
    "ROW": (_where(True), "r", 0, 1), "COLUMN": (_where(False), "r", 0, 1),
    "ROWS": (_size(True), "r", 1, 1), "COLUMNS": (_size(False), "r", 1, 1),
    "LEN": (lambda b, s: float(len(to_text(s))), "v", 1, 1),
    "LEFT": (lambda b, s, n=1.0: to_text(s)[:_whole(n)], "vv", 1, 2), "RIGHT": (_right, "vv", 1, 2), "MID": (_mid, "vvv", 3, 3),
    "UPPER": (lambda b, s: to_text(s).upper(), "v", 1, 1), "LOWER": (lambda b, s: to_text(s).lower(), "v", 1, 1),
    "TRIM": (lambda b, s: re.sub(" +", " ", to_text(s)).strip(" "), "v", 1, 1),
    "EXACT": (lambda b, x, y: to_text(x) == to_text(y), "vv", 2, 2),
    "FIND": (_find_text, "vvv", 2, 3), "SEARCH": (_search_text, "vvv", 2, 3), "SUBSTITUTE": (_substitute, "vvvv", 3, 4),
    "REPT": (lambda b, s, n: to_text(s) * _whole(n), "vv", 2, 2),
    "CONCATENATE": (lambda b, *a: "".join(to_text(v) for v in a), "|v", 1, _ANY),
    "CONCAT": (lambda b, *a: "".join(_joined(b, a)), "|r", 1, _ANY), "TEXTJOIN": (_text_join, "ss|r", 3, _ANY),
    "VALUE": (_value_of, "v", 1, 1), "TEXT": (lambda b, v, f: number_format(v, to_text(f)), "vv", 2, 2),
    "NPV": (_npv, "s|r", 2, _ANY),
    "PMT": (_annuity("PMT"), "sssss", 3, 5), "PV": (_annuity("PV"), "sssss", 3, 5), "FV": (_annuity("FV"), "sssss", 3, 5),
}
# functions that work out only the arguments they turn out to need: (name of the method, fewest, most)
_LAZY = {"IF": ("_if", 2, 3), "IFERROR": ("_if_error", 2, 2), "IFNA": ("_if_error", 2, 2), "CHOOSE": ("_choose", 2, _ANY),
         "IFS": ("_ifs", 2, _ANY), "SWITCH": ("_switch", 3, _ANY), "XLOOKUP": ("_xlookup", 3, 6)}


def _kinds(spec: str, n: int) -> str:
    head, _, cycle = spec.partition("|")
    while cycle and len(head) < n:
        head += cycle
    return head[:n]


# ------------------------------------------------------------------ working out the cells

class _Formula:
    __slots__ = ("text",)

    def __init__(self, text):
        self.text = text


class _TableCell:
    """A cell of a what-if table: the figure at the head of its column with the scenario of its row put in."""
    __slots__ = ("head", "scenario", "input")

    def __init__(self, head, scenario, input_):
        self.head, self.scenario, self.input = head, scenario, input_


def cell_name(key, titles) -> str:
    return f"{titles[key[0]]}!{get_column_letter(key[2])}{key[1]}"


class _Pass:
    """One calculation of the workbook. The what-if table makes a further one for each scenario, with the
    scenario cell set to that row's number, as Excel does."""

    def __init__(self, book: "Calculator", swapped: Optional[dict] = None):
        self.book, self.cells, self.swapped = book, book.cells, swapped or {}
        self.memo: dict = {}
        self.loops: List[list] = []
        self.here = ("", 1, 1)
        self.over_blocks = False

    # ---- cells
    def get(self, key):
        cell = self.cells[key[0]].get((key[1], key[2]))
        if self.swapped and key in self.swapped:
            return self.swapped[key]
        if type(cell) is not _Formula and type(cell) is not _TableCell:
            return cell
        v = self.memo.get(key, _NOT_YET)
        if v is _NOT_YET:
            raise _Need(key)
        if v is LOOP:
            raise _OnLoop()
        return v

    def work_out(self, key):
        """The value of a cell and of all it rests on. Formulas wait on a list rather than on each other, so a
        long chain of years cannot exhaust Python, and a cell that is needed while it waits is a loop."""
        waiting, place = [key], {key: 0}
        while waiting:
            k = waiting[-1]
            try:
                v = self.formula(k)
            except _Need as n:
                if n.key in place:
                    ring = waiting[place[n.key]:]
                    self.loops.append(ring)
                    for x in ring:
                        self.memo[x] = LOOP
                        del place[x]
                    del waiting[-len(ring):]
                    continue
                place[n.key] = len(waiting)
                waiting.append(n.key)
                continue
            except _OnLoop:
                v = LOOP
            self.memo[k] = v
            waiting.pop()
            del place[k]
        return self.memo[key]

    def formula(self, key):
        cell = self.cells[key[0]][(key[1], key[2])]
        self.here, self.over_blocks = key, False
        if type(cell) is _TableCell:
            return self.table_cell(cell)
        try:
            node = _parse(cell.text)
            if node[0] == "op" and node[1] in "+-":    # only the last step of a formula is settled, and not inside brackets
                a, b = to_number(self.ev(node[2], "v")), to_number(self.ev(node[3], "v"))
                b = -b if node[1] == "-" else b
                v = _clean(a + b)
                return _settle(a, b, v) if type(v) is float else v
            v = self.ev(node, "v")
        except _Travels as e:
            return e.error
        except (_Need, _OnLoop, CannotCalculate):
            raise
        except _Stop as e:
            raise CannotCalculate([(cell_name(key, self.book.titles), str(e))]) from None
        except Exception as e:                         # a case nobody thought of: say where, never leave a figure out silently
            raise CannotCalculate([(cell_name(key, self.book.titles), f"{cell.text[:80]} ({type(e).__name__})")]) from e
        return 0.0 if v is None else v

    def table_cell(self, cell):
        if self.swapped:
            raise CannotCalculate([(cell_name(self.here, self.book.titles), "a what-if table that rests on itself")])
        scenario = self.get(cell.scenario)
        # a formula in the scenario column gives a new number, a blank gives an empty scenario cell
        run = self.book.scenario(cell.input, scenario)
        v = run.value(cell.head)
        if v is LOOP:
            raise _OnLoop()
        return 0.0 if v is None else v

    def value(self, key):
        try:
            return self.get(key)
        except _Need:
            return self.work_out(key)
        except _OnLoop:
            return LOOP

    # ---- blocks
    def used(self, blocks) -> Tuple[int, int]:
        """Rows and columns worth reading: a whole column is cut off below the last used row of its sheet."""
        rows = max(min(b.r2, self.book.extent[b.sheet][0]) - b.r1 + 1 for b in blocks)
        cols = max(min(b.c2, self.book.extent[b.sheet][1]) - b.c1 + 1 for b in blocks)
        return max(rows, 0), max(cols, 0)

    def at(self, block, r, c):
        if isinstance(block, Grid):
            return block.data[r][c]
        return self.get((block.sheet, block.r1 + r, block.c1 + c))

    def values(self, block):
        """The values of a block, empty cells beyond the used part left out."""
        if isinstance(block, Grid):
            return [v for row in block.data for v in row]
        rows, cols = self.used([block])
        return [self.get((block.sheet, block.r1 + r, block.c1 + c)) for r in range(rows) for c in range(cols)]

    grid_values = values

    def grid(self, v) -> Grid:
        if isinstance(v, Grid):
            return v
        if not isinstance(v, Ref):
            return Grid([[None if v is MISSING else v]])
        if v.rows == MAX_ROW or v.cols == MAX_COL:
            raise _Stop("a whole row or column worked out cell by cell; give the range its first and last row")
        return Grid([[self.get((v.sheet, r, c)) for c in range(v.c1, v.c2 + 1)] for r in range(v.r1, v.r2 + 1)])

    def one(self, v):
        """One value out of a block: the cell in the row or column of the formula, as Excel takes it."""
        if isinstance(v, Grid):
            raise _Stop("a block of values where one value is wanted")
        if not isinstance(v, Ref):
            return v
        if v.single:
            return self.get((v.sheet, v.r1, v.c1))
        _, r, c = self.here
        if v.cols == 1 and v.r1 <= r <= v.r2:
            return self.get((v.sheet, r, v.c1))
        if v.rows == 1 and v.c1 <= c <= v.c2:
            return self.get((v.sheet, v.r1, c))
        return VALUE

    # ---- formulas. `mode` says what the place wants: v one value, r a block of cells as it stands, a values over a block
    def ev(self, node, mode):
        what = node[0]
        if what == "val":
            return node[1]
        if what == "ref":
            sheet = self.here[0] if node[1] is None else self.book.sheet_key(node[1])
            ref = Ref(sheet, *node[2:])
            return self.one(ref) if mode == "v" else ref
        if what == "par":
            return self.ev(node[1], mode)
        if what == "op":
            return self.spread(lambda a, b: self.operate(node[1], a, b), [self.ev(node[2], "a" if mode == "a" else "v"), self.ev(node[3], "a" if mode == "a" else "v")])
        if what in ("neg", "pct", "pos"):
            run = {"neg": lambda v: _clean(-to_number(v)), "pct": lambda v: _clean(to_number(v) / 100), "pos": lambda v: v}[what]
            return self.spread(run, [self.ev(node[1], "a" if mode == "a" else "v")])
        v = self.call(node[1], node[2], mode)
        return self.one(v) if mode == "v" else v

    @staticmethod
    def operate(op, a, b):
        try:
            v = _OPERATORS[op](a, b)
        except OverflowError:
            return NUM
        return _clean(v) if type(v) is float else v

    def spread(self, run, args, blocks=()):
        """run() on single values, or on each place of the blocks among the arguments. `blocks` are the
        arguments that stay whole."""
        def guarded(vs):
            try:
                return run(*vs)
            except _Travels as e:
                return e.error
        spreading = [i for i, a in enumerate(args) if i not in blocks and (isinstance(a, Grid) or isinstance(a, Ref) and not a.single)]
        args = [self.one(a) if isinstance(a, Ref) and a.single and i not in blocks else a for i, a in enumerate(args)]
        if not spreading:
            return guarded(args)
        for i in spreading:
            args[i] = self.grid(args[i])
        rows, cols = max(args[i].rows for i in spreading), max(args[i].cols for i in spreading)

        def pick(g, r, c):
            r, c = 0 if g.rows == 1 else r, 0 if g.cols == 1 else c           # one row or column is used over and over
            return g.data[r][c] if r < g.rows and c < g.cols else NA
        out = []
        for r in range(rows):
            line = [guarded([pick(a, r, c) if i in spreading else a for i, a in enumerate(args)]) for c in range(cols)]
            if any(isinstance(v, (Ref, Grid)) for v in line):
                raise _Stop("a lookup of a whole range at once")
            out.append(line)
        return Grid(out)

    def call(self, name, args, mode):
        if name in _LAZY:
            try:
                return getattr(self, _LAZY[name][0])(name, args, mode)
            except _Travels as e:
                return e.error
        run, spec, _, _ = _FUNCTIONS[name]
        kinds = _kinds(spec, len(args))
        got = []
        for a, kind in zip(args, kinds):
            if a is MISSING:
                got.append(MISSING)
                continue
            if kind == "s":
                v = self.ev(a, "a" if mode == "a" else "r")
                if isinstance(v, Grid) or isinstance(v, Ref) and not v.single:
                    raise _Stop(f"{name} over a whole range")
                got.append(self.one(v))
            else:
                got.append(self.ev(a, "a" if mode == "a" or kind == "a" else kind))
        whole = [i for i, k in enumerate(kinds) if k in "ra"]
        outer, self.over_blocks = self.over_blocks, mode == "a"

        def guarded(*vs):
            for v, kind in zip(vs, kinds):
                if isinstance(v, Error) and kind in "ra" and spec[0] != "|":
                    return v                           # no range to work on, as in ROWS(#REF!)
            v = run(self, *vs)
            return _clean(v) if type(v) is float else v
        try:
            return self.spread(guarded, got, whole)
        except OverflowError:
            return NUM
        finally:
            self.over_blocks = outer

    # ---- the functions that choose
    def _if(self, name, args, mode):
        test = self.scalar(args[0])
        if isinstance(test, Error):
            return test
        if to_bool(test):
            pick = args[1]
        elif len(args) > 2:
            pick = args[2]
        else:
            return False
        return self.branch(pick, mode)

    def scalar(self, node):
        if node is MISSING:
            return None
        try:
            return self.ev(node, "v")
        except _Travels as e:
            return e.error

    def branch(self, node, mode):
        """The part chosen. Inside SUMPRODUCT a range stays a range, but sums in it are not spread over it."""
        return 0.0 if node is MISSING else self.ev(node, "v" if mode == "v" else "r")

    def _if_error(self, name, args, mode):
        v = 0.0 if args[0] is MISSING else self.scalar(args[0])
        if isinstance(v, Error) and (name == "IFERROR" or v is NA):
            return 0.0 if args[1] is MISSING else self.scalar(args[1])
        return v

    def _choose(self, name, args, mode):
        which = self.scalar(args[0])
        n = math.trunc(to_number(which))
        return self.branch(args[n], mode) if 1 <= n < len(args) else VALUE

    def _ifs(self, name, args, mode):
        if len(args) % 2:
            raise _Stop("IFS with a test that has no value")
        for test, then in zip(args[0::2], args[1::2]):
            t = self.scalar(test)
            if isinstance(t, Error):
                return t
            if to_bool(t):
                return self.branch(then, mode)
        return NA

    def _switch(self, name, args, mode):
        v = self.scalar(args[0])
        if isinstance(v, Error):
            return v
        rest = args[1:]
        for when, then in zip(rest[0::2], rest[1::2]):
            w = self.scalar(when)
            if isinstance(w, Error):
                return w
            if _equal(v, w):
                return self.branch(then, mode)
        return self.branch(rest[-1], mode) if len(rest) % 2 else NA

    def _xlookup(self, name, args, mode):
        what = self.scalar(args[0])
        if isinstance(what, Error):
            return what
        keys, result = self.ev(args[1], "r"), self.ev(args[2], "r")
        how = to_number(self.scalar(args[4])) if len(args) > 4 else 0
        way = to_number(self.scalar(args[5])) if len(args) > 5 and args[5] is not MISSING else 1
        if how not in (0, 1, -1) or way not in (1, -1) or not isinstance(keys, Ref) or not isinstance(result, Ref):
            raise _Stop("this form of XLOOKUP")
        line = _line(self, keys)
        if line is None:
            return VALUE
        down = keys.cols == 1 and keys.rows > 1 or keys.single and result.rows == 1
        if (keys.rows != result.rows) if down else (keys.cols != result.cols):
            return VALUE
        i = self.nearest(what, line, int(how), way)
        if i is None:
            return NA if len(args) < 4 or args[3] is MISSING else self.branch(args[3], mode)
        r, c = (i, 0) if down else (0, i)
        return Ref(result.sheet, result.r1 + r, result.c1 + c,
                   result.r1 + r if down else result.r2, result.c2 if down else result.c1 + c)

    @staticmethod
    def nearest(what, line, how, way):
        """XLOOKUP needs no sorted list: the match itself, else the next one below (-1) or above (1)."""
        what = 0.0 if what is None else what
        best = None
        for i, v in (enumerate(line) if way == 1 else reversed(list(enumerate(line)))):
            if _kind(v) != _kind(what):
                continue
            order = (0 if _same_text(v, what) else 2) if how == 0 and isinstance(v, str) else (v > what) - (v < what) if type(v) is float else compare(v, what)
            if order == 0:
                return i
            if how and order == how and (best is None or compare(v, best[1]) == -how):
                best = (i, v)
        return best[0] if best else None


class Calculator:
    """Every formula of an openpyxl workbook, worked out."""

    def __init__(self, wb):
        self.titles: Dict[str, str] = {}
        self.cells: Dict[str, dict] = {}
        self.extent: Dict[str, Tuple[int, int]] = {}
        trouble: List[Tuple[str, str]] = []
        if wb.epoch.year != 1899:
            trouble.append(("the workbook", "dates counted from 1904"))
        for ws in wb.worksheets:
            key = ws.title.lower()
            self.titles[key], self.cells[key] = ws.title, {}
        for ws in wb.worksheets:
            self.read(ws, trouble)
        if trouble:
            raise CannotCalculate(trouble)
        self.main = _Pass(self)
        self.scenarios: dict = {}

    def read(self, ws, trouble):
        key, cells = ws.title.lower(), self.cells[ws.title.lower()]
        tables = []
        for (r, c), cell in ws._cells.items():
            v = cell.value
            if v is None or v == "" and cell.data_type != "f":            # Excel reads an empty text in a file as a blank cell
                continue
            name = f"{ws.title}!{cell.coordinate}"
            if isinstance(v, DataTableFormula):
                tables.append((name, r, c, v))
            elif isinstance(v, ArrayFormula):
                trouble.append((name, "an array formula in curly brackets"))
            elif cell.data_type == "f":
                try:
                    self.check(_parse(v), name)
                except _Stop as e:
                    trouble.append((name, str(e)))
                except Exception:                      # the formula could not even be split into its parts
                    trouble.append((name, f"the formula {str(v)[:60]}"))
                cells[(r, c)] = _Formula(v)
            elif cell.data_type == "e":
                cells[(r, c)] = ERRORS.get(str(v).upper(), NA)
            elif isinstance(v, bool) or isinstance(v, str):
                cells[(r, c)] = v
            elif isinstance(v, (int, float)):
                cells[(r, c)] = float(v)
            elif isinstance(v, (dt.datetime, dt.date, dt.time, dt.timedelta)):
                cells[(r, c)] = float(to_excel(v))
            else:
                trouble.append((name, f"a value of the kind {type(v).__name__}"))
        for name, r, c, t in tables:
            self.read_table(key, name, r, c, t, trouble)
        self.extent[key] = (max((r for r, _ in cells), default=0), max((c for _, c in cells), default=0))

    def read_table(self, key, name, r, c, t, trouble):
        """A one-way what-if table with its scenarios down the left side, the only kind the Variance tab has."""
        block, spot = _reference(str(t.ref)), _reference(str(t.r1 or ""))
        on = lambda flag: str(flag).lower() in ("1", "true")
        if block is None or spot is None or on(t.dt2D) or on(t.dtr) or on(t.del1) or block[2] < 2 or block[1] < 2:
            trouble.append((name, "a what-if table of another kind"))
            return
        _, r1, c1, r2, c2 = block
        for row in range(r1, r2 + 1):
            for col in range(c1, c2 + 1):
                self.cells[key][(row, col)] = _TableCell((key, r1 - 1, col), (key, row, c1 - 1), (key, spot[1], spot[2]))

    def check(self, node, name):
        """A reference to a tab that is not there would be asked for only when its turn comes; say so at the start."""
        if node is MISSING or not isinstance(node, tuple):
            return
        if node[0] == "ref":
            if node[1] is not None:
                self.sheet_key(node[1])
            return
        for part in node[1:]:
            for sub in part if isinstance(part, list) else [part]:
                self.check(sub, name)

    def sheet_key(self, title: str) -> str:
        key = title.lower()
        if key not in self.cells:
            raise _Stop(f"the tab {title!r}, which is not in the workbook")
        return key

    def scenario(self, input_, value) -> _Pass:
        at = (input_, value)
        if at not in self.scenarios:
            self.scenarios[at] = _Pass(self, {input_: value})
        return self.scenarios[at]

    def calculate(self) -> "Calculator":
        for sheet, cells in self.cells.items():
            for (r, c), cell in cells.items():
                if type(cell) in (_Formula, _TableCell):
                    self.main.value((sheet, r, c))
        return self

    def value(self, sheet: str, row: int, col: int):
        """The value of a cell. None is a blank cell, or one that a circular reference leaves without a figure."""
        v = self.main.value((sheet.lower(), row, col))
        return None if v is LOOP else v

    def results(self):
        """(sheet title, row, column, value) of every formula and what-if cell; value None where a loop leaves none."""
        for sheet, cells in self.cells.items():
            for (r, c), cell in cells.items():
                if type(cell) in (_Formula, _TableCell):
                    yield self.titles[sheet], r, c, self.value(sheet, r, c)

    @property
    def loops(self) -> List[List[str]]:
        """Circular references, each as the list of its cells ("Income Statement!N82")."""
        rings = self.main.loops + [ring for p in self.scenarios.values() for ring in p.loops]
        out, seen = [], set()
        for ring in rings:
            if not seen & set(ring):
                out.append([cell_name(k, self.titles) for k in ring])
            seen |= set(ring)
        return out
