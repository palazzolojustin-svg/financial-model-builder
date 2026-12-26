"""The inputs page: its starting state, and what its answers become.

`initial_state` fills the page (assets/inputs_page.html) from the parsed data: the setup
line, one proposed driver per revenue line and cost line, the statement drivers, the case
weights. `state_from_inputs` does the same from an older inputs workbook, so a model built
the old way can be carried over.

`answers_from_state` gives the answers the page's Done button would send, for a session whose
browser cannot reach the page; `with_answers` types into the state what was said in the chat.

`resolve` turns the page's answers into the dict `spec_builder.build_spec` consumes (the
shape `inputs_workbook.read_inputs` returns), plus the fill rules for the cells left blank.
What the analyst typed as numbers is taken as typed. What the analyst wrote in words (how a
new driver shows up on the build, how to fill the blanks, a side build, an extra Variance
row) is read by a small matcher where the wording is plain, and otherwise listed as an open
item for the session to settle in a decisions file:

  {"setup": {...},                       any setup key of the model, overriding the page
   "revenue_tree": [...], "cost_tree": [...], "mapping": [...],     as on the old workbook's tabs (each replaces the proposed one whole)
   "revenue_tree_add": [...], "cost_tree_add": [...],               lines added to the tree in force (or replacing the line with the same id)
   "drivers": {"<page id or name>": {"id", "type", "target", "format", "formula", "fy", "cased",
                                     "drop", "read": "one line for the build notes"}},
   "extra_drivers": [...],               driver rows that are not on the page
   "values": {"<driver id>": {"<Case>": {"<period>": value or formula}}},
   "driver_fill": {"<driver id>": {"base": {...}, "cases": {...}}},  see fill.py
   "multiples": {"<Case>": {"<target label>": x}}, "weights": {"<Case>": 0.4}, "tearsheet_blocks": [...],
   "dcf": {...}, "side_builds_specs": [...],
   "driver_links": {"<driver id>": {"<period>": "='Tab'!F3", "*": "={side:Tab!row}/10000"}},    "*" is every period without its own link
   "variance_tab": {"extra_rows": [...], "street_series": {...}},      an extra row may carry its own comparison figures ("street": {period: figure}),
                                         which is where buyside or guidance numbers go
   "kpi_history": {"<data label>": {"<period>": figure}},               history the files do not have (replaces that label's series)
   "data_fixes": {"<data label>" or "<data label>|<section>": {"<period>": figure, "_from": "where it came from"}},
                                         a figure for a data line: a reported number the printouts do not have yet, or a misprint put right
   "settled": {"<open item id>": "how it was handled"}}
"""
from __future__ import annotations

import datetime as dt
import math
import re
import sys
from typing import Dict, List, Optional, Tuple

from . import canon, street
from .inputs_workbook import _default_sub, propose_inputs
from .periods import loose_pid, parse_pid, period_keys

FIVE = ["Disaster", "Bear", "Base", "Bull", "Blowout"]
THREE = ["Bear", "Base", "Bull"]
STATEMENT_IDS = [x[0] for x in canon.DEFAULT_DRIVERS]
SECTION_NAME = {"is": "Income Statement", "bs": "Balance Sheet", "cf": "Cash Flow"}
DCF_KEYS = {"valuation_date": "text", "tax_rate": "%", "rfr": "%", "beta": "n", "erp": "%", "kd_after_tax": "%", "equity_weight": "%", "diluted_shares": "n"}
VARIANCE_KEYS = {"revenue": "rev", "gross profit": "gp", "ebitda": "ebitda", "ebit": "ebit", "eps": "eps"}
# the page's setup boxes -> the model's setup keys
SETUP_MAP = [("ticker", "ticker"), ("currency", "reporting_currency"), ("units", "units"), ("lastReported", "last_actual_quarter"),
             ("through", "last_quarterly_estimate"), ("annualYears", "annual_only_years"), ("company", "company_name"),
             ("exchange", "exchange"), ("priceFeed", "ticker_code"), ("priceSource", "price_source"), ("fallbackPrice", "current_price"),
             ("historyStarts", "first_hist_quarter"), ("annualHistory", "annual_hist_years"), ("fyEnd", "fiscal_year_end_month"),
             ("author", "author"), ("comments", "comments_policy"), ("coverTab", "cover_tab"), ("metric", "valuation_multiple"),
             ("position", "position")]
# drivers whose zero is the neutral assumption when nothing is said, and the page's words for each default
ZERO_BY_DEFAULT = {"other_nonop", "adj_other", "debt_change", "buybacks"}
SRC_CONSENSUS, SRC_HISTORY, SRC_ZERO = "Bloomberg consensus", "Recent history", "Zero"
SRC_OTHER, SRC_CAPIQ = "Other file in the folder", "CapIQ export"       # estimates Bloomberg does not carry, by where they sit


# ----------------------------------------------------------------------------- small helpers
def default_author() -> str:
    """The name Office stamps on this user's own workbooks (Windows), else empty."""
    if not sys.platform.startswith("win"):
        return ""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\Common\UserInfo") as key:
            return str(winreg.QueryValueEx(key, "UserName")[0] or "").strip()
    except OSError:
        return ""


def page_pid(label) -> Optional[str]:
    """A period as the page or the analyst writes it ('4Q26E', '3Q2026', 'FY29E', 'FY2029', '2029')
    as the model's period id ('4Q26', 'FY2029'); None when it is not a period."""
    return loose_pid(label)


def decisions_in_model_periods(decisions: Optional[dict]) -> Tuple[dict, List[str]]:
    """The decisions with every period written as the model's id ('4Q26E' and 'FY29E' become '4Q26' and
    'FY2029') wherever they key figures: the cells under values and driver_links, fill-rule values, extra
    Variance rows, data fixes, KPI history and the period tables of side builds. Returns (a copy, the keys
    that are not periods)."""
    import copy
    dec = copy.deepcopy(decisions or {})
    unread: List[str] = []

    def rule(r, where):
        if not isinstance(r, dict):
            return
        if isinstance(r.get("values"), dict):
            r["values"] = period_keys(r["values"], unread, where)
        if r.get("through") not in (None, ""):
            if loose_pid(r["through"]):
                r["through"] = loose_pid(r["through"])
            else:
                unread.append(f"{where}: through {r['through']}")
        for k in ("base", "then"):
            rule(r.get(k), where)

    for did, r in (dec.get("driver_fill") or {}).items():
        rule(r, f"driver_fill, {did}")
    for row in ((dec.get("variance_tab") or {}).get("extra_rows") or []):
        if isinstance(row, dict) and isinstance(row.get("street"), dict):
            row["street"] = period_keys(row["street"], unread, f"variance_tab.extra_rows, {row.get('name') or row.get('line') or 'row'}")
    for did, by_case in (dec["values"].items() if isinstance(dec.get("values"), dict) else []):
        for case, cells in (list(by_case.items()) if isinstance(by_case, dict) else []):
            if isinstance(cells, dict):
                by_case[case] = period_keys(cells, unread, f"values, {did}, {case}")
    for did, cells in (list(dec["driver_links"].items()) if isinstance(dec.get("driver_links"), dict) else []):
        if isinstance(cells, dict):
            dec["driver_links"][did] = period_keys(cells, unread, f"driver_links, {did}")
    for key in ("data_fixes", "kpi_history"):
        block = dec.get(key)
        if isinstance(block, dict):
            for label, vals in list(block.items()):
                if isinstance(vals, dict):
                    block[label] = period_keys(vals, unread, f"{key}, {label}")
    for s in dec.get("side_builds_specs") or []:
        if not isinstance(s, dict):
            continue
        for t in s.get("period_tables") or []:
            if not isinstance(t, dict):
                continue
            if t.get("from") and loose_pid(t["from"]):
                t["from"] = loose_pid(t["from"])
            lines = t.get("lines") or t.get("line_ids") or {}
            for lk, line in (lines.items() if isinstance(lines, dict) else []):
                if isinstance(line, dict) and isinstance(line.get("values"), dict):
                    line["values"] = period_keys(line["values"], unread, f"side_builds_specs, {s.get('name') or 'side build'}, {lk}")
    return dec, unread


_OBJECTS = ("settled", "weights", "multiples", "values", "driver_links", "driver_fill", "drivers", "setup", "dcf", "tearsheet",
            "variance_tab", "data_fixes", "kpi_history")
_LISTS = ("notes", "side_builds_specs", "extra_drivers", "revenue_tree", "cost_tree", "revenue_tree_add", "cost_tree_add",
          "tearsheet_blocks", "guidance", "buyside")
FILL_SOURCES = ("consensus", "history", "last_actual", "avg4", "median4", "zero", "hold", "flat", "values", "prior_year", "growth", "formula")


def _plain(v):
    """A figure as a number: a number itself, or plain digits in quotes ("0.1"); None for anything else."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v if math.isfinite(v) else None
    if isinstance(v, str) and re.fullmatch(r"\s*[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?\s*", v):
        return float(v)
    return None


def _name(v):
    """An id or a label as text: a string that is not empty, or a whole number written without quotes; None for anything else."""
    if isinstance(v, bool):
        return None
    if isinstance(v, int):
        return str(v)
    return v if isinstance(v, str) and v.strip() else None


# fields of a tree line, a driver or a price target that hold a name or words
_WORDS = ("label", "parent", "kind", "section", "segment", "target", "type", "format", "formula", "fy", "fy_rule", "target_sub", "read",
          "data_label", "data_section", "annual_data_label", "annual_data_section", "sbc_data_label", "volume_id", "price_id", "price_basis",
          "basis", "metric_period", "blended_label")


def _row_words(row: dict) -> Optional[str]:
    """The first field of an extra Variance row that holds a name or words and was given as something else (None when there is none)."""
    from .spec_builder import ROW_WORDS
    return next((k for k in ROW_WORDS if row.get(k) is not None and not isinstance(row[k], str)), None)


def _not_words(item: dict) -> Optional[str]:
    """The first field of an entry that holds a name or words and was given as something else (None when there is none);
    a whole number is taken as the text it spells."""
    for k in _WORDS:
        v = item.get(k)
        if v is None or isinstance(v, str):
            continue
        if isinstance(v, int) and not isinstance(v, bool):
            item[k] = str(v)
            continue
        return k
    return None


def _one_line(row: dict) -> bool:
    """True for a driver row that is not cased: one Active line. The same reading as the build's."""
    return str(row.get("cased", "Y")).strip().lower() not in ("y", "yes", "true", "1", "x")


def _multiple(v):
    """A multiple as a number: 24, "24" or "24x"; None for anything else."""
    return _plain(re.sub(r"\s*[xX]\s*$", "", v) if isinstance(v, str) else v)


def _is_formula(v) -> bool:
    return isinstance(v, str) and v.strip().startswith("=")


def _link_problem(link: dict) -> Optional[str]:
    """What is wrong with the fields of one base rule, in words (None when nothing is); a figure given in
    quotes is made a number."""
    src = link["from"]
    if src == "flat":
        n = _plain(link.get("value"))
        if n is None:
            return 'flat takes "value", a number'
        link["value"] = n
    elif src == "values":
        vals = link.get("values")
        if not isinstance(vals, dict) or not vals:
            return 'values takes "values", an object of period: figure'
        for p, v in list(vals.items()):
            if v is None:
                del vals[p]
            elif _is_formula(v):
                vals[p] = v.strip()
            else:
                n = _plain(v)
                if n is None:
                    return f"the figure for {p} is not a number"
                vals[p] = n
    elif src == "formula" and not _is_formula(link.get("formula")):
        return 'formula takes "formula", starting with ='
    elif src == "formula":
        link["formula"] = link["formula"].strip()
    elif src == "growth" and link.get("rate") is None:
        return 'growth takes "rate", a number: 0.05 for 5% on the same quarter a year earlier'
    for k in ("rate", "add"):
        if link.get(k) is not None:
            n = _plain(link[k])
            if n is None:
                return f'"{k}" is a number'
            link[k] = n
    return None


def _cases_problem(spread) -> Optional[str]:
    """What is wrong with the case spread of a fill rule, in words (None when nothing is)."""
    if not isinstance(spread, dict):
        return "cases is an object (step, offsets, scale or same_as_base)"
    for k in ("offsets", "scale"):
        if spread.get(k) is None:
            continue
        if not isinstance(spread[k], dict):
            return f"cases.{k} is an object of case: number"
        for case, x in list(spread[k].items()):
            if x is None:
                del spread[k][case]
                continue
            n = _plain(x)
            if n is None:
                return f"cases.{k}.{case} is not a number"
            spread[k][case] = n
    if spread.get("step") is not None:
        n = _plain(spread["step"])
        if n is None:
            return "cases.step is a number"
        spread["step"] = n
    return None


def decisions_in_shape(decisions) -> Tuple[dict, List[str]]:
    """A copy of the decisions with every part in the shape the reader takes, and the parts that were not
    (each is left out, never half-read). Two shorthands are taken as meant: a list of ids under "settled",
    and a fill rule or a base given as the name of its source ("consensus", "hold"); a figure given as
    plain digits in quotes ("0.1", a multiple as "24x") is made a number. Checked: the kind of every key,
    the entries of the lists that are read by name, the cells under values and driver_links, multiples,
    weights, the fields of each fill rule, the extra Variance rows and the named Street lines, the DCF
    inputs, data fixes and KPI history. A side build's own shape is checked when it is built."""
    import copy
    if decisions is None:
        return {}, []
    if not isinstance(decisions, dict):
        return {}, ["the decisions file as a whole (an object of keys is expected)"]
    dec = copy.deepcopy(decisions)
    wrong: List[str] = []
    if isinstance(dec.get("settled"), list):
        dec["settled"] = {str(x): "" for x in dec["settled"]}
    if isinstance(dec.get("notes"), str):
        dec["notes"] = [dec["notes"]]
    for key in _OBJECTS:
        if dec.get(key) is not None and not isinstance(dec[key], dict):
            wrong.append(f"{key} (an object is expected, with a value under each name)")
            del dec[key]
    for key in _LISTS:
        if dec.get(key) is not None and not isinstance(dec[key], list):
            wrong.append(f"{key} (a list is expected)")
            del dec[key]
    for key in ("values", "driver_links", "multiples"):
        for name, v in list((dec.get(key) or {}).items()):
            if not isinstance(v, dict):
                wrong.append(f"{key}.{name} (an object is expected)")
                del dec[key][name]
    for name, v in list((dec.get("drivers") or {}).items()):
        if isinstance(v, str) and v.strip().lower() == "drop":
            dec["drivers"][name] = {"drop": True}
        elif not isinstance(v, dict):
            wrong.append(f"drivers.{name} (an object is expected)")
            del dec["drivers"][name]
        elif _not_words(v):
            wrong.append(f'drivers.{name} ("{_not_words(v)}" is a name or words in quotes)')
            del dec["drivers"][name]
    for name, v in list((dec.get("weights") or {}).items()):
        n = _plain(v)
        if n is None:
            wrong.append(f"weights.{name} (a number is expected: 0.4 for 40%)")
            del dec["weights"][name]
        else:
            dec["weights"][name] = n
    for key, must in (("revenue_tree", "id"), ("cost_tree", "id"), ("tearsheet_blocks", "label")):     # read whole: one bad entry and the list is not used
        for i, item in enumerate(dec.get(key) or [], 1):
            if not isinstance(item, dict) or _name(item.get(must)) is None:
                wrong.append(f'{key}, entry {i} (an object with "{must}" is expected)')
                del dec[key]
                break
            item[must] = _name(item[must])
            if _not_words(item):
                wrong.append(f'{key}, entry {i} ("{_not_words(item)}" is a name or words in quotes)')
                del dec[key]
                break
    for key in ("revenue_tree_add", "cost_tree_add", "extra_drivers"):                               # read entry by entry
        if isinstance(dec.get(key), list):
            kept = []
            for i, item in enumerate(dec[key], 1):
                if not isinstance(item, dict) or _name(item.get("id")) is None:
                    wrong.append(f'{key}, entry {i} (an object with "id" is expected)')
                elif _not_words(item):
                    wrong.append(f'{key}, entry {i} ("{_not_words(item)}" is a name or words in quotes)')
                else:
                    item["id"] = _name(item["id"])
                    kept.append(item)
            dec[key] = kept
    mp = dec.get("mapping")
    if mp is not None and not ((isinstance(mp, list) and all(isinstance(x, dict) and _name(x.get("id")) is not None and not _not_words(x) for x in mp))
                               or (isinstance(mp, dict) and all(isinstance(x, dict) and not _not_words(x) for x in mp.values()))):
        wrong.append('mapping (a list of lines, each an object with "id", or an object of patches keyed by line id)')
        del dec["mapping"]
    for did, by_case in list((dec.get("values") or {}).items()):
        for case, cells in list(by_case.items()):
            if not isinstance(cells, dict):
                wrong.append(f"values.{did}.{case} (under the driver comes the case, Base or Active, and under the case an object of period: figure)")
                del by_case[case]
                continue
            for p, v in list(cells.items()):
                if v is None:
                    continue
                if _is_formula(v):
                    cells[p] = v.strip()
                    continue
                n = _plain(v)
                if n is None:
                    wrong.append(f"values.{did}.{case}.{p} (a number, or a formula starting with =, is expected)")
                    del cells[p]
                else:
                    cells[p] = n
    for did, cells in list((dec.get("driver_links") or {}).items()):
        for p, v in list(cells.items()):
            if _is_formula(v):
                cells[p] = v.strip()
                continue
            n = _plain(v)
            if n is None:
                wrong.append(f"driver_links.{did}.{p} (a formula starting with = is expected)")
                del cells[p]
            else:
                cells[p] = n
    for case, by_label in list((dec.get("multiples") or {}).items()):
        for label, v in list(by_label.items()):
            n = None if v is None else _multiple(v)
            if v is not None and n is None:
                wrong.append(f"multiples.{case}.{label} (a number is expected: 24 for 24x)")
            if n is None:
                del by_label[label]
            else:
                by_label[label] = n
    fills = dec.get("driver_fill") or {}
    for did, r in list(fills.items()):
        if isinstance(r, str):
            r = fills[did] = {"base": {"from": r}}
        why = None
        if not isinstance(r, dict):
            why = "a rule is an object with a base"
        else:
            for k in [k for k in r if isinstance(k, str) and k != k.strip().lower() and k.strip().lower() in ("base", "cases", "better")]:
                if k.strip().lower() in r:
                    why = f'"{k}" and "{k.strip().lower()}" are both given'
                else:
                    r[k.strip().lower()] = r.pop(k)                      # "Base" is base
            if isinstance(r.get("base"), str):
                r["base"] = {"from": r["base"]}
            link = r.get("base")
            while link is not None and why is None:
                if not isinstance(link, dict):
                    why = "a base is an object with a from"
                elif str(link.get("from") or "").strip().lower() not in FILL_SOURCES:
                    why = f"no fill rule is called {link.get('from')!r}"
                else:
                    link["from"] = str(link["from"]).strip().lower()
                    why = _link_problem(link)
                    if isinstance(link.get("then"), str):
                        link["then"] = {"from": link["then"]}
                    link = link.get("then")
            if why is None and r.get("cases") is not None:
                why = _cases_problem(r["cases"])
        if why:
            wrong.append(f"driver_fill.{did} ({why})")
            del fills[did]
    vt = dec.get("variance_tab") or {}
    if vt.get("extra_rows") is not None:
        if not isinstance(vt["extra_rows"], list):
            wrong.append("variance_tab.extra_rows (a list of rows is expected)")
            del vt["extra_rows"]
        else:
            kept = []
            for i, x in enumerate(vt["extra_rows"], 1):
                street_ = x.get("street") if isinstance(x, dict) else None
                if not isinstance(x, dict):
                    wrong.append(f"variance_tab.extra_rows, entry {i} (an object is expected)")
                elif street_ is not None and not isinstance(street_, dict):
                    wrong.append(f'variance_tab.extra_rows, entry {i} ("street" is an object of period: figure)')
                elif street_ and any(v is not None and _plain(v) is None for v in street_.values()):
                    bad = next(p for p, v in street_.items() if v is not None and _plain(v) is None)
                    wrong.append(f'variance_tab.extra_rows, entry {i} (the "street" figure for {bad} is not a number)')
                elif _row_words(x):
                    wrong.append(f'variance_tab.extra_rows, entry {i} ("{_row_words(x)}" is a name or words in quotes)')
                elif x.get("as_given") is not None and not isinstance(x["as_given"], bool):
                    wrong.append(f'variance_tab.extra_rows, entry {i} ("as_given" is true or false, without quotes)')
                else:
                    if street_:
                        x["street"] = {p: _plain(v) for p, v in street_.items() if v is not None}
                    kept.append(x)
            vt["extra_rows"] = kept
    named = vt.get("street_series")
    if named is not None:
        if not isinstance(named, dict):
            wrong.append("variance_tab.street_series (an object keyed by row is expected: rev, gp, ebitda, ebit, eps)")
            del vt["street_series"]
        else:
            for key, v in list(named.items()):
                if key not in VARIANCE_KEYS.values():
                    wrong.append(f"variance_tab.street_series.{key} (the rows are rev, gp, ebitda, ebit, eps)")
                    del named[key]
                elif not isinstance(v, dict) or not isinstance(v.get("label"), str) or not v["label"].strip():
                    wrong.append(f'variance_tab.street_series.{key} (an object with "label" is expected, and "section" where the label sits in more than one)')
                    del named[key]
    dcf = dec.get("dcf") or {}
    exits = dcf.get("exit_multiples")
    if exits is not None:
        if not isinstance(exits, dict):
            wrong.append("dcf.exit_multiples (an object of case: multiple is expected)")
            del dcf["exit_multiples"]
        else:
            for case, x in list(exits.items()):
                n = None if x is None else _multiple(x)
                if x is not None and n is None:
                    wrong.append(f"dcf.exit_multiples.{case} (a number is expected: 22 for 22x)")
                if n is None:
                    del exits[case]
                else:
                    exits[case] = n
    for k in ("cash_lines", "debt_lines"):
        if dcf.get(k) is not None and not (isinstance(dcf[k], list) and all(isinstance(x, str) for x in dcf[k])):
            wrong.append(f"dcf.{k} (a list of balance sheet line ids is expected)")
            del dcf[k]
    for k, unit in DCF_KEYS.items():
        if unit != "text" and dcf.get(k) is not None:
            n = _plain(dcf[k])
            if n is None:
                wrong.append(f"dcf.{k} (a number is expected)")
                del dcf[k]
            else:
                dcf[k] = n
    for key in ("data_fixes", "kpi_history"):
        for label, vals in list((dec.get(key) or {}).items()):
            if not isinstance(vals, dict):
                wrong.append(f"{key}.{label} (an object of period: figure is expected)")
                del dec[key][label]
                continue
            for p, v in list(vals.items()):
                if str(p).startswith("_") or v is None:
                    continue
                n = _plain(v)
                if n is None:
                    wrong.append(f"{key}.{label}.{p} (a number is expected)")
                    del vals[p]
                else:
                    vals[p] = n
    return dec, wrong


def page_label(pid: str) -> str:
    """The model's period id as the page writes it: '4Q26' -> '4Q26E', 'FY2029' -> 'FY29E'."""
    kind, y, q = parse_pid(pid)
    return f"{q}Q{y % 100:02d}E" if kind == "Q" else f"FY{y % 100:02d}E"


def num(v) -> Optional[float]:
    """A typed figure as a number: '5.2', '5.2%', '(12)', '1,250', '20x', '-50bps'; None for words, and for a
    number that is no figure (NaN, infinity)."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        try:
            return float(v) if math.isfinite(v) else None
        except OverflowError:
            return None
    s = str(v or "").strip().replace("−", "-").replace("–", "-")
    if not s:
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    s = re.sub(r"bps$", "", re.sub(r"[$,%x\s]", "", s, flags=re.I), flags=re.I)
    if not re.fullmatch(r"[-+]?(\d+\.?\d*|\.\d+)", s):
        return None
    n = float(s)
    if not math.isfinite(n):            # digits past what a number can hold
        return None
    return -n if neg else n


def show(v: float, digits: int = 10) -> str:
    """A number as the page stores a typed cell (a plain string, no trailing zeros)."""
    return format(round(float(v), digits), "f").rstrip("0").rstrip(".") or "0"


def _words(s: str, keep: str = "") -> str:
    """Lower-case, punctuation folded (bar the characters in `keep`), the usual abbreviations spelled out, for matching."""
    t = " " + re.sub(r"\s+", " ", str(s or "").lower().replace("&", " and ")) + " "
    for a, b in ((r"\bsg and a\b|\bsga\b", "selling general and administrative"), (r"\br and d\b", "research and development"),
                 (r"\bs and m\b", "sales and marketing"), (r"\bg and a\b", "general and administrative"),
                 (r"\bcogs\b|\bcost of goods sold\b|\bcost of sales\b|\bcost of revenues\b", "cost of revenue"),
                 (r"\bgm\b", "gross margin"), (r"\by/y\b|\by-o-y\b|\byear[- ]over[- ]year\b|\byear[- ]on[- ]year\b", "yoy"),
                 (r"\bq/q\b|\bq-o-q\b|\bquarter[- ]over[- ]quarter\b|\bquarter[- ]on[- ]quarter\b|\bsequential(ly)?\b", "qoq"),
                 (r"\bpercent(age)?\b|\bpct\b", "%"), (r"\bbasis points?\b", "bps")):
        t = re.sub(a, b, t)
    return re.sub(r"\s+", " ", re.sub(r"[^a-z0-9%$" + re.escape(keep) + r"]+", " ", t)).strip()


def _label_key(label: str) -> str:
    """A line's label reduced to the words an analyst would use for it."""
    t = _words(label)
    t = re.sub(r"\b(total|revenue|revenues|sales|net|expense|expenses)\b", " ", t)
    return re.sub(r"\s+", " ", t).strip()


def _find_line(text: str, rows: List[dict]) -> Optional[dict]:
    """The row whose label the text names; the longest label wins, a tie goes to the first."""
    best, best_len = None, 0
    padded = " " + text + " "
    for r in rows:
        key = _label_key(r.get("label") or "")
        if key and (" " + key + " ") in padded and len(key) > best_len:
            best, best_len = r, len(key)
    return best


def slug(s: str, taken: set) -> str:
    base = re.sub(r"[^a-z0-9]+", "_", str(s or "").lower()).strip("_")[:40].strip("_") or "driver"
    if base[0].isdigit():
        base = "d_" + base
    out, i = base, 2
    while out in taken:
        out, i = f"{base}_{i}", i + 1
    taken.add(out)
    return out


def describe(dtype: str, target_label: str, base_label: str = "revenue") -> str:
    """How a driver of this type lands on the build, in plain words."""
    t = target_label or "its line"
    return {
        "yoy_pct": f"{t} = the same quarter a year earlier x (1 + this growth rate)",
        "qoq_pct": f"{t} = the prior quarter x (1 + this growth rate)",
        "net_adds": f"{t} = the prior quarter + this number",
        "bps_qoq": f"{t} = the prior quarter + these basis points",
        "bps_yoy": f"{t} = the same quarter a year earlier + these basis points",
        "pct_level": f"{t} is this percentage",
        "pct_of_base": f"{t} = {base_label} x this percentage",
        "gm_pct": f"{t} = {base_label} x (1 - this gross margin)",
        "cost_per_unit": f"{t} = volume x this cost per unit",
        "absolute": f"{t} is typed directly",
        "flat": f"{t} is carried forward",
        "single": "one number that the build refers to",
        "custom": f"{t} follows its own formula",
    }.get(dtype, f"{t}: {dtype}")


def proposal_words(d: dict, tree: List[dict], cost: List[dict]) -> str:
    """The words the page shows for a proposed driver."""
    target = next((r for r in tree + cost if r["id"] == d.get("target")), None)
    label = (target or {}).get("label") or d.get("label") or ""
    dtype = str(d.get("type") or "").lower()
    if dtype == "yoy_pct":
        return f"yoy growth rate driver for {label}" + ("" if re.search(r"revenue|sales", label, re.I) or d.get("section") != "Revenue" else " revenue")
    if dtype == "qoq_pct":
        return f"qoq growth rate driver for {label}"
    if dtype == "gm_pct":
        return "gross margin driver, cost of revenue is revenue x (1 - gross margin)"
    if dtype == "pct_of_base":
        return f"% of revenue driver for {label}"
    if dtype == "absolute":
        return f"{label} typed directly"
    return str(d.get("represented") or "").strip() or f"{dtype} driver for {label}"


def _display_scale(fmt: str) -> float:
    return 100.0 if str(fmt or "").strip() in ("%", "pct") else 1.0


# ----------------------------------------------------------------------------- starting state
def empty_state() -> dict:
    return {"setup": {"ticker": "", "currency": "", "units": "mm", "lastReported": "", "through": "", "annualYears": "", "cases": "5",
                      "target1": "", "target2": "", "metric": "EV/EBITDA", "position": "Long", "company": "", "exchange": "",
                      "priceFeed": "", "priceSource": "Bloomberg", "fallbackPrice": "", "historyStarts": "", "annualHistory": "",
                      "fyEnd": "12", "author": "", "comments": "From this page", "coverTab": "Cover"},
            "drivers": [], "stmt": {i: {"cased": False, "vals": {}, "src": SRC_CONSENSUS} for i in STATEMENT_IDS},
            "mult": {"vals": {"Blowout|wt": "10", "Bull|wt": "20", "Base|wt": "40", "Bear|wt": "20", "Disaster|wt": "10"}, "instr": ""},
            "dcf": {"vals": {}, "instr": ""}, "side": [], "vrows": [], "notes": [], "other": {"build": "", "shot": ""}, "seq": 10}


def statement_source(data: dict, did: str) -> str:
    """What a statement driver's blanks pull from when the analyst says nothing."""
    labels = street.DRIVER_LABELS.get(did)
    ranks = [c["_rank"] for c in street.candidates(data, labels) if c["est"]] if labels else []
    if ranks:
        return (SRC_CONSENSUS, SRC_OTHER, SRC_CAPIQ)[min(ranks)]
    return SRC_ZERO if did in ZERO_BY_DEFAULT else SRC_HISTORY


def _apply_overrides(setup: dict, overrides: Optional[dict]):
    legacy = {b: a for a, b in SETUP_MAP}
    legacy.update({"case_set": "cases", "valuation_metric": "metric", "trading_currency": "currency"})
    for k, v in (overrides or {}).items():
        if v is None:
            continue
        key = k if k in setup else legacy.get(k)
        if not key:
            continue
        v = str(v).strip()
        if key == "cases":
            v = "3" if v.startswith("3") or v.lower().startswith("bear") or v.lower().startswith("three") else "5"
        setup[key] = v


def initial_state(data: dict, overrides: Optional[dict] = None, previous: Optional[dict] = None, today: Optional[str] = None) -> dict:
    """The page's starting state. A state saved earlier for the same ticker is kept as it is
    (what was typed stays), with the last reported quarter moved on when the data has moved on."""
    prop = propose_inputs(data, {})
    ps = prop["setup"]
    if isinstance(previous, dict) and isinstance(previous.get("setup"), dict) and isinstance(previous.get("drivers"), list):
        mine = str(previous["setup"].get("ticker") or "").strip().upper()
        if mine and mine == str(ps.get("ticker") or "").strip().upper():
            old, new = page_pid(previous["setup"].get("lastReported")), ps.get("last_actual_quarter")
            if old and new and parse_pid(new)[1:] > parse_pid(old)[1:]:
                previous["setup"]["lastReported"] = new
            _apply_overrides(previous["setup"], overrides)
            return previous
    st = empty_state()
    s = st["setup"]
    la = ps.get("last_actual_quarter") or ""
    year = parse_pid(la)[1] if la else None
    s.update({"ticker": ps.get("ticker") or "", "currency": ps.get("reporting_currency") or "", "units": ps.get("units") or "mm",
              "lastReported": la, "through": ps.get("last_quarterly_estimate") or "", "annualYears": ps.get("annual_only_years") or "",
              "target1": f"YE{year + 1}" if year else "", "target2": f"YE{year + 2}" if year else "",
              "priceFeed": ps.get("ticker_code") or "", "historyStarts": ps.get("first_hist_quarter") or "",
              "annualHistory": ps.get("annual_hist_years") or "", "fyEnd": str(ps.get("fiscal_year_end_month") or 12),
              "author": default_author()})
    _apply_overrides(s, overrides)
    n = 0
    for d in prop["drivers"]:
        if d["section"] not in ("Revenue", "Cost"):
            continue
        n += 1
        how = proposal_words(d, prop["revenue_tree"], prop["cost_tree"])
        st["drivers"].append({"id": f"d{n}", "sec": "rev" if d["section"] == "Revenue" else "cost", "name": d["label"], "how": how,
                              "cased": True, "vals": {}, "instr": "", "ref": d["id"], "name0": d["label"], "how0": how})
    for did in STATEMENT_IDS:
        st["stmt"][did]["src"] = statement_source(data, did)
    st["dcf"]["vals"]["valuation_date|v"] = today or dt.date.today().isoformat()
    st["seq"] = max(10, n)
    return st


def state_from_inputs(inputs: dict, data: dict, today: Optional[str] = None) -> Tuple[dict, dict]:
    """(page state, decisions) from an older inputs workbook as `read_inputs` returns it, so the
    page opens with everything that workbook held and the build reads the same definitions."""
    st = empty_state()
    su = inputs.get("setup") or {}
    s = st["setup"]
    for page_key, key in SETUP_MAP:
        if su.get(key) not in (None, ""):
            s[page_key] = str(su[key])
    s["cases"] = "3" if str(su.get("case_set") or "").startswith(("Bear", "3")) else "5"
    metric = str(su.get("valuation_multiple") or su.get("valuation_metric") or "EV/EBITDA")
    s["metric"] = next((m for m in ("EV/EBITDA", "EV/EBIT", "EV/Sales", "P/FCF", "P/E") if metric.upper().startswith(m.upper())), "EV/EBITDA")
    s["comments"] = "I will add my own" if str(su.get("comments_policy") or "").lower().startswith("i will") else "From this page"
    if not s["author"]:
        s["author"] = default_author()
    cases = THREE if s["cases"] == "3" else FIVE
    grid, gnotes = inputs.get("driver_grid") or {}, inputs.get("driver_grid_notes") or {}
    decisions: dict = {"revenue_tree": inputs.get("revenue_tree") or [], "cost_tree": inputs.get("cost_tree") or [], "mapping": inputs.get("mapping") or [],
                       "drivers": {}, "extra_drivers": [], "values": {}}
    for k in ("kpi_history", "guidance", "buyside", "side_builds_specs"):
        if inputs.get(k):
            decisions[k] = inputs[k]
    setup_keep = {k: su[k] for k in ("price_date", "trading_currency", "fx_rate", "adjusted_block", "incremental_blocks", "sbc_split",
                                     "model_file", "build_rows") if su.get(k) not in (None, "")}
    if str(su.get("adj_sbc_addback") or "").strip().upper().startswith("N"):
        setup_keep["adj_sbc_addback"] = "N"       # a deliberate choice; the default "Y" is left to be read off the reported figures
    if setup_keep:
        decisions["setup"] = setup_keep
    seq = 0

    def cells(did: str, rows: List[str], scale: float, page_rows: Optional[List[str]] = None) -> Dict[str, str]:
        out: Dict[str, str] = {}
        for row, prow in zip(rows, page_rows or rows):
            for pid, v in ((grid.get(did) or {}).get(row) or {}).items():
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    out[f"{prow}|{page_label(pid)}"] = show(v * scale)
                elif v not in (None, ""):
                    decisions["values"].setdefault(did, {}).setdefault(row, {})[pid] = v      # a typed formula stays a formula
        return out

    def carry_notes(did: str, block: str, rows: List[str], page_rows: Optional[List[str]] = None):
        nonlocal seq
        for row, prow in zip(rows, page_rows or rows):
            for pid, text in ((gnotes.get(did) or {}).get(row) or {}).items():
                seq += 1
                placed = pid != "_row"
                key = f"{block}|{prow}|{page_label(pid)}" if placed else None
                st["notes"].append({"id": f"n{seq}", "block": block if block.startswith("drv:") else "stmt", "text": str(text), "key": key,
                                    "label": f"{prow}, {page_label(pid)}" if placed else ""})

    tree, cost = decisions["revenue_tree"], decisions["cost_tree"]
    for d in inputs.get("drivers") or []:
        did = d.get("id")
        if not did:
            continue
        cased = str(d.get("cased") or "Y").upper().startswith("Y")
        rows = cases if cased else ["Active"]
        scale = _display_scale(d.get("format"))
        if d.get("section") in ("Revenue", "Cost"):
            seq += 1
            pid_ = f"d{seq}"
            how = str(d.get("represented") or "").strip()
            if not how or how.startswith("="):
                how = proposal_words(d, tree, cost)
            st["drivers"].append({"id": pid_, "sec": "rev" if d["section"] == "Revenue" else "cost", "name": d.get("label") or did, "how": how,
                                  "cased": cased, "vals": cells(did, rows, scale), "instr": "", "ref": did, "name0": d.get("label") or did, "how0": how})
            decisions["drivers"][pid_] = {k: d.get(k) for k in ("id", "type", "target", "format", "formula", "fy", "target_sub") if d.get(k) not in (None, "")}
            carry_notes(did, f"drv:{pid_}", rows)
        elif did in STATEMENT_IDS:
            st["stmt"][did] = {"cased": cased, "vals": cells(did, rows, scale), "src": statement_source(data, did)}
            carry_notes(did, f"stmt:{did}", rows)
        else:
            decisions["extra_drivers"].append(d)
            if grid.get(did):
                decisions["values"][did] = grid[did]
    ts = inputs.get("tearsheet") or {}
    blocks = ts.get("blocks") or []
    if blocks:
        decisions["tearsheet_blocks"] = blocks
        s["target1"] = blocks[0].get("label") or s["target1"]
        s["target2"] = blocks[1].get("label") if len(blocks) > 1 else ""
    mv = {}
    for case in cases:
        w = (ts.get("weights") or {}).get(case)
        if w is not None:
            mv[f"{case}|wt"] = show(float(w) * 100)
        for j, b in enumerate(blocks[:2]):
            v = ((ts.get("multiples") or {}).get(case) or {}).get(b.get("label"))
            if v is not None:
                mv[f"{case}|t{j + 1}"] = show(v)
            note = ((ts.get("multiple_notes") or {}).get(case) or {}).get(b.get("label"))
            if note:
                seq += 1
                st["notes"].append({"id": f"n{seq}", "block": "mult", "text": str(note), "key": f"mult|{case}|t{j + 1}", "label": f"{case}, {b.get('label')}"})
    if mv:
        st["mult"]["vals"] = mv
    if ts.get("current_multiple_period"):
        decisions.setdefault("tearsheet", {})["current_multiple_period"] = ts["current_multiple_period"]
    dcf = inputs.get("dcf") or {}
    dv = {}
    for key, unit in DCF_KEYS.items():
        v = dcf.get(key)
        if v in (None, ""):
            continue
        dv[f"{key}|v"] = str(v) if unit == "text" else show(float(v) * (100 if unit == "%" else 1))
    for case, v in (dcf.get("exit_multiples") or {}).items():
        dv[f"exit|{case}"] = show(v)
    dv.setdefault("valuation_date|v", today or dt.date.today().isoformat())
    st["dcf"]["vals"] = dv
    for k in ("cash_lines", "debt_lines"):
        if dcf.get(k):
            decisions.setdefault("dcf", {})[k] = dcf[k]
    for key, text in (dcf.get("notes") or {}).items():
        if key == "exit_multiples":
            for case, t in (text or {}).items():
                seq += 1
                st["notes"].append({"id": f"n{seq}", "block": "dcf", "text": str(t), "key": f"dcf|exit|{case}", "label": f"Exit multiple, {case}"})
        elif text:
            seq += 1
            st["notes"].append({"id": f"n{seq}", "block": "dcf", "text": str(text), "key": f"dcf|{key}|v", "label": key})
    for b in inputs.get("side_builds") or []:
        seq += 1
        what = str(b.get("description") or "").strip()
        if b.get("driver"):
            what = (what + " " if what else "") + f"Feeds {b['driver']}."
        st["side"].append({"id": f"s{seq}", "tab": b.get("name") or "", "what": what})
    st["seq"] = max(10, seq)
    return st, decisions


def _line_id(s) -> str:
    """A line's id the way the build reads it (lower case, anything but letters and digits as one underscore), so that
    "Product" and " product " name the line product here as they do there; "" for none."""
    return re.sub(r"[^a-z0-9]+", "_", str(s or "").strip().lower()).strip("_")


def _parts_added_up(tree: List[dict], target) -> List[dict]:
    """The lines a revenue line adds up, when it is one that adds up its parts (a `sum` line with lines under it other
    than memo lines); [] for any other line. Such a line is projected as that sum, so no driver aimed at it is read."""
    want = _line_id(target)
    node = next((r for r in tree if want and _line_id(r.get("id")) == want), None)
    if node is None or str(node.get("kind") or "sum").strip().lower().replace(" ", "_") != "sum":
        return []
    return [r for r in tree if _line_id(r.get("parent")) == want and str(r.get("kind") or "sum").strip().lower() != "kpi"]


def _adds_up_words(tree: List[dict], target, parts: List[dict]) -> str:
    label = next((r.get("label") for r in tree if _line_id(r.get("id")) == _line_id(target)), None) or target
    return f"{label} adds up its parts ({', '.join(str(r.get('label') or r['id']) for r in parts)}), so no line would read this driver"


# ----------------------------------------------------------------------------- answers without the page
# Where the page cannot be shown (a cloud session: the browser is on another computer), its answers are written
# from its state by the same steps its Done button takes (assets/inputs_page.html, done()).
VARIANCE_ROWS = ["Revenue", "Revenue % yoy", "Gross Profit", "Gross Margin", "Gross Profit % yoy", "EBITDA", "EBITDA Margin",
                 "EBITDA % yoy", "EBIT", "EBIT Margin", "EBIT % yoy", "EPS", "EPS % yoy"]


def page_periods(setup: dict) -> List[str]:
    """The projected periods the page shows ("3Q26E" ... "FY29E"); none while a quarter in Setup cannot be read."""
    a, b = (parse_pid(page_pid(setup.get(k)) or "") for k in ("lastReported", "through"))
    out = []
    if a and b and a[2] and b[2]:
        y, q = a[1], a[2]
        while len(out) < 80:
            y, q = (y, q + 1) if q < 4 else (y + 1, 1)
            if (y, q) > (b[1], b[2]):
                break
            out.append(f"{q}Q{y % 100:02d}E")
    return out + [f"FY{y[2:]}E" for y in re.findall(r"\d{4}", str(setup.get("annualYears") or ""))]


def _page_cases(state: dict) -> List[str]:
    return list(THREE if str(state["setup"].get("cases")) == "3" else FIVE)


def _guess_unit(name: str, how: str) -> str:
    t = f"{name} {how}".lower()
    for pattern, unit in ((r"\bbps\b|basis point", "bps"),
                          (r"%|growth|y/y|yoy|q/q|qoq|margin|\brate\b|percent|pct|share of|\bmix\b|penetration|churn", "%"),
                          (r"multiple|\bturns\b", "x"), (r"\$|price|arpu|asp|revenue|refund|dollar|cost per|absolute", "amount")):
        if re.search(pattern, t):
            return unit
    return "number"


def _typed(v) -> str:
    """A cell as the page sends it: a figure without its signs and commas, anything else as it was typed."""
    n = num(v)
    return str(v).strip() if n is None else show(n, 12)


def _rows(entry: dict, cases: List[str]) -> List[str]:
    return cases if entry.get("cased", True) else ["Active"]


def _cell_keys(state: dict) -> set:
    """The cells a comment can sit on, by the key the page gives them."""
    cases, periods = _page_cases(state), page_periods(state["setup"])
    keys = {f"mult|{c}|{k}" for c in cases for k in ("wt", "t1", "t2")} | {f"dcf|{k}|v" for k in DCF_KEYS} | {f"dcf|exit|{c}" for c in cases}
    blocks = [(f"drv:{d['id']}", d) for d in state["drivers"]] + [(f"stmt:{i}", state["stmt"][i]) for i in STATEMENT_IDS]
    for store, entry in blocks:
        keys |= {f"{store}|{row}|{p}" for row in _rows(entry, cases) + ["Active"] for p in periods}
        if store.startswith("drv:"):
            keys.add(f"{store}|title")
    return keys


def answers_from_state(state: dict) -> dict:
    """The answers the page sends for a state when Done is pressed."""
    cases, periods, live = _page_cases(state), page_periods(state["setup"]), _cell_keys(state)

    def pick(entry):
        out: Dict[str, dict] = {}
        for r in _rows(entry, cases):
            for p in periods:
                if entry["vals"].get(f"{r}|{p}") is not None:
                    out.setdefault(r, {})[p] = _typed(entry["vals"][f"{r}|{p}"])
        return out

    def comments(block):
        return [{"on": n.get("label") or "" if n.get("key") in live else "not placed", "text": n["text"].strip(),
                 "key": n["key"] if n.get("key") in live else None}
                for n in state.get("notes") or [] if n.get("block") == block and str(n.get("text") or "").strip()]

    def words(rows, *keys):
        rows = [{k: str(r.get(k) or "").strip() for k in keys} for r in rows or []]
        return [r for r in rows if any(r.values())]

    drivers = [{"id": d["id"], "ref": d.get("ref") or None,
                "proposed": None if d.get("name0") is None and d.get("how0") is None else {"name": d.get("name0") or "", "how": d.get("how0") or ""},
                "name": d["name"].strip(), "section": "Revenue" if d["sec"] == "rev" else "Cost", "how_it_shows_up": d["how"].strip(),
                "unit": _guess_unit(d["name"], d["how"]), "casing": "active" if d.get("cased", True) else "inactive", "values": pick(d),
                "instruction": d["instr"].strip(), "comments": comments(f"drv:{d['id']}")} for d in state["drivers"]]
    statement = []
    for did, label, _, fmt, _, _ in canon.DEFAULT_DRIVERS:
        r = state["stmt"][did]
        statement.append({"id": did, "label": label, "unit": "%" if fmt == "pct_s" else "amount", "casing": "active" if r["cased"] else "inactive",
                          "values": pick(r), "blanks_pull_from": str(r.get("src") or "").strip() or SRC_CONSENSUS})
    boxes = {b: {"values": {k: _typed(v) for k, v in state[b]["vals"].items()}, "instruction": str(state[b].get("instr") or "").strip(),
                 "comments": comments(b)} for b in ("mult", "dcf")}
    return {"page_version": 1, "setup": dict(state["setup"]), "periods": periods, "cases": cases, "drivers": drivers,
            "statement_drivers": statement, "statement_comments": comments("stmt"), "multiples": boxes["mult"], "dcf": boxes["dcf"],
            "side_builds": words(state.get("side"), "tab", "what"),
            "variance_tab": {"standard_rows": list(VARIANCE_ROWS), "extra_rows": words(state.get("vrows"), "name", "what")},
            "buyside_screenshot": state["other"].get("shot") or "none", "anything_else": state["other"].get("build") or ""}


def page_warnings(state: dict) -> List[str]:
    """What the page frames in blue the first time Done is pressed, and an author nobody has named. None of it stops the answers."""
    cases, periods, setup = _page_cases(state), page_periods(state["setup"]), state["setup"]
    empty = [d for d in state["drivers"] if not str(d.get("instr") or "").strip()
             and not any(d["vals"].get(f"{r}|{p}") is not None for r in _rows(d, cases) for p in periods)]
    unnamed = [d["id"] for d in state["drivers"] if not d["name"].strip()]
    out = []
    if empty:
        out.append("no numbers and no instruction, so the blanks pull from consensus and every case is the same: "
                   + ", ".join(d["name"].strip() or d["id"] for d in empty))
    if unnamed:
        out.append("no name: " + ", ".join(unnamed))
    if not str(setup.get("fallbackPrice") or "").strip():
        out.append("the fallback price is blank (--set fallbackPrice=...)")
    if not str(setup.get("author") or "").strip():
        out.append("the author's name is blank (--set author=...)")
    return out


def _named_driver(state: dict, row: dict) -> Tuple[str, List[dict]]:
    """(the name or id a row of the chat's answers gives a driver, the page's drivers it fits)."""
    asked = str(row.get("id") or row.get("name") or "").strip()
    return asked, [d for d in state["drivers"] if asked and asked.lower() in (str(d["id"]).lower(), str(d.get("ref") or "").lower(), d["name"].strip().lower())]


def not_there(state: dict, said: dict) -> List[str]:
    """The drivers the chat's answers ask to remove that the page does not have: removed by an earlier run, or misspelt."""
    rows = [r for r in (said.get("drivers") if isinstance(said, dict) else None) or [] if isinstance(r, dict) and r.get("remove")]
    return [asked for asked, same in (_named_driver(state, r) for r in rows) if asked and not same]


def with_answers(state: dict, said: dict) -> Tuple[dict, List[str]]:
    """The page's state with what the analyst said in the chat typed into it. `said` has the shape of the answers
    file (references/inputs-page.md, section 3) and holds only what was said. Returns (a new state, what cannot be
    placed): a name, a case or a period the page does not have, or a figure that is not one, is never passed over.
    Typed in a second time, the same file changes nothing: a comment the page has is not added again, and a driver
    to remove that is gone already stays gone (not_there names it)."""
    import copy
    st, base = copy.deepcopy(state), empty_state()
    for part, have in ((base, st), (base["setup"], st["setup"]), (base["stmt"], st.setdefault("stmt", {}))):
        for k, v in part.items():                                      # a state saved by an older page may lack a box
            have.setdefault(k, v)
    wrong: List[str] = []

    def typed(cells, key, v, where):
        if v in (None, ""):
            cells.pop(key, None)
        elif num(v) is None:
            wrong.append(f"{where}: {v!r} is not a figure")
        else:
            cells[key] = _typed(v)

    def known(part, allowed, where):
        if not isinstance(part, dict):
            wrong.append(f"{where}: an object is expected")
            return False
        wrong.extend(f"{where}: there is no {k!r} (there is {', '.join(allowed)})" for k in part if k not in allowed)
        return True

    def listed(rows, where):
        if rows is None or isinstance(rows, list):
            return rows or []
        wrong.append(f"{where}: a list is expected")
        return []

    if not known(said, ("setup", "drivers", "statement_drivers", "multiples", "dcf", "side_builds", "variance_tab", "anything_else"), "the file"):
        return st, wrong
    if known(said.get("setup") or {}, st["setup"], "setup"):
        _apply_overrides(st["setup"], {k: v for k, v in (said.get("setup") or {}).items() if k in st["setup"]})
    cases, periods = _page_cases(st), page_periods(st["setup"])
    if not [p for p in periods if "Q" in p]:
        wrong.append("setup: lastReported and through each need a quarter such as 3Q26, the second later than the first")

    def fill(entry, row, where):
        """The casing and the grid of a driver."""
        if row.get("casing") not in (None, "", "active", "inactive"):
            wrong.append(f"{where}: casing is active or inactive")
        elif row.get("casing"):
            entry["cased"] = row["casing"] == "active"
        rows = {c.lower(): c for c in _rows(entry, cases)}
        if not entry.get("cased", True):
            rows["base"] = "Active"                                    # a driver with one line has one row, whatever it is called
        if not isinstance(row.get("values") or {}, dict):
            wrong.append(f"{where}: values is an object of cases")
            return
        for case, cells in (row.get("values") or {}).items():
            name = rows.get(str(case).strip().lower())
            if not name or not isinstance(cells, dict):
                wrong.append(f"{where}: there is no row {case!r} (there is {', '.join(_rows(entry, cases))})" if not name
                             else f"{where}, {case}: an object of periods is expected")
                continue
            for period, v in cells.items():
                label = page_label(page_pid(period) or "") if page_pid(period) else None
                if label not in periods:
                    wrong.append(f"{where}, {case}: {period!r} is not a projected period of the page")
                else:
                    typed(entry["vals"], f"{name}|{label}", v, f"{where}, {case} {label}")

    before = [n for n in st["notes"] if isinstance(n, dict)]           # the comments of earlier runs, each good for one of the same now

    def comment(row, block, where):
        for c in listed(row.get("comments"), f"{where}, comments"):
            if not isinstance(c, dict) or not str(c.get("text") or "").strip():
                wrong.append(f"{where}: a comment needs its text")
            elif c.get("key") and (c["key"] not in _cell_keys(st) or not str(c["key"]).startswith(block)):
                wrong.append(f"{where}: no cell has the key {c['key']!r}")
            else:
                at = str(c.get("key") or "").split("|")
                note = {"block": block.split(":")[0] if block.startswith("stmt") else block, "text": str(c["text"]),
                        "key": c.get("key") or None, "label": str(c.get("on") or ", ".join(at[1:]))}
                there = next((n for n in before if all(n.get(k) == note[k] for k in ("block", "text", "key") + (() if note["key"] else ("label",)))), None)
                if there:
                    before.remove(there)
                    continue
                st["seq"] += 1
                st["notes"].append({"id": f"n{st['seq']}", **note})

    for row in listed(said.get("drivers"), "drivers"):
        if not known(row, ("id", "name", "section", "how_it_shows_up", "casing", "values", "instruction", "comments", "remove"), "drivers"):
            continue
        asked, same = _named_driver(st, row)
        where = f"driver {asked or '(no name)'}"
        if len(same) > 1:
            wrong.append(f"{where}: the page has more than one of that name; give its id")
            continue
        if not same:
            if row.get("remove") and asked:
                continue                                               # removed by an earlier run of the same file
            sec = {"revenue": "rev", "cost": "cost"}.get(str(row.get("section") or "").strip().lower())
            if not sec or row.get("id") or not asked:
                wrong.append(f"{where}: the page has no such driver (it has " + ", ".join(f"{d['id']} {d['name']}" for d in st["drivers"])
                             + '). A new one needs its name, its "section" (Revenue or Cost) and "how_it_shows_up", and no id')
                continue
            st["seq"] += 1
            same = [{"id": f"d{st['seq']}", "sec": sec, "name": asked, "how": "", "cased": True, "vals": {}, "instr": ""}]
            st["drivers"] += same
        entry = same[0]
        if row.get("remove"):
            st["drivers"].remove(entry)
            continue
        for key, box in (("name", "name"), ("how_it_shows_up", "how"), ("instruction", "instr")):
            if row.get(key) is not None and (key != "name" or row.get("id")):        # found by its name, it keeps the name as the page has it
                entry[box] = str(row[key])
        fill(entry, row, where)
        comment(row, f"drv:{entry['id']}", where)
    labels = {x[1].lower(): x[0] for x in canon.DEFAULT_DRIVERS}
    for row in listed(said.get("statement_drivers"), "statement_drivers"):
        if not known(row, ("id", "label", "casing", "values", "blanks_pull_from", "comments"), "statement_drivers"):
            continue
        asked = str(row.get("id") or row.get("label") or "").strip()
        did = asked if asked in STATEMENT_IDS else labels.get(asked.lower())
        if not did:
            wrong.append(f"statement driver {asked or '(no id)'}: there is none of that name (there is {', '.join(STATEMENT_IDS)})")
            continue
        if row.get("blanks_pull_from") is not None:
            st["stmt"][did]["src"] = str(row["blanks_pull_from"])
        fill(st["stmt"][did], row, f"statement driver {did}")
        comment(row, f"stmt:{did}", f"statement driver {did}")
    for part, box in (("multiples", "mult"), ("dcf", "dcf")):
        row = said.get(part) or {}
        if not known(row, ("values", "instruction", "comments"), part) or not isinstance(row.get("values") or {}, dict):
            continue
        for key, v in (row.get("values") or {}).items():
            if f"{box}|{key}" not in _cell_keys(st):
                wrong.append(f"{part}: there is no cell {key!r} (they are written "
                             + ("Bear|wt, Bear|t1, Bear|t2)" if box == "mult" else "tax_rate|v, exit|Base)"))
            elif key == "valuation_date|v":
                st[box]["vals"][key] = str(v)
            else:
                typed(st[box]["vals"], key, v, f"{part}, {key}")
        if row.get("instruction") is not None:
            st[box]["instr"] = str(row["instruction"])
        comment(row, box, part)
    extra = said.get("variance_tab") or {}
    rows = listed(extra.get("extra_rows"), "variance_tab, extra_rows") if known(extra, ("extra_rows",), "variance_tab") else []
    for rows, where, keys, box in ((listed(said.get("side_builds"), "side_builds"), "side_builds", ("tab", "what"), "side"),
                                   (rows, "variance_tab, extra_rows", ("name", "what"), "vrows")):
        for row in rows:
            if known(row, keys, where):
                if not str(row.get(keys[0]) or "").strip():            # two rows without one would be taken for the same row
                    wrong.append(f"{where}: a row needs its {keys[0]!r}")
                    continue
                at = next((r for r in st[box] if r[keys[0]].strip().lower() == str(row.get(keys[0]) or "").strip().lower()), None)
                if at is None:
                    st["seq"] += 1
                    at = {"id": f"{box[0]}{st['seq']}", keys[0]: "", keys[1]: ""}
                    st[box].append(at)
                at.update({k: str(row[k]) for k in keys if row.get(k) is not None})
    if said.get("anything_else") is not None:
        st["other"]["build"] = str(said["anything_else"])
    return st, wrong


# ----------------------------------------------------------------------------- reading the words
def read_driver(name: str, how: str, sec: str, tree: List[dict], cost: List[dict]) -> dict:
    """What a driver written in words most plainly means: {"type", "target", "format", "sure"}.
    `sure` is False when the type or the line could not be told, or the line cannot take the type."""
    text = _words(f"{name} {how}")
    if re.search(r"\bbps\b", text):          # stated in basis points: a change, never a margin level, whatever line it names
        dtype = "bps_qoq" if re.search(r"\bqoq\b", text) else "bps_yoy"
    elif re.search(r"\bgross margin\b", text):
        dtype = "gm_pct"
    elif re.search(r"% of (total )?(revenue|sales)\b|\bas a % of\b", text):
        dtype = "pct_of_base"
    elif re.search(r"\bnet (adds?|additions?)\b", text):
        dtype = "net_adds"
    elif re.search(r"\bqoq\b", text):
        dtype = "qoq_pct"
    elif re.search(r"\byoy\b|\bgrowth\b|\bgrow\b", text):
        dtype = "yoy_pct"
    elif re.search(r"\babsolute\b|\bdollars?\b|\$|\btyped\b|\bdirectly\b", text):
        dtype = "absolute"
    else:
        dtype = ""
    target, sure = None, bool(dtype)
    if sec == "cost":
        cogs = [r for r in cost if str(r.get("section") or "").lower().startswith("cogs")]
        if dtype == "gm_pct":
            if len(cogs) == 1:
                target = cogs[0]
            else:
                hit = _find_line(text, [{"id": r["id"], "label": next((n["label"] for n in tree if n["id"] == r.get("segment")), r["label"])} for r in cogs])
                target = next((r for r in cogs if hit and r["id"] == hit["id"]), None)
        else:
            target = _find_line(text, cost)
            if dtype in ("net_adds", "bps_qoq", "bps_yoy", "qoq_pct"):
                sure = False            # the cost lines take a margin, a % of revenue, a yoy rate or a typed amount
    else:
        target = _find_line(text, tree)
        kids = {n.get("parent") for n in tree if n.get("parent")}
        if target is not None and target["id"] in kids and str(target.get("kind") or "sum").lower() == "sum":
            sure = False                # a line that adds up its children is not driven itself
        if dtype in ("gm_pct", "pct_of_base"):
            sure = False
    fmt = {"gm_pct": "%", "pct_of_base": "%", "yoy_pct": "%", "qoq_pct": "%", "bps_qoq": "bps", "bps_yoy": "bps"}.get(dtype, "amount")
    return {"type": dtype, "target": (target or {}).get("id") or "", "target_label": (target or {}).get("label") or "", "format": fmt,
            "sure": bool(sure and target is not None)}


_CONSENSUS = r"((use|pull|take|fill) )?((from|with) )?((the|bloomberg|bbg|street) )*consensus( for (the )?(blanks|rest))?"
_HOLD = (r"((then|and|after that) )?((hold|keep|held|kept|carry|leave) )?(it |them |this )?((flat|constant|steady|unchanged|forward)( from (here|there))?"
         r"|(at )?(the )?last (typed |given |entered )?(level|value|number|figure))( after that| thereafter)?")
_UNIT = r"(bps|bp|basis points?|points?|pts?|pp|percentage points?|%)?"
_THROUGH = r" (through|until|to|thru|up to|for) (?P<cut>[a-z0-9 ]+?) (then|after that|thereafter) "


def _in_units(x: float, unit: str, fmt: str) -> float:
    """A spread written in words, in the units the driver is held in (a % driver is held as a decimal)."""
    unit = (unit or "").strip()
    if fmt == "%":
        return x / 10000.0 if unit.startswith(("bp", "basis")) else x / 100.0
    return x


def read_source(text: str, unit: str) -> Optional[dict]:
    """A 'blanks pull from' box as a fill rule; None when the words need reading by the session."""
    t = _words(text)
    if not t or re.fullmatch(r"(bloomberg |bbg |street )?consensus|street|bloomberg|bbg|(the )?(other|another) files?( in the folder)?|capiq( export)?|"
                             + _CONSENSUS, t):
        return {"from": "consensus"}
    if re.fullmatch(r"zero|none|nil|0|nothing", t):
        return {"from": "flat", "value": 0.0}
    if re.fullmatch(r"(recent )?(history|run rate|run-rate|trend)|recent|last (quarter|reported|actual)|flat|hold flat|held flat|run rate", t):
        return {"from": "history"}
    v = num(text)
    if v is not None:
        return {"from": "flat", "value": v / 100.0 if unit == "%" else v}
    m = re.fullmatch(r"\$?\s*(-?\d[\d,]*\.?\d*)\s*(%)?\s*(?:a|per|each|every|/)\s*(quarter|qtr|q|year|yr)", str(text).strip().lower())
    if m:
        x = float(m.group(1).replace(",", ""))
        if unit == "%" or m.group(2):
            return {"from": "flat", "value": x / 100.0}
        return {"from": "flat", "value": x / 4.0 if m.group(3) in ("year", "yr") else x}
    return None


def read_instruction(text: str, fmt: str = "%", cases: Optional[List[str]] = None) -> Optional[dict]:
    """The box beside a driver's grid as a fill rule, when every part of it is one of the plain forms
    below; None when any part needs reading by the session.

      where the blanks come from   "consensus" | "hold flat" | "consensus through 2028, then flat" | "same as last year"
      how the cases differ         "cases 100 bps apart" | "Bear 3 points below Base, Bull 2 above" | "Bear -3, Bull +2"
                                   | "all cases the same"
    """
    cases = cases or FIVE
    t = " " + _words(text, keep=".+-,;").replace(";", " ; ").replace(",", " , ") + " "
    t = re.sub(r"\.(?!\d)", " ", t)                        # a full stop that ends a sentence, not a decimal point
    rule: dict = {}
    offsets: Dict[str, float] = {}
    names = "|".join(c.lower() for c in cases if c != "Base")
    num_ = r"(\d+(?:\.\d+)?)"

    def take(m):
        case = next(c for c in cases if c.lower() == m.group("case"))
        x = float(m.group("x"))
        if m.groupdict().get("sign") == "-" or (m.groupdict().get("dir") or "") in ("below", "under", "lower", "less", "beneath"):
            x = -x
        offsets[case] = _in_units(x, m.group("unit") or "", fmt)
        return " "

    worded = rf"\b(?P<case>{names})\s+(?:is\s+|at\s+)?(?P<x>{num_[1:-1]})\s*(?P<unit>{_UNIT[1:-2]})?\s*(?P<dir>below|under|lower|less|beneath|above|over|higher|more)(?:\s+(?:than\s+)?(?:the\s+)?base)?\b"
    signed = rf"\b(?P<case>{names})\s*(?P<sign>[+-])\s*(?P<x>{num_[1:-1]})\s*(?P<unit>{_UNIT[1:-2]})?"
    t = re.sub(worded, take, t)
    t = re.sub(signed, take, t)
    if offsets:
        rule["cases"] = {"offsets": offsets}
    m = re.search(rf"\b(?:the\s+)?cases?\s+(?:are\s+|each\s+)?{num_}\s*{_UNIT}\s*apart\b", t)
    if m and "cases" not in rule:
        rule["cases"] = {"step": _in_units(float(m.group(1)), m.group(2) or "", fmt)}
        t = t.replace(m.group(0), " ")
    m = re.search(r"\b(?:all\s+)?(?:the\s+)?cases\s+(?:are\s+)?(?:the\s+)?(?:same|equal)(?:\s+as\s+base)?\b", t)
    if m and "cases" not in rule:
        rule["cases"] = {"same_as_base": True}
        t = t.replace(m.group(0), " ")
    rest = re.sub(r"\s+", " ", re.sub(r"[;,]|\band\b|(?<!\w)-(?!\w)", " ", t)).strip()
    if rest:
        if re.fullmatch(_CONSENSUS, rest):
            rule["base"] = {"from": "consensus"}
        elif re.fullmatch(_CONSENSUS + r" (then|after that|thereafter) " + _HOLD, rest):
            rule["base"] = {"from": "consensus", "then": {"from": "hold"}}
        elif re.fullmatch(_CONSENSUS + _THROUGH + _HOLD, rest):
            said = re.fullmatch(_CONSENSUS + _THROUGH + _HOLD, rest).group("cut")
            cut = loose_pid(re.sub(r"\b(the|end|of|year|fiscal|calendar|full)\b|\s+", "", said))
            if cut is None:
                return None                 # "for the next two years": where consensus stops is for the session to read
            rule["base"] = {"from": "consensus", "through": cut, "then": {"from": "hold"}}
        elif re.fullmatch(_HOLD, rest):
            rule["base"] = {"from": "hold"}
        elif re.fullmatch(r"(the )?(same as )?(last|prior|previous) year", rest):
            rule["base"] = {"from": "prior_year"}
        else:
            return None
    return rule or None


def rule_words(rule: dict, fmt: str = "%") -> str:
    """A fill rule in words, for the check list and the build notes."""
    unit = (lambda x: f"{x * 100:+.4g} pts") if fmt == "%" else (lambda x: f"{x:+.4g}")
    parts = []
    b = rule.get("base") or {}
    src = str(b.get("from") or "")
    if src:
        base = {"consensus": "blanks from consensus", "hold": "blanks held at the level before them", "prior_year": "blanks the same as a year earlier",
                "history": "blanks from recent history", "flat": f"blanks set to {b.get('value')}", "zero": "blanks set to zero"}.get(src, f"blanks by the rule {src}")
        if b.get("through"):
            base += f" through {b['through']}"
        if isinstance(b.get("then"), dict):
            base += ", then " + {"hold": "held flat", "prior_year": "the same as a year earlier"}.get(str(b["then"].get("from")), str(b["then"].get("from")))
        parts.append(base)
    c = rule.get("cases") or {}
    if c.get("offsets"):
        parts.append("cases against Base: " + ", ".join(f"{k} {unit(v)}" for k, v in c["offsets"].items()))
    elif c.get("step") is not None:
        parts.append(f"cases one step of {unit(c['step']).lstrip('+')} apart")
    elif c.get("scale"):
        parts.append("cases as a multiple of Base: " + ", ".join(f"{k} x{v:.4g}" for k, v in c["scale"].items()))
    elif c.get("same_as_base"):
        parts.append("all cases the same as Base")
    return "; ".join(parts)


# ----------------------------------------------------------------------------- answers -> model inputs
def _target_year(label: str, default: Optional[int]) -> Optional[int]:
    m = re.search(r"(20\d{2})", str(label or "")) or re.search(r"(?<!\d)(\d{2})(?!\d)", str(label or ""))
    if not m:
        return default
    y = int(m.group(1))
    return y + 2000 if y < 100 else y


_MONTHS = ("january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december")


def _month(v) -> Optional[int]:
    """A month as its number, 1 to 12, given as that number or by name ("Dec", "December"); None for anything else."""
    if isinstance(v, bool):
        return None
    n = num(v)
    if n is not None:
        return int(n) if n == int(n) and 1 <= n <= 12 else None
    word = str(v or "").strip().lower().rstrip(".")
    named = [i for i, name in enumerate(_MONTHS, 1) if len(word) >= 3 and name.startswith(word)]
    return named[0] if len(named) == 1 else None


def _fy_end(year: int, month: int) -> str:
    first_next = dt.date(year + (1 if month == 12 else 0), 1 if month == 12 else month + 1, 1)
    return (first_next - dt.timedelta(days=1)).isoformat()


def _cells(values: dict, rows: List[str], scale: float, items: List[dict], where: str, label: str) -> Dict[str, Dict[str, float]]:
    out: Dict[str, Dict[str, float]] = {}
    for row in rows:
        for plabel, raw in ((values or {}).get(row) or {}).items():
            pid, v = page_pid(plabel), num(raw)
            if pid is None:
                continue
            if v is None:
                items.append({"id": f"cell:{where}|{row}|{plabel}", "kind": "cell", "status": "open", "text": str(raw),
                              "about": f"{label}, {row}, {plabel}: this cell holds words, not a number",
                              "needs": f'values["{where}"]["{row}"]["{pid}"] in the decisions, or list the id under settled'})
                continue
            out.setdefault(row, {})[pid] = v / scale
    return out


def _note_target(key: Optional[str]) -> Optional[List[str]]:
    return str(key).split("|") if key else None


def resolve(answers: dict, data: dict, decisions: Optional[dict] = None, today: Optional[str] = None, _try_build: bool = True) -> dict:
    """{"inputs": the dict build_spec takes, "open_items": [...], "drivers": [...one line per driver...]}.

    The inputs are then built once without writing anything, so that whatever would stop the build is an open item
    here first (`_try_build` is off only where the reading calls itself for the drivers alone)."""
    dec, misshapen = decisions_in_shape(decisions)
    dec, not_periods = decisions_in_model_periods(dec)
    settled = dec.get("settled") or {}
    items: List[dict] = []
    if misshapen:
        items.append({"id": "dec:shape", "kind": "decisions", "status": "open", "blocking": True, "text": "; ".join(misshapen[:20]),
                      "about": "these parts of the decisions are not written the way they are read, so none of them is used",
                      "needs": "write each as the reference shows it, or take it out (it stays open until the file reads cleanly)"})
    ps = answers.get("setup") or {}
    prop = propose_inputs(data, {})
    setup = dict(prop["setup"])
    for page_key, key in SETUP_MAP:
        v = ps.get(page_key)
        if v not in (None, ""):
            setup[key] = str(v).strip()
    for key in ("last_actual_quarter", "last_quarterly_estimate", "first_hist_quarter"):
        pid = page_pid(setup.get(key))
        if pid and parse_pid(pid)[0] == "Q":
            setup[key] = pid
        elif setup.get(key):
            items.append({"id": f"setup:{key}", "kind": "setup", "status": "open", "text": str(setup[key]),
                          "about": f"{key.replace('_', ' ')} is not a quarter such as 3Q26", "needs": f'setup["{key}"] in the decisions'})
            setup[key] = prop["setup"].get(key) or ""
    setup["trading_currency"] = setup.get("reporting_currency") or setup.get("trading_currency")
    cases = THREE if str(ps.get("cases") or "5").startswith("3") else FIVE
    setup["case_set"] = "/".join(cases)
    squash = lambda s: re.sub(r"\s+", "", str(s)).lower()
    case_of = {squash(c): c for c in cases}
    stray: List[str] = []                  # names in the decisions that match nothing in this model
    setup["current_price"] = num(setup.get("current_price"))
    setup["price_date"] = today or dt.date.today().isoformat()
    # the month the fiscal year ends in: the page's box, else the month the data ends its years on, else December
    typed_month = setup.get("fiscal_year_end_month")
    setup["fiscal_year_end_month"] = _month(typed_month) or _month(data.get("fy_end_month")) or 12
    not_a_month = ("" if typed_month in (None, "") or _month(typed_month) else "fiscal year end month", str(typed_month))
    setup["build_rows"] = "drivers"
    setup["valuation_metric"] = {"P/E": "P/E (Adj. EPS)"}.get(setup.get("valuation_multiple") or "", setup.get("valuation_multiple") or "EV/EBITDA")
    # whether stock compensation is one of the company's adjustments is read off its reported figures
    # (spec_builder.sbc_added_back); "Y" or "N" in the decisions' setup settles it by hand
    setup["adj_sbc_addback"] = "auto"
    for key, v in (dec.get("setup") or {}).items() if isinstance(dec.get("setup"), dict) else []:
        if v is None:
            continue
        if key in ("last_actual_quarter", "last_quarterly_estimate", "first_hist_quarter"):
            pid = page_pid(v)
            if pid is None or parse_pid(pid)[0] != "Q":
                items.append({"id": f"setup:{key}", "kind": "setup", "status": "open", "text": str(v),
                              "about": f"{key.replace('_', ' ')} in the decisions is not a quarter such as 3Q26, so it is not used",
                              "needs": f'setup["{key}"] in the decisions, written as a quarter'})
                continue
            v = pid
        if key == "fiscal_year_end_month":
            if _month(v) is None:
                not_a_month = ("fiscal year end month in the decisions", str(v))
                continue
            v, not_a_month = _month(v), ("", "")
        setup[key] = v
    if not_a_month[0]:
        items.append({"id": "setup:fiscal_year_end_month", "kind": "setup", "status": "open", "text": not_a_month[1],
                      "about": f"{not_a_month[0]} is not a month (a number from 1 to 12, or the month's name), so it is not used: "
                               f"the model's years end in {_MONTHS[setup['fiscal_year_end_month'] - 1].capitalize()}",
                      "needs": 'setup["fiscal_year_end_month"] in the decisions, as a number from 1 to 12'})
    setup["current_price"] = num(setup.get("current_price"))
    if not setup["current_price"]:
        # no price typed: the date beside it would be a date for nothing
        setup["current_price"] = None
        setup["price_date"] = None
        live = str(setup.get("price_source") or "").strip().lower() in ("bloomberg", "capiq", "factset")
        items.append({"id": "price", "kind": "price", "status": "auto", "text": "",
                      "about": "no fallback price was typed. " + ("The price cell reads the live feed; where that is not loaded, every" if live else "Every")
                               + " Tearsheet cell that divides by the share price shows an error until a price is typed in Tearsheet "
                               + ("F39" if live else "D39"),
                      "needs": 'setup = {"current_price": x, "price_date": "YYYY-MM-DD"} in the decisions when the latest close is known; otherwise tell the analyst at delivery'})

    last_actual = parse_pid(str(setup.get("last_actual_quarter") or ""))

    def early_cut(rule) -> Optional[str]:
        """The "through" of a fill rule that is not after the last reported quarter, so the rule before it
        would never speak; None when every cut-off lies in the projection."""
        link = rule.get("base") if isinstance(rule, dict) else None
        while isinstance(link, dict) and last_actual:
            cut = parse_pid(loose_pid(link.get("through")) or "") if link.get("through") else None
            if cut and (cut[1], cut[2] or 4) <= (last_actual[1], last_actual[2] or 4):
                return str(link["through"])
            link = link.get("then")
        return None

    for did, r in (dec.get("driver_fill") or {}).items():
        if early_cut(r):
            not_periods.append(f"driver_fill, {did}: through {early_cut(r)} is not after the last reported quarter, so the rule before it never applies")
    if not_periods:
        items.append({"id": "dec:periods", "kind": "decisions", "status": "open", "text": "; ".join(not_periods[:20]),
                      "about": "periods in the decisions that cannot be used as written: a key that stands where a period belongs and is not one "
                               "(its figure is not used), or a fill rule's \"through\" that is not a period or is not after the last reported quarter",
                      "needs": "write each as a period of the model (3Q26, FY2029), or take it out; or list the id under settled"})
    from .spec_builder import at_the_top
    # a parent written as total revenue itself is no parent: the line stands at the top, here as in the build
    tree = at_the_top(_with_added(dec.get("revenue_tree") or prop["revenue_tree"], dec.get("revenue_tree_add")))
    cost = _with_added(dec.get("cost_tree") or prop["cost_tree"], dec.get("cost_tree_add"))
    for r in tree + cost:
        r.setdefault("label", str(r["id"]))        # a line given without a label is shown under its id
    mapping = prop["mapping"]
    if isinstance(dec.get("mapping"), list) and dec["mapping"]:
        mapping = dec["mapping"]
    elif isinstance(dec.get("mapping"), dict):
        mapping = [dict(m, **(dec["mapping"].get(m["id"]) or {})) for m in mapping]
    prop_drivers = {d["id"]: d for d in prop["drivers"]}
    dec_drivers = dec.get("drivers") or {}
    pages = {str(pd.get("id") or "") for pd in answers.get("drivers") or []}
    on_page = pages | {str(pd.get("name") or "").strip() for pd in answers.get("drivers") or []}       # a page id or a name comes first
    elsewhere = [k for k in dec_drivers if k not in on_page]
    if elsewhere:
        # a driver may be named by the id the model gives it: the reading without these entries says which driver of the page that is
        plain = resolve(answers, data, {k: v for k, v in dec.items() if k != "drivers"}, today, _try_build=False)
        page_id = {r.get("id"): r.get("page") for r in plain["drivers"] if r.get("page") in pages and r.get("id")}
        for k in elsewhere:
            if page_id.get(k) and page_id[k] not in dec_drivers:
                dec_drivers[page_id[k]] = dec_drivers.pop(k)
                continue
            stray.append(f"drivers: {k} and {page_id[k]} are the same driver, so the entry under {k} is not used" if page_id.get(k)
                         else f"drivers: no driver on the page is called {k}")
            del dec_drivers[k]
    taken = set(STATEMENT_IDS)
    rows: List[dict] = []
    grid: Dict[str, dict] = {}
    notes: Dict[str, dict] = {}
    fills: Dict[str, dict] = {}
    report: List[dict] = []
    loose: List[dict] = []                 # comments with no cell to sit on
    page_of: Dict[str, dict] = {}
    ids: Dict[str, str] = {}               # page id (d1, d12 ...) -> driver id, so the decisions can use either

    def hang(did: str, cased: bool, comments: List[dict], block: str, label: str, row: Optional[dict] = None):
        for c in comments or []:
            text = str(c.get("text") or "").strip()
            parts = _note_target(c.get("key"))
            if not text:
                continue
            if parts and len(parts) == 2 and parts[1] == "title" and row is not None:
                row["label_note"] = (row.get("label_note", "") + "\n\n" + text).strip()
            elif parts and len(parts) == 3 and page_pid(parts[2]):
                case = parts[1]
                if case == "Active" and cased:
                    case = "Base"
                notes.setdefault(did, {}).setdefault(case if cased else "Active", {})[page_pid(parts[2])] = text
            elif row is not None:
                row["label_note"] = (row.get("label_note", "") + "\n\n" + text).strip()     # a comment left unplaced sits on the driver's name
            else:
                loose.append({"on": label, "text": text})

    # ---- revenue and cost drivers typed on the page
    for pd in answers.get("drivers") or []:
        pid_ = str(pd.get("id") or "")
        name, how = str(pd.get("name") or "").strip(), str(pd.get("how_it_shows_up") or "").strip()
        sec = "cost" if str(pd.get("section") or "").lower().startswith("cost") else "rev"
        cased = str(pd.get("casing") or "active").lower() == "active"
        d_dec = dec_drivers.get(pid_) or dec_drivers.get(name) or {}
        if d_dec.get("drop"):
            report.append({"page": pid_, "name": name, "words": how, "status": "dropped", "read_as": d_dec.get("read") or "left out"})
            continue
        ref = pd.get("ref")
        proposed = pd.get("proposed") or {}
        unchanged = bool(ref) and name == str(proposed.get("name") or "").strip() and how == str(proposed.get("how") or "").strip()
        line_ids = {r["id"] for r in tree + cost}
        base = dict(prop_drivers[ref]) if ref in prop_drivers and prop_drivers[ref].get("target") in line_ids else {}
        status, source = "ok", "as proposed"
        if d_dec.get("type") or d_dec.get("formula"):
            base = dict(base, **{k: v for k, v in d_dec.items() if k not in ("read", "drop")})
            source = "as decided"
        elif base and unchanged:
            pass
        else:
            got = read_driver(name, how, sec, tree, cost)
            same = bool(base) and got["type"] == str(base.get("type") or "") and got["target"] == str(base.get("target") or "")
            if not same:
                base = {"type": got["type"], "target": got["target"], "format": got["format"]}
                status, source = ("auto", "read from the words") if got["sure"] else ("open", "not read")
        if ref in prop_drivers and base.get("id") == prop_drivers[ref].get("id") and "id" not in d_dec \
                and str(base.get("target") or "") != str(prop_drivers[ref].get("target") or ""):
            base.pop("id")       # the proposed id names the line it was proposed for: on another line the driver takes its own
        did = str(base.get("id") or "").strip()
        if did and did not in taken:
            taken.add(did)
        else:
            did = slug(name or pid_, taken)
        dtype = str(base.get("type") or "").lower()
        fmt = str(base.get("format") or ("bps" if dtype.startswith("bps") else ("amount" if dtype in ("absolute", "net_adds", "cost_per_unit") else "%")))
        target_row = next((r for r in tree + cost if r["id"] == base.get("target")), None)
        row = {"id": did, "label": name or did, "section": "Cost" if sec == "cost" else "Revenue", "target": base.get("target") or "",
               "type": dtype or "flat", "cased": "Y" if (d_dec.get("cased", cased) in (True, "Y", "y", "active")) else "N", "format": fmt,
               "represented": how, "formula": base.get("formula") or "", "fy": base.get("fy") or "", "notes": "",
               "target_sub": base["target_sub"] if "target_sub" in base else _default_sub(dtype)}
        cased = row["cased"] == "Y"
        parts = _parts_added_up(tree, row["target"])
        if parts:                # however the driver came to its line (proposed, decided or read), nothing would read it there
            status = "open"
            items.append({"id": f"drv:{pid_}", "kind": "driver", "status": "open", "blocking": True, "text": f"{name}: {how}".strip(": "),
                          "about": _adds_up_words(tree, row["target"], parts),
                          "needs": f'aim it at a part with drivers["{pid_}"] = {{"type", "target", "format"}} in the decisions, or leave it out with '
                                   f'drivers["{pid_}"] = {{"drop": true}}'})
        elif status == "open" or not dtype or (not row["target"] and dtype not in ("single", "custom")):
            status = "open"
            items.append({"id": f"drv:{pid_}", "kind": "driver", "status": "open", "blocking": True, "text": f"{name}: {how}".strip(": "),
                          "about": "this driver's type or the line it drives could not be told from the words"
                                   + (f" (closest: {dtype or 'no type'} on {row['target'] or 'no line'})" if dtype or row["target"] else ""),
                          "needs": f'drivers["{pid_}"] = {{"type", "target", "format"}} in the decisions (and the line in revenue_tree or cost_tree if it is new), or {{"drop": true}}'})
        elif status == "auto":
            items.append({"id": f"drv:{pid_}", "kind": "driver", "status": "auto", "text": f"{name}: {how}".strip(": "),
                          "about": f"read as {dtype} on {row['target']}: {describe(dtype, (target_row or {}).get('label') or row['target'])}",
                          "needs": f'check the reading; to change it set drivers["{pid_}"] in the decisions'})
        unit = str(pd.get("unit") or "")
        scale = 100.0 if fmt == "%" and unit == "%" else 1.0
        vals = _cells(pd.get("values"), cases if cased else ["Active"], scale, items, did, name)
        if fmt == "%" and unit != "%" and vals:
            big = any(abs(v) > 1.5 for r in vals.values() for v in r.values())
            if big:
                vals = {r: {p: v / 100.0 for p, v in cs.items()} for r, cs in vals.items()}
            items.append({"id": f"unit:{pid_}", "kind": "unit", "status": "auto", "text": name,
                          "about": "the page showed this driver without a % sign; the figures were taken as "
                                   + ("percentages (5.2 = 5.2%)" if big else "decimals (0.052 = 5.2%)"),
                          "needs": f'check; to change it give values["{did}"] in the decisions'})
        if vals:
            grid[did] = vals
        hang(did, cased, pd.get("comments"), f"drv:{pid_}", name, row)
        instr = str(pd.get("instruction") or "").strip()
        rule = (dec.get("driver_fill") or {}).get(pid_) or (dec.get("driver_fill") or {}).get(did)
        if rule:
            fills[did] = rule
        elif instr:
            got_rule = read_instruction(instr, fmt, cases)
            if got_rule and early_cut(got_rule):
                got_rule = None          # a cut-off that is not after the last reported quarter is not what was meant: the words come back open
            if got_rule:
                fills[did] = got_rule
                items.append({"id": f"fill:{pid_}", "kind": "fill", "status": "auto", "text": instr,
                              "about": f"{name}: the words beside the grid were read as: {rule_words(got_rule, fmt)}",
                              "needs": f'check the reading; to change it set driver_fill["{pid_}"] in the decisions'})
            else:
                items.append({"id": f"fill:{pid_}", "kind": "fill", "status": "open", "text": instr, "about": f"how to fill the blanks of {name}",
                              "needs": f'driver_fill["{pid_}"] in the decisions (see the fill rules), or values["{pid_}"]'})
        ids[pid_] = did
        rows.append(row)
        page_of[did] = pd
        typed = sum(len(c) for c in vals.values())
        report.append({"page": pid_, "id": did, "name": name, "words": how, "status": status, "source": source, "type": dtype, "target": row["target"],
                       "read_as": d_dec.get("read") or (describe(dtype, (target_row or {}).get("label") or row["target"]) if dtype else "not read"),
                       "casing": "cased" if cased else "one line", "typed_cells": typed, "instruction": instr})

    # ---- drivers the decisions add that are not on the page
    for d in dec.get("extra_drivers") or []:
        if d.get("id") and d["id"] in taken:
            stray.append(f"extra_drivers: {d['id']} is already the id of another driver, so the entry is not used")
        if d.get("id") and d["id"] not in taken:
            taken.add(d["id"])
            rows.append(dict(d))
            parts = _parts_added_up(tree, d.get("target"))
            if parts:
                items.append({"id": f"drv:{d['id']}", "kind": "driver", "status": "open", "blocking": True, "text": str(d.get("label") or d["id"]),
                              "about": _adds_up_words(tree, d.get("target"), parts),
                              "needs": 'give the entry of extra_drivers a part as its "target", or take the entry out'})
            if (dec.get("driver_fill") or {}).get(d["id"]):
                fills[d["id"]] = dec["driver_fill"][d["id"]]
            report.append({"page": "", "id": d["id"], "name": d.get("label") or d["id"], "words": d.get("represented") or "", "status": "ok",
                           "source": "added in the decisions", "type": d.get("type"), "target": d.get("target"),
                           "read_as": d.get("read") or describe(str(d.get("type") or ""), d.get("target") or ""), "casing": "one line" if _one_line(d) else "cased",
                           "typed_cells": 0, "instruction": ""})

    # ---- a proposed driver taken off the page (or dropped in the decisions) while nothing else drives its line:
    # the line still needs a rate to be projected, so the driver stays as one line and its blanks follow consensus
    driven = {r.get("target") for r in rows if r.get("target")}
    needy = {r["id"] for r in tree if str(r.get("kind") or "").strip().lower() in ("growth", "direct", "share")} | {r["id"] for r in cost}
    for p in prop["drivers"]:
        if p["id"] in taken or p.get("target") not in needy or p["target"] in driven:
            continue
        taken.add(p["id"])
        driven.add(p["target"])
        rows.append(dict(p, cased="N"))
        line_label = next((r.get("label") for r in tree + cost if r["id"] == p["target"]), p["target"])
        rule = (dec.get("driver_fill") or {}).get(p["id"])
        if rule:
            fills[p["id"]] = rule
        items.append({"id": f"drv:{p['id']}", "kind": "driver", "status": "auto", "text": str(p.get("label") or p["id"]),
                      "about": f"this driver was taken off the page, but {line_label} cannot be projected without it: it is kept as a single line "
                               "whose blanks follow consensus",
                      "needs": f"nothing if that is right; to project {line_label} another way give it a driver (drivers or extra_drivers in the "
                               "decisions) or change the line in revenue_tree / cost_tree"})
        report.append({"page": "", "id": p["id"], "name": str(p.get("label") or p["id"]), "words": "", "status": "auto", "source": "kept for its line",
                       "type": p.get("type"), "target": p["target"], "read_as": describe(str(p.get("type") or ""), line_label),
                       "casing": "one line", "typed_cells": 0, "instruction": ""})

    # ---- statement drivers: always there
    by_stmt = {s.get("id"): s for s in answers.get("statement_drivers") or []}
    for did in STATEMENT_IDS:
        pdrv = dict(prop_drivers[did])
        sd = by_stmt.get(did) or {}
        cased = str(sd.get("casing") or "inactive").lower() == "active"
        pdrv["cased"] = "Y" if cased else "N"
        scale = 100.0 if pdrv["format"] == "%" else 1.0
        vals = _cells(sd.get("values"), cases if cased else ["Active"], scale, items, did, pdrv["label"])
        if vals:
            grid[did] = vals
        src = str(sd.get("blanks_pull_from") or "").strip()
        rule = (dec.get("driver_fill") or {}).get(did)
        if rule:
            fills[did] = rule
        else:
            got = read_source(src, "%" if pdrv["format"] == "%" else "amount")
            if got is None:
                items.append({"id": f"fill:{did}", "kind": "fill", "status": "open", "text": src, "about": f"where the blanks of {pdrv['label']} come from",
                              "needs": f'driver_fill["{did}"] in the decisions'})
                got = {"from": "consensus"}
            fills[did] = {"base": got}
        rows.append(pdrv)
        typed = sum(len(c) for c in vals.values())
        report.append({"page": did, "id": did, "name": pdrv["label"], "words": "", "status": "ok", "source": "statement driver", "type": pdrv["type"],
                       "target": pdrv["target"], "read_as": "", "casing": "cased" if cased else "one line", "typed_cells": typed, "instruction": src})
    for c in answers.get("statement_comments") or []:
        parts = _note_target(c.get("key"))
        text = str(c.get("text") or "").strip()
        if not text:
            continue
        if parts and len(parts) == 3 and parts[0].startswith("stmt:") and page_pid(parts[2]):
            did = parts[0][5:]
            cased = str((by_stmt.get(did) or {}).get("casing") or "").lower() == "active"
            case = "Base" if (parts[1] == "Active" and cased) else parts[1]
            notes.setdefault(did, {}).setdefault(case if cased else "Active", {})[page_pid(parts[2])] = text
        else:
            loose.append({"on": "Statement drivers", "text": text})

    # ---- values and links the decisions give outright (model units; a typed cell on the page still wins)
    by_id = {r["id"]: r for r in rows}
    one_line = _one_line
    for did, by_case in (dec.get("values") or {}).items():
        did = ids.get(did, did)
        row = by_id.get(did)
        if row is None:
            stray.append(f"values: no driver is called {did}")
            continue
        for case, cells_ in (by_case or {}).items():
            name = "Active" if squash(case) == "active" else case_of.get(squash(case))
            if name is None:
                stray.append(f"values, {did}: no case is called {case}")
                continue
            if one_line(row):
                if name not in ("Active", "Base"):
                    stray.append(f"values, {did}: the driver has one line (Active), so it has no {name} row")
                    continue
                name = "Active"                  # a driver with one line has one row, whichever of the two names it is given
            elif name == "Active":
                name = "Base"
            tgt = grid.setdefault(did, {}).setdefault(name, {})
            for p, v in (cells_ or {}).items():
                pid = page_pid(p) or p
                tgt.setdefault(pid, v)
    for did, r in (dec.get("driver_fill") or {}).items():
        if ids.get(did, did) not in by_id:
            stray.append(f"driver_fill: no driver is called {did}")
            continue
        spread = r.get("cases") if isinstance(r, dict) else None
        for k in ("offsets", "scale"):
            if isinstance((spread or {}).get(k), dict):
                named = {}
                for case, x in spread[k].items():
                    if squash(case) in case_of:
                        named[case_of[squash(case)]] = x
                    else:
                        stray.append(f"driver_fill, {did}: no case is called {case}")
                spread[k] = named
    every = [pid for pid in (page_pid(p) for p in answers.get("periods") or []) if pid]
    for did, cells_ in (dec.get("driver_links") or {}).items():
        did = ids.get(did, did)
        row = by_id.get(did)
        if row is None:
            stray.append(f"driver_links: no driver is called {did}")
            continue
        case = "Active" if one_line(row) else "Base"
        tgt = grid.setdefault(did, {}).setdefault(case, {})
        for p, f in (cells_ or {}).items():
            if p != "*":
                tgt[page_pid(p) or p] = f
        if (cells_ or {}).get("*"):                      # "*": every period on the page that has no link of its own
            for pid in every:
                if pid not in (page_pid(p) or p for p in cells_ if p != "*"):
                    tgt[pid] = cells_["*"]

    # ---- price targets
    year = parse_pid(setup["last_actual_quarter"])[1] if setup.get("last_actual_quarter") else None
    month = setup["fiscal_year_end_month"]
    annual = [int(x) for x in re.findall(r"\d{4}", str(setup.get("annual_only_years") or ""))]
    last_q = parse_pid(setup["last_quarterly_estimate"])[1] if setup.get("last_quarterly_estimate") else None
    last_year = max(annual + ([last_q] if last_q else []) or [0])
    blocks = dec.get("tearsheet_blocks") or []
    if not blocks:
        for i, label in enumerate([ps.get("target1"), ps.get("target2")]):
            label = str(label or "").strip()
            if not label:
                continue
            y = _target_year(label, (year + 1 + i) if year else None)
            if y is None:
                continue
            metric_year = y + 1
            if last_year and metric_year > last_year:
                items.append({"id": f"target:{i + 1}", "kind": "target", "status": "auto", "text": label,
                              "about": f"the multiple for {label} would apply to FY{metric_year}, which the model does not reach; FY{last_year} is used",
                              "needs": "add the year under Annual-Only Years on the page, or set tearsheet_blocks in the decisions"})
                metric_year = last_year
            blocks.append({"label": label, "basis": "NTM" if label.upper().startswith("NTM") else "YE", "target_date": _fy_end(y, month),
                           "metric_period": f"FY{metric_year}", "blended_label": "Near Term Setup" if i == 0 else label})
    mv = (answers.get("multiples") or {}).get("values") or {}
    mults: Dict[str, dict] = {}
    weights: Dict[str, float] = {}
    for case in cases:
        w = num(mv.get(f"{case}|wt"))
        if w is not None:
            weights[case] = w / 100.0
        for j, b in enumerate(blocks[:2]):
            v = num(mv.get(f"{case}|t{j + 1}"))
            if v is not None:
                mults.setdefault(case, {})[b["label"]] = v
    label_of = {squash(b["label"]): b["label"] for b in blocks}
    for case, by_block in (dec.get("multiples") or {}).items():
        if squash(case) not in case_of:
            stray.append(f"multiples: no case is called {case}")
            continue
        for label, v in (by_block or {}).items():
            if squash(label) in label_of:
                mults.setdefault(case_of[squash(case)], {}).setdefault(label_of[squash(label)], v)
            else:
                stray.append(f"multiples, {case}: no price target is called {label}")
    for case, w in (dec.get("weights") or {}).items():
        if squash(case) in case_of:
            weights[case_of[squash(case)]] = w
        else:
            stray.append(f"weights: no case is called {case}")
    total = sum(weights.get(c, 0) for c in cases)
    if weights and abs(total - 1) > 0.005:
        if cases == THREE and [round(weights.get(c, 0), 4) for c in cases] == [0.2, 0.4, 0.2]:
            weights = {"Bear": 0.25, "Base": 0.5, "Bull": 0.25}        # the five-case defaults, with two cases gone
        else:
            items.append({"id": "weights", "kind": "weights", "status": "open", "text": ", ".join(f"{c} {weights.get(c, 0):.0%}" for c in cases),
                          "about": f"the case weights add to {total:.0%}, not 100%", "needs": "weights in the decisions, or list the id under settled"})
    weights = {c: weights[c] for c in cases if c in weights}
    mnotes: Dict[str, dict] = {}
    for c in (answers.get("multiples") or {}).get("comments") or []:
        parts, text = _note_target(c.get("key")), str(c.get("text") or "").strip()
        if not text:
            continue
        if parts and len(parts) == 3 and parts[2] in ("t1", "t2") and int(parts[2][1]) <= len(blocks):
            mnotes.setdefault(parts[1], {})[blocks[int(parts[2][1]) - 1]["label"]] = text
        else:
            loose.append({"on": "Multiples", "text": text})
    missing = [f"{c} {b['label']}" for c in cases for b in blocks[:2] if (mults.get(c) or {}).get(b["label"]) is None]
    m_instr = str((answers.get("multiples") or {}).get("instruction") or "").strip()
    if missing:
        items.append({"id": "multiples", "kind": "multiples", "status": "open" if m_instr else "auto", "text": m_instr,
                      "about": "multiples left blank: " + ", ".join(missing) + (". The box beside them says how to set them" if m_instr else ". Nothing says how to set them, so the cells stay empty in the model for the analyst to fill"),
                      "needs": 'multiples = {"<Case>": {"<target>": x}} in the decisions, or list the id under settled'})
    elif m_instr:
        items.append({"id": "multiples", "kind": "multiples", "status": "open", "text": m_instr, "about": "the note beside the multiples",
                      "needs": "multiples or weights in the decisions if it changes them, or list the id under settled"})
    ts = {"blocks": blocks, "multiples": mults, "multiple_notes": mnotes, "weights": weights,
          "current_multiple_period": (dec.get("tearsheet") or {}).get("current_multiple_period") or (f"FY{year + 1}" if year else None),
          "valuation_multiple": setup.get("valuation_multiple"), "position": setup.get("position")}
    ts.update({k: v for k, v in (dec.get("tearsheet") or {}).items() if k != "current_multiple_period"})

    # ---- DCF
    dvals = (answers.get("dcf") or {}).get("values") or {}
    dcf: dict = {"exit_multiples": {}, "notes": {"exit_multiples": {}}}
    for key, unit in DCF_KEYS.items():
        raw = dvals.get(f"{key}|v")
        if raw in (None, ""):
            continue
        if unit == "text":
            dcf[key] = _as_date(raw) or str(raw)
        else:
            v = num(raw)
            if v is not None:
                dcf[key] = v / 100.0 if unit == "%" else v
    for case in cases:
        v = num(dvals.get(f"exit|{case}"))
        if v is not None:
            dcf["exit_multiples"][case] = v
    for c in (answers.get("dcf") or {}).get("comments") or []:
        parts, text = _note_target(c.get("key")), str(c.get("text") or "").strip()
        if not text:
            continue
        if parts and len(parts) == 3 and parts[1] == "exit":
            dcf["notes"]["exit_multiples"][parts[2]] = text
        elif parts and len(parts) == 3 and parts[1] in DCF_KEYS:
            dcf["notes"][parts[1]] = text
        else:
            loose.append({"on": "DCF", "text": text})
    for k, v in (dec.get("dcf") or {}).items():
        if k == "exit_multiples":
            for case, x in (v or {}).items():
                if squash(case) in case_of:
                    dcf["exit_multiples"].setdefault(case_of[squash(case)], x)
                else:
                    stray.append(f"dcf.exit_multiples: no case is called {case}")
        elif k in ("cash_lines", "debt_lines"):
            dcf[k] = v
        else:
            dcf.setdefault(k, v)
    if stray:
        items.append({"id": "dec:names", "kind": "decisions", "status": "open", "blocking": True, "text": "; ".join(stray[:20]),
                      "about": "names in the decisions that match no case, no price target or no driver of this model, so those parts are not used "
                               f"(cases: {', '.join(cases)}; price targets: {', '.join(b['label'] for b in blocks) or 'none'}; "
                               "the drivers and their ids are in the two lists resolve prints, drivers and statement_drivers)",
                      "needs": "spell each as the model has it: multiples by case and then by the price target's label; weights, exit multiples, case "
                               "spreads and the rows under values by case; values, driver_fill and driver_links by a driver's id (or its page id); "
                               "drivers by a page driver's page id, its name or its id"})
    d_instr = str((answers.get("dcf") or {}).get("instruction") or "").strip()
    d_missing = [k for k in ("tax_rate", "rfr", "beta", "erp", "kd_after_tax", "equity_weight") if dcf.get(k) is None]
    d_missing += [f"exit multiple {c}" for c in cases if dcf["exit_multiples"].get(c) is None]
    if d_instr or d_missing:
        items.append({"id": "dcf", "kind": "dcf", "status": "open" if d_instr else "auto", "text": d_instr,
                      "about": ("DCF inputs left blank: " + ", ".join(d_missing) + ". " if d_missing else "")
                               + ("The box beside them says how to set them" if d_instr else "Nothing says how to set them, so the cells stay empty in the model for the analyst to fill"),
                      "needs": "dcf in the decisions, or list the id under settled"})

    # ---- Variance tab
    vt_ans = answers.get("variance_tab") or {}
    vt_dec = dec.get("variance_tab") or {}
    std = []
    for label in vt_ans.get("standard_rows") or []:
        key = VARIANCE_KEYS.get(str(label).strip().lower())
        if key and key not in std:
            std.append(key)
    extra = []
    decided = {str(x.get("name") or x.get("label") or "").strip().lower(): x for x in vt_dec.get("extra_rows") or []}
    lines = [{"id": n["id"], "label": n["label"], "sheet": "Revenue Build", "street_label": n.get("data_label"), "street_section": n.get("data_section")} for n in tree]
    lines += [{"id": r["id"], "label": r["label"], "sheet": "Margin Build", "street_label": r.get("data_label"), "street_section": r.get("data_section")} for r in cost]
    for i, x in enumerate(vt_ans.get("extra_rows") or [], 1):
        name, what = str(x.get("name") or "").strip(), str(x.get("what") or "").strip()
        got = decided.pop(name.lower(), None)
        if got:
            extra.append(dict(got, name=name or got.get("name")))
            continue
        hit = _find_line(_words(f"{name} {what}"), lines)
        if hit and not re.search(r"margin|%|per |ratio|rate", f"{name} {what}", re.I):
            extra.append({"name": name, "sheet": hit["sheet"], "line": hit["id"], "kind": "amount",
                          "street_label": hit.get("street_label"), "street_section": hit.get("street_section")})
            items.append({"id": f"vrow:{i}", "kind": "variance_row", "status": "auto", "text": f"{name}: {what}".strip(": "),
                          "about": f"read as the line {hit['label']} on the {hit['sheet']}", "needs": "check; to change it set variance_tab.extra_rows in the decisions"})
        else:
            items.append({"id": f"vrow:{i}", "kind": "variance_row", "status": "open", "text": f"{name}: {what}".strip(": "),
                          "about": "which model line this extra Variance row shows",
                          "needs": 'variance_tab.extra_rows = [{"name", "sheet", "line", "kind", "street_label", "street_section"}] in the decisions'})
    extra += list(decided.values())
    variance_tab = {"enabled": vt_dec.get("enabled", True), "standard_rows": std or None, "extra_rows": extra}
    if vt_dec.get("street_series"):
        variance_tab["street_series"] = vt_dec["street_series"]

    # ---- side builds and the free text
    specs = dec.get("side_builds_specs") or []
    spec_names = {str(s.get("name") or "").strip().lower() for s in specs if isinstance(s, dict)}
    side = []
    for i, b in enumerate(answers.get("side_builds") or [], 1):
        tab, what = str(b.get("tab") or "").strip(), str(b.get("what") or "").strip()
        side.append({"name": tab, "driver": "", "description": what})
        if tab.lower() not in spec_names:
            items.append({"id": f"side:{i}", "kind": "side_build", "status": "open", "text": f"{tab}: {what}".strip(": "),
                          "about": "a side build tab to write", "needs": "side_builds_specs (and driver_links for the driver it feeds) in the decisions"})
    other = str(answers.get("anything_else") or "").strip()
    if other:
        items.append({"id": "anything_else", "kind": "anything_else", "status": "open", "text": other, "about": "what the analyst wrote under Anything Else",
                      "needs": "act on it through the decisions, then list the id under settled with one line on what was done"})
    shot = str(answers.get("buyside_screenshot") or "").strip()
    if shot and shot.lower() != "none":
        items.append({"id": "screenshot", "kind": "screenshot", "status": "open", "text": shot, "about": "the buyside numbers the analyst pasted as a picture",
                      "needs": 'read the picture (the file named here, beside the answers file) and show each line it gives on the Variance tab, as an extra row '
                               'with the buyside figures in the comparison column: variance_tab.extra_rows = [{"name": "EPS (buyside)", "sheet", "line", '
                               '"kind", "street": {"<period>": figure}}] in the decisions; then list the id under settled'})
    for it in items:
        if it["id"] in settled and not it.get("blocking"):      # a blocking item stays open until its cause is gone
            it["status"] = "settled"
            it["settled"] = str(settled[it["id"]])
    if str(ps.get("comments") or "").lower().startswith("i will"):
        setup["comments_policy"] = "I will add my own"

    inputs = {"setup": setup, "files": prop.get("files") or [], "revenue_tree": tree, "cost_tree": cost, "drivers": rows, "variance": [],
              "deltas": prop.get("deltas") or [], "side_builds": side, "side_builds_specs": specs, "guidance": dec.get("guidance") or [],
              "buyside": dec.get("buyside") or [], "kpi_history": dec.get("kpi_history") or {}, "mapping": mapping,
              "driver_grid": grid, "driver_grid_notes": notes, "driver_fill": fills, "align_signs": True, "tearsheet": ts, "dcf": dcf,
              "variance_tab": variance_tab,
              "page": {"drivers": report, "loose_comments": loose, "anything_else": other, "screenshot": shot if shot.lower() != "none" else "",
                       "multiples_note": m_instr, "dcf_note": d_instr, "settled": {k: str(v) for k, v in settled.items()},
                       "notes": [str(x) for x in dec.get("notes") or []],
                       "items": [{k: it.get(k) for k in ("id", "kind", "status", "text", "about", "settled") if it.get(k) not in (None, "")} for it in items]}}
    inputs["data_fixes"] = dec.get("data_fixes") or {}
    if not _try_build:
        return {"inputs": inputs, "open_items": items, "drivers": report}
    late = []
    dry, why = _dry_run(inputs, data)
    if why.startswith("side_builds_specs:"):
        late.append({"id": "side:spec", "kind": "side_build", "status": "open", "blocking": True, "text": why.split(":", 1)[1].strip(),
                     "about": "a side build cannot be built as it is written in the decisions",
                     "needs": "put it right in side_builds_specs (it stays open until the tab builds; listing it under settled does nothing)"})
    elif why.startswith("driver_links:"):
        late.append({"id": "side:link", "kind": "side_build", "status": "open", "blocking": True, "text": why.split(":", 1)[1].strip(),
                     "about": "a driver is linked to a side-build tab or row that is not there",
                     "needs": "put the tab name and the row key right in driver_links or values (they are spelt as in side_builds_specs); "
                              "it stays open until every link finds its row"})
    elif why.startswith("variance_tab:"):
        late.append({"id": "vrow:spec", "kind": "variance_row", "status": "open", "blocking": True, "text": why.split(":", 1)[1].strip(),
                     "about": "an extra Variance row cannot be built as it is written: its Street column would not be the same measure as the model row, "
                              "or a field of the row is not one the row takes",
                     "needs": "put the row right in variance_tab.extra_rows, the way the text says (it stays open until the row builds; "
                              "listing it under settled does nothing)"})
    elif why and not any(it.get("blocking") and it.get("status") == "open" for it in items):
        late.append({"id": "dec:build", "kind": "decisions", "status": "open", "blocking": True, "text": why,
                     "about": "the model cannot be put together from the page and the decisions as they stand: the text is what stopped it",
                     "needs": "put right what the text names in the decisions (a line id, a formula, a part written another way than the reference "
                              "shows it); where the text does not name the part, take the parts of the decisions out one at a time: the one "
                              "without which the model builds is the one to put right. It stays open until the model builds, and listing it "
                              "under settled does nothing"})
    stale = stale_item(inputs, data, dry, bool(why))
    if stale:
        if stale["id"] in settled:
            stale["status"], stale["settled"] = "settled", str(settled[stale["id"]])
        late.append(stale)
    for it in late:
        items.append(it)
        inputs["page"]["items"].append({k: it.get(k) for k in ("id", "kind", "status", "text", "about", "settled") if it.get(k) not in (None, "")})
    return {"inputs": inputs, "open_items": items, "drivers": report}


def _dry_run(inputs: dict, data: dict):
    """(the spec these inputs build, "") or (None, why they do not build yet). What the build itself refuses comes
    back in its own words; anything else that stops it comes back with the kind of error in front."""
    import copy
    from .spec_builder import DecisionError, build_spec
    try:
        return build_spec(copy.deepcopy(inputs), data)[0], ""
    except DecisionError as e:
        return None, str(e.args[0]) if e.args else (str(e) or type(e).__name__)
    except Exception as e:
        return None, f"{type(e).__name__}: {e.args[0] if e.args else e}".rstrip(": ")


def _with_added(rows: List[dict], added) -> List[dict]:
    """The tree with the decisions' extra lines: a line with an id already there replaces it, a new one goes
    after its parent's last child (or at the end). Two ids are the same where the build reads them as the same
    (capitals and spaces aside), and a parent comes out spelt the way its line's id is."""
    out = [dict(r) for r in rows]
    for new in added or []:
        if not isinstance(new, dict) or not new.get("id"):
            continue
        at = next((i for i, r in enumerate(out) if _line_id(r.get("id")) == _line_id(new["id"])), None)
        if at is not None:
            out[at] = dict(out[at], **dict(new, id=out[at]["id"]))
            continue
        up = _line_id(new.get("parent"))
        kin = [i for i, r in enumerate(out) if up and up in (_line_id(r.get("parent")), _line_id(r.get("id")))]
        out.insert(kin[-1] + 1 if kin else len(out), dict(new))
    spelt: Dict[str, str] = {}
    for r in out:
        if r.get("id"):
            spelt.setdefault(_line_id(r["id"]), r["id"])
    for r in out:
        up = _line_id(r.get("parent"))
        if up in spelt:
            r["parent"] = spelt[up]
    return out


def stale_item(inputs: dict, data: dict, dry: Optional[dict] = None, failed: bool = False) -> Optional[dict]:
    """An open item when a quarter the model takes as reported is still an estimate in some of the files
    (printouts taken before the report), naming the model lines that have nothing better than the estimate.
    `dry` is the spec the inputs build; `failed` says they do not build yet (a driver still unread), and
    the item then goes out without the lines."""
    from .parse_data import stale_periods
    pids = stale_periods(data)
    if not pids:
        return None
    if dry is None and not failed:
        dry, why = _dry_run(inputs, data)
        failed = bool(why)
    lines = None if failed or dry is None else (dry.get("stale") or [])
    if lines == []:
        return None                  # every line the model reads has a reported figure, or the model does not take the period as reported
    if lines:
        pids = [pid for pid in pids if any(pid in x["periods"] for x in lines)] or pids
    old = sorted({str(l.get("file") or "") for l in data.get("lines", []) if any(e and pid in pids for pid, e in (l.get("est") or {}).items())})
    about = (f"{', '.join(pids)} {'is' if len(pids) == 1 else 'are'} reported in the data, but {', '.join(old)} "
             f"{'was' if len(old) == 1 else 'were'} saved before the report and still {'carries' if len(old) == 1 else 'carry'} an estimate")
    if lines:
        names = []
        for x in lines:
            name = x["label"] + (f" ({x['section']})" if x.get("section") else "")
            if name not in names:
                names.append(name)
        about += f"; these model lines have only that estimate, which would sit in the history: {'; '.join(names)}"
    return {"id": "data:reported", "kind": "data", "status": "open", "text": ", ".join(pids), "about": about,
            "needs": 'tell the analyst the printouts predate the report (a fresh printout is the clean fix); meanwhile, for each line whose reported figure '
                     'is in another file in the folder, data_fixes = {"<line>" or "<line>|<section>": {"<period>": figure, "_from": "the file"}} in the '
                     'decisions; then settled["data:reported"] with what was done'}


def _as_date(raw) -> Optional[str]:
    s = str(raw or "").strip()
    for f in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%d-%b-%Y", "%d-%b-%y", "%b %d, %Y", "%B %d, %Y", "%d %b %Y", "%d %B %Y"):
        try:
            return dt.datetime.strptime(s, f).date().isoformat()
        except ValueError:
            continue
    return None


def summary(result: dict) -> dict:
    """What the session needs to see after `resolve`: every driver and how it was read, and what is still open."""
    items = result["open_items"]
    return {"drivers": [{k: r.get(k) for k in ("page", "id", "name", "words", "status", "read_as", "casing", "typed_cells", "instruction") if r.get(k) not in (None, "")}
                        for r in result["drivers"] if r.get("source") != "statement driver"],
            "statement_drivers": [{"id": r["id"], "casing": r["casing"], "typed_cells": r["typed_cells"], "blanks_pull_from": r["instruction"]}
                                  for r in result["drivers"] if r.get("source") == "statement driver"],
            "open": [i for i in items if i["status"] == "open"],
            "check": [i for i in items if i["status"] == "auto"],
            "settled": [i for i in items if i["status"] == "settled"],
            "blocking": [i["id"] for i in items if i["status"] == "open" and i.get("blocking")]}
