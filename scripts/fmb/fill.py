"""Filling the driver cells the analyst left blank.

A typed cell is never touched. A blank one is filled, in this order:
  1. the driver's fill rule, when the inputs carry one (`inputs["driver_fill"][<driver id>]`);
  2. Bloomberg consensus: the consensus line itself for a statement driver (tax rate, D&A, share
     count, capex ...), or the value the consensus for the driven line implies for a build driver
     (consensus revenue a year apart for a growth rate, consensus cost over consensus revenue for
     a margin or a % of revenue);
  3. the driver's own recent history (statement drivers only): the last reported quarter for a
     run-rate item, the average of the last four for a lumpy one, the median for a rate, zero for
     a financing choice nobody stated; where the data has the line by year only, a quarter of the
     last reported year (the year's own level for a rate or a share count).
A build driver that neither a rule nor consensus can fill stays blank and is reported.
The other cases of a cased driver follow Base unless the rule spreads them.

Fill rule:
  {"base":  {"from": "consensus" | "history" | "last_actual" | "avg4" | "median4" | "zero"}
          | {"from": "hold"}                            the cell to its left (typed or filled), else the last reported quarter
          | {"from": "flat", "value": 0.21}             one figure in every blank quarter
          | {"from": "values", "values": {"4Q26": 0.07, "FY2029": 0.06}}
          | {"from": "prior_year", "add": 0.005}        the same quarter a year earlier, plus `add` (optional)
          | {"from": "growth", "rate": 0.05}            the same quarter a year earlier x (1 + rate)
          | {"from": "formula", "formula": "={drv:other:Base}*0.5"},
            any of these may carry "then": {...another base rule...}, used for the periods the first has nothing for
            (after it, consensus and history are still tried in the usual order), and "through": "FY2027" (or
            "4Q27"): the rule speaks up to the end of that period and "then" takes over after it
          A rule that speaks for every quarter (hold, flat, zero, the history rules) speaks for the years the model
          carries by year only as well: the same figure for a rate, a price or a share count, four quarters of it
          for an amount, the prior year's level for "hold" (the prior year's four quarters together for net adds
          and for basis points added quarter on quarter). Consensus is not put in its place.
   "cases": {"step": 0.01}                              one step per case away from Base
          | {"offsets": {"Bear": -0.02, "Bull": 0.02}}  added to Base
          | {"scale": {"Bear": 0.95, "Bull": 1.05}}     multiplied by Base
          | {"same_as_base": true},
   "better": "higher" | "lower"}                        which way Bull lies (default: lower for a cost)
A figure a rule gives for an outflow or an inflow (capex, buybacks, interest ...) is turned to the sign
the statements use, like a typed one. Every fill is returned as a log line for the build notes.
"""
from __future__ import annotations

import statistics
from typing import Dict, List, Optional

from . import canon, street
from .periods import PeriodAxis, loose_pid, parse_pid

RUN_RATE = {"interest_income", "interest_expense", "dep", "amort", "da", "sbc", "shares_basic", "shares_dil"}
ZERO = {"other_nonop", "adj_other", "debt_change", "buybacks"}
RATES = {"tax_rate", "adj_tax_rate", "recv_pct", "inv_pct", "prepaid_pct", "pay_pct", "accrued_pct", "defrev_pct"}
LEVELS = {"shares_basic", "shares_dil"}          # a year's figure is already the size of a quarter's
# statement drivers whose sign is fixed by what they are (an outflow is always an outflow)
FIXED_SIGN = {"capex", "buybacks", "dividends", "rsu_tax", "interest_expense", "stock_issued", "interest_income", "dep", "amort", "da", "sbc"}
# the sign each takes in the statements when its own history does not show one: the statements add every
# line, so an expense or an outflow is negative and an add-back or an inflow positive
CANON_SIGN = {"capex": -1, "buybacks": -1, "dividends": -1, "rsu_tax": -1, "interest_expense": -1,
              "stock_issued": 1, "interest_income": 1, "dep": 1, "amort": 1, "da": 1, "sbc": 1}
WC_BASE = {did: (line, base) for line, (did, base) in canon.WC_DRIVER_FOR.items()}
CASE_STEPS = {5: {"Disaster": -2, "Bear": -1, "Base": 0, "Bull": 1, "Blowout": 2}, 3: {"Bear": -1, "Base": 0, "Bull": 1}}
PCT_TYPES = {"yoy_pct", "qoq_pct", "gm_pct", "pct_of_base", "pct_level"}


def _numeric(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _sign(vals: List[float]) -> int:
    """+1 / -1 when every non-zero value has that sign, else 0."""
    nz = [v for v in vals if _numeric(v) and abs(v) > 1e-12]
    if not nz:
        return 0
    if all(v > 0 for v in nz):
        return 1
    if all(v < 0 for v in nz):
        return -1
    return 0


class Filler:
    def __init__(self, data: dict, dv, axis: PeriodAxis, cases: List[str], DATA: Dict[str, Dict[str, float]], tree: List[dict],
                 cost: List[dict], history: Dict[str, Dict[str, float]], clean_id):
        self.data, self.dv, self.axis, self.cases, self.DATA, self.history = data, dv, axis, cases, DATA, history
        self.est = [p for p in axis.periods if p.estimate and (p.kind == "Q" or p.annual_only)]
        self.actual_q = [p for p in axis.actual_quarters()]
        self.recent = [p.pid for p in self.actual_q[-4:]]
        self.log: List[dict] = []
        self.nodes = {clean_id(r["id"]): r for r in tree if r.get("id")}
        self.costs = {clean_id(r["id"]): r for r in cost if r.get("id")}
        self.clean_id = clean_id
        self._levels: Dict[str, Dict[str, float]] = {}
        self._total_rev: Optional[Dict[str, float]] = None

    # ---- consensus levels of the lines the build drivers drive -------------------------------
    def total_rev(self) -> Dict[str, float]:
        if self._total_rev is None:
            self._total_rev = dict(self.dv.first_match(["Revenue", "Total Revenue", "Total Revenues", "Revenues", "Net Sales"])[1] or {})
        return self._total_rev

    def level(self, line: str) -> Dict[str, float]:
        """Consensus (and reported) level of a model line, by period."""
        if line in self._levels:
            return self._levels[line]
        row = self.nodes.get(line) or self.costs.get(line)
        s: Dict[str, float] = {}
        if line in ("total_rev", "m_total_rev"):
            s = self.total_rev()
        elif row is not None and row.get("data_label"):
            s = dict(self.dv.series(row["data_label"], row.get("data_section")) or {})
        if not s and line in self.nodes:
            kids = [k for k, n in self.nodes.items() if self.clean_id(n.get("parent") or "") == line and str(n.get("kind") or "").lower() != "kpi"]
            parts = [self.level(k) for k in kids]
            if parts and all(parts):
                for pid in set.intersection(*[set(x) for x in parts]):
                    s[pid] = sum(x[pid] for x in parts)
        self._levels[line] = s
        return s

    def at(self, line: str, p) -> Optional[float]:
        """Level of a line in a period: the model's own history for a reported period, else consensus;
        a fiscal year without a figure is the sum of its four quarters."""
        if p is None:
            return None
        hist = self.DATA.get(line) or {}
        if not p.estimate and hist.get(p.pid) is not None and _numeric(hist[p.pid]):
            return hist[p.pid]
        s = self.level(line)
        v = s.get(p.pid)
        if v is None and p.kind == "FY":
            qs = [self.at(line, q) for q in self.axis.quarters_of(p.fy)]
            if len(qs) == 4 and all(x is not None for x in qs):
                return sum(qs)
        return v

    def implied(self, d: dict, p) -> Optional[float]:
        """What consensus implies for a build driver in period p; None when it cannot be worked out."""
        dtype = d.get("type") or ""
        target = d.get("target") or {}
        line = d.get("cost_line") or target.get("line") or ""
        if not line:
            return None
        ax = self.axis
        prev = ax.prior_year(p) if (dtype in ("yoy_pct", "bps_yoy") or p.kind == "FY") else ax.prior_period(p)
        if dtype in ("gm_pct", "pct_of_base"):
            row = self.costs.get(line) or {}
            seg = self.clean_id(row.get("segment") or "")
            is_cogs = str(row.get("section") or "").lower().startswith("cogs")
            top = seg in self.nodes and not self.nodes[seg].get("parent")       # the build prices a COGS line off its own segment's revenue
            base = seg if (is_cogs and top) else "total_rev"
            c, b = self.at(line, p), self.at(base, p)
            if c is None or not b:
                return None
            return 1 - c / b if dtype == "gm_pct" else c / b
        if target.get("sub") == "pct_total":
            parent = self.clean_id((self.nodes.get(line) or {}).get("parent") or "") or "total_rev"
            v, b = self.at(line, p), self.at(parent, p)
            return v / b if v is not None and b else None
        v = self.at(line, p)
        if v is None:
            return None
        if dtype in ("yoy_pct", "qoq_pct"):
            b = self.at(line, prev)
            return v / b - 1 if b else None
        if dtype == "net_adds":
            b = self.at(line, prev)
            return v - b if b is not None else None
        if dtype in ("bps_qoq", "bps_yoy"):
            b = self.at(line, prev)
            if b is None:
                return None
            k = 100.0 if max(abs(v), abs(b)) <= 1.5 else 1.0      # a ratio held as 0.652, or printed as 65.2
            return (v - b) * 100.0 * k
        if dtype == "pct_level":
            return v / 100.0 if abs(v) > 1.5 else v
        if dtype == "absolute":
            return v
        return None

    # ---- history of a statement driver ----------------------------------------------------------
    def hist(self, d: dict) -> Dict[str, float]:
        did = d["id"]
        if did in WC_BASE:
            line, base = WC_BASE[did]
            bs = self.DATA.get(line) or {}
            rev, cogs, oi = self.history.get("total_rev") or {}, self.DATA.get("cogs") or {}, self.history.get("op_inc_is") or {}
            out = {}
            for pid, v in bs.items():
                b = rev.get(pid) if base == "rev" else (cogs.get(pid) if base == "cogs" else (rev[pid] - oi[pid] if pid in rev and pid in oi else None))
                if _numeric(v) and b:
                    out[pid] = v / b
            return out
        target = d.get("target") or {}
        if target.get("line") and not target.get("sub"):
            return {pid: v for pid, v in (self.DATA.get(target["line"]) or {}).items() if _numeric(v)}
        return {pid: v for pid, v in (self.DATA.get(did) or {}).items() if _numeric(v)}

    def actual(self, d: dict, p) -> Optional[float]:
        """What a driver was in a reported period: its own line for a statement driver, what its line did
        for a build driver (the growth the revenue line showed, the margin the cost line ran at)."""
        if p is None:
            return None
        v = self.hist(d).get(p.pid)
        if not _numeric(v) and d.get("section") not in ("is", "bs", "cf"):
            v = self.implied(d, p)
        return v if _numeric(v) else None

    def recent_values(self, d: dict) -> List[float]:
        h = self.hist(d)
        vals = [h[pid] for pid in self.recent if pid in h]
        if not vals and d.get("section") not in ("is", "bs", "cf"):
            vals = [v for v in (self.actual(d, p) for p in self.actual_q[-4:]) if v is not None]
        return vals

    def from_history(self, d: dict, how: Optional[str] = None):
        """(value for a blank quarter, words) from the driver's own history; (None, reason) when it has none."""
        did = d["id"]
        vals = self.recent_values(d)
        how = how or ("zero" if did in ZERO else ("median4" if did in RATES or d.get("fmt") in ("pct_plain", "pct") else ("last_actual" if did in RUN_RATE else "avg4")))
        if how == "zero":
            return 0.0, "zero, since nothing was stated"
        if not vals:
            return self.from_last_year(d) or (None, "no reported history to go on")
        if how == "last_actual":
            return vals[-1], "the last reported quarter, held flat"
        if how == "median4":
            return statistics.median(vals), f"the median of the last {len(vals)} reported quarters"
        return sum(vals) / len(vals), f"the average of the last {len(vals)} reported quarters"

    def from_last_year(self, d: dict):
        """(value for a blank quarter, words) from the last reported fiscal year, for a driver the data
        carries by year only (an annual export and no quarterly line); None when it has no such year."""
        h = self.hist(d)
        years = [p for p in self.axis.periods if p.kind == "FY" and not p.estimate and _numeric(h.get(p.pid))]
        if not years:
            return None
        p = years[-1]
        v, did = h[p.pid], d["id"]
        why = "since the data has it by year only"
        if did in WC_BASE:
            return None              # a ratio to a balance needs the reported balance itself (the build holds such a line flat)
        if did in RATES or did in LEVELS or d.get("fmt") in ("pct_plain", "pct"):
            return v, f"the {p.pid} level, {why}"
        return v / 4.0, f"a quarter of the {p.pid} figure, {why}"

    # ---- consensus for a statement driver --------------------------------------------------------
    def street_for(self, d: dict):
        """({pid: value}, description, whose estimates they are) from the consensus line for a statement
        driver, on the model's sign and scale."""
        labels = street.DRIVER_LABELS.get(d["id"])
        if not labels:
            return {}, "", ""
        h = self.hist(d)
        cand = street.pick(self.data, labels, self.axis, None)
        if not cand:
            return {}, "", ""
        who = street.source_words(cand.get("source"), cand.get("file"))
        vals = dict(cand["values"])
        pct = d.get("fmt") in ("pct_plain", "pct") or d["id"] in RATES
        if pct and any(abs(v) > 1.5 for v in vals.values() if _numeric(v)):
            vals = {pid: v / 100.0 for pid, v in vals.items()}
        pairs = [(vals[pid], h[pid]) for pid in self.recent if pid in vals and pid in h and pid not in cand["est"]]
        flipped = False
        if not pct:
            if pairs and sum(1 for c, a in pairs if c * a < 0) > len(pairs) / 2:
                flipped = True
            elif not pairs and d["id"] in FIXED_SIGN:
                hs, cs = _sign([h[pid] for pid in self.recent if pid in h]), _sign([v for pid, v in vals.items() if pid in cand["est"]])
                flipped = hs != 0 and cs != 0 and hs != cs
            if flipped:
                vals = {pid: -v for pid, v in vals.items()}
                pairs = [(-c, a) for c, a in pairs]
        gaps = [abs(c - a) / max(abs(a), 1e-9) for c, a in pairs if abs(a) > 1e-9]
        if gaps and sum(gaps) / len(gaps) > 0.25 and not pct:
            return {}, f"the consensus line {street.describe(cand)} sits {sum(gaps) / len(gaps):.0%} away from the reported figures, so it was not used", who
        out = {p.pid: vals[p.pid] for p in self.est if vals.get(p.pid) is not None and p.pid in cand["est"]}
        return out, street.describe(cand) + (" (sign reversed to match the statements)" if flipped else ""), who

    def whose(self, d: dict, p) -> str:
        """Whose estimate the line a build driver drives carries in period p: Bloomberg consensus, or the
        other file by name; plain "consensus" where the line is put together from several."""
        line = d.get("cost_line") or (d.get("target") or {}).get("line") or ""
        row = self.nodes.get(line) or self.costs.get(line) or {}
        label = row.get("data_label")
        if label:
            rec = self.dv.used.get(f"{label}|{row.get('data_section') or ''}".lower()) or {}
            for (src, fname), pids in (rec.get("from") or {}).items():
                if p.pid in pids:
                    return street.source_words(src, fname)
        return "consensus"

    # ---- one driver -----------------------------------------------------------------------------------
    def note(self, d: dict, case: str, how: str, detail: str, pids: List[str]):
        if pids:
            self.log.append({"driver": d["id"], "label": d.get("label") or d["id"], "case": case, "how": how, "detail": detail, "periods": list(pids)})

    def year_level(self, d: dict, row: Dict[str, object], fy) -> Optional[float]:
        """A fiscal year's figure for a driver: the annual cell itself, or its four quarters put
        together the way the driver's year is (a sum for a flow, an average or the last quarter for a rate)."""
        if fy is None:
            return None
        if fy.annual_only:
            v = row.get(fy.pid) if fy.estimate else self.hist(d).get(fy.pid)
            return v if _numeric(v) else None
        dtype, rule = d.get("type") or "", str(d.get("fy") or "")
        if dtype in ("qoq_pct", "net_adds", "bps_qoq", "bps_yoy", "cost_per_unit", "custom", "single"):
            return None
        qs = [row.get(q.pid) if q.estimate else self.actual(d, q) for q in self.axis.quarters_of(fy.fy)]
        if len(qs) != 4 or not all(_numeric(x) for x in qs):
            return None
        rate = dtype in PCT_TYPES or d.get("fmt") in ("pct_plain", "pct", "mult", "price")
        if rule == "last":
            return qs[-1]
        return sum(qs) / 4.0 if (rate or rule == "avg") else sum(qs)

    def rule_value(self, d: dict, rule: dict, p, row: Dict[str, object]):
        """(value, how, detail) for one blank cell under one base rule; value None when the rule has nothing for it."""
        v, how, detail = self._one_rule(d, rule, p, row)
        if v is None and isinstance(rule.get("then"), dict):
            return self.rule_value(d, rule["then"], p, row)
        return v, how, detail

    def _one_rule(self, d: dict, rule: dict, p, row: Dict[str, object]):
        src = str(rule.get("from") or "").lower()
        if src == "values":
            vals = rule.get("values") or {}
            if vals.get(p.pid) is not None:
                return vals[p.pid], "rule", "the figures given for these periods"
            return None, "", ""
        if src == "formula" and rule.get("formula"):
            return str(rule["formula"]), "rule", "a formula"
        if src in ("prior_year", "growth"):
            py = self.axis.prior_year(p)
            if py is None:
                return None, "", ""
            if p.kind == "FY":
                base = self.year_level(d, row, py)
            else:
                base = row.get(py.pid) if py.estimate else self.actual(d, py)
            if not _numeric(base):
                return None, "", ""
            rate = float(rule.get("rate") or 0.0) if src == "growth" else 0.0
            add = float(rule.get("add") or 0.0)
            words = "the same period a year earlier" + (f", grown {rate:.1%}" if rate else "") + (f", plus {add:.4g}" if add else "")
            return base * (1 + rate) + add, "rule", words
        if src == "hold":
            if p.annual_only:
                py = self.axis.prior_year(p)
                v = self.year_level(d, row, py)
                dtype = d.get("type") or ""
                if v is None and py is not None and dtype in ("bps_yoy", "cost_per_unit"):
                    last = py if py.annual_only else (self.axis.quarters_of(py.fy) or [None])[-1]     # a rate set period by period: the last one stands
                    v = None if last is None else (row.get(last.pid) if last.estimate else self.actual(d, last))
                elif v is None and py is not None and not py.annual_only and dtype in ("net_adds", "bps_qoq"):
                    # a change added quarter by quarter: the year's is the four together, as in the driver's own year column
                    qs = [row.get(q.pid) if q.estimate else self.actual(d, q) for q in self.axis.quarters_of(py.fy)]
                    v = sum(qs) if len(qs) == 4 and all(_numeric(x) for x in qs) else None
                return (v, "rule", "held at the prior year's level") if _numeric(v) else (None, "", "")
            prev = self.axis.prior_period(p)
            v = None if prev is None else (row.get(prev.pid) if prev.estimate else self.actual(d, prev))
            if not _numeric(v):
                return None, "", ""
            return v, "rule", "held at the level of the period before"
        v, how, words = None, "", ""
        if src == "flat" and rule.get("value") is not None:
            v, how = rule.get("value"), "rule"
            words = "zero" if _numeric(v) and float(v) == 0 else "one figure across the blank periods"
        elif src == "zero":
            v, how, words = 0.0, "rule", "zero"
        elif src in ("last_actual", "avg4", "median4", "history"):
            v, words = self.from_history(d, None if src == "history" else src)
            how = "history"
        if v is not None and p.annual_only:
            v = self.for_year(d, v)          # the rule gives a quarter's figure; a year carried by year only takes the year's
        return (v, how, words) if v is not None else (None, "", "")

    def for_year(self, d: dict, v):
        """A quarter's figure as that of a year the model carries by year only: the same for a rate, a price or a
        share count, four quarters of it for an amount; None where a year is not put together from its quarters."""
        if not _numeric(v):
            return None
        if float(v) == 0:
            return 0.0
        dtype = d.get("type") or ""
        if dtype in ("qoq_pct", "custom", "single"):
            return None
        rate = (dtype in PCT_TYPES or dtype in ("bps_yoy", "cost_per_unit") or d.get("fmt") in ("pct_plain", "pct", "mult", "price")
                or d["id"] in RATES or d["id"] in LEVELS)
        return v if (rate or str(d.get("fy") or "") in ("avg", "last")) else 4.0 * v

    def head(self, rule, p):
        """The base rule that speaks for period p: past a rule's "through" period the next one ("then") takes over."""
        while isinstance(rule, dict) and rule.get("through"):
            cut = parse_pid(loose_pid(rule["through"]) or "")
            if cut is None or (p.fy, p.q or 4) <= (cut[1], cut[2] or 4):
                break
            rule = rule.get("then")
        return rule if isinstance(rule, dict) else None

    def fill_row(self, d: dict, case: str, row: Dict[str, object], rule: Optional[dict], statement: bool):
        """Fill the blanks of the Base (or the single) row of a driver in place."""
        blanks = [p for p in self.est if row.get(p.pid) is None]
        if not blanks:
            return
        consensus, source, who = self.street_for(d) if statement else ({}, "", "")
        rejected = source if (statement and not consensus and "not used" in source) else ""
        want = self.want_sign(d) if statement else 0
        done: Dict[str, List[str]] = {}
        for p in blanks:
            mine = self.head(rule, p)
            explicit = mine is not None and str(mine.get("from") or "").lower() not in ("", "consensus")
            after = mine.get("then") if (mine is not None and not explicit and isinstance(mine.get("then"), dict)) else None
            v, how, detail = self.rule_value(d, mine, p, row) if explicit else (None, "", "")
            if v is None:
                if statement:
                    v, how, detail = consensus.get(p.pid), "consensus", f"{who}, {source}"
                else:
                    v, how, detail = self.implied(d, p), "consensus", f"implied by {self.whose(d, p)} for the line it drives"
            if v is None and after is not None:
                v, how, detail = self.rule_value(d, after, p, row)
            if how == "rule" and want and _numeric(v) and v * want < 0:
                v, detail = -v, detail + ", turned to the sign the statements use"
            if v is None and statement and not p.annual_only:
                v, detail = self.from_history(d)
                how = "history"
                if rejected:
                    detail += f"; {rejected}"
            if v is None:
                continue
            row[p.pid] = v
            done.setdefault(f"{how}|{detail}", []).append(p.pid)
        for key, pids in done.items():
            how, detail = key.split("|", 1)
            self.note(d, case, how, detail, pids)
        carry = d.get("cased") or not statement          # an uncased statement driver's sheet row carries the year itself
        if carry:
            for p in [p for p in self.est if p.annual_only and row.get(p.pid) is None]:
                v = self.year_level(d, row, self.axis.prior_year(p))
                if v is not None:
                    row[p.pid] = v
                    self.note(d, case, "carried", "the prior year's level, carried forward", [p.pid])
        left = [p.pid for p in self.est if row.get(p.pid) is None and (carry or not p.annual_only)]
        if left:
            self.note(d, case, "blank", "nothing to fill these from; they read as zero until typed", left)

    def spread_cases(self, d: dict, rule: Optional[dict]):
        """Blank cells of the cases other than Base: Base plus the rule's spread, as a formula on Base."""
        cases_rule = (rule or {}).get("cases") or {}
        lower_better = str((rule or {}).get("better") or ("lower" if d.get("section") == "cost" and d.get("type") != "gm_pct" else "higher")).lower() == "lower"
        steps = CASE_STEPS[5 if len(self.cases) == 5 else 3]
        values = d["values"]
        base = values.get("Base") or {}
        ref = "{drv:" + d["id"] + ":Base}"
        for case in self.cases:
            if case == "Base":
                continue
            row = values.setdefault(case, {})
            blanks = [p.pid for p in self.est if row.get(p.pid) is None and base.get(p.pid) is not None]
            if not blanks:
                continue
            n = steps.get(case, 0) * (-1 if lower_better else 1)
            formula, words = "=" + ref, "the same as Base, since no spread was given"
            if cases_rule.get("offsets") and cases_rule["offsets"].get(case) is not None:
                off = float(cases_rule["offsets"][case])
                formula, words = f"={ref}{off:+.10g}", f"Base {off:+.4g}"
            elif cases_rule.get("scale") and cases_rule["scale"].get(case) is not None:
                k = float(cases_rule["scale"][case])
                formula, words = f"={ref}*{k:.10g}", f"Base x {k:.4g}"
            elif cases_rule.get("step") is not None:
                off = float(cases_rule["step"]) * n
                formula, words = f"={ref}{off:+.10g}", f"Base {off:+.4g}"
            for pid in blanks:
                row[pid] = formula
            self.note(d, case, "cases", words, blanks)

    def want_sign(self, d: dict) -> int:
        """The sign a fixed-sign statement driver carries in the statements: what its reported history
        shows, else the usual one (an outflow negative, an inflow positive); 0 for any other driver."""
        if d["id"] not in FIXED_SIGN:
            return 0
        return _sign(self.recent_values(d)) or CANON_SIGN.get(d["id"], 0)

    def align_sign(self, d: dict):
        """A statement driver typed with the opposite sign to the statements (capex as a positive number) is turned round."""
        want = self.want_sign(d)
        typed = [v for row in (d.get("values") or {}).values() if isinstance(row, dict) for v in row.values() if _numeric(v)]
        got = _sign(typed)
        if want and got and want != got:
            for row in d["values"].values():
                if isinstance(row, dict):
                    for pid, v in list(row.items()):
                        if _numeric(v):
                            row[pid] = -v
            self.note(d, "all", "sign", "typed figures turned to the sign the statements use (an outflow is negative)" if want < 0
                      else "typed figures turned to the sign the statements use", sorted({pid for row in d["values"].values() if isinstance(row, dict) for pid in row}))


def fill_blanks(drivers: List[dict], rules: Optional[dict], *, data: dict, dv, axis: PeriodAxis, cases: List[str],
                DATA: Dict[str, Dict[str, float]], tree: List[dict], cost: List[dict], history: Dict[str, Dict[str, float]],
                clean_id, align_signs: bool = False, only: Optional[set] = None) -> List[dict]:
    """Fill every blank driver cell in place; returns the log. `only` limits it to those driver ids."""
    f = Filler(data, dv, axis, cases, DATA, tree, cost, history, clean_id)
    rules = rules or {}
    for d in drivers:
        if d.get("single") or (only is not None and d["id"] not in only):
            continue
        rule = rules.get(d["id"]) or {}
        statement = d.get("section") in ("is", "bs", "cf")
        values = d.get("values")
        if not isinstance(values, dict):
            values = {}
        if d.get("cased"):
            d["values"] = values
            if align_signs and statement:
                f.align_sign(d)
            f.fill_row(d, "Base", values.setdefault("Base", {}), rule.get("base"), statement)
            f.spread_cases(d, rule)
        else:
            row = values.get("Active") if isinstance(values.get("Active"), dict) else ({} if any(k in values for k in cases) else values)
            d["values"] = {"Active": row}
            if align_signs and statement:
                f.align_sign(d)
            f.fill_row(d, "Active", row, rule.get("base"), statement)
    return f.log
