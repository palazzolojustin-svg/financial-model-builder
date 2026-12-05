"""Street (consensus) series: which line of the data stands for a metric, and its values.

Used for the Street columns of the Variance tab and for filling the estimates of a
driver the analyst left blank. A metric usually appears several times in a consensus
printout (GAAP and adjusted, a highlights block and a statement block), so the pick
is made against the model: the candidate whose reported periods sit closest to the
model's own history is on the same basis as the model line it will be compared with.
"""
from __future__ import annotations

from typing import Dict, List, Optional

from .parse_data import _norm, series, source_rank
from .periods import PeriodAxis

# labels a consensus source may use for each headline metric, most specific first
METRIC_LABELS: Dict[str, List[str]] = {
    "rev": ["Revenue", "Total Revenue", "Total Revenues", "Revenues", "Net Sales", "Net Revenue", "Net Revenues", "Sales"],
    "gp": ["Gross Profit", "Adjusted Gross Profit", "Adj. Gross Profit", "Non-GAAP Gross Profit"],
    "ebitda": ["Adjusted EBITDA", "Adj. EBITDA", "EBITDA"],
    "ebit": ["Adjusted Operating Income", "Adj. Operating Income", "Non-GAAP Operating Income", "Operating Income", "Operating Income (Loss)",
             "Operating Profit", "EBIT", "Adjusted EBIT"],
    "eps": ["Adjusted Diluted EPS", "Adj. Diluted EPS", "Non-GAAP Diluted EPS", "Non-GAAP EPS", "Adjusted EPS", "Diluted EPS",
            "Diluted EPS Excl. Extra Items", "EPS"],
    "ni": ["Adjusted Net Income", "Adj. Net Income", "Non-GAAP Net Income", "Net Income"],
    "fcf": ["Free Cash Flow"],
}

# consensus labels for the standard statement drivers (ids as in canon.DEFAULT_DRIVERS)
DRIVER_LABELS: Dict[str, List[str]] = {
    "interest_income": ["Interest Income", "Interest & Investment Income", "Interest and Investment Income"],
    "interest_expense": ["Interest Expense"],
    "other_nonop": ["Other Non-Operating Income (Expense)", "Other Income (Expense)", "Other Non-Operating Income"],
    "tax_rate": ["Tax Rate (%)", "Effective Tax Rate (%)", "Effective Tax Rate", "Tax Rate"],
    "adj_tax_rate": ["Adjusted Tax Rate (%)", "Tax Rate (%)", "Effective Tax Rate (%)", "Effective Tax Rate", "Tax Rate"],
    "dep": ["Depreciation Expense", "Depreciation"],
    "amort": ["Amortization of Intangible Assets", "Amortization of Intangibles", "Amort. of Goodwill and Intangibles"],
    "da": ["Depreciation & Amortization", "Depreciation & Amort., Total", "Depreciation & Amort.", "D&A"],
    "sbc": ["Stock-Based Compensation", "Stock Based Compensation", "Share-Based Compensation"],
    "shares_basic": ["Basic Weighted Avg Shares", "Basic Weighted Average Shares", "Weighted Average Basic Shares", "Basic Shares Outstanding"],
    "shares_dil": ["Diluted Weighted Avg Shares", "Diluted Weighted Average Shares", "Weighted Average Diluted Shares", "Diluted Shares Outstanding"],
    "capex": ["Capital Expenditures", "Capital Expenditure", "Capex", "Purchase of Property, Plant & Equipment"],
    "dividends": ["Dividends Paid", "Common Dividends Paid"],
    "buybacks": ["Share Repurchases", "Repurchase of Common Stock", "Decrease in Capital Stocks"],
}


MAIN_SECTIONS = ("highlights", "income statement", "gaap results", "company specific adjustments", "cash from", "cash flow")


def is_estimate(data: dict, line: dict, pid: str) -> bool:
    ests = line.get("est") or {}
    return bool(ests.get(pid, (data.get("periods") or {}).get(pid, {}).get("estimate", False)))


def candidates(data: dict, labels: List[str]) -> List[dict]:
    """Every (label, section) in the data that carries one of the labels, Bloomberg first.
    Each: {"label", "section", "source", "values", "est" (pids that are estimates), "pct"}."""
    order = {_norm(l): i for i, l in enumerate(labels)}
    seen, out = set(), []
    for line in sorted(data.get("lines", []), key=lambda l: source_rank(l.get("source"), l.get("file"))):
        key = _norm(line.get("label") or "")
        if key not in order or not line.get("values"):
            continue
        sec = line.get("section") or ""
        if (key, _norm(sec)) in seen:
            continue
        seen.add((key, _norm(sec)))
        vals = series(data, line["label"], sec) if sec else dict(line["values"])
        est = {pid for pid in vals if is_estimate(data, line, pid)}
        out.append({"label": line["label"], "section": sec, "source": line.get("source") or "", "file": line.get("file") or "",
                    "values": vals, "est": est, "pct": bool(line.get("pct")), "_order": order[key],
                    "_rank": source_rank(line.get("source"), line.get("file"))})
    return out


def gap(cand: dict, actuals: Dict[str, float], pids: List[str]) -> Optional[float]:
    """Mean absolute relative difference between a candidate's reported values and the model's
    own history over `pids`; None when they share no period."""
    diffs = []
    for pid in pids:
        a, c = actuals.get(pid), cand["values"].get(pid)
        if a is None or c is None or pid in cand["est"]:
            continue
        diffs.append(abs(c - a) / max(abs(a), 1e-9))
    return sum(diffs) / len(diffs) if diffs else None


def pick(data: dict, labels: List[str], axis: PeriodAxis, actuals: Optional[Dict[str, float]] = None,
         want: Optional[dict] = None, need_estimates: bool = True) -> Optional[dict]:
    """The consensus series for a metric, or None.

    want = {"label", "section"} forces a line (the analyst or the build named it). Otherwise:
    candidates with at least one estimate in the model's projection periods; the one closest to
    the model's history over the latest four reported quarters when that history is known; ties
    and unknown history fall back to the label order given, then Bloomberg before other sources.
    The result carries "gap" (None when it could not be measured) and "others" (label, section, gap)."""
    est_pids = {p.pid for p in axis.periods if p.estimate}
    recent = [p.pid for p in axis.actual_quarters()[-4:]]
    cands = candidates(data, labels)
    if want and want.get("label"):
        forced = [c for c in candidates(data, [want["label"]]) if not want.get("section") or _norm(c["section"]) == _norm(want["section"])]
        if forced:
            best = forced[0]
            best["gap"] = gap(best, actuals or {}, recent) if actuals else None
            best["others"] = []
            return best
        return None              # a line named for the row is that line or nothing: no other series is put in its place
    if need_estimates:
        cands = [c for c in cands if any(pid in est_pids for pid in c["values"])]
    if not cands:
        return None
    # the order of the sources comes before everything else: a Bloomberg consensus line where there is one,
    # another file in the folder only for a measure Bloomberg does not carry, a CapIQ export last
    top = min(c["_rank"] for c in cands)
    cands = [c for c in cands if c["_rank"] == top]
    for c in cands:
        c["gap"] = gap(c, actuals or {}, recent) if actuals else None
    # ties go to the source (Bloomberg first), then to a statement or highlights block over a
    # regional or segment block that happens to repeat the label, then to the label order given
    tie = lambda c: (c["_rank"], 0 if _norm(c["section"]).startswith(MAIN_SECTIONS) else 1, c["_order"])
    measured = [c for c in cands if c["gap"] is not None]
    if measured:
        best_gap = min(c["gap"] for c in measured)          # closest basis; within a hair of each other the tie rule decides
        best = sorted([c for c in measured if c["gap"] <= best_gap + 0.002], key=tie)[0]
    else:
        best = sorted(cands, key=tie)[0]
    best["others"] = [{"label": c["label"], "section": c["section"], "gap": c["gap"]} for c in cands if c is not best]
    return best


def street_values(cand: dict, axis: PeriodAxis, kind: str = "amount", notes: Optional[List[str]] = None, year: str = "sum") -> Dict[str, float]:
    """Consensus figure for every projection period of the axis. `year` is how the model line puts a
    fiscal year together from its quarters. For a line that sums them ("sum", a flow) the year is the
    consensus full-year figure; when the source has none, or its figure is more than 2% away from its
    own four quarters (thinly covered lines do that), the year is the sum of the quarters, so the column
    ties to the quarters beside it; `notes` collects those cases. For a balance ("last") or an average
    ("avg") a year the source lacks is the last quarter or the quarters' average, never their sum. Any
    other line (a rate, a formula of other lines) shows the year only where the source gives it."""
    vals = cand["values"]
    out: Dict[str, float] = {}
    for p in axis.periods:
        if not p.estimate:
            continue
        v = vals.get(p.pid)
        if p.kind == "FY" and not p.annual_only and kind != "pct":
            qs = [vals.get(q.pid) for q in axis.quarters_of(p.fy)]
            if len(qs) == 4 and all(x is not None for x in qs):
                if year == "sum":
                    total = sum(qs)
                    if v is None:
                        v = total
                    elif abs(v - total) > 0.02 * max(abs(total), 1e-9):
                        if notes is not None:
                            notes.append(f"{p.label}: the consensus full-year figure ({v:,.2f}) does not tie to its quarters ({total:,.2f}); the quarters' total is shown")
                        v = total
                elif v is None and year == "last":
                    v = qs[-1]
                elif v is None and year == "avg":
                    v = sum(qs) / 4.0
        if v is not None:
            out[p.pid] = v
    return out


def reported_values(cand: dict, axis: PeriodAxis) -> Dict[str, float]:
    """The candidate's reported (non-estimate) values on the axis, for the basis check."""
    return {p.pid: cand["values"][p.pid] for p in axis.periods if not p.estimate and p.pid in cand["values"] and p.pid not in cand["est"]}


def source_words(source: Optional[str], fname: Optional[str] = None) -> str:
    """Whose estimates a figure is, as the build notes say it: Bloomberg consensus, or the file by name."""
    rank = source_rank(source, fname)
    if rank == 0:
        return "Bloomberg consensus"
    if rank == 2:
        return "the CapIQ export" + (f" ({fname})" if fname else "")
    return f"the estimates in {fname}" if fname else "the estimates in another file in the folder"


def describe(cand: Optional[dict]) -> str:
    if not cand:
        return "no consensus line found"
    sec = f" ({cand['section']})" if cand.get("section") else ""
    return f"{cand['label']}{sec}"
