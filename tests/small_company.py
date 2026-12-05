"""A small made-up company, for tests that take a whole model from figures to a workbook with
neither Excel nor a browser. Every number here is invented.

    data = company()                       # what `parse` returns for its consensus printouts
    ans = answers(data)                    # what the inputs page sends when Done is pressed on an untouched page
    res = resolve(ans, data, decisions)    # the page's answers and the decisions, read
    spec, model_data = spec_of(ans, data, decisions)
    path = workbook(spec, model_data, folder)
"""
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from fmb import canon, inputs_page  # noqa: E402
from fmb import parse_data as P  # noqa: E402

QUARTERS = [f"{q}Q{y}" for y in (24, 25, 26, 27, 28) for q in (1, 2, 3, 4)]
YEARS = [2024, 2025, 2026, 2027, 2028]
LAST_REPORTED = "2Q26"


def _is_estimate(pid: str) -> bool:
    if pid.startswith("FY"):
        return int(pid[2:]) >= 2026
    return QUARTERS.index(pid) > QUARTERS.index(LAST_REPORTED)


def _year_of(pid: str) -> int:
    return 2000 + int(pid[2:])


def figures() -> dict:
    """{(section, label): {period: value}} for twenty quarters and five years, built from a few rules."""
    out = {}

    def put(section, label, by_quarter, year="sum"):
        vals = {q: round(v, 4) for q, v in zip(QUARTERS, by_quarter)}
        for y in YEARS:
            qs = [vals[q] for q in QUARTERS if _year_of(q) == y]
            vals[f"FY{y}"] = round(sum(qs) if year == "sum" else qs[-1] if year == "last" else sum(qs) / 4.0, 4)
        out[(section, label)] = vals
        return by_quarter

    n = len(QUARTERS)
    product = put("Segment Revenue", "Product", [400.0 * 1.02 ** i for i in range(n)])
    service = put("Segment Revenue", "Service", [100.0 * 1.03 ** i for i in range(n)])
    rev = [a + b for a, b in zip(product, service)]
    put("Highlights", "Revenue", rev)
    adj, gaap = "Income Statement (Adjusted)", "GAAP Results"
    put(adj, "Total Revenue", rev)
    put(adj, "Cost of Revenue", [0.40 * r for r in rev])
    put(adj, "Gross Profit", [0.60 * r for r in rev])
    put(adj, "Selling, General & Administrative", [0.20 * r for r in rev])
    put(adj, "Research & Development", [0.15 * r for r in rev])
    oi = put(adj, "Operating Income", [0.25 * r for r in rev])
    dep = [0.03 * r for r in rev]
    amort = [0.01 * r for r in rev]
    sbc = [0.03 * r for r in rev]
    put(adj, "EBITDA", [a + b for a, b in zip(oi, dep)])
    put(adj, "Other Non-Operating Income", [2.0] * n)
    pretax = put(adj, "Pre-Tax Income", [x + 2.0 for x in oi])
    put(adj, "Income Tax Expense", [0.20 * x for x in pretax])
    put(adj, "Tax Rate (%)", [20.0] * n, "avg")
    ni = put(adj, "Net Income", [0.80 * x for x in pretax])
    put(adj, "Basic Weighted Avg. Shares", [100.0] * n, "avg")
    put(adj, "Diluted Weighted Avg. Shares", [101.0] * n, "avg")
    eps = put(adj, "Diluted EPS", [x / 101.0 for x in ni])
    put("Highlights", "Adjusted Diluted EPS", eps)
    g_oi = [a - b - c for a, b, c in zip(oi, sbc, amort)]
    put(gaap, "Gross Profit", [0.59 * r for r in rev])
    put(gaap, "Selling, General & Administrative", [0.22 * r for r in rev])
    put(gaap, "Research & Development", [0.16 * r for r in rev])
    put(gaap, "Operating Income", g_oi)
    put(gaap, "Other Non-Operating Income", [2.0] * n)
    g_pre = put(gaap, "Pre-Tax Income", [x + 2.0 for x in g_oi])
    put(gaap, "Income Tax Expense", [0.20 * x for x in g_pre])
    put(gaap, "Tax Rate (%)", [20.0] * n, "avg")
    g_ni = put(gaap, "Net Income", [0.80 * x for x in g_pre])
    put(gaap, "Diluted EPS", [x / 101.0 for x in g_ni])
    put("Company Specific Adjustments", "Stock-Based Compensation", sbc)
    put("Company Specific Adjustments", "Amortization of Intangibles", amort)
    # balance sheet (year = the last quarter)
    cash = []
    level = 500.0
    for x in g_ni:
        level += 0.5 * x
        cash.append(level)
    bs = "Assets"
    put(bs, "Cash & Cash Equivalents", cash, "last")
    put(bs, "Accounts Receivable", [0.55 * r for r in rev], "last")
    put(bs, "Inventories", [0.45 * r for r in rev], "last")
    put(bs, "Property. Plant & Equipment", [900.0 + 5.0 * i for i in range(n)], "last")
    put(bs, "Goodwill", [1200.0] * n, "last")
    put(bs, "Intangible Assets", [300.0 - 5.0 * i for i in range(n)], "last")
    assets = [cash[i] + 1.0 * rev[i] + 900.0 + 5.0 * i + 1200.0 + 300.0 - 5.0 * i for i in range(n)]
    put(bs, "Total Assets", assets, "last")
    le = "Liabilities & Equity"
    put(le, "Accounts Payable", [0.20 * r for r in rev], "last")
    put(le, "Accrued Liabilities", [0.30 * r for r in rev], "last")
    put(le, "Long-Term Debt", [800.0] * n, "last")
    liab = [0.50 * r + 800.0 for r in rev]
    put(le, "Total Liabilities", liab, "last")
    put(le, "Additional Paid-In Capital", [1500.0 + 10.0 * i for i in range(n)], "last")
    put(le, "Retained Earnings", [a - b - 1500.0 - 10.0 * i for i, (a, b) in enumerate(zip(assets, liab))], "last")
    put(le, "Total Shareholders' Equity", [a - b for a, b in zip(assets, liab)], "last")
    put(le, "Total Liabilities & Shareholders' Equity", assets, "last")
    # cash flow
    op = "Cash from Operating Activities"
    put(op, "Net Income", g_ni)
    put(op, "Depreciation & Amortization", [a + b for a, b in zip(dep, amort)])
    put(op, "Depreciation Expense", dep)
    put(op, "Amortization of Intangible Assets", amort)
    cfo = put("Changes in Working Capital", "Cash Flow from Operations", [a + b + c + d for a, b, c, d in zip(g_ni, dep, amort, sbc)])
    put("Cash from Investing Activities", "Capital Expenditures", [-0.04 * r for r in rev])
    put("Cash from Investing Activities", "Cash Flow from Investing", [-0.04 * r for r in rev])
    put("Cash from Financing Activities", "Share Repurchase", [-20.0] * n)
    put("Cash from Financing Activities", "Cash Flow from Financing", [-20.0] * n)
    put("Special Company Reference Items", "Free Cash Flow", [a - 0.04 * r for a, r in zip(cfo, rev)])
    return out


def parsed(name: str, lines: dict, source: str = "bloomberg_md", only=None, ticker: str = "TEST US Equity", extra=None) -> dict:
    """One parsed file. lines: {(section, label): {period: value}}; only: a test of the period ids to keep."""
    keep = only or (lambda pid: True)
    periods = {}
    out = []
    for (section, label), values in lines.items():
        vals = {pid: v for pid, v in values.items() if keep(pid)}
        for pid in vals:
            periods.setdefault(pid, {"end": None, "estimate": _is_estimate(pid)})
        out.append({"label": label, "section": section, "source": source, "file": name, "sheet": None, "values": vals,
                    "pct": label.endswith("(%)") or label.startswith("As % of"), "suspect": False, "suspect_pids": [],
                    "est": {pid: _is_estimate(pid) for pid in vals}})
    d = {"source": source, "_file": name, "periods": periods, "lines": out, "ticker": ticker, "currency": "USD", "fy_end_month": 12}
    d.update(extra or {})
    return d


def company(change=None, files=None) -> dict:
    """The merged data of the company's two consensus printouts (quarters in one, years in the other).
    change(lines) may alter the figures first; files: further parsed files to merge in."""
    lines = figures()
    if change:
        change(lines)
    quarterly = parsed("TEST_Consensus_Quarterlies.md", lines, only=lambda pid: "Q" in pid)
    annual = parsed("TEST_Consensus_Annuals.md", lines, only=lambda pid: pid.startswith("FY"))
    return P.merge([quarterly, annual] + list(files or []))


# ---- the page's answers, as its Done button sends them (a mirror of the page's own code, for an untouched page)
def _guess_unit(name: str, how: str) -> str:
    t = f"{name} {how}".lower()
    if re.search(r"\bbps\b|basis point", t):
        return "bps"
    if re.search(r"%|growth|y/y|yoy|q/q|qoq|margin|\brate\b|percent|pct|share of|\bmix\b|penetration|churn", t):
        return "%"
    if re.search(r"multiple|\bturns\b", t):
        return "x"
    if re.search(r"\$|price|arpu|asp|revenue|refund|dollar|cost per|absolute", t):
        return "amount"
    return "number"


def page_periods(setup: dict) -> list:
    a, b = inputs_page.page_pid(setup.get("lastReported")), inputs_page.page_pid(setup.get("through"))
    out = []
    if a and b:
        q, y = int(a[0]), 2000 + int(a[2:])
        qb, yb = int(b[0]), 2000 + int(b[2:])
        while True:
            q += 1
            if q > 4:
                q, y = 1, y + 1
            if (y, q) > (yb, qb):
                break
            out.append(f"{q}Q{str(y)[2:]}E")
    out += [f"FY{yy[2:]}E" for yy in re.findall(r"\d{4}", str(setup.get("annualYears") or ""))]
    return out


def answers_of(state: dict) -> dict:
    """The answers the page sends for a state."""
    setup = state["setup"]
    periods = page_periods(setup)
    cases = ["Bear", "Base", "Bull"] if str(setup.get("cases")) == "3" else ["Disaster", "Bear", "Base", "Bull", "Blowout"]

    def pick(vals, rows):
        out = {}
        for r in rows:
            for p in periods:
                if vals.get(f"{r}|{p}") is not None:
                    out.setdefault(r, {})[p] = str(vals[f"{r}|{p}"])
        return out

    drivers = []
    for d in state["drivers"]:
        drivers.append({"id": d["id"], "ref": d.get("ref"),
                        "proposed": {"name": d.get("name0") or "", "how": d.get("how0") or ""} if (d.get("name0") is not None or d.get("how0") is not None) else None,
                        "name": d["name"].strip(), "section": "Revenue" if d["sec"] == "rev" else "Cost", "how_it_shows_up": d["how"].strip(),
                        "unit": _guess_unit(d["name"], d["how"]), "casing": "active" if d["cased"] else "inactive",
                        "values": pick(d["vals"], cases if d["cased"] else ["Active"]), "instruction": d["instr"].strip(), "comments": []})
    stmt = []
    for did, label, _section, fmt, _fy, _tgt in canon.DEFAULT_DRIVERS:
        s = state["stmt"][did]
        stmt.append({"id": did, "label": label, "unit": "%" if fmt == "pct_s" else "amount", "casing": "active" if s["cased"] else "inactive",
                     "values": pick(s["vals"], cases if s["cased"] else ["Active"]), "blanks_pull_from": (s.get("src") or "").strip() or "Bloomberg consensus"})
    return {"page_version": 1, "setup": setup, "periods": periods, "cases": cases, "drivers": drivers, "statement_drivers": stmt,
            "statement_comments": [],
            "multiples": {"values": dict(state["mult"]["vals"]), "instruction": state["mult"]["instr"].strip(), "comments": []},
            "dcf": {"values": dict(state["dcf"]["vals"]), "instruction": state["dcf"]["instr"].strip(), "comments": []},
            "side_builds": [{"tab": b["tab"].strip(), "what": b["what"].strip()} for b in state["side"] if b["tab"].strip() or b["what"].strip()],
            "variance_tab": {"standard_rows": ["Revenue", "Revenue % yoy", "Gross Profit", "Gross Margin", "Gross Profit % yoy", "EBITDA", "EBITDA Margin",
                                               "EBITDA % yoy", "EBIT", "EBIT Margin", "EBIT % yoy", "EPS", "EPS % yoy"],
                             "extra_rows": [{"name": v["name"].strip(), "what": v["what"].strip()} for v in state["vrows"] if v["name"].strip() or v["what"].strip()]},
            "buyside_screenshot": state["other"].get("shot") or "none", "anything_else": state["other"].get("build") or ""}


def state(data: dict, **setup) -> dict:
    """The page's starting state for the data, with setup boxes changed as given (cases="3", fallbackPrice="50")."""
    st = inputs_page.initial_state(data, today="2026-12-01")
    st["setup"].update({"company": "Test Company Inc", "author": "A. Analyst", "fallbackPrice": "50"})
    st["setup"].update({k: str(v) for k, v in setup.items()})
    return st


def answers(data: dict, **setup) -> dict:
    return answers_of(state(data, **setup))


def resolve(ans: dict, data: dict, decisions=None) -> dict:
    return inputs_page.resolve(ans, data, decisions or {}, today="2026-12-01")


def items(res: dict, status=None) -> dict:
    """The open items of a resolve result by id (all of them, or those of one status: open, auto, settled)."""
    return {i["id"]: i for i in res["open_items"] if status is None or i.get("status") == status}


def blocking(res: dict) -> list:
    return [i["id"] for i in res["open_items"] if i.get("status") == "open" and i.get("blocking")]


def spec_of(ans: dict, data: dict, decisions=None):
    """(spec, model data) for the answers and the decisions; a blocking open item stops it, as it stops a build."""
    from fmb.spec_builder import build_spec
    res = resolve(ans, data, decisions)
    assert not blocking(res), [(i["id"], i.get("text"), i.get("about")) for i in res["open_items"] if i.get("status") == "open" and i.get("blocking")]
    return build_spec(res["inputs"], data)


def workbook(spec: dict, model_data: dict, folder) -> Path:
    """The model built into the folder (formulas as written; nothing is calculated without Excel)."""
    from fmb.build_model import build
    out = Path(folder) / "TEST_model.xlsx"
    build(spec, model_data, str(out))
    return out
