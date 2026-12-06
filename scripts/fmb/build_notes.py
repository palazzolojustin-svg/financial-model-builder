"""Build notes: a short PDF that says how a model was put together.

It goes next to the model, never inside it: how each driver on the inputs page was read, where
every estimate came from (typed, a rule, Bloomberg consensus, recent history), what was left
blank, which consensus line sits in each Street column, which file each figure came from, and
the points worth a second look.

    write_build_notes(spec, out=None, model=None, data=None, date=None) -> {"wrote", "pages", ...}

Everything is read from the spec the model was built from (its "page", "fill_log", "variance"
and "sources" parts); the model itself, when given, adds the basis check of the Street columns.
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Dict, List, Optional

from . import pdf_notes

DCF_LABELS = {"tax_rate": "tax rate", "rfr": "risk-free rate", "beta": "beta", "erp": "equity risk premium",
              "kd_after_tax": "after-tax cost of debt", "equity_weight": "equity weight"}
LIVE = {"bloomberg": "Bloomberg", "capiq": "CapIQ", "factset": "FactSet"}


def _long_date(d: dt.date) -> str:
    return f"{d.day} {d.strftime('%B %Y')}"


def _as_date(v) -> Optional[dt.date]:
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    try:
        return dt.date.fromisoformat(str(v)[:10])
    except ValueError:
        return None


def _fy(pid: Optional[str]) -> str:
    s = str(pid or "")
    return f"FY{s[-2:]}" if s.startswith("FY") and s[2:].isdigit() else s


def _num(v) -> str:
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return f"{v:,.2f}".rstrip("0").rstrip(".")
    return str(v)


class _Periods:
    """The projection periods in model order, to print a list of them as ranges."""

    def __init__(self, spec: dict):
        self.order: List[str] = []
        self.kind: Dict[str, str] = {}
        try:
            from .build_model import make_axis
            for p in make_axis(spec).periods:
                if p.estimate and (p.kind != "FY" or p.annual_only):
                    self.order.append(p.pid)
                    self.kind[p.pid] = p.kind
        except Exception:          # a spec without a horizon: the periods are listed as they come
            pass

    def ranges(self, pids: List[str]) -> str:
        known = [p for p in self.order if p in set(pids)]
        extra = [p for p in pids if p not in self.kind]
        runs: List[List[str]] = []
        for p in known:
            i = self.order.index(p)
            if runs and self.order[i - 1] == runs[-1][-1] and self.kind[p] == self.kind[runs[-1][-1]]:
                runs[-1].append(p)
            else:
                runs.append([p])
        parts = [r[0] if len(r) == 1 else f"{r[0]} to {r[-1]}" for r in runs]
        return ", ".join(parts + extra)


def _table(cols, rows) -> dict:
    return {"type": "table", "columns": [{"title": t, "width": w, "align": a} for t, w, a in cols], "rows": rows}


def _price_words(price: dict) -> str:
    src = str(price.get("source") or "").lower()
    val, when = price.get("value"), _as_date(price.get("date"))
    fallback = (f"{_num(val)}" + (f" as of {_long_date(when)}" if when else "")) if val not in (None, "") else ""
    if src in LIVE:
        code = price.get("ticker_code") or ""
        return f"live from {LIVE[src]}" + (f" ({code})" if code else "") + (f"; fallback {fallback}" if fallback else "; no fallback price typed")
    return fallback or "not typed"


def compose(spec: dict, model: Optional[str] = None, date: Optional[str] = None) -> dict:
    """The document (see pdf_notes) for a built spec."""
    co = spec.get("company") or {}
    hz = spec.get("horizon") or {}
    page = spec.get("page") or {}
    ts = spec.get("tearsheet") or {}
    dcf = spec.get("dcf") or {}
    cases: List[str] = list(spec.get("cases") or [])
    base = spec.get("active_case") or ("Base" if "Base" in cases else (cases[0] if cases else "Base"))
    log: List[dict] = list(spec.get("fill_log") or [])
    drivers: List[dict] = list(spec.get("drivers") or [])
    per = _Periods(spec)
    today = _as_date(date) or dt.date.today()
    ticker = str(co.get("ticker") or "Model").upper()
    name = str(co.get("name") or "")
    blocks: List[dict] = []
    add = blocks.append

    # ---- the model at a glance
    years = hz.get("annual_only_years") or []
    est = f"quarterly through {hz.get('last_quarterly_estimate')}" + (f", then annual for {', '.join(str(y) for y in years)}" if years else "")
    targets = []
    for b in ts.get("blocks") or []:
        when = _as_date(b.get("target_date"))
        targets.append(f"{b.get('label')}: {ts.get('multiple_short') or 'multiple'} on {_fy(b.get('metric_period'))} {ts.get('metric_label') or 'metric'}"
                       + (f", target date {_long_date(when)}" if when else ""))
    rows = []
    if model:
        rows.append(["Model file", Path(model).name])
    rows += [["Reported through", str(hz.get("last_actual_quarter") or "")], ["Estimates", est],
             ["Cases", ", ".join(cases) + f" (selected: {base})"],
             ["Price targets", "; ".join(targets) or "none set"],
             ["Share price", _price_words(ts.get("price") or {})],
             ["Units", f"{co.get('reporting_currency') or ''} {co.get('units') or ''}".strip()
              + (f"; shares trade in {co.get('trading_currency')}" if co.get("trading_currency") and co.get("trading_currency") != co.get("reporting_currency") else "")]]
    add({"type": "h1", "text": "The model"})
    add({"type": "kv", "rows": rows})

    # ---- how each driver was read
    listed = [r for r in page.get("drivers") or [] if r.get("source") != "statement driver"]
    if listed:
        add({"type": "h1", "text": "How each driver was read"})
        add({"type": "p", "text": "Each revenue and cost driver was built from its name and the words written beside it on the inputs page. "
                                  "The last column is what the model does with it."})
        rows = []
        for r in listed:
            if r.get("status") == "dropped":
                continue
            rows.append([str(r.get("name") or r.get("id") or ""), str(r.get("words") or ""), str(r.get("read_as") or ""),
                         f"{len(cases)} cases" if r.get("casing") == "cased" else "one line"])
        add(_table([("Driver", 0.2, "left"), ("Words on the page", 0.28, "left"), ("How it is built", 0.4, "left"), ("Casing", 0.12, "left")], rows))
        flags = []
        for r in listed:
            nm = str(r.get("name") or r.get("id") or "")
            if r.get("status") == "dropped":
                flags.append(f"{nm}: left out of the model ({r.get('read_as') or 'no reason given'}).")
            elif r.get("status") == "auto":
                flags.append(f"{nm}: read from the wording alone. Check that it does what was meant.")
            elif r.get("status") == "open":
                flags.append(f"{nm}: could not be read from the wording; built on the closest reading and needs a look before the numbers are used.")
            elif r.get("source") == "added in the decisions":
                flags.append(f"{nm}: added during the build; it was not on the inputs page.")
        if flags:
            add({"type": "bullets", "items": flags})

    # ---- where the estimates came from
    typed = {r.get("id"): int(r.get("typed_cells") or 0) for r in page.get("drivers") or []}
    words = {r.get("id"): str(r.get("instruction") or "").strip() for r in page.get("drivers") or []}
    by_driver: Dict[str, List[dict]] = {}
    for e in log:
        by_driver.setdefault(e["driver"], []).append(e)
    rows = []
    same_as_base: List[str] = []
    spreads: List[str] = []
    for d in drivers:
        did, label = d["id"], str(d.get("label") or d["id"])
        if typed.get(did):
            rows.append([label, "", f"{typed[did]} cells", "typed on the inputs page"])
        groups: Dict[tuple, List[str]] = {}          # one row per case and way of filling, whatever order the cells were logged in
        for e in by_driver.get(did, []):
            if e["how"] in ("rule", "consensus", "history", "carried"):
                groups.setdefault((e["case"], e["how"], e["detail"]), []).extend(e["periods"])
        for (case, how, detail), pids in groups.items():
            said = words.get(did) or ""
            if how == "rule" and said and said.lower() != detail.lower():
                detail += f' (the page said: "{said}")'
            rows.append([label, "" if case in ("Active", "all") else case, per.ranges(pids), detail])
        case_entries = [e for e in by_driver.get(did, []) if e["how"] == "cases"]
        if case_entries:
            details = {e["detail"] for e in case_entries}
            if len(details) == 1 and next(iter(details)).startswith("the same as"):
                same_as_base.append(label)
            else:
                merged: Dict[str, List[str]] = {}
                for e in case_entries:
                    merged.setdefault(e["detail"], []).append(e["case"])
                spreads += [f"{label}: {', '.join(cs)} are {detail}." for detail, cs in merged.items()]
    if rows or same_as_base or spreads:
        add({"type": "h1", "text": "Where the estimates came from"})
        add({"type": "p", "text": "A cell typed on the inputs page was used as typed. A blank cell was filled in this order: what the page said to do for "
                                  "that driver, then consensus (Bloomberg first, another file in the folder where Bloomberg has no line), then the company's "
                                  "own recent history. Filled cells are ordinary blue inputs "
                                  "in the model and can be typed over."
                                  + (" A statement driver with no figure for an annual-only year carries the prior year forward." if years else "")})
        if rows:
            add(_table([("Driver", 0.24, "left"), ("Case", 0.09, "left"), ("Periods", 0.2, "left"), ("Filled from", 0.47, "left")], rows))
        if same_as_base:
            add({"type": "p", "text": f"No spread between the cases was given for: {', '.join(same_as_base)}. In these the other cases start equal to "
                                      f"{base} (each is a formula on the {base} row), so the cases only differ once their rows are typed."})
        if spreads:
            add({"type": "bullets", "items": spreads})
    turned = [e["label"] for e in log if e["how"] == "sign"]

    # ---- left blank
    left: List[str] = []
    for e in log:
        if e["how"] == "blank":
            case = "" if e["case"] in ("Active", "all") else f" ({e['case']})"
            left.append(f"{e['label']}{case}, {per.ranges(e['periods'])}: nothing to fill these from. They read as zero until typed on the Drivers tab.")
    mults = ts.get("multiples") or {}
    missing = [f"{c} {b.get('label')}" for c in cases for b in (ts.get("blocks") or [])[:2] if (mults.get(c) or {}).get(b.get("label")) is None]
    if missing:
        n_all = len(cases) * len((ts.get("blocks") or [])[:2])
        left.append(("No valuation multiples were typed" if len(missing) == n_all else "Multiples not typed: " + ", ".join(missing))
                    + ". Their yellow cells on the Tearsheet are empty, and the price targets mean nothing until they are filled.")
    if cases and not (ts.get("weights") or {}):
        left.append("Case weights: none typed. The blended price targets need them.")
    d_missing = [lab for k, lab in DCF_LABELS.items() if dcf.get(k) is None]
    d_missing += [f"exit multiple ({c})" for c in cases if (dcf.get("exit_multiples") or {}).get(c) is None]
    if d_missing:
        left.append("DCF inputs not typed: " + ", ".join(d_missing) + ".")
    price = ts.get("price") or {}
    if price.get("value") in (None, ""):
        if str(price.get("source") or "hardcode").lower() in ("bloomberg", "capiq", "factset"):
            left.append("Share price: no fallback typed (Tearsheet F39). Where the live price is not loaded, every cell that divides by the "
                        "price shows an error until one is typed.")
        else:
            left.append("Share price: none typed (Tearsheet D39). Every cell that divides by the price shows an error until one is typed.")
    left += empty_side_inputs(spec)
    add({"type": "h1", "text": "Left for you to fill"})
    if left:
        add({"type": "bullets", "items": left})
    else:
        add({"type": "p", "text": "Nothing. Every input cell has a figure."})

    # ---- Street columns
    var = spec.get("variance") or {}
    vrows = [g for g in var.get("rows") or []]
    if vrows:
        add({"type": "h1", "text": "Street columns on the Variance tab"})
        add({"type": "p", "text": "Each row's Street column is the consensus line below. Where consensus carries a measure more than once, the line "
                                  "whose reported history sits closest to the model's own line was taken; the last column is that distance. "
                                  "A line named for its row was taken as named, without that comparison."})
        rows = []
        for g in vrows:
            src = g.get("street_from") or {}
            if src:
                gap = src.get("gap")
                named = str(g.get("key") or "").startswith("x")          # an extra row: its consensus line was named, not looked for
                rows.append([str(g.get("label") or ""), str(src.get("label") or ""), str(src.get("section") or ""),
                             f"{gap:.1%}" if gap is not None else "taken as named" if named else "no history to compare"])
            elif g.get("street"):
                rows.append([str(g.get("label") or ""), "figures given for this row", "", ""])
            else:
                rows.append([str(g.get("label") or ""), "none found: the column is empty", "", ""])
        add(_table([("Row", 0.2, "left"), ("Consensus line", 0.34, "left"), ("Section", 0.3, "left"), ("Gap to history", 0.16, "right")], rows))
        # the warnings in the words written for these notes, where the spec carries them
        warn = [str(w) for w in (var["for_notes"] if isinstance(var.get("for_notes"), list) else var.get("warnings") or [])]
        basis: List[str] = []
        if model:
            try:
                from .verify import variance_checks
                basis = list(variance_checks(str(model), spec).get("basis") or [])
            except Exception:
                basis = []
        warned = {w.split(":")[0].split(",")[0].strip().lower() for w in warn if "different basis" in w}
        warn += [b for b in basis if b.split(":")[0].strip().lower() not in warned]
        if warn:
            add({"type": "bullets", "items": [w if w.endswith(".") else w + "." for w in warn]})

    # ---- sources
    src = spec.get("sources") or {}
    if src.get("files"):
        add({"type": "h1", "text": "Sources"})
        add({"type": "p", "text": "Figures come from Bloomberg consensus first, then from any other file in the folder, and from a CapIQ export only "
                                  "where neither has the number."})
        add(_table([("File", 0.55, "left"), ("Kind", 0.3, "left"), ("Lines read", 0.15, "right")],
                   [[str(f.get("file") or ""), str(f.get("kind") or ""), str(f.get("lines") or 0)] for f in src["files"]]))
        fb = src.get("fallbacks") or []
        if fb:
            add({"type": "p", "text": "Lines that took a figure from anything other than Bloomberg consensus:"})
            add(_table([("Line", 0.3, "left"), ("Section", 0.22, "left"), ("Taken from", 0.28, "left"), ("Periods", 0.2, "left")],
                       [[str(x.get("label") or ""), str(x.get("section") or ""), f"{x.get('kind')}: {x.get('file')}".strip(": "),
                         _span(x.get("periods") or [])] for x in fb]))
        else:
            add({"type": "p", "text": "Every figure in the model came from the Bloomberg consensus files."})

    # ---- points to check
    points: List[str] = []
    for it in page.get("items") or []:
        kind, status = it.get("kind"), it.get("status")
        text, about = str(it.get("text") or "").strip(), str(it.get("about") or "").strip()
        if status == "settled":
            points.append(f"{text or about}: {it.get('settled')}".rstrip(". ") + ".")
        elif kind in ("driver", "multiples", "dcf", "price") or (kind == "data" and spec.get("stale")):
            continue                       # shown in the sections above, or said by the build itself below
        elif status == "open":
            points.append(f"Not settled before the build: {(text + ': ') if text and text not in about else ''}{about}.")
        elif about:
            points.append(f"{(text + ': ') if text and text not in about else ''}{about}.")
    if model and case_blocks(str(model)) == "live":
        points.append("The case blocks on the Tearsheet still read the selected case, so every case shows the same figure and only the selected "
                      "case's price target is right. Each case's own figure had not been typed in when these notes were written.")
    points += [str(n) if str(n).endswith(".") else str(n) + "." for n in spec.get("points") or []]
    if turned:
        points.append("Typed figures for " + ", ".join(turned) + " were turned to the sign the statements use (an outflow is negative).")
    points += [str(n) if str(n).endswith(".") else str(n) + "." for n in page.get("notes") or []]
    n_notes = sum(len(c) for d in drivers for c in (d.get("notes") or {}).values() if isinstance(c, dict))
    n_notes += sum(1 for d in drivers if d.get("label_note"))
    n_notes += sum(len(c) for c in (ts.get("multiple_notes") or {}).values() if isinstance(c, dict))
    n_notes += sum(len(c) if isinstance(c, dict) else 1 for c in (dcf.get("notes") or {}).values() if c)
    n_notes += sum(1 for s in spec.get("side_builds") or [] for c in (s.get("cells") or []) if isinstance(c, dict) and c.get("note"))
    if n_notes:
        points.append(f"{n_notes} comment{'s' if n_notes != 1 else ''} from the inputs sit{'' if n_notes != 1 else 's'} on cells in the model, under your name.")
    for c in page.get("loose_comments") or []:
        points.append(f'A comment with no cell to sit on ({c.get("on")}), kept here: "{c.get("text")}"')
    other = str(page.get("anything_else") or "").strip()
    if other and "anything_else" not in (page.get("settled") or {}):
        points.append(f'Under Anything Else the page said: "{other}"')
    if points:
        add({"type": "h1", "text": "Points to check"})
        add({"type": "bullets", "items": points})

    return {"title": f"{ticker} Model Build Notes", "subtitle": (f"{name} | " if name and name.upper() != ticker else "") + _long_date(today),
            "author": str(co.get("author") or ""), "blocks": blocks}


def _span(pids: List[str]) -> str:
    """Periods as given, shortened to first-to-last when there are many."""
    return ", ".join(pids) if len(pids) <= 3 else f"{pids[0]} to {pids[-1]} ({len(pids)})"


def empty_side_inputs(spec: dict) -> List[str]:
    """Rows of the side builds' period tables that are typed in (they have no formula) and hold no figure
    for some projection periods: one sentence for each, for the list of what is left to fill."""
    try:
        from .build_model import make_axis
        from .sheets import side_builds as SB
        axis = make_axis(spec)
    except Exception:
        return []
    out: List[str] = []
    for sb in spec.get("side_builds") or []:
        for t in (sb.get("period_tables") or []) if isinstance(sb, dict) else []:
            try:
                sub, _, _, rows = SB.table_layout(axis, t)
                plan = SB.cell_plan(axis, t, sub, rows)
            except Exception:
                continue
            for key, ln in (t.get("lines") or {}).items():
                if not isinstance(ln, dict) or ln.get("dsl"):
                    continue
                empty = [p.pid for p in sub.periods if p.estimate and (p.kind == "Q" or p.annual_only) and plan.get((key, p.pid)) is None]
                if empty:
                    out.append(f"{sb.get('name')}: {ln.get('label') or key} has no figure for {_span(empty)}. The rows of the tab that "
                               "read it stay empty or zero until it is typed.")
    return out


def case_blocks(model: str) -> str:
    """"typed" when each case's block on the Tearsheet holds that case's own figure, "live" when the blocks
    still read the selected case, "" when the model has no case blocks (or cannot be read)."""
    try:
        from .verify import case_metric_checks
        found = case_metric_checks(model)
    except Exception:
        return ""
    return "" if not found else ("typed" if found.get("typed") else "live")


def write_build_notes(spec: dict, out: Optional[str] = None, model: Optional[str] = None, data: Optional[dict] = None,
                      date: Optional[str] = None) -> dict:
    """Write the build notes PDF. Default name <TICKER>_build_notes_<date>.pdf, beside the model
    when one is given, else in the working folder. `data` is accepted for older callers and not needed."""
    today = _as_date(date) or dt.date.today()
    ticker = str((spec.get("company") or {}).get("ticker") or "MODEL").upper()
    if out:
        path = Path(out)
    else:
        folder = Path(model).resolve().parent if model else Path.cwd()
        path = folder / f"{ticker}_build_notes_{today.isoformat()}.pdf"
    doc = compose(spec, model=model, date=today.isoformat())
    res = pdf_notes.write_pdf(str(path), doc)
    out = {"wrote": str(path), "pages": res.get("pages"), "sections": [b["text"] for b in doc["blocks"] if b.get("type") == "h1"]}
    state = case_blocks(str(model)) if model else ""
    if state == "live":
        out["case_blocks"] = ("the Tearsheet's case blocks still read the selected case, and the notes say so: run `cases` on the model, "
                              "then `notes` again")
    left = empty_side_inputs(spec)
    if left:
        out["side_build_rows_without_figures"] = left
    return out
