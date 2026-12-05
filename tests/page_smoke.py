"""Browser smoke test for the model-inputs page, served by page_server.serve().

Usage: python tests/page_smoke.py [width]      (default 1400; the page is meant for 1100, 1400 and 1700)
Needs Playwright with its bundled Chromium (set PW_CHANNEL to use an installed browser channel instead).
"""
import atexit
import json
import os
import sys
import tempfile
import threading
import time
import urllib.request
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

from playwright.sync_api import sync_playwright

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from fmb import page_server  # noqa: E402

width = int(sys.argv[1]) if len(sys.argv) > 1 else 1400
results, errors = [], []


def report():
    for name, ok, detail in results:
        print(("PASS " if ok else "FAIL ") + name + ("" if ok else "  -> " + detail))
    print("console errors:", errors or "none")
    print("width %d: passed %d of %d" % (width, sum(1 for r in results if r[1]), len(results)))


atexit.register(report)


def check(name, ok, detail=""):
    results.append((name, bool(ok), str(detail)))


def until(fn, seconds=4.0):
    end = time.time() + seconds
    while time.time() < end:
        try:
            v = fn()
            if v:
                return v
        except Exception:
            pass
        time.sleep(0.05)
    return None


PASTE = """(t) => { const dt = new DataTransfer(); dt.setData('text', t);
    document.activeElement.dispatchEvent(new ClipboardEvent('paste', {clipboardData: dt, bubbles: true, cancelable: true})); }"""


def cls(loc):
    return loc.get_attribute("class") or ""


# ---------------------------------------------------------------- the starting state

P11 = ['4Q26E', '1Q27E', '2Q27E', '3Q27E', '4Q27E', '1Q28E', '2Q28E', '3Q28E', '4Q28E', 'FY29E', 'FY30E']


def vals(rows):
    o = {}
    for r, series in rows.items():
        for i, v in enumerate(series):
            o["%s|%s" % (r, P11[i])] = str(v)
    return o


def five(base):
    def step(k):
        return ["%.1f" % (v + k) for v in base]
    return {"Disaster": step(-2), "Bear": step(-1), "Base": step(0), "Bull": step(1), "Blowout": step(2)}


def start_state():
    stmt = {}
    for gid in ["interest_income", "interest_expense", "other_nonop", "tax_rate", "dep", "amort", "da", "sbc", "adj_other",
                "adj_tax_rate", "shares_basic", "shares_dil", "recv_pct", "inv_pct", "prepaid_pct", "pay_pct", "accrued_pct",
                "defrev_pct", "capex", "debt_change", "buybacks", "dividends", "stock_issued", "rsu_tax"]:
        stmt[gid] = {"cased": False, "vals": {}, "src": "Bloomberg consensus"}
    for p in P11:
        stmt["tax_rate"]["vals"]["Active|" + p] = "20.5"
    return {
        "setup": {"ticker": "ILMN", "currency": "USD", "units": "mm", "lastReported": "3Q26", "through": "4Q28", "annualYears": "2029, 2030",
                  "cases": "5", "target1": "YE2027", "target2": "YE2028", "metric": "EV/EBITDA", "position": "Short",
                  "company": "Illumina", "exchange": "NASDAQ", "priceFeed": "ILMN US Equity", "priceSource": "Bloomberg", "fallbackPrice": "",
                  "historyStarts": "1Q25", "annualHistory": "2023, 2024", "fyEnd": "12", "author": "Analyst, A", "comments": "From this page",
                  "coverTab": "Cover"},
        "drivers": [
            {"id": "d1", "sec": "rev", "name": "Sequencing Instruments Growth y/y",
             "how": "I want this reflected as a yoy growth rate driver for Sequencing Instruments revenue", "cased": True,
             "vals": vals(five([-5.2, -7.0, -11.1, 1.8, -3.8, 3.9, 4.3, 3.3, 9.7, -1.9, 3.0])), "instr": "",
             "ref": "rev.seq_instruments", "name0": "Seq Instruments (proposed)", "how0": "proposed how"},
            {"id": "d2", "sec": "rev", "name": "Region B Consumables y/y",
             "how": "I want this reflected as a yoy growth rate driver for Region B consumables", "cased": False,
             "vals": vals({"Active": [-12.5, -14.1, -16.2, -21.2, -5.8, -4.2, -4.3, -0.5, -3.8, 22.9, -10.1]}), "instr": ""},
            {"id": "d3", "sec": "rev", "name": "Customer Rebates (Revenue Reduction)", "how": "Absolute $mm taken off total revenue",
             "cased": False, "vals": {}, "instr": "Zero in every forecast period"},
            {"id": "d4", "sec": "cost", "name": "Product Gross Margin %",
             "how": "Gross margin % on Product revenue, so product COGS is revenue x (1 - this)", "cased": True,
             "vals": vals({"Disaster": [67.9, 68.0, 68.7, 68.8, 67.7, 69.0, 69.5, 69.2, 68.1, 69.4, 68.9],
                           "Bear": [68.9, 69.0, 69.7, 69.8, 68.7, 70.0, 70.5, 70.2, 69.1, 70.4, 69.9],
                           "Base": [69.9, 70.0, 70.7, 70.8, 70.1, 71.0, 71.5, 71.2, 70.5, 71.5, 71.1],
                           "Bull": [70.9, 71.0, 71.7, 71.8, 70.7, 72.0, 72.5, 72.2, 71.1, 72.4, 71.9],
                           "Blowout": [71.9, 72.0, 72.7, 72.8, 71.7, 73.0, 73.5, 73.2, 72.1, 73.4, 72.9]}), "instr": ""},
            {"id": "d5", "sec": "cost", "name": "Service Gross Margin %", "how": "Gross margin % on Service revenue", "cased": True,
             "vals": {}, "instr": "Please anchor to consensus numbers for Base and all other cases are a sensitivity of 1pt step"},
        ],
        "stmt": stmt,
        "mult": {"vals": {"Blowout|wt": "10", "Bull|wt": "20", "Base|wt": "40", "Bear|wt": "20", "Disaster|wt": "10",
                          "Blowout|t1": "28", "Bull|t1": "24", "Base|t1": "18", "Bear|t1": "15", "Disaster|t1": "13",
                          "Blowout|t2": "26", "Bull|t2": "22", "Base|t2": "16", "Bear|t2": "13", "Disaster|t2": "11"}, "instr": ""},
        "dcf": {"vals": {"tax_rate|v": "20.5", "rfr|v": "4.93", "beta|v": "1.47", "erp|v": "4.42", "kd_after_tax|v": "4.45",
                         "equity_weight|v": "94", "diluted_shares|v": "153"},
                "instr": "Exit multiple is the YE2028 multiple less 2 turns in every case"},
        "side": [{"id": "s1", "tab": "Consumables Mix", "what": "Back-solve the mix by end market from history."}],
        "vrows": [{"id": "v1", "name": "Consumables Revenue", "what": "The consumables line on the Revenue Build, with % yoy"}],
        "other": {"build": "", "shot": ""},
        "notes": [{"id": "n1", "block": "drv:d1", "text": "Sample comment. It lands on this cell in Drivers & Casing.", "key": "drv:d1|Base|3Q27E",
                   "label": "Base, 3Q27E"},
                  {"id": "n2", "block": "drv:d5", "text": "Orphan note", "key": "drv:d5|Base|1Q31E", "label": "Base, 1Q31E"}],
        "seq": 10,
    }


class Live:
    """page_server.serve() in a thread. .url and .token are ready on return; finish() posts Done and returns serve()'s result."""

    def __init__(self, state, out_path, **kw):
        self.result, self.error, self.url = None, None, ""
        ready = threading.Event()

        def log(u):
            self.url = u
            ready.set()

        def run():
            try:
                self.result = page_server.serve(state, out_path, open_browser=False, log=log, **kw)
            except BaseException as exc:
                self.error = exc
                ready.set()

        self.thread = threading.Thread(target=run, daemon=True)
        self.thread.start()
        ready.wait(10)
        q = urlsplit(self.url)
        self.base = "http://127.0.0.1:%d" % q.port
        self.token = parse_qs(q.query)["k"][0]

    def finish(self):
        req = urllib.request.Request(self.base + "/done", data=json.dumps({"state": {}, "answers": {}}).encode(),
                                     headers={"X-FMB-Token": self.token, "Content-Type": "application/json"})
        urllib.request.urlopen(req, timeout=5).read()
        self.thread.join(10)
        return self.result


tmp = Path(tempfile.mkdtemp(prefix="fmb_smoke_"))
out_path = tmp / "ILMN_answers.json"
live = Live(start_state(), out_path, idle_timeout=600)
foreign = []

with sync_playwright() as p:
    ch = os.environ.get("PW_CHANNEL")
    browser = p.chromium.launch(headless=True, **({"channel": ch} if ch else {}))
    page = browser.new_page(viewport={"width": width, "height": 900})
    page.on("console", lambda m: errors.append(m.text) if m.type == "error" else None)
    page.on("pageerror", lambda e: errors.append(str(e)))
    page.on("request", lambda r: foreign.append(r.url) if not (r.url.startswith(live.base + "/") or r.url.startswith("data:")) else None)
    page.goto(live.url)
    page.wait_for_selector("h1")
    rev = lambda: page.locator("#rev ~ table.drv").first
    est = lambda name: page.locator(".est", has_text=name)

    # ---- as it loads
    check("loads with five driver grids", page.locator(".est").count() == 5, page.locator(".est").count())
    check("font resolves to Garamond", "Garamond" in page.evaluate("getComputedStyle(document.body).fontFamily"))
    check("eleven period columns", page.locator(".grid.head thead th:not(.gap):not(.plain)").count() == 11)
    v0 = page.locator(".est").first.locator("tbody tr").nth(2).locator("input.c").first.input_value()
    check("negative percent shows in parentheses", v0 == "(5.2%)", v0)
    check("24 statement drivers, each with a casing switch", page.locator(".stmt .chk").count() == 24, page.locator(".stmt .chk").count())
    vt_table = lambda: page.locator("#var ~ table.drv").first
    vr = lambda: vt_table().locator("tbody.xr tr:has(input)")
    check("Variance Tab section loads with the extra row", vr().count() == 1 and vr().first.locator("input").input_value() == "Consumables Revenue", vr().count())
    check("the five standard rows are listed as fixed rows", vt_table().locator("tr.fix").count() == 5 and "EBITDA Margin" in vt_table().inner_text() and vt_table().locator("tr.fix input").count() == 0, vt_table().inner_text())
    check("extra rows number on from the standard ones", vr().first.locator("td.n").inner_text().strip() == "6", vr().first.locator("td.n").inner_text())
    check("nav links to the Variance Tab", page.locator('nav a[href="#var"]').count() == 1)
    check("the old Variance Rows line is gone", page.locator("[data-other=variance]").count() == 0)
    check("title and heading come from the served ticker", page.title() == "ILMN Model Inputs" and page.locator("h1").inner_text() == "ILMN Model Inputs", page.title())
    check("the served comment is pinned on its cell", "has-note" in cls(page.locator("td[data-key='drv:d1|Base|3Q27E']")))
    check("Delta Rows line is gone", page.locator("[data-other=deltas]").count() == 0 and "Delta Rows" not in page.inner_text("body"))
    check("the sample-reload footer is gone", page.locator("footer").count() == 0 and "Reload Sample" not in page.inner_text("body"))
    check("the sample-number words are not on the page", "Sample" not in page.locator(".est").first.inner_text())

    # ---- a setup edit followed straight away by a click: the click must still land
    n0 = rev().locator("tbody tr").count()
    page.locator("[data-setup=ticker]").fill("ILMQ")
    page.click("button[data-act=add][data-sec=rev]")
    check("one click adds a driver straight after a setup edit", rev().locator("tbody tr").count() == n0 + 1, rev().locator("tbody tr").count())
    check("title follows the ticker", page.locator("h1").inner_text() == "ILMQ Model Inputs", page.locator("h1").inner_text())
    check("new row is focused", page.evaluate("document.activeElement.classList.contains('name')"))
    rev().locator("input.name").last.fill("Consumables Unit Growth")
    how = rev().locator("textarea.how").last
    how.fill("I want this reflected as a yoy growth rate driver for Consumables Unit Count")
    how.press("Tab")
    check("a sixth grid appears", page.locator(".est").count() == 6)
    new = est("Consumables Unit Growth")
    check("grid carries the driver name", new.count() == 1)
    check("cased grid has five case rows plus Active", new.locator("tbody tr").count() == 6)
    t = page.locator("[data-setup=ticker]")
    t.fill("ILMN")
    t.press("Tab")
    check("tabbing out of a setup box keeps the keyboard in setup", page.evaluate("document.activeElement.dataset.setup") == "currency",
          page.evaluate("document.activeElement.dataset.setup || document.activeElement.tagName"))
    check("title is back", page.locator("h1").inner_text() == "ILMN Model Inputs")

    # ---- the draft goes to the session
    def draft_has(text):
        st = page_server.load_page_state(out_path)
        return st and any(d.get("name") == text for d in st["drivers"])
    check("a draft file is written after typing", until(lambda: draft_has("Consumables Unit Growth")) is not None)
    check("the status line says the draft is saved", until(lambda: page.locator("#status").inner_text().startswith("Draft saved ")) is not None,
          page.locator("#status").inner_text())
    st = page_server.load_page_state(out_path) or {}
    d1s = [d for d in st.get("drivers", []) if d["id"] == "d1"]
    check("the draft keeps the fields the page never shows", d1s and d1s[0].get("ref") == "rev.seq_instruments" and d1s[0].get("name0") == "Seq Instruments (proposed)", d1s)
    check("the draft has no deltas key", "deltas" not in (st.get("other") or {}), st.get("other"))

    # ---- casing switch, and the one line carrying into Base and back
    rev().locator("tr").last.locator("button[data-val='0']").click()
    new = est("Consumables Unit Growth")
    check("inactive casing leaves one Active row", new.locator("tbody tr").count() == 1 and new.locator("tbody th").inner_text() == "Active")
    c0 = new.locator("input.c").first
    c0.click(); c0.fill("3.5"); c0.press("Tab")
    check("3.5 shows as 3.5%", c0.input_value() == "3.5%", c0.input_value())
    c1 = new.locator("input.c").nth(1)
    c1.fill("-2"); c1.press("Tab")
    check("-2 shows as (2.0%)", c1.input_value() == "(2.0%)", c1.input_value())
    rev().locator("tr").last.locator("button[data-val='1']").click()
    b0 = est("Consumables Unit Growth").locator("tbody tr").nth(2).locator("input.c").first
    check("the one line carries into Base", b0.input_value() == "3.5%", b0.input_value())
    b0.click(); b0.fill("4"); b0.press("Tab")
    rev().locator("tr").last.locator("button[data-val='0']").click()
    a0 = est("Consumables Unit Growth").locator("input.c").first
    check("an edit to Base carries back to the one line", a0.input_value() == "4.0%", a0.input_value())
    rev().locator("tr").last.locator("button[data-val='1']").click()
    b0 = est("Consumables Unit Growth").locator("tbody tr").nth(2).locator("input.c").first
    b0.click(); b0.fill(""); b0.press("Tab")
    rev().locator("tr").last.locator("button[data-val='0']").click()
    a0 = est("Consumables Unit Growth").locator("input.c").first
    check("a cell cleared in Base is empty on the one line, not left over", a0.input_value() == "", a0.input_value())
    a0.click(); a0.fill("4"); a0.press("Tab")

    # ---- paste a block copied from Excel
    sgm = est("Service Gross Margin %")
    sgm.locator("tbody tr").nth(2).locator("input.c").first.click()      # Base row
    page.evaluate(PASTE, "54.6\t56.4\t55.3\r\n55.6\t57.4\t56.3\r\n")
    base = [sgm.locator("tbody tr").nth(2).locator("input.c").nth(i).input_value() for i in range(3)]
    bull = [sgm.locator("tbody tr").nth(3).locator("input.c").nth(i).input_value() for i in range(3)]
    check("pasted block fills Base and Bull", base == ["54.6%", "56.4%", "55.3%"] and bull == ["55.6%", "57.4%", "56.3%"], base + bull)
    check("Active row mirrors Base", sgm.locator("td.ro").first.inner_text() == "54.6%", sgm.locator("td.ro").first.inner_text())
    pgm = est("Product Gross Margin %")
    pgm.locator("tbody tr").nth(0).locator("input.c").last.click()        # Disaster, last column
    page.evaluate(PASTE, "61\r\n62\r\n63\r\n64\r\n65\r\n66\r\n67\r\n")
    check("a tall paste fills its own five case rows", pgm.locator("tbody tr").nth(4).locator("input.c").last.input_value() == "65.0%",
          pgm.locator("tbody tr").nth(4).locator("input.c").last.input_value())
    nxt = sgm.locator("tbody tr").nth(0).locator("input.c").last.input_value()
    check("and stops at the end of its own grid", nxt == "", nxt)

    # ---- Generate Comment, type, drag onto a cell
    regional = est("Region B Consumables y/y")
    regional.locator("button[data-act=note]").click()
    ta = regional.locator(".note textarea")
    check("comment box appears", ta.count() == 1)
    ta.fill("Lapping the stocking order")
    tgt = regional.locator("td[data-key$='|Active|2Q27E']")
    regional.locator(".note-head").drag_to(tgt)
    check("cell gets the red corner", "has-note" in cls(tgt), cls(tgt))
    check("note says where it sits", "On Active, 2Q27E" in regional.locator(".note .pin").inner_text(), regional.locator(".note .pin").inner_text())
    box = regional.locator("textarea.instr")
    regional.locator(".note-head").drag_to(box)
    check("a comment dropped on a text box leaves the text alone", box.input_value() == "", box.input_value())
    check("and stays where it was pinned", "has-note" in cls(tgt))
    rebate = est("Customer Rebates")
    rebate.locator("button[data-act=note]").click()
    rebate.locator(".note textarea").fill("Rebate already paid in 3Q26")
    t2 = rebate.locator("td[data-key$='|Active|4Q26E']")
    rebate.locator(".note-head").drag_to(t2)
    check("comment places on an empty text-box grid", "has-note" in cls(t2))
    seq = page.locator(".est").first
    seq.locator("button[data-act=note]").click()
    seq.locator(".note textarea").last.fill("Worst case assumes no replacement cycle")
    # in a narrow window the note sits under its grid and the top row may be off screen; bring the row in first
    seq.locator("td[data-key$='|Disaster|1Q27E']").scroll_into_view_if_needed()
    seq.locator(".note-head").last.drag_to(seq.locator("td[data-key$='|Disaster|1Q27E']"))
    check("comment pins on a Disaster cell", "has-note" in cls(seq.locator("td[data-key$='|Disaster|1Q27E']")))
    seq.locator("button[data-act=note]").click()
    seq.locator(".note textarea").last.fill("What the model runs on")
    ro = seq.locator("td.ro[data-key$='|Active|2Q28E']")
    seq.locator(".note-head").last.drag_to(ro)
    check("the Active row of a cased driver takes a comment", "has-note" in cls(ro), cls(ro))

    # ---- cases to three and back; a quarter typed another way
    page.select_option("[data-setup=cases]", "3")
    check("three cases leave three rows plus Active", page.locator(".est").first.locator("tbody tr").count() == 4)
    page.select_option("[data-setup=cases]", "5")
    seq = page.locator(".est").first
    check("the Disaster comment is still pinned after cases go to three and back", "has-note" in cls(seq.locator("td[data-key$='|Disaster|1Q27E']")))
    lr = page.locator("[data-setup=lastReported]")
    lr.fill("Q3 2026"); lr.press("Tab")
    check("Q3 2026 reads as a quarter", page.locator(".grid.head thead th:not(.gap):not(.plain)").count() == 11)
    lr.fill("soon"); lr.press("Tab")
    check("a quarter that cannot be read says so", page.locator("#p-est .hint").count() == 1)
    lr.fill("3Q26"); lr.press("Tab")
    check("and the note goes once it is fixed", page.locator("#p-est .hint").count() == 0)

    # ---- statement driver casing switch
    row = page.locator(".stmt tr", has_text="Tax Rate").first
    before = page.locator(".stmt tr.sub").count()
    row.locator("button[data-val='1']").click()
    check("statement driver expands to case rows", page.locator(".stmt tr.sub").count() == before + 5, page.locator(".stmt tr.sub").count())
    check("statement source defaults to Bloomberg consensus", page.locator(".stmt td.src input").first.input_value() == "Bloomberg consensus")

    # ---- arrow keys
    a = page.locator(".est").first.locator("tbody tr").nth(0).locator("input.c").nth(2)
    a.click(); page.keyboard.press("ArrowDown")
    check("arrow down moves one row", page.evaluate("document.activeElement.dataset.row") == "Bear", page.evaluate("document.activeElement.dataset.row"))
    page.keyboard.press("ArrowRight")
    check("one press of the right arrow moves one column", page.evaluate("document.activeElement.dataset.p") == "3Q27E", page.evaluate("document.activeElement.dataset.p"))

    # ---- Variance Tab: add an extra row, fill it, and remove another with a two-step confirm
    page.click("button[data-act=addvrow]")
    check("Add Row puts the cursor in the new name box", page.evaluate("document.activeElement.dataset.f") == "name" and bool(page.evaluate("document.activeElement.dataset.vr")), page.evaluate("document.activeElement.outerHTML"))
    page.keyboard.type("Free Cash Flow")
    vr().nth(1).locator("textarea").fill("Operating cash flow less capex")
    page.click("button[data-act=addvrow]")
    check("three extra rows after two adds", vr().count() == 3, vr().count())
    vr().nth(2).locator("button[data-act=rmvrow]").click()
    check("Remove on an extra row asks first", vr().count() == 3 and "for good" in vr().nth(2).locator("button[data-act=rmvrow]").inner_text(), vr().nth(2).locator("button").inner_text())
    vr().nth(2).locator("button[data-act=rmvrow]").click()
    check("second click removes the extra row", vr().count() == 2, vr().count())
    check("the draft file follows the extra rows", until(lambda: len((page_server.load_page_state(out_path) or {}).get("vrows", [])) == 2) is not None)

    # ---- the pasted screenshot is part of the state; this one-pixel image stands in for a paste
    PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
    page.locator("[data-shot]").focus()
    page.evaluate("""(u) => { const b = atob(u.split(',')[1]), a = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) a[i] = b.charCodeAt(i);
        const f = new File([a], 'x.png', {type: 'image/png'}), dt = new DataTransfer(); dt.items.add(f);
        document.activeElement.dispatchEvent(new ClipboardEvent('paste', {clipboardData: dt, bubbles: true, cancelable: true})); }""", PNG)
    check("a pasted screenshot shows in its box", until(lambda: page.locator("[data-shot] img").count() == 1) is not None)

    # ---- Done: an empty driver is flagged, the second press goes through
    page.click("button[data-act=add][data-sec=cost]")
    page.locator("button[data-act=done]").last.click()
    check("empty driver is framed and explained", page.locator(".need").count() >= 1 and "no numbers" in page.locator("#msg").inner_text(), page.locator("#msg").inner_text())
    page.locator(".stmt .chk").nth(5).click()                              # anything other than typing also re-arms the check
    page.locator("button[data-act=done]").last.click()
    check("the check runs again after another change", page.locator("h1").inner_text() != "Done", page.locator("h1").inner_text())
    page.locator("button[data-act=done]").last.click()
    check("second Done shows the closing view", until(lambda: page.locator("h1").inner_text() == "Done") is not None, page.locator("h1").inner_text())
    sub = page.locator(".sub").inner_text() if page.locator(".sub").count() else ""
    check("the closing view says what happened", sub == "The answers are saved and the build has started. You can close this tab.", sub)
    check("the closing view is plain: no form left", page.locator("input, textarea, select, button, pre").count() == 0)
    result = live.thread.join(10) or live.result
    check("serve() returned done", live.result and live.result["status"] == "done", live.result)

    # ---- what was written
    check("the answers file exists", out_path.exists())
    saved = json.loads(out_path.read_text(encoding="utf-8"))
    check("the answers file is versioned and dated", saved.get("version") == 1 and "T" in saved.get("saved_at", ""), list(saved))
    payload = saved["answers"]
    check("payload carries page_version 1", payload.get("page_version") == 1, payload.get("page_version"))
    names = [d["name"] for d in payload["drivers"]]
    check("payload carries the new driver", "Consumables Unit Growth" in names, names)
    d = [x for x in payload["drivers"] if x["name"] == "Region B Consumables y/y"][0]
    check("payload carries the comment, its cell and its key",
          d["comments"] == [{"on": "Active, 2Q27E", "text": "Lapping the stocking order", "key": "drv:d2|Active|2Q27E"}], d["comments"])
    check("payload says what unit the driver is in", d["unit"] == "%", d.get("unit"))
    check("payload carries id, null ref and null proposed on a plain driver", d["id"] == "d2" and d["ref"] is None and d["proposed"] is None, (d["id"], d["ref"], d["proposed"]))
    s1 = [x for x in payload["drivers"] if x["name"].startswith("Sequencing Instruments")][0]
    check("payload carries ref and proposed through the edits", s1["ref"] == "rev.seq_instruments" and s1["proposed"] == {"name": "Seq Instruments (proposed)", "how": "proposed how"}, (s1["ref"], s1["proposed"]))
    check("the served comment keeps its key", s1["comments"][:1] == [{"on": "Base, 3Q27E", "text": "Sample comment. It lands on this cell in Drivers & Casing.", "key": "drv:d1|Base|3Q27E"}], s1["comments"])
    sg = [x for x in payload["drivers"] if x["name"] == "Service Gross Margin %"][0]
    check("a note whose cell is gone is not placed and has no key", sg["comments"] == [{"on": "not placed", "text": "Orphan note", "key": None}], sg["comments"])
    check("payload keeps both numbers and instruction", sg["values"]["Base"]["4Q26E"] == "54.6" and "consensus" in sg["instruction"])
    check("payload numbers are plain", s1["values"]["Base"]["4Q26E"] == "-5.2", s1["values"]["Base"].get("4Q26E"))
    check("payload lists 24 statement drivers", len(payload["statement_drivers"]) == 24, len(payload["statement_drivers"]))
    vt = payload.get("variance_tab") or {}
    check("payload carries the extra variance rows", vt.get("extra_rows") == [
        {"name": "Consumables Revenue", "what": "The consumables line on the Revenue Build, with % yoy"},
        {"name": "Free Cash Flow", "what": "Operating cash flow less capex"}], vt.get("extra_rows"))
    check("payload lists the 13 standard variance rows", len(vt.get("standard_rows") or []) == 13, vt.get("standard_rows"))
    check("payload no longer has variance_rows or delta_rows", "variance_rows" not in payload and "delta_rows" not in payload, list(payload))
    shot = payload.get("buyside_screenshot")
    check("the screenshot data URL became a file name", shot == "ILMN_answers_buyside.png" and (tmp / shot).exists(), shot)
    check("the saved page state still holds the screenshot", (page_server.load_page_state(out_path) or {}).get("other", {}).get("shot", "").startswith("data:image/png"))
    keys = {"page_version", "setup", "periods", "cases", "drivers", "statement_drivers", "statement_comments", "multiples", "dcf",
            "side_builds", "variance_tab", "buyside_screenshot", "anything_else"}
    check("payload has exactly the expected top-level keys", set(payload) == keys, sorted(set(payload) ^ keys))

    # ---- a later session starts from the saved draft; a draft without the extra-rows list still loads
    again = (page_server.load_page_state(out_path) or {})
    again.pop("vrows", None); again.pop("side", None)
    live2 = Live(again, tmp / "second.json", idle_timeout=600)
    page2 = browser.new_page(viewport={"width": width, "height": 900})
    page2.on("console", lambda m: errors.append(m.text) if m.type == "error" else None)
    page2.on("pageerror", lambda e: errors.append(str(e)))
    page2.on("request", lambda r: foreign.append(r.url) if not (r.url.startswith(live2.base + "/") or r.url.startswith("data:")) else None)
    page2.goto(live2.url)
    page2.wait_for_selector("h1")
    check("a draft without the extra-rows list still loads",
          page2.locator(".est").count() >= 6 and page2.locator("#var ~ table.drv").first.locator("tbody.xr tr:has(input)").count() == 0
          and page2.locator("#var ~ table.drv").first.locator("tr.fix").count() == 5,
          "%d grids" % page2.locator(".est").count())
    check("the saved screenshot comes back with the draft", page2.locator("[data-shot] img").count() == 1)
    page2.close()
    live2.finish()

    # ---- no request left 127.0.0.1
    check("no request left 127.0.0.1", not foreign, foreign)
    check("no console errors during the session", not errors, errors)

    # ---- opened from disk, with no session: empty form, honest messages
    errors_before = list(errors)
    disk = browser.new_page(viewport={"width": width, "height": 900})
    disk.goto(page_server.PAGE_FILE.as_uri())
    disk.wait_for_selector("h1")
    check("from disk: an empty form with no drivers", disk.locator(".est").count() == 0 and disk.locator("h1").inner_text() == "New Model Inputs", disk.locator("h1").inner_text())
    check("from disk: setup defaults are in", disk.locator("[data-setup=cases]").input_value() == "5" and disk.locator("[data-setup=units]").input_value() == "mm"
          and disk.locator("[data-setup=fyEnd]").input_value() == "12" and disk.locator("[data-setup=metric]").input_value() == "EV/EBITDA"
          and disk.locator("[data-setup=position]").input_value() == "Long" and disk.locator("[data-setup=coverTab]").input_value() == "Cover",
          disk.locator("[data-setup=cases]").input_value())
    check("from disk: 24 statement drivers and 5 weights", disk.locator(".stmt .chk").count() == 24 and disk.locator("#p-val td[data-key^='mult|'][data-key$='|wt'] input").count() == 5)
    check("from disk: weights are 10/20/40/20/10 from the top", [disk.locator("#p-val td[data-key^='mult|'][data-key$='|wt'] input").nth(i).input_value() for i in range(5)] == ["10%", "20%", "40%", "20%", "10%"],
          [disk.locator("#p-val td[data-key^='mult|'][data-key$='|wt'] input").nth(i).input_value() for i in range(5)])
    disk.locator("[data-setup=ticker]").fill("ZZZ"); disk.locator("[data-setup=ticker]").press("Tab")
    check("from disk: a failed save says so", until(lambda: disk.locator("#status").inner_text() == "Not saved - is the session still running?") is not None, disk.locator("#status").inner_text())
    disk.locator("button[data-act=done]").last.click()
    check("from disk: the first Done says the fallback price is blank and asks again",
          until(lambda: "the fallback price under More Setup is blank" in disk.locator("#msg").inner_text()
                and "Press Done again to send as is." in disk.locator("#msg").inner_text()) is not None, disk.locator("#msg").inner_text())
    disk.locator("button[data-act=done]").last.click()
    check("from disk: Done that cannot send stays on the form and says why",
          until(lambda: disk.locator("#msg").inner_text() == "Could not send. The page is not connected to a running session. Your entries are still here.") is not None
          and disk.locator("[data-setup=ticker]").input_value() == "ZZZ", disk.locator("#msg").inner_text())
    disk.close()
    errors[:] = errors_before                                               # the failed requests above are expected
    browser.close()
