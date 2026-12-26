"""The page as a file of its own (`inputs --export`), and the answers written without the page, in a headless browser.

Usage: python tests/page_offline.py
Needs Playwright with its bundled Chromium (set PW_CHANNEL to use an installed browser channel instead).

1. The answers the page's Done sends for a filled-in state are the ones answers_from_state writes from that state.
2. The exported page opens from disk, asks nothing of any server, and Done hands back the state the answers are written from.
"""
import json
import os
import subprocess
import sys
import tempfile
import threading
from pathlib import Path

from playwright.sync_api import sync_playwright

import small_company as C
from fmb import inputs_page, page_server

CLI = str(Path(__file__).resolve().parents[1] / "scripts" / "fmb_cli.py")
SAID = {"setup": {"company": "Test Company Inc", "author": "A. Analyst", "fallbackPrice": "50"},
        "drivers": [{"id": "d1", "values": {"Base": {"3Q26": 5.25, "FY2029": "6%"}, "Bear": {"3Q26": "(1.5)"}}, "instruction": " hold flat after ",
                     "comments": [{"text": "above the street", "key": "drv:d1|Base|3Q26E"}, {"text": "the name", "key": "drv:d1|title"}, {"text": "nowhere yet"}]},
                    {"id": "d2", "casing": "inactive", "values": {"Active": {"4Q26": 1250.5}}, "comments": [{"text": "one row", "key": "drv:d2|Active|4Q26E"}]},
                    {"id": "d3", "instruction": "50 bps better each year"}, {"id": "d4", "values": {"Base": {"3Q26": 22}}}, {"id": "d5", "remove": True},
                    {"name": "Refund bps", "section": "Cost", "how_it_shows_up": "in basis points", "values": {"Base": {"3Q26": -12}}}],
        "statement_drivers": [{"id": "tax_rate", "casing": "active", "values": {"Bull": {"1Q27": 19}}, "comments": [{"text": "cut", "key": "stmt:tax_rate|Active|1Q27E"}]},
                              {"id": "capex", "values": {"Active": {"FY2030": "(1,200)"}}, "blanks_pull_from": ""}],
        "multiples": {"values": {"Bear|t1": "11x", "Base|wt": 50}, "comments": [{"text": "peers", "key": "mult|Bear|t1"}]},
        "dcf": {"values": {"rfr|v": "4.25%", "exit|Base": 14}, "instruction": "ten years", "comments": [{"text": "why", "key": "dcf|exit|Base"}]},
        "side_builds": [{"tab": "Unit Build", "what": "units x price"}],
        "variance_tab": {"extra_rows": [{"name": "Product", "what": "product revenue"}]}, "anything_else": "guidance is <b>tight</b> & \"firm\""}


def browser(p):
    return p.chromium.launch(channel=os.environ.get("PW_CHANNEL") or None)


def same_answers(p, folder):
    state, wrong = inputs_page.with_answers(C.state(C.company()), SAID)
    assert not wrong, wrong
    state["side"].append({"id": "s99", "tab": "", "what": ""})             # a row added on the page and left empty: neither sends it
    mine = inputs_page.answers_from_state(json.loads(json.dumps(state)))
    out, ready, got = Path(folder) / "T_model_inputs.json", threading.Event(), {}
    t = threading.Thread(target=lambda: got.update(page_server.serve(state, out, open_browser=False, idle_timeout=60, log=lambda u: (got.update(at=u), ready.set()))))
    t.start()
    ready.wait(10)
    b = browser(p)
    page = b.new_page()
    page.goto(got["at"])
    page.locator('[data-act="done"]').first.click()
    page.locator("h1", has_text="Done").wait_for()
    b.close()
    t.join()
    sent = json.loads(out.read_text(encoding="utf-8"))["answers"]
    for k in sorted(set(sent) | set(mine)):
        assert sent.get(k) == mine.get(k), (k, sent.get(k), mine.get(k))
    assert list(sent) == list(mine)
    print("ok   the page's own answers and the ones written without it are the same")


def offline(p, folder):
    data = Path(folder) / "TEST_data.json"
    data.write_text(json.dumps(C.company()), encoding="utf-8")
    run = lambda *a: subprocess.run([sys.executable, CLI, "inputs", str(data), "--out", str(Path(folder) / "TEST_model_inputs.json"), *a],
                                    capture_output=True, text=True, cwd=folder)
    r = run("--export", str(Path(folder) / "page.html"), "--set", "author=A. Analyst")
    assert r.returncode == 0, r.stdout + r.stderr
    b = browser(p)
    page = b.new_context(accept_downloads=True).new_page()
    asked, errors = [], []
    page.on("request", lambda q: asked.append(q.url))
    page.on("console", lambda m: errors.append(m.text) if m.type == "error" else None)
    page.on("pageerror", lambda e: errors.append(str(e)))
    page.goto((Path(folder) / "page.html").as_uri())
    page.locator('[data-setup="fallbackPrice"]').evaluate("e => { e.closest('details').open = true; }")
    page.locator('[data-setup="fallbackPrice"]').fill("61.5")
    page.locator('[data-setup="fallbackPrice"]').press("Tab")              # a changed box in Setup redraws the grids once it is left
    page.locator('input[data-store="drv:d1"][data-row="Base"][data-p="3Q26E"]').fill("7.5%")
    page.locator('[data-instr="drv:d1"]').fill("flat after")
    page.locator('[data-act="done"]').first.click()                       # the other drivers are empty: the page asks once
    assert "Press Done again" in page.locator("#msg").inner_text()
    with page.expect_download() as d:
        page.locator('[data-act="done"]').first.click()
    assert d.value.suggested_filename == "TEST_model_inputs.page.json", d.value.suggested_filename
    d.value.save_as(str(Path(folder) / "TEST_model_inputs.page.json"))
    assert "Attach that file to the chat" in page.locator("#msg").inner_text()
    page.wait_for_timeout(10500)                                          # past the first sign of life the served page would send
    b.close()
    assert [u for u in asked if not u.startswith(("file:", "blob:"))] == [], asked
    assert errors == [], errors
    r = run("--answers-only")
    assert r.returncode == 0, r.stdout + r.stderr
    ans = json.loads((Path(folder) / "TEST_model_inputs.json").read_text(encoding="utf-8"))["answers"]
    assert ans["setup"]["fallbackPrice"] == "61.5" and ans["drivers"][0]["values"] == {"Base": {"3Q26E": "7.5"}}
    assert ans["drivers"][0]["instruction"] == "flat after"
    print("ok   the exported page works from disk, reaches no server, and its file becomes the answers")


if __name__ == "__main__":
    with sync_playwright() as pw:
        for check in (same_answers, offline):
            with tempfile.TemporaryDirectory() as f:
                check(pw, f)
