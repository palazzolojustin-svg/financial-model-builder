"""Drive the inputs page from start to Done in a headless browser, the way an analyst would.

Usage: python tests/page_flow.py <data.json> <out.json> [--from old_inputs.xlsx] [--steps steps.json]
                                 [--cli] [--set key=value ...] [--no-done] [--idle-minutes m]

Without --cli the page server runs in this process on the starting state (the proposals, or an
older inputs workbook with --from). With --cli the real command is started instead
(`fmb_cli.py inputs ... --no-open`) and the page is opened at the address it prints, so the
command's own output and exit code are what is checked. steps.json is a list of actions:

  {"cell": {"store": "drv:d1", "row": "Base", "p": "4Q26E"}, "value": "5.2"}   a grid cell (also mult / dcf / stmt:<id>)
  {"setup": "target1", "value": "YE2027"}
  {"add_driver": "rev" | "cost", "name": "...", "how": "...", "as": "new1"}     "+" then name and words; $new1 is its id afterwards
  {"instr": "drv:$new1", "value": "hold flat at the last reported level"}       the text box beside a grid
  {"case": "drv:d1", "on": false}                                               the casing switch
  {"src": "tax_rate", "value": "21%"}                                           a statement driver's "blanks pull from" box
  {"note": {"block": "drv:d1", "text": "...", "drop_on": "drv:d1|Base|4Q26E"}}  Generate Comment, type, drag onto a cell
  {"add_vrow": {"name": "...", "what": "..."}}    {"add_side": {"tab": "...", "what": "..."}}
  {"other": "text for Anything Else"}
  {"fill": "<css selector>", "value": "text"}     {"click": "<css selector>"}     {"shot": "file.png"}

Needs Playwright with its bundled Chromium (set PW_CHANNEL to use an installed browser channel).
"""
import json
import os
import subprocess
import sys
import threading
import time
from pathlib import Path

from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from fmb import inputs_page, page_server  # noqa: E402


def run_steps(page, steps):
    names = {}

    def sub(text):
        for k, v in names.items():
            text = str(text).replace("$" + k, v)
        return str(text)

    def fill(sel, value):
        page.fill(sel, str(value))
        page.locator(sel).blur()

    def focused(attr):
        return page.evaluate(f"document.activeElement && document.activeElement.dataset.{attr}")

    for s in steps:
        if "cell" in s:
            c = s["cell"]
            fill(f'input.c[data-store="{sub(c["store"])}"][data-row="{c["row"]}"][data-p="{c["p"]}"]', s["value"])
        elif "setup" in s:
            sel = f'[data-setup="{s["setup"]}"]'
            if page.locator(sel).evaluate("e => e.tagName") == "SELECT":
                page.select_option(sel, str(s["value"]))
            else:
                det = page.locator(sel).evaluate("e => { var d = e.closest('details'); if (d) d.open = true; return !!d; }")
                fill(sel, s["value"])
        elif "add_driver" in s:
            page.click(f'[data-act="add"][data-sec="{s["add_driver"]}"]')
            did = focused("drv")
            names[s.get("as") or "new"] = did
            fill(f'[data-drv="{did}"][data-f="name"]', s.get("name", ""))
            fill(f'[data-drv="{did}"][data-f="how"]', s.get("how", ""))
        elif "instr" in s:
            fill(f'textarea[data-instr="{sub(s["instr"])}"]', s["value"])
        elif "case" in s:
            page.click(f'[data-act="case"][data-target="{sub(s["case"])}"][data-val="{"1" if s.get("on") else "0"}"]')
        elif "src" in s:
            fill(f'[data-src="{s["src"]}"]', s["value"])
        elif "note" in s:
            n = s["note"]
            page.click(f'[data-act="note"][data-block="{sub(n["block"])}"]')
            nid = focused("note")
            fill(f'[data-note="{nid}"]', n["text"])
            if n.get("drop_on"):
                page.drag_and_drop(f'[data-drag="{nid}"]', f'[data-key="{sub(n["drop_on"])}"]')
        elif "add_vrow" in s:
            page.click('[data-act="addvrow"]')
            vid = focused("vr")
            fill(f'[data-vr="{vid}"][data-f="name"]', s["add_vrow"].get("name", ""))
            fill(f'[data-vr="{vid}"][data-f="what"]', s["add_vrow"].get("what", ""))
        elif "add_side" in s:
            page.click('[data-act="addside"]')
            sid = focused("sb")
            fill(f'[data-sb="{sid}"][data-f="tab"]', s["add_side"].get("tab", ""))
            fill(f'[data-sb="{sid}"][data-f="what"]', s["add_side"].get("what", ""))
        elif "other" in s:
            fill('[data-other="build"]', s["other"])
        elif "fill" in s:
            fill(sub(s["fill"]), s["value"])
        elif "click" in s:
            page.click(sub(s["click"]))
        elif "shot" in s:
            page.screenshot(path=s["shot"], full_page=True)
        page.wait_for_timeout(60)
    return names


def main(argv):
    flags = ("--from", "--steps", "--set", "--idle-minutes")
    pos, opts, sets = [], {}, []
    i = 0
    while i < len(argv):
        a = argv[i]
        if a in flags and i + 1 < len(argv):
            (sets.append(argv[i + 1]) if a == "--set" else opts.__setitem__(a, argv[i + 1]))
            i += 1
        elif a.startswith("--"):
            opts[a] = True
        else:
            pos.append(a)
        i += 1
    data_path, out = pos[0], Path(pos[1])
    steps = json.loads(Path(opts["--steps"]).read_text(encoding="utf-8")) if opts.get("--steps") else []
    box, urls, proc = {}, [], None
    if opts.get("--cli"):
        cmd = [sys.executable, "-X", "utf8", str(ROOT / "scripts" / "fmb_cli.py"), "inputs", data_path, "--out", str(out), "--no-open",
               "--idle-minutes", str(opts.get("--idle-minutes") or 2)]
        if opts.get("--from"):
            cmd += ["--from", opts["--from"]]
        for sv in sets:
            cmd += ["--set", sv]
        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8")
        first = proc.stdout.readline()
        urls.append(json.loads(first)["page"])
    else:
        data = json.loads(Path(data_path).read_text(encoding="utf-8"))
        if opts.get("--from"):
            from fmb.inputs_workbook import read_inputs
            state, decisions = inputs_page.state_from_inputs(read_inputs(opts["--from"]), data)
            out.with_name(out.stem + ".decisions.json").write_text(json.dumps(decisions, indent=1, default=str), encoding="utf-8")
        else:
            state = inputs_page.initial_state(data, dict(sv.split("=", 1) for sv in sets if "=" in sv))

        def run():
            box["res"] = page_server.serve(state, out, open_browser=False, idle_timeout=60.0 * float(opts.get("--idle-minutes") or 2), log=urls.append)

        t = threading.Thread(target=run, daemon=True)
        t.start()
        end = time.time() + 10
        while not urls and time.time() < end:
            time.sleep(0.05)
        if not urls:
            raise SystemExit("the page server did not start")
    errors = []
    with sync_playwright() as pw:
        channel = os.environ.get("PW_CHANNEL")
        browser = pw.chromium.launch(channel=channel) if channel else pw.chromium.launch()
        page = browser.new_page(viewport={"width": 1500, "height": 950})
        page.on("console", lambda m: errors.append(m.text) if m.type == "error" else None)
        page.on("pageerror", lambda e: errors.append(str(e)))
        page.goto(urls[0])
        page.wait_for_selector("[data-act=done]")
        names = run_steps(page, steps)
        first_message = ""
        if not opts.get("--no-done"):
            page.click("[data-act=done]")
            page.wait_for_timeout(300)
            first_message = (page.locator("#msg").text_content() or "") if page.locator("#msg").count() else ""
            if "Press Done again" in first_message:
                page.click("[data-act=done]")
            page.wait_for_timeout(800)
        else:
            page.goto("about:blank")                # leaving the page the way a closed tab does: a headless page.close() skips pagehide
            time.sleep(0.8)
        browser.close()
    if proc is not None:
        try:
            rest, err = proc.communicate(timeout=60.0 * float(opts.get("--idle-minutes") or 2) + 60)
        except subprocess.TimeoutExpired:
            proc.kill()
            rest, err = proc.communicate()
        rep = {"mode": "cli", "exit_code": proc.returncode, "command_output": rest.strip(), "stderr": err.strip()[-600:],
               "first_done_message": first_message, "new_ids": names, "console_errors": errors}
        print(json.dumps(rep, indent=1))
        want = 2 if opts.get("--no-done") else 0
        return 0 if proc.returncode == want and not errors else 1
    t.join(15 if not opts.get("--no-done") else 60.0 * float(opts.get("--idle-minutes") or 2) + 30)
    res = box.get("res") or {}
    print(json.dumps({"status": res.get("status"), "answers": res.get("answers"), "first_done_message": first_message, "new_ids": names,
                      "console_errors": errors}, indent=1))
    want = "closed" if opts.get("--no-done") else "done"
    return 0 if res.get("status") == want and not errors else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
