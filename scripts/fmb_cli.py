"""Command line for the financial-model-builder skill. Run from any working folder:

  python <skill>/scripts/fmb_cli.py doctor                                check Python packages and Excel
  python <skill>/scripts/fmb_cli.py detect  [folder] [--ticker T]         the company's data files in the folder: Bloomberg consensus, other files, CapIQ
  python <skill>/scripts/fmb_cli.py parse   <files...> --out data.json    normalise Bloomberg / CapIQ / other exports
  python <skill>/scripts/fmb_cli.py lines   data.json [words...]          the data lines whose label holds the words (label, section, source, periods)
  python <skill>/scripts/fmb_cli.py inputs  data.json [--out <TICKER>_model_inputs.json] [--set key=value ...] [--from old_inputs.xlsx] [--restart]
                                            [--no-open] [--port N] [--idle-minutes N] [--state-only] [--keep-decisions]
                                                                          open the inputs page and wait for Done (run it in the background)
  python <skill>/scripts/fmb_cli.py resolve <answers.json> data.json [--decisions d.json] [--out resolved.json]
                                                                          the page's answers as model inputs; prints how each driver was read and what is open
  python <skill>/scripts/fmb_cli.py spec    <answers.json | resolved.json | inputs.xlsx> data.json [--decisions d.json] --out spec.json --data-out model_data.json
  python <skill>/scripts/fmb_cli.py build   spec.json model_data.json --out model.xlsx
  python <skill>/scripts/fmb_cli.py verify  model.xlsx [spec.json] [--no-recalc]
  python <skill>/scripts/fmb_cli.py cases   model.xlsx spec.json          snapshot each case's valuation metric into the Tearsheet (Excel needed)
  python <skill>/scripts/fmb_cli.py notes   spec.json [model.xlsx] [--data data.json] [--out <TICKER>_build_notes_<date>.pdf] [--date YYYY-MM-DD]
                                                                          the build notes PDF: how each driver was read, what filled the blanks, the sources
  python <skill>/scripts/fmb_cli.py snapshot model.xlsx "Sheet!A1:T60" out.png
  python <skill>/scripts/fmb_cli.py summary model.xlsx                    key outputs after a recalc (for the review step)

Older inputs workbooks still work: inputs1 / inputs2 write them, and spec reads an .xlsx as before.
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
# nothing outside the standard library is imported up here: `doctor` must run before any package is installed


VALUE_FLAGS = ("--out", "--data-out", "--set", "--decisions", "--from", "--port", "--idle-minutes", "--data", "--date", "--ticker")


def _split(args):
    """(positionals, options, --set values); accepts --flag=value and --flag value."""
    pos, opts, sets = [], {}, []
    i = 0
    while i < len(args):
        a = args[i]
        if a.startswith("--"):
            if "=" in a:
                flag, val = a.split("=", 1)
            elif a in VALUE_FLAGS and i + 1 < len(args) and not args[i + 1].startswith("--"):
                flag, val = a, args[i + 1]
                i += 1
            else:
                flag, val = a, True
            if flag == "--set":
                sets.append(val)
            else:
                opts[flag] = val
        else:
            pos.append(a)
        i += 1
    return pos, opts, sets


def _arg(args, flag, default=None):
    return _split(args)[1].get(flag, default)


def _pos(args):
    return _split(args)[0]


def cmd_doctor(args):
    """Check the environment: the Python packages the commands need, and Excel."""
    import importlib.util
    import platform
    report = {"python": sys.version.split()[0], "platform": platform.platform(), "skill": str(HERE.parent)}
    for mod in ("openpyxl", "xlrd", "win32com", "pypdfium2"):
        report[mod] = importlib.util.find_spec(mod) is not None
    if sys.platform.startswith("win"):
        try:
            from fmb.excel import find_excel
            report["excel"] = find_excel()
        except Exception as e:
            report["excel"] = f"not found ({e})"
    else:
        report["excel"] = "not found (Excel is driven on Windows only)"
    report["can_build"] = report["openpyxl"]
    report["can_verify_in_excel"] = bool(report.get("excel")) and report.get("win32com", False) and "not found" not in str(report.get("excel"))
    report["can_snapshot"] = report["can_verify_in_excel"] and report.get("pypdfium2", False)
    # openpyxl builds the workbook and xlrd reads .xls exports everywhere; the other two drive Excel and only exist on Windows
    need = ["openpyxl", "xlrd"] + (["pywin32", "pypdfium2"] if sys.platform.startswith("win") else [])
    missing = [m for m in need if not report.get({"pywin32": "win32com"}.get(m, m))]
    if missing:
        report["install"] = "python -m pip install --user " + " ".join(missing)
    print(json.dumps(report, indent=1))


def cmd_detect(args):
    """The company's data files in the folder, by kind and in the order they are read."""
    from fmb.detect import find_files
    pos, opts, _ = _split(args)
    print(json.dumps(find_files(pos[0] if pos else ".", opts.get("--ticker")), indent=1))


def cmd_parse(args):
    from fmb import parse_data
    parse_data.main(args)


def cmd_inputs1(args):
    from fmb.inputs_workbook import propose_inputs, write_stage1
    pos, opts, sets = _split(args)
    data = json.loads(Path(pos[0]).read_text(encoding="utf-8"))
    out = opts.get("--out", "model_inputs.xlsx")
    files = [{"path": f, "type": "Bloomberg consensus" if f.lower().endswith(".md") else "", "notes": ""} for f in data.get("files", [])]
    inputs = propose_inputs(data, _overrides(sets), files)
    write_stage1(inputs, out)
    print("wrote", out)


def cmd_inputs2(args):
    from fmb.build_model import make_axis
    from fmb.inputs_workbook import read_inputs, write_stage2
    from fmb.spec_builder import build_spec
    inputs_path, data_path = _pos(args)[:2]
    data = json.loads(Path(data_path).read_text(encoding="utf-8"))
    inputs = read_inputs(inputs_path)
    spec, model_data = build_spec(inputs, data)
    axis = make_axis(spec)
    # realised history of each driver (where the target line has history) for the grey columns
    hist = {}
    for d in spec["drivers"]:
        t = d.get("target") or {}
        s = model_data.get(t.get("line") or "", {})
        if s and not t.get("sub"):
            hist[d["id"]] = s
    write_stage2(inputs_path, inputs, axis, hist, spec["dcf"].get("bridge"))
    print("stage 2 added to", inputs_path)


def _overrides(sets):
    out = {}
    for val in sets:   # --set key=value (or key:value)
        if "=" in val:
            k, v = val.split("=", 1)
        elif ":" in val:
            k, v = val.split(":", 1)
        else:
            continue
        out[k.strip()] = v.strip()
    return out


def _load(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))


def _ticker(data):
    return ((data.get("ticker") or "MODEL").split() or ["MODEL"])[0].upper()


def _decisions_path(answers_path):
    a = Path(answers_path)
    return a.with_name(a.stem + ".decisions.json")


def cmd_lines(args):
    """Data lines whose label holds every word given: for naming a consensus line in the decisions."""
    from fmb.parse_data import source_rank
    from fmb.periods import parse_pid

    def in_time(pid):
        t = parse_pid(pid)
        return (t[1], t[2] or 5) if t else (9999, 9)        # a year after its own quarters

    pos = _pos(args)
    data = _load(pos[0])
    words = [w.lower() for w in pos[1:]]
    out = []
    for l in sorted(data.get("lines", []), key=lambda x: source_rank(x.get("source"), x.get("file"))):
        label = str(l.get("label") or "")
        if not l.get("values") or not all(w in label.lower() for w in words):
            continue
        pids = sorted(l["values"], key=in_time)
        est = [pid for pid in pids if (l.get("est") or {}).get(pid, (data.get("periods") or {}).get(pid, {}).get("estimate", False))]
        out.append({"label": label, "section": l.get("section") or "", "source": l.get("source") or "", "file": l.get("file") or "",
                    "periods": f"{pids[0]}..{pids[-1]} ({len(pids)})", "estimates": len(est), "pct": bool(l.get("pct"))})
    print(json.dumps(out[:200], indent=1))


def cmd_inputs(args):
    """Open the inputs page and wait for Done. Prints the address first, then how it ended."""
    from fmb import inputs_page, page_server
    pos, opts, sets = _split(args)
    data = _load(pos[0])
    out = Path(opts.get("--out") or f"{_ticker(data)}_model_inputs.json").resolve()       # every path printed is a whole one
    if not out.parent.is_dir():
        print(json.dumps({"error": f"the folder --out names does not exist: {out.parent}"}))
        sys.exit(1)
    overrides = _overrides(sets)
    dec_path = _decisions_path(out)
    saved = page_server.load_page_state(out)
    note = None
    if opts.get("--from") and (saved is None or "--restart" in opts):
        from fmb.inputs_workbook import read_inputs
        state, decisions = inputs_page.state_from_inputs(read_inputs(opts["--from"]), data)
        inputs_page._apply_overrides(state["setup"], overrides)
        if dec_path.exists() and "--keep-decisions" in opts:
            pass
        else:
            dec_path.write_text(json.dumps(decisions, indent=1, default=str), encoding="utf-8")
    else:
        if opts.get("--from"):
            # the page was opened from that workbook before: what was typed since, and the decisions, stand
            note = "The page goes on from what was typed last time; --from is read on the first opening only (add --restart to start again from the workbook)."
        state = inputs_page.initial_state(data, overrides, saved)
    if "--state-only" in opts:
        page_server.page_state_path(out).write_text(json.dumps({"version": 1, "state": state}, indent=1), encoding="utf-8")
        rep = {"status": "state written", "page_state": str(page_server.page_state_path(out)), "answers": None,
               "note": "Only the page's starting state was written; there is no answers file until Done is pressed on the page."
                       + (" " + note if note else "")}
        print(json.dumps(rep))
        return
    if note:
        print(json.dumps({"note": note}), flush=True)
    res = page_server.serve(state, out, open_browser="--no-open" not in opts, port=int(opts.get("--port") or 0),
                            idle_timeout=60.0 * float(opts.get("--idle-minutes") or 120),
                            log=lambda url: print(json.dumps({"page": url, "waiting_for": "Done on the page"}), flush=True))
    status = res["status"]
    rep = {"status": status, "answers": res["answers"] if status == "done" else None}
    if status == "done":
        rep["next"] = f'resolve "{res["answers"]}" "{Path(pos[0]).resolve()}"'
    elif status == "closed":
        rep["note"] = "The page was closed without Done. What was typed is saved; run the same command to open it again."
    elif status == "unopened":
        rep["note"] = "The page was never opened. Run the same command again and open the address it prints."
    else:
        rep["note"] = "The page was left open too long. What was typed is saved; run the same command to open it again."
    print(json.dumps(rep, indent=1), flush=True)
    if status != "done":
        sys.exit(2)


def _resolve(answers_path, data, decisions_path=None):
    from fmb import inputs_page
    raw = _load(answers_path)
    answers = raw["answers"] if isinstance(raw, dict) and isinstance(raw.get("answers"), dict) else raw
    dpath = Path(decisions_path) if decisions_path else _decisions_path(answers_path)
    decisions = _load(dpath) if dpath.exists() else {}
    try:
        return inputs_page.resolve(answers, data, decisions), dpath
    except Exception as e:
        if decisions:
            # the shapes that are checked come back as dec:shape; anything else in the file that cannot be read ends here
            import traceback
            at = traceback.extract_tb(e.__traceback__)[-1]
            print(json.dumps({"error": "the answers could not be read. With a decisions file present the usual cause is a part of it that is not "
                                       "written the way it is read",
                              "python": f"{type(e).__name__}: {e}", "at": f"{Path(at.filename).name}:{at.lineno}, in {at.name}",
                              "what_to_do": f"compare {dpath.name} with the key-by-key section of references/inputs-page.md; "
                                            "taking its keys out one at a time shows which one it is"}, indent=1), flush=True)
        raise


def cmd_resolve(args):
    from fmb import inputs_page
    pos, opts, _ = _split(args)
    data = _load(pos[1])
    res, dpath = _resolve(pos[0], data, opts.get("--decisions"))
    a = Path(pos[0])
    out = Path(opts.get("--out") or a.with_name(a.stem + ".resolved.json"))
    out.write_text(json.dumps(res["inputs"], indent=1, default=str), encoding="utf-8")
    rep = inputs_page.summary(res)
    rep["wrote"] = str(out)
    rep["decisions_file"] = str(dpath) + ("" if dpath.exists() else " (not written yet)")
    print(json.dumps(rep, indent=1, default=str))


def cmd_spec(args):
    from fmb.spec_builder import build_spec
    pos, opts, _ = _split(args)
    inputs_path, data_path = pos[:2]
    data = _load(data_path)
    if inputs_path.lower().endswith((".xlsx", ".xlsm")):
        from fmb.inputs_workbook import read_inputs
        inputs = read_inputs(inputs_path)
    else:
        raw = _load(inputs_path)
        if isinstance(raw, dict) and isinstance(raw.get("answers"), dict):      # the page's answers file itself
            from fmb import inputs_page
            res, _ = _resolve(inputs_path, data, opts.get("--decisions"))
            blocking = inputs_page.summary(res)["blocking"]
            if blocking and "--force" not in opts:
                print(json.dumps({"error": "open items block the build; settle them in the decisions file and run resolve again", "blocking": blocking}, indent=1))
                sys.exit(2)
            inputs = res["inputs"]
        else:
            inputs = raw
    spec, model_data = build_spec(inputs, data)
    out = opts.get("--out", "model_spec.json")
    dout = opts.get("--data-out", "model_data.json")
    Path(out).write_text(json.dumps(spec, indent=1, default=str), encoding="utf-8")
    Path(dout).write_text(json.dumps(model_data, indent=1, default=str), encoding="utf-8")
    print("wrote", out, "and", dout, "| drivers:", len(spec["drivers"]), "| sheets:", list(spec["sheets"]))
    log = spec.get("fill_log") or []
    rep = {}
    if log:
        counts = {}
        for e in log:
            counts[e["how"]] = counts.get(e["how"], 0) + len(e["periods"])
        rep["filled_cells"] = counts
        blank = [f'{e["label"]} ({e["case"]}): {", ".join(e["periods"])}' for e in log if e["how"] == "blank"]
        if blank:
            rep["left_blank"] = blank
        signs = [e["label"] for e in log if e["how"] == "sign"]
        if signs:
            rep["sign_turned"] = signs
    warn = (spec.get("variance") or {}).get("warnings") or []
    if warn:
        rep["variance_tab_warnings"] = warn
    if spec.get("points"):
        rep["points"] = spec["points"]
    if inputs.get("driver_grid_warnings"):
        rep["driver_grid_warnings"] = inputs["driver_grid_warnings"]
    if rep:
        print(json.dumps(rep, indent=1, default=str))


def cmd_notes(args):
    from fmb.build_notes import write_build_notes
    pos, opts, _ = _split(args)
    spec = _load(pos[0])
    model = pos[1] if len(pos) > 1 else None
    data = _load(opts["--data"]) if opts.get("--data") else None
    print(json.dumps(write_build_notes(spec, opts.get("--out"), model=model, data=data, date=opts.get("--date")), indent=1, default=str))


def cmd_build(args):
    from fmb.build_model import build_from_files
    out = _arg(args, "--out", "model.xlsx")
    pos = _pos(args)
    build_from_files(pos[0], pos[1] if len(pos) > 1 else None, out)
    print("built", out)


def cmd_verify(args):
    from fmb.verify import verify
    pos = _pos(args)
    rep = verify(pos[0], recalc="--no-recalc" not in args, spec_path=pos[1] if len(pos) > 1 else None)
    print(json.dumps(rep, indent=1, default=str))


def cmd_snapshot(args):
    from fmb.snapshot import snapshot
    pos = _pos(args)
    print(snapshot(pos[0], pos[1], pos[2], float(pos[3]) if len(pos) > 3 else 2.0))


def cmd_cases(args):
    from fmb.cases import snapshot_cases
    pos = _pos(args)
    print(json.dumps(snapshot_cases(pos[0], pos[1]), indent=1, default=str))


def cmd_summary(args):
    from fmb.verify import cached_values
    from openpyxl import load_workbook
    wb = load_workbook(_pos(args)[0], data_only=True)
    out = {}
    for sheet in ("Income Statement", "Revenue Build"):
        ws = wb[sheet]
        hdr = {ws.cell(row=7, column=c).value: c for c in range(4, ws.max_column + 1) if ws.cell(row=7, column=c).value}
        for r in range(12, ws.max_row + 1):
            label = ws.cell(row=r, column=2).value
            if label in ("Total Revenue", "EBITDA", "Net Income", "Diluted EPS", "Adjusted Diluted EPS", "Adjusted EBITDA", "Operating Income"):
                out.setdefault(sheet, {})[label] = {h: ws.cell(row=r, column=c).value for h, c in hdr.items() if "E" in str(h)}
    print(json.dumps(out, indent=1, default=str))


COMMANDS = {"doctor": cmd_doctor, "detect": cmd_detect, "parse": cmd_parse, "lines": cmd_lines, "inputs": cmd_inputs, "resolve": cmd_resolve,
            "inputs1": cmd_inputs1, "inputs2": cmd_inputs2, "spec": cmd_spec, "build": cmd_build, "verify": cmd_verify, "snapshot": cmd_snapshot,
            "cases": cmd_cases, "notes": cmd_notes, "summary": cmd_summary}

if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        try:
            # a file name or a label the console's code page cannot show is printed escaped, never a crash
            _stream.reconfigure(errors="backslashreplace")
        except (AttributeError, ValueError):
            pass
    if len(sys.argv) < 2 or sys.argv[1] not in COMMANDS:
        if len(sys.argv) > 1 and sys.argv[1] not in ("-h", "--help", "help"):
            print(f"no command is called {sys.argv[1]}\n")
        print(__doc__)
        sys.exit(1)
    COMMANDS[sys.argv[1]](sys.argv[2:])
