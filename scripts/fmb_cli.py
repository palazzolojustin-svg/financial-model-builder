"""Command line for the financial-model-builder skill. Run from any working folder:

  python <skill>/scripts/fmb_cli.py doctor                                check Python packages and Excel (where there is none, the skill's own calculator)
  python <skill>/scripts/fmb_cli.py detect  [folder] [--ticker T]         the company's data files in the folder: Bloomberg consensus, other files, CapIQ
  python <skill>/scripts/fmb_cli.py parse   <files...> --out data.json    normalise Bloomberg / CapIQ / other exports
  python <skill>/scripts/fmb_cli.py lines   data.json [words...]          the data lines whose label holds the words (label, section, source, periods)
  python <skill>/scripts/fmb_cli.py inputs  data.json [--out <TICKER>_model_inputs.json] [--set key=value ...] [--from old_inputs.xlsx] [--restart]
                                            [--no-open] [--port N] [--idle-minutes N] [--state-only] [--keep-decisions]
                                                                          open the inputs page and wait for Done (run it in the background)
  python <skill>/scripts/fmb_cli.py inputs  data.json [--out <TICKER>_model_inputs.json] --answers-only [--figures said.json] [--set key=value ...]
                                                                          the answers without the page: its proposals, with what was said in the chat
  python <skill>/scripts/fmb_cli.py inputs  data.json [--out <TICKER>_model_inputs.json] --export page.html [--set key=value ...]
                                                                          the page as one file to open on another computer; it hands back its state
  python <skill>/scripts/fmb_cli.py resolve <answers.json> data.json [--decisions d.json] [--out resolved.json]
                                                                          the page's answers as model inputs; prints how each driver was read and what is open
  python <skill>/scripts/fmb_cli.py spec    <answers.json | resolved.json | inputs.xlsx> data.json [--decisions d.json] --out spec.json --data-out model_data.json
                                                                          the model's spec and data, both files or neither
  python <skill>/scripts/fmb_cli.py build   spec.json model_data.json --out model.xlsx
  python <skill>/scripts/fmb_cli.py verify  model.xlsx [spec.json] [--no-recalc]
  python <skill>/scripts/fmb_cli.py cases   model.xlsx spec.json          snapshot each case's valuation metric into the Tearsheet
  python <skill>/scripts/fmb_cli.py notes   spec.json [model.xlsx] [--data data.json] [--out <TICKER>_build_notes_<date>.pdf] [--date YYYY-MM-DD]
                                                                          the build notes PDF: how each driver was read, what filled the blanks, the sources
  python <skill>/scripts/fmb_cli.py snapshot model.xlsx "Sheet!A1:T60" out.png
  python <skill>/scripts/fmb_cli.py summary model.xlsx                    key outputs after a recalc (for the review step)

Older inputs workbooks still work, and spec reads an .xlsx as before:
  python <skill>/scripts/fmb_cli.py inputs1 data.json [--out model_inputs.xlsx] [--set key=value ...]
                                                                          the first stage of an inputs workbook
  python <skill>/scripts/fmb_cli.py inputs2 inputs.xlsx data.json         the second stage, added to the workbook
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
# nothing outside the standard library is imported up here: `doctor` must run before any package is installed
if os.environ.get("CLAUDE_CODE_REMOTE") == "true":
    sys.dont_write_bytecode = True      # in a cloud session the skill's folder belongs to the account: nothing is written beside the code


VALUE_FLAGS = ("--out", "--data-out", "--set", "--decisions", "--from", "--port", "--idle-minutes", "--data", "--date", "--ticker", "--figures",
               "--export")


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


def _without_excel(report):
    """What doctor says on a computer that is not a Windows one: which engine calculates, and what is missing for it."""
    import shutil
    from importlib.util import find_spec

    from fmb.snapshot import missing_for_a_picture
    report["engine"] = ("the skill's own calculator: verify and cases run on it, and the workbook asks Excel for a full calculation when it is opened"
                        if report["openpyxl"] else "none until openpyxl is installed")
    report["can_verify"] = report["openpyxl"]
    report["pillow"] = find_spec("PIL") is not None
    report["soffice"] = shutil.which("soffice") or shutil.which("libreoffice") or "not found"
    for_a_picture = missing_for_a_picture()
    report["can_snapshot"] = not for_a_picture
    missing = [m for m in ("openpyxl", "xlrd") if not report[m]]
    if missing:
        # a distribution's own Python refuses a package from outside it (PEP 668) unless it is told to; nothing else on the machine is changed
        report["install"] = "python3 -m pip install --break-system-packages " + " ".join(missing)
        if find_spec("pip") is None:
            report["install"] = "apt-get update && apt-get install -y python3-pip && " + report["install"]
    if for_a_picture:
        report["install_for_snapshot"] = " && ".join(for_a_picture)          # a line to run as it stands, so what it is for goes beside it
        report["install_for_snapshot_note"] = "only for snapshot, a look at the page; no check needs it"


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
    # openpyxl builds the workbook and xlrd reads .xls exports everywhere; pywin32 drives Excel and only exists on Windows
    if sys.platform.startswith("win"):
        missing = [m for m in ("openpyxl", "xlrd", "pywin32", "pypdfium2") if not report.get({"pywin32": "win32com"}.get(m, m))]
        if missing:
            report["install"] = "python -m pip install --user " + " ".join(missing)
    else:
        _without_excel(report)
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
    data = _load(pos[0])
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
    data = _load(data_path)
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


def _not_a_figure(name):
    raise ValueError(f"{name} is not a figure")


def _figure(kind):
    """A number of a JSON file as it is held. One too large to be a figure stops the reading (1e999 would otherwise
    come in as infinity)."""
    def read(text):
        v = kind(text)
        if abs(v) > 1e300:
            raise ValueError(f"the number {text[:20]}{'...' if len(text) > 20 else ''} is too large to be a figure")
        return v
    return read


def _load(path):
    """What a JSON file holds. A file that cannot be read as JSON (not JSON at all, not in UTF-8), or that holds NaN,
    Infinity or a number too large to be a figure, stops the command with the file named."""
    try:
        return json.loads(Path(path).read_text(encoding="utf-8-sig"), parse_constant=_not_a_figure, parse_float=_figure(float),
                          parse_int=_figure(int))
    except ValueError as e:              # not JSON, not UTF-8, or a number that is none
        name = Path(path).name
        stop = ValueError(f"{name} cannot be read as JSON: {e}")
        stop.fmb_more = {"what_to_do": f"put right what the error names in {name}: a JSON file is plain text in UTF-8, every name and every "
                                       "text in double quotes, no comma after the last entry of a list or an object, and no NaN or "
                                       "Infinity where a figure goes. A file one of these commands wrote is written again by running "
                                       "that command"}
        raise stop from None


def _ticker(data):
    return ((data.get("ticker") or "MODEL").split() or ["MODEL"])[0].upper()


def _decisions_path(answers_path, given=None):
    """The decisions file: the one named, else the one beside the answers file (or beside the inputs `resolve` wrote from it)."""
    if given:
        return Path(given)
    a = Path(answers_path)
    stem = a.stem[:-len(".resolved")] if a.stem.endswith(".resolved") else a.stem
    return a.with_name(stem + ".decisions.json")


def _refuse(rep):
    """A command that will not go on with what it was given: one JSON object that says why, and exit code 2."""
    print(json.dumps(rep, indent=1, default=str), flush=True)
    sys.exit(2)


def _is_data(data) -> bool:
    return isinstance(data, dict) and isinstance(data.get("lines"), list) and isinstance(data.get("periods"), dict)


# keys only a decisions file holds, and keys it shares with the file `resolve` writes
DECISIONS_ONLY = ("settled", "revenue_tree_add", "cost_tree_add", "extra_drivers", "values", "weights", "tearsheet_blocks", "driver_links", "notes")
DECISIONS_TOO = ("revenue_tree", "cost_tree", "mapping", "driver_fill", "side_builds_specs", "kpi_history", "data_fixes")


def _kind(raw, path="") -> str:
    """What a JSON file given to a command holds: "data" (what parse wrote), "page" (the answers file the page wrote),
    "decisions", "resolved" (the inputs resolve wrote), "answers" (the page's answers without the wrapper they are
    saved in), "state" (the page's saved state), or "" for none of these. A decisions file is known by its name
    (.decisions.json), by drivers keyed by their names, or by a key no other file holds."""
    if not isinstance(raw, dict):
        return ""
    if _is_data(raw):
        return "data"
    if isinstance(raw.get("answers"), dict):
        return "page"
    if str(path).lower().endswith(".decisions.json") or isinstance(raw.get("drivers"), dict) or any(k in raw for k in DECISIONS_ONLY):
        return "decisions"
    if isinstance(raw.get("setup"), dict) and isinstance(raw.get("revenue_tree"), list):
        return "resolved"
    if any(k in raw for k in DECISIONS_TOO):
        return "decisions"
    if isinstance(raw.get("setup"), dict):
        return "answers"
    if isinstance(raw.get("state"), dict):
        return "state"
    return ""


def _not_answers(path, kind, spec=False) -> dict:
    """What `resolve` (or `spec`) says of a first file that is not one it reads, by what the file is."""
    name = Path(path).name
    if kind == "decisions":
        return {"error": f"{name} is a decisions file, not the answers file the page wrote, so nothing was read from it",
                "what_to_do": "give the answers file first and the data file that parse wrote second; the decisions are read from the file "
                              "beside the answers, or from the one --decisions names"}
    if kind == "state":
        return {"error": f"{name} is the page's saved state, not its answers, so nothing was read from it",
                "what_to_do": "give the answers file, which the page writes when Done is pressed (the same name without .page), first and "
                              "the data file that parse wrote second"}
    if kind == "resolved":           # said by resolve only: spec reads this file
        return {"error": f"{name} holds model inputs already put together (the file resolve writes, which spec reads), not the answers "
                         "file the page wrote, so nothing was read from it",
                "what_to_do": "give resolve the answers file first and the data file that parse wrote second: it writes this file again "
                              "from the answers and the decisions as they stand"}
    if spec:
        return {"error": f"{name} is neither the answers file the page wrote nor the inputs resolve wrote from it, so nothing was built from it",
                "what_to_do": "give spec the answers file (or the file resolve wrote from it) first and the data file that parse wrote second"}
    return {"error": f"{name} is not the answers file the page wrote (it holds no answers and no setup), so nothing was read from it",
            "what_to_do": "give the answers file first and the data file that parse wrote second"}


def _held(res, blocking) -> list:
    """The open items that block the build, each with what it is about and what it needs."""
    return [{k: i[k] for k in ("id", "text", "about", "needs") if i.get(k)} for i in res["open_items"]
            if i["id"] in blocking and i.get("status") == "open"]


def _same_file(a, b) -> bool:
    """Whether two paths name one file, written yet or not."""
    try:
        if os.path.samefile(a, b):
            return True
    except OSError:
        pass
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def _not_data(path) -> dict:
    return {"error": f"{Path(path).name} is not a data file: it does not hold the lines and periods that parse writes, so nothing was read from it",
            "what_to_do": "give the answers file first and the data file that parse wrote second"}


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


INPUTS_FLAGS = ("--out", "--set", "--from", "--restart", "--keep-decisions", "--no-open", "--port", "--idle-minutes", "--state-only",
                "--answers-only", "--figures", "--export")


def _inputs_as_asked(pos, opts, sets):
    """Refuse a call of `inputs` that would drop part of what it was given: in the chat nobody sees a page on which it is missing."""
    without_page = [f for f in ("--answers-only", "--export") if f in opts]
    wrong = []
    if "--figures" in opts and "--answers-only" not in opts:
        wrong.append("--figures is read with --answers-only only")
    if without_page:
        if len(without_page) > 1 or "--state-only" in opts:
            wrong.append("--answers-only, --export and --state-only are given one at a time")
        wrong += [f"there is no option {f}" for f in opts if f not in INPUTS_FLAGS]
        wrong += [f"{f} needs the name of a file" for f in ("--figures", "--export") if f in opts and opts[f] in (True, "")]
        wrong += [f"{p} stands without an option, so it would not be read" for p in pos[1:]]
        wrong += [f"--set {v}: it is written key=value" for v in sets if not isinstance(v, str) or not ("=" in v or ":" in v)]
    if wrong:
        _refuse({"error": "nothing was read or written: " + "; ".join(wrong),
                 "what_to_do": "run it as: inputs data.json --out T_model_inputs.json --answers-only [--figures said.json] [--set key=value ...], "
                               "or with --export page.html in place of --answers-only and --figures"})
    if os.environ.get("CLAUDE_CODE_REMOTE") == "true" and not without_page and "--state-only" not in opts:
        # the analyst's browser is on another computer: the command would wait two hours for a Done nobody can press
        _refuse({"error": "this is a cloud session, where the analyst cannot open a page this machine serves, so it was not opened and nothing was written",
                 "what_to_do": "add --answers-only (with --figures said.json for what was said in the chat), or --export page.html for the page as "
                               "a file they can open"})


def cmd_inputs(args):
    """Open the inputs page and wait for Done. Prints the address first, then how it ended."""
    from fmb import inputs_page, page_server
    pos, opts, sets = _split(args)
    _inputs_as_asked(pos, opts, sets)
    data = _load(pos[0])
    out = Path(opts.get("--out") or f"{_ticker(data)}_model_inputs.json").resolve()       # every path printed is a whole one
    if not out.parent.is_dir():
        print(json.dumps({"error": f"the folder --out names does not exist: {out.parent}",
                          "what_to_do": "make the folder, or give --out a path in a folder that is there, and run the command again"}))
        sys.exit(1)
    overrides = _overrides(sets)
    dec_path = _decisions_path(out)
    saved = page_server.load_page_state(out)
    if "--answers-only" in opts and saved is None and out.exists() and "--restart" not in opts:
        # written from the data alone, the answers would lose every figure typed the last time
        _refuse({"error": f"{out.name} is there, but not the page's state it was written from ({page_server.page_state_path(out).name}), so it was left as it is",
                 "what_to_do": "put that file beside it (it is one of the files kept from the last build), give --out another name, or add "
                               "--restart to write the answers afresh from the data"})
    if "--answers-only" in opts and "--restart" in opts and not opts.get("--from"):
        saved = None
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
    if opts.get("--export"):
        page = Path(opts["--export"]).resolve()
        if page.suffix.lower() not in (".html", ".htm"):
            _refuse({"error": "--export names the page to write, a file ending in .html, so nothing was written", "what_to_do": "run it as: inputs data.json --export page.html"})
        state_name = page_server.page_state_path(out).name
        page.write_text(page_server.offline_page(state, state_name), encoding="utf-8")
        print(json.dumps({"status": "page written", "page": str(page), "answers": None,
                          "next": f"the analyst opens it in a browser and presses Done, which saves {state_name}; put that file at "
                                  f"{page_server.page_state_path(out)} and run inputs again with --answers-only"}, indent=1))
        return
    if "--answers-only" in opts:
        if saved is not None and state is not saved and not opts.get("--from"):
            _refuse({"error": f"{page_server.page_state_path(out).name} is the page of {saved.get('setup', {}).get('ticker') or 'no company'}, not of "
                              f"{_ticker(data)}, so the answers were not written",
                     "what_to_do": "give the data file and the page's state of the same company, give --out another name, or add --restart to "
                                   "write the answers afresh from the data"})
        _answers_only(state, out, opts, overrides, note, Path(pos[0]).resolve())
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


def _answers_only(state, out, opts, overrides, note, data_path):
    """The page's answers written without the page: its state, with what the analyst said in the chat typed in, sent the way
    its Done button sends it. Whatever cannot be placed stops it with nothing written."""
    from fmb import inputs_page, page_server
    boxes = set(state["setup"]) | {b for _, b in inputs_page.SETUP_MAP} | {"case_set", "valuation_metric", "trading_currency"}
    wrong = [f"--set {k}: there is no such box (there is {', '.join(state['setup'])})" for k in overrides if k not in boxes]
    said = _load(opts["--figures"]) if opts.get("--figures") else {}
    gone = inputs_page.not_there(state, said)
    state, more = inputs_page.with_answers(state, said)
    if wrong + more:
        _refuse({"error": "the answers were not written: part of what was given has no place on the page", "not_placed": wrong + more,
                 "what_to_do": "put these right and run the command again; the file --figures names has the shape of the answers file "
                               "(references/inputs-page.md, section 3) and holds only what was said"})
    page_server.write_answers(state, inputs_page.answers_from_state(state), out)
    rep = {"status": "answers written", "answers": str(out), "page_state": str(page_server.page_state_path(out)),
           "left_open": inputs_page.page_warnings(state), "next": f'resolve "{out}" "{data_path}"'}
    if gone:
        rep["already_removed"] = "not on the page, so there was nothing to remove (taken out by an earlier run, or misspelt): " + ", ".join(gone)
    if note:
        rep["note"] = note
    print(json.dumps(rep, indent=1))


def _resolve(answers_path, data, decisions_path=None, more=None, raw=None):
    """(what the page's answers and the decisions come to, the decisions file's path). A first file that is not the
    page's answers is refused by what it is; `more` goes into that refusal. `raw` is the file's content where the
    caller has read it already."""
    from fmb import inputs_page
    raw = _load(answers_path) if raw is None else raw
    kind = _kind(raw, answers_path)
    answers = raw["answers"] if kind == "page" else raw
    if kind == "page" and (not isinstance(answers.get("setup"), dict) or _is_data(answers)):
        kind = ""
    if kind not in ("page", "answers"):
        _refuse(dict(_not_answers(answers_path, kind), **(more or {})))
    dpath = _decisions_path(answers_path, decisions_path)
    decisions = _load(dpath) if dpath.exists() else {}
    try:
        return inputs_page.resolve(answers, data, decisions), dpath
    except Exception as e:
        if decisions:
            # the shapes that are checked come back as dec:shape; anything else in the file that cannot be read ends here,
            # and the command's last word says it (see _stopped)
            e.fmb_more = {"error": "the answers could not be read. With a decisions file present the usual cause is a part of it that is not "
                                   "written the way it is read",
                          "what_to_do": f"compare {dpath.name} with the key-by-key section of references/inputs-page.md; "
                                        "taking its keys out one at a time shows which one it is"}
        raise


def cmd_resolve(args):
    from fmb import inputs_page
    pos, opts, _ = _split(args)
    a = Path(pos[0])
    out = Path(opts.get("--out") or a.with_name(a.stem + ".resolved.json"))
    if any(_same_file(out, r) for r in (pos[0], pos[1], _decisions_path(pos[0], opts.get("--decisions")))):
        _refuse({"error": f"{out.name} would be written over a file the command reads, so nothing was written",
                 "what_to_do": "leave --out away (the inputs are then written beside the answers, with .resolved before .json), or give it "
                               "a name of its own"})
    data = _load(pos[1])
    if not _is_data(data):
        _refuse(_not_data(pos[1]))
    res, dpath = _resolve(pos[0], data, opts.get("--decisions"))
    rep = inputs_page.summary(res)
    _can_write((out,))
    # the open items that block the build go into the file with the inputs, so that spec does not build from it past them
    out.write_text(json.dumps(dict(res["inputs"], blocking=_held(res, rep["blocking"])), indent=1, default=str), encoding="utf-8")
    rep["wrote"] = str(out)
    rep["decisions_file"] = str(dpath) + ("" if dpath.exists() else " (not written yet)")
    print(json.dumps(rep, indent=1, default=str))


def _not_written(paths, wrote=()):
    """What a `spec` that stops says of the files it would have written. Where none was, a file of that name that is
    there was left by an earlier run, so it is not what the inputs build as they stand. Where one was written before
    the command stopped (`wrote`), the two no longer belong together."""
    rep = {"not_written": list(paths)}
    old = [p for p in paths if Path(p).is_file()]
    if old:
        rep["left_from_an_earlier_run"] = old
    if wrote:
        rep["wrote"] = list(wrote)
        rep["note"] = (f"{' and '.join(wrote)} was written before the command stopped and {' and '.join(paths)} was not, so the two files no "
                       "longer belong together: put the cause right and run spec again, and do not build the model before it finishes")
    elif old:
        rep["note"] = ("the files left from an earlier run were not built from the inputs and the decisions as they stand: "
                       "do not build the model from them")
    return rep


def _spec_of(path, done, what_to_do):
    """The model spec in a file, read; a file that holds another thing is refused by what it lacks."""
    spec = _load(path)
    if not (isinstance(spec, dict) and isinstance(spec.get("sheets"), dict)):
        _refuse({"error": f"{Path(path).name} is not a model spec: it does not hold the sheets that spec writes, so {done}",
                 "what_to_do": what_to_do})
    return spec


def _history_read(spec) -> set:
    """The series of the model's data that the lines of a spec read their history from."""
    found = set()

    def walk(part):
        if isinstance(part, dict):
            hist = part.get("hist")
            if isinstance(hist, str):
                found.add(hist)
            elif isinstance(hist, dict) and hist.get("kind", "data") == "data":
                found.add(hist.get("key") or part.get("id"))
            for v in part.values():
                walk(v)
        elif isinstance(part, list):
            for v in part:
                walk(v)

    walk(spec.get("sheets"))
    return {k for k in found if isinstance(k, str)}


def _map_of(out) -> str:
    """The name of the map of rows that build writes beside the workbook."""
    try:
        return str(Path(out).with_suffix(".map.json"))
    except ValueError:                  # no file's name in it (a folder such as "."): the check on the workbook says so
        return str(out)


def _starts_as_a_workbook(path) -> bool:
    """Whether a file begins the way an .xlsx does. A file another program holds is left to the reading itself."""
    try:
        with open(path, "rb") as f:
            return f.read(2) == b"PK"
    except OSError:
        return True


# the names that stand for a device on Windows in whatever folder they are written, in any capitals
DEVICES = frozenset(["CON", "PRN", "AUX", "NUL", "CONIN$", "CONOUT$"] + [d + n for d in ("COM", "LPT") for n in "123456789"])


def _can_write(paths):
    """Stops before anything is written when one of the files cannot be: its name is too long, a folder or a device
    has its name, the file is read-only, a file stands where its folder would go, or the drive or folder the path
    starts from is not there. So the files are written together or not at all, bar a fault that shows only on the
    write itself (a file another program holds open)."""
    import errno
    for p in map(Path, paths):
        if len(p.name) > 255:           # the system says of such a name that the file is not there
            raise OSError(errno.ENAMETOOLONG, "this name is too long for a file (a name takes 255 characters at most)", str(p))
        if p.is_dir():
            raise IsADirectoryError(errno.EISDIR, "a folder has this name, so the file cannot be written", str(p))
        if (p.exists() and not p.is_file()) or (os.name == "nt" and p.name.rstrip(" .").upper() in DEVICES):
            raise PermissionError(errno.EACCES, "this name stands for a device, not for a file, so nothing can be written under it", str(p))
        if p.exists() and not os.access(p, os.W_OK):
            raise PermissionError(errno.EACCES, "the file is read-only, so it cannot be written", str(p))
        up = p.parent
        while not up.exists() and up != up.parent:
            up = up.parent
        if not up.exists():
            raise FileNotFoundError(errno.ENOENT, "the drive or the folder this path starts from is not there, so the file cannot be written", str(up))
        if not up.is_dir():
            raise NotADirectoryError(errno.ENOTDIR, "a file has this name, so the folder cannot be made", str(up))


def _move(tmp, path, tries=10):
    """Moves a written temporary file onto its place. A place another program holds for a moment (a sync client, a
    virus scanner) is tried again for two seconds before it counts as a fault."""
    import time
    for n in range(tries):
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            if n == tries - 1:
                raise
            time.sleep(0.2)


def _write_together(paths, bodies, wrote):
    """Writes the files so that all of them change or none does. Each text goes to a temporary file beside its place
    first, under a name made from the file's own (a name that cannot be written fails here, before anything has
    changed); when all are written each is moved onto its place and its path added to `wrote`. A fault on the way
    takes the temporary files away again, and any folder made for them that is left empty. What is left to chance
    is a move that fails after another was made: `wrote` then says which file is the new one."""
    temps, made = [], []
    try:
        for path, body in zip(paths, bodies):
            p = Path(path)
            up = p.parent
            while not up.exists() and up != up.parent:
                made.append(up)
                up = up.parent
            p.parent.mkdir(parents=True, exist_ok=True)
            tmp = p.with_name(f"{p.name}.{os.getpid()}.tmp")
            temps.append(tmp)
            try:
                with open(tmp, "w", encoding="utf-8") as f:
                    f.write(body)
            except OSError as e:
                if e.filename is not None and str(e.filename) == str(tmp):
                    e.filename = str(p)                  # the error names the file asked for, not its stand-in
                raise
        for path, tmp in zip(paths, list(temps)):
            _move(tmp, path)
            temps.remove(tmp)
            wrote.append(path)
    finally:
        for tmp in temps:
            try:
                os.remove(tmp)
            except OSError:
                pass
        if not wrote:
            for folder in sorted(made, key=lambda f: -len(f.parts)):
                try:
                    folder.rmdir()                       # only a folder made here that holds nothing
                except OSError:
                    pass


def cmd_spec(args):
    from fmb.spec_builder import DecisionError, build_spec
    pos, opts, _ = _split(args)
    inputs_path, data_path = pos[:2]
    out = opts.get("--out", "model_spec.json")
    dout = opts.get("--data-out", "model_data.json")
    if _same_file(out, dout):
        _refuse({"error": f"--out and --data-out name one file ({out}). The spec and the model's data are two files, so nothing was written",
                 "what_to_do": "give each a name of its own, as in --out model_spec.json --data-out model_data.json", "not_written": [out]})
    over = [p for p in (out, dout) if any(_same_file(p, r) for r in (inputs_path, data_path, _decisions_path(inputs_path, opts.get("--decisions"))))]
    if over:
        _refuse({"error": f"{' and '.join(over)} would be written over a file the command reads, so nothing was written",
                 "what_to_do": "give the spec and the model's data names of their own", "not_written": [out, dout]})
    wrote = []
    try:
        data = _load(data_path)
        if not _is_data(data):
            _refuse(dict(_not_data(data_path), **_not_written([out, dout])))
        if inputs_path.lower().endswith((".xlsx", ".xlsm")):
            from fmb.inputs_workbook import read_inputs
            inputs = read_inputs(inputs_path)
        else:
            raw = _load(inputs_path)
            kind = _kind(raw, inputs_path)
            if kind == "resolved":                                                  # the inputs `resolve` wrote
                held = raw.get("blocking") if isinstance(raw.get("blocking"), list) else []
                if held and "--force" not in opts:
                    _refuse(dict({"error": f"open items block the build: resolve wrote {Path(inputs_path).name} with them still open. Settle "
                                           "them in the decisions file and run resolve again",
                                  "blocking": [i.get("id") if isinstance(i, dict) else i for i in held],
                                  "items": [i for i in held if isinstance(i, dict)]}, **_not_written([out, dout])))
                inputs = {k: v for k, v in raw.items() if k != "blocking"}
            elif kind in ("page", "answers"):                                       # the page's answers
                from fmb import inputs_page
                res, _ = _resolve(inputs_path, data, opts.get("--decisions"), _not_written([out, dout]), raw)
                blocking = inputs_page.summary(res)["blocking"]
                if blocking and "--force" not in opts:
                    _refuse(dict({"error": "open items block the build; settle them in the decisions file and run resolve again",
                                  "blocking": blocking, "items": _held(res, blocking)}, **_not_written([out, dout])))
                inputs = res["inputs"]
            else:
                _refuse(dict(_not_answers(inputs_path, kind, spec=True), **_not_written([out, dout])))
        try:
            spec, model_data = build_spec(inputs, data)
        except DecisionError as e:
            _refuse(dict({"error": "a part of the inputs cannot be built as it is written", "what": str(e),
                          "what_to_do": "put it right in the decisions file, then run resolve and spec again"}, **_not_written([out, dout])))
        # both are put into words, and both places checked, before either file is touched, and the two are then written
        # together, so a spec is not left beside the data of another run
        bodies = [json.dumps(spec, indent=1, default=str), json.dumps(model_data, indent=1, default=str)]
        _can_write((out, dout))
        _write_together((out, dout), bodies, wrote)
    except Exception as e:
        more = dict(getattr(e, "fmb_more", None) or {})
        if not _file_error(e):
            if _decisions_path(inputs_path, opts.get("--decisions")).exists():
                more.setdefault("what_to_do", "the usual cause is a part of the decisions file written another way than the key-by-key section of "
                                              "references/inputs-page.md shows it: the Python error names what the build stopped on. Put it right, "
                                              "then run resolve and spec again")
            else:
                more.setdefault("what_to_do", "the Python error names what the build stopped on. With no decisions file beside the answers, check "
                                              "that the first file is the answers file the page wrote (or the file resolve wrote from it) and the "
                                              "second the data file that parse wrote")
        more.update(_not_written([p for p in (out, dout) if p not in wrote], wrote))
        e.fmb_more = more
        raise
    log = spec.get("fill_log") or []
    rep = {"wrote": [out, dout], "drivers": len(spec["drivers"]), "sheets": list(spec["sheets"])}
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
    print(json.dumps(rep, indent=1, default=str))


def cmd_notes(args):
    from fmb.build_notes import write_build_notes
    pos, opts, _ = _split(args)
    spec = _spec_of(pos[0], "the notes were not written", "give notes the spec that spec wrote (its --out) first, then the model")
    model = pos[1] if len(pos) > 1 else None
    if model:
        shown = Path(model).name or str(model)
        why = ("is a folder, not a workbook" if Path(model).is_dir() else "is not there" if not Path(model).is_file()
               else "" if _starts_as_a_workbook(model) else "is not a workbook")
        if why:
            _refuse({"error": f"{shown} {why}, so the notes were not written",
                     "what_to_do": "give the model that build wrote: the notes go beside it and say whether its case blocks hold their "
                                   "cases. For notes without a model, leave the model out and name the PDF with --out"})
    data = _load(opts["--data"]) if opts.get("--data") else None
    print(json.dumps(write_build_notes(spec, opts.get("--out"), model=model, data=data, date=opts.get("--date")), indent=1, default=str))


def cmd_build(args):
    from fmb.build_model import build
    out = _arg(args, "--out", "model.xlsx")
    pos = _pos(args)
    what_to_do = "give build the spec first and the model's data second: the two files spec wrote (its --out and its --data-out)"
    spec = _spec_of(pos[0], "nothing was built from it", what_to_do)
    read = _history_read(spec)
    if len(pos) < 2:
        if read:        # built without it, every line would come out with its history blank
            _refuse({"error": "build was not given model_data.json, which holds the history the spec reads, so nothing was built",
                     "what_to_do": "run it as: " + _usage("build")})
        series = {}
    else:
        data = _load(pos[1])
        series = data.get("series", data) if isinstance(data, dict) else None
        if not isinstance(series, dict) or _is_data(data):
            _refuse({"error": f"{Path(pos[1]).name} is not the model's data that spec writes"
                              + (" (it is the data file parse wrote)" if _is_data(data) else "") + ", so nothing was built from it",
                     "what_to_do": what_to_do})
        if read and series and not read & set(series):
            # a file of another kind: built from it, every line would come out with its history blank
            _refuse({"error": f"{Path(pos[1]).name} holds none of the history the spec reads, so it is not the model's data that spec "
                              "writes and nothing was built from it", "what_to_do": what_to_do})
    made = (out, _map_of(out))          # the workbook, and the map of its rows written beside it
    over = next((name for name in made for read_from in pos[:2] if _same_file(name, read_from)), None)
    if over:
        _refuse({"error": f"{Path(over).name} would be written over a file the command reads, so nothing was built",
                 "what_to_do": "give --out a name of its own: the workbook is written there, and the map of its rows beside it under the "
                               "same name ending in .map.json"})
    _can_write(made)
    build(spec, series, out)
    print("built", out)


def cmd_verify(args):
    from fmb.verify import verify
    pos = _pos(args)
    if len(pos) > 1:                    # a spec that cannot be read, or is not one, is named before anything is opened
        _spec_of(pos[1], "nothing was checked", "give verify the model first and the spec that spec wrote (its --out) second, or the model alone")
    rep = verify(pos[0], recalc="--no-recalc" not in args, spec_path=pos[1] if len(pos) > 1 else None)
    print(json.dumps(rep, indent=1, default=str))


def cmd_snapshot(args):
    from fmb.snapshot import NoOffice, snapshot
    pos = _pos(args)
    try:
        print(snapshot(pos[0], pos[1], pos[2], float(pos[3]) if len(pos) > 3 else 2.0))
    except NoOffice as e:
        _refuse({"error": str(e), "what_to_do": "leave the picture out, or install LibreOffice with that line and run the command again"})


def cmd_cases(args):
    from fmb.cases import snapshot_cases
    pos = _pos(args)
    # a spec that cannot be read, or is not one, is named before the model is opened
    _spec_of(pos[1], "nothing was done", "give cases the model first and the spec that spec wrote (its --out) second")
    print(json.dumps(snapshot_cases(pos[0], pos[1]), indent=1, default=str))


def cmd_summary(args):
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


def _file_error(e) -> bool:
    """An error of the file system that names its file: a file that is not there, a folder in its place, a file that is read-only or held open."""
    return isinstance(e, OSError) and getattr(e, "filename", None) is not None


def _own(filename: str) -> bool:
    """Whether a traceback frame is in this tool's own code."""
    if not filename or filename.startswith("<"):
        return False
    try:
        Path(filename).resolve().relative_to(HERE)
        return True
    except (OSError, ValueError):
        return False


# what a command that stopped on an error says to do when nothing nearer the error said it
ADVICE = {"build": "the Python error names what the workbook build stopped on. A line, a driver or a period that is not found is one a formula "
                   "names and the model does not have: put the formula right where it was written (the page, or the decisions file), then "
                   "run resolve, spec and build again"}
GENERAL_ADVICE = ("the Python error says what the command stopped on, and `at` where in this tool. Check that each file given is the one the "
                  "command reads, in the order its usage line shows and as the step before wrote it, then run the command again; for an "
                  "error about Excel, references/excel-automation.md says what to check")


def _stopped(command, e):
    """A command that ends on an error of its own: the traceback on stderr as before, and one JSON object on stdout
    that says so in words, with whatever the command had to add (the `fmb_more` it left on the error). `at` is the
    last line of this tool's own code the error passed through, not the library line that raised it. `what_to_do`
    is always there: what the command or the reading of a file said, else what holds for a fault of the file
    system, else for the command, else in general."""
    import traceback
    traceback.print_exception(type(e), e, e.__traceback__)
    rep = {"error": f"{command} stopped on an error and did not finish", "python": f"{type(e).__name__}: {e}"}
    frames = traceback.extract_tb(e.__traceback__)
    if frames:
        at = ([f for f in frames if _own(f.filename)] or frames)[-1]
        rep["at"] = f"{Path(at.filename).name}:{at.lineno}, in {at.name}"
    rep.update(getattr(e, "fmb_more", None) or {})
    if _file_error(e):
        rep.setdefault("what_to_do", "the file the error names could not be opened or written: check its path (one that is not absolute is read "
                                     "from the folder the command runs in), that it is not open in another program, and that it is not "
                                     "read-only; then run the command again")
    rep.setdefault("what_to_do", ADVICE.get(command, GENERAL_ADVICE))
    print(json.dumps(rep, indent=1, default=str), flush=True)


# the files a command cannot run without, as its usage line names them
NEEDS = {"parse": ["<files...>"], "lines": ["data.json"], "inputs": ["data.json"], "inputs1": ["data.json"], "inputs2": ["inputs.xlsx", "data.json"],
         "resolve": ["<answers.json>", "data.json"], "spec": ["<answers.json>", "data.json"], "build": ["spec.json"],
         "verify": ["model.xlsx"], "cases": ["model.xlsx", "spec.json"], "notes": ["spec.json"],
         "snapshot": ["model.xlsx", '"Sheet!A1:T60"', "out.png"], "summary": ["model.xlsx"]}


def _usage(command) -> str:
    """The command's line of the usage text above, without the words that follow it."""
    import re
    lines = (__doc__ or "").splitlines()
    for k, line in enumerate(lines):
        m = re.match(r"\s*python <skill>/scripts/fmb_cli\.py " + re.escape(command) + r"\s+(\S.*)", line)
        if m:
            said = re.split(r"\s{3,}", m.group(1).strip())[0]
            for more in lines[k + 1:]:              # options that run on to the next line
                if not more.strip().startswith("["):
                    break
                said += " " + re.split(r"\s{3,}", more.strip())[0]
            return f"{command} {said}"
    return command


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
    _need, _given = NEEDS.get(sys.argv[1], []), _pos(sys.argv[2:])
    if len(_given) < len(_need):
        _refuse({"error": f"{sys.argv[1]} was not given " + " and ".join(_need[len(_given):]) + ", so nothing was done",
                 "what_to_do": "run it as: " + _usage(sys.argv[1])})
    try:
        COMMANDS[sys.argv[1]](sys.argv[2:])
    except Exception as _e:
        sys.stdout.flush()
        _stopped(sys.argv[1], _e)
        sys.exit(1)
