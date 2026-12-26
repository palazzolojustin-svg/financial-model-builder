"""The command line from a folder that is not the skill's own: `doctor` before any package is
installed, the page's starting state without the page, and the build commands end to end on the
small made-up company (no Excel, no browser).

Run: python tests/test_cli.py   (or pytest)
"""
import json
import os
import stat
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import small_company as C  # noqa: E402

SKILL = Path(__file__).resolve().parents[1]
CLI = SKILL / "scripts" / "fmb_cli.py"


def run(args, cwd, block=(), first=""):
    """The command line run in `cwd`, with the named packages made impossible to import; `first` is run before it."""
    code = ("import sys, runpy\n"
            f"for m in {list(block)!r}:\n    sys.modules[m] = None\n"
            f"{first}\n"
            f"sys.argv = {[str(CLI)] + [str(a) for a in args]!r}\n"
            f"runpy.run_path({str(CLI)!r}, run_name='__main__')\n")
    return subprocess.run([sys.executable, "-X", "utf8", "-c", code], cwd=str(cwd), capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300)


def test_doctor_runs_before_any_package_is_installed():
    with tempfile.TemporaryDirectory() as tmp:
        res = run(["doctor"], tmp, block=("openpyxl", "xlrd", "win32com", "pythoncom", "pypdfium2"))
    assert res.returncode == 0, res.stderr[-800:]
    rep = json.loads(res.stdout)
    assert rep["openpyxl"] is False and rep["xlrd"] is False and rep["can_build"] is False and rep["can_verify_in_excel"] is False
    if sys.platform.startswith("win"):
        assert rep["install"].startswith("python -m pip install --user openpyxl xlrd"), rep["install"]
    else:
        assert rep["install"].endswith("python3 -m pip install --break-system-packages openpyxl xlrd"), rep["install"]
    assert Path(rep["skill"]) == SKILL                                           # where the skill sits, for the commands that follow


def test_doctor_on_a_computer_that_is_not_a_windows_one():
    """The report of a Linux machine, made here by saying the platform is one."""
    linux = "import json, os, pathlib, platform, shutil, tempfile, traceback, importlib.util; platform.platform(); sys.platform = 'linux'"
    with tempfile.TemporaryDirectory() as tmp:
        bare = json.loads(run(["doctor"], tmp, block=("openpyxl", "xlrd", "win32com", "pypdfium2"), first=linux).stdout)
        rep = json.loads(run(["doctor"], tmp, block=("win32com",), first=linux + "; shutil.which = lambda *a, **k: None").stdout)
        has = lambda *there: ("; spec = importlib.util.find_spec; importlib.util.find_spec = lambda n, *a: (object() if n in " + repr(there)
                              + " else None) if n in ('PIL', 'pypdfium2') else spec(n, *a)")
        office = "; shutil.which = lambda *a, **k: '/usr/bin/soffice'"
        no_pillow = json.loads(run(["doctor"], tmp, block=("win32com",), first=linux + office + has("pypdfium2")).stdout)
        neither = json.loads(run(["doctor"], tmp, block=("win32com",), first=linux + office + has()).stdout)
        ready = json.loads(run(["doctor"], tmp, block=("win32com",), first=linux + office + has("pypdfium2", "PIL")).stdout)
    assert bare["can_build"] is False and bare["can_verify"] is False and "none until openpyxl" in bare["engine"]
    assert bare["install"].endswith("python3 -m pip install --break-system-packages openpyxl xlrd"), bare
    assert rep["can_build"] is True and rep["can_verify"] is True and rep["can_verify_in_excel"] is False and "own calculator" in rep["engine"], rep
    assert "install" not in rep and rep["can_snapshot"] is False and "Windows only" in rep["excel"]
    assert rep["install_for_snapshot"].startswith("apt-get update && apt-get install -y --no-install-recommends libreoffice-calc"), rep
    # pypdfium2 does not bring Pillow, so a picture waits for it by name; the line is one a shell takes as it stands
    pip = "python3 -m pip install --break-system-packages "
    assert no_pillow["can_snapshot"] is False and no_pillow["pillow"] is False and no_pillow["install_for_snapshot"] == pip + "pillow", no_pillow
    assert neither["install_for_snapshot"] == pip + "pypdfium2 pillow" and "only for snapshot" in neither["install_for_snapshot_note"], neither
    assert not any("(" in r["install_for_snapshot"] for r in (bare, rep, no_pillow, neither))
    assert ready["can_snapshot"] is True and "install_for_snapshot" not in ready and "install_for_snapshot_note" not in ready, ready


def test_the_starting_state_without_the_page():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        (tmp / "data.json").write_text(json.dumps(C.company(), default=str), encoding="utf-8")
        res = run(["inputs", "data.json", "--state-only", "--set", "cases=3"], tmp)
        assert res.returncode == 0, res.stderr[-800:]
        rep = json.loads(res.stdout)
        assert rep["status"] == "state written" and rep["answers"] is None and "no answers file until Done" in rep["note"]
        state = json.loads(Path(rep["page_state"]).read_text(encoding="utf-8"))["state"]
        assert Path(rep["page_state"]).name == "TEST_model_inputs.page.json" and not (tmp / "TEST_model_inputs.json").exists()
        assert state["setup"]["ticker"] == "TEST" and state["setup"]["cases"] == "3" and [d["ref"] for d in state["drivers"]][:2] == ["product_g", "service_g"]


def test_the_build_commands_end_to_end():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        data = C.company()
        (tmp / "data.json").write_text(json.dumps(data, default=str), encoding="utf-8")
        (tmp / "TEST_model_inputs.json").write_text(json.dumps({"version": "1", "answers": C.answers(data)}), encoding="utf-8")
        res = run(["resolve", "TEST_model_inputs.json", "data.json"], tmp)
        assert res.returncode == 0, res.stderr[-800:]
        rep = json.loads(res.stdout)
        assert rep["blocking"] == [] and rep["decisions_file"].endswith("TEST_model_inputs.decisions.json (not written yet)")
        # a decision that cannot be read stops `spec`, with the reason
        (tmp / "TEST_model_inputs.decisions.json").write_text(json.dumps({"weights": {"Upside": 0.5}}), encoding="utf-8")
        res = run(["spec", "TEST_model_inputs.json", "data.json", "--out", "spec.json", "--data-out", "model_data.json"], tmp)
        assert res.returncode == 2 and json.loads(res.stdout)["blocking"] == ["dec:names"], (res.returncode, res.stdout[-400:])
        why = json.loads(res.stdout)["items"]                                    # the refusal carries the item, so no second command is needed to read it
        assert [i["id"] for i in why] == ["dec:names"] and "no case is called Upside" in why[0]["text"] and why[0]["needs"], why
        rep = json.loads(res.stdout)                                             # and it says the two files were not written
        assert rep["not_written"] == ["spec.json", "model_data.json"] and "left_from_an_earlier_run" not in rep and "note" not in rep, rep
        # a Variance row that would put a rate beside an amount stops it the same way, and the build itself says so when it is forced
        guide = {"name": "Revenue growth (guidance)", "line": "total_rev", "kind": "pct", "street": {"FY2026": 0.055}}
        (tmp / "TEST_model_inputs.decisions.json").write_text(json.dumps({"variance_tab": {"extra_rows": [guide]}}), encoding="utf-8")
        res = run(["spec", "TEST_model_inputs.json", "data.json", "--out", "spec.json", "--data-out", "model_data.json"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and rep["blocking"] == ["vrow:spec"] and '"sub": "pct_yoy"' in rep["items"][0]["text"], (res.returncode, res.stdout[-600:])
        res = run(["spec", "TEST_model_inputs.json", "data.json", "--out", "spec.json", "--data-out", "model_data.json", "--force"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and "Traceback" not in res.stderr and not (tmp / "spec.json").exists(), (res.returncode, res.stderr[-400:])
        assert rep["error"] == "a part of the inputs cannot be built as it is written" and rep["what"].startswith("variance_tab: extra row") and rep["what_to_do"], rep
        assert rep["not_written"] == ["spec.json", "model_data.json"] and "left_from_an_earlier_run" not in rep, rep
        (tmp / "TEST_model_inputs.decisions.json").write_text(json.dumps({"weights": {"Base": 0.5}, "variance_tab": {"extra_rows": [dict(guide, sub="pct_yoy")]}}),
                                                              encoding="utf-8")
        res = run(["spec", "TEST_model_inputs.json", "data.json", "--out", "spec.json", "--data-out", "model_data.json"], tmp)
        assert res.returncode == 0 and (tmp / "spec.json").exists(), res.stderr[-800:]
        rep = json.loads(res.stdout)                                             # one JSON object, nothing before it
        assert rep["wrote"] == ["spec.json", "model_data.json"] and rep["drivers"] > 0 and "Income Statement" in rep["sheets"], rep
        assert "variance_tab_warnings" not in rep, rep
        res = run(["build", "spec.json", "model_data.json", "--out", "TEST_model.xlsx"], tmp)
        assert res.returncode == 0 and (tmp / "TEST_model.xlsx").exists() and (tmp / "TEST_model.map.json").exists(), res.stderr[-800:]
        res = run(["verify", "TEST_model.xlsx", "spec.json", "--no-recalc"], tmp)
        rep = json.loads(res.stdout)
        assert rep["static"]["issues"] == [] and rep["static"]["fingerprints"] == [] and rep["package"]["fingerprints"] == [], rep
        assert rep["case_metrics"]["typed"] is False and "revenue_tie" not in rep and rep["recalculated"] is False
        res = run(["notes", "spec.json", "TEST_model.xlsx", "--date", "2026-12-01"], tmp)
        assert res.returncode == 0, res.stderr[-800:]
        rep = json.loads(res.stdout)
        assert Path(rep["wrote"]).name == "TEST_build_notes_2026-12-01.pdf" and Path(rep["wrote"]).stat().st_size > 2000
        assert "still read the selected case" in rep["case_blocks"] and "Left for you to fill" in rep["sections"]
        # a later `spec` that stops says the files of the run before are still there, and are not what the inputs build now
        (tmp / "TEST_model_inputs.decisions.json").write_text(json.dumps({"weights": {"Upside": 0.5}}), encoding="utf-8")
        before = (tmp / "spec.json").read_text(encoding="utf-8")
        res = run(["spec", "TEST_model_inputs.json", "data.json", "--out", "spec.json", "--data-out", "model_data.json"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and rep["blocking"] == ["dec:names"] and rep["not_written"] == ["spec.json", "model_data.json"], rep
        assert rep["left_from_an_earlier_run"] == ["spec.json", "model_data.json"] and "do not build the model from them" in rep["note"], rep
        assert (tmp / "spec.json").read_text(encoding="utf-8") == before


def test_spec_makes_its_folders_and_a_command_that_stops_says_so_in_one_object():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        data = C.company()
        (tmp / "data.json").write_text(json.dumps(data, default=str), encoding="utf-8")
        (tmp / "TEST_model_inputs.json").write_text(json.dumps({"version": "1", "answers": C.answers(data)}), encoding="utf-8")
        spec = ["spec", "TEST_model_inputs.json", "data.json", "--out", "made/here/spec.json", "--data-out", "made/there/md.json"]
        # something in the decisions the build cannot take: `resolve` has tried the build, so it is a blocking item, in the build's own words
        (tmp / "TEST_model_inputs.decisions.json").write_text(json.dumps({"setup": {"fx_rate": "not a number"}}), encoding="utf-8")
        res = run(["resolve", "TEST_model_inputs.json", "data.json"], tmp)
        assert res.returncode == 0 and json.loads(res.stdout)["blocking"] == ["dec:build"], (res.returncode, res.stdout[-400:])
        res = run(spec, tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and rep["blocking"] == ["dec:build"] and rep["items"][0]["text"].startswith("ValueError: "), (res.returncode, rep)
        assert rep["not_written"] == ["made/here/spec.json", "made/there/md.json"] and not (tmp / "made").exists(), rep
        # forced past it, the build stops on that error: the traceback as before, and one object that says so
        res = run(spec + ["--force"], tmp)
        assert res.returncode == 1 and "Traceback" in res.stderr and "ValueError" in res.stderr, (res.returncode, res.stderr[-400:])
        rep = json.loads(res.stdout)
        assert rep["error"] == "spec stopped on an error and did not finish" and rep["python"].startswith("ValueError: ") and "not a number" in rep["python"], rep
        assert rep["at"].endswith(", in " + rep["at"].split(", in ")[-1]) and ".py:" in rep["at"] and "references/inputs-page.md" in rep["what_to_do"], rep
        assert rep["not_written"] == ["made/here/spec.json", "made/there/md.json"] and "wrote" not in rep and not (tmp / "made").exists(), rep
        # put right, the two folders are made for the files
        (tmp / "TEST_model_inputs.decisions.json").write_text(json.dumps({}), encoding="utf-8")
        res = run(spec, tmp)
        assert res.returncode == 0 and json.loads(res.stdout)["wrote"] == ["made/here/spec.json", "made/there/md.json"], (res.returncode, res.stderr[-600:])
        assert (tmp / "made" / "here" / "spec.json").exists() and (tmp / "made" / "there" / "md.json").exists()
        # any other command that ends on an error of its own says it the same way
        res = run(["resolve", "no_such_answers.json", "data.json"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 1 and "Traceback" in res.stderr and rep["error"] == "resolve stopped on an error and did not finish", (res.returncode, rep)
        assert rep["python"].startswith("FileNotFoundError") and "not_written" not in rep, rep
        # where it stopped is the tool's own line, not the library's; and a file that is not there is not blamed on the decisions
        assert rep["at"].startswith("fmb_cli.py:") and rep["at"].endswith(", in _load"), rep
        assert rep["what_to_do"].startswith("the file the error names could not be opened or written") and "decisions" not in rep["what_to_do"], rep
        res = run(["spec", "no_such_answers.json", "data.json", "--out", "s.json", "--data-out", "m.json"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 1 and rep["python"].startswith("FileNotFoundError") and rep["at"].endswith(", in _load"), (res.returncode, rep)
        assert "decisions" not in rep["what_to_do"] and rep["not_written"] == ["s.json", "m.json"] and "wrote" not in rep, rep


def test_spec_writes_both_files_or_neither():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        data = C.company()
        (tmp / "data.json").write_text(json.dumps(data, default=str), encoding="utf-8")
        (tmp / "TEST_model_inputs.json").write_text(json.dumps({"version": "1", "answers": C.answers(data)}), encoding="utf-8")
        (tmp / "spec.json").write_text("{}", encoding="utf-8")                   # a spec left by an earlier run
        (tmp / "md").mkdir()                                                     # and a folder where the data file would go
        res = run(["spec", "TEST_model_inputs.json", "data.json", "--out", "spec.json", "--data-out", "md"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 1 and rep["python"].startswith("IsADirectoryError") and "a folder has this name" in rep["python"], (res.returncode, rep)
        assert rep["at"].endswith(", in _can_write") and rep["what_to_do"].startswith("the file the error names could not be opened or written"), rep
        assert rep["not_written"] == ["spec.json", "md"] and "wrote" not in rep, rep
        assert rep["left_from_an_earlier_run"] == ["spec.json"], rep             # the folder is not a file left from an earlier run
        assert (tmp / "spec.json").read_text(encoding="utf-8") == "{}"           # the first file was not replaced
        # a file where a folder would have to be made
        res = run(["spec", "TEST_model_inputs.json", "data.json", "--out", "spec.json", "--data-out", "data.json/md.json"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 1 and rep["python"].startswith("NotADirectoryError") and (tmp / "spec.json").read_text(encoding="utf-8") == "{}", rep
        # a read-only file
        (tmp / "md.json").write_text("{}", encoding="utf-8")
        os.chmod(tmp / "md.json", stat.S_IREAD)
        try:
            if not os.access(tmp / "md.json", os.W_OK):                          # (an administrator on some systems may write it all the same)
                res = run(["spec", "TEST_model_inputs.json", "data.json", "--out", "spec.json", "--data-out", "md.json"], tmp)
                rep = json.loads(res.stdout)
                assert res.returncode == 1 and rep["python"].startswith("PermissionError") and "read-only" in rep["python"], (res.returncode, rep)
                assert rep["not_written"] == ["spec.json", "md.json"] and (tmp / "spec.json").read_text(encoding="utf-8") == "{}", rep
        finally:
            os.chmod(tmp / "md.json", stat.S_IWRITE | stat.S_IREAD)
        res = run(["spec", "TEST_model_inputs.json", "data.json", "--out", "spec.json", "--data-out", "md.json"], tmp)
        assert res.returncode == 0 and json.loads(res.stdout)["wrote"] == ["spec.json", "md.json"], (res.returncode, res.stderr[-600:])
        assert len((tmp / "spec.json").read_text(encoding="utf-8")) > 1000 and len((tmp / "md.json").read_text(encoding="utf-8")) > 1000


def test_a_file_in_the_wrong_place_is_refused():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        data = C.company()
        (tmp / "data.json").write_text(json.dumps(data, default=str), encoding="utf-8")
        (tmp / "TEST_model_inputs.json").write_text(json.dumps({"version": "1", "answers": C.answers(data)}), encoding="utf-8")
        out = ["--out", "spec.json", "--data-out", "md.json"]
        # the data file where the answers go: not built into an empty model
        res = run(["spec", "data.json", "data.json"] + out, tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and "Traceback" not in res.stderr, (res.returncode, res.stderr[-400:])
        assert rep["error"].startswith("data.json is neither the answers file the page wrote nor the inputs resolve wrote from it"), rep
        assert rep["not_written"] == ["spec.json", "md.json"] and not (tmp / "spec.json").exists() and not (tmp / "md.json").exists(), rep
        res = run(["resolve", "data.json", "data.json"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and rep["error"].startswith("data.json is not the answers file the page wrote"), (res.returncode, rep)
        assert not (tmp / "data.resolved.json").exists()
        # the answers file where the data goes
        for command in (["resolve"], ["spec"] + out):
            res = run(command[:1] + ["TEST_model_inputs.json", "TEST_model_inputs.json"] + command[1:], tmp)
            rep = json.loads(res.stdout)
            assert res.returncode == 2 and rep["error"].startswith("TEST_model_inputs.json is not a data file"), (command[0], res.returncode, rep)
            assert ("not_written" in rep) == (command[0] == "spec") and not (tmp / "spec.json").exists(), rep
        # the inputs `resolve` wrote are taken as they are, and build the same spec as the answers do
        assert run(["resolve", "TEST_model_inputs.json", "data.json"], tmp).returncode == 0
        res = run(["spec", "TEST_model_inputs.resolved.json", "data.json"] + out, tmp)
        assert res.returncode == 0 and json.loads(res.stdout)["wrote"] == ["spec.json", "md.json"], (res.returncode, res.stderr[-600:])
        first = (tmp / "spec.json").read_text(encoding="utf-8")
        res = run(["spec", "TEST_model_inputs.json", "data.json"] + out, tmp)
        assert res.returncode == 0 and (tmp / "spec.json").read_text(encoding="utf-8") == first, (res.returncode, res.stderr[-600:])
        # and so do the answers given without the page's wrapper, which `resolve` takes as well
        (tmp / "bare.json").write_text(json.dumps(C.answers(data)), encoding="utf-8")
        assert run(["resolve", "bare.json", "data.json"], tmp).returncode == 0
        res = run(["spec", "bare.json", "data.json"] + out, tmp)
        assert res.returncode == 0 and (tmp / "spec.json").read_text(encoding="utf-8") == first, (res.returncode, res.stdout[-400:], res.stderr[-600:])


def test_inputs_says_when_the_old_workbook_is_not_read_again_and_stops_on_a_folder_that_is_not_there():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        (tmp / "data.json").write_text(json.dumps(C.company(), default=str), encoding="utf-8")
        assert run(["inputs", "data.json", "--state-only"], tmp).returncode == 0
        res = run(["inputs", "data.json", "--state-only", "--from", "old_inputs.xlsx"], tmp)        # the page has a saved state: the workbook is not read
        assert res.returncode == 0, res.stderr[-800:]
        note = json.loads(res.stdout)["note"]
        assert "no answers file until Done" in note and "--from is read on the first opening only" in note, note
        res = run(["inputs", "data.json", "--state-only", "--out", "no_such_folder/x.json"], tmp)
        assert res.returncode == 1 and "does not exist" in json.loads(res.stdout)["error"] and "Traceback" not in res.stderr, (res.stdout, res.stderr[-400:])


def test_a_command_that_is_not_one_is_said_and_the_usage_names_the_options():
    with tempfile.TemporaryDirectory() as t:
        res = run(["frobnicate"], Path(t))
        assert res.returncode == 1 and res.stdout.startswith("no command is called frobnicate"), res.stdout[:200]
        res = run([], Path(t))
        assert res.returncode == 1 and not res.stdout.startswith("no command"), res.stdout[:200]
        for words in ("--state-only", "--restart", "--keep-decisions", "--port N", "--idle-minutes N", "[--decisions d.json] --out spec.json", "--date YYYY-MM-DD"):
            assert words in res.stdout, words


def test_a_name_the_console_cannot_show_is_printed_escaped():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        data = C.company()
        (tmp / "data.json").write_text(json.dumps(data, default=str), encoding="utf-8")
        (tmp / "TEST_model_inputs.json").write_text(json.dumps({"version": "1", "answers": C.answers(data)}), encoding="utf-8")
        env = dict(os.environ, PYTHONIOENCODING="cp1252", PYTHONUTF8="0")
        res = subprocess.run([sys.executable, str(CLI), "spec", "TEST_model_inputs.json", "data.json", "--out", "T_≥_spec.json", "--data-out", "md.json"],
                             cwd=str(tmp), capture_output=True, env=env)
        out = res.stdout.decode("cp1252", errors="replace")
        assert res.returncode == 0 and (tmp / "T_≥_spec.json").exists(), res.stderr.decode("cp1252", errors="replace")[-800:]
        assert json.loads(out)["wrote"] == ["T_≥_spec.json", "md.json"] and "\\u2265" in out, out[:200]


def test_a_decisions_file_that_cannot_be_read_says_where_to_look():
    # the reading itself made to fail, the way a part of the decisions no check knows of would make it
    broken = (f"sys.path.insert(0, {str(SKILL / 'scripts')!r})\n"
              "from fmb import inputs_page\n"
              "def broken(*args, **kwargs):\n"
              "    raise AttributeError(\"'str' object has no attribute 'get'\")\n"
              "inputs_page.resolve = broken\n")
    data = C.company()
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        (tmp / "data.json").write_text(json.dumps(data, default=str), encoding="utf-8")
        (tmp / "a.json").write_text(json.dumps({"answers": C.answers(data)}), encoding="utf-8")
        (tmp / "a.decisions.json").write_text(json.dumps({"notes": ["one"]}), encoding="utf-8")
        res = run(["resolve", "a.json", "data.json"], tmp, first=broken)
        rep = json.loads(res.stdout)                                             # one object, and the Python error still ends the command
        assert res.returncode == 1 and "Traceback" in res.stderr and "AttributeError" in res.stderr, (res.returncode, res.stderr[-400:])
        assert "decisions file" in rep["error"] and rep["python"].startswith("AttributeError") and "a.decisions.json" in rep["what_to_do"], rep
        assert rep["at"].startswith("fmb_cli.py:") and rep["at"].endswith(", in _resolve") and "not_written" not in rep, rep
        res = run(["spec", "a.json", "data.json", "--out", "spec.json", "--data-out", "md.json"], tmp, first=broken)
        rep = json.loads(res.stdout)                                             # `spec` adds what it did not write
        assert res.returncode == 1 and "decisions file" in rep["error"] and "a.decisions.json" in rep["what_to_do"], (res.returncode, rep)
        assert rep["not_written"] == ["spec.json", "md.json"] and not (tmp / "spec.json").exists(), rep
        # without a decisions file there is nothing of the kind to point at: the plain last word
        (tmp / "a.decisions.json").unlink()
        res = run(["resolve", "a.json", "data.json"], tmp, first=broken)
        rep = json.loads(res.stdout)
        assert res.returncode == 1 and rep["error"] == "resolve stopped on an error and did not finish", rep
        assert rep["what_to_do"].startswith("the Python error says what the command stopped on") and "decisions" not in rep["what_to_do"], rep
        res = run(["spec", "a.json", "data.json", "--out", "spec.json", "--data-out", "md.json"], tmp, first=broken)
        rep = json.loads(res.stdout)                                             # and `spec` points at the two files it was given
        assert res.returncode == 1 and "decisions file beside the answers" in rep["what_to_do"] and "references/inputs-page.md" not in rep["what_to_do"], rep


def _folder(tmp: Path, decisions=None) -> list:
    """The small company's data and answers written into the folder (and the decisions, where given); the first words of a `spec`."""
    data = C.company()
    (tmp / "data.json").write_text(json.dumps(data, default=str), encoding="utf-8")
    (tmp / "TEST_model_inputs.json").write_text(json.dumps({"version": "1", "answers": C.answers(data)}), encoding="utf-8")
    if decisions is not None:
        (tmp / "TEST_model_inputs.decisions.json").write_text(json.dumps(decisions), encoding="utf-8")
    return ["spec", "TEST_model_inputs.json", "data.json"]


def test_spec_and_resolve_never_write_over_a_file_they_read():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        spec = _folder(tmp)
        answers = (tmp / "TEST_model_inputs.json").read_text(encoding="utf-8")
        # one name for the spec and the model's data
        res = run(spec + ["--out", "s.json", "--data-out", "./s.json"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and rep["error"].startswith("--out and --data-out name one file (s.json)"), (res.returncode, rep)
        assert rep["not_written"] == ["s.json"] and "a name of its own" in rep["what_to_do"] and not (tmp / "s.json").exists(), rep
        # the name of a file the command reads: the answers, the data, the decisions (there yet or not)
        for flag, name in (("--out", "TEST_model_inputs.json"), ("--data-out", "data.json"), ("--out", "TEST_model_inputs.decisions.json")):
            other = "--data-out" if flag == "--out" else "--out"
            res = run(spec + [flag, name, other, "x.json"], tmp)
            rep = json.loads(res.stdout)
            assert res.returncode == 2 and rep["error"] == f"{name} would be written over a file the command reads, so nothing was written", (name, rep)
            assert not (tmp / "x.json").exists() and not (tmp / "TEST_model_inputs.decisions.json").exists(), name
        res = run(["resolve", "TEST_model_inputs.json", "data.json", "--out", "TEST_model_inputs.json"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and rep["error"].startswith("TEST_model_inputs.json would be written over a file the command reads"), (res.returncode, rep)
        assert (tmp / "TEST_model_inputs.json").read_text(encoding="utf-8") == answers and len((tmp / "data.json").read_text(encoding="utf-8")) > 1000


def test_a_name_that_cannot_be_written_leaves_both_files_as_they_were():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        spec = _folder(tmp)
        (tmp / "s.json").write_text("{}", encoding="utf-8")                      # a spec left by an earlier run
        # a name too long for a file anywhere, and on Windows the characters a file name cannot hold
        for bad in ["m" * 300 + ".json"] + (["m*.json", "m?.json"] if os.name == "nt" else []):
            for args in (["--out", "s.json", "--data-out", bad], ["--out", bad, "--data-out", "s.json"],
                         ["--out", "made/here/s.json", "--data-out", "made/there/" + bad]):
                res = run(spec + args, tmp)
                rep = json.loads(res.stdout)
                assert res.returncode == 1 and rep["error"] == "spec stopped on an error and did not finish", (bad[:12], args[1][:12], res.returncode, rep)
                assert rep["not_written"] == [args[1], args[3]] and "wrote" not in rep, (bad[:12], rep)
                assert ".tmp" not in rep["python"] and bad[:12] in rep["python"], rep["python"][:200]      # the file asked for is the one named
                assert (tmp / "s.json").read_text(encoding="utf-8") == "{}"                                  # neither file was replaced
                assert sorted(p.name for p in tmp.iterdir()) == ["TEST_model_inputs.json", "data.json", "s.json"], sorted(p.name for p in tmp.iterdir())
        if os.name == "nt":
            # a device's name, and a drive that is not there: each said as what it is, before anything is written
            for device in ("NUL", "AUX", "aux", "PRN", "COM1", "LPT1", "CON"):
                res = run(spec + ["--out", "s.json", "--data-out", device], tmp)
                rep = json.loads(res.stdout)
                assert res.returncode == 1 and rep["python"].startswith("PermissionError") and "stands for a device" in rep["python"], (device, res.returncode, rep)
                assert rep["at"].endswith(", in _can_write") and (tmp / "s.json").read_text(encoding="utf-8") == "{}", (device, rep)
                assert sorted(p.name for p in tmp.iterdir()) == ["TEST_model_inputs.json", "data.json", "s.json"], (device, sorted(p.name for p in tmp.iterdir()))
            free = next((c for c in "QRSTUVWXYZ" if not os.path.exists(c + ":\\")), None)
            for path in ([f"{free}:/nope/m.json", f"{free}:m.json"] if free else []):
                res = run(spec + ["--out", "s.json", "--data-out", path], tmp)
                rep = json.loads(res.stdout)
                assert res.returncode == 1 and rep["python"].startswith("FileNotFoundError"), (path, res.returncode, rep)
                assert "the drive or the folder this path starts from is not there" in rep["python"] and "a file has this name" not in rep["python"], rep
                assert rep["not_written"] == ["s.json", path] and (tmp / "s.json").read_text(encoding="utf-8") == "{}", rep
        # with names that can be written, both are, and no stand-in is left beside them
        res = run(spec + ["--out", "s.json", "--data-out", "m.json"], tmp)
        assert res.returncode == 0 and json.loads(res.stdout)["wrote"] == ["s.json", "m.json"], (res.returncode, res.stderr[-600:])
        assert sorted(p.name for p in tmp.iterdir()) == ["TEST_model_inputs.json", "data.json", "m.json", "s.json"]
        assert len((tmp / "s.json").read_text(encoding="utf-8")) > 1000 and len((tmp / "m.json").read_text(encoding="utf-8")) > 1000


def test_a_file_given_where_the_answers_go_is_told_by_what_it_is():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        spec = _folder(tmp, {"notes": ["one"]})
        out = ["--out", "spec.json", "--data-out", "md.json"]
        assert run(["resolve", "TEST_model_inputs.json", "data.json"], tmp).returncode == 0
        assert run(["inputs", "data.json", "--state-only", "--out", "other.json"], tmp).returncode == 0          # writes other.page.json
        (tmp / "mine.json").write_text(json.dumps({"setup": {"units": "mm"}, "drivers": {"d1": {"drop": True}}}), encoding="utf-8")
        for name, said, does in (("TEST_model_inputs.decisions.json", "is a decisions file, not the answers file the page wrote", "--decisions"),
                                 ("mine.json", "is a decisions file, not the answers file the page wrote", "--decisions"),      # known by what it holds
                                 ("other.page.json", "is the page's saved state, not its answers", "when Done is pressed")):
            for command in (["resolve"], ["spec"] + out):
                res = run(command[:1] + [name, "data.json"] + command[1:], tmp)
                rep = json.loads(res.stdout)
                assert res.returncode == 2 and rep["error"] == f"{name} {said}, so nothing was read from it", (name, command[0], res.returncode, rep)
                assert does in rep["what_to_do"] and ("not_written" in rep) == (command[0] == "spec"), (name, command[0], rep)
        # the file resolve wrote is one spec reads, and one resolve does not
        res = run(["resolve", "TEST_model_inputs.resolved.json", "data.json"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and rep["error"].startswith("TEST_model_inputs.resolved.json holds model inputs already put together (the file "
                                                               "resolve writes, which spec reads), not the answers file"), rep
        assert "it writes this file again" in rep["what_to_do"] and not (tmp / "TEST_model_inputs.resolved.resolved.json").exists(), rep
        assert run(["spec", "TEST_model_inputs.resolved.json", "data.json"] + out, tmp).returncode == 0
        assert not (tmp / "mine.resolved.json").exists() and not (tmp / "other.page.resolved.json").exists()


def test_the_file_resolve_writes_carries_the_open_items_that_block_the_build():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        _folder(tmp, {"weights": {"Upside": 0.5}})
        on_resolved = ["spec", "TEST_model_inputs.resolved.json", "data.json", "--out", "spec.json", "--data-out", "md.json"]
        res = run(["resolve", "TEST_model_inputs.json", "data.json"], tmp)
        assert res.returncode == 0 and json.loads(res.stdout)["blocking"] == ["dec:names"], (res.returncode, res.stdout[-400:])
        held = json.loads((tmp / "TEST_model_inputs.resolved.json").read_text(encoding="utf-8"))["blocking"]
        assert [i["id"] for i in held] == ["dec:names"] and "no case is called Upside" in held[0]["text"] and held[0]["needs"], held
        # spec does not build from that file past them, and says of them what it says when given the answers
        res = run(on_resolved, tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and rep["error"].startswith("open items block the build: resolve wrote TEST_model_inputs.resolved.json"), (res.returncode, rep)
        assert rep["blocking"] == ["dec:names"] and rep["items"] == held and rep["not_written"] == ["spec.json", "md.json"], rep
        assert not (tmp / "spec.json").exists()
        # settled, the file says that nothing blocks, and builds the spec the answers build
        (tmp / "TEST_model_inputs.decisions.json").write_text(json.dumps({}), encoding="utf-8")
        assert run(["resolve", "TEST_model_inputs.json", "data.json"], tmp).returncode == 0
        resolved = json.loads((tmp / "TEST_model_inputs.resolved.json").read_text(encoding="utf-8"))
        assert resolved["blocking"] == []
        assert run(on_resolved, tmp).returncode == 0
        first = (tmp / "spec.json").read_text(encoding="utf-8")
        assert '"blocking"' not in first                                           # the key is the file's own, not a part of the inputs
        # a file written before the key was kept builds as it did
        del resolved["blocking"]
        (tmp / "TEST_model_inputs.resolved.json").write_text(json.dumps(resolved, indent=1), encoding="utf-8")
        assert run(on_resolved, tmp).returncode == 0 and (tmp / "spec.json").read_text(encoding="utf-8") == first


def test_a_file_that_is_not_json_is_named_with_what_to_do():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        _folder(tmp, {"notes": ["one"]})
        (tmp / "broken.json").write_text("{not json", encoding="utf-8")
        out = ["--out", "s.json", "--data-out", "m.json"]
        for args in (["resolve", "TEST_model_inputs.json", "broken.json"], ["spec", "TEST_model_inputs.json", "broken.json"] + out,
                     ["resolve", "broken.json", "data.json"], ["spec", "broken.json", "data.json"] + out, ["lines", "broken.json"], ["notes", "broken.json"]):
            res = run(args, tmp)
            rep = json.loads(res.stdout)
            assert res.returncode == 1 and rep["python"].startswith("ValueError: broken.json cannot be read as JSON: "), (args[0], res.returncode, rep)
            assert rep["at"].endswith(", in _load") and ("not_written" in rep) == (args[0] == "spec"), (args[0], rep)
            # the advice is about that file, whatever stands beside the answers
            assert rep["what_to_do"].startswith("put right what the error names in broken.json") and "decisions" not in rep["what_to_do"], (args[0], rep)
        # NaN, Infinity and a number too large to be one are not figures: the file that holds one is named
        for body, words in (('{"setup": {"fiscal_year_end_month": NaN}}', "NaN is not a figure"),
                            ('{"setup": {"fx_rate": -Infinity}}', "-Infinity is not a figure"),
                            ('{"setup": {"fx_rate": 1e999}}', "the number 1e999 is too large to be a figure")):
            (tmp / "TEST_model_inputs.decisions.json").write_text(body, encoding="utf-8")
            res = run(["resolve", "TEST_model_inputs.json", "data.json"], tmp)
            rep = json.loads(res.stdout)
            assert res.returncode == 1 and rep["python"] == f"ValueError: TEST_model_inputs.decisions.json cannot be read as JSON: {words}", rep
        # a file saved with a byte order mark in front is read like any other
        (tmp / "TEST_model_inputs.decisions.json").write_bytes(b"\xef\xbb\xbf" + json.dumps({"notes": ["one"]}).encode("utf-8"))
        res = run(["resolve", "TEST_model_inputs.json", "data.json"], tmp)
        assert res.returncode == 0 and json.loads(res.stdout)["blocking"] == [], (res.returncode, res.stdout[-300:], res.stderr[-300:])


def test_a_command_that_stops_always_says_what_to_do():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        spec = _folder(tmp)
        (tmp / "list.json").write_text("[1, 2]", encoding="utf-8")
        # a spec whose formula names a line the model does not have: the build is what stops on it
        assert run(spec + ["--out", "s.json", "--data-out", "m.json"], tmp).returncode == 0
        made = json.loads((tmp / "s.json").read_text(encoding="utf-8"))
        next(b["line"] for b in made["sheets"]["Revenue Build"]["blocks"] if "line" in b and b["line"]["id"] == "total_rev")["dsl"] = "={no_such_line}"
        (tmp / "typo.json").write_text(json.dumps(made), encoding="utf-8")
        for args, first in ((["lines", "list.json", "revenue"], "the Python error says what the command stopped on"),
                            (["build", "typo.json", "m.json", "--out", "m.xlsx"], "the Python error names what the workbook build stopped on"),
                            (["verify", "no_such_model.xlsx", "--no-recalc"], "the file the error names could not be opened or written")):
            res = run(args, tmp)
            rep = json.loads(res.stdout)
            assert res.returncode == 1 and rep["error"] == f"{args[0]} stopped on an error and did not finish", (args, res.returncode, rep)
            assert rep["what_to_do"].startswith(first) and rep["python"] and rep["at"], (args, rep)
        res = run(["inputs", "data.json", "--state-only", "--out", "no_such_folder/x.json"], tmp)
        assert res.returncode == 1 and json.loads(res.stdout)["what_to_do"].startswith("make the folder"), res.stdout


def test_build_takes_the_two_files_spec_wrote_and_names_a_file_that_is_not_json():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        spec = _folder(tmp)
        assert run(spec + ["--out", "s.json", "--data-out", "m.json"], tmp).returncode == 0
        (tmp / "empty.json").write_text("{}", encoding="utf-8")
        (tmp / "broken.json").write_text("{not json", encoding="utf-8")
        (tmp / "nan.json").write_text('{"sheets": {}, "x": NaN}', encoding="utf-8")
        # a first file that is not a spec, and the data file parse wrote given as the model's data: refused, and nothing is built
        for args, words in ((["build", "empty.json", "m.json"], "empty.json is not a model spec: it does not hold the sheets that spec writes"),
                            (["build", "TEST_model_inputs.json", "m.json"], "TEST_model_inputs.json is not a model spec"),
                            (["build", "s.json", "data.json"], "data.json is not the model's data that spec writes (it is the data file parse wrote)")):
            res = run(args + ["--out", "x.xlsx"], tmp)
            rep = json.loads(res.stdout)
            assert res.returncode == 2 and rep["error"].startswith(words) and "the two files spec wrote" in rep["what_to_do"], (args, res.returncode, rep)
            assert not (tmp / "x.xlsx").exists(), args
        # a file that cannot be read as JSON is named by build and by verify as by the other commands
        for args in (["build", "broken.json", "m.json", "--out", "x.xlsx"], ["build", "s.json", "broken.json", "--out", "x.xlsx"],
                     ["build", "nan.json", "m.json", "--out", "x.xlsx"], ["verify", "x.xlsx", "broken.json", "--no-recalc"]):
            res = run(args, tmp)
            rep = json.loads(res.stdout)
            name = "nan.json" if "nan.json" in args else "broken.json"
            assert res.returncode == 1 and rep["python"].startswith(f"ValueError: {name} cannot be read as JSON: "), (args, res.returncode, rep)
            assert rep["what_to_do"].startswith(f"put right what the error names in {name}") and rep["at"].endswith(", in _load"), (args, rep)
            assert not (tmp / "x.xlsx").exists(), args
        # the notes go beside a model: one that is not there is said, and no notes are written
        res = run(["notes", "s.json", "no_such_model.xlsx", "--date", "2026-12-01"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and rep["error"] == "no_such_model.xlsx is not there, so the notes were not written", (res.returncode, rep)
        assert "leave the model out and name the PDF with --out" in rep["what_to_do"] and not list(tmp.glob("*.pdf")), rep
        # a second file that holds none of the history the spec reads is another file; with no second file there is no history
        for other in ("s.json", "TEST_model_inputs.json"):
            res = run(["build", "s.json", other, "--out", "x.xlsx"], tmp)
            rep = json.loads(res.stdout)
            assert res.returncode == 2 and rep["error"] == (f"{other} holds none of the history the spec reads, so it is not the model's data "
                                                            "that spec writes and nothing was built from it"), (other, res.returncode, rep)
            assert "the two files spec wrote" in rep["what_to_do"] and not (tmp / "x.xlsx").exists(), rep
        res = run(["build", "s.json", "--out", "x.xlsx"], tmp)
        assert res.returncode == 2 and json.loads(res.stdout) == {
            "error": "build was not given model_data.json, which holds the history the spec reads, so nothing was built",
            "what_to_do": "run it as: build spec.json model_data.json --out model.xlsx"}, (res.returncode, res.stdout)
        assert not (tmp / "x.xlsx").exists() and not list(tmp.glob("*.map.json"))
        # the two files spec wrote build
        res = run(["build", "s.json", "m.json", "--out", "x.xlsx"], tmp)
        assert res.returncode == 0 and (tmp / "x.xlsx").exists(), res.stderr[-600:]


def test_resolve_and_build_check_the_place_they_write_to():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        spec = _folder(tmp)
        assert run(spec + ["--out", "s.json", "--data-out", "m.json"], tmp).returncode == 0
        (tmp / "taken").mkdir()
        before = sorted(p.name for p in tmp.iterdir())
        # a folder where the file would go, and on Windows a device's name: said before anything is written
        for name, error in [("taken", "IsADirectoryError")] + ([("NUL", "PermissionError"), ("aux", "PermissionError")] if os.name == "nt" else []):
            for args in (["resolve", "TEST_model_inputs.json", "data.json", "--out", name], ["build", "s.json", "m.json", "--out", name]):
                res = run(args, tmp)
                rep = json.loads(res.stdout)
                assert res.returncode == 1 and rep["python"].startswith(error) and rep["at"].endswith(", in _can_write"), (args, res.returncode, rep)
                assert rep["what_to_do"].startswith("the file the error names could not be opened or written"), (args, rep)
                assert sorted(p.name for p in tmp.iterdir()) == before, (args, sorted(p.name for p in tmp.iterdir()))
        # a name too long for a file is said as that, not as a file that is not there
        for args in (["resolve", "TEST_model_inputs.json", "data.json", "--out", "r" * 300 + ".json"], ["build", "s.json", "m.json", "--out", "x" * 300 + ".xlsx"]):
            res = run(args, tmp)
            rep = json.loads(res.stdout)
            assert res.returncode == 1 and rep["python"].startswith("OSError") and "this name is too long for a file" in rep["python"], (args[0], res.returncode, rep)
            assert rep["at"].endswith(", in _can_write") and sorted(p.name for p in tmp.iterdir()) == before, (args[0], rep)
        # build writes a map of the workbook's rows beside it: its place is checked with the workbook's, so a workbook
        # that is there is not replaced by one without its map
        (tmp / "x.xlsx").write_text("an earlier workbook", encoding="utf-8")
        (tmp / "x.map.json").mkdir()
        res = run(["build", "s.json", "m.json", "--out", "x.xlsx"], tmp)
        rep = json.loads(res.stdout)
        assert res.returncode == 1 and rep["python"].startswith("IsADirectoryError") and "x.map.json" in rep["python"], (res.returncode, rep)
        assert rep["at"].endswith(", in _can_write") and (tmp / "x.xlsx").read_text(encoding="utf-8") == "an earlier workbook", rep
        # and neither is written over a file the command reads: the spec, the model's data
        spec_text, data_text = (tmp / "s.json").read_text(encoding="utf-8"), (tmp / "m.json").read_text(encoding="utf-8")
        (tmp / "y.map.json").write_text(data_text, encoding="utf-8")
        for args, over in ((["build", "s.json", "m.json", "--out", "s.json"], "s.json"), (["build", "s.json", "m.json", "--out", "./m.json"], "m.json"),
                           (["build", "s.json", "y.map.json", "--out", "y.xlsx"], "y.map.json")):
            res = run(args, tmp)
            rep = json.loads(res.stdout)
            assert res.returncode == 2 and rep["error"] == f"{over} would be written over a file the command reads, so nothing was built", (args, res.returncode, rep)
            assert "a name of its own" in rep["what_to_do"] and not (tmp / "y.xlsx").exists(), (args, rep)
            assert (tmp / "s.json").read_text(encoding="utf-8") == spec_text and (tmp / "m.json").read_text(encoding="utf-8") == data_text, args
            assert (tmp / "y.map.json").read_text(encoding="utf-8") == data_text, args
        # with a place of its own for each, the workbook and its map are written
        res = run(["build", "s.json", "m.json", "--out", "made/z.xlsx"], tmp)
        assert res.returncode == 0 and (tmp / "made" / "z.xlsx").exists() and (tmp / "made" / "z.map.json").exists(), (res.returncode, res.stderr[-400:])


def test_notes_verify_and_cases_want_a_spec_and_notes_a_model_that_is_a_workbook():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        spec = _folder(tmp)
        assert run(spec + ["--out", "s.json", "--data-out", "m.json"], tmp).returncode == 0
        (tmp / "words.xlsx").write_text("not a workbook", encoding="utf-8")
        (tmp / "sub").mkdir()
        before = sorted(p.name for p in tmp.iterdir())
        # a file that is not a spec is said by what it lacks, before anything is opened (Excel cannot be started from here)
        for args, name, done in ((["notes", "m.json"], "m.json", "the notes were not written"),
                                 (["notes", "data.json", "words.xlsx"], "data.json", "the notes were not written"),
                                 (["verify", "words.xlsx", "m.json", "--no-recalc"], "m.json", "nothing was checked"),
                                 (["cases", "words.xlsx", "m.json"], "m.json", "nothing was done")):
            res = run(args, tmp, block=("win32com", "pythoncom"))
            rep = json.loads(res.stdout)
            assert res.returncode == 2 and rep["error"] == f"{name} is not a model spec: it does not hold the sheets that spec writes, so {done}", (
                args, res.returncode, rep)
            assert "the spec that spec wrote" in rep["what_to_do"] and not res.stderr.strip(), (args, rep, res.stderr[-300:])
        # the model the notes go beside: a folder, a file that is not a workbook
        for model, why in (("sub", "sub is a folder, not a workbook"), (".", ". is a folder, not a workbook"), ("words.xlsx", "words.xlsx is not a workbook")):
            res = run(["notes", "s.json", model, "--date", "2026-12-01"], tmp)
            rep = json.loads(res.stdout)
            assert res.returncode == 2 and rep["error"] == f"{why}, so the notes were not written", (model, res.returncode, rep)
            assert "give the model that build wrote" in rep["what_to_do"], rep
        assert sorted(p.name for p in tmp.iterdir()) == before and not list(tmp.rglob("*.pdf"))


def test_a_command_given_too_few_files_says_which_and_how_it_is_run():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        _folder(tmp)
        for args, missing, usage in (
                (["resolve", "TEST_model_inputs.json"], "data.json", "resolve <answers.json> data.json [--decisions d.json] [--out resolved.json]"),
                (["resolve"], "<answers.json> and data.json", "resolve <answers.json> data.json [--decisions d.json] [--out resolved.json]"),
                (["spec", "TEST_model_inputs.json", "--out", "s.json", "--data-out", "m.json"], "data.json",
                 "spec <answers.json | resolved.json | inputs.xlsx> data.json [--decisions d.json] --out spec.json --data-out model_data.json"),
                (["build", "--out", "m.xlsx"], "spec.json", "build spec.json model_data.json --out model.xlsx"),
                (["verify", "--no-recalc"], "model.xlsx", "verify model.xlsx [spec.json] [--no-recalc]"),
                (["cases", "m.xlsx"], "spec.json", "cases model.xlsx spec.json"),
                (["lines"], "data.json", "lines data.json [words...]"),
                (["inputs", "--state-only"], "data.json",
                 "inputs data.json [--out <TICKER>_model_inputs.json] [--set key=value ...] [--from old_inputs.xlsx] [--restart] "
                 "[--no-open] [--port N] [--idle-minutes N] [--state-only] [--keep-decisions]"),
                (["inputs1", "--out", "w.xlsx"], "data.json", "inputs1 data.json [--out model_inputs.xlsx] [--set key=value ...]"),
                (["inputs2", "w.xlsx"], "data.json", "inputs2 inputs.xlsx data.json"),
                (["parse", "--out", "d.json"], "<files...>", "parse <files...> --out data.json"),
                (["snapshot", "m.xlsx"], '"Sheet!A1:T60" and out.png', 'snapshot model.xlsx "Sheet!A1:T60" out.png')):
            res = run(args, tmp)
            rep = json.loads(res.stdout)                                         # one JSON object, and nothing else is done
            assert res.returncode == 2 and not res.stderr.strip(), (args, res.returncode, res.stderr[-300:])
            assert rep == {"error": f"{args[0]} was not given {missing}, so nothing was done", "what_to_do": "run it as: " + usage}, (args, rep)
        assert sorted(p.name for p in tmp.iterdir()) == ["TEST_model_inputs.json", "data.json"]


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok", name)
    print("all passed")
