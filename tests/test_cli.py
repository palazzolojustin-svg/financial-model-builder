"""The command line from a folder that is not the skill's own: `doctor` before any package is
installed, the page's starting state without the page, and the build commands end to end on the
small made-up company (no Excel, no browser).

Run: python tests/test_cli.py   (or pytest)
"""
import contextlib
import io
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import small_company as C  # noqa: E402

SKILL = Path(__file__).resolve().parents[1]
CLI = SKILL / "scripts" / "fmb_cli.py"


def run(args, cwd, block=()):
    """The command line run in `cwd`, with the named packages made impossible to import."""
    code = ("import sys, runpy\n"
            f"for m in {list(block)!r}:\n    sys.modules[m] = None\n"
            f"sys.argv = {[str(CLI)] + [str(a) for a in args]!r}\n"
            f"runpy.run_path({str(CLI)!r}, run_name='__main__')\n")
    return subprocess.run([sys.executable, "-X", "utf8", "-c", code], cwd=str(cwd), capture_output=True, text=True, encoding="utf-8", errors="replace")


def test_doctor_runs_before_any_package_is_installed():
    with tempfile.TemporaryDirectory() as tmp:
        res = run(["doctor"], tmp, block=("openpyxl", "xlrd", "win32com", "pythoncom", "pypdfium2"))
    assert res.returncode == 0, res.stderr[-800:]
    rep = json.loads(res.stdout)
    assert rep["openpyxl"] is False and rep["xlrd"] is False and rep["can_build"] is False and rep["can_verify_in_excel"] is False
    assert rep["install"].startswith("python -m pip install --user openpyxl xlrd"), rep["install"]
    assert Path(rep["skill"]) == SKILL                                           # where the skill sits, for the commands that follow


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
        (tmp / "TEST_model_inputs.decisions.json").write_text(json.dumps({"weights": {"Base": 0.5}}), encoding="utf-8")
        res = run(["spec", "TEST_model_inputs.json", "data.json", "--out", "spec.json", "--data-out", "model_data.json"], tmp)
        assert res.returncode == 0 and (tmp / "spec.json").exists(), res.stderr[-800:]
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
        assert "wrote T_\\u2265_spec.json" in out, out[:200]


def test_a_decisions_file_that_cannot_be_read_says_where_to_look():
    sys.path.insert(0, str(SKILL / "scripts"))
    import fmb_cli
    from fmb import inputs_page
    data = C.company()
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        (tmp / "a.json").write_text(json.dumps({"answers": C.answers(data)}), encoding="utf-8")
        (tmp / "a.decisions.json").write_text(json.dumps({"notes": ["one"]}), encoding="utf-8")
        real, out, raised = inputs_page.resolve, io.StringIO(), False

        def broken(*args, **kwargs):
            raise AttributeError("'str' object has no attribute 'get'")

        inputs_page.resolve = broken
        try:
            with contextlib.redirect_stdout(out):
                try:
                    fmb_cli._resolve(str(tmp / "a.json"), data)
                except AttributeError:
                    raised = True                                                # the Python error still ends the command
        finally:
            inputs_page.resolve = real
    rep = json.loads(out.getvalue())
    assert raised and "decisions file" in rep["error"] and rep["python"].startswith("AttributeError") and "a.decisions.json" in rep["what_to_do"], rep


if __name__ == "__main__":
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok", name)
    print("all passed")
