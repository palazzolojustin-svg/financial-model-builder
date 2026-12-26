"""The picture of a tab without Excel: what is handed to LibreOffice, and what is said when it is not there.
LibreOffice itself is a stand-in here.

Run: python tests/test_snapshot.py   (or pytest)
"""
import importlib.util
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from fmb import pdf_notes, snapshot as SN  # noqa: E402

os.environ["FMB_ENGINE"] = "python"                       # as on a computer without Excel
CLI = Path(__file__).resolve().parents[1] / "scripts" / "fmb_cli.py"


def model(folder, results=True):
    from fmb.sheet_session import SheetSession
    path = Path(folder) / "model.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Tearsheet"
    ws["A1"], ws["B1"], ws["B2"], ws["B3"] = "Price", 12.5, "='Other Tab'!A1*2", "=1/0"
    ws["B2"].font = Font(bold=True)
    ws.conditional_formatting.add("B1:B3", CellIsRule(operator="greaterThan", formula=["10"], font=Font(color="FF0000")))
    wb.create_sheet("Other Tab")["A1"] = 21
    wb.save(path)
    if results:
        with SheetSession(str(path)) as xl:
            xl.save()
    return path


def with_office(run, fn, office="/usr/bin/soffice"):
    kept = shutil.which, subprocess.run
    shutil.which, subprocess.run = lambda name, *a, **k: office, run
    try:
        return fn()
    finally:
        shutil.which, subprocess.run = kept


def test_the_page_is_handed_over_as_figures_on_one_landscape_page():
    seen = {}

    def office(cmd, **kw):
        seen["cmd"], seen["kw"] = cmd, kw
        folder = Path(cmd[cmd.index("--outdir") + 1])
        seen["book"] = load_workbook(cmd[-1])
        pdf_notes.write_pdf(str(folder / (Path(cmd[-1]).stem + ".pdf")), {"title": "x", "blocks": [{"type": "h1", "text": "A page"}]})
        return subprocess.CompletedProcess(cmd, 0, "", "")

    with tempfile.TemporaryDirectory() as t:
        path = model(t)
        was, out = path.read_bytes(), Path(t) / "ts.png"
        if importlib.util.find_spec("pypdfium2") is None or importlib.util.find_spec("PIL") is None:
            pdf = with_office(office, lambda: SN._pdf_from_libreoffice(str(path), "Tearsheet", "A1:B3", t))
            assert Path(pdf).is_file()
        else:
            assert with_office(office, lambda: SN.snapshot(str(path), "'Tearsheet'!A1:B3", str(out))) == str(out.resolve())
            assert out.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"
            assert not Path(seen["cmd"][-1]).exists()                                    # the scratch copy is gone
        assert path.read_bytes() == was
    cmd, wb = seen["cmd"], seen["book"]
    assert cmd[0] == "/usr/bin/soffice" and "--headless" in cmd and cmd[cmd.index("--convert-to") + 1] == "pdf"
    assert any(a.startswith("-env:UserInstallation=file:///") for a in cmd), cmd            # a profile of its own
    assert seen["kw"].get("timeout") and seen["kw"].get("stdin") == subprocess.DEVNULL
    assert wb.sheetnames == ["Tearsheet"]
    ws = wb["Tearsheet"]
    assert [ws["B1"].value, ws["B2"].value, ws["B3"].value] == [12.5, 42, "#DIV/0!"]          # results, not formulas
    assert ws["B2"].font.b and len(ws.conditional_formatting) == 1
    assert ws.page_setup.orientation == "landscape" and ws.sheet_properties.pageSetUpPr.fitToPage
    assert ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 1 and "$A$1:$B$3" in str(ws.print_area)


def test_what_stops_it_is_said():
    failed = lambda cmd, **kw: subprocess.CompletedProcess(cmd, 77, "", "no display")
    with tempfile.TemporaryDirectory() as t:
        path = model(t)
        blank = model(tempfile.mkdtemp(dir=t), results=False)
        ready, SN.missing_for_a_picture = SN.missing_for_a_picture, lambda: [] if shutil.which("soffice") else [SN.SOFFICE_INSTALL]     # the packages are there
        for want, office, run, book, ref in (("apt-get install", None, failed, path, "Tearsheet!A1:B3"), ("no display", "/usr/bin/soffice", failed, path, "Tearsheet!A1:B3"),
                                             ("no sheet 'DCF'", "/usr/bin/soffice", failed, path, "DCF!A1:B3"), ("no results yet", "/usr/bin/soffice", failed, blank, "Tearsheet!A1:B3")):
            try:
                with_office(run, lambda: SN.snapshot(str(book), ref, str(Path(t) / "x.png")), office)
                raise AssertionError(want + " was not said")
            except (RuntimeError, ValueError) as e:
                assert want in str(e), e
        SN.missing_for_a_picture = ready
        assert not (Path(t) / "x.png").exists()


def test_a_missing_package_is_named_before_libreoffice_is_started():
    """pypdfium2 reads the page and Pillow writes the picture; neither brings the other."""
    def started(cmd, **kw):
        raise AssertionError("LibreOffice was started")

    find = importlib.util.find_spec
    with tempfile.TemporaryDirectory() as t:
        path = model(t)
        for gone, line in ((("PIL",), "--break-system-packages pillow"), (("pypdfium2",), "--break-system-packages pypdfium2"),
                           (("PIL", "pypdfium2"), "--break-system-packages pypdfium2 pillow")):
            importlib.util.find_spec = lambda name, *a: None if name in gone else object() if name in ("PIL", "pypdfium2") else find(name, *a)
            try:
                with_office(started, lambda: SN.snapshot(str(path), "Tearsheet!A1:B3", str(Path(t) / "x.png")))
                raise AssertionError("the missing package was not said")
            except SN.NoOffice as e:
                assert str(e).endswith(line) and "apt-get" not in str(e), e
            finally:
                importlib.util.find_spec = find


def test_the_command_without_libreoffice():
    with tempfile.TemporaryDirectory() as t:
        path = model(t)
        env = dict(os.environ, PATH=str(Path(sys.executable).parent), FMB_ENGINE="python")
        res = subprocess.run([sys.executable, "-X", "utf8", str(CLI), "snapshot", str(path), "Tearsheet!A1:B3", str(Path(t) / "x.png")], capture_output=True, text=True,
                             encoding="utf-8", env=env)
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and "apt-get update && apt-get install -y --no-install-recommends libreoffice-calc" in rep["error"], (res.returncode, res.stdout)


if __name__ == "__main__":
    failed = 0
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            try:
                fn()
                print("ok  ", name)
            except AssertionError as e:
                failed += 1
                print("FAIL", name, e)
    print(f"{failed} failed" if failed else "all passed")
    sys.exit(1 if failed else 0)
