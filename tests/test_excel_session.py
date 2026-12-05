"""The Excel session's handling of the file, tested without Excel: the copy it works on and what goes back."""
import ctypes
import os
import stat
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "scripts"))

from openpyxl import Workbook, load_workbook  # noqa: E402

from fmb import excel  # noqa: E402
from fmb import verify as V  # noqa: E402
from fmb.excel import ExcelSession  # noqa: E402

RECORDED = (b'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            b'<mc:Choice Requires="x15"><x15ac:absPath url="C:\\Users\\someone\\AppData\\Local\\Temp\\tmpab12cd\\" '
            b'xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/></mc:Choice></mc:AlternateContent>')


def _book(path, value):
    wb = Workbook()
    wb.active["A1"] = value
    wb.save(path)


def _a1(path):
    wb = load_workbook(path)
    try:
        return wb.active["A1"].value
    finally:
        wb.close()


def test_the_session_works_on_a_copy_and_a_saved_copy_takes_the_place_of_the_original():
    with tempfile.TemporaryDirectory() as t:
        model = Path(t) / "T model 2026.xlsx"                    # a space in the name, as folders and files often have
        _book(model, "as built")
        s = ExcelSession(str(model))
        s._private_copy()
        work = Path(s.work)
        assert work.name == model.name and work.parent != model.parent and work.exists(), work
        assert Path(tempfile.gettempdir()).resolve() in work.resolve().parents          # outside the working folder
        _book(work, "as Excel saved it")                         # stands in for Excel saving the copy
        # what Excel records on a save: the folder it saved in
        assert excel.rewrite_part(str(work), "xl/workbook.xml", lambda blob: blob.replace(b"<sheets>", RECORDED + b"<sheets>", 1))
        assert V.package_checks(str(work))["recorded_path"] is True
        assert _a1(model) == "as built"                          # nothing reaches the original while the session is open
        s._saved = True
        s.close()
        assert _a1(model) == "as Excel saved it"
        assert V.package_checks(str(model))["recorded_path"] is False                    # taken out before the copy went back
        assert not work.exists() and not work.parent.exists() and s.work == s.path
        assert [p.name for p in Path(t).iterdir()] == [model.name]                       # nothing else is left beside the model


def test_a_session_that_did_not_save_leaves_the_original_as_it_was():
    with tempfile.TemporaryDirectory() as t:
        model = Path(t) / "T_model.xlsx"
        _book(model, "as built")
        before = model.read_bytes()
        for read_only in (False, True):
            s = ExcelSession(str(model), read_only=read_only)
            s._private_copy()
            work = Path(s.work)
            assert work != model
            _book(work, "half-way through")                      # a session that stops before its save
            s.close()
            assert model.read_bytes() == before and not work.parent.exists()
        assert [p.name for p in Path(t).iterdir()] == [model.name]


def test_a_session_that_cannot_start_leaves_no_copy_behind():
    with tempfile.TemporaryDirectory() as t:
        model = Path(t) / "T_model.xlsx"
        _book(model, "as built")
        before = model.read_bytes()
        made = []
        real_find, real_popen, real_mkdtemp = excel.find_excel, excel.subprocess.Popen, excel.tempfile.mkdtemp

        def mkdtemp(*args, **kwargs):
            made.append(real_mkdtemp(*args, **kwargs))
            return made[-1]

        def no_start(*args, **kwargs):
            raise OSError("cannot start")

        excel.find_excel, excel.subprocess.Popen, excel.tempfile.mkdtemp = (lambda: "no-such-excel.exe"), no_start, mkdtemp
        try:
            try:
                with ExcelSession(str(model)):
                    raise AssertionError("the session started")
            except OSError as e:
                assert "cannot start" in str(e), str(e)
        finally:
            excel.find_excel, excel.subprocess.Popen, excel.tempfile.mkdtemp = real_find, real_popen, real_mkdtemp
        assert len(made) == 1 and not Path(made[0]).exists() and model.read_bytes() == before


def test_a_workbook_marked_read_only_is_copied_for_reading_and_said_for_saving():
    with tempfile.TemporaryDirectory() as t:
        model = Path(t) / "T_model.xlsx"
        _book(model, "as built")
        os.chmod(model, stat.S_IREAD)
        tries, excel.HELD_TRIES = excel.HELD_TRIES, 1
        try:
            r = ExcelSession(str(model), read_only=True)
            r._private_copy()
            work = Path(r.work)
            assert work != model and os.access(work, os.W_OK)                             # the copy itself can be written and removed
            r.close()
            assert not work.parent.exists()
            try:
                ExcelSession(str(model))._private_copy()
            except RuntimeError as e:
                assert "read-only" in str(e), str(e)
            else:
                raise AssertionError("a read-only workbook went through for saving")
        finally:
            excel.HELD_TRIES = tries
            os.chmod(model, stat.S_IWRITE | stat.S_IREAD)


def test_the_workbook_is_opened_where_it_is_when_that_is_asked_for():
    with tempfile.TemporaryDirectory() as t:
        model = Path(t) / "T_model.xlsx"
        _book(model, "as built")
        os.environ["FMB_EXCEL_IN_PLACE"] = "1"
        try:
            s = ExcelSession(str(model))
            s._private_copy()
            assert s.work == s.path and s._dir is None
            s.close()
        finally:
            del os.environ["FMB_EXCEL_IN_PLACE"]
        assert _a1(model) == "as built"


def test_only_a_workbook_goes_back_and_what_stops_it_is_said_in_words():
    with tempfile.TemporaryDirectory() as t:
        model = Path(t) / "T_model.xlsx"
        _book(model, "as built")
        before = model.read_bytes()
        for spoil in (lambda work: open(work, "wb").close(), lambda work: Path(work).write_bytes(b"garbage"), os.remove):
            s = ExcelSession(str(model))
            s._private_copy()
            work = Path(s.work)
            spoil(str(work))                                                     # a copy that is no workbook, or is gone
            s._saved = True
            try:
                s.close()
            except RuntimeError as e:
                assert "is not a workbook" in str(e) and "left as it was" in str(e), str(e)
            else:
                raise AssertionError("a copy that is not a workbook went back")
            assert model.read_bytes() == before and not work.parent.exists()
        real = excel.os.replace
        s = ExcelSession(str(model))
        s._private_copy()
        work = Path(s.work)
        _book(work, "as Excel saved it")
        s._saved = True

        def refuse(*args):
            raise OSError("the disk said no")

        excel.os.replace = refuse
        try:
            try:
                s.close()
            except RuntimeError as e:
                assert "could not be replaced" in str(e) and "the disk said no" in str(e), str(e)
            else:
                raise AssertionError("a failed replace went by unsaid")
        finally:
            excel.os.replace = real
        assert model.read_bytes() == before and not work.parent.exists()
        assert [p.name for p in Path(t).iterdir()] == [model.name]


def test_a_stop_while_the_copy_is_made_leaves_no_copy_behind():
    with tempfile.TemporaryDirectory() as t:
        model = Path(t) / "T_model.xlsx"
        _book(model, "as built")
        made = []
        real_find, real_copy, real_mkdtemp = excel.find_excel, excel.shutil.copyfile, excel.tempfile.mkdtemp

        def mkdtemp(*args, **kwargs):
            made.append(real_mkdtemp(*args, **kwargs))
            return made[-1]

        def stopped(*args, **kwargs):
            raise KeyboardInterrupt()

        excel.find_excel, excel.shutil.copyfile, excel.tempfile.mkdtemp = (lambda: "no-such-excel.exe"), stopped, mkdtemp
        try:
            try:
                with ExcelSession(str(model)):
                    raise AssertionError("the session started")
            except KeyboardInterrupt:
                pass
        finally:
            excel.find_excel, excel.shutil.copyfile, excel.tempfile.mkdtemp = real_find, real_copy, real_mkdtemp
        assert len(made) == 1 and not Path(made[0]).exists() and _a1(model) == "as built"


def test_a_workbook_that_is_not_there_is_said():
    with tempfile.TemporaryDirectory() as t:
        try:
            ExcelSession(str(Path(t) / "none.xlsx"))._private_copy()
        except RuntimeError as e:
            assert "there is no workbook" in str(e)
        else:
            raise AssertionError("a missing workbook went through")


def test_a_workbook_another_program_holds_is_said_before_excel_starts():
    if os.name != "nt":
        return
    from ctypes import wintypes
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    tries, excel.HELD_TRIES = excel.HELD_TRIES, 1
    try:
        with tempfile.TemporaryDirectory() as t:
            model = Path(t) / "T_model.xlsx"
            _book(model, "as built")
            # held the way a spreadsheet program holds an open workbook: others may read it, nobody may write it
            handle = k32.CreateFileW(str(model), 0x80000000, 0x00000001, None, 3, 0, None)
            assert handle and handle != wintypes.HANDLE(-1).value, ctypes.get_last_error()
            try:
                s = ExcelSession(str(model))
                try:
                    s._private_copy()
                except RuntimeError as e:
                    assert "open in another program" in str(e) and model.name in str(e), str(e)
                else:
                    raise AssertionError("a held workbook went through")
                assert s.work == s.path and s._dir is None                               # nothing was copied
                r = ExcelSession(str(model), read_only=True)                             # reading needs nothing put back
                r._private_copy()
                assert Path(r.work).exists() and r.work != r.path
                r.close()
            finally:
                k32.CloseHandle(handle)
            s = ExcelSession(str(model))                                                 # free again: the copy is made
            s._private_copy()
            assert s.work != s.path
            s.close()
    finally:
        excel.HELD_TRIES = tries


def test_a_copy_that_cannot_go_back_is_said_and_the_original_stays():
    if os.name != "nt":
        return
    from ctypes import wintypes
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    real_sleep = excel.time.sleep
    excel.time.sleep = lambda s: None                              # the waits are for a sync client; not needed here
    try:
        with tempfile.TemporaryDirectory() as t:
            model = Path(t) / "T_model.xlsx"
            _book(model, "as built")
            s = ExcelSession(str(model))
            s._private_copy()
            work = Path(s.work)
            _book(work, "as Excel saved it")
            s._saved = True
            handle = k32.CreateFileW(str(model), 0x80000000, 0x00000001, None, 3, 0, None)   # opened elsewhere while the session ran
            try:
                try:
                    s.close()
                except RuntimeError as e:
                    assert "could not be replaced" in str(e), str(e)
                else:
                    raise AssertionError("the copy went back over a held workbook")
            finally:
                k32.CloseHandle(handle)
            assert _a1(model) == "as built" and not work.parent.exists()
            assert [p.name for p in Path(t).iterdir()] == [model.name]                   # the staging file is gone too
    finally:
        excel.time.sleep = real_sleep


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok  ", name)
    print("all passed")
