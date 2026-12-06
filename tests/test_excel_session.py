"""The Excel session's handling of the file, tested without Excel: the copy it works on and what goes back, the
look at a starting Excel's windows, and what an Excel that had to be ended leaves in the list of documents to recover."""
import ctypes
import os
import stat
import sys
import tempfile
import types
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


try:
    import pywintypes
    _WindowError = pywintypes.error
except ImportError:                      # the window library is not installed: the system's own error stands in
    _WindowError = OSError


class _Gone(_WindowError):
    """What a call on a window raises once the window is no longer there."""


def _windows(table, listed_but_gone=(), closes_on_the_first_key=()):
    """Stand-ins for the three window modules over a table {handle: {"pid", "kind", "text", "visible", "children", "top"}}:
    (the modules by name, the messages sent, the handles that have closed)."""
    gui, proc, con = types.ModuleType("win32gui"), types.ModuleType("win32process"), types.ModuleType("win32con")
    con.WM_CLOSE, con.WM_KEYDOWN, con.WM_KEYUP, con.VK_RETURN = 0x10, 0x100, 0x101, 0x0D
    sent, closed = [], set()

    def window(h):
        if h not in table or h in closed:
            raise _Gone(1400, "PostMessage", "Invalid window handle.")
        return table[h]

    def enum_windows(each, extra):
        for h in [h for h, w in table.items() if w.get("top")] + list(listed_but_gone):
            each(h, extra)

    def enum_children(h, each, extra):
        for ch in window(h).get("children", []):
            each(ch, extra)

    def message(h, msg, w, l):
        window(h)
        sent.append((h, msg))
        if h in closes_on_the_first_key and msg == con.WM_KEYDOWN:
            closed.add(h)                                        # the dialog takes the key and closes: what follows finds no window

    gui.EnumWindows, gui.EnumChildWindows, gui.PostMessage, gui.SendMessage = enum_windows, enum_children, message, message
    gui.GetClassName = lambda h: window(h)["kind"]
    gui.GetWindowText = lambda h: window(h).get("text", "")
    gui.IsWindowVisible = lambda h: window(h).get("visible", True)
    proc.GetWindowThreadProcessId = lambda h: (1, window(h)["pid"])
    return {"win32gui": gui, "win32process": proc, "win32con": con}, sent, closed


def test_a_window_that_goes_away_while_the_dialogs_are_dismissed_does_not_stop_the_look():
    table = {10: {"top": True, "pid": 7, "kind": "NUIDialog", "children": [11]},             # the "recovered files" message
             11: {"pid": 7, "kind": "NetUIHWND"},
             20: {"top": True, "pid": 7, "kind": "#32770", "children": [21, 22]},
             21: {"pid": 7, "kind": "Button", "text": "&Help"},
             22: {"pid": 7, "kind": "Button", "text": "&OK"},
             30: {"top": True, "pid": 7, "kind": "XLMAIN", "children": [31, 32]},
             31: {"pid": 7, "kind": "EXCEL2"},
             32: {"pid": 7, "kind": "EXCEL7"},
             40: {"top": True, "pid": 9, "kind": "#32770", "children": [41]},                 # another program's dialog
             41: {"pid": 9, "kind": "Button", "text": "OK"},
             50: {"top": True, "pid": 7, "kind": "#32770", "visible": False, "children": [51]},
             51: {"pid": 7, "kind": "Button", "text": "OK"}}
    fakes, sent, closed = _windows(table, listed_but_gone=[60], closes_on_the_first_key=[10])
    real = {name: sys.modules.get(name) for name in fakes}
    sys.modules.update(fakes)
    try:
        # the message closes on the first key, so every later message to it finds no window: the dialogs are still counted and the look goes on
        assert excel._dismiss_startup_dialogs(7) == 2
        assert (22, 0x00F5) in sent and (10, 0x100) in sent, sent                             # OK clicked on the one, Enter sent to the other
        assert not [m for m in sent if m[0] in (21, 40, 41, 50, 51)], sent                    # not Help, not another program's, not a hidden one
        assert 10 in closed and excel._excel7_hwnd(7) == 32 and excel._excel7_hwnd(9) is None
        closed.add(20)
        assert excel._dismiss_startup_dialogs(7) == 0
        # a dialog whose buttons cannot be listed this time is left for the next look: not closed unseen, not counted
        closed.clear()
        del sent[:]
        listing = fakes["win32gui"].EnumChildWindows
        fakes["win32gui"].EnumChildWindows = lambda h, each, extra: (_ for _ in ()).throw(_Gone(5, "EnumChildWindows", "Access is denied."))
        assert excel._dismiss_startup_dialogs(7) == 1 and not [m for m in sent if m[0] in (20, 21, 22)], sent      # the message alone
        fakes["win32gui"].EnumChildWindows = listing
        # a list of windows that cannot be read at all is a look that found nothing, and the error is kept
        fakes["win32gui"].EnumWindows = lambda each, extra: (_ for _ in ()).throw(_Gone(5, "EnumWindows", "Access is denied."))
        assert excel._dismiss_startup_dialogs(7) == 0 and excel._excel7_hwnd(7) is None
        assert isinstance(excel._MISSED["last"], _Gone) and "Access is denied." in repr(excel._MISSED["last"]), excel._MISSED
        # a fault that is not a window's going (a name the library does not have) is not passed over
        fakes, sent, closed = _windows(table)
        del fakes["win32gui"].GetClassName
        sys.modules.update(fakes)
        for look in (excel._excel7_hwnd, excel._dismiss_startup_dialogs):
            try:
                look(7)
                raise AssertionError("a fault in the look went by unseen")
            except AttributeError:
                pass
    finally:
        for name, module in real.items():
            if module is None:
                sys.modules.pop(name, None)
            else:
                sys.modules[name] = module


def _drop_tree(winreg, path):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
            for sub in excel._under(k):
                _drop_tree(winreg, path + "\\" + sub)
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path)
    except OSError:
        pass


def test_an_excel_that_had_to_be_ended_is_taken_out_of_the_list_of_documents_to_recover():
    if os.name != "nt":
        assert excel.forget_recovery("/tmp/tmpab12cd34") == 0
        return
    import winreg
    base = "Software\\fmb-selftest-%d" % os.getpid()                 # a key of the test's own, made here and removed below
    folder = "C:\\Users\\someone\\AppData\\Local\\Temp\\tmpab12cd34"
    mine, other = folder.upper() + "\\T_model.xlsx", "C:\\Users\\someone\\AppData\\Local\\Temp\\tmpzz99yy88\\T_model.xlsx"

    def entry(version, name, value, kind=None):
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, f"{base}\\{version}\\Excel\\Resiliency\\DocumentRecovery\\{name}") as k:
            winreg.SetValueEx(k, name, 0, kind or (winreg.REG_BINARY if isinstance(value, bytes) else winreg.REG_SZ), value)

    def listed(version):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"{base}\\{version}\\Excel\\Resiliency\\DocumentRecovery") as k:
                return sorted(excel._under(k))
        except OSError:
            return None

    try:
        entry("16.0", "A1", b"\x04\x00\x00\x00" + mine.encode("utf-16-le") + b"\x00\x00")           # the session's copy, as Excel writes it
        entry("16.0", "B2", b"\x04\x00\x00\x00" + other.encode("utf-16-le") + b"\x00\x00")          # another session's
        entry("16.0", "C3", b"\x07" + mine.encode("utf-16-le"))                                       # the same path one byte along
        entry("16.0", "D4", mine)                                                                     # held as text
        entry("16.0", "E5", b"\x04\x00" + "C:\\work\\tmpab12cd34.xlsx".encode("utf-16-le"))            # a file of that name elsewhere: not the folder
        entry("15.0", "F6", mine.encode("utf-8"))                                                     # every version's list is read
        winreg.CreateKey(winreg.HKEY_CURRENT_USER, base + "\\Common").Close()                         # a key with no such list under it
        assert excel.forget_recovery("C:\\tmp") == 0                                                  # too short a name to tell a folder by
        assert excel.forget_recovery(folder, base=base + "\\none") == 0
        assert listed("16.0") == ["A1", "B2", "C3", "D4", "E5"]
        assert excel.forget_recovery(folder, base=base) == 4
        assert listed("16.0") == ["B2", "E5"] and listed("15.0") == [], (listed("16.0"), listed("15.0"))
        assert excel.forget_recovery(folder, base=base) == 0                                          # nothing of the session's is left
    finally:
        _drop_tree(winreg, base)
    assert listed("16.0") is None


class _Process:
    """An Excel that does not go when it is asked to."""
    pid = 7

    def __init__(self):
        self.ended = False

    def poll(self):
        return 0 if self.ended else None

    def kill(self):
        self.ended = True

    def wait(self, timeout=None):
        return 0


def test_a_start_that_times_out_names_the_last_window_call_that_failed():
    fakes, _, _ = _windows({})
    fakes["win32gui"].EnumWindows = lambda each, extra: (_ for _ in ()).throw(_Gone(5, "EnumWindows", "Access is denied."))
    real = {name: sys.modules.get(name) for name in fakes}
    real_forget, real_sleep, real_popen = excel.forget_recovery, excel.time.sleep, excel.subprocess.Popen
    sys.modules.update(fakes)
    excel.forget_recovery, excel.time.sleep, excel.subprocess.Popen = (lambda folder: 0), (lambda s: None), (lambda args: _Process())
    try:
        with tempfile.TemporaryDirectory() as t:
            model = Path(t) / "T_model.xlsx"
            _book(model, "as built")
            for fails_with, words in ((5, " (the last call on its windows that failed: "), (1400, ""), (None, "")):
                if fails_with == 1400:
                    # a window that went away between two looks is routine: it is not given as the reason for the time-out
                    fakes["win32gui"].EnumWindows = lambda each, extra: (_ for _ in ()).throw(_Gone(1400, "EnumWindows", "Invalid window handle."))
                elif fails_with is None:
                    fakes["win32gui"].EnumWindows = lambda each, extra: None       # the windows can be listed, and Excel's is not among them
                s = ExcelSession(str(model), timeout=0.2)
                s._private_copy()
                try:
                    s._open("excel.exe")
                    raise AssertionError("a start with no window went through")
                except RuntimeError as e:
                    assert str(e).startswith("timed out waiting for Excel to open the workbook" + words), str(e)
                    assert ("Access is denied." in str(e)) == (fails_with == 5), str(e)
                    assert "Invalid window handle" not in str(e), str(e)
                finally:
                    s.close(force=True)
            assert _a1(model) == "as built"
    finally:
        excel.forget_recovery, excel.time.sleep, excel.subprocess.Popen = real_forget, real_sleep, real_popen
        for name, module in real.items():
            if module is None:
                sys.modules.pop(name, None)
            else:
                sys.modules[name] = module


def test_the_session_forgets_its_own_copy_when_its_excel_is_gone():
    calls = []
    real_forget, real_sleep = excel.forget_recovery, excel.time.sleep
    # the stand-in notes the folder, whether it was still there, and whether the session's Excel had ended by then
    excel.forget_recovery, excel.time.sleep = (lambda folder: calls.append((folder, os.path.isdir(folder), s.proc.ended)) or 1), (lambda s: None)
    try:
        with tempfile.TemporaryDirectory() as t:
            model = Path(t) / "T_model.xlsx"
            _book(model, "as built")
            s = ExcelSession(str(model))
            s._private_copy()
            folder, s.proc = s._dir, _Process()
            s.close()
            assert calls == [(folder, True, True)], calls                   # asked once Excel was gone, for the session's own folder, still there
            assert not os.path.isdir(folder)
            del calls[:]
            s = ExcelSession(str(model))                                     # no Excel was started: nothing to forget
            s._private_copy()
            s.close()
            assert calls == []
            os.environ["FMB_EXCEL_IN_PLACE"] = "1"                           # opened where it is: the folder is the analyst's own, never named
            try:
                s = ExcelSession(str(model))
                s._private_copy()
                s.proc = _Process()
                s.close()
            finally:
                del os.environ["FMB_EXCEL_IN_PLACE"]
            assert s.proc.ended and calls == []
            for fault in (OSError("the registry said no"), RuntimeError("something else")):
                excel.forget_recovery = lambda folder, fault=fault: (_ for _ in ()).throw(fault)
                s = ExcelSession(str(model))                                 # a list that cannot be read does not stop the way out
                s._private_copy()
                folder, s.proc = s._dir, _Process()
                s.close()
                assert not os.path.isdir(folder) and _a1(model) == "as built"
    finally:
        excel.forget_recovery, excel.time.sleep = real_forget, real_sleep


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("ok  ", name)
    print("all passed")
