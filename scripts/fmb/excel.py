"""Excel automation that works alongside heavyweight add-ins (CapIQ, FactSet, Bloomberg).

Plain COM activation (`DispatchEx("Excel.Application")`) loads every COM add-in; the
S&P Capital IQ add-in opens a sign-in web view at startup and Excel never finishes
registering with COM ("Server execution failed"), leaving a hung process. So the
workbook is opened in a *separate* Excel started in safe mode (no add-ins, no
templates) with the automation switch, and we attach to that specific process through
the accessibility API. Nothing of the user's running Excel is touched.
"""
from __future__ import annotations

import ctypes
import os
import re
import shutil
import subprocess
import tempfile
import time
import uuid
import zipfile
from pathlib import Path
from typing import Optional

EXCEL_EXE_CANDIDATES = [
    r"C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE",
    r"C:\Program Files\Microsoft Office\Office16\EXCEL.EXE",
    r"C:\Program Files (x86)\Microsoft Office\Root\Office16\EXCEL.EXE",
]


# Excel records the folder a workbook was last saved in (workbook.xml, mc:AlternateContent / x15ac:absPath).
_ABSPATH = re.compile(rb"<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<x15ac:absPath\b[^>]*/>\s*</mc:Choice>\s*</mc:AlternateContent>", re.S)


def rewrite_part(path: str, part: str, change) -> bool:
    """Rewrite one part of a closed workbook in place: change(bytes) -> bytes. True when the part
    changed and the file was replaced; False when there was nothing to change or the file could not be written."""
    path = str(path)
    try:
        with zipfile.ZipFile(path) as zin:
            old = zin.read(part)
            new = change(old)
            if new == old:
                return False
            fd, tmp = tempfile.mkstemp(suffix=".tmp", dir=str(Path(path).parent))     # a sync client leaves .tmp files alone
            os.close(fd)
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    zout.writestr(item, new if item.filename == part else zin.read(item.filename))
    except (OSError, KeyError, zipfile.BadZipFile):
        return False
    for _ in range(20):                       # a sync client or a virus scanner may hold the file for a moment
        try:
            os.replace(tmp, path)
            return True
        except PermissionError:
            time.sleep(0.5)
    try:
        os.remove(tmp)
    except OSError:
        pass
    return False


def strip_recorded_path(path: str) -> int:
    """Remove the saved-in folder path Excel writes into a workbook. The path names the machine's
    user profile and working folder, which a model handed to someone else should not carry.
    Returns the number of blocks removed (0 when the file had none). The workbook must be closed."""
    removed = [0]

    def without(blob: bytes) -> bytes:
        out, removed[0] = _ABSPATH.subn(b"", blob)
        return out

    return removed[0] if rewrite_part(path, "xl/workbook.xml", without) else 0


_APP_NAME = re.compile(rb"<Application>[^<]*</Application>")
_APP_VERSION = re.compile(rb"<AppVersion>[^<]*</AppVersion>")


def plain_app_name(path: str) -> bool:
    """Set the application name a workbook carries (docProps/app.xml) to Excel's own and drop the version
    beside it. The library that writes the file leaves its own name there, and that name stays whenever
    Excel does not open and save the workbook afterwards. The workbook must be closed."""
    return rewrite_part(path, "docProps/app.xml",
                        lambda blob: _APP_VERSION.sub(b"", _APP_NAME.sub(b"<Application>Microsoft Excel</Application>", blob)))


def find_excel() -> str:
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe") as k:
            return winreg.QueryValue(k, None)
    except OSError:
        pass
    for c in EXCEL_EXE_CANDIDATES:
        if Path(c).exists():
            return c
    raise RuntimeError("Excel not found")


def _excel7_hwnd(pid: int) -> Optional[int]:
    import win32gui
    import win32process
    found = []

    def top(h, _):
        try:
            _, p = win32process.GetWindowThreadProcessId(h)
        except Exception:
            return True
        if p == pid and win32gui.GetClassName(h) == "XLMAIN":
            def child(ch, acc):
                if win32gui.GetClassName(ch) == "EXCEL7":
                    acc.append(ch)
                return True
            win32gui.EnumChildWindows(h, child, found)
        return True

    win32gui.EnumWindows(top, None)
    return found[0] if found else None


def _dismiss_startup_dialogs(pid: int) -> int:
    """Safe-mode Excel may show a modal such as 'Excel has detected that you have recovered
    files...' before the object model is ready. Click its OK button so the session never
    stalls and nothing appears on the analyst's screen. Returns the number dismissed."""
    import win32con
    import win32gui
    import win32process
    BM_CLICK = 0x00F5
    hits = []

    def top(h, _):
        try:
            _, p = win32process.GetWindowThreadProcessId(h)
        except Exception:
            return True
        if p == pid and win32gui.GetClassName(h) == "#32770" and win32gui.IsWindowVisible(h):
            hits.append(h)
        return True

    win32gui.EnumWindows(top, None)
    # Office's own dialogs (the "recovered files" message) are NUIDialog windows, not #32770
    nui = []

    def top2(h, _):
        try:
            _, p = win32process.GetWindowThreadProcessId(h)
        except Exception:
            return True
        if p == pid and win32gui.GetClassName(h) == "NUIDialog" and win32gui.IsWindowVisible(h):
            nui.append(h)
        return True

    win32gui.EnumWindows(top2, None)
    n = 0
    for h in hits:
        buttons = []

        def child(ch, acc):
            if win32gui.GetClassName(ch) == "Button" and win32gui.GetWindowText(ch).replace("&", "").strip().upper() in ("OK", "YES", "CLOSE", "DON'T SAVE"):
                acc.append(ch)
            return True

        win32gui.EnumChildWindows(h, child, buttons)
        if buttons:
            win32gui.SendMessage(buttons[0], BM_CLICK, 0, 0)
            n += 1
        else:
            win32gui.PostMessage(h, win32con.WM_CLOSE, 0, 0)
            n += 1
    for h in nui:
        # Enter activates the default button (OK); WM_CLOSE as a fallback
        for target in (h,) + tuple(_children(h)[:3]):
            win32gui.PostMessage(target, win32con.WM_KEYDOWN, win32con.VK_RETURN, 0)
            win32gui.PostMessage(target, win32con.WM_KEYUP, win32con.VK_RETURN, 0)
        win32gui.PostMessage(h, win32con.WM_CLOSE, 0, 0)
        n += 1
    return n


def _children(h: int) -> list:
    import win32gui
    out = []

    def cb(ch, acc):
        acc.append(ch)
        return True

    try:
        win32gui.EnumChildWindows(h, cb, out)
    except Exception:
        pass
    return out


def _attach(hwnd: int):
    """IDispatch of the Window object behind an EXCEL7 hwnd -> Application."""
    import pythoncom
    import win32com.client
    OBJID_NATIVEOM = -16
    iid = uuid.UUID("{00020400-0000-0000-C000-000000000046}")  # IID_IDispatch
    guid = ctypes.create_string_buffer(iid.bytes_le, 16)
    ptr = ctypes.c_void_p()
    res = ctypes.oledll.oleacc.AccessibleObjectFromWindow(ctypes.c_int(hwnd), ctypes.c_int(OBJID_NATIVEOM), guid, ctypes.byref(ptr))
    if res != 0 or not ptr.value:
        raise RuntimeError(f"AccessibleObjectFromWindow failed: {res}")
    disp = pythoncom.ObjectFromAddress(ptr.value, pythoncom.IID_IDispatch)
    window = win32com.client.Dispatch(disp)
    return window.Application


HELD_TRIES = 10          # half a second apart: a sync client lets go of a file within moments, a program that has it open does not


class ExcelSession:
    """Open a workbook in a private safe-mode Excel; `.app` and `.wb` are COM objects.

        with ExcelSession(path) as xl:
            xl.app.CalculateFullRebuild(); xl.save()

    Excel does not open the file where it lives. The session works on a copy in a folder of its own
    under the machine's temporary folder, and once Excel has closed, a copy that was saved takes the
    original's place in one step. In a folder kept in step with a cloud drive Excel would otherwise
    save every change as it is made (a case flipped half-way through, a stand-in figure) and can drop
    the session; and a session that fails leaves the original exactly as it was.
    """

    def __init__(self, path: str, timeout: float = 90.0, read_only: bool = False):
        self.path = str(Path(path).resolve())
        self.work = self.path            # the file Excel opens
        self._dir = None
        self.timeout = timeout
        self.read_only = read_only
        self.proc = None
        self.app = None
        self.wb = None
        self._saved = False

    def _private_copy(self):
        """Copy the workbook into a folder of its own under the temporary folder. A workbook that is to be
        saved has to be free to be replaced afterwards, so one that another program holds is said here,
        before Excel starts."""
        name = Path(self.path).name
        if not os.path.isfile(self.path):
            raise RuntimeError(f"there is no workbook at {self.path}")
        if not self.read_only:
            held = True
            for i in range(HELD_TRIES):
                try:
                    with open(self.path, "r+b"):
                        held = False
                    break
                except PermissionError:
                    if i + 1 < HELD_TRIES:
                        time.sleep(0.5)
            if held:
                raise RuntimeError(f"{name} cannot be written: it is open in another program (most likely Excel) or is marked "
                                   "read-only. Close it there and run this again")
        if os.environ.get("FMB_EXCEL_IN_PLACE"):
            return                        # asked for, on a machine whose Excel will not open files from the temporary folder
        try:
            self._dir = tempfile.mkdtemp()
            work = os.path.join(self._dir, name)
            shutil.copyfile(self.path, work)      # the content only: the copy can be written and removed whatever the original is marked as
            self.work = work
        except OSError:
            self._drop_copy()             # no temporary folder to work in: the workbook is opened where it is

    def _drop_copy(self):
        if self._dir:
            shutil.rmtree(self._dir, ignore_errors=True)
        self._dir = None
        self.work = self.path

    def _put_back(self):
        """The saved copy takes the original's place in one step: written beside it first, then renamed over it."""
        name = Path(self.path).name
        try:
            with zipfile.ZipFile(self.work) as z:
                z.getinfo("xl/workbook.xml")
        except (OSError, KeyError, zipfile.BadZipFile) as e:
            raise RuntimeError(f"the copy of {name} that Excel saved is not a workbook, so {name} was left as it was") from e
        try:
            fd, tmp = tempfile.mkstemp(suffix=".tmp", dir=str(Path(self.path).parent))     # a sync client leaves .tmp files alone
            os.close(fd)
        except OSError as e:
            raise RuntimeError(f"{name} could not be replaced with the copy Excel saved: its folder cannot be written ({e})") from e
        try:
            shutil.copyfile(self.work, tmp)
            for _ in range(20):               # a sync client or a virus scanner may hold the file for a moment
                try:
                    os.replace(tmp, self.path)
                    return
                except PermissionError:
                    time.sleep(0.5)
        except OSError as e:
            raise RuntimeError(f"{name} could not be replaced with the copy Excel saved ({e})") from e
        finally:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass
        raise RuntimeError(f"{name} could not be replaced with the copy Excel saved: it is open in another program "
                           "(most likely Excel). Close it there and run this again")

    def __enter__(self):
        exe = find_excel()
        try:
            self._private_copy()
            self._open(exe)
        except BaseException:
            self.close(force=True)        # nothing was saved: the copy goes and the model stays as it was
            raise
        return self

    def _open(self, exe: str):
        args = [exe, "/x", "/safe", "/automation"]
        if self.read_only:
            args.append("/r")
        args.append(self.work)
        self.proc = subprocess.Popen(args)
        t0 = time.time()
        hwnd = None
        while time.time() - t0 < self.timeout:
            _dismiss_startup_dialogs(self.proc.pid)
            hwnd = _excel7_hwnd(self.proc.pid)
            if hwnd:
                break
            if self.proc.poll() is not None:
                raise RuntimeError("Excel exited before opening the workbook (another instance may have taken the file)")
            time.sleep(0.5)
        if not hwnd:
            raise RuntimeError("timed out waiting for Excel to open the workbook")
        last = None
        t1 = time.time()
        want = Path(self.work).name.lower()
        while time.time() - t1 < self.timeout:
            _dismiss_startup_dialogs(self.proc.pid)
            try:
                app = _attach(hwnd)
                wb = app.ActiveWorkbook
                if wb is None or wb.Name.lower() != want:
                    wb = None
                    for w in app.Workbooks:
                        if w.Name.lower() == want:
                            wb = w
                            break
                if wb is not None:
                    app.DisplayAlerts = False
                    try:
                        app.Visible = False
                    except Exception:
                        pass
                    try:
                        # no auto-recovery files from automation sessions (restored before any save)
                        wb.EnableAutoRecover = False
                    except Exception:
                        pass
                    self.app, self.wb = app, wb
                    break
            except Exception as e:  # the object model is not ready yet (or a call was rejected while Excel is busy)
                last = e
            time.sleep(1.0)
        if self.wb is None:
            raise RuntimeError(f"could not attach to the Excel instance: {last!r}")

    def __exit__(self, exc_type, exc, tb):
        self.close()

    def save(self):
        """Save the workbook with its normal auto-recovery setting restored."""
        try:
            self.wb.EnableAutoRecover = True
        except Exception:
            pass
        self.wb.Save()
        self._saved = True
        try:
            self.wb.EnableAutoRecover = False
        except Exception:
            pass

    def close(self, force: bool = False):
        import gc
        try:
            if self.wb is not None:
                self.wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if self.app is not None:
                self.app.Quit()
        except Exception:
            pass
        self.wb = None
        self.app = None
        gc.collect()
        if self.proc is not None:
            for _ in range(30):
                if self.proc.poll() is not None:
                    break
                time.sleep(0.5)
            if self.proc.poll() is None:
                self.proc.kill()
                try:
                    self.proc.wait(timeout=10)
                except Exception:
                    pass
        saved, self._saved = self._saved, False
        try:
            if saved:
                # Excel wrote the folder it saved in into the file: take it out again, then the copy goes back
                strip_recorded_path(self.work)
                if self.work != self.path:
                    self._put_back()
        finally:
            self._drop_copy()
