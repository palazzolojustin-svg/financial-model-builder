"""Local server for the model-inputs page.

serve() shows assets/inputs_page.html in the default browser and collects the
answers. It listens on 127.0.0.1 only and every request carries a random token.

Endpoints
  GET  /?k=<token>        the page, with the starting state and the token written into it
  GET  /favicon.ico       204
  POST /draft             body {"state": ...}; saves the page state (header X-FMB-Token, or ?k= for a beacon)
  POST /ping              the page is still open; with ?bye=1 the page is going away (closed, reloaded or navigated)
  POST /done              body {"state": ..., "answers": ...}; saves both files and ends serve()

Files, for out_path = <dir>/<STEM>.json
  <dir>/<STEM>.page.json     {"version": 1, "state": ...}, rewritten on every draft and on done
  <dir>/<STEM>.json          {"version": 1, "saved_at": ..., "answers": ...}, written on done
  <dir>/<STEM>_buyside.<ext> the pasted screenshot, when there is one; answers then name this file

serve() returns {"status": "done" | "closed" | "unopened" | "timeout", "answers", "page_state", "url"}.
A request counts as a sign of life when it is an accepted ping, draft or done, or the page itself being fetched.
"closed" comes a few seconds after the page says it is going away and does not come back (a reload does), or
after idle_timeout without a sign of life. A page fetched again gets the latest state it saved.
"""
from __future__ import annotations

import base64
import binascii
import json
import os
import re
import secrets
import sys
import tempfile
import threading
import time
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Callable, Dict, Optional
from urllib.parse import parse_qs, urlsplit

PAGE_FILE = Path(__file__).resolve().parent / "assets" / "inputs_page.html"
PLACEHOLDER = "/*FMB_INIT*/null"
MAX_BODY = 32 * 1024 * 1024
DRAIN_MAX = 64 * 1024 * 1024        # most of an over-limit body that is read and thrown away before the 413
CSP = ("default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; img-src data:; "
       "connect-src 'self'; base-uri 'none'; form-action 'none'")
IMAGE_URL = re.compile(r"^data:image/(png|jpeg|gif|webp);base64,(.*)$", re.S)
IMAGE_EXT = {"png": "png", "jpeg": "jpg", "gif": "gif", "webp": "webp"}


def page_state_path(out_path: Any) -> Path:
    out = Path(out_path)
    return out.with_name(out.stem + ".page.json")


def load_page_state(out_path: Any) -> Optional[dict]:
    """The saved page state next to out_path, or None when there is none or it cannot be read."""
    try:
        data = json.loads(page_state_path(out_path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    state = data.get("state") if isinstance(data, dict) else None
    return state if isinstance(state, dict) else None


def _write_json(path: Path, data: Any) -> None:
    """Write JSON through a temp file in the same folder so a reader never sees half a file."""
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=str(path.parent), prefix=path.name + ".", suffix=".tmp")
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            json.dump(data, fh, indent=1, ensure_ascii=False)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp, str(path))
    except BaseException:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise


def _inline_json(obj: Any) -> str:
    """JSON that is safe to put inside an inline script."""
    s = json.dumps(obj, ensure_ascii=False)
    s = s.replace("</", "<\\/").replace("<!--", "<\\!--").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
    return re.sub("[\ud800-\udfff]", lambda m: "\\u%04x" % ord(m.group()), s)


class _Session:
    """What one running server knows. Handlers reach it through server.session."""

    def __init__(self, state: dict, out_path: Path, token: str) -> None:
        self.state = state
        self.out_path = out_path
        self.page_path = page_state_path(out_path)
        self.token = token
        self.port = 0
        self.lock = threading.Lock()
        self.finished = threading.Event()
        self.seen = False
        self.last_seen = time.monotonic()
        self.leaving: Optional[float] = None        # when the page last said it was going away, until it shows up again
        self.is_done = False

    def touch(self) -> None:
        self.seen = True
        self.last_seen = time.monotonic()
        self.leaving = None

    def leave(self) -> None:
        self.seen = True
        self.leaving = time.monotonic()

    def save_draft(self, state: dict) -> None:
        with self.lock:
            if not self.is_done:
                _write_json(self.page_path, {"version": 1, "state": state})
                self.state = state                  # a reload of the page shows what was typed
        self.touch()

    def save_done(self, state: dict, answers: dict) -> None:
        with self.lock:
            shot = answers.get("buyside_screenshot")
            self._extract_screenshot(answers)
            other = state.get("other")
            # the page sends the picture once, in answers; a reopened page starts from the saved state, so put it back
            if isinstance(shot, str) and IMAGE_URL.match(shot) and answers.get("buyside_screenshot") != "none":
                if not isinstance(other, dict):
                    other = state["other"] = {}
                if not other.get("shot"):
                    other["shot"] = shot
            _write_json(self.page_path, {"version": 1, "state": state})
            self.state = state
            _write_json(self.out_path, {"version": 1, "saved_at": datetime.now().isoformat(timespec="seconds"),
                                        "answers": answers})
            self.is_done = True
        self.touch()

    def _extract_screenshot(self, answers: dict) -> None:
        if "buyside_screenshot" not in answers:
            return
        m = IMAGE_URL.match(answers["buyside_screenshot"]) if isinstance(answers["buyside_screenshot"], str) else None
        data = b""
        if m:
            try:
                data = base64.b64decode(m.group(2), validate=True)
            except (binascii.Error, ValueError):
                data = b""
        if not data:
            answers["buyside_screenshot"] = "none"
            return
        name = "%s_buyside.%s" % (self.out_path.stem, IMAGE_EXT[m.group(1)])
        fd, tmp = tempfile.mkstemp(dir=str(self.out_path.parent), prefix=name + ".", suffix=".tmp")
        with os.fdopen(fd, "wb") as fh:
            fh.write(data)
        os.replace(tmp, str(self.out_path.parent / name))
        answers["buyside_screenshot"] = name


def write_answers(state: dict, answers: dict, out_path: Any) -> None:
    """Both files as Done writes them, for answers given without the page."""
    _Session(state, Path(out_path), "").save_done(state, answers)


def offline_page(state: dict, state_name: str) -> str:
    """The page as one file for a browser this session cannot reach. It asks nothing of any server (its policy lets it
    connect nowhere), and Done saves its state under state_name, the file `inputs --answers-only` goes on from."""
    html = PAGE_FILE.read_text(encoding="utf-8")
    policy = '<meta http-equiv="Content-Security-Policy" content="%s">' % CSP.replace("connect-src 'self'", "connect-src 'none'")
    html = html.replace('<meta charset="utf-8">', '<meta charset="utf-8">\n' + policy, 1)
    return html.replace(PLACEHOLDER, _inline_json({"state": state, "offline": state_name}), 1)


class _Handler(BaseHTTPRequestHandler):
    server_version = "fmb-page"

    def log_message(self, format: str, *args: Any) -> None:  # noqa: A002 - signature of the base class
        pass

    @property
    def session(self) -> _Session:
        return self.server.session  # type: ignore[attr-defined]

    def _reply(self, code: int, body: bytes, ctype: str, extra: Optional[Dict[str, str]] = None) -> None:
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.send_header("Connection", "close")
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)
        self.wfile.flush()

    def _json(self, code: int, obj: Dict[str, Any]) -> None:
        self._reply(code, json.dumps(obj).encode("utf-8"), "application/json; charset=utf-8")

    def _text(self, code: int, text: str) -> None:
        self._reply(code, (text + "\n").encode("utf-8"), "text/plain; charset=utf-8")

    def _token_ok(self, supplied: Optional[str]) -> bool:
        return bool(supplied) and secrets.compare_digest(supplied.encode("utf-8"), self.session.token.encode("utf-8"))

    def do_GET(self) -> None:
        parts = urlsplit(self.path)
        if parts.path == "/favicon.ico":
            self.send_response(204)
            self.send_header("Cache-Control", "no-store")
            self.send_header("Connection", "close")
            self.end_headers()
            return
        if parts.path != "/":
            self._text(404, "Not found.")
            return
        if not self._token_ok((parse_qs(parts.query).get("k") or [None])[0]):
            self._text(403, "Forbidden: open the link the tool printed.")
            return
        s = self.session
        html = PAGE_FILE.read_text(encoding="utf-8")
        init = _inline_json({"state": s.state, "token": s.token})
        s.touch()
        self._reply(200, html.replace(PLACEHOLDER, init, 1).encode("utf-8"), "text/html; charset=utf-8",
                    {"Content-Security-Policy": CSP})

    def _refuse(self, code: int, error: str, length: int) -> None:
        """Answer an unwanted POST. A body that is within the limit is read first, and so is the start of an
        over-limit one once the token is accepted (413), so closing the socket afterwards cannot reset the
        connection before the client has read the reply."""
        left = min(length, DRAIN_MAX) if code == 413 else (length if 0 < length <= MAX_BODY else 0)
        while left > 0:
            chunk = self.rfile.read(min(left, 65536))
            if not chunk:
                break
            left -= len(chunk)
        self._json(code, {"ok": False, "error": error})

    def do_POST(self) -> None:
        s = self.session
        parts = urlsplit(self.path)
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = -1
        if parts.path not in ("/draft", "/done", "/ping"):
            self._refuse(404, "not found", length)
            return
        supplied = self.headers.get("X-FMB-Token") or (parse_qs(parts.query).get("k") or [None])[0]
        host = (self.headers.get("Host") or "").strip().lower()
        if not self._token_ok(supplied) or host not in ("127.0.0.1:%d" % s.port, "localhost:%d" % s.port):
            self._refuse(403, "forbidden", length)
            return
        if length < 0:
            self._refuse(400, "bad length", length)
            return
        if length > MAX_BODY:
            self._refuse(413, "The request is too large to accept. Remove the pasted picture or paste a smaller one.", length)
            return
        raw = self.rfile.read(length) if length else b""
        if parts.path == "/ping":
            if (parse_qs(parts.query).get("bye") or [""])[0] == "1":
                s.leave()
            else:
                s.touch()
            self._json(200, {"ok": True})
            return
        try:
            body = json.loads(raw.decode("utf-8"))
            state = body["state"]
            if not isinstance(state, dict):
                raise ValueError("state must be an object")
            if parts.path == "/draft":
                s.save_draft(state)
            else:
                answers = body["answers"]
                if not isinstance(answers, dict):
                    raise ValueError("answers must be an object")
                s.save_done(state, answers)
        except (ValueError, KeyError, TypeError) as exc:
            self._json(400, {"ok": False, "error": "bad request: %s" % exc})
            return
        except OSError as exc:
            self._json(500, {"ok": False, "error": "could not write: %s" % exc})
            return
        self._json(200, {"ok": True})
        if parts.path == "/done":
            s.finished.set()           # only after the reply has gone out


class _Server(ThreadingHTTPServer):
    def handle_error(self, request: Any, client_address: Any) -> None:
        """A browser that drops a connection (a closed tab, a reload) is not an error worth printing."""
        if isinstance(sys.exc_info()[1], (ConnectionError, TimeoutError)):
            return
        super().handle_error(request, client_address)


def serve(state: dict, out_path: Any, *, open_browser: bool = True, port: int = 0, idle_timeout: float = 1800.0,
          max_seconds: float = 43200.0, leave_grace: float = 20.0, log: Optional[Callable[[str], None]] = None) -> dict:
    """Show the page and wait for Done. See the module docstring for the result."""
    out = Path(out_path)
    token = secrets.token_urlsafe(24)
    session = _Session(state, out, token)
    httpd = _Server(("127.0.0.1", port), _Handler)
    httpd.daemon_threads = True
    httpd.session = session  # type: ignore[attr-defined]
    session.port = httpd.server_address[1]
    url = "http://127.0.0.1:%d/?k=%s" % (session.port, token)
    thread = threading.Thread(target=httpd.serve_forever, kwargs={"poll_interval": 0.05}, daemon=True)
    thread.start()
    status = "timeout"
    try:
        if log:
            log(url)
        if open_browser:
            try:
                webbrowser.open(url)
            except Exception:
                pass
        started = time.monotonic()
        session.last_seen = started
        while True:
            if session.finished.wait(0.05):
                status = "done"
                break
            now = time.monotonic()
            if now - started >= max_seconds:
                status = "timeout"
                break
            if now - session.last_seen >= idle_timeout:
                status = "closed" if session.seen else "unopened"
                break
            leaving = session.leaving
            if leaving is not None and now - leaving >= leave_grace:
                status = "closed"                   # the page went away and did not come back
                break
    finally:
        httpd.shutdown()
        httpd.server_close()
        thread.join()
    return {"status": status, "answers": str(out), "page_state": str(session.page_path), "url": url}
