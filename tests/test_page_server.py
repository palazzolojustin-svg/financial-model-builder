"""Tests for scripts/fmb/page_server.py. Run with: python -m unittest discover -s tests -p "test_page_server.py" -v"""
import base64
import http.client
import json
import re
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from fmb import page_server  # noqa: E402

PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")
PNG_URL = "data:image/png;base64," + base64.b64encode(PNG).decode()


class Running:
    """serve() in a thread on a free port; .url, .port and .token are ready once the context is entered."""

    def __init__(self, state, out_path, **kw):
        self.state, self.out_path, self.kw = state, out_path, kw
        self.result = None
        self.error = None
        self._ready = threading.Event()
        self.url = ""

    def _log(self, url):
        self.url = url
        self._ready.set()

    def _run(self):
        try:
            self.result = page_server.serve(self.state, self.out_path, open_browser=False, log=self._log, **self.kw)
        except BaseException as exc:      # reported by join()
            self.error = exc
            self._ready.set()

    def __enter__(self):
        self.thread = threading.Thread(target=self._run, daemon=True)
        self.thread.start()
        if not self._ready.wait(10) or self.error:
            raise RuntimeError("server did not start: %r" % self.error)
        parts = urlsplit(self.url)
        self.port = parts.port
        self.token = parse_qs(parts.query)["k"][0]
        return self

    def __exit__(self, *exc):
        self.thread.join(15)

    def join(self, timeout=15):
        self.thread.join(timeout)
        assert not self.thread.is_alive(), "serve() did not return"
        if self.error:
            raise self.error
        return self.result

    def call(self, method, path, body=None, headers=None, host=None):
        conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=10)
        h = dict(headers or {})
        data = None
        if body is not None:
            data = body if isinstance(body, bytes) else json.dumps(body).encode("utf-8")
            h.setdefault("Content-Type", "application/json")
        conn.putrequest(method, path, skip_host=True)
        conn.putheader("Host", host or "127.0.0.1:%d" % self.port)
        for k, v in h.items():
            conn.putheader(k, v)
        if data is not None:
            conn.putheader("Content-Length", str(len(data)))
        conn.endheaders(data)
        resp = conn.getresponse()
        out = (resp.status, dict(resp.getheaders()), resp.read())
        conn.close()
        return out

    def post(self, path, body, **kw):
        h = {"X-FMB-Token": self.token}
        return self.call("POST", path, body, h, **kw)


def injected(html):
    m = re.search(r"window\.FMB_INIT = (.*?);</script>", html, re.S)
    return m.group(1)


class PageServerTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.out = Path(self.tmp.name) / "ILMN_answers.json"
        self.page = Path(self.tmp.name) / "ILMN_answers.page.json"

    def test_page_is_served_with_state(self):
        state = {"setup": {"ticker": "ILMN"}, "drivers": []}
        with Running(state, self.out, idle_timeout=60) as s:
            code, hdr, body = s.call("GET", "/?k=" + s.token)
            self.assertEqual(code, 200)
            self.assertIn("text/html", hdr["Content-Type"])
            self.assertEqual(hdr["Cache-Control"], "no-store")
            self.assertIn("default-src 'none'", hdr["Content-Security-Policy"])
            self.assertIn("form-action 'none'", hdr["Content-Security-Policy"])
            html = body.decode("utf-8")
            init = json.loads(injected(html))
            self.assertEqual(init["state"], state)
            self.assertEqual(init["token"], s.token)
            self.assertNotIn("/*FMB_INIT*/", html)
            self.assertEqual(s.call("GET", "/favicon.ico")[0], 204)
            self.assertEqual(s.call("GET", "/nothing?k=" + s.token)[0], 404)
            self.assertEqual(s.post("/done", {"state": state, "answers": {}})[0], 200)
            self.assertEqual(s.join()["status"], "done")

    def test_wrong_token_and_bad_host(self):
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=60) as s:
            code, _, body = s.call("GET", "/?k=wrong")
            self.assertEqual(code, 403)
            self.assertEqual(len(body.decode().strip().splitlines()), 1)
            self.assertEqual(s.call("GET", "/")[0], 403)
            self.assertEqual(s.call("POST", "/draft", {"state": {}}, {"X-FMB-Token": "wrong"})[0], 403)
            self.assertEqual(s.call("POST", "/draft", {"state": {}})[0], 403)
            self.assertEqual(s.post("/draft", {"state": {}}, host="evil.example:%d" % s.port)[0], 403)
            self.assertEqual(s.post("/draft", {"state": {}}, host="127.0.0.1:1")[0], 403)
            self.assertFalse(self.page.exists())
            self.assertEqual(s.post("/draft", {"state": {"a": 1}}, host="localhost:%d" % s.port)[0], 200)
            self.assertTrue(self.page.exists())
            self.assertEqual(s.call("POST", "/draft?k=" + s.token, {"state": {"a": 2}})[0], 200)       # beacon style
            self.assertEqual(page_server.load_page_state(self.out), {"a": 2})
            s.post("/done", {"state": {"a": 3}, "answers": {}})
            s.join()

    def test_draft_is_atomic_and_reloads(self):
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=60) as s:
            self.assertIsNone(page_server.load_page_state(self.out))
            state = {"setup": {"ticker": "X"}, "drivers": [{"id": "d1", "name": "Caf\u00e9 \u2013 growth"}]}
            code, hdr, body = s.post("/draft", {"state": state})
            self.assertEqual((code, json.loads(body)), (200, {"ok": True}))
            self.assertEqual(hdr["Cache-Control"], "no-store")
            self.assertEqual(page_server.load_page_state(self.out), state)
            raw = self.page.read_text(encoding="utf-8")
            self.assertEqual(json.loads(raw)["version"], 1)
            self.assertIn("Caf\u00e9", raw)                       # not ASCII-escaped
            self.assertIn("\n ", raw)                             # indent=1
            self.assertEqual([p.name for p in Path(self.tmp.name).iterdir()], [self.page.name])      # no temp left behind
            self.assertEqual(s.post("/draft", b"not json")[0], 400)
            self.assertEqual(s.post("/draft", {"nostate": 1})[0], 400)
            self.assertEqual(page_server.load_page_state(self.out), state)                    # bad drafts change nothing
            s.post("/done", {"state": state, "answers": {}})
            s.join()
        self.page.write_text("{broken", encoding="utf-8")
        self.assertIsNone(page_server.load_page_state(self.out))

    def test_done_writes_both_files_and_screenshot(self):
        state = {"setup": {"ticker": "ILMN"}, "drivers": [], "other": {"shot": PNG_URL}}
        answers = {"page_version": 1, "buyside_screenshot": PNG_URL, "anything_else": "x"}
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=60) as s:
            code, _, body = s.post("/done", {"state": state, "answers": answers})
            self.assertEqual((code, json.loads(body)), (200, {"ok": True}))
            result = s.join()
        self.assertEqual(result["status"], "done")
        self.assertEqual(result["answers"], str(self.out))
        self.assertEqual(result["page_state"], str(self.page))
        self.assertTrue(result["url"].startswith("http://127.0.0.1:"))
        saved = json.loads(self.out.read_text(encoding="utf-8"))
        self.assertEqual(saved["version"], 1)
        self.assertRegex(saved["saved_at"], r"^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d$")
        self.assertEqual(saved["answers"]["buyside_screenshot"], "ILMN_answers_buyside.png")
        self.assertEqual(saved["answers"]["anything_else"], "x")
        self.assertEqual((Path(self.tmp.name) / "ILMN_answers_buyside.png").read_bytes(), PNG)
        self.assertEqual(page_server.load_page_state(self.out), state)
        self.assertEqual(sorted(p.name for p in Path(self.tmp.name).iterdir()),
                         ["ILMN_answers.json", "ILMN_answers.page.json", "ILMN_answers_buyside.png"])

    def test_bad_screenshot_becomes_none(self):
        for bad in ["data:image/png;base64,@@@not base64", "data:text/html;base64,AAAA", "attached", "none", ""]:
            out = Path(self.tmp.name) / "b.json"
            with Running({"setup": {}, "drivers": []}, out, idle_timeout=60) as s:
                s.post("/done", {"state": {}, "answers": {"buyside_screenshot": bad}})
                s.join()
            self.assertEqual(json.loads(out.read_text(encoding="utf-8"))["answers"]["buyside_screenshot"], "none", bad)
        self.assertFalse(list(Path(self.tmp.name).glob("*_buyside.*")))

    def test_idle_closed_after_ping_and_unopened_without(self):
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=0.6) as s:
            self.assertEqual(s.post("/ping", {})[0], 200)
            self.assertEqual(s.join()["status"], "closed")
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=0.4) as s:
            self.assertEqual(s.call("POST", "/ping", {}, {"X-FMB-Token": "wrong"})[0], 403)      # a refused request is not a sign of life
            self.assertEqual(s.join()["status"], "unopened")
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=60, max_seconds=0.4) as s:
            self.assertEqual(s.join()["status"], "timeout")

    def test_page_going_away_ends_the_wait_unless_it_comes_back(self):
        # the page says it is leaving and never shows up again: closed after the grace, long before the idle limit
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=60, leave_grace=0.4) as s:
            self.assertEqual(s.call("POST", "/ping?bye=1&k=" + s.token, {})[0], 200)       # beacon style
            started = time.monotonic()
            self.assertEqual(s.join()["status"], "closed")
            self.assertLess(time.monotonic() - started, 5)
        # a reload: leaving, then the page is fetched again, so the wait goes on until Done
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=60, leave_grace=0.5) as s:
            s.post("/ping?bye=1", {})
            self.assertEqual(s.call("GET", "/?k=" + s.token)[0], 200)
            time.sleep(0.9)
            self.assertTrue(s.thread.is_alive())
            s.post("/ping?bye=1", {})
            s.post("/ping", {})                                                             # came back from the history
            time.sleep(0.9)
            self.assertTrue(s.thread.is_alive())
            s.post("/done", {"state": {"a": 1}, "answers": {}})
            self.assertEqual(s.join()["status"], "done")
        # a leaving note with a wrong token changes nothing
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=0.8, leave_grace=0.1) as s:
            self.assertEqual(s.call("POST", "/ping?bye=1&k=wrong", {})[0], 403)
            self.assertEqual(s.join()["status"], "unopened")

    def test_reload_shows_what_was_typed(self):
        with Running({"setup": {"ticker": "X"}, "drivers": []}, self.out, idle_timeout=60) as s:
            first = json.loads(injected(s.call("GET", "/?k=" + s.token)[2].decode("utf-8")))
            self.assertEqual(first["state"], {"setup": {"ticker": "X"}, "drivers": []})
            typed = {"setup": {"ticker": "X", "company": "Typed Co"}, "drivers": [{"id": "d1", "name": "Growth"}]}
            self.assertEqual(s.post("/draft", {"state": typed})[0], 200)
            again = json.loads(injected(s.call("GET", "/?k=" + s.token)[2].decode("utf-8")))
            self.assertEqual(again["state"], typed)
            s.post("/done", {"state": typed, "answers": {}})
            s.join()

    def test_socket_is_closed_after_return(self):
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=0.3) as s:
            s.join()
            with self.assertRaises(OSError):
                s.call("GET", "/favicon.ico")

    def test_hostile_text_round_trips(self):
        nasty = 'a </script><script>alert(1)</script> <!-- b \u2028 c \u2029 d "q" \\ \U0001f600 e'
        state = {"setup": {"ticker": nasty}, "drivers": [{"id": "d1", "name": nasty, "vals": {}}]}
        with Running(state, self.out, idle_timeout=60) as s:
            html = s.call("GET", "/?k=" + s.token)[2].decode("utf-8")
            self.assertNotIn("</script><script>alert", html)
            self.assertNotIn("\u2028", html)
            self.assertNotIn("\u2029", html)
            self.assertEqual(html.count("</script>"), 2)               # the two the page itself has
            self.assertEqual(json.loads(injected(html).replace("<\\/", "</").replace("<\\!--", "<!--"))["state"], state)
            s.post("/draft", {"state": state})
            self.assertEqual(page_server.load_page_state(self.out), state)
            s.post("/done", {"state": state, "answers": {"anything_else": nasty}})
            s.join()
        self.assertEqual(json.loads(self.out.read_text(encoding="utf-8"))["answers"]["anything_else"], nasty)

    def test_oversized_body_is_refused(self):
        old = page_server.MAX_BODY
        page_server.MAX_BODY = 100000
        try:
            with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=60) as s:
                conn = http.client.HTTPConnection("127.0.0.1", s.port, timeout=10)
                conn.putrequest("POST", "/draft", skip_host=True)
                conn.putheader("Host", "127.0.0.1:%d" % s.port)
                conn.putheader("X-FMB-Token", s.token)
                conn.putheader("Content-Length", str(page_server.MAX_BODY + 1))
                conn.endheaders(b" " * (page_server.MAX_BODY + 1))
                self.assertEqual(conn.getresponse().status, 413)
                conn.close()
                self.assertFalse(self.page.exists())
                # exactly at the limit is not refused for size
                self.assertEqual(s.post("/draft", {"state": {"ok": True}})[0], 200)
                s.post("/done", {"state": {}, "answers": {}})
                s.join()
        finally:
            page_server.MAX_BODY = old

    def test_over_limit_body_is_drained_and_answered(self):
        old = page_server.MAX_BODY
        page_server.MAX_BODY = 200000
        try:
            with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=60) as s:
                big = json.dumps({"state": {"other": {"shot": "x" * 300000}}, "answers": {}}).encode("utf-8")
                self.assertGreater(len(big), page_server.MAX_BODY)
                code, hdr, body = s.post("/done", big)
                self.assertEqual(code, 413)
                self.assertEqual(hdr["Connection"], "close")
                reply = json.loads(body)
                self.assertFalse(reply["ok"])
                self.assertIn("too large", reply["error"])
                self.assertFalse(self.page.exists())
                self.assertEqual(s.post("/done", {"state": {}, "answers": {}})[0], 200)
                s.join()
        finally:
            page_server.MAX_BODY = old

    def test_done_with_picture_only_in_answers_keeps_it_in_saved_state(self):
        state = {"setup": {}, "drivers": [], "other": {"build": "b", "shot": ""}}
        with Running({"setup": {}, "drivers": []}, self.out, idle_timeout=60) as s:
            self.assertEqual(s.post("/done", {"state": state, "answers": {"buyside_screenshot": PNG_URL}})[0], 200)
            s.join()
        saved = page_server.load_page_state(self.out)
        self.assertEqual(saved["other"], {"build": "b", "shot": PNG_URL})
        out = Path(self.tmp.name) / "ILMN_answers2.json"
        with Running({"setup": {}, "drivers": []}, out, idle_timeout=60) as s:            # no picture: nothing is added
            s.post("/done", {"state": {"x": 1}, "answers": {"buyside_screenshot": "none"}})
            s.join()
        self.assertEqual(page_server.load_page_state(out), {"x": 1})

    def test_page_file_has_the_placeholder_once(self):
        html = page_server.PAGE_FILE.read_text(encoding="utf-8")
        self.assertEqual(html.count(page_server.PLACEHOLDER), 1)
        self.assertNotIn("http://", re.sub(r"http://www\.w3\.org", "", html))
        self.assertNotIn("https://", html)


if __name__ == "__main__":
    unittest.main()
