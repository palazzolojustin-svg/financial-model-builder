"""The plugin folder: what goes in, what an account would refuse, and what must never be packed.

Run: python tests/test_package_plugin.py   (or pytest)
"""
import contextlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import package_plugin as P  # noqa: E402

NAME = "financial-model-builder"


def copy_of_the_skill(folder):
    root = Path(folder) / "skill"
    shutil.copytree(ROOT, root, ignore=shutil.ignore_patterns("__pycache__", "tests", "evals", ".git"))
    return root


def refused(root, out, *words):
    try:
        P.package(out, root=root)
    except P.Refused as e:
        assert all(w in str(e) for w in words), e
        assert not Path(out).exists(), "something was written"
        return str(e)
    raise AssertionError(f"packed in spite of {words}")


def test_what_goes_in():
    with tempfile.TemporaryDirectory() as t:
        out = Path(t) / NAME
        rep = P.package(out)
        there = sorted(p.relative_to(out).as_posix() for p in out.rglob("*") if p.is_file())
        assert there == rep["files"] and os.listdir(t) == [NAME]
        inside = f"skills/{NAME}/"
        assert {".claude-plugin/plugin.json", inside + "SKILL.md", inside + "scripts/fmb_cli.py", inside + "scripts/fmb/calc.py", inside + "scripts/fmb/sheets/dcf.py",
                inside + "scripts/fmb/assets/inputs_page.html", inside + "references/inputs-page.md", inside + "scripts/requirements.txt"} <= set(there)
        assert not [p for p in there if re.search(r"test|eval|_out|pycache|\.git|README|package_plugin|\.json$", p) and p != ".claude-plugin/plugin.json"], there
        # every module of the skill is there
        assert {p.relative_to(ROOT).as_posix() for p in (ROOT / "scripts" / "fmb").rglob("*.py")} == {p[len(inside):] for p in there if p.startswith(inside + "scripts/fmb/") and p.endswith(".py")}
        manifest = json.loads((out / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
        assert set(manifest) == {"name", "version", "description"} and manifest["name"] == NAME and re.fullmatch(r"\d+\.\d+\.\d+", manifest["version"])
        assert 0 < len(manifest["description"]) <= 500 and manifest["description"].endswith(P.SECOND_COPY)     # an account refuses a longer one
        assert not [p for p in there if b"\r\n" in (out / p).read_bytes()]
        # packed again over itself; a folder with anything else in it is left alone
        assert P.package(out, "1.2.0")["version"] == "1.2.0"
        (out / "mine.txt").write_text("notes", encoding="utf-8")
        try:
            P.package(out)
            raise AssertionError("another file was packed over")
        except P.Refused as e:
            assert "holds something else" in str(e) and (out / "mine.txt").exists()


def test_the_frontmatter_an_account_takes():
    text = (ROOT / "SKILL.md").read_text(encoding="utf-8")
    skill, about = P.account_skill(text)
    entries, body = P.frontmatter(skill)
    keys = [k for k, _ in entries]
    assert set(keys) <= {"name", "description", "license", "compatibility", "metadata", "allowed-tools"} and keys[:2] == ["name", "description"], keys
    assert "argument-hint" in dict(P.frontmatter(text)[0]) and "argument-hint" not in keys
    assert 0 < len(about) <= 1024 and "Use this whenever" in about and "<" not in about
    assert about.endswith(P.SECOND_COPY) and P.SECOND_COPY not in text                       # said by the packed copy alone
    assert len(json.loads(dict(entries)["compatibility"].split(":", 1)[1])) <= 500
    assert body == P.frontmatter(text)[1]                                                  # the instructions themselves are untouched
    assert "In a cloud session" in body and "CLAUDE_CODE_REMOTE" in body and "${CLAUDE_SKILL_DIR}" in body
    try:                                                                                     # read the way an account reads it, where a YAML reader is at hand
        import yaml
    except ImportError:
        return
    head = yaml.safe_load(skill.split("---\n")[1])
    assert head["name"] == NAME and head["description"] == about


def test_the_packed_copy_runs():
    with tempfile.TemporaryDirectory() as t:
        out = Path(t) / "plugin"
        P.package(out)
        env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1")
        before = sorted(p.as_posix() for p in out.rglob("*"))
        res = subprocess.run([sys.executable, str(out / "skills" / NAME / "scripts" / "fmb_cli.py"), "doctor"], cwd=t, env=env, capture_output=True, text=True)
        assert res.returncode == 0 and Path(json.loads(res.stdout)["skill"]) == (out / "skills" / NAME).resolve(), res.stderr[-500:]
        assert before == sorted(p.as_posix() for p in out.rglob("*"))


def test_what_is_never_packed():
    # put together here, so that this file does not hold what the script looks for
    secrets = {"an API key": "sk-" + "ant-api03-" + "Ab1" * 12, "a GitHub token": "ghp" + "_" + "a1B2" * 9, "a private key": "-----BEGIN RSA " + "PRIVATE KEY-----",
               "a credential": 'api_key = "' + "q9w8e7r6t5" + '"', "a password in an address": "https://someone" + ":hunter22@" + "host.test/x",
               "a user's folder": "C:/Us" + "ers/somebody/Documents", "an e-mail address": "some.body" + "@" + "bank.com",
               "a bearer token": '"Authorization": "Bea' + 'rer ' + "k3Yx" * 9 + '"', "a long hexadecimal": 'HUNTER = "' + "0a1b2c3d" * 5 + '"', "a long random": "Zq7" + "bX4_" * 9}
    ways = [("a credential", t) for t in ("API_K" + "EY=9f8e7d6c5b4a39281706f5", "HUNTER_API_K" + "EY: 9f8e7d6c5b4a", "'x-api-k" + "ey' : 'short-one'", "client_sec" + "ret=ab12cd34ef")] \
        + [("an e-mail address", "some.body" + "@" + d) for d in ("desk.bank.ai", "bank.co.uk", "uni.edu")] + [("a user's folder", "P='/ho" + "me/somebody'"), ("a user's folder", "/Us" + "ers/somebody")]
    with tempfile.TemporaryDirectory() as t:
        root, out = copy_of_the_skill(t), Path(t) / "out"
        target = root / "scripts" / "fmb" / "fill.py"
        clean = target.read_text(encoding="utf-8")
        for what, text in list(secrets.items()) + ways:
            target.write_text(clean + f"\n# {text}\n", encoding="utf-8")
            said = refused(root, out, "scripts/fmb/fill.py", what)
            assert text not in said, "the secret itself was printed"
        target.write_text(clean, encoding="utf-8")
        for name in ("scripts/fmb/T_data.json", "scripts/fmb/.env", "references/consensus.xlsx", "scripts/fmb/assets/page.png", "scripts/credentials.txt", "scripts/fmb/model.csv"):
            (root / name).write_text("x", encoding="utf-8")
            refused(root, out, name)
            (root / name).unlink()
        (root / "T_data.json").write_text("{}", encoding="utf-8")                          # beside SKILL.md it is not among the files looked at, and stays out
        assert not [f for f in P.package(out, root=root)["files"] if "T_data" in f]
        try:
            P.package(root / "plugin", root=root)
            raise AssertionError("packed into the skill's own folder")
        except P.Refused:
            pass


def test_a_frontmatter_an_account_refuses():
    text = (ROOT / "SKILL.md").read_text(encoding="utf-8")
    line = next(l for l in text.splitlines() if l.startswith("description:"))
    for new, words in ((line + " x" * 200, "characters; an account takes 1 to 1024"), ("description: Builds a model in Excel.", "when to use"),
                       (line + " <b>", "< or >"), ("about: nothing", "description")):
        try:
            P.account_skill(text.replace(line, new))
            raise AssertionError(new[:60])
        except P.Refused as e:
            assert words in str(e), e


def test_the_command():
    with tempfile.TemporaryDirectory() as t:
        said = io.StringIO()
        with contextlib.redirect_stdout(said):
            assert P.main([str(Path(t) / "p"), "--version", "2.0.1"]) == 0
        assert json.loads(said.getvalue())["version"] == "2.0.1"
        (Path(t) / "full").mkdir()
        (Path(t) / "full" / "a.txt").write_text("a", encoding="utf-8")
        with contextlib.redirect_stdout(io.StringIO()) as said:
            assert P.main([str(Path(t) / "full")]) == 2 and P.main([]) == 1 and P.main([t, "--version", "two"]) == 1
        assert '"error"' in said.getvalue()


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
