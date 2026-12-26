"""Write the skill as a plugin folder, the form an account takes it in for cloud sessions.

    python scripts/package_plugin.py <folder> [--version 1.0.0]

<folder> becomes
    .claude-plugin/plugin.json
    skills/financial-model-builder/SKILL.md, references/, scripts/

Only what a run reads goes in, picked by an allow list: no tests, evaluations, results or caches. SKILL.md goes
in with the frontmatter keys an account accepts. The script refuses, and writes nothing, when a file that would go
in looks like a secret, a data file or somebody's own details, or when the frontmatter is not one an account takes.
It also refuses a folder that holds anything it did not write itself. Standard library only.
"""
from __future__ import annotations

import json
import re
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Dict, List, Tuple

ROOT = Path(__file__).resolve().parents[1]
KEYS = ("name", "description", "license", "compatibility", "metadata", "allowed-tools")      # what an account accepts
MAX_DESCRIPTION, MAX_COMPATIBILITY = 1024, 500
MAX_ABOUT = 500          # the plugin's own description, in plugin.json: an account refuses a longer one
VERSION = "1.0.0"
# An account's plugins come to its computers as well, beside the skill installed there; the packed copy may be the older one
SECOND_COPY = "On a computer that also has the installed skill of this name, use that one."
# what the plugin's card says; SKILL.md keeps the full description, which is the one that decides when the skill is used
ABOUT = ("Builds a cased three-statement equity research model in Excel, formatted like the analyst's reference model: revenue and margin builds, drivers with "
         "three or five cases, a Variance tab against consensus, Tearsheet, DCF and the three statements, from Bloomberg consensus and CapIQ files plus the "
         "analyst's own drivers, with a build notes PDF. " + SECOND_COPY)

# what a run reads: (folder, the kinds of file in it)
WANTED = (("references", {".md"}), ("scripts", {".py", ".txt"}), ("scripts/fmb", {".py"}), ("scripts/fmb/sheets", {".py"}),
          ("scripts/fmb/assets", {".html"}))
NOT_FOR_A_RUN = {"scripts/package_plugin.py"}

SECRETS = [(re.compile(p), what) for p, what in (
    (r"-----BEGIN [A-Z ]*PRIVATE KEY-----", "a private key"),
    (r"\bsk-(?:ant-)?[A-Za-z0-9_-]{16,}", "an API key"),
    (r"\b(?:ghp|gho|ghs|ghu|github_pat)_[A-Za-z0-9_]{16,}", "a GitHub token"),
    (r"\bxox[abprs]-[A-Za-z0-9-]{10,}", "a Slack token"),
    (r"\bAKIA[0-9A-Z]{16}\b", "an AWS key"),
    (r"\bAIza[0-9A-Za-z_-]{30,}", "a Google key"),
    (r"\bapify_api_[A-Za-z0-9]{16,}", "an Apify token"),
    (r"\beyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}", "a signed token"),
    # named, in quotes or (when it looks like one: letters and digits) without; HUNTER_API_KEY=... counts as well
    (r"(?i)(?:api[_-]?key|secret(?:[_-]?key)?|password|passwd|(?:access|auth|bearer)[_-]?(?:token|key)|private[_-]?key)[\"']?\s*[:=]\s*"
     r"(?:[\"'][^\"'\s<>{}]{8,}[\"']|(?=[\w+/.=-]*\d)(?=[\w+/.=-]*[A-Za-z])[\w+/.=-]{8,})", "a credential"),
    (r"(?i)\bbearer\s+(?=[\w.~+/=-]*\d)[\w.~+/=-]{16,}", "a bearer token"),
    # not named at all: long strings no text or code of the skill holds
    (r"(?i)(?<![0-9a-z])[0-9a-f]{32,}(?![0-9a-z])", "a long hexadecimal string, as keys are"),
    (r"(?<![\w-])(?=[\w-]*\d)(?=[\w-]*[A-Z])(?=[\w-]*[a-z])[\w-]{32,}(?![\w-])", "a long random string, as keys are"),
    (r"(?i)://[^/\s:@\"']+:[^/\s@\"']+@", "a password in an address"))]
PERSONAL = [(re.compile(p), what) for p, what in (
    (r"(?i)\b[A-Z]:[\\/]+Users[\\/]+(?!<|\.\.\.|name\b|you\b)[\w.-]+", "a user's folder"),
    (r"(?<![\w.])/(?:home|Users)/(?!<|\.\.\.|name\b|you\b|user\b)[\w.-]+", "a user's folder"),
    (r"\b[\w.+-]+@(?!example\.)[\w-]+(?:\.[\w-]+)*\.[A-Za-z]{2,}\b", "an e-mail address"),
    (r"(?i)github\.com/(?!anthropics\b|<)[\w-]+", "somebody's GitHub account"))]
DATA_NAMES = re.compile(r"(?i)(^\.env|\.(xlsx?|xlsm|csv|tsv|pdf|png|jpe?g|json|key|pem|pfx|p12|log|db|sqlite)$|credential|secret|^id_rsa)")


class Refused(Exception):
    """The reasons nothing was packed."""


def files_to_pack(root: Path = ROOT) -> List[Path]:
    """The skill's files that a run reads, as paths under the root. A file beside them of a kind the list does not
    have is named, not passed over: it is either needed or should not be there."""
    out, odd = [Path("SKILL.md")], []
    for folder, kinds in WANTED:
        for p in sorted((root / folder).iterdir()):
            rel = p.relative_to(root)
            if p.is_dir() or rel.as_posix() in NOT_FOR_A_RUN:
                continue
            if p.is_symlink() or p.suffix not in kinds or DATA_NAMES.search(p.name):
                odd.append(rel.as_posix())
            else:
                out.append(rel)
    if odd:
        raise Refused("not a file a run reads, or one that looks like data or a secret: " + ", ".join(odd))
    return out


def problems_in(name: str, text: str) -> List[str]:
    """What a file must not hold, each with its line; the text itself is never printed."""
    return [f"{name}, line {text.count(chr(10), 0, m.start()) + 1}: {what}" for pattern, what in SECRETS + PERSONAL for m in pattern.finditer(text)]


def frontmatter(text: str) -> Tuple[List[Tuple[str, str]], str]:
    """([(key, the key's lines as written)], the rest of the file)."""
    m = re.match(r"---\r?\n(.*?\n)---\r?\n(.*)\Z", text, re.S)
    if not m:
        raise Refused("SKILL.md does not start with frontmatter between two lines of ---")
    entries: List[Tuple[str, str]] = []
    for line in m.group(1).splitlines():
        key = re.match(r"([A-Za-z][\w-]*):", line)
        if key:
            entries.append((key.group(1), line))
        elif entries:
            entries[-1] = (entries[-1][0], entries[-1][1] + "\n" + line)
    return entries, m.group(2)


def _said(entry: str) -> str:
    """The text of a one-line value, without the quotes it may be written in."""
    v = entry.split(":", 1)[1].strip()
    if v[:1] == '"':
        return json.loads(v)
    return v[1:-1].replace("''", "'") if v[:1] == "'" else v


def account_skill(text: str) -> Tuple[str, str]:
    """(SKILL.md with the keys an account accepts, its description: the skill's own and SECOND_COPY)."""
    entries, body = frontmatter(text)
    kept = [(k, v) for k, v in entries if k in KEYS]
    got: Dict[str, str] = {k: _said(v) for k, v in kept if k not in ("metadata",)}
    wrong = []
    if not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", got.get("name", "")) or len(got["name"]) > 64:
        wrong.append("the name must be lower-case words joined by hyphens, 64 characters at most")
    own = got.get("description", "")
    about = got["description"] = f"{own} {SECOND_COPY}"
    if not own or len(about) > MAX_DESCRIPTION:
        wrong.append(f"the description is {len(about)} characters; an account takes 1 to {MAX_DESCRIPTION}")
    if "<" in about or ">" in about:
        wrong.append("the description holds < or >, which an account does not take")
    if not re.search(r"(?i)\buse (?:this |it )?(?:skill )?(?:when|whenever|before|for)\b", about):
        wrong.append("the description does not say when to use the skill")
    if len(got.get("compatibility", "")) > MAX_COMPATIBILITY:
        wrong.append(f"compatibility is {len(got['compatibility'])} characters; an account takes {MAX_COMPATIBILITY}")
    if wrong:
        raise Refused("SKILL.md: " + "; ".join(wrong))
    # one line of plain YAML each, quoted, so that a colon inside the text cannot end it
    head = [v if k in ("metadata", "allowed-tools") else f"{k}: {got[k] if k == 'name' else json.dumps(got[k], ensure_ascii=False)}" for k, v in kept]
    return "---\n" + "\n".join(head) + "\n---\n" + body, about


def _ours(target: Path, name: str) -> bool:
    """Whether an existing folder holds a plugin this script wrote, and nothing beside it."""
    try:
        manifest = json.loads((target / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return False
    return manifest.get("name") == name and {p.name for p in target.iterdir()} <= {".claude-plugin", "skills"} \
        and {p.name for p in (target / "skills").iterdir()} <= {name}


def package(out_dir, version: str = VERSION, root: Path = ROOT) -> dict:
    """Write the plugin folder. It is put together beside its place and moved there whole."""
    target = Path(out_dir).resolve()
    if target == root or root in target.parents:
        raise Refused("the plugin goes outside the skill's own folder")
    packed: Dict[str, bytes] = {}
    found: List[str] = []
    for rel in files_to_pack(root):
        text = (root / rel).read_text(encoding="utf-8").replace("\r\n", "\n")      # Linux reads these files
        found += problems_in(rel.as_posix(), text)
        packed[rel.as_posix()] = text.encode("utf-8")
    if found:
        raise Refused("nothing was packed: " + "; ".join(found))
    if len(ABOUT) > MAX_ABOUT:
        raise Refused(f"the plugin's own description is {len(ABOUT)} characters; an account takes {MAX_ABOUT}")
    skill, about = account_skill(packed["SKILL.md"].decode("utf-8"))
    packed["SKILL.md"] = skill.encode("utf-8")
    name = _said(dict(frontmatter(skill)[0])["name"])
    if target.exists() and any(target.iterdir()) and not _ours(target, name):
        raise Refused(f"{target} is not empty and holds something else than this plugin")
    target.parent.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix=".packing-", dir=str(target.parent)))
    try:
        files = {f"skills/{name}/{rel}": data for rel, data in packed.items()}
        files[".claude-plugin/plugin.json"] = (json.dumps({"name": name, "version": version, "description": ABOUT}, indent=2, ensure_ascii=False) + "\n").encode("utf-8")
        for rel, data in files.items():
            (work / rel).parent.mkdir(parents=True, exist_ok=True)
            (work / rel).write_bytes(data)
        if target.exists():
            shutil.rmtree(target)
        shutil.move(str(work), str(target))
    finally:
        shutil.rmtree(work, ignore_errors=True)
    return {"plugin": str(target), "name": name, "version": version, "files": sorted(files), "bytes": sum(map(len, files.values())),
            "description_characters": len(about)}


def main(args: List[str]) -> int:
    version = VERSION
    if "--version" in args:
        i = args.index("--version")
        version, args = (args[i + 1:i + 2] or [""])[0], args[:i] + args[i + 2:]
    if len(args) != 1 or not re.fullmatch(r"\d+\.\d+\.\d+", version):
        print(__doc__)
        return 1
    try:
        print(json.dumps(package(args[0], version), indent=1))
        return 0
    except Refused as e:
        print(json.dumps({"error": str(e), "what_to_do": "put this right in the skill and run the script again"}, indent=1))
        return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
