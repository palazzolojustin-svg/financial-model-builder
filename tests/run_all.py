"""Run every test that needs neither Excel nor a browser.

Usage: python tests/run_all.py
Each test file runs in its own process; the exit code is 0 only when all of them pass.
(page_smoke.py, page_flow.py and page_offline.py drive the inputs page in a headless browser and are run by hand;
so is compare_engines.py, which compares the skill's own calculator with Excel.)
"""
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
SKIP = {"run_all.py", "page_smoke.py", "page_flow.py", "page_offline.py"}


def main() -> int:
    failed = []
    for path in sorted(HERE.glob("test_*.py")):
        if path.name in SKIP:
            continue
        res = subprocess.run([sys.executable, "-X", "utf8", str(path)], capture_output=True, text=True, encoding="utf-8", errors="replace")
        tail = (res.stdout + res.stderr).strip().splitlines()[-1:] or [""]
        print(f"{'ok  ' if res.returncode == 0 else 'FAIL'} {path.name}  {tail[0][:100]}")
        if res.returncode != 0:
            failed.append(path.name)
            print((res.stdout + res.stderr)[-3000:])
    print(f"{len(failed)} failed" if failed else "all passed")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
