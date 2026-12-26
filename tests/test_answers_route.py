"""The inputs page's answers without the page: from its state, from what was said in the chat, and from the page as a file.

Run: python tests/test_answers_route.py   (or pytest)
"""
import json
import os
import re
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import small_company as C  # noqa: E402
from fmb import canon, inputs_page as IP, page_server as PS  # noqa: E402
from test_cli import run  # noqa: E402

NAME = "TEST_model_inputs"


def folder_with_data(t):
    (Path(t) / "data.json").write_text(json.dumps(C.company(), default=str), encoding="utf-8")
    return Path(t)


def route(folder, *args, said=None):
    if said is not None:
        (folder / "said.json").write_text(json.dumps(said), encoding="utf-8")
        args += ("--figures", "said.json")
    res = run(["inputs", "data.json", "--answers-only", *args], folder)
    assert "Traceback" not in res.stderr, res.stderr[-800:]
    return res.returncode, json.loads(res.stdout)


def answers(folder):
    return json.loads((folder / f"{NAME}.json").read_text(encoding="utf-8"))["answers"]


def test_the_lists_are_the_pages_own():
    """The rows, units and names the answers are written with, against the page itself."""
    html = PS.PAGE_FILE.read_text(encoding="utf-8")
    stmt = re.findall(r"\['(\w+)','([^']+)','(amount|%)'\]", html[html.index("var STMT"):html.index("var DCF")])
    assert stmt == [(i, label, "%" if fmt == "pct_s" else "amount") for i, label, _, fmt, _, _ in canon.DEFAULT_DRIVERS]
    assert re.findall(r"\['(\w+)',", html[html.index("var DCF"):html.index("var INIT")]) == list(IP.DCF_KEYS)
    vstd = html[html.index("var VSTD"):html.index("var VGROUPS")]
    assert re.findall(r"'([^']+)'", vstd) == IP.VARIANCE_ROWS
    empty = html[html.index("function emptyState"):html.index("function isObj")]
    assert re.findall(r"(\w+):'", empty[empty.index("setup:"):empty.index("drivers:")]) == list(IP.empty_state()["setup"])
    for pattern in re.findall(r"if \(/(.+?)/\.test\(t\)\) return", html[html.index("function guessUnit"):html.index("function num")]):
        assert pattern.replace("\\/", "/") in Path(IP.__file__).read_text(encoding="utf-8"), pattern


def test_the_answers_an_untouched_page_sends():
    st = C.state(C.company(), cases="3")
    a = IP.answers_from_state(st)
    assert a["periods"][0] == "3Q26E" and a["periods"][-1] == "FY30E" and len(a["periods"]) == 12 and a["cases"] == ["Bear", "Base", "Bull"]
    assert [d["ref"] for d in a["drivers"]][:2] == ["product_g", "service_g"] and all(d["casing"] == "active" and d["values"] == {} for d in a["drivers"])
    assert a["multiples"]["values"]["Base|wt"] == "40" and a["buyside_screenshot"] == "none" and a["setup"]["cases"] == "3"
    assert not C.blocking(C.resolve(a, C.company()))
    st["setup"]["through"] = "later"
    assert IP.page_periods(st["setup"]) == ["FY29E", "FY30E"]


def test_what_was_said_is_typed_in():
    st, wrong = IP.with_answers(C.state(C.company()), {
        "setup": {"cases": 3, "fallbackPrice": 61.5},
        "drivers": [{"name": "product growth Y/Y", "values": {"base": {"4Q26": "5.2%", "FY2029": 6}, "Bear": {"Q4 2026": "(1.5)"}}, "instruction": "flat after",
                     "comments": [{"text": "above the street", "key": "drv:d1|Base|4Q26E"}]},
                    {"id": "service_g", "casing": "inactive", "values": {"Base": {"4Q26E": 3}}}, {"id": "d5", "remove": True},
                    {"name": "Refunds", "section": "Cost", "how_it_shows_up": "% of revenue"}],
        "statement_drivers": [{"label": "Tax Rate", "values": {"Active": {"1Q27": 21}}, "blanks_pull_from": "Recent history"}],
        "multiples": {"values": {"Bear|t1": "11x"}}, "dcf": {"values": {"rfr|v": "4.25%", "valuation_date|v": "2026-12-31"}},
        "side_builds": [{"tab": "Unit Build", "what": "units x price"}], "variance_tab": {"extra_rows": [{"name": "Product", "what": "its revenue"}]},
        "anything_else": "mind the calendar"})
    a = IP.answers_from_state(st)
    assert wrong == [] and a["cases"] == ["Bear", "Base", "Bull"] and a["setup"]["fallbackPrice"] == "61.5"
    d = {x["name"]: x for x in a["drivers"]}
    assert d["Product Growth y/y"]["values"] == {"Bear": {"4Q26E": "-1.5"}, "Base": {"4Q26E": "5.2", "FY29E": "6"}}
    assert d["Product Growth y/y"]["comments"] == [{"on": "Base, 4Q26E", "text": "above the street", "key": "drv:d1|Base|4Q26E"}]
    assert d["Service Growth y/y"]["casing"] == "inactive" and d["Service Growth y/y"]["values"] == {"Active": {"4Q26E": "3"}}
    assert d["Refunds"]["section"] == "Cost" and d["Refunds"]["proposed"] is None and len(a["drivers"]) == 5 and "d5" not in [x["id"] for x in a["drivers"]]
    tax = next(x for x in a["statement_drivers"] if x["id"] == "tax_rate")
    assert tax["values"] == {"Active": {"1Q27E": "21"}} and tax["blanks_pull_from"] == "Recent history"
    assert a["multiples"]["values"]["Bear|t1"] == "11" and a["dcf"]["values"]["rfr|v"] == "4.25" and a["dcf"]["values"]["valuation_date|v"] == "2026-12-31"
    assert a["side_builds"] == [{"tab": "Unit Build", "what": "units x price"}] and a["anything_else"] == "mind the calendar"
    left = " ".join(IP.page_warnings(st))
    assert "Gross Margin %" in left and "Product" not in left and "price" not in left, left
    again, wrong = IP.with_answers(st, {"drivers": [{"id": "d1", "values": {"Base": {"4Q26": ""}}}], "side_builds": [{"tab": "unit build", "what": "changed"}]})
    a = IP.answers_from_state(again)                                    # said later: one cell cleared, one tab described anew, the rest stands
    assert wrong == [] and a["drivers"][0]["values"]["Base"] == {"FY29E": "6"} and a["side_builds"] == [{"tab": "unit build", "what": "changed"}]


def test_what_has_no_place_on_the_page_is_never_passed_over():
    st = C.state(C.company())
    for said, words in (({"estimates": {}}, "'estimates'"), ({"setup": {"colour": 1}}, "'colour'"), ({"setup": {"through": "soon"}}, "lastReported and through"),
                        ({"drivers": [{"name": "Nobody", "values": {}}]}, "no such driver"), ({"drivers": [{"id": "d1", "values": {"Upside": {"4Q26": 1}}}]}, "'Upside'"),
                        ({"drivers": [{"id": "d1", "values": {"Base": {"1Q26": 1}}}]}, "'1Q26' is not a projected period"),
                        ({"drivers": [{"id": "d1", "values": {"Base": {"4Q26": "about five"}}}]}, "'about five' is not a figure"),
                        ({"drivers": [{"id": "d1", "values": {"Base": {"4Q26": float("nan")}}}]}, "not a figure"),
                        ({"drivers": [{"id": "d1", "casing": "yes"}]}, "active or inactive"), ({"drivers": {"d1": {}}}, "a list is expected"),
                        ({"drivers": [{"id": "d1", "comments": [{"text": "x", "key": "drv:d2|Base|4Q26E"}]}]}, "no cell has the key"),
                        ({"statement_drivers": [{"id": "taxes"}]}, "taxes"), ({"multiples": {"values": {"Bear|t9": 3}}}, "'Bear|t9'"),
                        ({"dcf": {"values": {"wacc|v": 9}}}, "'wacc|v'"), ({"variance_tab": {"rows": []}}, "'rows'"), ([1], "an object is expected")):
        _, wrong = IP.with_answers(st, said)
        assert wrong and any(words in w for w in wrong), (said, wrong)
    assert IP.answers_from_state(st) == C.answers(C.company())            # the state handed in is left alone


def test_the_same_file_given_again_changes_nothing():
    said = {"drivers": [{"id": "d1", "values": {"Base": {"4Q26": 5}}, "comments": [{"text": "above the street", "key": "drv:d1|Base|4Q26E"}, {"text": "of the driver"}]},
                        {"id": "d5", "remove": True}, {"name": "Refunds", "section": "Cost", "how_it_shows_up": "% of revenue", "comments": [{"text": "new"}]}],
            "statement_drivers": [{"id": "tax_rate", "comments": [{"text": "of a rate"}]}], "dcf": {"comments": [{"text": "of the DCF"}]},
            "side_builds": [{"tab": "Unit Build", "what": "units x price"}], "variance_tab": {"extra_rows": [{"name": "Product", "what": "its revenue"}]}}
    with tempfile.TemporaryDirectory() as t:
        folder = folder_with_data(t)
        code, rep = route(folder, said=said)
        assert code == 0 and "already_removed" not in rep, rep
        first, notes = answers(folder), json.loads((folder / f"{NAME}.page.json").read_text(encoding="utf-8"))["state"]["notes"]
        assert len(notes) == 5 and len(first["drivers"][0]["comments"]) == 2, notes
        for _ in range(2):
            code, rep = route(folder, said=said)
            assert code == 0 and "d5" in rep["already_removed"], rep
            assert answers(folder) == first
        assert json.loads((folder / f"{NAME}.page.json").read_text(encoding="utf-8"))["state"]["notes"] == notes
        said["drivers"][0]["comments"].append({"text": "said later"})                        # the file grows with the talk: only what is new goes in
        said["drivers"].append({"name": "Nobody", "remove": True})
        code, rep = route(folder, said=said)
        assert code == 0 and [c["text"] for c in answers(folder)["drivers"][0]["comments"]] == ["above the street", "of the driver", "said later"], rep
        assert "Nobody" in rep["already_removed"]                                            # a misspelt one is told as well
    twice = {"drivers": [{"id": "d1", "comments": [{"text": "x"}, {"text": "x"}]}]}         # said twice in one file: two comments, then and later
    st, _ = IP.with_answers(C.state(C.company()), twice)
    assert len(st["notes"]) == 2 and len(IP.with_answers(st, twice)[0]["notes"]) == 2
    for said, words in (({"side_builds": [{"what": "x"}]}, "side_builds: a row needs its 'tab'"), ({"variance_tab": {"extra_rows": [{"what": "x"}]}}, "a row needs its 'name'")):
        assert any(words in w for w in IP.with_answers(st, said)[1]), said


def test_a_call_that_would_drop_what_it_was_given_is_refused():
    with tempfile.TemporaryDirectory() as t:
        folder = folder_with_data(t)
        (folder / "said.json").write_text("{}", encoding="utf-8")
        for args, words in ((["--figures", "said.json"], "--answers-only only"), (["--state-only", "--figures", "said.json"], "--answers-only only"),
                            (["--answers-only", "--figure", "said.json"], "no option --figure"), (["--answers-only", "said.json"], "said.json stands without an option"),
                            (["--answers-only", "--figures"], "--figures needs the name"), (["--answers-only", "--set", "cases"], "key=value"),
                            (["--export", "p.html", "--figures", "said.json"], "--answers-only only"), (["--export"], "--export needs the name"),
                            (["--export", "p.html", "--answers-only"], "one at a time"), (["--export", "p.html", "--sett", "x=1"], "no option --sett")):
            res = run(["inputs", "data.json", "--no-open", *args], folder)
            rep = json.loads(res.stdout)
            assert res.returncode == 2 and words in rep["error"] and "--answers-only" in rep["what_to_do"], (args, res.stdout, res.stderr[-500:])
            assert sorted(os.listdir(t)) == ["data.json", "said.json"], args
        cloud = "import os; os.environ['CLAUDE_CODE_REMOTE'] = 'true'"
        res = run(["inputs", "data.json", "--no-open"], folder, first=cloud)                    # it would wait for a page nobody can open
        rep = json.loads(res.stdout)
        assert res.returncode == 2 and "cloud session" in rep["error"] and "--answers-only" in rep["what_to_do"] and "--export" in rep["what_to_do"], rep
        assert sorted(os.listdir(t)) == ["data.json", "said.json"]
        res = run(["inputs", "data.json", "--answers-only", "--figures=said.json"], folder, first=cloud)
        assert res.returncode == 0 and (folder / f"{NAME}.json").is_file(), res.stdout


def test_the_command_writes_the_answers_and_goes_on_from_them():
    with tempfile.TemporaryDirectory() as t:
        folder = folder_with_data(t)
        code, rep = route(folder, "--set", "cases=3", "--set", "author=A. Analyst")
        assert code == 0 and rep["status"] == "answers written" and Path(rep["answers"]) == (folder / f"{NAME}.json").resolve(), rep
        assert any("fallback price" in w for w in rep["left_open"]) and any("Product Growth y/y" in w for w in rep["left_open"])
        assert not any("author" in w for w in rep["left_open"])
        code, rep = route(folder, said={"setup": {"fallbackPrice": 50}, "drivers": [{"id": "d1", "values": {"Base": {"4Q26": 5}}}]})
        assert code == 0 and not any("fallback price" in w for w in rep["left_open"]), rep
        code, rep = route(folder, said={"drivers": [{"id": "d2", "values": {"Base": {"4Q26": 7}}}]})             # goes on from the run before
        a = answers(folder)
        assert a["cases"] == ["Bear", "Base", "Bull"] and a["setup"]["author"] == "A. Analyst" and a["setup"]["fallbackPrice"] == "50"
        assert [d["values"] for d in a["drivers"][:2]] == [{"Base": {"4Q26E": "5"}}, {"Base": {"4Q26E": "7"}}]
        res = run(["resolve", f"{NAME}.json", "data.json"], folder)
        assert res.returncode == 0 and json.loads(res.stdout)["blocking"] == [], res.stdout[-500:]
        # refused: nothing written
        was = {n: (folder / n).read_bytes() for n in (f"{NAME}.json", f"{NAME}.page.json")}
        for args, said, words in ((("--set", "colour=red"), None, "colour"), ((), {"drivers": [{"id": "d1", "values": {"Base": {"4Q26": "x"}}}]}, "not a figure")):
            code, rep = route(folder, *args, said=said)
            assert code == 2 and words in " ".join(rep["not_placed"]) and rep["what_to_do"], rep
            assert {n: (folder / n).read_bytes() for n in was} == was
        # the answers without the state they came from are not written over
        (folder / f"{NAME}.page.json").unlink()
        code, rep = route(folder)
        assert code == 2 and f"{NAME}.page.json" in rep["error"] and (folder / f"{NAME}.json").read_bytes() == was[f"{NAME}.json"], rep
        code, rep = route(folder, "--restart")
        assert code == 0 and answers(folder)["drivers"][0]["values"] == {}
        # a state of another company is not taken for this one
        state = json.loads((folder / f"{NAME}.page.json").read_text(encoding="utf-8"))
        state["state"]["setup"]["ticker"] = "OTHR"
        (folder / f"{NAME}.page.json").write_text(json.dumps(state), encoding="utf-8")
        code, rep = route(folder)
        assert code == 2 and "OTHR" in rep["error"] and "TEST" in rep["error"], rep


def test_the_page_as_a_file():
    with tempfile.TemporaryDirectory() as t:
        folder = folder_with_data(t)
        res = run(["inputs", "data.json", "--export", "page.html", "--set", "company=Test </script> Co"], folder)
        rep = json.loads(res.stdout)
        assert res.returncode == 0 and rep["status"] == "page written" and rep["answers"] is None and "--answers-only" in rep["next"], rep
        html = (folder / "page.html").read_text(encoding="utf-8")
        policy = re.search(r'http-equiv="Content-Security-Policy" content="([^"]+)"', html).group(1)
        assert "default-src 'none'" in policy and "connect-src 'none'" in policy and html.index("Content-Security-Policy") < html.index("<script")
        init = json.loads(re.search(r"window\.FMB_INIT = (.*?);</script>", html).group(1).replace("<\\/", "</"))
        assert init["offline"] == f"{NAME}.page.json" and "token" not in init and init["state"]["setup"]["company"] == "Test </script> Co"
        assert sorted(os.listdir(t)) == ["data.json", "page.html"]
        res = run(["inputs", "data.json", "--export", "page.txt"], folder)
        assert res.returncode == 2 and ".html" in json.loads(res.stdout)["error"] and not (folder / "page.txt").exists()
    page = PS.PAGE_FILE.read_text(encoding="utf-8")                     # served as before, the page knows nothing of the file it can be
    assert "OFFLINE = (INIT && typeof INIT.offline === 'string') ? INIT.offline : ''" in page and "Content-Security-Policy" not in page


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
