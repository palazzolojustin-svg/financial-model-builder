"""Where the model's figures come from: Bloomberg consensus first, then any other file in the
folder, and a CapIQ export only for what is left. Also: finding those files in a folder.

Run: python tests/test_sources.py   (or pytest)
"""
import csv
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from fmb import parse_data as P  # noqa: E402
from fmb.detect import find_files  # noqa: E402

BLOOMBERG_MD = """Ticker: TEST US Equity
Currency: USD

| In Millions of USD | 2025 Q3 | 2025 Q4 | 2026 Q1 | 2026 Q2 | 2026 Q3 Est | 2026 Q4 Est |
|---|---|---|---|---|---|---|
| 3 Months Ending | 09/28/2025 | 12/28/2025 | 03/29/2026 | 06/28/2026 | 09/27/2026 | 12/27/2026 |
| Income Statement | | | | | | |
| Revenue | 1,084.0 | 1,159.0 | 1,091.0 | 1,159.0 | 1,154.0 | 1,220.0 |
| Gross Profit | 733.0 | 759.0 | 721.0 | | 784.0 | |
"""

OTHER_CSV = [
    ["Metric", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26E", "4Q26E", "FY2025A", "FY2027E"],
    ["Revenue", 9999, 9999, 9999, 9999, 9999, 9999, 4343, 5000],
    ["Gross Profit", 700, 750, 720, 770, 780, 820, 2871, 3300],
    ["Instruments Placed", 40, 45, 38, 50, 52, 55, 173, 230],
]

CAPIQ_CSV = [
    ["Test Corp. (NasdaqGS:TEST) > Financials > Income Statement"],
    ["Period Type:", "Annual"],
    ["Currency:", "US Dollar"],
    ["Income Statement"],
    ["For the Fiscal Period Ending", "12 months\nDec-31-2023A", "12 months\nDec-29-2024A", "12 months\nDec-28-2025A"],
    ["Currency", "USD", "USD", "USD"],
    ["Revenue", 4504, 4372, 4300],
    ["Gross Profit", 2744, 2864, 2870],
    ["Total Debt", 1990, 1995, 2000],
]


def write_csv(path: Path, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(rows)


def folder(tmp: Path) -> dict:
    files = {"bb": tmp / "Sources" / "TEST" / "consensus" / "TEST_Consensus_IS.md",
             "other": tmp / "Sources" / "TEST" / "kpis.csv",
             "capiq": tmp / "Sources" / "TEST" / "capiq" / "financials.csv"}
    files["bb"].parent.mkdir(parents=True, exist_ok=True)
    files["bb"].write_text(BLOOMBERG_MD, encoding="utf-8")
    write_csv(files["other"], OTHER_CSV)
    write_csv(files["capiq"], CAPIQ_CSV)
    return files


def merged(tmp: Path, order=("capiq", "other", "bb")) -> dict:
    files = folder(tmp)
    return P.merge(P.parse_files([str(files[k]) for k in order]))       # named in the wrong order on purpose


def test_period_headers_other_files_use():
    g = P.generic_period
    assert g("1Q25") == ("1Q25", None) and g("3Q2026E") == ("3Q26", True) and g("4Q26A") == ("4Q26", False)
    assert g("Q1 2025") == ("1Q25", None) and g("Q1'25") == ("1Q25", None) and g("Q2 FY26 Est") == ("2Q26", True)
    assert g("FY2025 Q4") == ("4Q25", None) and g("FY2025") == ("FY2025", None) and g("FY27E") == ("FY2027", True)
    assert g("CY2025") == ("FY2025", None) and g("2025A") == ("FY2025", False) and g("2026E") == ("FY2026", True)
    for not_a_period in ("2025", "Q1", "Revenue", "1Q", "FY", "5Q25", "12 months", "2025 Q1"):
        assert g(not_a_period) is None, not_a_period
    assert P.period_from_label("2025 Q1") == ("1Q25", False) and P.period_from_label("2026 Q3 Est") == ("3Q26", True)
    assert P.bare_year_run(["Line", 2023, 2024.0, "2025"]) == [None, 2023, 2024, 2025]
    assert P.bare_year_run(["Line", 2025, 2024, 2023]) == [None, 2025, 2024, 2023]
    assert P.bare_year_run(["Line", 2023, 2025, 2027]) is None and P.bare_year_run(["Line", 2024, 2025]) is None


def test_each_file_is_named_for_what_it_is():
    with tempfile.TemporaryDirectory() as t:
        files = folder(Path(t))
        got = {k: P.parse_file(str(p)) for k, p in files.items()}
        assert got["bb"]["source"] == "bloomberg_md" and got["other"]["source"] == "grid" and got["capiq"]["source"] == "capiq"
        assert P.source_name("bloomberg_md") == "Bloomberg consensus" and P.source_name("bloomberg_xlsx") == "Bloomberg consensus"
        assert P.source_name("grid") == "Other file in the folder" and P.source_name("capiq") == "CapIQ export"
        assert [P.source_rank(s) for s in ("bloomberg_md", "bloomberg_xlsx", "grid", "capiq")] == [0, 0, 1, 2]


def test_bloomberg_first_then_other_files_then_capiq():
    with tempfile.TemporaryDirectory() as t:
        data = merged(Path(t))
        rev, who = P.merged_series(data, "Revenue")
        assert rev["3Q25"] == 1084.0 and rev["2Q26"] == 1159.0 and rev["3Q26"] == 1154.0          # never the other file's 9999
        assert all(who[q][0] == "bloomberg_md" for q in ("3Q25", "4Q25", "1Q26", "2Q26", "3Q26", "4Q26"))
        assert rev["FY2027"] == 5000 and who["FY2027"][0] == "grid"                                 # only the other file has it
        assert rev["FY2025"] == 4343 and who["FY2025"][0] == "grid"                                 # the other file before CapIQ's 4300
        assert rev["FY2024"] == 4372 and who["FY2024"][0] == "capiq" and who["FY2023"][0] == "capiq"   # CapIQ only for what is left
        gp, who = P.merged_series(data, "Gross Profit")
        assert gp["3Q25"] == 733.0 and who["3Q25"][0] == "bloomberg_md"
        assert gp["2Q26"] == 770 and who["2Q26"][0] == "grid" and gp["4Q26"] == 820 and who["4Q26"][0] == "grid"   # holes in the printout
        assert gp["FY2025"] == 2871 and who["FY2025"][0] == "grid" and gp["FY2024"] == 2864 and who["FY2024"][0] == "capiq"
        debt, who = P.merged_series(data, "Total Debt")
        assert debt == {"FY2023": 1990.0, "FY2024": 1995.0, "FY2025": 2000.0} and set(w[0] for w in who.values()) == {"capiq"}
        kpi, who = P.merged_series(data, "Instruments Placed")
        assert kpi["2Q26"] == 50 and set(w[0] for w in who.values()) == {"grid"}


def test_the_order_files_are_named_in_does_not_matter():
    with tempfile.TemporaryDirectory() as t:
        a = P.merged_series(merged(Path(t), ("capiq", "other", "bb")), "Gross Profit")
    with tempfile.TemporaryDirectory() as t:
        b = P.merged_series(merged(Path(t), ("bb", "capiq", "other")), "Gross Profit")
    assert a == b


def test_a_fresh_printout_beats_an_old_one_left_in_the_folder():
    old = BLOOMBERG_MD.replace("| 2026 Q2 |", "| 2026 Q2 Est |").replace("1,154.0", "1,100.0")       # taken a quarter earlier
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        (tmp / "a_old.md").write_text(old, encoding="utf-8")
        (tmp / "z_new.md").write_text(BLOOMBERG_MD, encoding="utf-8")
        for order in (("a_old.md", "z_new.md"), ("z_new.md", "a_old.md")):
            data = P.merge(P.parse_files([str(tmp / f) for f in order]))
            rev, who = P.merged_series(data, "Revenue")
            assert rev["3Q26"] == 1154.0 and who["3Q26"][1] == "z_new.md", order                     # the file reporting 2Q26, whichever is named first
            assert data["periods"]["2Q26"]["estimate"] is False
            assert len(data["warnings"]) == 1 and "printouts taken on different dates" in data["warnings"][0] and "z_new.md is the one used" in data["warnings"][0]
    with tempfile.TemporaryDirectory() as t:
        assert "warnings" not in merged(Path(t))                                                     # pages of one printout agree


def test_reported_and_estimated_periods():
    with tempfile.TemporaryDirectory() as t:
        data = merged(Path(t))
        est = {pid: v["estimate"] for pid, v in data["periods"].items()}
        assert est["2Q26"] is False and est["3Q26"] is True and est["4Q26"] is True
        assert est["FY2025"] is False and est["FY2027"] is True and est["FY2023"] is False
        assert data["last_actual_quarter"] == "2Q26" and data["last_estimate_quarter"] == "4Q26"
        assert data["ticker"] == "TEST US Equity" and data["unresolved_suspects"] == [] and data["corrections"] == []


def test_a_file_that_does_not_mark_its_columns_changes_no_flags():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        files = folder(tmp)
        plain = tmp / "plain.csv"
        write_csv(plain, [["Metric", "1Q24", "2Q26", "3Q26", "4Q26", "1Q27"], ["Units", 1, 2, 3, 4, 5], ["Revenue", 7, 7, 7, 7, 7]])
        one = P.parse_file(str(plain))
        assert one["source"] == "grid" and all(v["estimate"] is None for v in one["periods"].values())
        data = P.merge(P.parse_files([str(plain), str(files["bb"])]))
        est = {pid: v["estimate"] for pid, v in data["periods"].items()}
        assert est["2Q26"] is False and est["3Q26"] is True and est["4Q26"] is True      # as the printout marks them
        assert est["1Q24"] is False and est["1Q27"] is True                              # before and after the last reported quarter
        rev, who = P.merged_series(data, "Revenue")
        assert rev["3Q26"] == 1154.0 and rev["1Q27"] == 7 and who["1Q27"][0] == "grid"
        assert data["last_actual_quarter"] == "2Q26"


def test_plain_years_and_percentages_in_a_grid():
    with tempfile.TemporaryDirectory() as t:
        p = Path(t) / "table.csv"
        write_csv(p, [["Line", 2023, 2024, 2025], ["Units", 10, 12, 15], ["Margin %", 61.5, 62.0, 63.5], ["Share %", 0.25, 0.3, 0.35]])
        got = P.parse_file(str(p))
        lines = {l["label"]: l["values"] for l in got["lines"]}
        assert lines["Units"] == {"FY2023": 10.0, "FY2024": 12.0, "FY2025": 15.0}
        assert abs(lines["Margin %"]["FY2024"] - 0.62) < 1e-9 and lines["Share %"]["FY2024"] == 0.3
        assert not any(l["suspect"] for l in got["lines"])


def test_a_bloomberg_excel_export_ranks_with_the_printouts():
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        wb = Workbook()
        ws = wb.active
        for row in (["In Millions of USD", "2025 Q3", "2025 Q4", "2026 Q1 Est"], ["Revenue", 1084.0, 1159.0, 1100.0]):
            ws.append(row)
        wb.save(tmp / "export.xlsx")
        assert P.parse_file(str(tmp / "export.xlsx"))["source"] == "bloomberg_xlsx"
        wb = Workbook()
        ws = wb.active
        for row in (["Metric", "2025 Q3", "2025 Q4", "2026 Q1"], ["Units", 1, 2, 3]):
            ws.append(row)
        wb.save(tmp / "table.xlsx")
        assert P.parse_file(str(tmp / "table.xlsx"))["source"] == "grid"          # the same header style, but nothing says Bloomberg
        wb.save(tmp / "TEST_consensus.xlsx")
        assert P.parse_file(str(tmp / "TEST_consensus.xlsx"))["source"] == "bloomberg_xlsx"


def test_finding_the_files_for_a_ticker():
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        files = folder(tmp)
        (tmp / "notes").mkdir()
        (tmp / "notes" / "TEST_call_notes.md").write_text("# Call notes\n\nRevenue grew 5% in 3Q25.\n", encoding="utf-8")
        (tmp / "notes" / "TEST_table_note.md").write_text("| Metric | 1Q25 | 2Q25 | 3Q25 |\n|---|---|---|---|\n| Units | 1 | 2 | 3 |\n", encoding="utf-8")
        other_co = tmp / "Sources" / "OTHR" / "consensus" / "OTHR_Consensus.md"
        other_co.parent.mkdir(parents=True)
        other_co.write_text(BLOOMBERG_MD.replace("TEST US Equity", "OTHR US Equity"), encoding="utf-8")
        by_content = tmp / "data" / "consensus_page2.md"
        by_content.parent.mkdir()
        by_content.write_text(BLOOMBERG_MD, encoding="utf-8")                      # named for nothing, but its ticker line says TEST
        write_csv(tmp / "_Archive" / "TEST_old.csv", OTHER_CSV)
        write_csv(tmp / "Sources" / "TEST" / "price_list.csv", [["sku", "price"], ["a", 1], ["b", 2]])   # no period columns
        page2 = BLOOMBERG_MD.replace("1,084.0", "1,084.5")                         # another page of the printout, not a copy
        by_content.write_text(page2, encoding="utf-8")
        (tmp / "copy").mkdir()
        (tmp / "copy" / "TEST_Consensus_IS.md").write_text(BLOOMBERG_MD, encoding="utf-8")       # the same file again
        note = "# TEST consensus, as I read it\n\n" + BLOOMBERG_MD.split("\n", 3)[3]             # the tables without the ticker line
        (tmp / "notes" / "TEST_consensus_extract.md").write_text(note, encoding="utf-8")
        wb = Workbook()
        wb.active.title = "Revenue Build"
        wb.create_sheet("Tearsheet")
        (tmp / "models").mkdir()
        wb.save(tmp / "models" / "TEST_model_2026-01-01.xlsx")
        wb = Workbook()
        wb.active.title = "Driver Grid"
        wb.create_sheet("Revenue Tree")
        wb.save(tmp / "models" / "TEST_old_design.xlsx")
        got = find_files(str(tmp), "test us")
        rel = lambda paths: sorted(Path(p).relative_to(tmp).as_posix() for p in paths)
        assert got["ticker"] == "TEST"
        assert rel(got["bloomberg"]) == ["Sources/TEST/consensus/TEST_Consensus_IS.md", "data/consensus_page2.md"]
        others = {Path(o["file"]).relative_to(tmp).as_posix(): o for o in got["other"]}
        assert sorted(others) == ["Sources/TEST/kpis.csv", "notes/TEST_consensus_extract.md"]
        assert others["Sources/TEST/kpis.csv"]["lines"][:3] == ["Revenue", "Gross Profit", "Instruments Placed"]
        assert "no Bloomberg ticker line" in others["notes/TEST_consensus_extract.md"]["note"]
        assert rel(got["capiq"]) == ["Sources/TEST/capiq/financials.csv"]
        assert rel(got["models"]) == ["models/TEST_model_2026-01-01.xlsx"] and rel(got["old_inputs"]) == ["models/TEST_old_design.xlsx"]
        assert got["parse"] == got["bloomberg"] + got["capiq"]                      # other files join only once looked at
        assert "not_named_for_the_ticker" not in got
        everything = find_files(str(tmp))
        assert "Sources/OTHR/consensus/OTHR_Consensus.md" in rel(everything["bloomberg"]) and len(everything["bloomberg"]) == 3
        none = find_files(str(tmp), "ZZZ")
        assert none["parse"] == [] and len(none["not_named_for_the_ticker"]["bloomberg"]) == 3
        assert str(files["capiq"]) in none["not_named_for_the_ticker"]["capiq"]


ANNUAL_PRINTOUT = """Company Financials

|Ticker: TEST US Equity|Currency: USD|Periodicity: Annuals|
|---|---|---|---|
|In Millions of USD<br>12 Months Ending<br>|2024 Y<br>{0}/2024|2025 Y<br>{0}/2025|2026 Y Est<br>{0}/2026|
|Highlights||||
|Revenue|400.00|440.00|480.00|
"""

QUARTERLY_EXPORT = [
    ["Test Corp. (NasdaqGS:TEST) > Financials > Income Statement"],
    ["Period Type:", "Quarterly"],
    ["Currency:", "US Dollar"],
    ["Income Statement"],
    ["For the Fiscal Period Ending", "3 months\nSep-30-2025", "3 months\nDec-31-2025", "3 months\nMar-31-2026"],
    ["Currency", "USD", "USD", "USD"],
    ["Revenue", 100, 110, 120],
]


def test_a_printout_that_dates_its_years_tells_a_quarterly_export_where_the_year_ends():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        printout, export = tmp / "TEST_Consensus_Annuals.md", tmp / "TEST_capiq_quarters.csv"
        printout.write_text(ANNUAL_PRINTOUT.format("06/30"), encoding="utf-8")
        write_csv(export, QUARTERLY_EXPORT)
        for order in ((export, printout), (printout, export)):                   # whichever is named first
            data = P.merge(P.parse_files([str(f) for f in order]))
            assert data["fy_end_month"] == 6 and data["fy_end_assumed"] is False and "warnings" not in data, data.get("warnings")
            assert P.series(data, "Revenue") == {"FY2024": 400.0, "FY2025": 440.0, "FY2026": 480.0, "1Q26": 100.0, "2Q26": 110.0, "3Q26": 120.0}
        # on its own the export has nothing that dates a year: December is taken, and said
        alone = P.parse_files([str(export)])
        assert alone[0]["fy_end_month"] == 12 and alone[0]["fy_end_assumed"] is True and sorted(alone[0]["periods"]) == ["1Q26", "3Q25", "4Q25"]
        assert any("December was taken" in w for w in P.merge(alone)["warnings"])
        # parsed apart and merged afterwards: the dated printout wins, and the export's quarters are named as wrong
        data = P.merge(alone + P.parse_files([str(printout)]))
        assert data["fy_end_month"] == 6 and data["fy_end_assumed"] is False
        assert any("TEST_capiq_quarters.csv has quarters only" in w and "June" in w and "numbered wrongly" in w for w in data["warnings"]), data["warnings"]
        # a December company: the same export read on its own is right, so nothing is said
        printout.write_text(ANNUAL_PRINTOUT.format("12/31"), encoding="utf-8")
        data = P.merge(alone + P.parse_files([str(printout)]))
        assert data["fy_end_month"] == 12 and "warnings" not in data, data.get("warnings")


def test_a_row_of_dashes_does_not_stand_in_for_the_line_below_it():
    def line(values, section):
        return {"label": "Goodwill", "section": section, "source": "bloomberg_md", "file": "T.md", "sheet": None, "values": values,
                "est": {p: False for p in values}}
    data = {"periods": {"1Q26": {"end": None, "estimate": False}}, "lines": [line({}, "Assets"), line({"1Q26": 1284.0}, "Total Intangible Assets")]}
    assert P.series(data, "Goodwill") == {"1Q26": 1284.0}
    assert P.series(data, "Goodwill", "Assets") == {}                             # asked for by section, the empty row is all there is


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
            except Exception as e:
                failed += 1
                print("ERR ", name, type(e).__name__, e)
    sys.exit(1 if failed else 0)
