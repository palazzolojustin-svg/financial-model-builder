# Data parsing: the folder's files to the normalised data file

`fmb detect` finds the company's data files and `fmb parse` turns them into one JSON file, `W/T_data.json` (W = `models/<TICKER>/`, T = the ticker). The commands that read that file are `inputs`, `resolve`, `spec` and `lines`; `notes` takes it with `--data` but does not need it. The code is `scripts/fmb/detect.py` and `scripts/fmb/parse_data.py` (with `capiq.py` for the CapIQ workbooks and `street.py` for the consensus lines); this file explains what they do so you can predict the output, recognise a bad parse and report the right facts to the analyst. Where this text and the code disagree, the code wins: read it. `fmb <command>` stands for `python "<SKILL>/scripts/fmb_cli.py" <command>`, where `<SKILL>` is the skill folder (`fmb doctor` prints it as `skill`).

## Contents

1. Finding the files and running `parse`
2. The normalised JSON
3. Bloomberg "Company Financials" printouts (Markdown)
4. Bloomberg and other xlsx/csv grids
5. CapIQ exports
6. How files are merged
7. Lookup helpers: `find_line()`, `series()`, `DataView`, `fmb lines`
8. What to do with the parse output
9. Known limitations

## 1. Finding the files and running `parse`

```
fmb detect [folder] --ticker T
fmb parse <file1> <file2> ... --out W/T_data.json
```

`detect` walks the folder (default `.`) and prints one JSON object:

| Key | Content |
|---|---|
| `ticker` | the ticker given, upper case |
| `bloomberg` | Bloomberg consensus printouts (Markdown) and Bloomberg Excel exports |
| `other` | any other spreadsheet or CSV, or a Markdown file with period columns and no Bloomberg ticker line; each entry is `{file, sheets, lines}` (sheet names, and up to ten labels from the top of the sheets) or, for Markdown, `{file, starts, note}` |
| `capiq` | CapIQ exports |
| `models` | workbooks already in the model's layout: never parsed |
| `old_inputs` | inputs workbooks of the older flow: never parsed |
| `parse` | the Bloomberg files followed by the CapIQ files, ready to hand to `parse` |
| `not_named_for_the_ticker` | `{bloomberg, other, capiq}` lists of files left aside; printed only when a ticker was given, no named Bloomberg or CapIQ file was found, and some file was left aside |
| `unreadable` | `[{file, why}]`: spreadsheets that could not be opened (damaged, password-protected, `.xls` without `xlrd`) or are over 80 MB; with a ticker, only those whose path names it. Printed only when there are any; nothing is taken from them, so name them to the analyst |

`detect` is a finder, not a validator. It never puts an `other` file on the `parse` list: you judge it and add it (SKILL.md step 1).

- Folders skipped: any whose name starts with `.`, and `_Build`, `_Archive`, `node_modules`, `skills`, `__pycache__`. Files read: `.md`, `.txt`, `.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv`; a name starting `~$` is skipped. A `.md` or `.txt` file counts only when it holds a table with Bloomberg period headers. A spreadsheet that cannot be opened, or is over 80 MB, goes to `unreadable`. A file with the same size and content as one already listed is left out. A legacy `.xls` needs `xlrd`; without it the file lands under `unreadable`, so `doctor` should show `xlrd` true.
- With a ticker, a file counts when its path (relative to the folder) names the ticker as a whole word, or, for Bloomberg, other and CapIQ files, when its first rows do (`ILMN US Equity`, `NasdaqGS:ILMN`). Without `--ticker` every file counts. A model or inputs workbook counts by its path only.
- Only the top of each file is read: 16,000 characters of a Markdown file; 60 rows of up to 20 sheets of a spreadsheet.
- How a file is told apart. A Markdown file needs a table row with at least three Bloomberg period headers (`2025 Q1`, `2026 Q3 Est`, `2023 Y`); with a `Ticker: ... Equity` line it is `bloomberg`, without one it is `other`; a Markdown file with no such row is ignored. A spreadsheet with at least two of the tabs `Driver Grid`, `Revenue Tree`, `Cost Tree`, `Statement Mapping`, or `_model_inputs` in its name, is `old_inputs`; with at least two of `Drivers & Casing`, `Revenue Build`, `Margin Build`, `Tearsheet` it is `models`; neither is read further. Otherwise a sheet whose column A starts with a CapIQ header phrase (section 5) or whose grid reads as CapIQ makes it `capiq`; a grid read as a Bloomberg export (section 4) makes it `bloomberg`; any other file with a readable period header makes it `other`; a file with none is ignored.

`parse` options and behaviour:

- `--out W/T_data.json` and `--out=W/T_data.json` both work (every CLI option takes either form). Without `--out` nothing is written. With no arguments the command prints the module docstring and parses nothing.
- Accepted extensions: `.md` and `.txt` go to the Bloomberg Markdown parser; `.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv` go to the grid readers (a CapIQ Financials workbook to `capiq.py`, anything else to `parse_grid()`). `.xls` needs `xlrd`; without it `parse` stops with a message asking you to save the file as `.xlsx` or install `xlrd`. Any other extension stops with `unsupported file type`.
- The order the files are named in does not change the merge: `merge()` orders them itself (section 6). Only the `per_file` lines follow the order given. All files share one fiscal-year-end hint: the most common month of the 12-month CapIQ-style headers in the first sheet that has any, taking the files in the order named.
- What it prints, in this order: `wrote <path>`; a JSON block with `ticker`, `currency`, `fy_end_month`, `fy_end_assumed`, `first_quarter`, `last_actual_quarter`, `last_estimate_quarter`, `n_lines`; one line per file, `<file>: source=<source> last actual=<pid> last estimate=<pid>`; every warning as a line starting `WARNING:`; the `sections:` tally (line count for each of the 30 largest sections, `-` for lines with no section; read it every time, it is the quickest way to notice a mis-read printout); then the lost-decimal lists (section 2), each line as `file | label | period: was -> now` (`file | label | period: value` for an unresolved one).
- The warnings are three kinds. Two Bloomberg files give different estimates for the same line and period (printouts taken on different dates; counted when the figures differ by more than 0.5% (at least 0.005), and the newest file is the one used). A quarter held back as an estimate (section 6). Files disagree on the last reported quarter: the warning names each file's own last reported quarter and says the latest is taken as reported; a line that only an older file carries keeps that file's estimate for it (section 6).

The ILMN example (three printouts: two quarterly windows and one annual) gives 26 periods, 419 lines and 4 suspect rows.

## 2. The normalised JSON

Top-level keys of the file:

| Key | Type | Meaning |
|---|---|---|
| `files` | list of file names | the inputs, in the order given |
| `periods` | `{pid: {"end": ISO date or null, "estimate": bool}}` | every period seen in any file (an internal `_end_est` flag sits beside them; ignore it) |
| `lines` | list of line records | every labelled numeric row of every file; nothing is deduplicated |
| `ticker` | string or null | Bloomberg `Ticker:` line, e.g. `ILMN US Equity`, or the CapIQ header's ticker; first file that has one |
| `currency` | 3-letter string or null | Bloomberg `Currency:` line or the CapIQ currency, from the first file that has one |
| `fy_end_month` | 1-12 | fiscal year-end month (section 6) |
| `fy_end_assumed` | bool | true when December was assumed: a CapIQ quarterly sheet gave no fiscal-year evidence, or no file dates a fiscal year or a fourth quarter. `parse` then prints a `WARNING` saying so |
| `first_quarter` | pid or null | earliest quarter in `periods` |
| `last_actual_quarter` | pid or null | latest quarter whose `estimate` is false |
| `last_estimate_quarter` | pid or null | latest quarter whose `estimate` is true |
| `n_lines` | int | `len(lines)` |
| `corrections` | list | lost-decimal repairs: `{file, label, period, was, now}` |
| `unresolved_suspects` | list | suspect values that could not be repaired: `{file, label, period, value}` |
| `held_back` | list of pids | present only when a quarter was kept as an estimate (section 6) |
| `warnings` | list of strings | present only when there is a warning; the same text `parse` prints after `WARNING:` |
| `per_file` | list | one `{file, last_actual_quarter, last_estimate_quarter, source}` per input, in the order given; a held-back quarter is not counted as that file's last reported quarter |

Period ids are the model's own, from `periods.pid_of()`: quarters `1Q25` (`{q}Q{yy}`), fiscal years `FY2025`. A fiscal year is named by the calendar year in which it ends (a year ending June 2027 is `FY2027`). The FY column of a quarterly printout (`2025 Y Est`) and the columns of an annual printout both land on `FY2025`. Half-years from a semi-annual printout get ids such as `1H24` (section 9).

A line record:

```
{"source": "bloomberg_md", "file": "ILMN_Consensus_Quarterlies.md", "sheet": null, "section": "Segment Revenue",
 "label": "Adjusted Gross Margin (%)", "values": {"1Q25": 0.674, "2Q25": 0.694, ...},
 "pct": true, "suspect": false, "suspect_pids": [], "est": {"1Q25": false, "2Q25": false, ...}}
```

- `source`: `bloomberg_md`, `bloomberg_xlsx`, `grid` or `capiq`. `file`: file name only. `sheet`: worksheet title for xlsx, file stem for csv, `null` for Markdown.
- `section`: the most recent block header above the line. In a Markdown printout a text-only row becomes a section only when every value cell is genuinely empty or its label starts with one of the known headers (`Highlights`, `Segment Revenue`, `Business Breakdown`, `Regional Breakdown`, `Income Statement`, `GAAP Results`, `Company Specific Adjustments`, `Balance Sheet`, `Assets`, `Liabilities & Equity`, `Cash Flow`, `Cash from ...`, `Changes in Working Capital`, `Special Company Reference Items`, `Prior Disclosures`); a data line printed with dashes (`Investments`, `Equity Awards`) is kept as a value-less line and does not change the section. In a grid any labelled row with no number becomes the section. Use `section` to disambiguate duplicate labels, not as a statement name.
- `values`: period id to float. Periods whose cell was blank, `—`, `N/A`, `NM` or otherwise non-numeric are absent. Parentheses mean negative; `$`, `%` and thousands separators are stripped.
- `est`: per period, whether the figure sits in an estimate column. A grid whose header does not say leaves the period out of `est`; lookups then fall back to the period's own flag.
- `pct`: true when the label contains `(%)`, starts with `as % of`, or ends with `(%)` (Markdown) / `%` (grids). Bloomberg percent rows are divided by 100, so `67.4` is stored as `0.674`; CapIQ Financials-workbook percent rows are divided when they are in percent form, single-sheet CapIQ grids are not (section 5).
- `suspect` / `suspect_pids`: a text cell that is an integer of three or more digits with no decimal point (`to_number()`). Bloomberg prints every value with a decimal (`1,041.0`), so `7300` in a row whose neighbours read `75.0` means the PDF export dropped the point of `73.00`. `merge()` repairs such values when the same label elsewhere (another file, another period) gives an unambiguous scale, taking the reference from the same section first (the balance-sheet `Other Assets` level, not the working-capital change of the same name): it divides by 100, 10 or 1000 when the result lands within 0.2x-5x of the reference median (a quarter against the label's clean quarters, a year against its clean years; where the label only has the other kind, the figure as it stands, or a quarter of the year when the printed figures show the year to be the sum of its quarters), records the change under `corrections` (and the line's `corrected_pids`), and lists what it could not repair under `unresolved_suspects`. `parse` prints both lists after the sections tally, headed `lost decimal points put back (...)` and `suspect values left as printed (...)`. The build notes list both for the lines the model reads. Numeric xlsx cells are never suspect and CapIQ rows are never flagged.

What the model takes from this file: `spec_builder.hist_only()` keeps only actual quarters that sit on the model axis (FY totals are rebuilt from quarters), plus the annual history columns. Estimate columns feed the Street columns, the blank fills, the proposed horizon (`last_estimate_quarter`, `annual_only_years`).

## 3. Bloomberg "Company Financials" printouts (Markdown)

The analyst saves the Bloomberg PDF as Markdown and `parse_bloomberg_md()` reads it. Printouts are named like `ILMN_Consensus_Quarterlies.md`, `ILMN_Consensus_Quarterlies_2.md`, `ILMN_Consensus_Annuals.md`. In the ILMN example one printout holds about ten period columns, so quarterly history plus the quarterly estimates need two files and the annual estimates a third. Pass all of them; `series()` joins them by label.

Rows as the parser classifies them, in the order it tests them:

| Row | Recognised by | Effect |
|---|---|---|
| `Ticker: ILMN US Equity`, `Currency: USD` | regex anywhere in the text; `Ticker:` must end in `Equity`, `Currency:` tolerates a split such as `US\|D` | `ticker`, `currency` |
| period header | at least `max(2, n/2)` of the cells after the label match `2025Q1`, `2025 Q3 Est`, `2023 Y`, `2026 Y Est`, `2024 H1` (case-insensitive, spaces optional) | column map for the rows that follow; registers each period with its `Est` flag |
| dates row | at least `max(2, n/2)` cells are US dates `m/d/yyyy`, and a header has been seen | period `end` dates (`2025-03-30`); the model derives 13/14-week quarters and 52/53-week years from them |
| units or page header | label starts with `in millions`, `in thousands`, `in billions`, `multiple periods`, `i milli` or `n ons o`; also any row before the first header | skipped |
| section row | label with no numeric cell | becomes `section` for the rows below |
| data row | label plus at least one numeric cell | one line record |

Markdown mechanics (`md_tables()`): a table is a run of lines starting with `|`; separator lines of dashes are dropped; any other line (blank, `----- PAGE 2 -----`) ends the table. The column map and the current section persist across tables, which is what makes multi-page printouts work: each page repeats its period header, and a page whose header came through garbled (fragments such as `i milli` / `n ons o` with no period labels) is read with the previous page's columns. That is right when the page continues the same column set and silently wrong when it does not (an annual page after a quarterly page). Check that each line's `values` carry the ids you expect; if a page was mis-assigned, repair its header row in the Markdown and re-run.

`<br>`-merged rows (`split_br_rows()`): the PDF export sometimes glues two rows into one, with `<br>` between the parts in every cell (`Cost of Revenue<br>Gross Profit | 350.0<br>650.0 | ...`). Any row with `<br>` in a cell is split so that part i of every cell forms row i, and empty rows are dropped. Two special cases:

- Label with at most one non-empty part and every value cell with at most one non-empty part: a wrapped single row; the fragments are joined (`1,234<br>` becomes `1,234`).
- Label in more fragments than the values (`Gross Profit<br>Regional Breakdown | -96.0<br> | ...`): empty fragments are dropped and the values are aligned to the last label fragments, so leading fragments are section titles and trailing ones data lines. A row of values whose label came out empty is attached to the preceding value-less line of the same section. If a label still looks truncated in the `sections:` tally, join it in the Markdown and re-parse.

A cell that still contains `<br>` after splitting takes its last non-empty fragment.

Value parsing (`to_number()`): `(10.0)` is -10; `−` and `–` become `-`; `—`, `-`, `--`, `N/A`, `NA`, `n/a`, `NM`, `n.m.` and `.` are blank; `$` and `%` are stripped; anything else that is not a plain number (`1.2x`, text, dates) is blank with no warning. Percent rows are divided by 100 after parsing.

Within one file, when the same period appears under two headers with different `Est` flags, the later header wins for the period; each line keeps the flag in force when it was read (`est`).

## 4. Bloomberg and other xlsx/csv grids

`load_grids()` reads every worksheet of an xlsx (cached values, `data_only=True`), a legacy `.xls` through `xlrd`, or the single csv/tsv table (UTF-8, BOM tolerated); `parse_grid()` then runs per grid. A grid reads in one of three ways, tried in this order:

1. **Period labels in a header row.** The header is the first of the first 40 rows with at least three cells that read as a period, either in Bloomberg's form (`2025 Q1`, `2026 Q3 Est`, `2023 Y`) or in the forms other files use: `1Q25`, `1Q2025E`, `Q1 2025`, `Q1'25`, `Q1 FY25`, `FY2025 Q1`, `FY2025`, `FY25E`, `CY2025`, `2025A`, `2025E` (a bare year number alone is not enough here). Cells that read as no period are ignored columns. A trailing `E` or `Est` marks an estimate, a trailing `A` a reported period; a header that says neither marks nothing, except that in a grid read as a Bloomberg export (below) a Bloomberg-form header without `Est` marks a reported period. When a next row holds at least three dates (US `m/d/yyyy` strings or real date cells), it is the dates row and supplies `end`.
2. **CapIQ-style headers** (`12 months Dec-31-2023`, `3 months Mar-30-2025`) in the first 60 rows: section 5.
3. **A row of plain years** (`2023 | 2024 | 2025`): at least three consecutive years, rising or falling, within the first 40 rows. Each becomes `FY<year>`; nothing marks them reported or estimated.

A grid is read as a Bloomberg export (source `bloomberg_xlsx`, rank 0) only when at least three header cells are in Bloomberg's own form and one of these holds: a header cell carries `Est`, the file name contains `consensus`, `bloomberg` or `bbg`, or a cell above the header says `Bloomberg` or holds a ticker line such as `ILMN US Equity`. Every other grid is "another file in the folder" (source `grid`, rank 1). A grid with no header of any of the three kinds is skipped without a message.

Rows under the header: column A is the label; blank rows and blank labels are skipped; a labelled row with no numeric cell becomes the section; numbers and numeric text (`1,200.0`, `(12.3)`, `12.3%`) become values, so a `.csv` of the analyst's own KPI table reads the same as a sheet. `pct` is set when the label contains `(%)`, starts with `as % of`, or ends with `%`; the values are divided by 100 when the grid is Bloomberg, or when any value in the row is above 1.5 in absolute terms (so a share held as `0.25` stays `0.25` and `25.3` becomes `0.253`); a CapIQ-style grid is never divided. `suspect` is never set on a grid, since a spreadsheet keeps its decimal points. `est` is set per period only where the header says estimate or reported.

Labels must be in column A and the header within the first 40 rows (60 for CapIQ); a block placed elsewhere parses as empty. Move it or save it as a clean sheet. Several sheets of one workbook are all read and their periods merged; each line keeps its sheet title in `sheet`.

## 5. CapIQ exports

Two layouts are read.

**The "Financials" workbook** (`Illumina Inc NasdaqGS ILMN Financials.xls`, one sheet per report: Key Stats, Income Statement, Balance Sheet, Cash Flow, Multiples, Historical Capitalization, Capital Structure Summary / Details, Ratios, Supplemental, Industry Specific, Pension OPEB, Segments) is parsed by `fmb/capiq.py` whenever a sheet's column A starts with a CapIQ header phrase (`For the Fiscal Period Ending`, `Balance Sheet as of:` or `For Quarter Ending`) within the first 40 rows. Legacy `.xls` needs `xlrd` (`doctor` reports it); an `.xlsx` is read the same way.

- Metadata rows above the first header give the ticker (`(NasdaqGS:ILMN)` becomes `ILMN US Equity` on a US exchange, the bare symbol elsewhere), the currency (`Currency: | US Dollar` or `In Millions of USD`) and the sheet's `Period Type` (Annual, Quarterly, LTM).
- Header cells read `12 months\nDec-31-2023A`, `LTM\n12 months\nSep-27-2026A`, `12 months†\nDec-31-2026E` or are date cells (`Balance Sheet as of:`, `For Quarter Ending`). `12 months` is a fiscal year, `3 months` a quarter, `E` after the year an estimate (Key Stats consensus); LTM, 6- and 9-month columns are skipped. A date cell on an Annual sheet is the fiscal year when it falls at the fiscal year end, otherwise the quarter it ends (the LTM balance sheet column becomes `3Q26`); on a Quarterly sheet every date is a quarter.
- Several tables per sheet are fine (Key Stats, Segments): each header row restarts the columns. Rows named `Currency`, `Exchange Rate`, `Filing Date`, `Restatement Type`, `Calculation Type` and footnotes (`*`, `¹`, `†`, `Note`) are dropped; a text row without numbers starts a sub-section.
- `section` is the sheet name, then the table title when it differs from the sheet name, then the sub-section, joined by ` - ` (`Balance Sheet - ASSETS`, `Income Statement - Per Share Items`, `Key Stats - Key Financials`, `Segments - Business Segments - Revenues`). `canon.PREFER_SECTIONS` and `EXCLUDE_SECTIONS` key on these prefixes, so quarterly blocks are read before CapIQ's annual sheets for the statements, and an annual-only CapIQ series never hides a quarterly series found elsewhere (`series_pref`).
- Period ends: statement, Key Stats, Capital Structure and Segments sheets give fiscal dates (`2026-09-27`); Multiples and Historical Capitalization use calendar quarter ends and give none. In `merge()` a period end is kept from the first file that gives one (in source order, section 6) unless that date came from an estimate column and a later file reports the period (a filed CapIQ balance-sheet date beats a projected Bloomberg date, which matters for 53-week placement).
- Every line carries `source` (`bloomberg_md`, `bloomberg_xlsx`, `grid`, `capiq`). `series(..., source="capiq")` reads one source only; the spec builder uses it for the annual history columns (`DataView.annual_series`), trying every source other than the Bloomberg printouts in rank order: other files first, CapIQ last.
- The Key Stats `Current Capitalization` block (share price, shares, market cap, debt, TEV at export time) is stored under the pseudo-period `CUR`; `hist_only` ignores it.
- Multiples rows carry their qualifier in the label: `TEV/LTM Total Revenue (Average)`.
- Percent rows (`Margin %`, `Growth Over Prior Year`, `Effective Tax Rate %`) are flagged `pct` and divided by 100 when they are in percent form (median above 1.5).
- `suspect` is never set; values are numeric cells.
- The default Financials export has **annual** statements. Annual values carry FY pids, which `hist_only` keeps only for the annual history columns, so they never reach the model's quarterly history. For quarterly statement history export the Income Statement, Balance Sheet and Cash Flow with `Period Type: Quarterly`, or rely on the Bloomberg printouts. A CapIQ export with quarterly statements newer than the printouts trips the last-reported-quarter warning of section 1; the page shows the quarter taken in Setup, where the analyst can change it.

**Single-sheet grids** (an Income Statement, Balance Sheet, Cash Flow or Key Stats exported on its own, or pasted into a sheet) go through `parse_grid()` as the second reading of section 4: it scans the first 60 rows for a header with at least three cells reading `12 months Dec-31-2023` / `3 months Mar-30-2025` and reads labels from column A under it. Fiscal year end: the most common month among 12-month columns of the sheet, then of any sheet or file in the same run, then December with `fy_end_assumed` true (tell the analyst). Period ends up to the 7th of a month are snapped back a week before the month arithmetic, so `Jan-02-2026` for a December year end maps to FY2025 / 4Q25. Fiscal year of a column: the snapped end date's year, plus 1 when its month is after `fy_end_month`; quarter: `after = (month - fy_end_month) % 12`, `after == 0` is Q4, else `after // 3`; a column whose `after` is not a multiple of 3 is dropped. Every column is an actual with `end` from the header date; percent rows are flagged but not divided; `suspect` is never set; `section` is the last row with a label and no number.

Ids for a September year end:

| CapIQ header | pid |
|---|---|
| `12 months Sep-30-2024` | `FY2024` |
| `3 months Dec-31-2024` | `1Q25` |
| `3 months Mar-31-2025` | `2Q25` |
| `3 months Jun-30-2025` | `3Q25` |
| `3 months Sep-30-2025` | `4Q25` |

## 6. How files are merged

`merge()` orders the files by source, then folds them in that order; the order the files were named in does not matter.

**Order of the sources.** `source_rank()`: Bloomberg (`bloomberg_md`, `bloomberg_xlsx`) is 0, any other file (`grid`) is 1, CapIQ is 2. Within one source the file reporting the later period comes first, then the one saved later, then the name, so a fresh printout beats an old one left in the folder. For one line and one period, `series()` takes a reported figure over an estimate whatever its source, then the better-ranked source (and within it the earlier file). The Street columns and blank fills read through `street.pick()`, which keeps only the candidates of the best-ranked source that has the line with an estimate in the model's projection periods (a Bloomberg line where there is one, another file only for a measure Bloomberg lacks, CapIQ last) and then picks the candidate whose reported figures sit closest to the model's own history. Build notes name the source as "Bloomberg consensus", "Other file in the folder", "CapIQ export", or "Given during the build" for figures from the decisions.

| Item | Rule |
|---|---|
| `periods[pid].end` | first file in source order that has a date, unless that date came from an estimate column and a later file reports the period |
| `periods[pid].estimate` | true only if every file that says anything about the period flags it as an estimate; a reported quarter in any file wins, except as below; a file whose columns say neither (a grid with no `E`/`A`) changes nothing |
| `lines` | concatenated in source order, duplicates kept |
| `ticker`, `currency` | first file (in source order) that has one |
| `fy_end_month` | first file that has one and did not merely assume it (a CapIQ file with 12-month columns); else the most common month of the end dates of the `FYxxxx` and fourth-quarter periods in the files that date their periods; else the month a file assumed (12), with `fy_end_assumed` true and a warning. Files given to one `parse` command share the year end: a printout that dates its years is read first and tells an export with quarters only where the year ends, whatever order the files are named in. An export with quarters only that was parsed apart and took December while the merged month is another raises `<file> has quarters only and was read as if the fiscal year ended in December, but the other files end it in <month>: its quarters are numbered wrongly`: run `parse` on all the files in one command |
| `first_quarter`, `last_actual_quarter`, `last_estimate_quarter` | from quarter ids only, sorted by year then quarter; half-years ignored |

Periods no file marked either way: one that ends after the last period another file reports is an estimate; with nothing reported anywhere, one that has not ended yet is.

**Which quarters count as reported.** A quarter that one file marks reported and another still estimates stays an estimate unless a file that reports it carries reported revenue for it. A balance-sheet date alone does not make a quarter reported: an annual CapIQ export carries the latest balance sheet, which would otherwise move the last reported quarter ahead of every income statement. Revenue means a line labelled Revenue, Total Revenue, Total Revenues, Revenues, Net Revenue(s), Total Net Revenue, Net Sales, Total Net Sales, Sales or Turnover, in a reported column of that file. Such a quarter is listed in `data["held_back"]`, a warning names the file(s) that had only the balance sheet, and the quarter is not counted in that file's `last_actual_quarter` in `per_file`. When no file at all has reported revenue, nothing is held back. `tests/test_reported.py` has each case in small form.

**Stale periods.** `stale_periods(data)` lists the reported periods that at least one line still carries in an estimate column (a printout taken before the report). `estimate_only(data, label, ...)` lists, for one line, the reported periods whose only figure is such an estimate. For a line like that the model does this, in `DataView`: a figure the decisions give wins; otherwise it takes the reported figure from another file where one has the line (under its own label or a synonym; other files first, CapIQ last); otherwise it keeps the estimate and remembers the line. The lines left with an estimate in the history are listed in the build notes under Points to check, and `resolve` raises the open item `data:reported` when at least one such line exists in the model. Settle it with the decisions key `data_fixes`:

```
"data_fixes": {"<label>" or "<label>|<section>": {"3Q26": 912.0, "_from": "the 10-Q table in the folder"}}
```

A key without a section applies to that label wherever it is read; a period that is not a period id, and a value that is not a number, are ignored. The figures are laid over the line period by period, and the build notes list them under sources as "Given during the build", with the `_from` text. A fresh printout is the clean fix; `data_fixes` is for the meantime or for a misprint.

Because `lines` keeps duplicates, the lookup helpers decide which copy is used (section 7). Reported quarters are normally identical across files; where a restatement makes them differ, the better-ranked source wins, so say which vintage the history comes from.

## 7. Lookup helpers: `find_line()`, `series()`, `DataView`, `fmb lines`

All matching goes through `_norm()`: lower-case, every run of characters outside `a-z`, `0-9` and `%` replaced by one space, then trimmed. `Adjusted Gross Margin (%)` and `adjusted gross margin %` are the same label; `Revenue` and `Total Revenue` are not. Matching is exact after normalisation, never a substring.

- `find_line(data, label, section=None, prefer_file=None)` returns the first line record whose normalised label (and section, when given) matches; `prefer_file` moves lines whose file name contains that string to the front. Use it to inspect one row: its `pct`, `suspect`, file and section.
- `series(data, label, section=None, exclude_sections=None, source=None)` returns `{pid: value}` across files, in the order of section 6. Within one file (and sheet) only the first line with that label that holds a figure counts unless a section is given (a row printed with dashes only does not stand in for the line of the same name below it): Bloomberg repeats balance-sheet labels (`Accounts Receivable`, `Accounts Payable`) in the `Changes in Working Capital` block after the statement line, so the statement line wins. `exclude_sections` drops lines whose section starts with any of the given prefixes; the spec builder uses it so income-statement, balance-sheet and cash-flow lines never read each other's blocks. `merged_series()` returns the same with, for each period, the (source, file) it came from.
- `spec_builder.DataView.series(label, section)` is what the revenue tree, cost tree, drivers, Street columns and Statement Mapping call. It first checks the decisions' `kpi_history`: when the exact label (case-sensitive, not normalised) is a key there, that series is returned and the data files are not consulted. Otherwise it calls `merged_series()`, lays the `data_fixes` over it, replaces the reported periods the line only has an estimate for (section 6), and fills the annual history columns from the other exports.
- `spec_builder.hist_only(series, axis)` keeps only actual quarters on the model axis. FY values (outside the annual history columns), half-years and quarters before `first_hist_quarter` are dropped.
- `inputs_workbook._first_label(data, synonyms)` returns the first label of the list for which `series()` is non-empty; `propose_inputs()` uses it for some of its proposals.

To see what a label holds before settling a driver or a mapping:

```
fmb lines W/T_data.json <words...>
```

It prints a JSON list (at most 200 entries, best-ranked source first) of every line with values whose label contains all the words, in any case and as plain substrings of the label (the section is not searched). Each entry has `label`, `section`, `source`, `file`, `periods` (first and last period id as stored, and how many), `estimates` (how many of its periods are estimates) and `pct`. Use `label` and `section` exactly as printed for `data_label` and `data_section` in the decisions.

To see what a label will yield after the merge:

```
python -X utf8 -c "import json,sys; sys.path.insert(0, r'<SKILL>/scripts'); from fmb.parse_data import series; d=json.load(open('W/T_data.json')); print(series(d, 'Sequencing Consumables', 'Business Breakdown'))"
```

## 8. What to do with the parse output

There is no stop after parsing: go on to the inputs page (SKILL.md step 2). Before you open it, go through the output once, and tell the analyst in a few sentences what it found. Nothing here waits for a reply except a missing consensus.

1. **No Bloomberg file.** `detect` shows an empty `bloomberg` list, or `parse` shows no `source=bloomberg_md` / `bloomberg_xlsx` line. This is the one case where you ask: say that without printouts the Street columns are empty and blanks fall back to history, and ask for them; build from the other files only if the analyst says so.
2. **Ticker, currency, year end.** `ticker` and `currency`, or that they were not found (a file without `Ticker: ... Equity` / `Currency:` leaves them null; the Setup tab of the page takes them). `fy_end_month` in words and where it came from (CapIQ headers, the end dates of Bloomberg's year and fourth-quarter columns, or the default 12, which `fy_end_assumed` and a `WARNING` flag). A warning that an export's quarters are numbered wrongly means the files were parsed apart: run `parse` again with all of them in one command. When it was assumed, say so: the analyst sets the month in Setup on the page if the year ends elsewhere.
3. **Span.** `first_quarter`, `last_actual_quarter`, `last_estimate_quarter`, and the last `FYxxxx` estimate in `periods` (not printed; read it from the file). The page proposes history from the first quarter of the year three years before the last actual, unless the data's first quarter falls in a later year, in which case it starts there; data starting mid-year leaves empty history columns, and data starting later gives less than three years of history. It proposes `annual_only_years` as the two years after `last_estimate_quarter`. With no estimate quarter in the data (CapIQ actuals only), the last estimate defaults to the fourth quarter two years after the last actual.
4. **Corrections and suspect rows.** Report the `corrections` the parser applied (file, label, period, was -> now) in plain words, and every `unresolved_suspects` entry. Corrections are applied already, and the build notes list them and the unresolved values for the lines the model reads. For an unresolved value, look in the other files in the folder for the figure and give it with `data_fixes`; if it is nowhere, name it in a sentence and go on. A wrong history value flows straight into the model.
5. **Held-back quarters.** A `held_back` quarter, with its `WARNING`: the printouts were probably taken before the report, so the quarter stays an estimate and the model's last reported quarter is the one before. A fresh printout brings it in; say so. The analyst can still move the last reported quarter in Setup.
6. **Disagreeing files and printout dates.** Name the file that carries the later quarter and the lines the older file still estimates (they come back as the open item `data:reported` at `resolve`); and the printouts taken on different dates, with the file that was used.
7. **Files not named for the ticker.** When `detect` lists `not_named_for_the_ticker`, open them before using any, and say in one line what you took or left out. An `other` file that is company data (KPI history, a segment table) joins the parse list; a model, a valuation or a notes export does not.
8. **Odd shapes.** Anything odd in the `sections:` tally or the lines: one-word sections and truncated labels (wrapped labels), a page whose values landed in the wrong periods, half-year ids, periods without `end` dates. Fix these in the source file, not in the JSON.
9. **Files used.** The files and the source each was read as (the `per_file` lines), so the analyst can see which vintage won.

Never fix values by editing the JSON. Fix the source file (join a wrapped label, restore a decimal, correct a header) and re-run `parse`, so the data file stays reproducible from the exports; figures the files cannot give go through the decisions (`data_fixes`, `kpi_history`).

## 9. Known limitations

- Semi-annual periods: `2024 H1` headers are parsed into ids like `1H24` (with an `end` only when the printout has a dates row), left out of `first_quarter` / `last_actual_quarter`, and ignored by the period axis and `hist_only()`. The model is quarterly; a half-year reporter needs quarterly figures given through `kpi_history` in the decisions or a converted export.
- Missing period-end dates: a printout without a dates row, or a grid without one, leaves `end: null`. `PeriodAxis.build()` then derives the missing ends: thirteen weeks (91 days) after the previous period end when that end is not a calendar month end (52/53-week calendars keep their rhythm), otherwise the fiscal month end. Weeks in period come from consecutive ends, so a 14-week quarter and a 53-week year appear only where the data's dates say so. `fy_end_month` falls back to 12 when no file supplies it (`fy_end_assumed` is set only for a CapIQ sheet read with no evidence; a plain fallback to 12 in `merge()` leaves it false).
- KPI history is not in the Bloomberg and CapIQ exports: they carry financial lines and Bloomberg's `Segment Revenue`, `Business Breakdown` and `Regional Breakdown` blocks, not operating KPIs such as subscribers, ARPU or instrument placements. Look in the folder first: another file with period columns is read as a grid (section 4). For history no file has, give it through the decisions key `kpi_history`: `{"<data label>": {"1Q25": 410, "2Q25": 425}}`, which replaces that label's whole series, so give every period; the label is matched exactly as typed against the data label of the revenue or cost line (`references/inputs-page.md`).
- Duplicate labels: `Revenue` exists in `Highlights` and inside segment blocks, `Total Assets` can sit under a sub-header section. Name the data section when a label is ambiguous and check the result with `fmb lines` and `series()`.
- `Ticker:` needs the `Equity` suffix; `Currency:` takes the first two or three capital letters after it.
- csv is read as UTF-8 with BOM tolerance; a legacy `.xls` needs `xlrd`; any other extension stops `parse` with `unsupported file type`.
- A header beyond row 40 (Bloomberg and other grids) or row 60 (CapIQ), or labels outside column A, give an empty parse with no warning.
- Nothing is deduplicated: the same label from three printouts gives three line records, resolved only by the rules in section 6 and 7.
