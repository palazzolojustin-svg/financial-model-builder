# Excel automation: verification, snapshots, per-case values

The model is written by the spreadsheet library, which stores formulas but no results. Excel is used
afterwards to recalculate and check the workbook (`verify`), to read each case's valuation metric into
the Tearsheet (`cases`) and to render tabs to PNG (`snapshot`). `fmb <command>` stands for
`python "<SKILL>/scripts/fmb_cli.py" <command>`, where `<SKILL>` is the skill folder (`fmb doctor` prints it
as `skill`).

Contents: the private Excel session; verify; cases; snapshot; doctor and fallbacks.

## The private Excel session

All Excel work goes through `fmb.excel.ExcelSession`. It starts its own Excel process and attaches to
that process only; it never attaches to an Excel the analyst has open. Plain COM activation
(`DispatchEx`) loads every add-in; the Capital IQ add-in opens a sign-in web view, Excel never
registers with COM, the call fails with "Server execution failed" and a hung EXCEL.EXE stays behind.
So the session runs `EXCEL.EXE /x /safe /automation [/r] <workbook>`: `/x` a new instance, `/safe` no
add-ins or templates, `/r` read-only (`snapshot`). It finds that process's `EXCEL7` window, attaches
with `AccessibleObjectFromWindow` (90 seconds for each wait) and clicks away the process's own
dialogs, such as the "recovered files" message, so nothing shows on the analyst's screen. A window
that goes away while the windows are read or a dialog is dismissed (the message closes on the first
key) is a look lost, not a failed session: the next look comes half a second to a second later.
Only the errors a call on a window raises are passed over this way (the window library's own
error and the system's); anything else is a fault and stops the session at once. The last error
passed over that was not a window's having gone (the system's error 1400, which is routine while
the start-up dialogs close) is named in the message of a start that times out, so the message
points at what held the start up; when every call passed over was a window that had gone, it names
none. A dialog whose buttons could not be listed is left for the next look, not closed unseen.

Excel does not open the model where it lives. The session copies it into a folder of its own under the
machine's temporary folder and opens that copy; when Excel has closed, a copy that was saved is written
beside the model and renamed over it, in one step, and the temporary folder is removed. This is what
makes a working folder kept in step with a cloud drive (OneDrive, SharePoint, Dropbox) behave like any
other: opened in place there, Excel saves every change as it is made (a case flipped half-way through
`cases`, the stand-in price of `verify`) and can drop the session. It also means a command that fails
midway leaves the model exactly as it was. A command that saves (`verify`, `cases`) first makes sure
the model can be replaced: when another program holds it (the analyst has it open in Excel) or it is
marked read-only, the command stops with "... cannot be written: it is open in another program", before
Excel starts. `verify` reports that as the reason under `not_recalculated`; `cases` raises it. Ask the
analyst to close the model and run the command again. `snapshot` only reads, so it works on a model
that is open elsewhere. If the temporary folder cannot be used, the model is opened where it is; on a
machine whose Excel will not open files from the temporary folder, setting the environment variable
`FMB_EXCEL_IN_PLACE=1` does the same. A session that cannot start removes its copy, and a saved copy
that is not a workbook is never put in the model's place: the command stops and the model stays as it was.

Inside a session alerts, visibility and `EnableAutoRecover` are off (the last only outside a save), so automation sessions write no
auto-recovery files. On exit the workbook is closed without saving, Excel is quit, and the session's own
process is stopped if it still runs after 15 seconds. An Excel that had to be stopped leaves its workbook
in Excel's list of documents to recover, and every later start would open on the "recovered files"
message; `forget_recovery` takes the session's own copy out of that list. An entry goes only when it
names the session's temporary folder, a random name of eight characters or more between two path
separators, which no document of the analyst's carries; nothing is taken out when the model was opened
where it is. After a save, `close()` calls `strip_recorded_path` on the copy (see Package checks) and puts the
copy in the model's place.

Rules:
- Never close, kill or drive an Excel you did not start. A force-killed normal Excel counts as a
  crash and can disable the analyst's add-ins.
- Run one Excel-using command at a time. Two sessions starting together can time out.
- Starts Excel: `verify` on Windows (not with `--no-recalc`; saves), `cases` (saves), `snapshot`
  (read-only). Does not: `summary` (reads saved values, so run it after `verify` or `cases`), `notes`
  (`pdf_notes.py` writes the PDF with the standard library; with a model file it reads saved values
  and the map), `doctor`, `detect`, `parse`, `inputs`, `resolve`, `spec`, `build`.

## verify

`fmb verify <model.xlsx> [spec.json] [--no-recalc]` prints a JSON report. Give the spec: without it
the circular cells are not ordered by side build and the Mine and Street checks do not run.

- `static` (formulas read as text): `issues` (a formula naming a quoted sheet that does not exist, or
  holding `#REF!` or `#MISSING`); `colour_violations` (past column C, on sheets other than Tearsheet
  and the `|` dividers: a cross-sheet formula coloured blue, a local formula coloured green);
  `fingerprints` (text cells, cell notes and the properties creator, lastModifiedBy, title and
  description that match the pattern `FINGERPRINTS` in `scripts/fmb/verify.py`, which names an AI
  tool, a model vendor and the spreadsheet library); `creator` and `lastModifiedBy` as found. The
  code does not compare them with the analyst's name; read them against the author on the page.
- `recalc`, after `CalculateFullRebuild()`: `circular` (each sheet's `CircularReference` cell, read
  before any stand-in price); `errors` (every error value in every sheet's used range, as
  `Sheet!A1: #REF!`); `warnings` (only when there were errors: a `#DIV/0!` on a variance row, meaning
  a column B label starting `% `, `$ `, `bps`, `yoy`, `qoq`, `ex-sbc` or `incremental`, moves out of
  `errors`); `checks` (`{"Sheet rN": [values]}` for
  every row labelled `check`/`Check`, the numbers from column D on); `price_blank`, `price_pending`.
  When Excel was not driven (`--no-recalc`, a machine that is not Windows, or an Excel that could not
  be started), `recalc` holds only `skipped`, with the reason.
- `recalculated`: true when Excel recalculated the workbook. When false, `not_recalculated` says why
  and that the error cells, the check rows and circular references were not looked at.
- `price`: a sentence, present only with `price_blank`.
- `package`: `fingerprints` and `recorded_path`.
- `circular`: a sentence, present when Excel finds a loop: "Excel finds a circular reference ... and
  names these cells, the likeliest first", then the cells. Excel names one cell per sheet, and with a
  real loop it can also name cells that only wait on it, so the cells are ordered: side-build tabs
  (the `name` of each spec `side_builds` entry), then `Drivers & Casing`, then the rest.
- `variance_tab`: `{}` without a `.map.json` beside the model or without a `variance` entry in it, `{"skipped": ...}` if the check
  raised, else `issues` and `basis` (and `values`, reading "not compared", when the workbook was not
  recalculated: the Mine and Street figures are then not compared).
- `check_failures`: check rows with a value beyond 0.5, when any.
- `ok`.

`ok` is false when `static.issues`, `static.fingerprints`, `recalc.errors`, `recalc.circular`,
`package.fingerprints` or `variance_tab.issues` is not empty, when `package.recorded_path` is true,
or when a check row is beyond 0.5. It stays true with `colour_violations`, `warnings`, `price`,
`variance_tab.basis` and a skipped recalculation, so a report with `"recalculated": false` is not a
verified model: say that the checks were not run and that the analyst should open the file in Excel. A false `ok` is a defect to fix before delivering. The recalculated workbook
is saved, so the file carries values for anyone who opens it without recalculating.

Share price. The private Excel has no add-ins, so the Tearsheet price cell `D39` (live feed, falling
back to `F39`) cannot load the feed. When `C39` reads `Current Px` and `D39` is not a number above
zero, the model has no price, and every cell that divides by it errors. `verify` then types 100 into
`F39` (or into `D39` when it holds no formula), recalculates and scans again: cells still in error
become `errors`, cells in error only before the stand-in go to `price_pending`. It then puts back
what the cell held (its formula, or nothing), recalculates and saves, so the stand-in is not in the file. `price_blank` names the cell
(`Tearsheet!F39`). This is not a failure; tell the analyst which cell takes the price.

Package checks. `package_checks` scans `docProps/*`, `xl/workbook.xml` and `[Content_Types].xml` of the
saved zip for `FINGERPRINTS` (`package.fingerprints`) and looks for `absPath` in `xl/workbook.xml`
(`package.recorded_path`). Excel writes the folder a workbook was saved in on every save, and that
folder names the user profile (here, the temporary folder the session worked in). `strip_recorded_path`
rewrites the zip without that block after each save by `verify` or `cases`, before the copy goes back
to the model's place, retrying for about 10 seconds if the file is locked. A `recorded_path` of
true means the strip failed; run `verify` again.

Variance tab checks. `variance_checks` runs on the saved values. `issues`: the scenario cell is not 0;
the what-if table holds no data-table formula; with the spec, a Mine cell, for each driver block, spec row and
period, is not a number or (when `Drivers & Casing!B5` equals the spec's `active_case`, Base if unset)
differs from the model line it reads by more than 1e-6 relative (five are listed, then a count).
`basis`, which does not change `ok`: where a spec row carries reported Street figures and their mean
gap to the model's history is above 1%, a line says the Street column is likely on a different basis.
`notes` prints the same lines when it is given the model file.

## cases

`fmb cases <model.xlsx> <spec.json>` reads `<model>.map.json` and, in one session: sets the Variance
scenario cell to 0 if it is not (it is not put back); remembers `Drivers & Casing!B5`, the case toggle;
types each spec case into `B5`, recalculates in full and reads the line `tearsheet.metric_line` of the spec
on `metric_sheet` (Income Statement by default) in each target block's `metric_period` column; puts the original value back into `B5`; writes each value into the cell
the map gives at `tearsheet.metric_cells[case][block label]` (for example `E5` for Base, first block) as a typed input,
blue and bold, numbers only; recalculates and saves once. It prints `{case: {block label: value}}`,
plus `not_filled` (`{target or "target, case": why}`) when a target's metric line or period column is
not in the map, or its cell shows an error: those Tearsheet cells stay empty, so fix the cause and run it again. The statements calculate only the active case, so each
case's value is typed in.

## snapshot

`fmb snapshot model.xlsx "Tearsheet!A1:AF60" out.png [scale]` needs Excel, pywin32 and pypdfium2. In a
read-only session it sets the sheet's print area to the range, fits it to one landscape page, exports
a PDF to the temporary folder and renders page 1 to `out.png` with pypdfium2 (`scale` 2.0 by default).
Nothing is saved. Use it on Revenue Build, Drivers & Casing, Variance, Tearsheet and DCF and compare
with `references/format-spec.md`. `evals/spot_regression/style_diff.py` prints the style differences
between the reference model and a rebuild.

## doctor and fallbacks

`fmb doctor` prints `python`, `platform`; `openpyxl`, `xlrd`, `win32com`, `pypdfium2` (true when
importable); `excel` (on Windows the path, or "not found" with the reason; elsewhere "not found",
because Excel is driven on Windows only); `can_build` (openpyxl), `can_verify_in_excel` (Excel and
pywin32), `can_snapshot` (that plus pypdfium2); and an `install` line when a package the machine needs
is missing (openpyxl and xlrd everywhere, pywin32 and pypdfium2 on Windows). It does not check the PDF
writer: `pdf_notes.py` uses only the standard library, so `notes` runs anywhere.

Without Excel the model still builds and the notes are written. Say that recalculation, checks, case
values and snapshots were skipped, and that the analyst should open the file in Excel, press F9 if
needed, and read the check rows. `verify` still runs its static and package checks and reports
`"recalculated": false` with the reason. If Excel is installed but a session cannot start
or attach, `verify` reports `"recalculated": false` with the cause, `cases` and `snapshot` raise an
error with the cause, and the model file is unchanged: say what was skipped and why.
