---
name: financial-model-builder
description: Builds a cased three-statement equity research model in Excel (Revenue Build, Margin Build, Drivers & Casing with Bear/Base/Bull or five cases, a Variance tab against consensus, side builds, Tearsheet with blended price targets and risk/reward, DCF, income statement, cash flow, balance sheet) formatted exactly like the analyst's reference model, from Bloomberg consensus first, then any other data file in the folder, CapIQ last, plus the analyst's own drivers typed into a simple inputs page that opens in the browser; writes a build notes PDF beside the model. Use this whenever the user wants to build, rebuild, refresh, roll forward or extend a financial model, earnings model, 3-statement model, DCF, tearsheet, revenue or margin build, driver casing, or mentions Bloomberg consensus or CapIQ statements for a company, even when the word "model" is not used. Invoked as /financial-model-builder TICKER from any folder.
argument-hint: [ticker]
compatibility: Python 3.10+ with openpyxl (and xlrd for .xls exports). On Windows, Excel with pywin32 recalculates and checks the model (pypdfium2 for snapshots). Elsewhere, a cloud session included, the skill's own calculator does, and only snapshots need LibreOffice
---

# Financial model builder

Ticker for this run: `$ARGUMENTS`. When that is empty, or still a placeholder, it is the company the conversation is about; ask only if that is unclear.

You build the analyst's model, in their format, from their numbers. The reference layout is encoded in the scripts: every tab, row pattern, font, fill, number format and colour rule is reproduced by code, so your job is orchestration and judgment, not formatting. The analyst gives the estimates on one inputs page. A cell they leave blank is filled by a stated rule (what the page says for that driver, then consensus, then the company's recent history) and every fill is listed in the build notes. You never invent a driver value.

## Rules that do not bend

1. **Nothing the analyst receives reveals an AI or a tool.** The workbook carries no comments, notes, sources or metadata from you: the only comments are the analyst's own from the inputs page, and the author stamp is their name. The build notes PDF reads as an analyst's own working notes. `verify` scans for fingerprints; a failed scan is a failed build.
2. **The format is the reference model's.** Blue = typed input, black = calculation, green = link from another sheet; Arial 11; gridlines off; navy section headers; period columns quarter-quarter-quarter-quarter-year. The scripts do this. Never restyle or hand-edit the built workbook; change the inputs and rebuild.
3. **One page, then straight through.** Everything the analyst decides is on the inputs page. Do not interview them in chat first. When they press Done, the page goes away and you build to the end without check-ins: resolve, build, verify, fix, notes, deliver. Ask a question only when an open item blocks the build and neither the data nor the folder settles it, and then ask one specific question.
4. **Source order: Bloomberg consensus, then any other file in the folder, then CapIQ.** A CapIQ export only fills what the others lack. The parser and the build enforce this whatever order the files are named in.
5. **Works from any folder.** Run everything through the skill's own script; assume nothing about the folder's layout. If the project has its own rule for where outputs are saved, follow it.

Every command is `python "${CLAUDE_SKILL_DIR}/scripts/fmb_cli.py" <command> ...`, run from the working folder. Below, `fmb` stands for that prefix. The skill folder is the one this file sits in: if the path above did not come through as a real folder, use that one. `fmb doctor` prints it as `skill`, and the references write it as `<SKILL>`.

## In a cloud session

Only when `echo "$CLAUDE_CODE_REMOTE"` prints `true`; otherwise skip this section. The machine is a fresh Linux one without Excel, the analyst cannot open a page it serves, and its files go when it does. The workflow below holds, with these differences:

- **Start.** `fmb` is `python3 "${CLAUDE_SKILL_DIR}/scripts/fmb_cli.py"`. Run `fmb doctor`, then the `install` line it prints (`python3 -m pip install --break-system-packages openpyxl xlrd`). Write nothing into the skill's folder.
- **Files.** Look in the working folder first. If the printouts are not there, ask the analyst to attach them: the Bloomberg consensus printouts, quarterly and annual (needed), and, where they have them, the CapIQ export and any KPI, segment or guidance file. To change or refresh a model built before, also the files handed over with it: `T_data.json`, `T_model_inputs.json`, `T_model_inputs.page.json`, `T_model_inputs.decisions.json`; a refresh parses every printout and export again, the new ones and those still in use.
- **Step 2, in the chat instead of on the page.** `fmb inputs W/T_data.json --out W/T_model_inputs.json --answers-only [--set key=value ...]` writes the answers with the page's own proposals, and `resolve` lists the drivers it proposed. Then ask once, in one message: the setup (three or five cases, price targets, multiple, long or short, share price, the name to stamp as author), the figures or a rule in words for each proposed driver and case, drivers to add or drop, and multiples, weights, DCF inputs, side builds and extra Variance rows if they want their own. Say that what they leave out comes from consensus. Write what they said to `W/said.json` (the shape of the answers file, holding only what was said; `references/inputs-page.md`, section 1), run the same command again with `--figures W/said.json`, and go on from step 3. Whatever has no place on the page is refused by name with nothing written, and `left_open` lists what the page would have asked about. The same file can be run again without harm, so add to `W/said.json` as the analyst says more. An analyst who would rather fill in the grids gets the page as a file: `--export W/T_inputs.html`, sent with SendUserFile; Done saves `T_model_inputs.page.json`, which they attach and you put in `W` before running `--answers-only`.
- **Step 4 is the same, checks included.** `verify` and `cases` run on the skill's own calculator (`engine` in the report) and write each result into the workbook; `ok` must be `true` as anywhere else. If `cases` prints `cases_equal`, the cases have no figures of their own that reach those price targets: say so before delivering. If a side build uses a function the calculator does not know, the report names the cell and the function: write it with ordinary ones (the list is in `references/excel-automation.md`). `snapshot` needs LibreOffice, which `doctor` says how to install; it is a look at the page, and the build does not wait for it.
- **Deliver** with SendUserFile: the model, the build notes PDF, and the four JSON files named above, which the next change needs. Say that Excel recalculates the model when it is opened, and that a live price loads only in an Excel with the feed.

## Files of one build

Keep them together in one folder, `models/<TICKER>/` under the working folder unless the project says otherwise (called `W` below; `T` is the ticker):

| File | What it is |
|---|---|
| `T_data.json` | the parsed data (`parse`) |
| `T_model_inputs.json` | the page's answers, written when the analyst presses Done |
| `T_model_inputs.page.json` | the page's own saved state. **Never read it** (it can hold a pasted picture); the scripts use it to reopen the page as it was |
| `T_model_inputs.decisions.json` | your decisions on what the page left open. You write this file |
| `T_model_inputs.resolved.json` | answers plus decisions as model inputs (`resolve`) |
| `T_spec.json`, `T_model_data.json` | the build's spec and the history it types in (`spec`) |
| `T_model_<YYYY-MM-DD>.xlsx` | the model, with a `.map.json` beside it for the later steps |
| `T_build_notes_<YYYY-MM-DD>.pdf` | the build notes, delivered with the model |

## Workflow

### 0. Orient
`fmb doctor` reports the skill folder (`skill`), Python packages and Excel. If it prints an `install` line, run it. On a computer that is not a Windows one, `verify` and `cases` run on the skill's own calculator (`engine`). On Windows without Excel the model still builds and the notes are still written; recalculation, the checks, case values and snapshots are skipped, `verify` says so with `"recalculated": false`, and you tell the analyst to open the model in Excel and read the check rows.

### 1. Find the data and parse it
`fmb detect . --ticker T` walks the folder and sorts the company's files:

- `bloomberg`: consensus printouts (Markdown or text) and Bloomberg Excel exports. Read first.
- `other`: any other spreadsheet or CSV with period columns, each with a look at its sheets and line names. **You judge these**: company data the model can use (KPI history, segment detail, a guidance or estimates table) joins the parse list; a model, a valuation, a notes export does not. Open the file if the look is not enough.
- `capiq`: CapIQ exports. Read last.
- `models`, `old_inputs`: never parsed. An old inputs workbook can be carried over (see Refresh).
- `unreadable`: files named for the ticker that could not be opened (damaged, password-protected, too large), with why. Nothing is taken from them: name them to the analyst.
- `parse`: the Bloomberg and CapIQ files, ready to hand over; add the `other` files you accepted.
- `not_named_for_the_ticker`: data files that do not name the ticker; look before using any.

No Bloomberg consensus in the folder: say so and ask for the printouts before going on (without them the Street columns are empty and blanks fall back to history); build from the other files only if the analyst says to.

`fmb parse <files...> --out W/T_data.json` merges the files and prints the ticker, currency, fiscal year end, first quarter of history, last reported quarter, last estimate quarter, each file's own last reported quarter, and warnings. Tell the analyst in a few sentences what it found, and put every `WARNING` in plain words, because each changes what the model shows:

- a quarter **held back as an estimate**: one file has only a balance-sheet date for it (an annual CapIQ export carries the latest balance sheet) and no file has reported revenue for it. The printouts were probably taken before the report; a fresh printout brings the quarter in.
- files that **disagree on the last reported quarter**: the latest is taken as reported, and lines only the older file has keep that file's estimate for the quarter (step 3 lists them as the open item `data:reported`).
- printouts **taken on different dates** (different estimates for the same figure).
- **lost decimal points** (7300 printed for 73.00): the ones the parser could place are put back and shown as was -> now; the ones it could not place stand as printed. Both kinds are listed in the build notes for the lines the model reads, so name them in a sentence and go on.

Do not wait for a reply to these; the page shows the last reported quarter in Setup, where the analyst can change it. `references/data-parsing.md` has the layouts and quirks.

If the analyst asked you to stop once the data is parsed, stop here: say which files feed the model and in what order, what the parse found, and that the inputs page is the next step whenever they want to go on.

### 2. Open the inputs page and wait for Done
```
fmb inputs W/T_data.json --out W/T_model_inputs.json [--set key=value ...]
```
Run it **as a background command**: it serves the page and stays up until the analyst presses Done. The browser opens on its own; the first line printed is `{"page": "<address>", ...}` in case they need the address. Tell the analyst in two lines that the page is open, that anything left blank comes from consensus, and to press Done when finished. Then wait for the command to end. Do not ask questions in the meantime.

`--set` pre-fills what the analyst already said in chat so they do not type it twice, for example `--set cases=3 --set metric=P/E --set position=Short --set fallbackPrice=131.50`. Keys are the Setup boxes: `ticker, currency, units, lastReported, through, annualYears, cases, target1, target2, metric, position, company, exchange, priceFeed, priceSource, fallbackPrice, historyStarts, annualHistory, fyEnd, author, comments, coverTab`.

What the page holds, so you know what never to ask in chat: Setup; revenue and cost drivers (the "+" adds one: a name, how it shows up on the build in plain words, a casing toggle, a grid of cases by period, a box of words beside the grid for how to fill the blanks and spread the cases, and comments that can be generated and dragged onto cells); income statement, balance sheet and cash flow drivers (casing toggle, one-line grid, where blanks pull from); multiples, case weights and DCF inputs; Variance tab rows; side builds; a box for buyside numbers pasted as a picture; anything else.

When the command ends:

- exit 0, `"status": "done"`: the page has closed itself. Go straight on.
- exit 2, `"status": "closed"`: the tab was closed without Done, or the page sat open with no sign of life past the idle limit. What was typed is saved. Say so in one line; run the same command again when the analyst wants the page back. The same goes for `"unopened"` (nobody opened the address) and `"timeout"` (twelve hours without Done).

If `W/T_model_inputs.json` is already there and the analyst says they pressed Done (or tells you to carry on from their answers), do not open the page again: go to step 3. Running `inputs` on an existing answers file reopens the page as it was left, which is how the analyst changes an answer later.

### 3. Read the answers and settle what is open
```
fmb resolve W/T_model_inputs.json W/T_data.json
```
prints how each driver was read (`drivers`, `statement_drivers`) and three lists of items, each `{id, kind, text, about, needs}`:

- `open`: words the reader could not turn into model inputs on its own. **Every one must be settled before building.** Write the decision into `W/T_model_inputs.decisions.json` under the key `needs` names, add `"settled": {"<id>": "one line on what was done"}` where `needs` asks for it, and run `resolve` again. Repeat until `open` is empty.
- `check`: read automatically. Read each `about` once against the analyst's words (`text`); if it was read wrong, override it in the decisions.
- `blocking`: ids the build refuses to go past: a driver whose "how it shows up" could not be read, or one aimed at a line that adds up its parts (`drv:`); a side build that cannot be built as written (`side:spec`, `side:link`); an extra Variance row whose Street column would not be the same measure as the model row (`vrow:spec`); a part of your own decisions file that is not written the way it is read (`dec:shape`) or that names a case, a price target or a driver the model does not have (`dec:names`); and anything else that stops the model being put together (`dec:build`, whose `text` is what stopped it). `resolve` tries the build each time, and the build stops at the first thing it cannot take, so these can come one at a time. `spec` exits with code 2 and prints the same list, each item with its `text` and `needs`, while any is left; the file `resolve` writes carries the list too (`blocking`), so it cannot be built past them either.

Typed numbers are never changed. A decision interprets words, places a driver, or supplies something the data lacks; it does not replace an estimate. When the analyst's words can mean two different models and nothing in the data or folder decides it, ask them one specific question in chat, then write the decision. Do not reopen the page for that.

The decisions you will write most (all keys, with examples, in `references/inputs-page.md`):

| Open item | Decision |
|---|---|
| `drv:<id>` a driver's "how it shows up" | `drivers[<id>] = {"type", "target", "format", "read"}`; a line that does not exist yet goes in `revenue_tree_add` / `cost_tree_add` (`fmb lines W/T_data.json <words>` finds its data label) |
| `fill:<id>` how to fill blanks, how cases differ | `driver_fill[<id>] = {"base": {...}, "cases": {...}}` |
| `side:<n>` a side build | `side_builds_specs` (the tab) and `driver_links` (the driver cells that read it); `references/side-builds.md` has the format, and its section 6 the way from a description in words, with or without its figures, to the tab |
| `vrow:<n>` an extra Variance row | `variance_tab.extra_rows`. Street and Mine must be the same measure, whether the Street figures are given with the row or read from a consensus line: an amount on the line itself, a rate on the rate row under it (`"sub": "pct_yoy"` for growth, `"pct_of"` for a margin). A row that is refused (`vrow:spec`) says how to write it |
| `screenshot` buyside numbers pasted as a picture | read the picture (`T_model_inputs_buyside.png` beside the answers); each line becomes an extra Variance row carrying the buyside figures |
| `data:reported` a reported quarter some files still estimate | tell the analyst a fresh printout is the clean fix; meanwhile `data_fixes` with reported figures found in the folder |
| `multiples`, `dcf`, `weights`, `setup:<key>`, `cell:...` | the matching key (`multiples`, `dcf`, `weights`, `setup`, `values`), then `settled` |
| `anything_else` what the analyst wrote in the free box | act on each thing through the key it belongs to, then `settled`. Guidance or a buyside figure becomes an extra Variance row with the figures under `street`: growth guidance of 5.5% is `{"line": "total_rev", "sub": "pct_yoy", "kind": "pct", "street": {"FY2026": 0.055}}`, a level goes on the line itself |
| `dec:shape`, `dec:names`, `dec:periods` a part of your decisions that was not read | write it the way `references/inputs-page.md` shows; that part is not used until it reads cleanly |
| `dec:build` the model cannot be put together as things stand | put right what its `text` names in the decisions (where it names no part, take the decisions' parts out one at a time to find the one); nothing under `settled` closes it |

While you read the answers, run through `references/review-checklist.md` (inputs that contradict history, guidance or consensus; fiscal-calendar quirks; one-offs in history; things the analyst may have missed). What you find does not stop the build: put each point, in one plain sentence, under `"notes": [...]` in the decisions. They are printed in the build notes under Points to check.

### 4. Build, verify, fix
```
fmb spec   W/T_model_inputs.json W/T_data.json --out W/T_spec.json --data-out W/T_model_data.json
fmb build  W/T_spec.json W/T_model_data.json --out W/T_model_<YYYY-MM-DD>.xlsx
fmb verify W/T_model_<YYYY-MM-DD>.xlsx W/T_spec.json
fmb cases  W/T_model_<YYYY-MM-DD>.xlsx W/T_spec.json
fmb notes  W/T_spec.json W/T_model_<YYYY-MM-DD>.xlsx --data W/T_data.json
fmb verify W/T_model_<YYYY-MM-DD>.xlsx W/T_spec.json
```
- `spec` compiles the inputs and prints one JSON object: the files it wrote, what filled the blank cells (`filled_cells`), what it could not fill (`left_blank`), `variance_tab_warnings` and `points`. All of it goes into the build notes; read it, because a surprising fill usually means a decision is wrong. Two kinds of point are yours to put right before building, not to pass on: parts that do not add up to their line (or revenue lines that do not come to the revenue reported), and a driver no line reads. It writes its two files together or not at all. With exit code 2 it wrote nothing (`not_written`): it prints the blocking items, or the part of the decisions it cannot build as written and how to write it, or says that a file it was given is not what its place takes (the answers first, the data file second; it names what the file is), or that an output was named over a file it reads. Put that right, then `resolve` and `spec` again. A spec still in the folder from an earlier run (`left_from_an_earlier_run`) is not what the inputs build now: never run `build` on it. Exit code 1 with an `error` object is an error of the command's own (the traceback is on stderr); its `python` line names what it stopped on, most often a part of the decisions written another way than the reference shows it; `at` says where in the tool it stopped, and `what_to_do` what to check (for a file that could not be opened or written, the path and the file itself).
- `build` writes the workbook from the two files `spec` wrote. It refuses (exit code 2) a first file that is not a spec, and a second file that is left out while the spec reads history, is the data file `parse` wrote, or holds none of the history the spec reads; an `--out` over one of the two files is refused as well. Any command given fewer files than it needs refuses the same way, naming the files it was not given and how it is run. `verify` recalculates it in a private Excel (elsewhere than on Windows, with the skill's own calculator) and must end with `"ok": true`: no error cells, every `check` row at zero, no circular reference, no fingerprint, no folder path recorded in the file, the Variance tab consistent with the model, and Total Revenue the same on the income statement and the Revenue Build (a `revenue_tie` line appears only when it is not: a revenue line is counted on one sheet and not the other, so fix the tree). `case_metrics` says whether each case's block on the Tearsheet holds that case's own figure: `"typed": false` after the first `verify` is expected, because `cases` is what types them in; after `cases` it must be `true`. A `price` line is not a failure: the model has no share price yet (the live feed is not loaded and no fallback was typed), so cells that divide by the price wait for it; tell the analyst which cell takes it. `"recalculated": false` means nothing recalculated the model, and `not_recalculated` says why: on Windows `ok` then covers only what can be read without Excel, so say that the checks were not run; elsewhere `ok` is false until it is put right.
- A failure is fixed in the decisions or the data, then `resolve`, `spec`, `build` again. A check that does not tie to zero is always a defect; never deliver around it.
- `cases` flips each case, recalculates and writes each case's valuation metric into the Tearsheet; a `not_filled` entry names a target it could not fill and why, which is a defect to fix. `notes` writes the PDF beside the model (a model that is not there, or is not a workbook, is refused) and prints `wrote`, `pages` and `sections`; a `case_blocks` line means the case blocks still read the selected case (run `cases`, then `notes` again; on Windows without Excel the notes say it instead), and `side_build_rows_without_figures` lists side-build rows the analyst has to type (they are also in the notes under Left for you to fill). The second `verify` confirms the delivered file.
- Look at the result once: `fmb snapshot <model.xlsx> "Tearsheet!A1:S60" ts.png` (also Revenue Build, Drivers & Casing, Variance, DCF) against `references/format-spec.md`.
- Excel: the scripts start their own private Excel on a copy of the model in the temporary folder, put the saved copy back in the model's place and close that Excel, so a folder synced to a cloud drive works like any other. Never attach to, close or kill an Excel the analyst has open, and run one Excel command at a time. If `verify` or `cases` says the model is open in another program, the analyst has it open: ask them to close it, then run the command again. `references/excel-automation.md` covers failures.

### 5. Deliver
The model and the build notes PDF, side by side. Report in chat, briefly: what was built, that it verified, each case's value, what is left for the analyst to type (blank multiples or DCF inputs, the price cell, drivers nothing could fill), and the points to check. None of that goes into the workbook.

Two things worth telling a first-time user: the case toggle is cell B5 of Drivers & Casing (Excel refuses a name that is not one of the cases), and on the Variance tab each projected period has its own case toggle, changed by typing the case name into that period's cell.

### Refresh or roll forward
New printouts in the folder: `detect`, `parse`, then `inputs` with the same `--out`. The page opens with everything typed before, and the last reported quarter moves on by itself. The decisions file stays in force; `resolve` shows what is newly open. A model designed in the older Excel inputs workbook is carried over with `fmb inputs W/T_data.json --out W/T_model_inputs.json --from <old_inputs.xlsx>` (the legacy `inputs1` / `inputs2` commands still write that workbook, and `spec` still reads one). `--from` is read the first time the page is opened for that `--out`; later runs go on from what was typed on the page, and `--restart` starts again from the workbook.

## Judgment calls that are yours

- Turning the analyst's words into a driver: its type, the line it drives, and the formula when no type fits (`custom`, in the engine's mini-language; `references/model-logic.md`). Translate; never ask them to learn the language.
- A side build described without its figures: look for them on the page and in the folder; never make them up. `references/side-builds.md`, section 6, says when to ask and when to leave the rows for the analyst to type.
- Reshaping the revenue or cost tree when a driver needs a line the proposal lacks. Add lines with `revenue_tree_add` / `cost_tree_add`; replace the whole tree only when the proposal is wrong throughout.
- History the files do not have for a KPI: look for it in the folder first (`kpi_history` in the decisions); ask only if it is nowhere.
- The company's non-GAAP convention: the build reads from history whether adjusted figures add stock compensation back. If the notes show it read this wrong, set `setup.adj_sbc_addback` to `"Y"` or `"N"`.
- The analyst wants the old layout with variance and delta rows on the build sheets: `setup.build_rows = "full"`.
- Fiscal calendars come from the files' period-end dates; never assume December.
- If Excel automation fails on Windows, the model file is still valid: say that verification was skipped and why.

## References

- `references/inputs-page.md`: the page, the answers file, every open item and every key of the decisions file, with examples.
- `references/model-logic.md`: period axis, formula mini-language, driver types, fill rules, statements, Variance tab, DCF and Tearsheet mechanics.
- `references/side-builds.md`: writing a side-build tab (cells and period tables) and linking drivers to it.
- `references/data-parsing.md`: Bloomberg, CapIQ and other-file layouts, the parsed data file, source order, known export quirks.
- `references/format-spec.md`: the reference model's layout and styles, tab by tab, with the checklist for the visual check.
- `references/review-checklist.md`: what to look for while reading the answers.
- `references/excel-automation.md`: how verification, snapshots and case values use Excel, what does the same work where there is none, and what to do when it fails.
- `references/inputs-workbook.md`: the older Excel inputs workbook (legacy flow and carry-over).
