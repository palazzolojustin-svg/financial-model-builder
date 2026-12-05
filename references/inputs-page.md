# The inputs page, the answers file and the decisions file

The inputs page is where the analyst designs the model: one page in the browser, Done at the bottom. This file covers what the page holds, what comes back, how `resolve` reads it, every kind of open item, and every key of the decisions file you write to settle them. Code: `scripts/fmb/inputs_page.py` (state and reading), `page_server.py` (serving), `fill.py` (blank cells), `assets/inputs_page.html` (the page).

## Contents

1. Running the page
2. What the page holds
3. The answers file
4. `resolve`: what it prints
5. Open items, by kind
6. The decisions file, key by key
7. Fill rules
8. Where comments land
9. A worked example
10. Limits to remember

## 1. Running the page

```
fmb inputs W/T_data.json --out W/T_model_inputs.json [--set key=value ...] [--from old_inputs.xlsx]
```
Run it as a background command. It starts a small server on this machine only (127.0.0.1, a free port, an address with a random key), opens the browser, prints `{"page": "<address>", "waiting_for": "Done on the page"}` and waits. It ends in one of four ways and prints `{"status", "answers", "next" | "note"}`:

| Status | Exit | Meaning | What to do |
|---|---|---|---|
| `done` | 0 | Done was pressed; the page showed a closing line and tried to close its tab | go on with `resolve` |
| `closed` | 2 | the tab was closed or left without Done (noticed within about 20 seconds), or an opened page sent no sign of life for the idle limit (120 minutes, `--idle-minutes`) | tell the analyst; run the same command again when they want it back |
| `unopened` | 2 | nobody opened the address within the idle limit | run it again and give the address |
| `timeout` | 2 | the session ran 12 hours without Done | run it again |

Whatever was typed is saved about a second after each change to `T_model_inputs.page.json`, so every reopening starts where the analyst stopped; a reload of the tab also shows the latest. Do not read that file: it is the page's own state and can hold a pasted picture. Other options: `--no-open` (do not open a browser), `--port N`, `--state-only` (write the page's starting state to that file, print `{"status": "state written", "page_state", "answers": null, "note"}` and exit without serving: there is no answers file until Done), `--from old_inputs.xlsx` (start from an older inputs workbook; it also writes a decisions file carrying that workbook's trees, mapping and formulas, replacing one that is there unless `--keep-decisions` is given), `--restart` (with `--from`: start again from the workbook, dropping what was typed on the page since). `--from` is read the first time the page is opened for that `--out`; a later run goes on from what was typed on the page, leaves the decisions alone and says so in a `note`. Every path the command prints is a whole one, whatever folder it was run from. `--out` names a file in a folder that is already there; when the folder is not, the command prints an `error` line and stops.

`--set key=value` pre-fills Setup boxes: `ticker, currency, units, lastReported, through, annualYears, cases` (3 or 5), `target1, target2, metric` (EV/EBITDA, EV/EBIT, EV/Sales, P/E, P/FCF), `position` (Long or Short), `company, exchange, priceFeed, priceSource, fallbackPrice, historyStarts, annualHistory, fyEnd, author, comments, coverTab`.

## 2. What the page holds

- **Setup**: ticker, currency, units, last reported quarter, quarterly estimates through, annual-only years, case set, two price targets, valuation metric, position. Under More Setup: company, exchange, price feed and source, fallback price, where history starts, annual history years, fiscal year end, author name, comments policy, cover tab name. Pre-filled from the data where it has them (the author from the Office user name on Windows); company, exchange and fallback price start empty.
- **Revenue drivers and cost drivers**: one proposed per revenue line and cost line. The "+" adds a row: a name, "how it shows up on the build" in plain words, and a casing toggle (active: one row per case; inactive: one row).
- **Estimates**: for each driver a grid (cases down, projected periods across) with, beside it, a box of words for how to fill the blanks and how the cases differ, and a Generate Comment button whose notes can be dragged onto cells.
- **Income statement, balance sheet and cash flow drivers**: always present (interest, tax rate, D&A, stock compensation, shares, working-capital ratios, capex, buybacks, dividends, debt). Each has a casing toggle, a one-line grid and a "blanks pull from" box that starts on the best source the data has: Bloomberg consensus, Other file in the folder, CapIQ export, Recent history or Zero.
- **Multiples and DCF**: a multiple per case and target, case weights, DCF inputs and exit multiples, each with a box of words and comments.
- **Variance tab rows**: the standard rows (Revenue, Gross Profit, EBITDA, EBIT, EPS, with margins and growth) and extra rows named in words.
- **Side builds and everything else**: tab name plus a description for each side build; a box that takes buyside numbers pasted as a picture (a large picture is scaled down before it is kept, and one still too large is refused with a line on the page); a free box.

## 3. The answers file

`T_model_inputs.json` is `{"version", "saved_at", "answers": {...}}`. You rarely need to read it (`resolve` prints what matters), but its shape explains the ids in open items:

```
setup               {"ticker", "lastReported", "through", "cases", "target1", "metric", "position", ...}   strings as typed
periods             ["3Q26E", ..., "4Q28E", "FY29E", "FY30E"]            the projected periods shown
cases               ["Bear", "Base", "Bull"] or the five
drivers             [{"id": "d1", "ref": "product_g" or null, "proposed": {"name", "how"} or null, "name", "section": "Revenue" | "Cost",
                      "how_it_shows_up", "unit": "%" | "bps" | "x" | "amount" | "number", "casing": "active" | "inactive",
                      "values": {"Base": {"4Q26E": "4"}}, "instruction": "<the box of words>",
                      "comments": [{"on", "text", "key": "drv:d1|Base|4Q26E"}]}]
statement_drivers   [{"id": "tax_rate", "label", "unit", "casing", "values", "blanks_pull_from"}]
statement_comments  [{"on", "text", "key": "stmt:tax_rate|Base|4Q26E"}]
multiples, dcf      {"values": {"Bear|t1": "18", "Base|wt": "50", "exit|Base": "22", "tax_rate|v": "21"}, "instruction", "comments"}
side_builds         [{"tab", "what"}]
variance_tab        {"standard_rows": [...], "extra_rows": [{"name", "what"}]}
buyside_screenshot  "none", or the name of the picture file saved beside the answers (T_model_inputs_buyside.png)
anything_else       free text
```
`d1`, `d2` ... are the page's ids for revenue and cost drivers; the model gives each its own id (`product_g`, or a slug of the name for a new one). The decisions accept either, and under `drivers` the driver's name on the page as well. A proposed driver keeps its proposed id only while it drives the line it was proposed for: described anew to drive another line, it takes a slug of its name, so `product_g` always names the driver of Product. The `drivers` list that `resolve` prints gives each driver's model id. Percentages are typed as 5.2 and become 0.052 in the model; a driver shown without a % sign is taken by size (the `unit:` item says how).

## 4. `resolve`: what it prints

```
fmb resolve W/T_model_inputs.json W/T_data.json [--decisions d.json] [--out resolved.json]
```
reads the answers and the decisions file beside them (`T_model_inputs.decisions.json`), writes `T_model_inputs.resolved.json`, and prints:

- `drivers`: one line per revenue and cost driver: `page` id, model `id`, `name`, the analyst's `words`, `status` (`ok`, `auto`, `open`, `dropped`), `read_as` (what the driver does to its line, in a sentence), `casing`, `typed_cells`, `instruction`.
- `statement_drivers`: `id`, `casing`, `typed_cells`, `blanks_pull_from`.
- `open`, `check`, `settled`: the items (next section). `blocking`: ids the build will not pass.
- `wrote`, `decisions_file`.

`spec` given the answers file runs the same reading and refuses to build while anything is blocking. It takes `--decisions` as `resolve` does: when the decisions are not in the file beside the answers, give both commands the same one.

The decisions are checked before they are used (`dec:shape`, `dec:names` and `dec:periods` in the next section). A part written in a way those checks do not cover stops `resolve` on a Python error; just before it, the command prints an `error` object with the error, where it stopped, and the reminder that the decisions file is the place to look.

## 5. Open items, by kind

Each item is `{"id", "kind", "status", "text", "about", "needs"}`: `text` is what the analyst wrote, `about` what the question is or how it was read, `needs` the decisions key that settles it. Status `open` must be settled; `auto` was read without help and only needs a look (it prints under `check`); `settled` carries your one-line record. A **blocking** item cannot be settled by listing it: it stays open, and `spec` refuses to build, until its cause is put right in the decisions.

| Id | Raised when | Settle with |
|---|---|---|
| `drv:<page id>` (open, **blocking**) | a driver's "how it shows up" could not be read: its type or the line it drives is unknown, or the line cannot take the type (a change in basis points on a cost line, a margin on a revenue line, a driver on a line that adds up its children) | `drivers[<page id>]`; a new line in `revenue_tree_add` / `cost_tree_add`; or `{"drop": true}` |
| `drv:<page id>` (auto) | the words were read by the matcher | look at `about`; override with `drivers[<page id>]` if wrong |
| `drv:<driver id>` (auto) | a proposed driver was taken off the page, or dropped in the decisions, and its line cannot be projected without one: it is kept as a single uncased line whose blanks follow consensus | nothing if that is right; otherwise give the line a driver (`drivers`, `extra_drivers`) or change the line in the tree |
| `fill:<page id or statement id>` | the box beside a driver's grid was read (auto) or not (open); a "blanks pull from" box raises an item only when it was not read (open, and blanks come from consensus meanwhile) | `driver_fill[<id>]`, or `values[<id>]` |
| `unit:<page id>` (auto) | a percentage driver with typed cells was shown without a % sign | check; `values[<id>]` to change |
| `cell:<driver>\|<case>\|<period>` | a grid cell holds words, not a number | `values[...]`, or list under `settled` |
| `setup:<key>` | a Setup box that must be a quarter is not one, on the page or under `setup` in the decisions (which is then not used) | `setup[<key>]`, written as a quarter |
| `price` (auto) | no fallback price was typed | `setup = {"current_price", "price_date"}` if the latest close is known; otherwise tell the analyst at delivery which cell takes it (Tearsheet F39 behind a live feed, D39 when the price source is Hardcode) |
| `target:<n>` (auto) | a target's multiple would apply to a year the model does not reach | add the year on the page, or `tearsheet_blocks` |
| `weights` | the case weights do not add to 100% | `weights` |
| `multiples`, `dcf` | cells left blank (auto: they stay empty for the analyst) or a box of words beside them (open) | `multiples`, `dcf`; or list under `settled` |
| `vrow:<n>` | an extra Variance row: read as a model line (auto) or not (open) | `variance_tab.extra_rows` |
| `side:<n>` | a side build was described and no spec carries its tab name | `side_builds_specs` (and `driver_links`) |
| `side:spec` (**blocking**) | a side build cannot be built as written: a tab name Excel does not take or one of the model's own, a table whose `from` is not a period, a year rule or formula written wrongly, a line named that is not there, lines that are formulas of each other | fix `side_builds_specs`; listing it under `settled` does nothing |
| `side:link` (**blocking**) | a `{side:<tab>!<row key>}` link names a tab that is not a side build, or a row its period tables do not have | spell the tab and the row key in `driver_links` (or `values`) as they are in `side_builds_specs` |
| `dec:periods` | a key in the decisions stands where a period belongs and is not one (`"soon"`, `"4Q2S"`), so its figure is not used; a fill rule's `through` is not a period, so the rule runs without its cut-off; or a `through` is not after the last reported quarter, so the rule before it never applies | write it as a period, or take it out; or list under `settled` |
| `dec:shape` (**blocking**) | a part of the decisions is not written the way it is read, and none of that part is used: a list where an object belongs; a list entry that is not an object with its `id` (a price target without its `label`), or one whose name or words (`label`, `parent`, `target`, `type` ...) are given as a list or an object; a cell under `values` or `driver_links` that is neither a number nor a formula; a multiple, weight, DCF input, data fix, KPI figure or Street figure that is not a number; a fill rule no rule is called, or one without its field (`flat` with no number under `value`, `values` with no object, `formula` with no formula, `growth` with no `rate`); a case spread that is not numbers; a `street_series` key that is not one of the five rows. Taken as meant: a list of ids under `settled`, a fill rule or a base given as the name of its source (`"consensus"`, `"hold"`), `"drop"` for a driver, and a figure given as plain digits in quotes (`"0.1"`, a multiple as `"24x"`). A side build's own shape is checked when it is built (`side:spec`) | write the part as section 6 shows it, or take it out; listing it under `settled` does nothing |
| `dec:names` (**blocking**) | a name in the decisions matches nothing in the model, so that part is not used: a case the model does not have under `multiples`, `weights`, `dcf.exit_multiples`, `values` or a case spread; a price target it does not have under `multiples`; a driver that is not in the model (taken off the page, dropped or misspelt) under `drivers`, `values`, `driver_fill` or `driver_links`; a row other than Base or Active for a driver with one line; an `extra_drivers` entry carrying another driver's id. The item lists the cases and price targets the model has | spell each as the model has it (the `drivers` and `statement_drivers` lists that `resolve` prints give every driver's id), or take the entry out |
| `screenshot` | buyside numbers were pasted as a picture | read the picture; `variance_tab.extra_rows` with `street` figures; then `settled` |
| `anything_else` | the free box has text | act on it through the decisions, then `settled` |
| `data:reported` | a quarter the model takes as reported is still an estimate in some files, and model lines have nothing better | tell the analyst; `data_fixes` for figures found in the folder; then `settled` |

An item listed under `settled` keeps its record in the build notes, so write it as the analyst should read it: "Clinical Build tab written as samples x revenue per sample; its growth row feeds the clinical driver from 1Q27".

## 6. The decisions file, key by key

`T_model_inputs.decisions.json` is one JSON object. Everything is optional. Figures are in **model units**: a percentage as a fraction (0.052), basis points as a number (50), amounts in the model's units and the statements' signs (capex and buybacks negative). Periods are written `3Q26` and `FY2029`; the page's `3Q26E` and `FY29E` (and `Q3 26`, `2026Q3`, `2029`) are read as the same periods wherever a period keys a figure: `values`, `driver_links`, fill-rule `values` and `through`, `variance_tab.extra_rows[].street`, `data_fixes`, `kpi_history`, the `from` and `values` of a side build's period table, and the quarters under `setup`. A cell the analyst typed always wins over `values`; only `driver_links` replaces a typed cell.

**`setup`**: any setup key of the model, overriding the page. The ones that come up: `current_price` and `price_date`; `adj_sbc_addback` (`"Y"` / `"N"`, when the build's own reading of the company's non-GAAP convention is wrong); `build_rows` (`"full"` puts the variance and delta rows back on the build sheets); `last_actual_quarter`, `last_quarterly_estimate`, `first_hist_quarter`, `annual_only_years`, `annual_hist_years`; `valuation_multiple`, `position`, `multiple_step`; `author`; `price_source`, `ticker_code`. `annual_only_years` run on from the last quarterly year without a gap: `"2030"` after quarters through 2028 gives FY2029 and FY2030, and the build notes say a year was added. `ticker` and `company_name` go here when neither the page nor the data names the company (`spec` stops and asks for them).

**`drivers`**: `{"<page id, name or model id>": {...}}`, how one driver of the page is represented (a key is tried as a page id or a name first, then as a model id). A key that names no driver on the page, a statement driver's id included, is `dec:names`, and so is a second key for a driver that already has one.

| Field | Meaning |
|---|---|
| `type` | `yoy_pct`, `qoq_pct`, `net_adds`, `bps_qoq`, `bps_yoy`, `pct_level`, `absolute`, `custom` on a revenue or KPI line; `gm_pct`, `pct_of_base`, `cost_per_unit`, `absolute`, `yoy_pct`, `custom` on a cost line; `single` for one constant per case (formulas in `references/model-logic.md`, section 6) |
| `target` | id of the tree line it drives (the `resolve` output and the trees show the ids) |
| `format` | `%`, `bps`, `amount`, `price`, `shares`, `x` |
| `formula` | for `custom`: the line's formula in the engine's mini-language, starting with `=` |
| `fy`, `cased`, `target_sub`, `id` | year column rule of an uncased driver (`sum`, `avg`, `last`, `first`); force casing on or off; the sub-row the driver lands on; the driver's own model id |
| `drop` | `true` leaves the driver out (`"drop"` in place of the whole object means the same). A proposed driver whose line cannot be projected without one stays as a single line following consensus (`drv:<driver id>`, section 5) |
| `read` | one sentence for the build notes on how it was read |

A change in basis points on a cost line has no type of its own (a cost line takes a level, a rate year on year, a cost per unit or an amount), so "gross margin up 50 bps a year" comes back open. Keep the analyst's figures and write the change as a formula: `{"type": "custom", "target": "cogs_total", "format": "bps", "id": "gm_bps", "formula": "={m_total_rev}*({cogs_total.pct_of@py}-{drv:gm_bps}/10000)"}` is the cost's share of revenue a year earlier less the basis points of margin. `cogs_total` is the cost line and `m_total_rev` its base on the Margin Build (`m_<segment>` for a segment's cost line); the `id` is what the formula calls the driver.

**`revenue_tree_add`, `cost_tree_add`**: lines added to the proposed tree; a line whose `id` is already there takes the fields given (the rest stay), a new one goes after its parent's last child (a line given without a `label` is shown under its id). A revenue line: `{"id", "label", "parent", "kind", "data_label", "data_section", "annual_data_label", "annual_data_section"}` with `kind` one of `sum`, `growth`, `share`, `direct`, `volume_price` (plus `volume_id`, `price_id`, `price_basis`), `custom`, `kpi` (a memo line: whatever its `format`, it is never part of Total Revenue or of a parent's sum; plus `format`, `fy_rule`). A `growth`, `direct` or `share` line that nothing on the page or in the decisions drives gets a single uncased driver of its own (`<id>_g`, `<id>_lvl`, `<id>_share`), filled like any other blank and named in the build notes. A cost line: `{"id", "label", "section": "COGS" | "Opex", "segment", "data_label", "data_section", "sbc_data_label", "volume_id"}`. `fmb lines W/T_data.json <words>` lists the data lines whose label holds the words, with section, source file and how many periods and estimates each has: use it to name `data_label` and `data_section` exactly.

**`revenue_tree`, `cost_tree`**: a whole tree, replacing the proposal. Use when the proposal is wrong throughout; otherwise add lines.

**`mapping`**: which data line feeds each statement line. A dict patches the proposal by statement line id, `{"interest_income": {"data_label": "Interest Income", "data_section": "", "keep": "Y"}}`; a list replaces it whole.

**`extra_drivers`**: driver rows that are not on the page, in the model's own shape: `{"id", "label", "section", "target", "type", "cased": "Y" | "N", "format", "formula", "fy"}`. Its blanks are filled like any other driver's, by `driver_fill[<id>]` when there is one. The `id` must be its own: an entry carrying the id of a driver that is already there is not used (`dec:names`).

**`values`**: `{"<driver>": {"<Case>": {"<period>": number or formula}}}`, for cells the analyst described in words. Case is `Base`, `Bear` ... for a cased driver and `Active` for an uncased one; case names are matched ignoring capitals and spaces, and since a driver with one line has one row, `Base` and `Active` both mean it there (and `Active` means Base on a cased driver). A formula may use model tokens (`={drv:other_driver:Base}*0.5`). A driver that is not in the model, a case it does not have, or any other row for a one-line driver is `dec:names`; a key that is not a period is `dec:periods`.

**`driver_fill`**: `{"<driver>": {"base": {...}, "cases": {...}, "better": "higher" | "lower"}}`, how blanks are filled (the three keys are read whatever their capitals). Section 7. A rule for a driver that is not in the model, or a case spread naming a case it does not have, is `dec:names`.

**`driver_links`**: `{"<driver>": {"<period>": "='ARPU Bridge'!F3/10000", "*": "={side:Clinical Build!growth}"}}`. A link sits on the Base row (the Active row of an uncased driver) and replaces whatever was typed there. `"*"` stands for every projected period on the page without a link of its own. `{side:<tab>!<row key>}` is that period's cell in the tab's period table; a period the table does not cover loses the link and is filled like any other blank (the build notes say which).

**`side_builds_specs`**: the side-build tabs, one spec each. `references/side-builds.md`.

**`multiples`**, **`weights`**: `{"Base": {"YE2027": 24}}` (the key is the target's label) and `{"Bear": 0.25, "Base": 0.5, "Bull": 0.25}`. A multiple typed on the page wins; weights given here replace the page's. Case names and target labels are matched ignoring capitals and spaces (`base`, `ye 2027`); one that matches nothing is `dec:names`.

**`tearsheet_blocks`**: the price targets, replacing the page's two: `[{"label": "YE2027", "basis": "YE" | "NTM", "target_date": "2027-12-31", "metric_period": "FY2028", "blended_label": "Near Term Setup"}]`. **`tearsheet`**: `{"current_multiple_period": "FY2027", "multiple_label", "metric_label"}`.

**`dcf`**: `{"valuation_date", "tax_rate", "rfr", "beta", "erp", "kd_after_tax", "equity_weight", "diluted_shares", "exit_multiples": {"Base": 22}, "cash_lines": [...], "debt_lines": [...]}`. Inputs typed on the page win. Exit multiples are keyed by case, matched like the multiples; `cash_lines` and `debt_lines` are lists of balance sheet line ids.

**`variance_tab`**:
- `extra_rows`: `[{"name", "sheet", "line", "kind", "street_label", "street_section"}]`. `sheet` is `Income Statement` (default), `Revenue Build`, `Margin Build`, `Cash Flow Statement` or `Balance Sheet`; `line` a line id on it (the build's `.map.json` lists every id; on the income statement: `total_rev, cogs, gp, total_opex_is, op_inc_is, interest_income, interest_expense, pretax, tax, ni, ebitda, sbc, adj_oi, adj_ni, adj_ebitda, eps_dil, adj_eps`, plus `is_<revenue line>` and `is_<opex line>`); `sub` a sub-row of the line; `kind` `amount`, `pct` or `eps`. The Street column comes from the consensus line `street_label` (in `street_section`), as growth year on year with `"street_measure": "growth"`, or from figures you give: `"street": {"4Q26": 1.21, "FY2027": 5.4}`. That last form is where buyside or guidance numbers go, in a row named for what they are ("EPS (buyside)"). `street_section` is exact: when it is given, only a line of that section is taken, and the Street column is empty (with a warning) when there is none. A fiscal year the consensus line has no figure for is put together the way the model line's own year is: its quarters summed for a flow, the last quarter for a balance, their average for a line averaged over the year; a row under a line (`sub`) shows only what the source gives.
- `street_series`: force the consensus line of a standard row, `{"ebitda": {"label": "Adjusted EBITDA", "section": "Income Statement (Adjusted)"}}` (keys `rev`, `gp`, `ebitda`, `ebit`, `eps`). Use it when the build notes show the Street column on a different basis from the model. A line named here that the data does not have leaves the Street column empty with a warning; the closest other line is not put in its place.
- `enabled`: `false` leaves the tab out.

**`kpi_history`**: `{"<data label>": {"1Q25": 410, "2Q25": 425}}`, history the files do not have. It replaces that label's whole series, so give every period.

**`data_fixes`**: `{"<data label>" or "<data label>|<section>": {"3Q26": 912.0, "_from": "the 10-Q table in the folder"}}`, figures laid over a data line period by period: a reported number the printouts do not have yet, or a misprint put right. `_from` is printed in the build notes' sources.

**`notes`**: `["One plain sentence each."]`, printed under Points to check in the build notes. Use it for what the analyst should look at: an input that contradicts guidance, a one-off in history, a judgment you made. No tool names, no first person.

**`settled`**: `{"<item id>": "what was done"}`.

## 7. Fill rules

A typed cell is never touched. A blank cell is filled in this order: the driver's rule; consensus (the consensus line itself for a statement driver, what consensus for the driven line implies for a build driver; Bloomberg first, another file where Bloomberg has no line, CapIQ last); then, for statement drivers, recent history (the last reported quarter for a run-rate item, the average of the last four for a lumpy one, the median for a rate, zero for a financing choice nobody stated; where the data has the line by year only, a quarter of the last reported year). A build driver nothing can fill stays blank, reads as zero and is listed in the build notes.

```
"base":  {"from": "consensus" | "history" | "last_actual" | "avg4" | "median4" | "zero"}
       | {"from": "hold"}                              the period before (typed or filled), else its reported figure
       | {"from": "flat", "value": 0.21}
       | {"from": "values", "values": {"4Q26": 0.07, "FY2029": 0.06}}
       | {"from": "prior_year", "add": 0.005}          the same quarter a year earlier, plus add
       | {"from": "growth", "rate": 0.05}              the same quarter a year earlier x (1 + rate)
       | {"from": "formula", "formula": "={drv:other:Base}*0.5"}
         any of these may carry "then": {...}          used for the periods the first has nothing for
                           and "through": "FY2027"     (or "4Q27") the rule speaks to the end of that period; "then" takes over after it
"cases": {"step": 0.01}                                one step per case away from Base
       | {"offsets": {"Bear": -0.02, "Bull": 0.02}}    added to Base
       | {"scale": {"Bear": 0.95, "Bull": 1.05}}       multiplied by Base
       | {"same_as_base": true}
"better": "higher" | "lower"                           which way Bull lies (default: lower for a cost, except a gross margin)
```
A rule that gives one figure for every quarter (`flat`, `zero`, `hold`, `last_actual`, `avg4`, `median4`, `history`) speaks for the annual-only years as well: the same figure for a rate, a price or a share count, four quarters of it for an amount, the prior year's level for `hold` (for net adds and for basis points added quarter on quarter, the prior year's four quarters together). The history rules work on a build driver as on a statement driver: its history is what its line did (the growth the revenue line showed, the margin the cost line ran at). `{"from": "consensus", "through": "FY2027", "then": {"from": "hold"}}` follows consensus to the end of 2027 and holds the last figure after it; a period before the cut-off that consensus has nothing for takes the `then` rule too.

The other cases are written as formulas on Base, so changing Base in the model moves them. The matcher reads plain wordings on its own ("consensus", "hold flat", "consensus through 2028, then flat", "same as last year", "Bear 2 points below Base, Bull 2 above", "cases 50 bps apart", "all cases the same"); anything else comes back as an open `fill:` item rather than a guess, and so does a cut-off that is not a period ("consensus through next spring, then flat") or is not after the last reported quarter ("consensus through 2020, then flat" in a model whose estimates start in 2026). A "blanks pull from" box is read more narrowly: consensus, zero, recent history, or one figure ("21%", "150 a quarter", "600 a year").

## 8. Where comments land

A comment dragged onto a grid cell becomes a cell comment on that driver's cell on Drivers & Casing, under the Setup author name (`Analyst` when blank); on a multiple, on the Tearsheet's multiples grid; on a DCF input, on the DCF. A comment left unplaced on a driver sits on the driver's name. A comment with no cell to sit on is listed in the build notes. With the comments policy "I will add my own" no comment is carried into the workbook: not the ones on grid cells, driver names, multiples and DCF inputs, and not a side-build cell's `note` (`references/side-builds.md`).

## 9. A worked example

The analyst added a driver "Clinical consumables growth y/y" ("memo line under the revenue build: y/y growth of clinical sequencing consumables revenue, not part of the total"), described a side build "Clinical Build" (samples times revenue per sample, feeding the new driver, with the sample counts of the two reported quarters, their growth a quarter and a revenue per sample for each projected period written out) and an extra Variance row "Interest income". `resolve` returned `drv:d14` open and blocking (no such line), `side:1` and `vrow:1` open. `fmb lines W/T_data.json clinical consumables` showed the data label. The decisions:

```json
{
 "revenue_tree_add": [{"id": "clin_cons", "label": "Clinical Sequencing Consumables", "parent": "", "kind": "kpi",
                       "format": "amount", "data_label": "Clinical Sequencing Consumables Revenue", "data_section": ""}],
 "drivers": {"d14": {"type": "yoy_pct", "target": "clin_cons", "format": "%",
                     "read": "Clinical Sequencing Consumables (a memo line outside the total) = the same quarter a year earlier x (1 + this growth rate)"}},
 "side_builds_specs": [{"name": "Clinical Build", "zoom": 80, "widths": {"A": 2, "B": 44},
   "cells": [{"cell": "B2", "value": "Clinical Sequencing Consumables Build", "bold": true, "top": true, "bottom": true}],
   "period_tables": [{"anchor": "B4", "from": "1Q26", "lines": {
     "samples": {"label": "Clinical samples (k)", "fmt": "amount", "values": {"1Q26": 780, "2Q26": 800}, "dsl": "=[samples@pq]*1.025", "fy": "sum"},
     "price":   {"label": "Revenue per sample ($)", "fmt": "number1", "values": {"3Q26": 600, "4Q26": 601, "1Q27": 602, "2Q27": 603, "3Q27": 604, "4Q27": 605, "1Q28": 606, "2Q28": 607, "3Q28": 608, "4Q28": 609, "FY2029": 610, "FY2030": 611}, "dsl": "=[rev]/[samples]*1000"},
     "rev":     {"label": "Clinical sequencing consumables", "fmt": "amount", "bold": true, "top": true,
                 "values": {"1Q26": "={Revenue Build!clin_cons}", "2Q26": "={Revenue Build!clin_cons}"}, "dsl": "=[samples]*[price]/1000", "fy": "sum"},
     "growth":  {"label": "% y/y", "fmt": "pct_plain", "italic": true, "dsl": "=[rev]/[rev@py]-1"}}}]}],
 "driver_links": {"d14": {"*": "={side:Clinical Build!growth}"}},
 "variance_tab": {"extra_rows": [{"name": "Interest income", "sheet": "Income Statement", "line": "interest_income",
                                  "kind": "amount", "street_label": "Interest Income", "street_section": ""}]},
 "notes": ["Clinical revenue per sample is held near $600; the last two reported quarters ran lower."],
 "settled": {"side:1": "Clinical Build tab written as samples x revenue per sample by quarter; its growth row feeds the clinical memo driver",
             "vrow:1": "Interest income on the income statement against the figures in the company supplement"}
}
```
(The sample counts and the revenue per sample are figures the analyst gave on the page; for a description that gives the method and no figures, see `references/side-builds.md`, section 6. `price` needs a figure in every period where `rev` is itself `samples x price`; a period where each is a formula of the other is a loop, and `resolve` reports it as `side:spec`. The `growth` row starts in 1Q27, so the `*` link drops 3Q26 and 4Q26, which are then filled like any other blank.) Run `resolve` again: nothing open, nothing blocking, and the driver reads as decided.

## 10. Limits to remember

- The page is served to this machine only and its address carries a random key; it is not reachable from another device.
- The matcher is deliberately narrow. A wording it does not fully understand comes back open; do not widen a reading beyond what the analyst wrote.
- `values` and the fill rules never overwrite a typed cell; if the analyst's words contradict a number they typed, the number stands and the contradiction goes under `notes`.
- A driver needs a line. "Growth of X" where X is not in the tree means adding X (with its history label) before the driver can be read.
- A working-capital ratio drives its balance-sheet line only when the data has that line's balance for the last reported quarter; otherwise the line is held at the prior quarter and a ratio that no line reads is left out of Drivers & Casing.
- Blank multiples, DCF inputs and the share price are left for the analyst: the cells stay empty and blue, and the build notes list them.
- A typed row of a side build with no figure for a projected period is left for the analyst too: `notes` prints the rows as `side_build_rows_without_figures` and the build notes list them under Left for you to fill. Never fill one with a number nobody gave.
