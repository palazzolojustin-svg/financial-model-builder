# Model logic

How a built model computes, as implemented in `scripts/fmb/periods.py` (column axis), `engine.py` (line registry and formula language), `spec_builder.py`, `fill.py`, `street.py` and `canon.py` (what the answers turn into), `parse_data.py` (which quarters count as reported), `sheets/drivers.py`, `sheets/variance.py`, `sheets/dcf.py`, `sheets/tearsheet.py` and `cases.py`. The code is the source of truth; when this file and the code disagree, read the code. Cell references come from two built examples, so every pattern is shown as the Excel formula it produces: an ILMN model with five cases, EV/EBITDA and a Long position (quarters 1Q25-4Q28, annual-only FY2029-FY2030, columns D-Y), and an ILMN model with three cases, P/E, a Short position and a side-build tab. `fmb <command>` stands for `python "<SKILL>/scripts/fmb_cli.py" <command>`, where `<SKILL>` is the skill folder (`fmb doctor` prints it as `skill`).

## Contents
1. Period axis
2. Formula mini-language
3. Line definitions and cell evaluation
4. Variance sub-rows
5. Delta blocks
6. Driver types, the formulas they generate and how blank driver cells are filled
7. Revenue-tree kinds
8. Cost blocks (Margin Build)
9. Condensed statements
10. Drivers & Casing Active rows
11. DCF
12. Tearsheet
13. Variance tab
14. Number formats
15. Annual history columns

## 1. Period axis (`periods.py`)

Period ids are `1Q25` for quarters and `FY2025` for fiscal years; `parse_pid` also accepts `1Q2025`, `2025Q1`, `FY 2025E` and `2025` (a trailing `E` is ignored). `PeriodAxis.build(first_hist_q, last_actual_q, last_est_q, annual_only_years, period_ends, fy_end_month, fy_end_day, report_dates, annual_hist_years=...)` lays columns out from D (`FIRST_DATA_COL = 4`; A is the marker column, B labels, C a spacer). Every quarterly year is complete: history is taken to start in Q1 and the quarterly horizon to end in Q4. For every fiscal year from the first history quarter to the last quarterly estimate, its four quarters come first and then that year's FY column; after the last quarterly year, one column per entry of `annual_only_years`. Each annual-only year is built on the year before it, so `build_spec` makes the years run on from the last quarterly year without a gap (`2030` alone after quarters through 2028 becomes 2029 and 2030, with a point in the build notes). A year given as annual-only that the model already carries by quarter is left out, with a point saying so. Annual history columns (the last section) sit before the first quarter.

| Property | Rule |
|---|---|
| `label` | `1Q25`, `3Q26E`; FY with quarters `FY 2026E` (with a space); annual-only `FY2029E` (no space) |
| `estimate` | a quarter after `last_actual_quarter`; an FY after the last actual year, or the same year when the last actual quarter is not Q4; annual-only years always; annual history columns never |
| `end` | `horizon.period_ends[pid]` from the data; else 13 weeks (91 days) after the previous period when that end is not a month end (52/53-week calendars); else the fiscal month end (`derive_end`, `fiscal_quarter_end`; the FY is named by the calendar year it ends in) |
| `weeks` | quarters: `round((end - previous quarter end) / 7)`, the first quarter 13; FY with quarters: the sum of its four quarters; annual-only: the gap to the previous FY end when it is between 300 and 400 days, else 52. Row 9 (`Weeks in Period`) shows the number for quarters, `=SUM(D9:G9)` for an FY with quarters, the number for annual-only years |
| `report_date` | `horizon.report_dates[pid]`, written to row 10 (`Earnings Report`) for actual quarters |
| `prior_year(p)` | the same quarter of the prior year; for any FY column (annual-only included) the prior FY column |
| `prior_period(p)` | the previous quarter (4Q of the prior year for a 1Q); for FY columns the prior FY |
| `offset(p, n)` | n quarters for a quarter, n fiscal years for an FY column |

Templates do not know whether they sit in a quarter or a year: `@pq` means "previous quarter" in quarterly columns and "previous year" in FY columns, and `{months}` is 3 or 12. One `proj_dsl` therefore serves estimate quarters and annual-only years alike.

The Drivers & Casing sheet uses `axis.sub_axis(axis.drivers_start_pid())`: the same periods from the first quarter of the last actual fiscal year (fallback: the first estimate period), renumbered from column D. Column letters differ between the builds and the drivers sheet (ILMN: 1Q26 is I on the builds and D on Drivers & Casing; FY2029 is X and S). `build` writes `<model>.map.json` with `columns`, `drivers_columns`, every line's row (`lines`), the Active rows (`drivers`), `dcf`, `tearsheet` and `variance` cells; use it instead of counting rows.

ILMN axis: D-G 1Q25-4Q25, H FY2025, I-L 1Q26-4Q26 (K and L are estimates), M FY2026E, N-Q 1Q27E-4Q27E, R FY2027E, S-V 1Q28E-4Q28E, W FY2028E, X FY2029E, Y FY2030E. Drivers & Casing: D-G 1Q26-4Q26, H FY2026, I-L 1Q27-4Q27, M FY2027, N-Q 1Q28-4Q28, R FY2028, S FY2029, T FY2030.

## 2. Formula mini-language (`engine.py`)

A line's formula is a template. `SheetBuilder.formula(dsl, period)` expands every `{token}` (`TOKEN_RE`, no nesting) into a reference for the column being written and prefixes `=` when missing; each column of a line is expanded separately, so one template yields the whole row.

| Token | Resolves to | Example (ILMN, 3Q26E = column K) |
|---|---|---|
| `{id}` | line `id` in the same period: the current sheet first, then Revenue Build, Margin Build, Income Statement, Balance Sheet, Cash Flow Statement, Drivers & Casing, DCF, then other sheets (`LOOKUP_ORDER`); another sheet gives `'Sheet'!K14`, which the colour rule paints green | `{m_product}` -> `K14` |
| `{id@py}` / `{id@pq}` | prior year / prior period (section 1) | `{seq_cons@py}` at 3Q26E (K) -> `F21` |
| `{id@fy}` | the FY column of the period's fiscal year | |
| `{id@-2}` / `{id@+1}` | n periods back or forward; the sign is required | `{seq_cons@-2}` at 3Q26E -> `I21` |
| `{id@4Q25}` | that period's column | |
| `{...$}` | absolute reference; combines with every form above | `{seq_cons@2Q26$}` -> `$J$21` |
| `{id.pct_yoy}` | a sub-row (ids are `line.key`) | `{seq_cons.pct_yoy}` -> `K22` |
| `{Sheet Name!id}` | explicit sheet | `{Income Statement!total_rev}` -> `'Income Statement'!K18` |
| `{sumq:id}` `{avgq:id}` `{lastq:id}` `{firstq:id}` | the four quarters of this FY column; blank in quarters and annual-only years | `{sumq:seq_cons}` at FY2026E -> `SUM(I21:L21)` |
| `{drv:id}` | the Active row of driver `id` on Drivers & Casing, same period, through the drivers axis; blank before that axis starts. `{drv:id:Case}` is a case row | `{drv:gm_pct}` -> `'Drivers & Casing'!F51` |
| `{months}` `{weeks}` | `3` or `12`; this column's weeks cell | `K$9` |
| `{case}` `{col}` `{row:id}` | the case in force; this column's letter; a line's row number | see below |
| `{data:key}` | the data value of `key` for this period, written as a typed (blue) input | `={data:beg_cash}` -> `=1127.0` |

`{case}` is `'Drivers & Casing'!$B$5`, or, in a model with a Variance tab, `IF('Variance'!$C$233=0,'Drivers & Casing'!$B$5,"Base")` (the scenario cell of section 13; "Base" is the middle case when no case is named Base).

Rules the resolver enforces:
- A plain `{id}` with no offset and no sheet inside the formula of line `id` itself means the same-named line on another sheet (a link), never the cell being written; with an offset it is a lag of the same line (`={other_cogs@py}`).
- An unknown line id, or a sheet that lacks the line, raises `KeyError` and the build stops naming the sheet, row and id. An offset that leaves the axis (the prior year of the first history year, `{drv:}` before the drivers axis) leaves the whole cell blank instead of writing a broken formula.
- Text outside braces goes to Excel unchanged, so `AVERAGE(`, `ROUND(`, constants and `$` anchors are allowed.

Examples: `={seq_cons@py}*(1+{seq_cons.pct_yoy})` -> `=F21*(1+K22)` at 3Q26E and `=W21*(1+X22)` at FY2029E; `={drv:recv_pct}*{Income Statement!total_rev}*13/{weeks}` on the Balance Sheet -> `='Drivers & Casing'!F102*'Income Statement'!K18*13/K$9`; `={drv:D@1Q26$}` -> `='Drivers & Casing'!$D$<Active row>` (a `single` driver D, section 6).

## 3. Line definitions and cell evaluation

A line is a dict in a sheet's `blocks` (`{"line": {...}}`; `L(...)` in `spec_builder.py`). Other blocks: `{"section": title}`, `{"band": title}`, `{"subtitle": title}`, `{"label": text}`, `{"blank": n}`, `{"deltas": [...]}`; a line block takes `gap: false` to suppress the blank row after it.

| Key | Meaning |
|---|---|
| `id`, `label` | registry id (unique per sheet) and the column-B text |
| `kind` | `amount` (default), `count`, `price`, `pct`, `bps`, `shares`, `eps`, `mult`, `number1`, `number2`, `int`, `date`, `none`; sets the number format through `KIND_FMT` and the default variance rows |
| `fmt` | number-format name overriding the kind (`amount_s`, `pct_s`, `pct_plain`, ...) |
| `hist` | actual quarters: a data key (string), `{"kind": "data", "key": ...}`, `{"kind": "formula", "dsl": ...}` or `{"kind": "blank"}`; absent means `dsl` applies to history too |
| `dsl` | template for every column that nothing more specific covers |
| `proj_dsl` | template for estimate quarters (and annual-only years when `annual_dsl` is absent) |
| `annual_dsl` | template for annual-only years |
| `fy` | FY columns with quarters: `sum` (default), `avg`, `last`, `first`, `formula` (uses `fy_dsl`; without it an actual year takes `dsl`, else `proj_dsl`, and an estimate year takes `proj_dsl`, else `dsl`), `blank` |
| `fy_hist`, `fy_dsl` | the aggregation of actual FY columns when it differs from `fy`; the template for `formula` (a `formula` line whose `proj_dsl` reads a `{drv:}` and that has neither `fy_dsl` nor `dsl` is refused, because the FY cells of cased drivers are blank) |
| `values` | `{pid: value}` overrides: a number is typed (blue), a `=...` string containing `{` is expanded, any other string is written as is; `values_only: true` leaves every other period blank |
| `needs` | `py`, `pq` or `py2`: blank when the comparison column does not exist |
| `q_only` | blank in FY columns, except annual-only years when `annual_dsl` exists |
| `start` | pid before which the row is blank |
| `subs`, `sub_labels`, `sub_start` | variance rows (section 4), label overrides by key, start pid by key |
| `driver` | `{"id": driver, "sub": key}`: the sub-row that links the driver's Active row |
| `total`, `base` | denominators of `pct_total` and `pct_of` (default `total_rev`) |
| `bold`, `italic`, `top`, `bottom`, `fill`, `color`, `colors`, `indent`, `input_color`, `input_fill` | style; `colors` is `{pid: colour}`; `input_fill` paints numeric estimate cells light yellow (FFFFCC) |
| `notes`, `label_note` | `{pid: text}` comments on cells; a comment on the label |

`_value_for(line, period)` decides each cell in this order; the first rule that applies wins:
1. `needs` unmet, `q_only` in an FY column, or the column before `start`: blank.
2. `values[pid]` present: that value; with `values_only`, every other period is blank.
3. Sub-rows: section 4.
4. Actual quarter: the `hist` value (a line without `hist` evaluates `dsl`). A data value that is a string starting with `=` is written as a typed formula (blue) unless it contains `{`, in which case it is expanded.
5. Estimate quarter: `proj_dsl`, else `dsl`.
6. Annual-only year: an annual history column takes its `hist` value (a line without `hist` whose `dsl` refers only to lines that are blank in that column stays blank); an estimate year takes `annual_dsl`, else `proj_dsl`, else `dsl`, else the data value for that FY.
7. FY column with quarters: the aggregation (`fy_hist` for actual years, `fy` for estimate years) over that year's quarter cells of the same row: `=SUM(S21:V21)`, `=AVERAGE(I93:L93)`, `=V15` (`last`), `=D46` (`first`); `formula` expands its template in the FY column (`@py` is then the prior FY); `blank` writes nothing. An actual year whose quarters have no data stays blank instead of summing to zero.

Colour comes from the value (`styles.color_for`): numbers blue, formulas black, formulas containing `!` green; typed data formulas and `{data:}` values are blue. `verify` checks these rules, so never set `color` to override them.

## 4. Variance sub-rows

`SUB_DEFS` defines the rows that can hang under a line; `{id}` in a template is the parent line.

| Key | Label | Template | Format | Needs | Quarters only |
|---|---|---|---|---|---|
| `pct_yoy` | % yoy | `={id}/{id@py}-1` | pct | py | |
| `pct_2y` | % 2y stack | `={id.pct_yoy}+{id.pct_yoy@py}` | pct | py2 | |
| `usd_yoy` | $ yoy | `={id}-{id@py}` | parent's | py | |
| `pct_qoq` | % qoq | `={id}/{id@pq}-1` | pct | pq | yes |
| `usd_qoq` | $ qoq | `={id}-{id@pq}` | parent's | pq | yes |
| `pct_total` | % total | `={id}/{total}` | pct | | |
| `bps_yoy` | bps yoy | `=({id}-{id@py})*10000` | bps | py | |
| `bps_2y` | bps 2y stack | `={id.bps_yoy}+{id.bps_yoy@py}` | bps | py2 | |
| `bps_qoq` | bps qoq | `=({id}-{id@pq})*10000` | bps | pq | yes |
| `net_adds_yoy` | yoy net adds | `={id}-{id@py}` | kpi | py | |
| `net_adds_qoq` | qoq net adds | `={id}-{id@pq}` | kpi | pq | yes |
| `pct_of` | % of Revenue | `={id}/{base}` | pct | | |

A sub may also be a dict `{"key", "label", "dsl", "fmt", "italic", "needs", "q_only"}` for one-off rows (`spec_builder` uses this for `% of Product Revenue`, `GM %`, `inc_ratio`, `Check`). Sub ids are `parent.key`, so other formulas can reference them (`{op_inc.pct_of@py}`).

Defaults by kind (`DEFAULT_SUBS`; `AMT_SUBS`, `COUNT_SUBS`, `PCT_SUBS` in `spec_builder`): amount and price `pct_yoy, pct_2y, usd_yoy, pct_qoq, usd_qoq`; count `net_adds_yoy, pct_yoy, net_adds_qoq, pct_qoq`; pct `bps_yoy, bps_2y, bps_qoq`; `none` nothing. Cost lines use `pct_yoy, usd_yoy, pct_qoq, usd_qoq` after their `pct_of` row. A per-line flag set (`variance` in the inputs, written only by the older inputs workbook; the page writes none) replaces the default with its flagged keys in the canonical order above (`sub_list`); a line with nothing flagged falls back to the default.

**What a build sheet carries (setup `build_rows`).** `drivers` is the default (the page writes it; `build_spec` treats a value starting with `full` as full, anything else as `drivers`). In `drivers`, `prune_variance_rows` takes the period-on-period rows (`VARIANCE_SUBS`: `pct_yoy`, `pct_2y`, `usd_yoy`, `pct_qoq`, `usd_qoq`, `bps_yoy`, `bps_2y`, `bps_qoq`, `net_adds_yoy`, `net_adds_qoq`, `bps`) off Revenue Build and Margin Build lines, except a row that:
- is the row a driver lands on (`line.driver.sub`, so `% yoy` under each growth-driven line stays);
- is the target of a driver, which the Active row reads for realised history;
- is named as `{line.key}` by any formula on the build sheets or statements, by a side build, or by an extra Variance row;
- is read by another sub of the same line, or sits on a line marked `keep_subs` (the incremental gross margin row keeps `bps y/y` and `bps q/q`).

`pct_total`, `pct_of` rows (`% of Revenue`, `GM %`, `% margin`), the incremental rows, `inc_ratio` and `Check` are not variance rows and stay. The statements keep their own rows. No delta blocks are written (section 5). A default build sheet is therefore the lines, the growth or margin row each driver lands on, the margin rows and the checks (ILMN Revenue Build: `Sequencing Consumables` row 21 carries only `% yoy` row 22). The comparison with consensus lives on the Variance tab (section 13). With `build_rows` = `full`, nothing is pruned and the delta blocks are written, as described below and in section 5.

When a sub-row is blank:
- `needs` rows are written only where the comparison column exists on the axis and the parent has a value in this period and in the comparison period(s). So `% yoy` starts in the second year of history and `% 2y stack` in the third, and both appear in FY columns.
- `q_only` rows (`% qoq`, `$ qoq`, `bps qoq`, `qoq net adds`) are blank in every FY column, except an annual-only year when the sub carries `annual_dsl` (a driver-fed sub, below).
- `pct_total` and `pct_of` have no comparison column: they are written in every estimate column and in actual columns where the parent has a value.

Driver-fed subs: when `line.driver.sub` equals the key, the sub gets `proj_dsl` and `annual_dsl` of `={drv:id}`, so estimate quarters and annual-only years show a green link to the driver's Active row while FY columns with quarters still compute the variance from the FY levels (ILMN K22 `='Drivers & Casing'!F19`, M22 `=M21/H21-1`, X22 `='Drivers & Casing'!S19`). Formats: the `SUB_DEFS` format, else the parent's `fmt`, else `KIND_FMT[kind]`, so `$ yoy` under a price line uses the price format.

## 5. Delta blocks

Written only with `build_rows` = `full`. A delta item is `{label, line, sub, measure, source, values}` rendered by `SheetBuilder.delta_block` at the bottom of Revenue Build, Margin Build or Income Statement. `spec_builder.delta_items` builds items from the `deltas` rows (`sheet`, `line`, `label`, `measure`, `source`, `data_label`, `data_section`, `from`, `to`). The page passes the proposal's rows: consensus growth for total revenue and for each revenue-tree node, and consensus margin for gross margin and adjusted operating margin when the data carries those labels.

| `measure` | Compared | External values from `data_label` | Delta row |
|---|---|---|---|
| `growth` (default) | the line's `pct_yoy` sub (or `sub`) | `v / prior-year v - 1` for estimate periods where both exist | `∆ to <source> (bps)` = `=(ref-ext)*10000`, format `bps_delta` |
| `margin` | the line's `pct_of` sub (or `sub`) | the series' estimate-period values | the same bps row |
| `level` | the line itself | the series' estimate-period values | `∆ to <source> (%)` = `=ref/ext-1`, format `pct_cons` |

`from` and `to` clip the periods by column. An item may carry `values` directly instead of `data_label`. `DataView.series` checks KPI History labels before the parsed data. `spec_builder` does not read `guidance` or `buyside` into delta rows.

Rendering: the external row `ext.<source>.<line>.<sub>` is labelled `<source> <label> % YoY ` for growth and `<source> <label> ` otherwise, bold, kind `none`, typed blue values, `fy: blank`; the delta row `ext.<source>.<line>.<sub>.delta` is bold italic on yellow (FFFF00) with a bottom border, and exists only where the external value exists: `=(K16-K83)*10000` shape.

## 6. Driver types, the formulas they generate and how blank driver cells are filled

`build_driver_specs` turns each driver row into a driver spec: `id` (`clean_id`), `label`, `section` (`revenue`, `cost`, `is`, `bs`, `cf`), `fmt` from the format (`%` -> `pct_plain`, `bps`, `amount` -> `amount_s`, `price`, `shares`, `x` -> `mult`), `cased` (Y/N), `fy` (`sum`, `avg`, `last` or `first`; when the row gives none, `sum` for an amount and for basis points added quarter on quarter, `avg` for a rate, a price, a multiple or a share count), `values` from the grid (`{case: {pid: value}}`, or `{"Active": {...}}` when uncased), `notes`, `single`, and `target` = `{line, sub}`. The row's `target_sub` comes from `_default_sub(type)` in `inputs_workbook.py`: `yoy_pct` -> `pct_yoy`, `qoq_pct` -> `pct_qoq`, `net_adds` -> `net_adds_qoq`, `bps_qoq` -> `bps_qoq`, `bps_yoy` -> `bps_yoy`, `pct_of_base` -> `pct_of`, others none. A `gm_pct` driver's target is re-pointed by `build_spec` to the gross-profit line's `pct_of` row (the GM % the analyst is estimating), and a `single` driver's one value is moved to the first Drivers & Casing column. A driver attaches to the line named by its target line id (first match wins). The type and custom formula are consumed by the tree builders and stripped, so the spec stores formulas, not types. A driver from `canon.DEFAULT_DRIVERS` is dropped unless something refers to it: a line that reads it, the inputs that made it, a side build that names it, or a driver that stays and names it in a cell, in its formula or in its fill rule (followed until nothing is added, so a helper of a helper stays too). A target naming a line absent from the model is cleared, and the Active row then shows no realised history. Once the blank cells are filled, `unknown_drivers` reads every driver reference written by hand, in the drivers' cells, in the lines of the Revenue Build and the Margin Build and in the side builds. It reads what the build reads as a formula and nothing else (`_texts`: a label, a name, a title or a note is words, and a typed cell is a formula only when it starts with `=`), and each reference as the engine reads it, the spaces inside its braces taken off. A `{drv:<id>}` whose driver the model does not have, a `{drv:<id>:<Case>}` on a driver that carries no cases, and a case the model does not have are a `DecisionError` (`formulas: ...`, the blocking item `dec:build`). It names where each formula stands (the driver with its case and period, the line with its sheet, the side build), one line for a fault however many of a driver's cells hold it, so a mistyped driver id stops `resolve` with its reason and never reaches the workbook build as a driver that is not found.

What each type writes on the line it drives (`level_line` for revenue, KPI and `direct` lines; `cost_line` for COGS and opex lines). `L` is the line, `D` the driver:

| Type | Estimate quarters (`proj_dsl`) | Annual-only years (`annual_dsl`) | Sub-row fed |
|---|---|---|---|
| `yoy_pct` | `={L@py}*(1+{L.pct_yoy})` | same template (`@py` = prior FY) | `pct_yoy` |
| `qoq_pct` | `={L@pq}*(1+{L.pct_qoq})` | `={L@py}*(1+{drv:D})`: the driver is read as y/y; the `% qoq` row shows the link | `pct_qoq` |
| `net_adds` | `={L@pq}+{L.net_adds_qoq}` | `={L@py}+{drv:D}` | `net_adds_qoq` |
| `bps_qoq` | `={L@pq}+{L.bps_qoq}/10000` | `={L@py}+{L.bps_qoq}/10000` | `bps_qoq` |
| `bps_yoy` | `={L@py}+{L.bps_yoy}/10000` | same template | `bps_yoy` |
| `pct_level`, `absolute` | `={drv:D}` | `={drv:D}` | none: the line is the driver |
| `custom` | the driver's `formula` (an `=` is put in front when missing; a `custom` driver without a formula is carried `flat`) | same formula | none |
| `flat` (no driver) | `={L@pq}` | `={L@py}` | none |
| `pct_of_base` (cost) | `={base}*{drv:D}` | same template | none: the `pct_of` row is computed and is where the Active row reads realised history |
| `gm_pct` (cost) | `={base}*(1-{drv:D})` | same template | none: the GM % row of the gross-profit line is computed and is where the Active row reads realised history |
| `cost_per_unit` (cost) | `={Revenue Build!volume_id}*{drv:D}*{months}` | same (`{months}` = 12) | none |
| `absolute` (cost) | `={drv:D}` | same | none |
| `yoy_pct` (cost) | `={L@py}*(1+{L.pct_yoy})` | same | `pct_yoy` |
| `single` | one constant per case in the first drivers column; reference it as `{drv:D@<first drivers pid>$}` because the Active row is blank elsewhere | | none |

On a cost line `custom` works as above and an unknown type becomes `flat`. A `cost_per_unit` driver reads the row's `volume_id`, the `kpi` line of the revenue tree that counts the units: without one, or with one that names no line of the tree or a revenue line (revenue times a cost per unit is no cost), the build stops with a `DecisionError` (`cost_tree: <label> is a cost per unit, and its volume_id ...`). Cost lines set no `annual_dsl`, so annual-only years reuse `proj_dsl` with `@pq` meaning the prior FY; a cost line without history uses its projection formula for history too. A revenue node of kind `growth`, `direct` or `share` that no driver row drives gets a single uncased driver of its own, written to Drivers & Casing and filled like any other (`IMPLICIT_DRIVER` in `build_spec`): `<id>_g` (`yoy_pct`), `<id>_lvl` (`absolute`) or `<id>_share` (`pct_level`, on the `% of` row); the build notes carry a point naming the lines. A KPI node without a driver is carried `flat`. A cost row or KPI without a driver is carried forward flat (`={id@pq}`), which the review step should call out. Two plug lines keep history footing: `other_cogs` (reported total cost of revenue minus the modelled COGS lines, projected at the prior year's level) and `other_opex` (reported operating income reconciled to gross profit minus the opex lines, zero in estimates); on the income statement `other_nonop_plug` does the same between operating income and reported pre-tax income. Balance-sheet group totals that an export lacks (CapIQ has no non-current subtotals) are derived from the totals it does report before the per-group plugs are computed, and buybacks reduce APIC when the company reports no treasury line. FY columns with quarters never use the driver; they aggregate the line's quarters by its `fy` rule and compute variance rows from those FY levels.

A driver cell may hold `{side:<tab>!<row key>}` (a link to a side build's period table, `expand_side_links`); it becomes the address of that period's cell, and a period the table does not cover loses the link and is filled like any other blank (a line in the build notes).

Worked examples, as built (ILMN, five cases):
- `yoy_pct`, cased: `seq_cons_g` drives `seq_cons` (Revenue Build row 21, `% yoy` row 22; case rows 14-18 and Active row 19 on Drivers & Casing). 3Q26E: K21 `=F21*(1+K22)`, K22 `='Drivers & Casing'!F19`. FY2026E: M21 `=SUM(I21:L21)`, M22 `=M21/H21-1`. FY2029E: X21 `=W21*(1+X22)`, X22 `='Drivers & Casing'!S19`. Drivers & Casing: D19 `='Revenue Build'!I22` (realised 1Q26 growth); the Bear case row is a formula on Base (F15 `=F16-0.03`); F19 is the Active formula of section 10.
- `gm_pct`, cased: `gm_pct` drives the cost of revenue line (Margin Build row 22, base `m_total_rev` row 18): K22 `=K18*(1-'Drivers & Casing'!F51)`, `% of Total Revenue` K23 `=K22/K18`, gross profit K36 `=K18-K22`, `GM %` K37 `=K36/K18`; Active D51 `='Margin Build'!I37`.
- `pct_of_base`, uncased: `sga_pct` drives `sga` (row 42, base `m_total_rev` row 18): K42 `=K18*'Drivers & Casing'!F54`, K43 `=K42/K18`; FY2029E X42 `=X18*'Drivers & Casing'!S54`. Active row 54: F54 typed, D54 `='Margin Build'!I43`, H54 `=SUM(D54:G54)`.
- `pct_level`, uncased: `tax_rate` on the Income Statement (row 52): K52 `='Drivers & Casing'!F76`; FY M52 `=M50/M48`; `tax` K50 `=K48*K52`. Drivers row 76: F76 typed 0.21, H76 `=G76` (`fy: last`), D76 `='Income Statement'!I52`, S76 `=R76`.
- `absolute`, uncased: `dep` (Income Statement row 58): K58 `='Drivers & Casing'!F79`; Drivers row 79: H79 `=SUM(D79:G79)`, S79 typed for FY2029.
- `bps_qoq` (shape, not in the examples): a pct line on row r with its `bps qoq` row s: 3Q26E `=J<r>+K<s>/10000`, with K<s> linking the driver; FY columns with quarters take the line's `fy` rule (`last` for a ratio). `net_adds` and `qoq_pct`: a count line on row r, driver-fed sub on row s, Active row a: 1Q27E `=L<r>+N<s>` or `=L<r>*(1+N<s>)`, FY2029E `=W<r>+'Drivers & Casing'!S<a>` or `=W<r>*(1+'Drivers & Casing'!S<a>)`.
- `single` (shape): the driver occupies column D only (case rows typed, light yellow; Active `=SUMIF($B$<first>:$B$<last>,$B$5,D<first>:D<last>)` without a Variance tab); a `custom` formula reads it as `={drv:D@1Q26$}`. `custom` example: `={L@pq}+({L@4Q27$}-{L@2Q26$})/6`, a straight line between two periods.
- Side build (second example): driver `d14` (a page id) on the Clinical memo line carries `{side:Clinical Build!growth}` in its 1Q27-4Q28 cells (the decisions' `driver_links`), so its Base row links `'Clinical Build'!<cell>` (I27 `='Clinical Build'!H8`) and the other case rows are `=` Base.

### Filling blank driver cells (`fill.py`)

`build_spec` calls `fill.fill_blanks` when the inputs carry `driver_fill` (the page always does). A cell the analyst typed is never touched. A blank estimate cell of the Base row (or the one row of an uncased driver) is filled in this order, and every fill is logged for the build notes (`spec` prints the counts as `filled_cells` and the periods nothing could fill as `left_blank`):
1. the driver's own rule, when `driver_fill[<id>].base` names one other than `consensus`; its `then` rule covers the periods it has nothing for, and takes over after the rule's `through` period when it has one (`Filler.head`). A rule that gives one figure for every quarter (`flat`, `zero`, `hold`, the history rules) speaks for annual-only years too (`for_year`: the same figure for a rate, a price or a share count, four quarters of it for an amount; `hold` takes the prior year's level, which for `net_adds` and `bps_qoq` is the prior year's four quarters together). The history rules (`last_actual`, `avg4`, `median4`, `history`) read what the driver was in the reported quarters, which for a build driver is what its line did (`Filler.actual`: the growth the revenue line showed, the margin the cost line ran at). Rule language: `references/inputs-page.md`, section 7.
2. Consensus. A statement driver takes its own consensus line (`street.DRIVER_LABELS`) from the first source that has one: Bloomberg, then another file in the folder where Bloomberg has no line, then CapIQ (`street.pick`, which ranks by `source_rank`). The figure is put on the model's sign and scale; a line more than 25% from the reported figures (non-rate drivers) is not used and the build notes say so. A build driver takes what consensus for the driven line implies (`Filler.implied`): growth from consensus levels a year or quarter apart, GM % or % of revenue from consensus cost over consensus revenue, net adds, bps change or level likewise.
3. A statement driver then takes its own recent history (`from_history`): zero for `other_nonop`, `adj_other`, `debt_change`, `buybacks`; the median of the last four reported quarters for a rate (tax, adjusted tax, the six working-capital ratios) or any percent-format driver; the last reported quarter held flat for a run-rate item (`interest_income`, `interest_expense`, `dep`, `amort`, `da`, `sbc`, share counts); the average of the last four for the rest. Where the data has the line by year only (an annual export beside quarterly printouts, `from_last_year`), a flow takes a quarter of the last reported year, and a rate or a share count the year's own level; a working-capital ratio takes nothing, because a ratio needs the reported balance. Without a rule that asks for it, history is not used for annual-only years or for build drivers.
4. A build driver nothing fills stays blank and reads as zero (`how` = `blank`).
5. An annual-only year still blank takes the prior year's level (`year_level`: the year's four quarters put together by the driver's rule), logged as `carried`; for an uncased statement driver the Drivers & Casing sheet does that carry itself (section 10).

The other cases of a cased driver are written as formulas on Base (`=` Base cell, `{drv:<id>:Base}`), so changing Base moves them: `cases.step` (one step per case away from Base), `offsets`, `scale`, or `same_as_base`; with no spread they equal Base. `better` says which way Bull lies (default lower for a cost, except `gm_pct`). When the inputs carry `align_signs` (the page sets it), a typed statement driver with the opposite sign to the statements (capex typed positive) is turned round (`align_sign`, fixed-sign drivers only), and a figure a rule gives for such a driver is turned to the statements' sign.

## 7. Revenue-tree kinds (`build_revenue_blocks`)

Nodes come from the revenue tree (`id`, `label`, `parent`, `kind`, `volume_id`, `price_id`, `price_basis`, `data_label`, `data_section`, `format`, `fy_rule`, `hist_formula`; lines added by the decisions' `revenue_tree_add` join it); ids are cleaned to `[a-z0-9_]`. Each line has an id of its own: two rows whose ids clean to one id stop the build with a `DecisionError` (`revenue_tree: 2 lines carry the id <id> (<label> and <label>) ...`, and `cost_tree: ...` for two rows of the cost tree), since the later row would take the earlier one's place without a word; the proposed tree gives a label that reads as an id already taken a number of its own (`service_2`). A `parent` is the id of a line of the tree; `at_the_top` reads a parent written as total revenue itself (`total_rev`, `total_revenue`, where no line of the tree carries that id) as no parent, so the line stands at the top. No line of the tree carries the id `total_rev` itself, the id of the Totals block's line: one given it stops the build with a `DecisionError` (`revenue_tree: the id total_rev is the model's own total revenue line ...`). A line given without a label, or with a blank one, is shown under its id, on the cost tree as well. A parent that names no line of the tree, a line given as its own parent and lines given as each other's parents would leave those lines, and every line under them, off the sheet without a word: the build stops with a `DecisionError` (`revenue_tree: the parent of <label> is given as '<parent>', which is not a line of the tree. <labels> would be left out of the model ...`, the blocking item `dec:build`) that names every line that would be lost. A node's history is the actual quarters of `data_label` (FY totals are rebuilt from quarters, never read). The sheet opens with `Totals:` and `total_rev` = the sum of the top-level non-KPI roots, then a grey band `<Label>:` per root and its subtree in order.

| Kind | Formula | Notes |
|---|---|---|
| `sum` | `={child}+{child}+...` over non-KPI children | with history: `hist` plus `proj_dsl`, so actuals stay reported and the sum applies to estimates |
| `volume_price` | `={volume_id}*{price_id}`, plus `*{months}` when `price_basis` starts with `per m` | without history the formula is used everywhere; with history it is `proj_dsl` |
| `growth` | `level_line` with the node's driver (default `yoy_pct`) | |
| `share` | `={parent}*{id.pct_total}` | `pct_total` relabelled `% of <parent label>` and placed last; `total` = parent; the driver feeds `pct_total`. The parent is a line projected on its own: under a `sum` parent, or with no parent (total revenue), the share and the sum would be formulas of each other, and the build stops with a `DecisionError` (`revenue_tree: ...`, the blocking item `dec:build`) |
| `direct` | `level_line` with the driver (default `absolute`) | |
| `custom` | the node's `formula` as `proj_dsl` | |
| `kpi` | `level_line`; `format` sets the kind: `count` (default), `price`, `%`/`pct`, `amount` | `fy` by kind: count and price `avg`, pct `last`, amount `sum`, overridable by `fy_rule`; `hist_formula` makes history a formula (and `fy_dsl` when `fy_rule` is `formula`); pct KPIs italic, others bold |
| anything else | `={id@pq}` | |

A driver aimed at a `sum` line that has parts never reaches the build (`resolve` raises it as a blocking `drv:` item). For the build notes, `addup_points` compares each line that keeps its reported history and is projected as the sum of its parts with that sum in each of the last four reported quarters (the ones a projection builds on: the latest quarter, and the same quarter a year earlier for growth year on year), and the revenue lines together with the total revenue reported. A quarter is off when the two differ by more than 1% and by more than rounding (half a unit of the last decimal printed, for each figure compared); the point (`points` in the spec, printed by `spec`) lists the quarters that are off, quotes the latest of them, and words the cause by its direction: parts short of the line are a part missing or on another basis, parts above it an overlap. `unread_drivers` runs once the blank cells are filled and adds a point for every kept driver that nothing reads: no line's projection, no side build and no cell of a driver that is itself read names it (a driver on a line of a kind that reads none, the second of two drivers aimed at one line; a helper named in a fill rule's formula is read through the driver the rule fills). `idle_points` adds one for a statement driver of the page that the model does not read on this data although figures were typed for it (`da` where the model projects `dep` and `amort`, or the reverse), and names the drivers the model reads in its place.

Top-level revenue lines get `pct_total` appended to their variance rows. KPI nodes are not revenue, whatever their `format` (an `amount` memo line included): they are excluded from `total_rev` and from parents' sums on the Revenue Build and from the income statement's revenue lines alike, and are what `volume_price`, `share` and custom formulas refer to. `verify` compares the two totals after a recalculation and reports a gap as `revenue_tie`.

## 8. Cost blocks (`build_cost_blocks`, Margin Build)

Revenue links first: `m_<id>` for every top-level revenue line and `m_total_rev`, green links to Revenue Build (with a `% yoy` row that a default build drops, section 4).

Cost of Revenue: one line per cost-tree row whose Section starts with `cogs`; with more than one COGS id (the plug counts) each sits in a band named after its `segment`. The base is `m_<segment>` when the segment is a top-level revenue line, and `m_total_rev` when none is given or it is written as total revenue itself (`total_rev`, `total_revenue`). Any other segment, one that names no line of the revenue tree or a line the sheet carries no revenue for (a line under another, a kpi line), is a `DecisionError` (`cost_tree: the segment of <label> is given as '<segment>', which is not a line of the revenue tree ...`, the blocking item `dec:build`): held against total revenue under another line's name, the cost would show a margin that is not the one asked for. Two cost-of-revenue rows held against one revenue line (the same segment, or total revenue for both) are a `DecisionError` as well (`cost_tree: <label> and <label> are both held against <revenue line> ...`): the gross profit and the margin shown under a cost line are that revenue less that one cost, and the incremental rows carry the revenue line's id, so each revenue line holds one cost of revenue (a side build can work out its parts and feed the line's driver). The first sub is `pct_of` (`% of <base label>`). Where reported total cost of revenue differs from the sum of the modelled COGS lines by more than 0.01, `other_cogs` (`Other Cost of Revenue (amortization, other items)`) carries the difference, history typed and projections `={other_cogs@py}`. With more than one COGS id (the plug counts) the sheet also gets `total_cogs` and `total_gp` (`GM %`); with one, `total_cogs` is that line and gross profit is its `gp` line. `total_cogs` adds every COGS row, so a row held against total revenue beside rows held against segments must be a cost those rows do not hold (an unallocated cost): the whole company's cost of revenue given there would be counted on top of the segments' costs. The gross-profit id is the cost id with `cogs` replaced by `gp`, else `<id>_gp`.

Incremental-margin block (setup `incremental_blocks`, default Y), four rows per COGS line with `needs: py` and `fy: formula`: `<gp>_chg` (`y/y $ change in <base> gross profit`), `<base>_chg`, `<cogs>_inc` (`Incremental <base> COGS`) and `<gp>_inc_gm` (`Incremental <Base> Gross Margin`, kind `pct`, subs `bps y/y` and `bps q/q`). Then the gross-profit line `<gp>` = base minus cost with `<Base> GM %`.

Operating expenses: a bold subtitle `<Label>:` then the line (base `m_total_rev`, `% of Revenue` first). SBC split (setup `sbc_split` not `no` and the row's `sbc_data_label` has history): `sbc_<id>` projected as `={total_sbc}*{sbc_<id>@py}/{total_sbc@py}` (last year's share of total SBC) and `<id>_ex` = line minus SBC with `ex-SBC % of Revenue`, `ex-SBC % yoy`, `ex-SBC $ yoy`. `other_opex` (`Other Operating Expenses (plug for actuals)`) appears when revenue minus total COGS minus modelled opex differs from reported operating income: history typed, estimate quarters typed `0` on light yellow (blue, for the analyst to overwrite), annual-only years `={other_opex@py}`. `total_opex` sums the opex ids (plug included) with `% of Revenue`, the amount subs and `inc_ratio` (`Incremental Opex/Incremental Revenue (y/y)` = `=({id}-{id@py})/({m_total_rev}-{m_total_rev@py})`); `total_opex_ex` follows when SBC is split. `total_sbc` holds reported SBC and projects `={drv:sbc}`, with the sub `cor` (`SBC - Cost of Revenue (implied)`, total minus the split lines) when a split exists.

Operating Income: `op_inc` history is the reported figure, projections `={total_gp}-{total_opex}`. Subs: `% margin`, `bps y/y` (`=({id.pct_of}-{id.pct_of@py})*10000`), `pct_yoy`, `usd_yoy`, `Incremental Operating Margin (y/y)` and `(q/q)` (quarters only), and `Check` = `=ROUND(gp - total_opex - op_inc, 6)` (ILMN K64 `=ROUND(K36-K53-K60,6)`). The Check must be 0 in every column: in history it proves the plugs reconcile the build to reported operating income, in estimates it is 0 by construction. `verify` reads every row whose label is `check` or `Check` on any sheet and reports non-zero values as failures. Margin Build delta items, in a `full` build, come last.

## 9. Condensed statements (`build_statement_blocks`, `canon.py`)

`canon.IS_LINES`, `BS_LINES` and `CFS_LINES` list the condensed line sets with Bloomberg and CapIQ synonyms (matched case- and punctuation-insensitively, optionally within a data section) and a role. A `mapping` entry in the decisions can point a line at another `data_label` or drop it (`keep` = N). Lines without history are dropped except where noted; `fmt` is `amount_s`.

Income Statement (`fy: sum` unless stated): `is_<root>` per top-level revenue line (history typed, projections link Revenue Build); `total_rev` = their sum with `% YoY Growth`; `cogs` (history; projections link Margin Build `total_cogs` or the single COGS line); `gp`; `is_<opex>` per Margin Build opex id (`other_opex` included); `total_opex_is`; `op_inc_is` = gp minus opex. Below operating income: `interest_income` and `interest_expense` (always present), `other_nonop` (when in the data), projected `={drv:<id>}` when the driver exists else `={<id>@py}`; `nonop_net`; `pretax`; `tax` = `={pretax}*{tax_rate}`; `tax_rate` (kind `pct`, history `={tax}/{pretax}`, projections `{drv:tax_rate}`, FY columns `={tax}/{pretax}`); `nci` when reported (`={nci@py}`); `ni` = pretax minus tax (minus nci). Memo: `dep` and `amort` when either has history or no D&A total exists, else `da`, each from its driver; `ebitda` = `op_inc_is` plus D&A; `sbc`; `ebitda_ex` = ebitda plus sbc. Per share: `shares_basic`, `shares_dil` (`fy: avg`, from drivers); `eps_basic` = ni / shares, `eps_dil`, `adj_eps` = adj_ni / shares_dil, history typed where reported, FY columns recomputed through `fy_dsl`.

**Depreciation tied to the reported total (`tie_depreciation`).** When the data carries depreciation, amortization and their total, and in a period the three do not tie (`|dep + amort - total|` above the larger of 1 and 2% of the total, and the total less amortization carrying the total's sign), `dep` takes the total less amortization for that period, because the total is the cash flow statement's own figure. Periods that tie are untouched; the data itself is not changed; the build notes name the periods and give one example.

**Adjusted block.** Setup `adjusted_block`: `yes` includes it; `auto` (the default) includes it when the data has adjusted operating income or adjusted EPS; any other value leaves it out. Rows: `adj_sbc` = sbc (only when stock compensation is added back), `adj_amort` = amort (only when the model has an `amort` line), `adj_other` (history = adjusted OI minus OI, minus SBC when added back, minus amortisation when the model has an `amort` line; projections `{drv:adj_other}`), `adj_oi`, `adj_pretax` = adj_oi plus nonop_net, `adj_tax` = adj_pretax x `adj_tax_rate` (history = 1 minus adjusted NI / (adjusted OI plus non-operating); projections `{drv:adj_tax_rate}`), `adj_ni`, `adj_ebitda` = adj_oi plus `dep` (or `da`). Setup `adj_sbc_addback`: `Y` adds SBC back, `N` (any value other than y, yes, true, 1, x) does not, `auto` reads it off the reported figures (`sbc_added_back`). The page sets `auto`; a build whose setup lacks the key uses `Y`. The `auto` reading takes the last 8 reported quarters of the model; in each, (adjusted OI minus operating income minus amortisation, the last only when the model has an `amort` line) divided by the quarter's SBC; quarters missing a figure or with zero SBC are skipped; with fewer than two quarters left SBC is taken as added back; otherwise the median ratio decides, 0.5 or more meaning added back. When it is not (and the block is in), the build notes say the adjusted figures keep stock compensation as an expense. The Tearsheet metric comes from the chosen multiple (section 12).

Balance Sheet (`fy: last`; totals `fy: formula`): lines are grouped `ca`, `nca`, `cl`, `ncl`, `eq`. Where a reported subtotal (`BS_TOTALS`) differs from the mapped lines by more than 0.01, a plug (`other_ca`, `other_nca_plug`, `other_cl_plug`, `other_ncl_plug`, `other_eq_plug`) holds the difference and is carried flat (`other_eq_plug` also takes buybacks when there is no treasury or APIC line, and net income and dividends when there is no retained-earnings line). Roll-forwards by role; "when present" means the data has that cash-flow line:

| Role | Lines | Projection |
|---|---|---|
| `cash` | cash | `={Cash Flow Statement!end_cash}` |
| `pct_rev`, `pct_cogs`, `pct_costs` | receivables, prepaid, deferred_rev; inventory; payables, accrued | with a ratio: `={drv:<x>_pct}*<base>*13/{weeks}` with base `{Income Statement!total_rev}`, `{Income Statement!cogs}` or `({Income Statement!cogs}+{Income Statement!total_opex_is})` (`WC_DRIVER_FOR`); without: `={<id>@pq}` (below) |
| `ppe` | ppe | `={ppe@pq}` minus capex (when present) minus `{Income Statement!dep}` (`da` when there is no `dep`); capex is negative on the CFS |
| `intangibles` | intangibles | `={intangibles@pq}-{Income Statement!amort}` when an `amort` line exists |
| `debt` | lt_debt | prior `+{Cash Flow Statement!debt_change}` `+{Cash Flow Statement!debt_repaid}` when present |
| `apic` | apic | prior `+{Income Statement!sbc}` `+stock_issued` `+rsu_tax` when present, `+buybacks` when present and there is no treasury line |
| `treasury` | treasury | prior `+{Cash Flow Statement!buybacks}` when present |
| `retained` | retained | prior `+{Income Statement!ni}` `+dividends` when present |
| `flat`, `plug` | everything else | `={<id>@pq}` |

A balance-sheet line with a ratio role (`pct_rev`, `pct_cogs`, `pct_costs`) is driven by its ratio driver only when the data has that line's balance in the last reported quarter. Otherwise (a line the data carries by year only, or a line an annual export folds into another) it is held flat at the prior quarter and gets no driver: a ratio would book the whole balance as a change in the first projected quarter. The ratio drivers nothing ends up using are dropped from Drivers & Casing. Every ratio-driven line gets its change line on the cash flow statement, even when the data has no such cash-flow line (role `wc:<line id>` in `canon.CFS_LINES`; its history is blank and the reported operating items stay in `other_op`).

The `*13/{weeks}` factor states the driver as a ratio to a 13-week quarter's flow, so a 14-week quarter and the 52-week annual-only columns (ratio x annual flow x 13/52) give the same balance. Totals: `total_ca`, `total_nca` (`=SUM(first:last)` of the group), `total_assets`, `total_cl`, `total_ncl`, `total_liab`, `total_equity`, `total_le`, and `bs_check` = total_assets minus total_le.

Cash Flow Statement (`fy: sum`): `cf_ni`, `cf_da`, `cf_sbc` link the Income Statement in every column. Working-capital lines (role `wc:<bs line>`): history typed; projections `=-({Balance Sheet!x}-{Balance Sheet!x@pq})` for asset lines and `=({...}-{...@pq})` for liabilities (an asset increase consumes cash); when the balance-sheet line is missing, typed `0` inputs instead. `investments` = `-(` the changes in `st_inv` and `lt_inv` `)`. Driver lines (`capex`, `debt_change`, `buybacks`, `dividends`, `stock_issued`, `rsu_tax`) take `={drv:<id>}`. `zero` lines (`cf_deftax`, `wc_other`, `acquisitions`, `debt_repaid`) and plugs are typed `0` in estimate quarters (blue on light yellow) and `={<id>@py}` in annual-only years. Plugs so history foots: `other_op` = reported CFO minus (NI, D&A, SBC and the other operating lines); `other_inv` and `other_fin` = reported subtotal minus lines; `fx` = reported net change minus (CFO + CFI + CFF). Totals: `cfo`, `cfi`, `fcf` = cfo + capex, `cff`, `net_change` = cfo + cfi + cff (+ fx). `beg_cash`: the first history quarter (and the first annual history column) is typed `={data:beg_cash}` (balance-sheet cash minus that period's net change, else reported BOP), later quarters `={end_cash@pq}`, FY columns `fy: first`, annual-only years `={end_cash@py}`; `end_cash` = net_change + beg_cash (`fy: formula`); `cash_check` = end_cash minus `{Balance Sheet!cash}`, written only when the balance sheet has a cash line; without one the row is left off and the build notes carry a point saying so.

**Which quarters are reported, and what a line takes where it only has an estimate.**
- `parse_data.merge` reads a quarter as reported when any file marks it so, except that a balance-sheet date alone does not make it reported: when one file reports a quarter, another estimates it, and the file that reports it has no reported revenue for it (an annual export carries the latest balance sheet on its own), the quarter goes back to being an estimate. Those quarters are listed in `data["held_back"]` and in a parse warning. The rule applies only when some file has reported revenue at all. When files disagree on the last reported quarter, the latest is taken.
- For a quarter the model takes as reported, a line whose only figure sits in an estimate column (a printout taken before the report) is read in this order (`DataView._fixed`): a figure the decisions give under `data_fixes` (`"<label>"` or `"<label>|<section>"`, `{"<period>": figure, "_from": text}`), then the reported figure from another export that carries the line under its label or a synonym (another file in the folder first, CapIQ last), else the estimate stays. Lines left with an estimate are `spec["stale"]` (label, section, periods) and one line in `points`, which says the estimate sits in the history and that a fresh printout, or the reported figures typed over those cells, puts it right.

## 10. Drivers & Casing Active rows (`sheets/drivers.py`)

The sheet uses the drivers axis (section 1). B5 holds the active case: the case toggle, with a list validation over the model's cases (Excel refuses any name that is not one of them); every other sheet's B5 is `='Drivers & Casing'!B5`. Sections in order: `Revenue Drivers`, `Cost Drivers`, `Income Statement Drivers`, `Balance Sheet Drivers`, `Cash Flow Drivers` (by driver `section`). Each driver is a block with a bold title row (`label_note` becomes its comment), then one of two shapes. The income statement, balance sheet and cash flow drivers are one line (uncased) unless the analyst switched casing on for that driver on the page; revenue and cost drivers are cased unless switched off. Each driver follows its `cased` flag.

- Cased: one row per case (ids `drv:<id>:<Case>`, typed blue in estimate quarters and annual-only years, FY columns with quarters blank; a case cell may be a formula on Base or a green link to a side build), then the bold `Active` row (`drv:<id>`, top border). Estimate columns, in a model without a Variance tab: `=SUMIF($B$14:$B$18,$B$5,F14:F18)` (the case labels against B5, same column), which is how one cell flips the whole model. With a Variance tab: `=IF(Variance!$C$233=1,Variance!I4,SUMIF($B$14:$B$18,IF(Variance!$C$233=0,$B$5,"Base"),F14:F18))`, where 1 is this driver's scenario number and `Variance!I4` its line for that period (section 13). Actual quarters: a green link to the realised value of the target, `={target.line}` or `={target.line.sub}` (ILMN D19 `='Revenue Build'!I22`); no target, nothing. `single` drivers occupy only the first drivers column (one constant per case on light yellow). A cased statement driver's FY cells are blank like any cased driver's.
- Uncased: only the `Active` row. Estimate quarters typed (blue) from the grid; actual quarters link the target (`='Income Statement'!I52`) or show a typed value; FY columns with quarters aggregate the row by the driver's `fy`: `=SUM(D79:G79)`, `=AVERAGE(D97:G97)` (`=IFERROR(AVERAGE(...),"")` for a year whose quarters were all left blank, so the cell shows nothing instead of a divide-by-zero), `=G76` (`last`), the first quarter for `first`. Annual-only years: the typed value if given, else the spec's `annual_dsl`, else a carry of the prior year's column (`=R76`, the FY2028 aggregate, so a `sum` driver carries a full-year total and a `last` driver carries the rate).

`ctx.drv_rows[id]` records the Active row and every `{drv:id}` token resolves to it. Because the axis starts at the last actual fiscal year, a `{drv:}` reference in an earlier column is blank.

## 11. DCF (`sheets/dcf.py`)

Annual columns only: one per FY column of the model axis (history years included), from D; rows start at 11 under `Discounted Cash Flow`. Every row is `fy: formula` and links the FY columns of the statements (green):

| Row id | Label | Formula |
|---|---|---|
| `dcf_rev`, `dcf_growth` | Revenue, % Growth Rate | `{Income Statement!total_rev}` and its `.pct_yoy` (`needs: py`) |
| `dcf_cogs`, `dcf_gp`, `dcf_gm` | (-) Cost of Revenue, Gross Profit, % Margin | link; rev minus cogs; gp / rev |
| `dcf_opex0..n` | (-) <opex label> | one per `opex_lines` (the Income Statement opex ids) |
| `dcf_ebit`, `dcf_ebit_m` | EBIT, % Margin | gp minus the opex rows |
| `dcf_da`, `dcf_da_pct`, `dcf_ebitda`, `dcf_ebitda_m` | (+) D&A, EBITDA | the sum of `da_lines`; EBIT plus D&A |
| `dcf_tax_rate` | % Tax Rate | history `{Income Statement!tax_rate}`; estimates `=$D$41` (the WACC-block input) |
| `dcf_taxes`, `dcf_nopat`, `dcf_da2` | (-) Taxes, NOPAT, (+) D&A | EBIT x rate; EBIT minus taxes; `={dcf_da}` |
| `dcf_nwc`, `dcf_nwc_pct` | (+/-) ∆NWC, % of Revenue | the sum of the CFS working-capital lines (`nwc_lines`) |
| `dcf_capex`, `dcf_capex_pct` | (+/-) CapEx, % of Revenue | `{Cash Flow Statement!capex}` (negative) |
| `dcf_ufcf` | UFCF | NOPAT + D&A + ∆NWC + CapEx |
| `dcf_dp` | Discount Period | estimate years only, from each year's end date: first `=MAX(0,DATE(2027,1,3)-$D$40)/2/365` (half the stub to that year end), second `=(MAX(0,DATE(2028,1,2)-$D$40)-182.5)/365`, then the previous cell `+1` |
| `dcf_df`, `dcf_pv` | Discount Factor, PV of UFCFs | `=1/(1+$D$48)^E34`; `=E33*E35` |

WACC block (column D, blue inputs from the `dcf` inputs; ILMN rows 40-48): Valuation date, Tax Rate, Rfr, Beta, ERP, Ke `=D42+D43*D44`, After-Tax Kd, Equity Weight, WACC `=D47*D45+(1-D47)*D46`. Terminal Value: a case table in F/G (exit multiples typed per case, blue on light yellow; `Active` `=SUMIF($F$50:$F$55,$B$5,G50:G55)`), `Exit EV/EBITDA` = the active cell, `<last FY> <metric label>` (ILMN `FY2030E Adjusted EBITDA`, `='Income Statement'!Y87`: the Income Statement's `adj_ebitda` line when the model has the adjusted block, whatever multiple the Tearsheet uses, else the last column of `dcf_ebitda`), `TV` = their product, `PV of TV` `=D54/(1+D48)^((DATE(2030,12,29)-D40)/365)`. Equity Value: `PV of UFCF` `=SUM(E36:I36)` over estimate years, plus `PV of TV` = Enterprise Value; `(+) Cash & Investments` = `bridge.cash_lines` at the Balance Sheet column of the last quarter ending on or before the valuation date, else the last reported quarter (ILMN `='Balance Sheet'!K15+'Balance Sheet'!K16`); `(-) Debt & Lease Liabilities` = `=-(...)` of `bridge.debt_lines`; optional `bridge.other_adjustments` rows (`label`, `value`); Equity Value; when the trading currency differs from the reporting currency, an FX row (`company.fx_rate`, blue) and the converted equity value; `Diluted Shares (mm)` (input, else the Income Statement's `shares_dil` at the last reported quarter); `Implied Share Price` = equity / shares; `Current Share Price` `=Tearsheet!D39`; Upside = implied / current minus 1. `ctx.dcf_cells` hands these cells to the Tearsheet.

## 12. Tearsheet (`sheets/tearsheet.py`, `cases.py`)

The valuation multiple (setup or tearsheet `valuation_multiple`, `valuation_config`) picks the metric and the bridge from price to value; a name the model cannot support falls back to EV/EBITDA:

| Multiple | Bridge | Metric line tried in order |
|---|---|---|
| EV/EBITDA | `ev` | `adj_ebitda`, `ebitda` |
| EV/EBIT | `ev` | `adj_oi`, `op_inc_is` |
| EV/Sales | `ev` | `total_rev` |
| P/E | `per_share` | `adj_eps`, `eps_dil` |
| P/FCF | `equity` | Cash Flow Statement `fcf` |

`px_of` writes the price from a metric and a multiple: `ev` `(metric*mult+cash-debt)/shares*fx`, `per_share` `metric*mult*fx`, `equity` `metric*mult/shares*fx`.

**Fixed cells.** `Current Px` D39 is `=IFERROR(BDP("<ticker_code>","PX_LAST"),F39)` for `price.source` bloomberg (`CIQ(...,"IQ_LASTSALEPRICE")` for capiq, `FDS(...,"P_PRICE")` for factset, the typed value for any other source); F39 is the typed fallback price (blue), H39 its date. Bridge (rows 41-45): Equity Value `=D39/E42*DCF!<shares cell>` (price in reporting currency x diluted shares), E42 the FX rate (`=DCF!<fx>` or a typed 1), `(-) Cash & Investments` `=DCF!<cash cell>`, `(+) Debt & Lease Liabilities` `=-DCF!<debt cell>`, Enterprise Value `=E41+E44-E43`; E47 the metric of `current_multiple_period` in the active case (`='Income Statement'!R87`), E49 the current multiple (`ev` `=E45/E47`, `per_share` `=D39/E42/E47`, `equity` `=E41/E47`). Multiples grid from row 51: block labels across (E51, F51), one row per case ranked Blowout, Bull, Base, Bear, Disaster, typed blue on light yellow. Under it, one row apart: `Position` (list validation `Long,Short`; ILMN five cases E58, three cases E56) and `Multiple Step (x)` (the row below; default 0.1; E59 or E57). So the grid, Position and Step rows move down by one row per case; everything above row 51 is fixed.

**Per-block case columns.** Up to two target blocks: block 1 in C-F with values in E, block 2 in H-K with values in J. Cases in the order Base, Bull, Bear, Blowout, Disaster, seven rows each from row 4 (five cases use rows 4-37, above `Current Px`). Per case: `<metric_label> (<FYxxE>)` = `='Income Statement'!W87` (green) or, once `cases` has run, the typed case value (blue); `(x) <multiple_label>` = a link to the grid; `Px Tgt` = `px_of(...)`, for ILMN `=(E5*E6+$E$43-$E$44)/DCF!$D$66*$E$42` and, for P/E, `=E5*E6*$E$42`; `% upside/(downside)` = px / $D$39 - 1; `% IRR` `=IFERROR((E7/$D$39)^(1/YEARFRAC(DCF!D40,DATE(2027,12,31)))-1,"NM")` from the valuation date to the block's `target_date`.

**Blended block per target (M3 and M15).** Cases ranked best to worst, the first block's weights typed in N (second block `=N<row-12>`), Mult, metric and Px links, `%` upside; `Blended Px Tgt - <blended_label>` `=SUMPRODUCT(N5:N9,Q5:Q9)`, its upside and IRR, and `R/R`, where n = ceil(cases / 2) and R holds the case upsides. Long: `AVERAGE(<best n>)/<worst>*-1`; Short: `AVERAGE(<worst n>)/<best>*-1`, written as `=IF($E$58="Short",AVERAGE(R7:R9)/R5*-1,AVERAGE(R5:R7)/R9*-1)` (five cases; with three cases `AVERAGE(R6:R7)/R5*-1` and `AVERAGE(R5:R6)/R7*-1`). A Long's reward is the better half of the cases over the worst case's downside; a Short's is the mirror image. With two blocks, `Blended R/R` (two rows under the second block) is `=AVERAGE(Q13,Q25)` of the two R/R cells.

**Tactical R/R tables.** One per block, to the right of the blended blocks: block 1 in T-Y, block 2 in AA-AF. Title row 3, `Tactical R/R - <block label> - <selected case> Case` (`="Tactical R/R - YE2027 - "&'Drivers & Casing'!$B$5&" Case"`), headers in row 4, 30 rows (5-34) with the anchor row 19 boxed: 14 rows above and 15 below. Columns: `Price`, `% Up`, `% Down`, `R/R`, `% Move`, and the multiple (header `EV/EBITDA`, `P/E`, ...). In the examples (five cases, T-Y, rows 5-9 and `$E$58`/`$E$59`):
- Multiple (Y): the anchor row is `=INDEX($O$5:$O$9,MATCH('Drivers & Casing'!$B$5,$M$5:$M$9,0))`, the multiple of the case selected in Drivers & Casing B5; each row above is the row below plus the step (`=Y6+$E$59`), each row below the row above minus it (`=Y19-$E$59`).
- Price (T): `px_of` on the selected case's own metric, `=(INDEX($P$5:$P$9,MATCH('Drivers & Casing'!$B$5,$M$5:$M$9,0))*Y5+$E$43-$E$44)/DCF!$D$66*$E$42` (P/E: `=INDEX($P$5:$P$7,MATCH(...))*Y5*$E$42`).
- `% Up` (U): the probability-weighted positive returns (weights add to 1) from this row's price to each case's price target, `=SUMPRODUCT($N$5:$N$9,($Q$5:$Q$9/T5-1)*(($Q$5:$Q$9/T5-1)>0))`; `% Down` (V) the same with `<0`.
- `R/R` (W): `=IFERROR(IF($E$58="Short",-V5/U5,-U5/V5),"NM")`: a Long divides the up by the down, a Short the down by the up. The column has a red-white-green colour scale.
- `% Move` (X): `=T5/$D$39-1`.

**Price and `cases`.** The price lives in D39 and F39, its date in H39. With a live feed (price source Bloomberg, CapIQ or FactSet) D39 reads the feed and falls back to the price typed in F39, so F39 is the cell that takes a price; with the price source Hardcode D39 holds the typed price itself, so D39 takes it. With neither a loaded feed nor a typed price the model has no share price. The statements compute one case at a time, so each case's metric is snapshotted. `fmb cases <model.xlsx> <spec.json>` sets the Variance scenario cell to 0 if it is not, sets B5 to each case in turn in Excel, recalculates, reads the metric row (on the Income Statement, or the Cash Flow Statement for P/FCF) at each block's `metric_period` column, restores B5, types the values into the Tearsheet metric cells (bold blue) and saves. It writes nothing else, price cells included. `tearsheet.case_metric_values` in the spec pre-seeds the same cells.

## 13. Variance tab (`sheets/variance.py`, `street.py`, `variance_config` in `spec_builder.py`)

The tab compares the Street with the model for every projected period, one block per cased driver. It exists when the spec's `variance` has rows, the model has a cased driver that is not `single`, and there is a projected period; it sits after Drivers & Casing, uses its own font (Garamond 14) and does not move with the main case selector (B5).

**Rows.** `variance_config` builds the rows from `variance_tab` in the inputs:
- Standard rows (`standard_rows`; with no list all five are used, with a list Revenue is always kept): Revenue (`total_rev`), Gross Profit (`gp`, margin row `Gross Margin`), EBITDA (`adj_ebitda`, else `ebitda`; `EBITDA Margin`), EBIT (`adj_oi`, else `op_inc_is`; `EBIT Margin`), EPS (`adj_eps`, else `eps_dil`; kind `eps`, no margin). All read the Income Statement. The model line and the consensus line are chosen together: for each model line, `street.pick` finds the consensus line whose reported figures sit closest to the model's history; the adjusted line is used first; when its gap exceeds 1% and a later line has a smaller gap, the line with the smallest gap is used.
- Extra rows (`extra_rows`): `{name or label, sheet (default Income Statement), line, sub, kind, margin, fmt}` for a model line (and sub-row) on that sheet (one found on another sheet only is left out, with a warning that names the sheet), plus the comparison: `street_label` and `street_section` (the consensus line of that label, and of that section only when one is given: `pick` returns nothing rather than a line from another section; `street_measure` `growth` compares that line's growth year on year), or `street: {period: figure}` for figures given with the row (for example `{"FY2026": 4480.0}`, shown only for those periods). Keys `x1`, `x2`, ...
- `enabled: false` drops the tab; `street_series: {row key: {label, section}}` in the decisions forces the consensus line of a row.

**An extra row is held to one measure.** `line_facts` tags every model row with what it holds (an amount, a rate, basis points or a per-share figure, from the line's `kind` and `fmt` or the sub-row's `fmt`) and, for a line, its label, its rate rows, how its year stands to its quarters (`_year_kinds`: `sum` for a flow; `level` for a line whose year is `last`, `avg` or `first`, which is also the point of the period its balance stands at; a line whose year is a formula that only adds and subtracts lines, or a `SUM` over a block, read by the two lines that bound it, takes what those lines make it: a `sum` when all are flows; a `level` when its balances all stand at one point of the period, with or without flows beside them, as a subtotal of the balance sheet, net debt and the ending cash are, the balance at the start plus the period's flows being the one at the end; a `sum` again when it is the balance at the end less the one at the start, the change over the period; and no kind, so nothing is held against how its years are put together, when its balances stand at different points of the period and do not cancel or the formula does anything else) and its size: the median of its last eight reported quarters (zeros apart; at least two), from its typed history or, for a line that is a formula in the reported columns, from `Reported`, which works the formula out off the spec the way the engine reads it (lines of the five build sheets, the `@py`, `@pq`, `@-n` and `@<period>` shifts, `SUM({a}:{b})` over the lines of a block, an empty cell counted as zero; a driver, a row under a line, a data key or any other function leaves the line without a size). A rate row under a line has a size of its own, what its formula comes to over those quarters (the growth the line showed, the margin it ran at), and so does a row of basis points (the change it showed, in basis points). `_read_street` then holds the Street figures, given with the row or read from a consensus line, against the model row:

| The Street figures | The model row holds | Outcome |
|---|---|---|
| `kind` `pct`, or `street_measure` `growth` | amounts, basis points or a per-share figure | refused |
| `street_measure` `growth` | a rate row other than `pct_yoy` | refused |
| `street_measure` `growth` | a line that is itself a rate, unless its name reads as growth (`_reads_as_growth`: the label and the id together, an id's underscores as spaces; `growth` says it outright; `y/y`, `y-o-y`, `yoy`, `year on year`, `year over year`, `chg` or `change` say it unless the name is a ratio's: `margin`, `rate`, `bps`, `basis points`, `points`, `pts`, `pp`, `% of`) | refused |
| a consensus line marked as a percentage (`pct`, set by the parser, usually from a % sign in the label) | anything but a rate | refused, with `as_given` or without |
| nothing but zeros | any row | kept, and nothing is said: zero is the same in any measure |
| a consensus line (levels, whatever their size); or figures given that are all below 1, or whose median is above 5,000 | a change in basis points | refused |
| all within 1.5 | a line whose size is 30 or more | refused: rates beside amounts |
| a consensus line whose full years are each within 15% of the sum of their four quarters (`_year_shape` gives `sum`), not marked as a percentage | a rate | refused: amounts beside a rate |
| a median above 1,000, or above 100 and within a factor of ten of the size of the line the rate is a rate of; not a line marked as a percentage | a rate | refused: amounts beside a rate |
| a consensus line whose years are the size of one quarter (0.15 to 0.4 of the sum: `level`) | a line whose year is a `sum` | refused |
| a consensus line whose years are the sum of their quarters | a line whose year is a `level` | refused |
| any figure above 1.5 | a rate | all divided by 100, with a warning unless the line is marked as a percentage; the warning names the smallest figure as well when fifty times it is no more than the largest (fractions and percentages mixed in one row) |
| all within 1.5, the largest 0.5 or more and at least five times the row's own size | a rate | kept as fractions, with a warning that says how they were read |
| figures given whose smallest (zeros apart) is below 1 and fifty times or more below the largest | a change in basis points | kept as basis points, with a warning that names the smallest: a rate mixed in with basis points |
| figures given whose largest is a twentieth of the row's own size or less | a change in basis points | kept as basis points, with a warning: points typed as 1.2 where 120 was meant |
| a median twenty times the line's size or more, or a tenth of it or less | an amount or a per-share figure | shown as given, with a warning (other units) |

Consensus growth is a rate by construction and is not read by its size. Each refusal is a `DecisionError` (`variance_tab: ...`, the blocking item `vrow:spec`; the refusals of several rows come joined by ` | `) that names the ways to write the row. `"as_given": true` on the row lifts what rests on a size, on how a consensus line's years are put together or on a line's name: growth beside a line that is itself a rate, the basis-point refusals and warnings, and every row of the table from "all within 1.5" down, the division by 100 included (so a line marked as a percentage then stays in percent beside the model's fraction). The refusals of the first two rows and of a marked line beside anything but a rate stay, and so does the warning for other units. A row given both `street` figures and a `street_label` shows the figures and warns that the consensus line is not read. A `kind` other than `amount`, `pct`, `eps` and a `street_measure` that does not start with `g` are refused; a row that holds a rate or a per-share figure takes that `kind` whatever was given. The thresholds are rules of thumb: a rate is taken to be 150% at most, a line of amounts to run to 30 or more a quarter.

**Where Street comes from.** `street.candidates` lists every line of the data under one of the metric's labels; `pick` keeps those with an estimate in a projection period, then the best source rank only (`source_rank`: 0 Bloomberg consensus, 1 any other file in the folder, 2 CapIQ), so another file or CapIQ is used only for a measure the better source lacks. Among those, the line closest to the model's reported history over the last four reported quarters wins; lines within 0.2 points of the best gap go to a statement or highlights section, then to label order. `street_values` takes a fiscal year's Street figure as the consensus full-year figure, or the sum of its four quarters when there is none or it is more than 2% from that sum (`year="sum"`: the standard rows, and extra rows on a line summed over the year). An extra row follows the year rule of the model line it reads (`year_rules`, built in `build_spec` from each line's `fy`): `last` takes the fourth quarter when the source has no full-year figure (a balance), `avg` the quarters' average, and a row under a line (`sub`) or a line whose year is a formula shows only the years the source gives. Street cells are typed (grey, also when the Street has no figure for the period).

**Layout of a block.** Header band of period labels (the last four reported quarters and the last reported fiscal year, then each projected period as a Street | Mine pair, fiscal-year totals included), the driver line (realised values link the build row the driver lands on; in each projected period the driver's value under that period's case), the `Case` row of toggles, then per row: the value, its margin row (when it has one), `% yoy` (not for pct rows) and `Δ vs Street` (`=IFERROR(ROUND(Mine/Street-1,3),"")`; for a pct row in bps, `=IF(Street="","",ROUND((Mine-Street)*10000,0))`).

**How Mine is taken.** The block of driver k shows what the model gives when only driver k moves, each period under that period's own toggle and every other cased driver at Base. A scenario table under the last block (rows folded away, title `Scenario Table`) is a one-variable what-if data table whose input is the Scenario cell (ILMN C233, a whole-number validation that holds 0; a red format shows when it is not 0). Row k of the table sets Scenario to k. The Active row of driver k on Drivers & Casing then reads the Variance tab's line for that period (`=IF(Variance!$C$233=1,Variance!I4,SUMIF(...,IF(Variance!$C$233=0,$B$5,"Base"),...))`), and that line is `=SUMIF('Drivers & Casing'!$B$14:$B$18,IF(COUNTIF('Drivers & Casing'!$B$14:$B$18,I5)=0,"Base",I5),'Drivers & Casing'!F$14:F$18)`: the driver's value for the case named in toggle I5, Base when the toggle is empty or not a case. A Mine cell is a link to the table, `=$D$238`: the table cell in row k (238 for the first driver) and the column of that row and period. A fiscal-year column's driver cell shows what the quarters add up to.

**Toggles.** Each projected period has a toggle in its Mine column of the `Case` row, a list validation over the case names (Blowout, Bull, Base, Bear, Disaster, as far as the model has them): type a case name to change it. A fiscal year with quarters has its own toggle (typed `Base`, blue) and its quarters are `=<year toggle>` (black while they follow it, blue once a case is typed over them), so one entry flips the year and a quarter can still be set alone. Annual-only years are typed `Base`.

**Warnings.** `spec` prints `variance_tab_warnings` (`variance.warnings` in the spec). The build notes carry the same warnings from `variance.for_notes`, in the same order and in words written for the analyst: what was read as what, without the keys of the decisions file. The warnings as `spec` prints them:
- `<row>, <FY>: the consensus full-year figure (x) does not tie to its quarters (y); the quarters' total is shown`: the year's Street figure is the sum of its quarters.
- `<row>: the closest consensus line, <label (section)>, sits x% away from the model's reported figures, so the Street column may be on a different basis`: the best candidate's history is more than 1% from the model's, so Street and Mine may not be like for like (for example adjusted against GAAP).
- `<row>: no consensus line with estimates was found, so the Street column is empty`.
- `<row>: the consensus line named for it, '<label>' in the section '<section>', was not found, so the Street column is empty`: a `street_series` entry that matches no line; nothing else is put in its place, whether or not the entry gave a section (the section is named in the warning when it did).
- `extra row '<name>': no model line '<line.sub>' on <sheet>; left out`: the extra row names a line or sub-row that is not on that sheet; `(the model has it on <sheet>)` follows when it is on another. In the build notes it reads `extra row '<name>': the model has no such row on <sheet>, so the row was left out`, without the id.
- `extra row '<name>': the Street figures given (x at most) read as percentages and are taken as such`: rates were typed as 5.5 for 5.5%. For a consensus line not marked as a percentage the warning reads `the Street figures of the consensus line '<label>' ...`. `..., and the smallest, y, as z%: if fractions and percentages are mixed in the row, give every figure as a fraction` follows when the smallest figure sits fifty times or more below the largest.
- `extra row '<name>': the Street figures given (x at most) are read as fractions, x as z%, far above the row's own (about w% in its recent quarters); if they are percentages, give them as fractions (0.01 for 1%)`: figures of 1.5 or less on a rate row, the largest 0.5 or more and at least five times what the row itself ran at.
- `extra row '<name>': the Street figures given (x at most) are read as basis points, and the smallest, y, as y bps: if rates and basis points are mixed in the row, give every figure in basis points (120 for 1.2 points)`: on a row of basis points, a smallest figure below 1 that sits fifty times or more below the largest.
- `extra row '<name>': the Street figures given (x at most) are read as basis points, far below the row's own (about w bps in its recent quarters); if they are percentage points, give them in basis points (120 for 1.2 points)`: on a row of basis points, figures at a twentieth of the change the row itself showed, or less. A legitimately small Street change can draw it too; it is a warning, and the figures stand.
- `extra row '<name>': the figures given with the row ("street") are shown, so the consensus line '<label>' named with them is not read`.
- `extra row '<name>': the Street figures given (about x) are far from the line's own (about y in its recent quarters), so they may be in other units; they are shown as given`: twenty times the line's size or more, or a tenth of it or less; said of a consensus line's figures in the same words.
- `extra row '<name>': consensus line '<label>' in the section '<section>' not found; the Street column is empty` (the section is named when `street_section` was given).

`build` also writes the tab's cells to the map (`variance`: `scenario`, `blocks`, `toggles`, `driver_cells`, `street_cols`, `mine_cols`, `act_cols`, `rows`, `table`); `verify` checks that the scenario cell rests at 0, that the table exists and that each Mine figure equals the model line it reads.

## 14. Number formats (`styles.NUMBER_FORMATS`)

| Name | Format | Used by |
|---|---|---|
| `amount` | `#,##0;\(#,##0\)` | build amounts |
| `pct` | `0.0%;\(0.0%\);\-\%` | build variance and margin rows |
| `pct_plain` | `0.0%` | driver percentages, tearsheet upside |
| `bps`, `bps_delta` | `0"bps";\(0"bps"\)`, `#,##0" bps";\(#,##0\)" bps";\-` | bps rows, delta rows |
| `pct_cons` | `0.0%;\(0.0%\);\-` | external consensus rows |
| `kpi` | `0.0;\(0.0\)` | counts and net adds |
| `price` | `\$0.00;\(\$0.00\)` (symbol from the reporting currency) | per-unit prices |
| `amount_s`, `pct_s`, `shares`, `eps` | `#,##0_);(#,##0)`, `0.0%_);\(0.0%\)`, `#,##0.00_);(#,##0.00)`, `0.00_);\(0.00\)` | statements and drivers |
| `amount_d`, `pct_d`, `mult`, `number1`, `number2`, `number4` | `#,##0;\(#,##0\);"-"`, `0.0%;\(0.0%\);"-"`, `0.0\x`, `0.0`, `0.00`, `0.0000` | DCF and Tearsheet |
| `px`, `px_acct`, `weight`, `date`, `int`, `general` | `"$"#,##0.00` (trading currency), the accounting variant, `0%`, `mm-dd-yy`, `0`, `General` | Tearsheet price and weights, headers |

The Tearsheet's Tactical tables and the Variance tab set their own formats in `tearsheet.py` and `variance.py`.

## 15. Annual history columns

`horizon.annual_hist_years` (setup `annual_hist_years`) adds one fiscal-year column per listed year before the first quarterly year: `Period(kind="FY", annual_only=True, estimate=False)`, labelled `FY2021`, grey like the other FY columns, placed first on the axis (columns D onward), with the quarterly history starting after them. Rules:

- Values come from the data, not from quarters: `hist_only()` keeps actual quarters and these annual columns. `DataView.series()` fills those pids where the Bloomberg printouts have no number from the other exports (`overlay_annual`: another file in the folder first, CapIQ last; the named annual label, else the same label, else a canon synonym, read from the statement's preferred sections first and never from pension, segment, capital-structure, ratio or multiples sheets). A number Bloomberg gives stays.
- `SheetBuilder._value_for()` types `hist` values in these columns and uses the line's `dsl` for computed lines; a formula whose same-sheet references are all blank in the column stays blank (`_refs_all_blank`), and a ratio row whose parent is blank stays blank, so partial annual detail (segments that only a later annual printout has) does not produce zeros or `#DIV/0!`.
- Totals whose children have no data in a column (Revenue Build `total_rev`, Margin Build `total_cogs`, Income Statement `total_rev`) are typed from the annual export for that column (`values`), so the statements foot even where the segment detail is missing.
- Plug lines (`other_opex`, `other_nonop_plug`, balance-sheet group plugs, cash-flow plugs) are computed for these columns from the same annual sources, so the checks tie; `beg_cash` is seeded in the first annual column from cash less the net change in cash.
- Variance rows work across annual columns (`@py` is the previous annual column; the first one has none). The drivers sheet, the DCF's estimate years and the Tearsheet are unaffected; the DCF's annual axis shows the extra history years on the left.
- Weeks in period for an annual column come from the gap to the previous annual column's end when it is between 300 and 400 days, else 52.
