# Side builds

A side build is a free-form tab (an ARPU bridge, a margin bridge, a pricing walk, a volume times price build) that argues a driver's Base case from explicit steps instead of a typed number. The driver's Base-case cells on Drivers & Casing link to the tab's output cells, so the Base case moves when the bridge moves. `fmb/sheets/side_builds.py` renders each tab from a small JSON spec in the house style; `build_model.build` places the tabs between the `||` divider and the Tearsheet and fills them after the build sheets exist, so cross-sheet tokens resolve. You write the spec from the analyst's description; you never choose the numbers. `fmb <command>` stands for `python "<SKILL>/scripts/fmb_cli.py" <command>`, where `<SKILL>` is the skill folder (`fmb doctor` prints it as `skill`).

Contents
1. Where side builds sit in the pipeline
2. The spec
3. Tokens inside cells
4. Linking the driver's Base case
5. The Spotify examples: ARPU Bridge and Margin Bridge
6. From the analyst's paragraph to a spec
7. Formatting conventions for bridges
8. Checks

## 1. Where side builds sit in the pipeline

- The analyst describes each side build on the inputs page: a tab name and a description. `resolve` raises the open item `side:<n>` (n is the row's position in the page's list of side builds, from 1) for each one whose tab name no spec in `side_builds_specs` carries (the match ignores case and surrounding spaces). The description is your brief. The page has no field for the driver: the driver a tab feeds is named in the description, and when it names none and none plainly matches, the tab stands on its own (section 6).
- You write the tab under `"side_builds_specs"` in `W/T_model_inputs.decisions.json` (a list, one spec per tab, as in section 2) and the driver cells that read it under `"driver_links"` (section 4), add the id under `"settled"` with one line on what was done, and run `fmb resolve` again. `resolve` copies `side_builds_specs` into the resolved inputs and `driver_links` into the driver grid; `build_spec` puts the specs into `spec["side_builds"]`. Nothing is merged into `W/T_spec.json` by hand, and `fmb spec` can be run again at any point: the specs and links come from the decisions each time.
- A tab in `side_builds_specs` that the page does not list is still built.
- The rest is the normal run: `fmb spec`, `fmb build`, `fmb verify`, `fmb cases`, and `fmb snapshot <model.xlsx> "ARPU Bridge!A1:K40" out.png` for the visual check of the tab.
- Tab order is fixed by `build`: Cover | Revenue Build, Margin Build, Drivers & Casing (Variance when there is one) || side builds in list order, Tearsheet, DCF ||| statements.
- `name` is the sheet title and what the driver formulas quote (`='ARPU Bridge'!F3`). It must be unique, must not be one of the model's own tab names (`Revenue Build`, `Margin Build`, `Drivers & Casing`, `Variance`, `Tearsheet`, `DCF`, the three statements, `Cover`, the `|` dividers), and must be a name Excel takes: at most 31 characters, none of `[]:*?/\`, no space or apostrophe at either end. A name that breaks one of these is reported before the build as the blocking item `side:spec`.
- Build order inside `build`: placeholders are created after the `||` divider (for tab order); every period sheet and the DCF are laid out and written (`ctx.finalize()`); each placeholder is replaced by `build_side_build`; the Tearsheet is built; a second `finalize()` writes cell notes. A side build can therefore reference any build or statement row. Nothing but a driver link (section 4) or a formula you write yourself reads a side build.

## 2. The spec

One object per tab:

| Key | What it does |
|---|---|
| `name` | sheet title; required |
| `zoom` | `zoomScale` when truthy (70 on the ARPU Bridge, 49 on the wide Margin Bridge) |
| `widths` | `{"B": 59.875, "C": 9.375, ...}` column widths; defaults A = 2.0, B = 56.0, other columns Excel's default |
| `cells` | list of cell objects, written in order; a later entry at the same address overwrites an earlier one |
| `merge` | ranges such as `"B2:C2"`, merged after the cells are written; the top-left cell keeps the value, no wrap is set |
| `period_tables` | blocks of rows across the model's periods, below |

Gridlines are always off.

Cell object:

| Key | Effect |
|---|---|
| `cell` | A1 address, e.g. `"C7"` |
| `value` | label (string), number, Excel formula (string starting with `=`), formula with `{tokens}` (section 3), or `null` for a styled empty cell |
| `fmt` | a `styles.NUMBER_FORMATS` key or a literal Excel format; omitted = General |
| `bold`, `italic` | default false |
| `color` | 8-character ARGB font colour (`"FF0000FF"` blue, `"FFFF0000"` red); omitted = colour rule below |
| `fill` | 6-character RGB (`"E8E8E8"`, `FF` is prefixed) or 8-character ARGB |
| `top`, `bottom` | thin border on that edge |
| `align` | horizontal alignment (`"center"`, `"right"`) |
| `note` | cell comment, authored with the Setup author name (`Analyst` when blank); left out, like every other comment, when the Setup comments policy is "I will add my own" |

Colour rule (`styles.color_for`), applied whenever `color` is omitted:

| Value | Colour |
|---|---|
| number | blue `FF0000FF` (typed input) |
| formula without `!` | black (calculation) |
| formula with `!`, including every resolved token | green `FF008000` (link) |
| label, `null` | black |

Two consequences. A typed input written as arithmetic (`=0.06*10000`, `=(5.50/5.00-1)*10000`) is a formula and comes out black: set `"color": "FF0000FF"` on it, as the Spotify specs do, so it reads as an input. Never set blue on a formula containing `!`: `verify` scans every cell from column D rightwards on every tab except Tearsheet and the dividers, and reports a cross-sheet link coloured blue or a local formula coloured green as a colour violation (column C is outside the scan; follow the rule there anyway). Red text is for the analyst's own commentary only.

Formats you will use (`styles.NUMBER_FORMATS`; a key avoids escaping backslashes and quotes in JSON):

| Key | Excel format | Use |
|---|---|---|
| `bps` | `0"bps";\(0"bps"\)` | bridge steps, subtotals, deltas (the Spotify specs spell the literal string; same format) |
| `bps_delta` | `#,##0" bps";\(#,##0\)" bps";\-` | the builds' delta rows; not used on bridges |
| `pct_plain` | `0.0%` | margins, growth rates, hand-off percentages |
| `pct` | `0.0%;\(0.0%\);\-\%` | the builds' style; shows `-%` for zero |
| `amount` | `#,##0;\(#,##0\)` | currency amounts in mm |
| `price` | `\$0.00;\(\$0.00\)`, with the symbol of the reporting currency in place of `$` (`\€0.00;\(\€0.00\)` for EUR) | per-unit prices such as ARPU |
| `weight` | `0%` | whole-percent inputs (Margin Bridge I3) |
| `mult`, `int`, `general`, `date`, `number1`, `number2`, `number4` | `0.0\x`, `0`, `General`, `mm-dd-yy`, `0.0`, `0.00`, `0.0000` | as named |

Any other literal format passes through, e.g. `"mmm-yy"`. JSON has no date type: `"2026-09-01"` is written as text, so type a date as `"=DATE(2026,9,1)"` with `"fmt": "mmm-yy"` (black, a formula) or use a label such as `"Sep-26"`. A number cell without `fmt` shows a bare integer or decimal.

Notes become comments in the model, so use `note` only for text the analyst asked to have there. `verify` runs the pattern `FINGERPRINTS` of `scripts/fmb/verify.py` (a case-insensitive pattern naming an AI tool, a model vendor or the spreadsheet library) over every string and comment, labels included; one hit makes `verify` report `ok` false. Write labels as an analyst would and keep that list out of the spec.

### Period tables

`"period_tables": [{"anchor": "B4", "from": "1Q26", "title": "...", "lines": {key: {...}}}]`. A table is a block of rows across the model's periods, for a build that runs by quarter and year (volume times price, a mix walk).

Where it sits (`table_layout`):

- `anchor` is the label column and the header row. The period labels (`3Q26E`, `FY 2026E`, in the model's axis spelling, bold, right-aligned) go in the anchor row from the column after the anchor; `title`, when given, goes in the anchor cell (bold).
- `from` is the first period id (`1Q26`; default the first period of the model). The columns run to the end of the model's axis, year columns included, one column per period. A `from` that is not a period of the model is reported before the build (`side:spec`). In the decisions file `from` and the keys of `values` may be written as the page writes periods (`1Q26E`, `FY29E`).
- Line keys are the keys of `lines` in order, one row each from the row below the header. Keys are letters, digits and underscores, not starting with a digit (the pattern the `[key]` token reads). `line_ids` is accepted for `lines`.

A line:

| Key | Effect |
|---|---|
| `label` | the row label in the anchor column (default the key) |
| `fmt` | as for cells; omitted = General (no default format) |
| `bold`, `italic` | on the label and on the values |
| `color` | 8-character ARGB for the values; omitted = the colour rule |
| `fill` | on the value cells only (not the label) |
| `top`, `bottom` | thin borders on the value cells only |
| `values` | `{period id: number or formula}`, the line's own figure for a period (a formula may use the tokens below) |
| `dsl` | a formula starting with `=` that applies to every period `values` does not give |
| `fy` | `"sum"`, `"avg"` or `"last"`: the year column of a year with its quarters in the table |

What each cell takes (`cell_plan`), in this order:

1. the line's own `values` entry for the period;
2. for a year column of a year that has quarters in the table, when the line has `fy`: `=SUM(first:last)` of the quarters, `=IFERROR(AVERAGE(first:last),"")` (an average of quarters that hold nothing yet shows nothing, not an error), or `=` the last quarter's cell;
3. otherwise the line's `dsl`; a year column without `fy` gets the `dsl` formula in the year column itself, and an annual-only year (`FY2029`) is a column like any other;
4. otherwise the cell stays empty. In a line with no `dsl` (a row typed by hand) the empty cell is styled as an input, blue with the line's format, ready for the figure.

A cell whose formula needs a column the table does not have (`[rev@py]` in the first year of the table) stays empty; nothing is written and nothing is reported. Figures are blue, formulas black, formulas with `!` green (the colour rule above). `tests/test_side_builds.py` shows the exact formulas: with the table starting at 1Q26, `samples` = `[samples@pq]*1.025` gives `=D5*1.025` in 3Q26, `fy: "sum"` gives `=SUM(C5:F5)` in FY2026, 1Q27 reads the quarter before it (`=F5*1.025`, not the year column), and `% y/y` = `[rev]/[rev@py]-1` gives `=H7/C7-1` in 1Q27 and nothing in 1Q26. The Clinical Build in `references/inputs-page.md` section 9 is a working table.

## 3. Tokens inside cells

A `value` that starts with `=` and contains `{` goes through the engine's resolver (`SheetBuilder.resolver`), anchored at the first column of the model axis (the first history quarter). The tab has no period columns of its own, so **every token in a `cells` entry needs an explicit period**: `{id@1Q27}`, `{id@FY2025}`, with the canonical ids of `.map.json`'s `columns` (an `E` suffix is tolerated). The result is written as a normal cross-sheet formula and coloured green. Inside a period table the same `{...}` tokens resolve in the period of the cell (see the last three rows of the table below).

| Token in the spec | Written to the cell (Spotify rebuild) |
|---|---|
| `={Revenue Build!prem_rev@FY2025}` | `='Revenue Build'!R23` |
| `={prem_rev@FY2025}` | the same: without a sheet the id is searched in the order Revenue Build, Margin Build, Income Statement, Balance Sheet, Cash Flow Statement, Drivers & Casing, DCF |
| `={Margin Build!prem_gp.pct_of@4Q25}` | `='Margin Build'!Q76` (a variance sub-row: `<line>.<sub>`) |
| `={Revenue Build!ext.consensus.prem_arpu.pct_yoy@1Q27}` | the consensus row of a delta block (`ext.<source lower-case>.<line>.<sub or level>`; `.delta` appended is the delta row) |
| `={Revenue Build!prem_rev@FY2025$}` | `='Revenue Build'!$R$23` (absolute) |
| `=({Margin Build!prem_gp.pct_of@FY2026}-{Margin Build!prem_gp.pct_of@FY2025})*10000` | `=('Margin Build'!W76-'Margin Build'!R76)*10000` |
| `={row:prem_rev}` | `=23`, the row number (for INDEX/OFFSET constructions) |
| `[key]` (period tables only) | the cell of line `key` of the same table in this period's column |
| `[key@pq]`, `[key@py]` (period tables only) | the same line in the period before (the quarter before for a quarter; the year before for a year column, annual-only or not) or the same period a year earlier; the cell stays empty when the table has no such column |
| `{Sheet!line}` (period tables only) | the model line in this period, as on the build sheets: `='Revenue Build'!M27` in 1Q26, the next period's column in the next cell |

The sheet name before `!` must hold the id: an explicit sheet never falls back to another sheet, and a wrong pair stops the build with `KeyError: line 'x' is not on sheet 'S' (token ...)`. Without a sheet, ids that exist on several sheets (`total_rev` on Revenue Build and Income Statement) resolve to the first in the lookup order above; name the sheet. Line ids are the `lines` keys of `.map.json`; an unknown id stops the build with `KeyError: line 'x' not found (from ARPU Bridge, token 'x@FY2025')`. `table_problems` does not look at `{...}` tokens, so this is only found at build time.

A token without `@period` resolves to the first history column (`{prem_rev}` became `='Revenue Build'!D23`), never what a bridge wants, and nothing reports it.

What does not resolve in a `cells` entry. These leave the cell **empty, with no error and nothing for `verify` to catch**, so look at the tab after every build (snapshot, or read the cells of the saved file):

- relative offsets `@py`, `@pq`, `@-1`: they are taken from the anchor column, which has no earlier period;
- `{drv:...}`: the Drivers & Casing axis starts at the first quarter of the last actual fiscal year, which the anchor is not on (unless history starts there);
- `{sumq:}`, `{avgq:}`, `{lastq:}`, `{firstq:}`: the anchor is a quarter, so reference the FY column directly (`@FY2025`);
- a period outside the axis (`@FY2031` when the horizon ends at FY2030).

Everything else in a formula is plain Excel, written as given: `=(C3-C4+C5)*3/C6`, `=$C$29-E36`, `=AVERAGE(5.36,5.45)`. Where there is no Excel to check the model (a cloud session), keep to the functions listed in `references/excel-automation.md`; `verify` stops on any other and names its cell. Newer functions (IFS, MAXIFS, XLOOKUP, IFNA and the others listed there) are written by their plain names; the build adds the prefix the file needs. Cell addresses inside the tab are stable because the tab is static.

## 4. Linking the driver's Base case

On Drivers & Casing a cased driver has a title row, one row per case in the order of `spec["cases"]`, then a bold `Active` row whose `SUMIF` picks the case named in B5. Case rows hold a value for every estimate quarter and every annual-only year (`FY2029E`, `FY2030E`); the FY columns of quarterly years stay blank. The link is given in the decisions file:

```json
"driver_links": {"<driver>": {"<period>": "='ARPU Bridge'!F3/10000", "*": "={side:Clinical Build!growth}"}}
```

- The key is the driver's id. The inner keys are period ids (`1Q27`, `FY2029`) or `"*"`. A value is Excel text with the tab name quoted, or a `{side:...}` token.
- `{side:<tab>!<row key>}` is that period's cell in the tab's period table: `='Clinical Build'!H8` in 1Q27. The tab name is matched whatever its case; an apostrophe in the name is doubled in the written address (`'Mgmt''s Build'!H8`). The row key is a key of `lines`. The token may sit inside a longer formula (`={side:Clinical Build!growth}/1`).
- `"*"` stands for every projected period on the page that has no link of its own.
- The link sits on the Base row of a cased driver and on the Active row of an uncased one, and replaces what was typed there.
- A period the table does not cover (no such column, or a cell that stays empty) loses the link; the cell is then filled like any other blank and the build notes list it under Points to check ("A link to a side build names a period its table does not have ..."). A tab that is not a side build, or a row key its period tables do not have, is an error: `resolve` reports it as the blocking item `side:link` with the names it does have, and the build does not go on until the link is spelt right.
- A formula with `!` is painted green by the colour rule, so the link needs no styling. A link into a tab written as cells (no period table) is plain Excel with one output cell per period, scaled to the driver's unit:

| Driver (`fmt`) | Tab unit | Base-case formulas |
|---|---|---|
| `prem_arpu_g` (`pct_plain`) | bps | `='ARPU Bridge'!F3/10000` for 1Q27, `F4` 2Q27, `F5` 3Q27, `F6` 4Q27, `F8`..`F11` 1Q28..4Q28 |
| `prem_gm` (`pct_plain`) | decimal | `='Margin Bridge'!J36` 3Q26, `J37` 4Q26, `J39`..`J42` 1Q27..4Q27, `J44`..`J47` 1Q28..4Q28, `J49` FY2029, `J50` FY2030 |

Periods without a link keep their typed numbers (in the Spotify spec `prem_arpu_g` Base holds numbers for 3Q26 and 4Q26 and bridge links from 1Q27). The other cases are not linked: a bridge argues the Base case only.

The older route, for a design carried over from an inputs workbook: the formula text typed in the Base row of the Driver Grid reaches the spec as typed when it contains `!`.

After the build: `.map.json` `drivers[id]` is the driver's Active row; the Base row is three rows above it with five cases, two with three (Active row 29, Base row 27 in the three-case example); `drivers_columns` maps period ids to columns. Confirm those cells are green formulas and that the Active row equals them with B5 = Base, then run `verify` (`ok` must be true) and `cases`. On a roll-forward, add rows for the new periods in the table or the hand-off column and extend `driver_links`.

## 5. The Spotify examples

Both specs went under `side_builds_specs` in the decisions file of the rebuilt model; every cell carries `fmt`, `bold`, `italic`, `color`, `fill` (`null` where unset). The layout, the formats and the formulas below are the two tabs' own; the figures quoted are illustrative, and the labels are described, not copied.

### ARPU Bridge (feeds `prem_arpu_g`, a growth driver in bps)

`zoom` 70; widths A 2.0, B 59.875, C 9.375, D 9.0, E 37.0, F 9.0, G 9.0, H 56.25, I 9.0 (plus V 10.875, AD 9.0); merges `B2:C2`, `B23:C25`, `B34:C35`. Read left to right:

| Area | Content |
|---|---|
| B2 | the title, bold |
| B3:C6 | the first pricing walk: three typed inputs in `bps`, each label opening with `(+)` or `(-)` (for example 150, 15 and 10, blue italic), and the number of months the increase runs (2, blue italic, no format) |
| B7:C7 | its net impact `=(C3-C4+C5)*3/C6`, bold, fill `E8E8E8` |
| B8:C11 | the same walk for a second price increase; output C11 `=(C8-C9)*3/C10`, fill `E8E8E8` |
| B12:C13 | the Street's growth before the increases (a typed input, for example 200) and the total C13 `=C12+C11+C7` (bold, fill `E8E8E8`) |
| B14:C15 | a contribution taken out, C14 `=U14` (blue italic), and the total net of it C15 `=C13-C14` (bold, fill `E8E8E8`) |
| E2:F14 | `Our Estimates` (bold italic header): the four quarters of the first year in F3:F6, typed as arithmetic such as `=0.06*10000` (blue italic, `bps`), the year F7 `=C15`, the next year's quarters F8:F11 typed, its year F12 `=C33`, the two annual-only years typed (bold) |
| H14, I13:AB14 | period labels `3Q25` .. `FY2030E` in I13:AB13 (bold), one memo line named in H14 with one value per period in I14:AB14 (bold italic, `bps`) |
| B17:C22 | the Street's estimates by quarter and for the year (italic blue; the year row bold italic), `Our Δ to Street` C22 `=C13-C21`, bold italic, fill `FFFF00` |
| B26:C33 | the next year's block: Street estimates typed as ratios such as `=(5.50/5.00-1)*10000` (blue italic), `Our Estimate` C31 `=C30+C22*4/5`, a typed contribution, and the net figure C33 `=C31-C32` |
| B23, B34 | the analyst's red italic commentary (merged), carried over from their model |

The Base case links to F3:F6 and F8:F11 divided by 10000. In a fresh build the I14:AB14 row should be tokens, one per cell (`={Revenue Build!arpu_addon_contrib@3Q25}` ...; that line is already in bps), and the street cells can link to the consensus rows: `=({Revenue Build!ext.consensus.prem_arpu.pct_yoy@1Q27})*10000` reproduces C17.

### Margin Bridge (feeds `prem_gm`, a margin driver)

`zoom` 49; widths A 1.875, B 61.375, C 13.0, D 19.0, E 29.375, F 25.375, G 16.875, I 17.25, J 16.875; merges `B2:C2`, `B19:C23`, `B24:C24`. Four blocks:

| Area | Content |
|---|---|
| B2:C18 | a contribution bridge: C3 the Street's margin contribution (typed, `bps`), C4 a typed gross profit figure (`amount`), C5 `={Revenue Build!prem_rev@FY2025}` (the only token: a green link to a revenue line of the model), C6 `=C4/C5*10000`, C7 `=C6+C3`, C8 `=C7+C3`, C9:C10 typed growth rates (`0.0%`; better as `{Revenue Build!prem_rev.pct_yoy@FY2026}`), C11:C12 the growth they imply (bold), C13 a historical growth rate (blue), C14 `Our Estimate` `=C13+(I6/10000)` (bold), C15 `=C6*(1+C14)/(1+C9)`, C16 `∆ to street` `=(C15-C6)-(C7-C6)` with fill `FFFF00` on B16 and C16, C17:C18 the same for the next year |
| E2:G7, I2:I6 | a small history table by year (F blue inputs, G `=F4/F3-1` in `0.0%`), the key input I3 (`0%`, fill `FFFFCC`), I6 `=I3*G7*10000` (`bps`, bold) |
| B24:C33 | a second bridge: C25 a typed input, C26 `=(C15-C6)/4`, C27 and C28 typed, C29 `=C25-C26-C27+C28` (bold), C30:C33 `∆ to street` for four years, `=$C$29-E36` etc. (bold), labels bold italic on `FFFF00` |
| B35:G48 | the street table: C the Street's margin (blue, `0.0%`), D its change year on year (blue, `bps`), E `=D36-$C$3`, F `Our Estimates y/y` `=D36+C16` and `=D41+C31+C18`, G `∆ to street` `=F36-D36` with fill `FFFF00`; FY rows bold |
| I35:J50 | the `Our Estimates` hand-off: one margin per quarter from J36 to J47 (blue, `0.0%`, for example 0.350), the year rows J38 `=C36+0.25%` (forced blue), J43, J48 (bold, not linked), the two annual-only years typed in J49 and J50 |

The Base case links to J36, J37, J39:J42, J44:J47, J49, J50 with no scaling. The hand-off column is the pattern to copy: one row per driver period, in period order, so the links read straight down.

## 6. From the analyst's paragraph to a spec

1. Read the open item `side:<n>`: tab name and description. Find the driver it feeds in the description; when it names none and none plainly matches, the tab stands on its own, no driver is linked and a line under `notes` says so. Look the driver up in `W/T_model_inputs.resolved.json` (`drivers`): its `format` sets the scaling of the link, and its estimate quarters and annual-only years are the hand-off cells you need (the periods on the page, or `drivers_columns` in `.map.json` after a first build).
2. Split the paragraph into inputs (numbers the analyst states, with units), calculations (how they combine), the output per period, and comparisons to street or guidance. Never invent a number. When the paragraph gives the method and not the figures ("samples times revenue per sample"), look for them first: the rest of the page (the free box, the pasted picture, the driver's own grid), then the folder (`fmb lines W/T_data.json <words>`, the other files). History the data has is a token to the model or `values` taken from the data, never a guess. What is still missing is an input only the analyst has:
   - A driver is to read the tab, so the model's own numbers would rest on figures nobody gave: ask one specific question in chat ("Clinical Build: what sample counts and revenue per sample for 3Q26 to 4Q28?") and build once it is answered. If no answer comes, build the tab without the link, so the driver's blanks are filled like any other, and say so under `notes`.
   - No driver reads the tab: build the rows as typed inputs with no figure (no `dsl`, and `values` only where the data gives history). The cells stay empty and blue for the analyst, `fmb notes` prints the rows as `side_build_rows_without_figures`, and the build notes list each under Left for you to fill. Write the rows that read them so they show nothing until the figures are typed, because an error cell fails `verify`: `"dsl": "=IF(COUNT([samples],[price])<2,\"\",[samples]*[price]/1000)"` for the product and `"dsl": "=IFERROR([rev]/[rev@py]-1,\"\")"` for a row that divides by it.
   - Never link a driver to a tab whose inputs are empty: every row that reads an empty input is zero or an error, and so is the driver.
3. Lay the tab out left to right: B labels and C values for the bridge; E and F for the per-period hand-off (`Our Estimates`); H onwards for a period row taken from the build. Column A stays 2.0; width B to the longest label (56 to 61); value columns 9 to 13.
4. Inputs blue: numbers are blue by the rule; constants typed as arithmetic get `"color": "FF0000FF"`. Anything that exists on the build is a token, not a retyped number: history anchors (`{Revenue Build!prem_rev@FY2025}`), build rows (`{Revenue Build!arpu_addon_contrib@1Q27}`), consensus rows (`ext.consensus...`).
5. Calculations black: plain Excel, one row per step, labels prefixed `(+)` / `(-)`. The output cell: bold, fill `E8E8E8`, `top` and `bottom` borders, label bold.
6. Comparisons to street: typed street figures italic blue (FY rows bold italic); the delta cell bold with fill `FFFF00` on label and value, labelled `∆ to street`.
7. Hand-off cells: one per driver period, in period order, in the driver's unit or with `/10000` in the link; FY rows of quarterly years are not linked (bold, for reading only).
8. No explanatory text beyond labels and the title; no sources, no notes of your own. The analyst adds commentary later; the red merged paragraphs in the Spotify tabs are theirs.
9. Write `side_builds_specs` and `driver_links` in the decisions file, list the id under `settled`, run `fmb resolve` until nothing is open or blocking, then `fmb spec`, `fmb build`, look at the tab (every cell meant to hold a formula must be non-empty), `fmb verify`, `fmb cases`, snapshot.

Skeleton for a one-column bridge with a hand-off column:

```json
{"name": "Price Bridge", "zoom": 70, "widths": {"A": 2.0, "B": 58.0, "C": 11.0, "E": 30.0, "F": 11.0},
 "merge": ["B2:C2"],
 "cells": [
  {"cell": "B2", "value": "27E Pricing Bridge", "bold": true, "top": true, "bottom": true},
  {"cell": "B3", "value": "(+) Price increase, US, y/y"},
  {"cell": "C3", "value": 300, "fmt": "bps", "italic": true},
  {"cell": "B4", "value": "(-) Mix drag from add-ons"},
  {"cell": "C4", "value": "={Revenue Build!arpu_addon_contrib@FY2027}", "fmt": "bps", "italic": true},
  {"cell": "B5", "value": "Net pricing contribution", "bold": true, "top": true, "bottom": true},
  {"cell": "C5", "value": "=C3-C4", "fmt": "bps", "bold": true, "fill": "E8E8E8", "top": true, "bottom": true},
  {"cell": "B7", "value": "FY 27E Street Estimate", "bold": true, "italic": true},
  {"cell": "C7", "value": "=({Revenue Build!ext.consensus.prem_arpu.pct_yoy@FY2027})*10000", "fmt": "bps", "bold": true, "italic": true},
  {"cell": "B8", "value": "∆ to street", "bold": true, "italic": true, "fill": "FFFF00"},
  {"cell": "C8", "value": "=C5-C7", "fmt": "bps", "bold": true, "fill": "FFFF00"},
  {"cell": "E2", "value": "Our Estimates", "bold": true, "italic": true},
  {"cell": "E3", "value": "Q1 27 ARPU y/y"},
  {"cell": "F3", "value": "=C5*0.9", "fmt": "bps", "italic": true},
  {"cell": "E4", "value": "Q2 27 ARPU y/y"},
  {"cell": "F4", "value": "=C5", "fmt": "bps", "italic": true}
 ]}
```

with `"driver_links": {"prem_arpu_g": {"1Q27": "='Price Bridge'!F3/10000", "2Q27": "='Price Bridge'!F4/10000"}}` beside it in the decisions file. The skeleton goes in `side_builds_specs` as one list entry.

A build that runs by period is a period table instead of hand-placed cells. Skeleton (the full version, with the `fy` rule, a token to the model and the driver link `{"d14": {"*": "={side:Clinical Build!growth}"}}`, is the Clinical Build in `references/inputs-page.md` section 9):

```json
{"name": "Price Build", "period_tables": [{"anchor": "B4", "from": "1Q26", "title": "Price build", "lines": {
  "units": {"label": "Units", "fmt": "amount", "values": {"1Q26": 780}, "dsl": "=[units@pq]*1.025", "fy": "sum"},
  "price": {"label": "Price", "fmt": "number1", "values": {"1Q26": 580, "3Q26": 600}, "dsl": "=[price@pq]", "fy": "avg"},
  "rev":   {"label": "Revenue", "fmt": "amount", "bold": true, "dsl": "=[units]*[price]/1000", "fy": "sum"}}}]}
```

Where a line is a formula of another, give each period either a figure or a formula that does not come back to it (section 8).

## 7. Formatting conventions for bridges

| Element | Style |
|---|---|
| Title | B2 bold, merged `B2:C2`; the reference adds `top` and `bottom` borders |
| Second block title | bold label in B (Margin Bridge B24), merged with C |
| Bridge step | label `(+) ...` / `(-) ...`; value italic blue with `fmt` `bps` (counts such as months unformatted) |
| Subtotal / output | bold black formula, fill `E8E8E8`, `top` + `bottom`; label bold |
| Delta to street | label `∆ to street` (`∆` U+2206, as the builds' delta rows) bold italic, value bold, fill `FFFF00` on both cells, `fmt` `bps` |
| Street inputs | italic blue; FY rows bold italic; quoted prices as `=(5.50/5.00-1)*10000` with forced blue |
| Hand-off cells | blue (italic for quarters, bold for FY rows), `bps` or `pct_plain` to match the driver, one period per row |
| Percentages | `pct_plain` (`0.0%`); `0%` for whole-percent key inputs |
| Key single input | fill `FFFFCC` (light yellow), as on the Driver Grid |
| Period row | bold black labels in the axis spelling (`3Q25`, `FY 2025`, `3Q26E`, `FY2029E`), values beneath |
| Table column headers | bold; grey band `E8E8E8` on a delta column header (Margin Bridge G35) |
| Commentary | none from you; the analyst's own text is italic red `FFFF0000`, merged across B:C |
| Zoom and widths | 70 (49 when the tab is wider than a screen); A 2.0, B 56 to 61, values 9 to 13, a second label column 30 to 56 |

Every number cell gets a `fmt`; a bps value without one shows as a bare integer, and a link to a `pct_plain` driver reads as 0.0% on Drivers & Casing whatever the bridge shows.

## 8. Checks

- `name_problems` and `table_problems` (in `side_builds.py`) run when the spec is built, on every tab. They find: a tab name Excel does not take, one of the model's own, or one used twice; a table without an `anchor` or without `lines`; a `from` that is not a period of the model; a line key that is not letters, digits and `_`; an `fy` that is not `sum`, `avg` or `last`; a `dsl` that does not start with `=`; a formula left holding `[...]` that is not a line of the table; a formula that names a line the table does not have; lines that are formulas of each other in some periods, or a line that is a formula of itself. The messages read `<tab>, period table at <anchor>: it needs an "anchor" cell and "lines"`; `<tab>, period table at <anchor>: no line 'b' in the table (asked for by =[b]*2)`; `<tab>, period table at <anchor>: "price" and "rev" are formulas of each other in FY2029, FY2030; one of them needs a figure, or a formula that does not come back to it, in those periods`; and `<tab>, period table at <anchor>: "a" is a formula of itself in 1Q26, ...`. A formula that reads the column before itself (`[a@pq]`) is not a loop.
- When any is found, `build_spec` raises `ValueError("side_builds_specs: ...")` with the messages joined by ` | `. `resolve` turns it into the blocking open item `side:spec`, whose text is the message. It stays open until the tab builds; listing it under `settled` does nothing. Fix the spec in the decisions file and run `resolve` again. `fmb spec` stops with the blocking list. A link that finds no tab or row raises `ValueError("driver_links: ...")` the same way and becomes `side:link`.
- After the build, `verify` asks Excel for circular references and, when it finds any, reports a sentence under `"circular"` that lists the cells Excel names (side-build tabs first, then Drivers & Casing, then the rest) and `ok` is false. This catches a loop written in `cells` formulas, which `table_problems` does not see.
- Unknown ids in `{...}` tokens are not caught before `build` (section 3). A formula that came out empty is caught only by looking at the tab.
