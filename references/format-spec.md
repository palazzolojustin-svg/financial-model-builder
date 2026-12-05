# Format specification: the reference model, tab by tab

The scripts reproduce the analyst's Spotify model. This file says what a built workbook must look like, where each rule lives in the code (`fmb/styles.py`, `fmb/engine.py`, `fmb/sheets/*.py`, `fmb/build_model.py`) and how it compares with the template file cell by cell. Use it to read a `snapshot` PNG, to decide whether a difference is a defect, and to explain a formatting choice to the analyst. Never restyle cells by hand after a build: every style comes from `styles.style_cell` (the Variance and Tactical R/R styles from their own sheet modules), and a hand edit breaks the colour audit in `verify`. `fmb <command>` stands for `python "<SKILL>/scripts/fmb_cli.py" <command>`, where `<SKILL>` is the skill folder (`fmb doctor` prints it as `skill`).

Contents
1. Workbook-wide rules (tab order, properties, fonts, colour constants)
2. Period sheets: columns, header block rows 2-10, freeze panes and zoom
3. Row types: section, band, subtitle, line, variance sub-rows, delta rows
4. The colour rule and how `flush()` assigns colours and fills
5. Number formats by line kind
6. Statements (FY columns, totals, check rows)
7. Drivers & Casing block layout
8. Tearsheet cell map
8a. Variance tab layout
9. DCF rows
10. Cover, dividers, side builds
11. Where the engine deliberately differs from the template
12. Visual checklist (16 points)

## 1. Workbook-wide rules

Tab order (`build_model.build`): `<cover_tab>` (default `Cover`), `|`, `Revenue Build`, `Margin Build`, `Drivers & Casing`, `Variance`, `||`, every side build in `side_builds` order, `Tearsheet`, `DCF`, `|||`, `Income Statement`, `Cash Flow Statement`, `Balance Sheet`. Both example workbooks show this order. `Variance` exists only when the spec's `variance.rows` is not empty, at least one cased driver is not a single-value driver, and the model has an estimate column; otherwise the tab is absent and every other tab keeps its place. The cover is the active sheet on open. The `|` tabs are empty dividers that group the tab strip into builds, valuation and statements. The template has fourteen tabs: this list without `Variance` and with two side builds, the analyst's pitch cover in first place.

Properties (`_stamp`): `creator` and `lastModifiedBy` are `company.author` (fallback `Analyst`); title, description, subject, keywords and category are cleared; every sheet has `fitToPage` off. Cell notes use the same author. `verify` scans cell values, notes, the document properties and the package parts `docProps/*`, `xl/workbook.xml` and `[Content_Types].xml` for the pattern `FINGERPRINTS` in `scripts/fmb/verify.py` (an AI tool, a model vendor or the spreadsheet library), so nothing else may be written into the file.

Fonts: Arial 11 everywhere (`FONT_NAME`, `FONT_SIZE`) except the Variance tab, which is Garamond 14 throughout (section 8a); the title in B2 is Arial 14 bold. Gridlines are off on every sheet. The template uses theme colours for its black text and `E8E8E8` bands; the engine writes the same colours as explicit RGB.

| Constant | RGB | Used for |
|---|---|---|
| `BLUE` | 0000FF | typed inputs |
| `BLACK` | 000000 | calculations, labels |
| `GREEN` | 008000 | links to another sheet |
| `WHITE` | FFFFFF | section text, hidden helper date C8 |
| `NAVY` | 003765 | section header rows |
| `YELLOW` | FFFF00 | delta-to-consensus/guidance/buyside rows (`build_rows = "full"` only) |
| `LIGHT_YELLOW` | FFFFCC | key input cells (multiples, position, multiple step, single-value drivers, plug lines, the DCF exit-multiple cells, the current multiple at E49) |
| `GREY_BAND` | E8E8E8 | estimate-period header cells, sub-section bands, DCF estimate FY labels (template theme `lt2`) |
| `GREY_FY` | F2F2F2 | statement FY columns, Drivers FY header cells (template white at -5% tint) |
| `GREY_PT` | D9D9D9 | Tearsheet `Px Tgt` rows (C to E of each case block) and the blended price-target row (M to Q) |
| `GREEN_TS` | 19B350 | Tearsheet block headers, cover tab colour |

The Variance tab and the Tactical R/R tables carry a few colours of their own, listed in sections 8 and 8a.

## 2. Period sheets: columns, header block, freeze panes and zoom

Column axis (`periods.PeriodAxis`): data starts in D. For every fiscal year with quarterly columns the four quarters come first and the FY column follows (`1Q23 2Q23 3Q23 4Q23 FY 2023`); years beyond the quarterly horizon get one column each. Labels: quarters `3Q26E` (suffix `E` on estimates), FY with quarters `FY 2026E` (with a space), annual-only years `FY2029E` (no space). The Drivers & Casing axis is the same axis cut at the first quarter of the last actual fiscal year (`drivers_start_pid`) and renumbered from D; the DCF axis holds the FY columns only, from D.

Widths (`setup_period_sheet`): A 2.0 (marker column), B label column, C 2.0 spacer, D to the last period column 13.75, the three columns after it 10.0. B is 54.0 on the builds, 54.375 on the statements and the DCF, 58.0 on Drivers & Casing, which also sets A 1.25 and C 12.25. Default row height 14.25; rows 2 and 3 are 18.0.

| Tab | Zoom | Freeze | Notes |
|---|---|---|---|
| Revenue Build, Margin Build | 70 (`sheets.<name>.zoom` overrides) | D11 | `x` markers in A |
| Drivers & Casing | 70 | D11 | template shows 55 |
| Variance | 80 | C1 | own layout, section 8a |
| Income Statement, Cash Flow Statement, Balance Sheet | none (100) | D11 | `fy_fill` grey FY columns |
| DCF | 80 | D11 | annual columns only |
| Tearsheet | 71 | none | fixed cell map, section 8 |
| Cover | 130 | none | column A hidden |
| Side builds | spec `zoom` | none | free-form |

The template's freeze panes sit wherever the analyst last scrolled (U15, Y21, D85, D36, L34, Z17); the engine freezes D11 on every period sheet so the label column and the header block stay in view.

Header block (`SheetBuilder.header_block`), identical on the builds and the statements:

| Row | Column B | Period columns |
|---|---|---|
| 2 | `title_line()`: `Spotify Technology S.A. (NYSE: SPOT)`, bold 14 | |
| 3 | `units_line()`: `€ in mm except per share data`, italic | |
| 5 | active case: on Drivers the typed case (`active_case`, `Base`) with a list validation of `cases`; elsewhere `='Drivers & Casing'!B5`; bold, centred, thin top and bottom border | |
| 7 | `Fiscal Year`, bold | period labels, bold, centred; thin top border on every cell from B to the last column |
| 8 | `Period Ending` | period-end dates, `mm-dd-yy`, centred; C8 holds the date 91 days before the first period (364 when the first period is a fiscal year) in white font, as the template does |
| 9 | `Weeks in Period` | quarters typed 13 or 14 (format `general`), FY with quarters `=SUM(D9:G9)`, annual-only years typed 52 (format `int`); centred |
| 10 | `Earnings Report` (not on Drivers) | report dates of actual periods that have one, centred |

Fills on rows 7-9: estimate periods get `GREY_BAND` on the builds and statements; on Drivers the FY columns get `GREY_FY` instead. Row 10 is never filled (the template fills its estimate cells too). Row heights: 5 and 7-10 are 15.0, row 11 is a 4.5 spacer and content starts at row 12; on Drivers rows 6 and 10 are the 4.5 spacers and content starts at row 11. The DCF writes its own short header (section 9).

## 3. Row types

`section(title, marker)`: `NAVY` fill from B to the last column, white bold label in B, `x` in A when `marker` is true, height 15.0, then one blank row. Revenue Build sections and bands carry the marker; Margin Build, the statements, Drivers and the DCF do not (`marker: false` in their blocks).
`band(title)`: `GREY_BAND` fill from B to the last column, bold black label (`Premium:`, `Ads:`), `x` marker, no blank row after.
`subtitle(title)`: bold black label without fill (`Totals:`, `Research & Development:`, `memo`, `Per Share data`, `Current Assets`); `Totals:` on Revenue Build also carries the marker.
`label_only(text)`: a text row with optional bold, italic and fill (`Non-Current Assets`).
`line(def)`: one registered row. The label in B takes `bold`/`italic`/`fill` from the def; `top` or `bottom` draws a thin border on every cell from B to the last column (totals, `Active` rows, delta rows). Sub-row labels are indented one step on the builds and two on the statements; ordinary statement lines one step, bold or bordered totals none. Blocks render through `SheetBuilder.blocks`: `{"section"}`, `{"band"}`, `{"subtitle"}`, `{"blank": n}`, `{"label"}`, `{"line": {...}, "with_subs", "gap"}` (a blank row follows each line unless `gap` is false) and `{"deltas": [...]}`.

Variance sub-rows (`SUB_DEFS`) sit directly under their parent with ids `<parent>.<key>`:

| Key | Label | Format | Italic | Written where |
|---|---|---|---|---|
| `pct_yoy` | `% yoy` | `pct` | yes | prior-year column exists |
| `pct_2y` | `% 2y stack` | `pct` | yes | two prior years exist |
| `usd_yoy` | `$ yoy` | parent's format | no | prior year |
| `pct_qoq` | `% qoq` | `pct` | yes | prior quarter; quarters only |
| `usd_qoq` | `$ qoq` | parent's format | no | prior quarter; quarters only |
| `pct_total` | `% total` | `pct` | yes | always |
| `bps_yoy`, `bps_2y`, `bps_qoq` | `bps yoy`, `bps 2y stack`, `bps qoq` | `bps` | yes | as the pct rows |
| `net_adds_yoy`, `net_adds_qoq` | `yoy net adds`, `qoq net adds` | `kpi` | no | as the yoy/qoq rows |
| `pct_of` | `% of Revenue` | `pct` | yes | always |

`DEFAULT_SUBS` by kind: `amount` and `price` get `pct_yoy, pct_2y, usd_yoy, pct_qoq, usd_qoq`; `count` gets `net_adds_yoy, pct_yoy, net_adds_qoq, pct_qoq`; `pct` gets `bps_yoy, bps_2y, bps_qoq`. A custom sub-row is a dict with `key, label, dsl, fmt, italic` (the spec builder uses it for `GM %`, `% margin`, `Incremental Operating Margin (y/y)` and the italic `Check` row under `op_inc`). The label text is what the analyst reads in a snapshot; keep the template's wording.

Which of these rows a build sheet carries depends on `setup.build_rows` (`spec.build_rows`). By default (`"drivers"`) `prune_variance_rows` in `spec_builder.py` drops the period-on-period rows (`pct_yoy`, `pct_2y`, `usd_yoy`, `pct_qoq`, `usd_qoq`, `bps_*`, `net_adds_*`) from Revenue Build and Margin Build unless a driver lands on the row, a driver's history reads it, or a formula or Variance extra row refers to it; `% total`, `% of Revenue`, `GM %`, `% margin`, the incremental rows and `Check` stay, and the statements are not pruned. With `"full"` every default sub-row stays and the delta blocks below are written.

Delta block (`delta_block`; written only with `build_rows = "full"`): for each item, an external row with id `ext.<source>.<line>.<sub|level>` and label `Consensus Premium Revenue % YoY ` (bold, typed blue values in `pct_cons` (`fmt` of the item, default `amount`, for `level` items), FY columns blank), then the delta row `∆ to Consensus (bps)` (or `(%)` for `level` items): bold italic, `YELLOW` fill on B and on every period cell, thin bottom border from B to the last column, format `bps_delta` or `pct_cons`, written only in periods where the external value exists, then a blank row. The template styles its delta rows the same way.

## 4. The colour rule and `flush()`

`styles.color_for(value)`: a formula containing `!` is `GREEN`, any other formula is `BLACK`, an int or float is `BLUE`; text is `BLACK`. Labels in column B are always black. `flush()` applies it to every period cell of every pending line in this order:

1. `_value_for` decides the content (typed history from `data`, a resolved `dsl`, an FY aggregate, or nothing). An empty cell still receives the line's font, number format and row fill, so later typing inherits the style.
2. `colors` on the line def (a colour per period) or `color` (one colour for the row) wins outright; the Drivers `Active` rows use `colors` to keep the case pick black when the Variance tab exists. Otherwise `color_for` runs; a black result turns blue only when the value came from a typed expression in the data or the driver grid (`_typed_input`, e.g. history typed as `=1810` on the Cash Flow Statement `Beginning Cash` row, or a Base-case input `=9.3%-0.63%`). `input_color` only recolours values that are already blue; `SUM`/`AVERAGE` aggregates and carry-forward formulas on driver rows therefore stay black, as the template has them.
3. Fill: the line's `fill` (whole row) or, for `input_fill` lines, `LIGHT_YELLOW` on numeric estimate-period cells only (plug lines such as `other_opex`, `other_op`, `other_inv`, `other_fin`, `fx`).
4. Borders: `top` on every written cell, in addition to the full-width border drawn for the row.
5. On statements (`fy_fill`), every FY column except an annual-only estimate year is painted `GREY_FY` from row 7 to the last written row wherever no fill exists; navy, yellow and band fills win.

`verify` reports `colour_violations` for cross-sheet links coloured blue and local formulas coloured green on every sheet except the Tearsheet and the dividers, from column D on; it does not judge blue local formulas, which are the typed expressions of section 4. The Variance tab does not follow the rule for its figures (section 8a).

## 5. Number formats by line kind

`KIND_FMT` maps a line's `kind` to a `NUMBER_FORMATS` key; `fmt` on the line overrides it, and a literal format string is passed through unchanged.

| Key | Format string | Where |
|---|---|---|
| `amount` (kind `amount`) | `#,##0;\(#,##0\)` | builds |
| `pct` (kind `pct`) | `0.0%;\(0.0%\);\-\%` | build percentages and sub-rows |
| `pct_plain` | `0.0%` | driver inputs, Tearsheet upside and IRR |
| `bps` (kind `bps`) | `0"bps";\(0"bps"\)` | bps sub-rows and bps drivers |
| `bps_delta` | `#,##0" bps";\(#,##0\)" bps";\-` | delta rows |
| `pct_cons` | `0.0%;\(0.0%\);\-` | external consensus rows, `(%)` delta rows |
| `kpi` (kind `count`) | `0.0;\(0.0\)` | subscribers, MAU, net adds |
| `price` (kind `price`) | `\€0.00;\(\€0.00\)` | per-unit amounts; symbol from the reporting currency (`price_format`), multi-letter symbols quoted (`"CHF "0.00`) |
| `amount_s` | `#,##0_);(#,##0)` | statement amounts |
| `pct_s` | `0.0%_);\(0.0%\)` | statement margins, tax rate |
| `shares` (kind `shares`) | `#,##0.00_);(#,##0.00)` | share counts |
| `eps` (kind `eps`) | `0.00_);\(0.00\)` | per-share data |
| `number1`, `number2`, `number4` | `0.0`, `0.00`, `0.0000` | Tearsheet bridge, DCF beta and discount rows, FX |
| `amount_d`, `pct_d` | `#,##0;\(#,##0\);"-"`, `0.0%;\(0.0%\);"-"` | DCF (dash for zero) |
| `mult` (kind `mult`) | `0.0\x` | multiples |
| `px` | `"$"#,##0.00` | Tearsheet prices; symbol from the trading currency (`px_format`) |
| `px_acct` | `_([$$-409]* #,##0.00_);_([$$-409]* \(#,##0.00\);_([$$-409]* "-"??_);_(@_)` | Tearsheet live price cell D39 |
| `weight`, `date`, `int`, `general` | `0%`, `mm-dd-yy`, `0`, `General` | weights, dates, weeks |

Sub-rows take the `SUB_DEFS` format, else the parent's `fmt`, else `amount`; this is why `$ yoy` under an ARPU line shows the currency symbol. The template agrees with every string above at the representative cells (Revenue Build D15/E19/D37, Income Statement D14/D17, DCF D11/D30, Tearsheet E5/E6/E7/N5). The Tactical R/R tables and the Variance tab use literal strings of their own (sections 8 and 8a).

## 6. Statements

Income Statement, Cash Flow Statement and Balance Sheet use the common header, one navy section row at row 12 without marker, `amount_s` lines, bold totals with a thin top border across (`total_rev`, `gp`, `total_opex_is`, `ni`, `cfo`, `cfi`, `fcf`, `cff`, `net_change`, `end_cash`, `total_ca`, `total_nca`, `total_assets`, `total_cl`, `total_ncl`, `total_liab`, `total_equity`, `total_le`), italic `pct_s` sub-rows (`% YoY Growth`, `% Gross Margin`, `% of Revenue`, `% Margin`, `% Net Margin`), bold subtitles `memo`, `Non-GAAP Reconciliation`, `Per Share data`, `Current Assets`, `Shareholders Equity`, and grey FY columns. Check rows are lines labelled `check` (`bs_check`: `={total_assets}-{total_le}`; `cash_check`: `={end_cash}-{Balance Sheet!cash}`, green); `verify` reads every row whose B label is `check` or `Check` and fails the build when any value exceeds 0.5. In the template, typed history on the statements is black and links are black; the rebuild colours them blue and green (section 11).

## 7. Drivers & Casing block layout

Header: B5 is the case toggle, the one cell that selects the case for the whole model (every other tab shows `='Drivers & Casing'!B5`). It holds `Base` (`active_case`), bold, centred, thin top and bottom borders, with a list data validation of the case names in `cases` order (five-case example `"Disaster,Bear,Base,Bull,Blowout"`, three-case `"Bear,Base,Bull"`); blanks are refused and the alert titled `Case` reads `Pick one of: ...`, so Excel rejects any other text.

`sheets/drivers.py` writes the sections `Revenue Drivers`, `Cost Drivers`, `Income Statement Drivers`, `Balance Sheet Drivers`, `Cash Flow Drivers` (`SECTION_ORDER`; a section without drivers is skipped), each a navy row without marker, then one block per driver and a blank row after each block. In the examples the income statement, balance sheet and cash flow drivers (interest, tax rate, D&A, SBC, share counts, working-capital ratios, capex, debt, repurchases) are uncased.

| Row | Cased driver | Uncased driver |
|---|---|---|
| title | bold label (`subtitle`); `label_note` becomes a note on B | same |
| case rows | one per case in `cases` order, ids `drv:<id>:<Case>`, label = case name; blue inputs in estimate quarters and annual-only years (a typed formula stays blue through `input_color`; a side-build link such as `='ARPU Bridge'!F3/10000` is green); FY columns blank | none |
| `Active` | id `drv:<id>`, bold, thin top border across; estimate columns pick the case (below); actual quarters a green link to the target line's realised value on the build (`target.line`, `target.sub`); FY blank | id `drv:<id>`, bold, top border; estimate quarters typed blue; actual quarters green links to the target, or typed history when the driver has no target; FY columns aggregate the quarters by `fy` (`=SUM(D114:G114)`, `=AVERAGE(...)`, `=G120` for `last`); annual-only years typed, or `annual_dsl`, or `=<prior FY column><row>` |

The case pick in the estimate columns of a cased driver depends on the Variance tab. Without it: `=SUMIF($B$14:$B$18,$B$5,F14:F18)`. With it, in black: `=IF(Variance!$C$233=1,Variance!O4,SUMIF($B$14:$B$18,IF(Variance!$C$233=0,$B$5,"Base"),I14:I18))`, where `Variance!$C$233` is the scenario cell (resting at 0), `1` the driver's number there and `Variance!O4` its own line; a driver without a block there (single-value) uses only the `SUMIF` part.

`single` drivers (a constant such as a price point) write only the first column and fill the case rows and the Active row `LIGHT_YELLOW` (template row 67). Number format is the driver's `fmt` (`pct_plain`, `bps`, `amount_s`, `pct_s`, `shares`, `price`). `ctx.drv_rows` maps driver id to its Active row, which `{drv:id}` tokens on the builds reference; the `.map.json` written beside the model lists it under `drivers`. On the uncased Active row typed quarterly inputs are blue while the FY aggregates (`=SUM`, `=AVERAGE`, `=G99`) and annual carry-forwards are black, matching the template.

## 8. Tearsheet cell map

`sheets/tearsheet.py` fixes the layout; the `.map.json` entry `tearsheet` holds `metric_cells`, `px_cells`, `price`, `multiples`, `position`, `multiple_step`, `tactical` (per block `top`, `first`, `mid`, `last`, `cols`), `bridge`, `metric_sheet`. Zoom 71, no freeze. Row 4 is 17.25 high (every case header row too), except that the Tactical column headers raise row 4 to 19.

Widths: A 9.0, B 2.25, C 22.25, D 9.25, E 12.0, F 9.0, G 4.75, H 22.25, I 3.75, J 10.375, K 9.0, L 4.75, M to P 9.0, Q 10.375, R 9.0, S 2.25; the Tactical tables T to Y and AA to AF 11.5; the gap columns Z and AG 4.0.

Case blocks: block 0 uses columns C to F, block 1 H to K (at most two blocks, one per target in `blocks`). Row 3 is `<label> Target` (for example `YE2027 Target`) in white bold on `GREEN_TS`, merged across the four columns and centred. From row 4, seven rows per case in `CASE_BLOCK_ORDER` (`Base, Bull, Bear, Blowout, Disaster`, only the cases the model has); case `i` (from 0) starts at row `4 + 7i`. Five cases fill rows 4-38 (Disaster header at 32), three cases rows 4-24 (Bear header at 18). Rows of the block, with the Base block of the five-case example in block 0:

| Row | C (merged C:D) | E |
|---|---|---|
| 4 | `Base - YE2027`, bold, centred, merged C:F | |
| 5 | `Adj. EBITDA (FY28E)` (`<metric_label> (<FYxxE>)`), bold | the case's metric: typed blue bold (the values `cases` writes into the cell after the build, or the spec's `case_metric_values` at build time) or a green link to the metric line on the metric sheet; `#,##0.0`, `0.00` for P/E |
| 6 | `(x) NTM Multiple`, indented | `=$E$54`, a link to this case's cell of the multiples grid (column E for block 0, F for block 1), black, `mult` |
| 7 | `Px Tgt`, bold, `GREY_PT` on C to E, thin top border | EV bridge: `=(E5*E6+$E$43-$E$44)/DCF!$D$66*$E$42`; P/E: `=E5*E6*$E$42`; P/FCF: `=E5*E6/DCF!$D$66*$E$42`; bold, `px` |
| 8 | `% upside/(downside)`, italic | `=E7/$D$39-1`, italic, `pct_plain` |
| 9 | `% IRR`, italic | `=IFERROR((E7/$D$39)^(1/YEARFRAC(DCF!D40,DATE(2027,12,31)))-1,"NM")`, italic; written only when the block has a `target_date` |
| 10 | blank | |

Blended tables start at `M3` for block 0 and `M15` for block 1 (`top = 3 + 12j`). With `n` cases and top row `t`: the green header `Blended Px Tgt/Cases - <label>` merged M:R on row `t`; row `t+1` bold headers N `Wt`, O `Mult`, P the last word of `metric_label` (`EBITDA`, `EPS`), Q `Px`, R `%`; rows `t+2` to `t+1+n` one per case in `CASE_RANK` order (`Blowout, Bull, Base, Bear, Disaster`): case name in M, weight in N (block 0 typed blue `0%`, block 1 `=N<row-12>` black), O `=E6`, P `=E5`, Q `=E7`, R `=Q5/$D$39-1`; row `t+2+n` `Blended Px Tgt - <blended_label>` bold on `GREY_PT` across M to Q with `=SUMPRODUCT(N5:N9,Q5:Q9)` in Q; row `t+3+n` `% upside/(downside)` italic; row `t+4+n` `% IRR` italic; row `t+5+n` `R/R`, bold, `mult`, in Q: the average of the better `ceil(n/2)` cases over the worst one for a long, the mirror image for a short, chosen by the Position cell: `=IF($E$58="Short",AVERAGE(R7:R9)/R5*-1,AVERAGE(R5:R7)/R9*-1)`. With two blocks, `Blended R/R` (bold italic, boxed M to R) `=AVERAGE(Q13,Q25)` sits two rows under the second `R/R`.

| | Block 0 (top 3) | Block 1 (top 15) | `Blended R/R` |
|---|---|---|---|
| Five cases | cases 5-9, blended 10, upside 11, IRR 12, R/R 13 | cases 17-21, blended 22, upside 23, IRR 24, R/R 25 | M27, Q27 |
| Three cases | cases 5-7, blended 8, upside 9, IRR 10, R/R 11 | cases 17-19, blended 20, upside 21, IRR 22, R/R 23 | M25, Q25 |

Price and bridge, fixed rows 39 to 49 whatever the number of cases: C39 `Current Px` bold; D39 the price, blue in `px_acct`: `=IFERROR(BDP("<ticker_code>","PX_LAST"),F39)` for `bloomberg`, `CIQ(...,"IQ_LASTSALEPRICE")` for `capiq`, `FDS(...,"P_PRICE")` for `factset`, or the typed value for `hardcode`; F39 the typed fallback price (blue, `px`); H39 the price date (blue, `date`, left-aligned; G is a narrow gutter where a date would not fit). C41 `Equity Value (<reporting ccy>)` (`Equity Value` when the currencies match) with E41 `=D39/E42*DCF!<shares>` bold green `number1`; C42 `<reporting ccy>/<trading ccy>` with E42 `=DCF!<fx>` green `number4` (typed 1, blue, when the currencies match); C43 `(-) Cash & Investments` E43 `=DCF!<cash>` green; C44 `(+) Debt & Lease Liabilities` E44 `=-DCF!<debt>` green; C45 `Enterprise Value` E45 `=E41+E44-E43` bold black; C47 `<FYxxE> <metric_label> (Active Case)` (the year is the tearsheet's `current_multiple_period`) E47 green link to the metric line; C49 `<FYxxE> <metric_label> Multiple` E49 bold black on `LIGHT_YELLOW` with a full thin box: `=E45/E47` for EV multiples, `=D39/E42/E47` for P/E, `=E41/E47` for P/FCF. The DCF cell addresses come from `ctx.dcf_cells` (shares at `D66` in the five-case example, `D65` in the three-case one).

Multiples grid: C51 `NTM Multiples (x)` bold, the block labels bold and centred in E51 and F51. One row per case from row 52 in `CASE_RANK` order, the case name in C, the typed multiple blue in `mult` on `LIGHT_YELLOW` with a full thin box, `multiple_notes` as notes. Five cases: rows 52-56 (Base at 54); three cases: rows 52-54 (Base at 53). After one blank row come the two Tactical inputs, blue on `LIGHT_YELLOW` with a full thin box: `Position` in C and E (five cases row 58, three cases row 56; `E(53+n)` for `n` cases) holding `Long` or `Short`, centred, list validation `Long,Short` (alert title `Position`); and `Multiple Step (x)` one row lower (E59, E57), format `0.0#"x"`, default 0.1. The `.map.json` keys `position` and `multiple_step` each give one of these cells.

Tactical R/R tables (`_tactical`, one per block, at most two): block 0 in columns T to Y, block 1 in AA to AF, both from row 3, each reading its own blended table (rows 5-9 and 17-21 with five cases, 5-7 and 17-19 with three). A table holds no typed input: every cell is a black formula in Arial 11, right-aligned. The table steps the multiple up and down from the selected case's own multiple and prices every step off the selected case's metric. Block 0, with `sel` = `'Drivers & Casing'!$B$5`:

| Part | Cells | Content and style |
|---|---|---|
| Title | T3 merged T3:Y3 | `="Tactical R/R - YE2027 - "&sel&" Case"`, white bold on navy `001F5F`, centred |
| Headers | T4 to Y4 | `Price`, `% Up`, `% Down`, `R/R`, `% Move`, the multiple's short name (`EV/EBITDA`, `P/E`); bold, centred, single accounting underline |
| Rows | T5 to Y34 (`mid` 19) | 14 rows above the middle row and 15 below; row 19 is bold with a thin box (left on T, right on Y, top and bottom across) |
| Multiple, Y | `Y19 =INDEX($O$5:$O$9,MATCH(sel,$M$5:$M$9,0))`; Y18 up to Y5 `=Y<r+1>+$E$59`; Y20 down to Y34 `=Y<r-1>-$E$59` | `0.0"x"_)` |
| Price, T | `=(INDEX($P$5:$P$9,MATCH(sel,$M$5:$M$9,0))*Y5+$E$43-$E$44)/DCF!$D$66*$E$42` (P/E: `=INDEX(...)*Y5*$E$42`) | `"$"#,##0.00_)` |
| `% Up`, U | `=SUMPRODUCT($N$5:$N$9,($Q$5:$Q$9/T5-1)*(($Q$5:$Q$9/T5-1)>0))`, the weighted gain of the cases priced above this row | `0.0%_)` |
| `% Down`, V | the same with `<0` | `0.0%_);(0.0%)` |
| `R/R`, W | `=IFERROR(IF($E$58="Short",-V5/U5,-U5/V5),"NM")` | `0.0"x"_)`; colour scale on W5:W34, `F8696B` at the minimum, white at the median, `63BE7B` at the maximum |
| `% Move`, X | `=T5/$D$39-1` | `0.0%_);(0.0%);"-%"_)` |

The second table is the same with `$M$17:$M$21` ranges, in AA to AF; both tables read the same Position and Multiple Step cells (`$E$58` and `$E$59`; `$E$56` and `$E$57` in the three-case example).

## 8a. Variance tab layout

`sheets/variance.py`; the layout is computed before any sheet is written (`VarianceLayout`) because the Drivers & Casing `Active` rows point at cells here. Gridlines off, zoom 80, freeze panes `C1` (columns A and B stay in view), no period header block. Garamond 14 on every cell; row height 21.0, spacer rows 5.0. Widths: A 1.5, B 44, C to the last display column 10.5, the closing column after it 1.2 (AL in both examples). Figures are black whatever their kind (typed Street numbers, links to other sheets); only the case toggles are blue. Navy here is `26378C`, the grey `F2F2F2`, the delta fill `FDFFC9`.

Columns: C onward hold the last four reported quarters and the last reported fiscal year (`3Q25 4Q25 1Q26 2Q26 FY25A`, C to G in the three-case example). Every estimate period, fiscal-year totals included, then takes a pair, Street then Mine (H and I for `3Q26E`, J and K for `4Q26E`, L and M for `FY26E`, on to AJ and AK in both examples).

One block per cased driver that is not a single-value driver, stacked from row 2 (`top = 2 + (k-1) * block height`; block height 41 in the three-case example, which has four drivers and six groups, so tops 2, 43, 84, 125). Rows from the top of a block:

| Offset | Row | Content |
|---|---|---|
| 0 | header 1 | navy from C to the last column; period labels white bold underlined, centred (`3Q25`, `FY25A`; `3Q26E`, `FY26E` in the Street cell, centred across the pair) |
| 1 | header 2 | `Street` white bold on navy; `Mine` black bold on white with thin top, left and right borders; thin bottom border on B |
| 2 | driver line | B the driver's label, bold; actual columns `=IF('<build>'!<cell>="","",'<build>'!<cell>)` (the row the driver lands on); Mine of a quarter or annual-only year `=SUMIF('Drivers & Casing'!$B$14:$B$16,IF(COUNTIF('Drivers & Casing'!$B$14:$B$16,I5)=0,"Base",I5),'Drivers & Casing'!<col>$14:<col>$16)`, the driver's value in the case the toggle names; Mine of a year with quarters `=$<col>$<row>` (scenario table); Street empty |
| 3 | `Case` | B `Case`, italic, indented; a toggle in every Mine cell, blue, format `0;-0;;@`, list validation of the case names best to worst (`Bull,Base,Bear`), alert title `Case`. A year with quarters and an annual-only year hold the typed `Base`; a quarter holds `=<year toggle>`, shown black while it is a formula (conditional format `ISFORMULA`) and blue once typed over |
| 4, 5 | spacers | 5.0 high; Mine cells at offsets 2 to 4 have thin left and right borders, and a thin bottom at offset 4 |
| 6 on | groups | one group per line of `variance.rows` (below) |

A group is: the value row, a margin row when the group has a `margin`, a `% yoy` row unless the line is a percentage, the `Δ vs Street` row, then two 5.0 spacers. Default groups, each only when the model has the line: `Revenue`, `Gross Profit` (margin `Gross Margin`), `EBITDA` (`EBITDA Margin`), `EBIT` (`EBIT Margin`), `EPS`, then extra rows `x1`, `x2` from the page. Value row: B bold; actual columns `='Income Statement'!<cell>`; Street the typed consensus figure; Mine `=$D$172`, a cell of the scenario table; all bold. Margin row: B italic, indented; `=IFERROR(<value>/<revenue>,"")`, italic, `0.0%;(0.0%)`; Street only where it has both lines. `% yoy` row: `=IFERROR(<value>/<same period a year earlier>-1,"")`, italic; Street against the Street's year-ago figure, Mine against Mine's, actuals against the model. Street cells of the value, margin and `% yoy` rows are filled `F2F2F2` even when the Street has no number. Mine cells sit in a thin box (left and right on every row, top on the value row, bottom on the first spacer). `Δ vs Street` row: B bold, indented; only Mine is written, bold on `FDFFC9`: `=IFERROR(ROUND(Mine/Street-1,3),"")` in `0.0%;[Red](0.0%);[Color16]"-"`, or for a percentage line `=IF(Street="","",ROUND((Mine-Street)*10000,0))` in `0" bps";[Red](0" bps");[Color16]"-"`. A dotted box runs round the row: top and bottom on every cell from B to the closing column except the Mine cells (which keep their thin left and right borders), left on B, right on the closing column.

Number formats: amounts `variance.amount_fmt` (`#,##0;(#,##0)` when the largest revenue in history is 1,000 or more, else one decimal), EPS `0.00;(0.00)`, percentages `0.0%;(0.0%)`, driver lines in the driver's format.

Scenario table, below the last block (`e0 = 2 + drivers * block height`; row 166 in the three-case example): row `e0` `Scenario Table` (the formula adds `- set the Scenario cell back to 0` when the cell is not 0); row `e0+1` B `Scenario (keep at 0)` and the scenario cell in C (C167 here, C233 in the five-case example), bold, whole-number validation equal to 0, red bold when not 0; rows `e0+3` to `e0+5` line names, period labels and the model's own figures; then one row per driver (B label, C its number) holding a one-input what-if data table (`D172:DA175`, input cell the scenario cell) that sets the scenario to 1, 2, 3 ... in turn. Rows `e0+1` to the last are grouped at outline level 1 and hidden. The Mine cells read this table; `verify` checks that the scenario cell rests at 0 and that Mine ties to the model.

## 9. DCF rows

`sheets/dcf.py` uses the FY axis only (labels as elsewhere, `FY 2025`), B 54.375, zoom 80, freeze D11. Header: B2 title, B3 units, B5 `='Drivers & Casing'!B5` (bold, thin top and bottom border, not centred), B7 `Fiscal Year` with the FY labels in row 7 (estimate years on `GREY_BAND`, thin top border across), row 8 a 4.5 spacer, row 9 the navy `Discounted Cash Flow` section. Line ids, labels and formats, in order: `dcf_rev` `Revenue` bold (green link to the Income Statement revenue line), `dcf_growth` `% Growth Rate`, `dcf_cogs` `(-) Cost of Revenue`, `dcf_gp` `Gross Profit` bold, `dcf_gm` `% Margin`, `dcf_opex0..n` `(-) R&D` etc. from `opex_lines`, `dcf_ebit` `EBIT` bold, `dcf_ebit_m` `% Margin`, `dcf_da` `(+) D&A` (sum of `da_lines`), `dcf_da_pct` `% of Revenue`, `dcf_ebitda` `EBITDA` bold, `dcf_ebitda_m` `% Margin`, `dcf_tax_rate` `% Tax Rate` (history links the statement tax rate, estimates `=$D$41`), `dcf_taxes` `(-) Taxes`, `dcf_nopat` `NOPAT` bold, `dcf_da2` `(+) D&A`, `dcf_nwc` `(+/-) ∆NWC` (sum of the Cash Flow `nwc_lines`), `dcf_nwc_pct` `% of Revenue`, `dcf_capex` `(+/-) CapEx`, `dcf_capex_pct` `% of Revenue`, `dcf_ufcf` `UFCF` bold, `dcf_dp` `Discount Period` (`number2`: first estimate year `=MAX(0,DATE(2027,1,3)-$D$40)/2/365`, second `=(MAX(0,DATE(2028,1,2)-$D$40)-182.5)/365`, then `=F34+1`), `dcf_df` `Discount Factor` `=1/(1+$D$48)^E34`, `dcf_pv` `PV of UFCFs` bold. Amounts use `amount_d`, ratios `pct_d`.

After a blank row, the `WACC` section lists `Valuation date` (blue `date`), `Tax Rate`, `Rfr`, `Beta` (`number2`), `ERP`, `Ke` `=D42+D43*D44` black, `After-Tax Kd`, `Equity Weight`, and `WACC` bold `=D47*D45+(1-D47)*D46`; inputs are blue in D. The `Terminal Value` section carries the case table in F:G on the rows under the section row: one row per case in `cases` order with the typed exit multiple blue in `mult` on `LIGHT_YELLOW`, then `Active` bold `=SUMIF($F$50:$F$55,$B$5,G50:G55)` on `LIGHT_YELLOW`. Beside it: `Exit EV/EBITDA` `=G56`, the terminal-year metric (green link to the Income Statement metric line, for example `FY2030E Adjusted EBITDA`, or the black DCF `EBITDA` cell for plain EBITDA), `TV` `=D52*D53`, `PV of TV` bold `=D54/(1+D48)^((DATE(2030,12,29)-D40)/365)`. The `Equity Value` section: `PV of UFCF` `=SUM(E36:I36)`, `PV of TV`, `Enterprise Value` bold, `(+) Cash & Investments` (green sum of the Balance Sheet `cash_lines` in the column of the last quarter ending on or before the valuation date), the `debt_label` row (green `=-(...)` of `debt_lines`), any `other_adjustments` rows (typed blue, formulas green), `Equity Value` bold (`Equity Value (<reporting ccy>)` when the currencies differ, followed by `<reporting>/<trading>` blue `number4` and `Equity Value (<trading ccy>)` bold), `Diluted Shares (mm)` `number1` (blue when typed, else a green link to the last reported diluted shares), `Implied Share Price (<trading ccy>)` bold `number2`, `Current Share Price (<trading ccy>)` `=Tearsheet!D39` green, `Upside/(Downside)` bold `pct_d`. Five-case example: revenue at row 11, `PV of UFCFs` 36, WACC 40-48, `Terminal Value` 50 with cases F51:G55 and `Active` F56:G56, `Equity Value` 58, bridge 60-69 (shares D66). `ctx.dcf_cells` records `cash`, `debt`, `shares`, `fx`, `val_date`, `wacc`, `exit_rows`, `ebitda_row`, `implied_px`.

## 10. Cover, dividers, side builds

Cover (`sheets/cover.py`): named by `company.cover_tab`, tab colour `19B350`, gridlines off, zoom 130, column A hidden, B 8.0, otherwise empty: the analyst designs it (the template's cover is the pitch title in Arial 18 bold on merged rows 11-16). Dividers `|`, `||`, `|||`: empty, gridlines off, B 9.0, no tab colour.

Side builds (`sheets/side_builds.py`): gridlines off, no freeze panes, `zoom` and `widths` from the spec (A 2.0, B 56.0 by default); every `cells` entry goes through `style_cell` with its `fmt` (a `NUMBER_FORMATS` key or a literal string), `bold`, `italic`, `fill` (six hex digits), `top`, `bottom`, `align` and `note`; formulas with `{tokens}` resolve through the engine; colour follows the colour rule unless `color` is given; `merge` ranges apply. The Spotify rebuild carries `ARPU Bridge` (zoom 70) and `Margin Bridge` (zoom 49) with the template's widths and merges.

A `period_tables` entry writes a block of rows across the model's periods (the `Clinical Build` tab of the three-case example: anchor B4, `from` 1Q26, zoom 80, widths A 2.0 and B 44.0, other columns default). The anchor row holds the header: from the column after the anchor, the model's own period labels from the `from` period on (`1Q26 2Q26 3Q26E 4Q26E FY 2026E 1Q27E ... FY2029E FY2030E`; a year's FY column follows its quarters, actual quarters carry no `E`), bold, black, right-aligned, no fill; a `title`, when given, goes in the anchor cell in bold. The line labels sit in the anchor column, one row per line in spec order, black, with the line's `bold` and `italic` and no fill or border. The values take the line's `fmt` (none gives `General`) and `bold`, `italic`, `fill`, `top`, `bottom`, which apply to the value cells only, so a `top` border starts in the first period column; colour follows the rule (typed numbers blue, formulas black, `{Sheet!line}` links green). A year column whose quarters are in the table takes the line's `fy` rule (`sum`, `avg`, `last`), else its `dsl`, else stays empty.

In the example, `Clinical samples (k)` (`amount`) types two reported quarters in blue and grows the rest with a formula, with `=SUM(C5:F5)` in the year column; `Revenue per sample ($)` (`number1`) is a calculation in reported periods and typed blue in estimates; `Clinical sequencing consumables` is bold with a thin top border on the values and green links to Revenue Build in reported quarters; `% y/y` is italic `pct_plain` and starts one year in. A cell whose formula asks for a column the table does not have stays empty.

## 11. Where the engine deliberately differs from the template

These are by design; do not "fix" them to match the template.

1. Colour rule everywhere except the Variance tab. Typed history on the statements is blue and cross-sheet links are green; the template types history in black on the statements and mixes green and black on the Margin Build. Formula cells typed blue in the template (DCF `Exit EV/EBITDA`) are black in the rebuild. The rule has to be consistent for the audit colours to mean anything.
2. Drivers `Active` rows show realised history as green links in the actual columns; the template leaves them blank. Row 7 on Drivers has every label bold with the top border across; the template bolds FY labels only.
3. Tearsheet: the typed multiples grid at C51 replaces the template's derived-multiple rows 49-69 (`=$E$49-1/3*($E$49-$E$50)`), because the analyst types each case's multiple on the inputs page; weights are typed; there is no sensitivity grid, the Tactical R/R tables (T to Y, AA to AF) take its place; bridge cells E42-E44 link to the DCF instead of holding typed numbers; D39 holds a plain formula with a typed fallback rather than a Bloomberg array formula. Minor template decorations are not drawn: bottom borders under `(x) NTM Multiple` and the `Px Tgt` fill in F and K.
4. DCF `Current Share Price` links to Tearsheet D39 instead of a typed price; `TV` has no bottom border.
5. B5 has top and bottom borders only (template: full box); estimate cells in row 10 are unfilled; the FY header cell on statements is grey from row 7.
6. Freeze panes D11 on every period sheet; Drivers zoom 70; the cover is blank.
7. The Variance tab is not in the template. Build sheets carry no period-on-period rows or delta rows unless `build_rows` is `"full"`; the Variance tab and the Drivers & Casing case toggle (B5) replace them.

## 12. Visual checklist

Render with `fmb snapshot <model.xlsx> "Revenue Build!A1:P46" out.png` (also `Drivers & Casing!A1:T40`, `Variance!A1:AL45`, `Tearsheet!A1:AF60`, `DCF!A1:K72`, `Income Statement!A1:N40`) and compare against the template.

1. Tab strip: cover (green tab), `|`, Revenue Build, Margin Build, Drivers & Casing, Variance (when the model has one), `||`, side builds, Tearsheet, DCF, `|||`, the three statements; nothing else.
2. B2 is the company title in 14 bold, B3 the italic units line with the right currency symbol, B5 the active case with top and bottom borders, equal on every tab.
3. Row 7 reads quarter, quarter, quarter, quarter, FY with `E` on estimates and a thin top border across; estimate columns are grey `E8E8E8` on rows 7-9 (FY columns `F2F2F2` on Drivers).
4. Row 8 dates in `mm-dd-yy`, row 9 weeks (13 or 14, FY sums, 52 on annual-only years), row 10 report dates on actual quarters only; C8 invisible.
5. Section rows navy with white bold text and a blank row after; Revenue Build sections, bands and `Totals:` carry an `x` in column A.
6. Bands grey with bold labels; subtitles bold without fill; on a default build the `%` sub-rows are those a driver lands on plus `% total`, `% of Revenue` and the margin rows, italic with the template's labels; the full set (`% yoy`, `% 2y stack`, `$ yoy`, `% qoq`, `$ qoq`) only with `build_rows = "full"`.
7. Typed numbers blue, local formulas black, cross-sheet links green; `verify` returns an empty `colour_violations` list.
8. Number formats: parentheses for negatives, one-decimal percentages, `bps` suffix, currency symbol on per-unit lines, `_)` padding on statements, dash for zero on the DCF, `0.0x` multiples, `$` prices on the Tearsheet.
9. Delta rows (only with `build_rows = "full"`): bold italic on yellow with a bottom border across, in `bps` or `%`, only under periods that have an external value; the external row above them is bold blue.
10. Statements: FY columns light grey from row 7 down, bold totals with a top border, `check` rows showing 0, subtitles `memo` and `Per Share data` present.
11. Drivers: B5 a centred dropdown of the case names; per block a bold title, one row per case in spec order, an `Active` row with a top border that picks the case (`SUMIF` on `$B$5`, inside the scenario `IF` when the Variance tab exists), green links in actual columns, blank FY columns on cased drivers, light-yellow single-value drivers; revenue, cost, income statement, balance sheet and cash flow sections.
12. Tearsheet: green headers, cases Base, Bull, Bear, Blowout, Disaster down the blocks and Blowout to Disaster in the blended tables, grey `Px Tgt` and blended rows, weights summing to 100%, the current multiple, multiples grid, Position and Multiple Step boxed on light yellow, and one Tactical R/R table per target on the right: navy title naming the selected case, 30 rows stepping the multiple, a boxed bold middle row at the selected case's multiple, a red-white-green scale on R/R.
13. DCF: FY columns only, grey estimate labels, four navy sections, the case table beside `Terminal Value` with `Active` on light yellow, blue inputs in the WACC block, implied and current share price with upside.
14. Geometry: wide label column B, 13.75 data columns, panes frozen at D11, zoom 70 on the builds and Drivers, 80 on the DCF and the Variance tab, 71 on the Tearsheet, gridlines off.
15. Nothing foreign: no notes except the analyst's, author stamp on the properties, no sheet names or text outside this specification; `verify` reports `ok: true`.
16. Variance (when present): a navy two-row header per driver block with Street and Mine under every projected period, a row of case toggles under the driver line, grey Street cells, boxed Mine cells, a yellow `Δ vs Street` row in a dotted box, the scenario table folded away under its title with the scenario cell at 0.
