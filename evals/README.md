# Evals

Three cases for the page-based flow and one regression script. Each case folder holds `case.yaml` (what a good run looks like), `prompt.md` (the request), `place-files.sh` (copies `files/` into the working folder) and `graders/`.

| Case | What it checks | Fixtures in `files/` |
|---|---|---|
| `find-and-parse` | `detect`, `parse`, the source order, the parser's warnings in plain words, stopping before the page when asked | three Bloomberg consensus printouts, one other CSV, one CapIQ export |
| `build-from-page-answers` | from a finished page straight through: `resolve`, the decisions file, `spec`, `build`, `verify`, `cases`, `notes`; five cases on EV/EBITDA, Long; drivers on lines the proposed tree lacks; guidance written under Anything Else | the printouts, `models/ILMN/ILMN_data.json`, `models/ILMN/ILMN_model_inputs.json` |
| `side-build-from-words` | an added memo driver, a side build described in words without its figures (the input rows are left for the analyst and nothing is made up), an extra Variance row from another file; three cases on P/E, Short | the printouts, the CSV, the CapIQ export, `models/ILMN/ILMN_data.json`, `models/ILMN/ILMN_model_inputs.json` |

The inputs page needs a person to press Done, so a case starts either before the page (`find-and-parse`) or after it (the other two, whose answers file is the one the page wrote). All three need Excel on the machine for `verify`, `cases` and snapshots.

## Fixtures

**The fixtures are not in the repository.** They are consensus printouts, a CapIQ export and one analyst's answers; `evals/*/files/` is ignored by git. To run a case, put the exports into its `files/` folder under the names in the table. The graders name figures from the fixtures the cases were written with (ILMN, last reported quarter 2Q26, consensus through 4Q28); with other exports, change those figures in `case.yaml` and `graders/`.

An answers file for the two build cases comes from a real run: open the page (`inputs`), fill it in as the case describes, press Done, and copy `T_model_inputs.json` with `T_data.json` into `files/models/T/`.

## Reference-model regression

`spot_regression/` rebuilds the reference model from its own inputs and compares the result with it:

    python evals/spot_regression/spot_regression.py <reference model .xlsx> <output folder>

It reads every hardcode, driver input and side-build cell out of the reference workbook, builds the model with the engine, recalculates it in Excel and prints the main outputs side by side. It needs Excel and the reference workbook, which is not part of the skill. Expected result: every compared figure on the builds, the statements and the DCF matches the reference; the three Tearsheet price targets differ by about 0.05% (the reference nets a typed current lease balance into its net cash that the rebuilt Tearsheet does not carry); and `verify` reports one cash check of -3 in a history quarter, which is in the reference's own data.
