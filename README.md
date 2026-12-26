# financial-model-builder

A Claude Code skill that builds a cased three-statement equity research model in Excel, formatted like the analyst's reference model, from Bloomberg consensus printouts, other files in the working folder and CapIQ exports.

## Use

In any folder that holds a company's exports:

    /financial-model-builder TICKER

One page opens in the browser for the model's design and the estimates. Press Done. The model and a build notes PDF are written to `models/TICKER/`:

- Revenue Build, Margin Build, Drivers & Casing (one case toggle), a Variance tab (Street beside the model, with a case toggle per period), any side builds, a Tearsheet with blended price targets and risk/reward, a DCF, and the three statements.
- Sources are read in a fixed order: Bloomberg consensus first, then anything else in the folder, CapIQ last.

## Install

    git clone https://github.com/palazzolojustin-svg/financial-model-builder "$HOME/.claude/skills/financial-model-builder"

In Windows PowerShell the target is `"$env:USERPROFILE\.claude\skills\financial-model-builder"`. Update with `git pull` in that folder. The skill is then available in every session and every folder on that machine.

Needs Python 3.10 or later (tested on 3.13) and the packages in `scripts/requirements.txt`; the first step of a run (`doctor`) prints the install line when one is missing. On Windows, Excel does the recalculation, the per-case values and snapshots; without it the model is still built and the run says what was skipped. On another system, a Claude cloud session included, the skill's own calculator recalculates and checks the model, and snapshots need LibreOffice.

`python scripts/package_plugin.py <folder>` writes the skill as a plugin folder, for use in cloud sessions.

## Layout

| Path | What it holds |
|---|---|
| `SKILL.md` | the workflow |
| `references/` | detail read on demand: the inputs page and decisions file, model logic, format, parsing, side builds, Excel automation |
| `scripts/fmb_cli.py`, `scripts/fmb/` | the commands and the package behind them |
| `tests/` | unit tests: `python tests/run_all.py`; `tests/compare_engines.py` compares the skill's calculator with Excel, cell by cell |
| `evals/` | eval cases and the reference-model regression (fixtures are not in the repository; see `evals/README.md`) |
