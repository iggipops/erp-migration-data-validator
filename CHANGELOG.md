# Changelog

All notable changes to this project are documented here, in the style of
[Keep a Changelog](https://keepachangelog.com/en/1.0.0/).

Versions follow the `vN_L_rK_M` scheme defined in
[etc/versioning_scheme.md](etc/versioning_scheme.md) — `vN_L_rK` is the
Functional Specification version the code implements, `M` counts
code-only change rounds against that same FS version and resets to 0
whenever `N`, `L`, or `K` changes.

Tracking in this file starts at `v2_9_r0_2` (2026-09-18) — no one had
visited the public repo before that point, so earlier history isn't
reconstructed here; see `git log` and the repo's tags for anything before
it.

## [Unreleased]

## [v2_16_r0_0] - 2026-11-28

Implements FS v2_16_r0. Fixes from the independent review of v2_15_r1_1:
results that could be silently wrong on real data.

### Fixed

- csv import: a file whose data lines end with the delimiter (`A1;Bolt;5;`)
  no longer loses its first column and shifts every value under the wrong
  header. Any other line with more or fewer fields than the header is now an
  import failure that names the line.
- A crash after the copy step no longer leaves a file that looks like a
  result: the log has the full traceback, the Summary says
  `RUN FAILED at Step N: <error>`, and the exit code is 1. Old Issues and
  Summary sheets copied from the input are removed right after the copy.
  An existing output file is renamed to `<name>.previous.xlsx` at start-up,
  so a run that stops early never leaves yesterday's result under today's
  name. The output file may no longer be the input file.
- Numbers match across types: `1001`, `1001.0` and the text `"1001"` are the
  same value in REFERENCE, DUPLICATE and DUPLICATE2. ImportSpec `integer`
  now produces a whole number; CONCATENATE writes `1001`, not `1001.0`.
- The text "nan" (any case, e.g. the name "Nan" or the code "NAN") is data:
  EMPTY no longer flags it, and the other rules check it.
- A rule that fails half-way leaves no Issues rows and no highlighted cells,
  so the console total and every Summary total agree. `min_value` /
  `max_value` in quotes (`"0"`) now work instead of failing every
  NUMERIC/INTEGER rule. "Issues by Sheet / Column" now counts a rule whose
  sheet or column name is written in another case.
- CUSTOM and AI functions: a result other than `True`, `False` or a
  2-item pair (for example the text `"False"`, a number, a 3-item tuple)
  now fails the rule and names the row, instead of counting as "passed".
- Generated columns: a value starting with `= + - @` is written as text,
  never as a live formula; a missing number (NaN) is an empty cell.
- DATE: a date with a time on the `max_date` day is no longer flagged.
- Summary Run information shows file names only, no local folder paths.

### Changed

- README: new "Known limitations" section.

## [v2_15_r1_1] - 2026-11-26

Code-only change against FS v2_15_r1.

### Changed

- Console: each start-up message now appears once. "Configuration loaded
  successfully", "Built-in functions registered", "Custom functions
  loaded" and the long "Validation type registry ready" line are now
  written to the log file only (DEBUG); the console keeps the indented
  summary lines of Steps 1 and 4.
- README: note that every file in the custom functions directory runs as
  code with the tool's own rights (FS 7.2.1).

## [v2_15_r1_0] - 2026-11-25

No code change. The version follows FS v2_15_r1 (editorial).

### Added

- `etc/ai_validation_gateway_contract.md`: the public contract for writing
  your own AI Validation Gateway (FS 2.6.3, 6.8, 8.6.4). FS 2.6.3 now names it.

### Changed

- README: new "AI validation" section (AI Validation Gateway, link to the
  contract) replaces the old "AI provider support" section; AI, on-site
  execution, configuration and documentation notes brought up to date.

## [v2_15_r0_1] - 2026-11-25

Code-only fix against FS v2_15_r0 (found in review).

### Fixed

- COUNTER4GROUP: an empty value in a sort column now always sorts last
  within its group, as FS 7.1.3 says. Before, this was true only for
  missing cells; blank text sorted first and the text "nan" sorted as
  ordinary text.

## [v2_15_r0_0] - 2026-11-25

Implements FS v2_15_r0 (defect found in a test run: COUNTER4GROUP failed
on an empty grouping value).

### Fixed

- COUNTER4GROUP no longer fails when a grouping column is empty in some
  rows (FS 7.1.3). Before, one empty value made the whole rule fail with
  a raw pandas `IntCastingNaNError`: the column was not created and the
  validation rules that depend on it were skipped. Now a row with an
  empty value (FS 6.1: missing, whitespace only, or the text "nan") in
  at least one grouping column gets an empty counter cell; all other
  rows are numbered as if that row were not there. Empty values in sort
  columns still don't exclude a row — it sorts last within its group.

## [v2_14_r2_0] - 2026-11-25

Implements FS v2_14_r2 (audit finding F-06: AI validation could lose whole
batches). AI work moves out of the validator into a separate library, the
AI Validation Gateway, which is not shipped with the validator.

### Added

- The validator uses an installed Python package `ai_validation_gateway`
  (in the same environment) through two functions: `ready()` and
  `check(rows, prompt)` (FS 2.6.3). New module `utils/ai_gateway.py` holds
  the validator side of this contract.
- Step 6 readiness check (FS 8.6.4): only if at least one active AI rule
  exists, the gateway's `ready()` is called after rules metadata
  validation. Not installed / not ready / error stops the run there,
  handled like a metadata error (console, log, Summary, output saved).
- `context["ai_check"](rows, prompt)` for AI validation functions
  (FS 7.2.3): one call per rule with all rows to check; empty rows make no
  gateway call. It checks the gateway's answer (every row sent exactly
  once, no other rows, valid status, a reason for every `not checked`) and
  fails the rule if the gateway breaks the contract or raises; the log
  lists missing, extra and repeated rows, never column values.
- AI rule status from the rows sent to the AI only (FS 6.8): `executed`,
  `partial` (rows not checked become issues of the rule with the comment
  `Not checked: <reason>`, the rule's severity and color) or `failed`.
- "AI unavailable for the rest of the run": one console and log message;
  every later AI rule is failed without calling its function.

### Changed

- `ai_itemcategoryfit` sends all its rows in one call; the category list
  is part of the prompt; `batch_size` is removed (an old value is ignored).
- AI `CustomFunctionName` is always required (FS 8.6.3).
- Demo workbooks (`test_data/v2/demo/dimpolicy_ax.xlsx`,
  `dimpolicy_universal.xlsx`): the AI rule `ITEMNAME_CATEGORY_INCONSISTENT`
  is now Active = No, so the demo runs without the AI Validation Gateway.
  Set it to Yes to try AI validation once the gateway is installed.
- A CUSTOM function that returns `None` (or `(None, reason)`) for a row
  now fails the rule (FS 7.2.2); before, it was silently treated as False.
- Console step numbers follow FS section 8 (Step 1 is now reading the
  configuration; the old Step 1 "Build AI Provider Registry" is gone).

### Removed

- AI Provider Registry, the Anthropic provider, the shared AI client and
  the AI connectivity pre-flight check, with their tests.
- All AI keys in config.yaml (`ai_enabled`, `ai_model`, `ai_api_key`,
  `ai_provider`, `ai_provider_settings`, `ai_connection_test_prompt`).
  Old keys are ignored like any unknown key. To run without AI, set
  Active = No on the AI rules. Example configs updated.

### Fixed

- An AI rule whose ReferenceDataSheet failed to import is now skipped, as
  FS 6.8 / 8.5.4 say; before, it ran and failed.

## [v2_12_r0_0] - 2026-11-18

Implements FS v2_12_r0 (audit item: csv space delimiter unreachable, tab
not supported).

### Added

- ExternalFiles.CSVDelimiter accepts words as well as symbols:
  `comma`, `semicolon`, `pipe`, `colon`, `space`, `tab` (case-insensitive).
  Tab is a new supported delimiter. Symbols `,` `;` `|` `:` work as before.

### Fixed

- The space delimiter, listed in the FS, could never be used: the cell
  value is trimmed, so a single space read as empty and failed the
  "required" check. Space and tab are now written as words.
- The importer no longer falls back silently to a comma when CSVDelimiter
  is not supported; the import of that file fails with a clear message.
  (Preflight already rejects such values, so this only guards direct use.)

### Measured, not changed (audit F-07)

- Large files: on the universal demo rules, 10,000 / 50,000 / 100,000
  StockBalances rows took about 6 s / 31 s / 80 s with a peak of about
  0.2 / 0.7 / 1.3 GB of memory. Growth is close to linear. Judged
  acceptable; no performance work done.

## [v2_11_r0_0] - 2026-11-18

Implements FS v2_11_r0 (audit finding F-10: code and FS disagreed in
metadata validation and the function interface).

### Added

- Duplicate validation rule check (FS 8.7.3). Two active ValidationRules
  rows with the same SheetName, ColumnName, ValidationType,
  CustomFunctionName, ReferenceDataSheet and ReferenceDataColumn are a
  metadata error that names both rows. Empty cells count as the same value.
  Two DUPLICATE2 rules on one column with different second columns are
  allowed. **Existing workbooks with truly identical active rules must
  remove or deactivate one of them.**
- Duplicate enrichment target check (FS 8.7.2). Two active EnrichmentRules
  rows writing to the same SheetName + TargetColumn are a metadata error.
  Before, the second rule silently overwrote the first.
- Summary worksheet: new "Worksheet Statistics" section (FS 8.11). It lists
  every worksheet referenced by an active rule (as SheetName, or as
  ValidationRules.ReferenceDataSheet), including imported external file
  worksheets, with its number of data rows.
- The function metadata-check hook (`check_metadata`) now also runs for
  custom functions used in EnrichmentRules (FS 2.6.2). Its messages are
  prefixed "EnrichmentRules row N:".
- `FunctionRegistry.is_builtin()`.

### Changed

- Custom enrichment functions take their parameters from config.yaml only
  (FS 7.2, 7.2.3). A filled FunctionArguments cell on a custom row is
  ignored, not checked, and no longer overrides config.yaml at run time.
  REQUIRED_PARAMS of a custom enrichment function is checked against
  config.yaml, as for CUSTOM/AI validation. Built-in functions still read
  FunctionArguments. No tracked workbook had a custom enrichment row, so
  nothing existing changes behavior.
- CUSTOM and AI validation functions: `named_columns` now also stores each
  column under the spelling used in `technical_config`, as enrichment
  already did, so a function can look a column up the way its config
  writes it (FS 7.2.3, FS 9). Only keys are added.
- The function context is built in one place
  (`utils/function_context.py`) for enrichment and CUSTOM/AI validation.

### Fixed

- An empty SheetName, ColumnName or TargetColumn is now reported as
  "... is empty" (FS 8.7.1). Before, the empty cell was read as the text
  "None": the error message was misleading, and an empty TargetColumn
  passed validation and created a column literally named "None".
- A CUSTOM or AI validation function that returns a list of the wrong
  length now fails the rule with no issues written (FS 7.2.2, 8.9.2).
  Before, issues were written for the rows the list covered and the other
  rows were silently left unchecked.

## [v2_10_r0_3] - 2026-09-26

Code-only round against FS v2_10_r0.

### Removed

- `src/v2/validators/helpers.py` — unused module; its only function,
  `iter_data_rows`, was never called.

### Changed

- `MetadataValidator.__init__` no longer assigns `config`, `registry`,
  and `errors` twice. No behavior change.

## [v2_10_r0_2] - 2026-09-25

Code-only round against FS v2_10_r0.

### Fixed

- Enrichment rules that create a new column now place it right after the
  last column holding a real value. Before this, the position came from
  openpyxl's `max_column`, which also counts formatting-only columns, so
  the new column could land far to the right of the data (same bug class
  as F-02's last-row fix). New helper `last_data_column()` in
  `workbook/excel_utils.py`.

## [v2_10_r0_1] - 2026-09-25

Code-only round against FS v2_10_r0; no behavior change.

### Changed

- CI workflow (`.github/workflows/tests.yml`) now runs with read-only
  repository permissions (`permissions: contents: read`).
- `.gitignore`: two `!config_*.example.yaml` lines reordered; `desktop.ini`
  stays ignored. No change in what is ignored.
- Reworded a comment in `src/v2/tests/test_read_layer.py` that referred to
  an internal document.

## [v2_10_r0_0] - 2026-09-25

Implements FS v2_10_r0.

### Changed

- `ValidationRules.Color` is now required (FS 8.7.3). An active row with an
  empty Color is a metadata error. Before this, an empty Color passed
  validation and then crashed the IssuesWriter the first time the rule
  flagged a cell. **Existing workbooks with blank ValidationRules Color
  cells must fill them in.**
- The accepted Color format is tighter for both rules sheets (FS 8.7.2,
  8.7.3). Color must be a built-in color name, a name from config
  `predefined_colors`, or a plain 6-digit hex code with no `#` (e.g.
  `FF0000`). `#RRGGBB`, `RGB` and `#RGB` were accepted before and are now
  metadata errors. openpyxl rejects all three when it writes the fill, so
  they previously got through validation and crashed at run time.
  **Existing workbooks using these forms must switch to `RRGGBB`.** Config
  `predefined_colors` values are unaffected: a leading `#` there is still
  accepted.

### Fixed

- `EnrichmentRules.Color` was not validated at all, although FS 8.7.1
  already listed Color as a common check. It is now checked with the same
  format rule when non-empty and stays optional (FS 8.7.2). Before this, an
  invalid value failed the enrichment at run time, after the generated
  column had already been written.

## [v2_9_r2_1] - 2026-09-24

Code-only round against FS v2_9_r2; no behavior change.

### Changed

- Added `pyproject.toml` as the source of truth for dependency ranges, and
  brought `requirements.txt` and `src/v2/requirements-dev.txt` (used by CI)
  in line with it: `pandas>=3.0.3,<4`, `openpyxl>=3.1.5`, `pyyaml>=6.0.3`,
  `pytest>=9.1.1`. Floors are the versions verified against the full suite;
  pandas is capped below 4 so a future major is a deliberate, tested change.
  `requires-python` is `>=3.14`, the only interpreter tested.

## [v2_9_r2_0] - 2026-09-24

Implements FS v2_9_r2.

### Added

- New required `CSVEncoding` column on `ExternalFiles` (FS 5.1). Supported
  values: `utf-8`, `utf-8-sig`, `cp1251`, `cp1252` (case-insensitive).
  `PreflightValidator` (FS 8.3.1) requires it, non-empty, when `Format = csv`,
  rejects any other value, and requires it empty when `Format = xlsx`; its
  header must exist in the sheet, like `CSVDelimiter`. **Existing workbooks
  must add the column** — without it, preflight terminates with a
  "column not found" error.
- `Importer` decodes csv files using the declared `CSVEncoding`. A file that
  cannot be decoded is a named import failure (FS 8.6.4): the message names
  the file and the declared encoding, the sheet is added to `failed_sheets`,
  and dependent rules are skipped like any other failed import.

### Fixed

- csv import no longer blanks literal text that looks like a missing value
  (`NULL`, `NA`, `N/A`, `None`, `#N/A`, ...). `pd.read_csv` now runs with
  `keep_default_na=False, na_values=[""]`, so that text survives exactly as
  written and only a truly empty cell is read as missing (FS 8.6.1).
  xlsx import is unaffected.

## [v2_9_r1_0] - 2026-09-19

Implements FS v2_9_r1.

### Changed

- ImportSpec applies to csv external files only. An ImportSpec row whose
  `ExternalFileSheetName` points to an xlsx row in `ExternalFiles` is now a
  metadata validation error (`PreflightValidator`, FS 8.3.2). External xlsx
  files are no longer read as text and converted: `Importer` copies the
  worksheet cell by cell with native types and formulas (FS 8.6.1). csv
  loading is unchanged.
- xlsx workbooks (primary and external alike) are read one way (FS 8.4.1):
  - Formulas vs. calculated values: `open_workbook()` loads each file twice;
    validators, enrichment and metadata readers read the last-calculated
    value (`cell_value()`, `sheet_to_dataframe()`), while the output keeps
    the formulas. A formula cell with no cached value logs a warning.
  - Last row: `last_data_row()` replaces `max_row` for reading business and
    metadata sheets — rows that only carry formatting are no longer scanned.
  - `sheet_to_dataframe()` builds the frame with `dtype=object`, so ints and
    floats keep the type they were read with.
- Six existing tests now include a filled second column: with the new last-row
  rule, a trailing row that is blank in every column is not a data row.

## [v2_9_r0_3] - 2026-09-18

### Added

- `parse_bool()` helper (`src/v2/utils/parsing.py`) for strict boolean
  coercion (`true/false`, `yes/no`, `1/0`), used for `ai_enabled` in
  `config_loader.py` and the `trim` parameter in `concatenate.py`.
- CI workflow (`.github/workflows/tests.yml`) running pytest on every
  push and pull request.

### Fixed

- `config_loader.py`: `date_validation.min_date`/`max_date`/`null_dates`
  now accept both native date/datetime objects (how PyYAML parses an
  unquoted date) and strings, instead of crashing when a date is left
  unquoted in YAML.
- `config_loader.py`: a non-numeric `numeric_validation.min_value`/
  `max_value` is now reported as a normal config validation error
  instead of raising an unhandled `TypeError`.
- `excel_utils.append_row_safe()` guards against formula injection —
  any string value starting with `=`, `+`, `-`, or `@` is stored as
  literal text rather than a live formula. Applied in `Importer` and
  `IssuesWriter`, wherever rows are built from external/input data.
- Failed-enrichment dependency skip in `validation_engine.py` is now
  scoped per `(SheetName, ColumnName)` instead of a bare column name, so
  a failed enrichment on one sheet no longer wrongly suppresses an
  unrelated validation on a different sheet with a same-named column.
  `REFERENCE` rules are checked against `ReferenceDataSheet`;
  `DUPLICATE2` rules against the rule's own `SheetName` (FS 6.4).
- `counter4group()` now returns `int64` group counters instead of
  occasionally float-typed ones.

### Changed

- Dropped redundant `decimal_separator`/`thousands_separator` from
  `numeric_validation` in both example configs.

## [v2_9_r0_2] - 2026-09-18

### Added

- `src/v2/__version__.py` as the single source of truth for the codebase
  version; the entry script imports it, exposes it via `--version`, and
  logs it on startup.
