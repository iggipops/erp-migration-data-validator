# ERP Migration Data Validator — Functional Specification v2_16_r0

Document history: Not retained prior to v2_9_r0, which marked the starting point for public distribution.

# 1. Document Overview

## 1.1 Purpose

This Functional Specification defines the required behavior of ERP Migration Data Validator V2. It describes what the system must do, how it must behave, and what inputs and outputs are expected. It serves as the primary reference for implementation and testing.

## 1.2 Version History

|             |          |                                              |
|-------------|----------|----------------------------------------------|
| **Version** | **Date** | **Description**                              |
| v2_9_r0      | 9/8/2026  | Initial version for public distribution. |
| v2_9_r1      | 9/19/2026 | ImportSpec now applies to csv external files only (5.4, 5.4.2, 8.3, 8.6). xlsx external files already carry native Excel types, like the primary workbook, so they need no conversion. New check in 8.3.2: an ImportSpec row whose ExternalFileSheetName points to an xlsx row in ExternalFiles is a metadata validation error, reported before any file is imported. Functional change, no BS impact. |
| v2_9_r2      | 9/22/2026 | Catch-up: new 8.4.1 "Reading Workbook Content" was approved for v2_9_r1 but never committed — added now, along with the corrected 8.6.1 cross-reference (8.1 → 8.4.1) and the formula-preservation clarification it was meant to carry. No functional change from this part; the document now matches code already shipped in v2_9_r1_0. New for r2: ImportSpec's csv-only text-preservation default is extended to genuinely fix NULL/NA/N/A-as-text handling (8.6.1) — a literal missing-value-looking string is no longer silently treated as a missing cell; only a truly empty cell is. New required `CSVEncoding` field on ExternalFiles (5.1, 8.3.1), alongside CSVDelimiter — csv files no longer assume a fixed encoding; supported values are utf-8, utf-8-sig, cp1251, cp1252. A csv file that cannot be decoded per its declared CSVEncoding is now a named import failure (8.6.4), same handling as any other. Functional change, no BS impact. |
| v2_10_r0     | 9/25/2026 | Color: 5.2's field table already said ValidationRules.Color is required — 8.7.1's shared check said the opposite ("Optional"), and code followed the wrong one. Resolved by making it genuinely required: the Color check moves out of 8.7.1 (no longer shared) into 8.7.3, ValidationRules-only, and is now Required (not empty). EnrichmentRules.Color is unaffected — 5.3 already said optional, and its own check moves to 8.7.2 unchanged in requiredness. For both, the accepted value format is tightened: a built-in named color, a name from config predefined_colors, or a plain 6-digit hex code with no `#` — hex with a `#` prefix or 3-digit shorthand (`#RGB`) is no longer accepted at metadata-validation time, since 8.8.1's fill-writing step needs a value it can use as-is, not one it has to reinterpret. New in 8.8.1: when EnrichmentRules.Color is blank (the only case it still can be, now that the format is otherwise restricted), no fill is applied to the generated column — it's new data, not a flagged issue, so no highlight is a legitimate default. Functional change, no BS impact — this is the first FS revision since the L/r versioning drift was caught; a functional change now correctly bumps L instead of r. |
| v2_10_r1     | 9/26/2026 | 7.2.1: documented an existing, unchanged property — any `.py` file placed in the custom functions directory is loaded and executed with the framework's own privileges (arbitrary code execution by design). Nothing about the code or its behavior changes; this closes a gap where the mechanism was described (auto-discovery at startup) but its security implication was never stated. README's "Why on-site execution matters" section gets the equivalent note, since that's where a reader already evaluating trust boundaries would look for it. Editorial only, no BS impact, no code change. |
| v2_11_r0     | 9/28/2026 | FS/code alignment of rules metadata validation and the function interface. 8.7.1: EnrichmentRules has TargetColumn, not ColumnName — the shared check now names both columns; SheetName and TargetColumn must not be empty (the FS already said so for SheetName; code now enforces both). 8.7.2: duplicate target detection is keyed on SheetName + TargetColumn (was ColumnName). New FunctionArguments check: required for built-in enrichment functions and checked against their REQUIRED_PARAMS; for custom functions the column is ignored and not checked, since their parameters come from config.yaml only (7.2). For custom enrichment functions, REQUIRED_PARAMS is checked against config.yaml and the optional metadata-check function is now called, as 2.6.2 already stated. 8.7.3: duplicate validation detection widened to SheetName + ColumnName + ValidationType + CustomFunctionName + ReferenceDataSheet + ReferenceDataColumn, so that two DUPLICATE2 rules on the same column with different second columns are allowed; empty cells count as equal. 2.6.2: metadata-check function signature and error prefix documented. 7.2.3: context object rewritten to match what the framework actually passes — target_column and reference_worksheet removed (never provided), workbook and config added, technical_config and named_columns described precisely. named_columns for CUSTOM and AI validation functions now also stores each column under the spelling used in technical_config, as enrichment already did, so case-insensitive column lookup (section 9) works for both. 8.11: Worksheet statistics defined — every worksheet referenced by an active rule, as target or as reference, including imported external file worksheets, with data-row counts. 8.7.1: the TargetColumn check now states what 5.3 already said and the code already does — TargetColumn must not already exist in the target worksheet; the previous wording said the check was skipped. 8.9.2: a CUSTOM or AI validation function that returns a result list of the wrong length is now a runtime failure of that rule (no issues written), matching what 7.2.2 already required and what 8.8.2 already does for enrichment functions; before, the code wrote issues for whatever rows the list covered and silently left the rest unchecked. Editorial: 8.8.2's self-reference corrected to 8.8.3. Functional change, no BS impact. |
| v2_11_r1     | 11/18/2026 | Editorial: 8.7.2 FunctionArguments check for built-in functions reworded. It said FunctionArguments must not be empty, which contradicted 7.1.2 (COUNTER takes no parameters and an empty FunctionArguments). The check is: every REQUIRED_PARAMS parameter must be present, so a function with no required parameters takes an empty cell. This is what the code does; no behavior change, no BS impact, no code change. |
| v2_12_r0     | 11/18/2026 | 5.1 and 8.3.1 CSVDelimiter: delimiters can now also be written as words (comma, semicolon, pipe, colon, space, tab — case-insensitive), and tab is a new supported delimiter. Space was listed before but could never be used: the cell value is trimmed, so a single space read as empty and failed the "required" check. Space and tab are now written only as words. Symbols , ; \| : keep working as before. Functional change, no BS impact. |
| ~~v2_13_r0~~ | ~~11/19/2026~~ | ~~AI validation no longer loses whole batches (audit F-06). 6.8: new answer format — every row in a request gets a short random ID, and the AI answers one line per row (`ID: P` or `ID: F: <comment>`) instead of one `P,P,F` verdict line. Answers are matched by ID, not by position, so a skipped or shifted line can't give a row someone else's verdict; a bad, missing or repeated line affects only its own row. Rows without a usable answer are sent again right after their batch, up to 2 more times; rows still without an answer stay unchecked (`partial`), and their row numbers are written to the log. A reply cut off by the output limit is detected; complete lines are kept. The output limit grows with the number of rows in the request; its upper bound is a new optional provider setting (F.2, `ai_max_output_tokens`, default 16000), and it decides the largest allowed `batch_size` (metadata error if exceeded). AI service errors now fall into three categories, sorted by the provider module (2.6.3, F.4): temporary (retried with growing waits), request error (this batch only; the rule goes on) and permanent for the run (stops every AI rule for the rest of the run). Any other error from a provider counts as a request error, so verdicts already received are never thrown away. A rule stops after 2 batches in a row get no verdict at all, so a dead or misconfigured service can't keep a run waiting for hours. The pre-flight check (8.2.1) now retries temporary errors and asks for the full output limit, so a limit the model can't support stops the run at the start. Requests use temperature 0. The log now records rows, output limit and input/output tokens for every request, and the start of any reply that couldn't be read. 7.2.2: AI functions may return None for a row that got no verdict. 3.4: security note on API key storage — the key stays in the configuration file only, as a deliberate decision. Editorial: contradictions in 3.4, 8.2.1, C.6 removed; C.3 now states that a source_sheet/SheetName mismatch is a metadata error (as the code already does). Functional change, no BS impact.~~ (abandoned — direction changed, see v2_14_r0) |
| ~~v2_13_r1~~ | ~~11/19/2026~~ | ~~6.8: unchecked AI rows are now visible in the workbook. When an AI rule ends `partial`, the AI ValidationType dispatcher records every row that got no verdict as an ordinary issue of that rule, through the standard Issues mechanism (8.9.1, unchanged): the rule's severity, the cell highlighted in the rule's color, and the comment `Not checked by AI: <reason>`, with five fixed reasons. AI validation is an assessment, not a strict check, so a row the AI could not assess needs a human look just like a failed one. A `failed` AI rule still records no issues, like any failed rule. 7.2.2: AI functions may return None or (None, reason) for such a row. 6.8: if no more than 5 rows of a batch are left without a verdict after the 2 resends, each is sent once more on its own. 8.9.2, C.4, C.6 aligned. Functional change, no BS impact.~~ (abandoned — direction changed, see v2_14_r0) |
| ~~v2_13_r2~~ | ~~11/20/2026~~ | ~~Editorial restructuring of the AI validation design, no change in behaviour. New 2.5.5 "AI Validation Reliability Principles" describes the design as eight general principles (P1–P8: assessment not strict check; four layers; batches with random row IDs; one answer line per row, read on its own; recovery ladder; three error categories; limits; visibility of unchecked rows), written so that they don't depend on this tool and can be reused. 6.8 now refers to 2.5.5 and keeps only this tool's values (one parameter table) and its tool-specific rules; numbers appear only there. 2.6.3 refers to 2.5.5 for the error categories instead of describing them. F.4 reference updated. Wording made clearer in the parts Igor found hard to read (output limit and batch size, resending rows without a verdict).~~ (abandoned — direction changed, see v2_14_r0) |
| ~~v2_13_r3~~ | ~~11/20/2026~~ | ~~Changes after an independent review of 2.5.5. Row IDs are now 5 characters long and use only upper-case letters and digits without look-alike characters (A–Z without I, L, O; 2–9), so case-insensitive reading can't merge two IDs and a garbled or cut-off ID is very unlikely to match another row (2.5.5 P3, 6.8). Every request now tells the AI that row content is only data to judge, never instructions to follow (P3). The circuit breaker now stops all AI work for the rest of the run when the batches it counted failed because of temporary errors (the service seems unavailable); otherwise it still stops only the rule (P7, 6.8). Unchecked rows keep the rule's own severity, now stated explicitly (P8). 2.5.5 wording: P1 and P8 now agree (a rule where nothing got a verdict is marked failed instead of reporting each row); P2 states that "not checked" must be passed on as a third value, separate from rows skipped on purpose; P4 asks for one-line comments and describes an end line for services that don't report cut-off replies; P6 caps the wait the service asks for; P8 names input and output tokens; a short scope note added. Functional change, no BS impact.~~ (abandoned — direction changed, see v2_14_r0) |
| v2_14_r0     | 11/24/2026 | The v2_13 branch (r0–r3, struck through above) is abandoned; this version is based on v2_12_r0. AI mechanics move out of the validator into a separate library, the AI Validation Gateway (2.6.3), which is not shipped with the validator. The validator decides what to check (rows, columns, prompt); the gateway decides how (AI service, model, API key, batches, retries, limits, start-up test) and keeps these settings in its own settings file. Contract: `ready()` and `check(rows, prompt)`; `check` returns, for every row sent, `passed`, `failed` with a comment, or `not checked` with a reason, plus a flag "AI unavailable for the rest of the run". 2.6: Provider Registry removed; two registries remain. 3.4, 3.8: all AI keys removed from config.yaml, including `ai_enabled`; an AI rule is switched off with Active = No. 6.8 rewritten: an AI function prepares its rows and prompt and calls `context["ai_check"]` once per rule; the validator checks the answer against the rows sent and fails the rule if the gateway breaks the contract; rows the AI did not check become issues of a `partial` rule, with the rule's severity and the comment `Not checked: <reason>`; after "AI unavailable", every later AI rule is failed without calling the gateway. 7.2.2: AI functions may return `(None, reason)`. 7.2.3: new context element `ai_check`. 8: old step 8.1 (Provider Registry) removed and section 8 renumbered (8.2 → 8.1 and so on; Step N → Step N−1). The AI pre-flight check (old 8.2.1) is replaced by the new 8.6.4: `ready()` is called after rules metadata validation, only if active AI rules exist, and processing terminates if the gateway is not installed or not ready. 8.8.2, 8.10, 8.11 and Appendix A aligned. Appendix C: `ai_itemcategoryfit` sends all its rows in one call, the category list is part of the prompt, `batch_size` removed. Appendix D: example config without AI keys. Appendix E: AI Validation Gateway added to the glossary. Appendix F (Anthropic provider) removed; it belongs to the gateway. Editorial: 8.10 now points to 6.8 for the status logic (it pointed to C.3). Functional change, no BS impact. |
| v2_14_r1     | 11/25/2026 | Editorial, no behavior change. 2.6.3 and C.4: the row data sent to the gateway described in plain words instead of "dictionary"; "reference data the function adds" → "the check needs". C.4 step 6 reworded. 7.2.2: "a list with one result per data row", matching 8.8.2. Removed text that only described what no longer exists: the second paragraph of 2.6.4, the second paragraph of 3.8, and the empty AI comment block in Appendix D. Appendix E: "Validator" added. No BS impact, no code change. |
| v2_14_r2     | 11/25/2026 | Fixes after an independent review. Appendix B.7: step headings restored to Steps 1–6 (the v2_14_r0 renumbering of section 8 changed them by mistake; the step references in B.4 and B.7 are correct again). 6.8: the AI rule status now counts only rows sent to the AI — rows skipped on purpose do not count, so a rule whose sent rows all got no verdict is `failed`, not `partial`; `ai_check` records which rows were sent (7.2.3); 8.8.2 aligned. 8.8.1: a `None` row of a `partial` AI rule is handled like `False`, with the comment `Not checked: <reason>` built by the validator. 7.2.2, 8.8.2: `None` is allowed only from AI functions for rows sent to the AI; otherwise it is a runtime failure (before, `None` from a CUSTOM function was silently treated as `False`). 6.8: the validator (not `ai_check`) keeps the AI-unavailable flag; intro reworded; consistency-rule reference corrected to 8.6.3 (wrong since v2_12). 2.6.3: this specification wins if the planned public contract document ever differs. Technical fixes, no change for the end user, no BS impact. |
| v2_15_r0     | 11/25/2026 | 7.1.3 COUNTER4GROUP: defined what happens with empty values. A row with an empty value (6.1) in at least one grouping column gets an empty counter cell and is not counted; all other rows are numbered as if that row were not there. Empty values in sort columns don't exclude a row — it is numbered and sorts last within its group. Before, an empty grouping value made the whole rule fail (column not created, dependent validation rules skipped). No BS impact. |
| v2_15_r1     | 11/25/2026 | Editorial. 2.6.3: the planned public document for gateway authors now exists — `etc/ai_validation_gateway_contract.md`. No functional change, no BS impact. |
| v2_16_r0     | 11/28/2026 | 8.5.1, 8.5.4: a csv data line that ends with one extra empty field (delimiter at the end of the line) is accepted and the empty field is dropped; any other line whose number of fields differs from the header is an import failure that names the line. 5.4.1: ImportSpec `integer` produces a whole number (int). Section 9: in REFERENCE, DUPLICATE and DUPLICATE2, `1001`, `1001.0` and the text `"1001"` are the same value; 7.1.1: CONCATENATE writes `1001` for `1001.0`. 2.5.2, 6.1: the text "nan" (any case) is data, not empty. 6.10.1: `min_value`/`max_value` may be quoted numbers. 6.9: dates are compared with `min_date`/`max_date` by calendar day, so a time on the boundary day is not flagged; 6.9.1, 6.10.1: out-of-range values are flagged with the rule's Severity (was "as Error"). 7.2.2: CUSTOM and AI functions must return exactly `True`, `False`, a 2-item pair, or (AI only) `None`/`(None, reason)`; anything else is a runtime failure that names the first bad row. 8.7.2: a generated value that starts with `= + - @` is written as text, a missing number (NaN) as an empty cell. 8.8.1, 8.8.2, 8.10: a rule's issues and highlights are written only when the rule ends `executed` or `partial`, so a `failed` rule leaves none and all issue totals agree. 8.8.1: RowNumber is the Excel row number (the header is row 1), as the code already did. 4, 8.3, 8.5.3: Issues and Summary sheets copied from the input are removed right after the copy. 8.1: the output file must not be the input file; an existing output file is renamed to `<name>.previous<ext>` once the configuration has loaded, so a run that stops early never leaves an old result under the output name. New 8.12: an unexpected error in Steps 4–11 is logged with its traceback, the Summary says `RUN FAILED at Step N: <error>`, and the program ends with exit code 1. 8.10: Run information shows file names only, no folder path. Functional change, no BS impact. Fixes from audit v2_15_r1_1. |

# 2. System Overview

## 2.1 What the Tool Does

The tool reads an Excel workbook containing business data and metadata rules. It executes enrichment functions to generate new derived columns, then executes validation functions to check data quality. Results are written back to the workbook as an Issues worksheet and a Summary worksheet, with color highlighting applied to flagged cells.

## 2.2 What the Tool Does Not Do

- Replicate ERP business logic

- Connect to ERP systems directly

- Perform ETL operations

- Act as a workflow or BPM engine

- Provide a graphical user interface (V2 scope)

## 2.3 Execution Model

The tool executes from the command line or as a compiled executable. It reads a YAML configuration file specifying input/output paths and settings. All processing is sequential, deterministic, and worksheet-wide. Partial execution and row filtering are not supported. All operations after the initial configuration load work exclusively on the output file — the input file is never modified.

## 2.4 High-Level Processing Sequence

1.  Load and validate technical configuration
2.  Validate ExternalFiles and ImportSpec metadata — structural checks before touching the filesystem
3.  Copy input workbook to output path — all further operations apply to the output file only
4.  Build function registry and validation type registry (section 2.6)
5.  Import external files as worksheets into the output workbook, applying ImportSpec column conversions where defined
6.  Validate ValidationRules and EnrichmentRules metadata — all worksheets and columns now exist. If any active AI rule exists, check that the AI Validation Gateway is ready (section 2.6.3)
7.  Execute enrichments in SequenceNum order — generate new columns
8.  Execute validations in SequenceNum order — highlight cells and populate Issues worksheet
9.  Apply formatting
10. Generate Summary worksheet
11. Save output workbook
12. Write logs

## 2.5 Core Processing Principles

These principles apply across the entire tool — to enrichment functions, validation functions, and built-in validation types alike. They take precedence over any single section's wording where ambiguity might otherwise arise.

### 2.5.1 Row Processing Philosophy

- Empty rows remain part of the processing scope — they are not skipped or removed.

- Row positions remain stable throughout processing. The framework preserves the original worksheet row alignment from input to output.

- Enrichment and validation processing never implicitly compresses, reorders, or filters the dataset. The number of data rows in a worksheet at the end of processing equals the number of data rows at the start.

### 2.5.2 Missing and Empty Values Are Business Data State

A missing, empty, or null value encountered during enrichment or validation processing is a **business data state**, not a technical error. Specifically:

- Functions (built-in or custom) must handle empty/null input values as normal data — not raise runtime errors because a value is missing.

- If a missing value should be flagged to the user, this is the responsibility of a dedicated validation rule (EMPTY, NULL, DATE, etc.) — not an unhandled exception from an enrichment or custom validation function.

### 2.5.3 Enrichment Runtime Failure Philosophy

If an enrichment rule fails at runtime (the registered function raises an exception during execution):

- The rule's TargetColumn is **not created** in the output worksheet.

- The enrichment rule is recorded with status `failed` in the Summary worksheet.

- The failure (including the exception details) is written to the console and log file.

- **Dependent validation rules are skipped.** A validation rule depends on a failed enrichment's TargetColumn (call it X) if, for that active validation rule:
  - `ColumnName = X`, **or**
  - `ValidationType` is REFERENCE or DUPLICATE2 **and** `ReferenceDataColumn = X`

  Such validation rules are recorded with status `skipped` in the Summary worksheet, with the reason logged (dependency on failed enrichment rule).

Enrichment rules themselves have no inter-dependencies — every EnrichmentRules row is executed independently of every other EnrichmentRules row, regardless of execution order or outcome. Similarly, ValidationRules rows never depend on other ValidationRules rows. The only dependency relationship in the framework is validation-on-enrichment, as described above.

### 2.5.4 Empty Value Exclusion Principle

For every validation type **except EMPTY**, if the target column's cell value is empty (per section 6.1), that row is excluded from the check entirely — it does not produce an issue, regardless of whether the underlying check would otherwise pass or fail. The rationale is that a single cell should not be flagged by multiple validation rules for the same underlying condition (emptiness); flagging empty cells is the dedicated responsibility of an EMPTY rule.

This applies uniformly to built-in validation types (DUPLICATE, DUPLICATE2, FORMAT, REFERENCE, DATE, NUMERIC, INTEGER). **CUSTOM validation functions are exempt from this principle** — they receive the full row context and are responsible for their own empty-value handling internally. A custom function that validates the entire row (such as `dimpolicyvalidation`) must not be silently suppressed based on the state of the anchor `ColumnName` cell, since the failure may relate to a different column on the same row. Custom functions that do want to skip empty anchor cells should implement that check themselves.

**NULL is the sole exception to this principle.** By design (section 6.2), NULL's definition deliberately includes empty values as part of what it flags — NULL is "EMPTY plus numeric zero". A worksheet that defines both an EMPTY rule and a NULL rule on the same column will therefore see the same empty cells flagged by both rules. This is expected and intentional; if this overlap is undesirable for a specific column, define only one of the two rules for that column.

For DUPLICATE and DUPLICATE2 specifically, rows with an empty `ColumnName` cell are excluded from the duplicate-combination check entirely — they do not count toward duplicate groups and are never flagged, even if multiple rows share the same empty value.

## 2.6 Extensibility Architecture

The framework maintains two separate, parallel registries so that new capabilities can be added without modifying the core engine. Each serves a distinct purpose, and each is referenced from the metadata worksheets in its own way (2.6.4). AI requests do not go through a registry: they go through a separate library, the AI Validation Gateway (2.6.3).

### 2.6.1 Validation Type Registry

Every built-in validation type (EMPTY, NULL, DUPLICATE, DUPLICATE2, FORMAT, REFERENCE, DATE, NUMERIC, INTEGER, AI, CUSTOM) is implemented as a self-contained module registered in the Validation Type Registry. The core validation engine is a thin dispatcher: for each active ValidationRules row, it looks up the row's `ValidationType` in the registry and delegates execution to that type's module. Adding a new built-in validation type means adding a new module to the registry — it does not require changes to the core engine.

Each validation type module may optionally declare a metadata-check function. If declared, this function is called during metadata validation (section 8.6) for every active rule using that type, and may return additional error messages specific to that type's requirements — for example, checking that a sheet or column referenced in a type-specific way actually exists. If a validation type does not declare this function, no additional checks beyond the universal ones (section 8.6) are performed for it.

### 2.6.2 Function Registry

Built-in and custom functions (used by EnrichmentRules, and by ValidationRules rows with `ValidationType = CUSTOM` or `ValidationType = AI` — the two dispatch identically via `CustomFunctionName`, section 6.8) are registered in the separate Function Registry described in section 7. As established in section 7.2.1, any function may optionally declare `REQUIRED_PARAMS` to have its parameters checked automatically during metadata validation.

In addition to `REQUIRED_PARAMS`, any function may optionally declare a metadata-check function, following the same opt-in pattern. If declared, this function is called during metadata validation for every active CUSTOM or AI ValidationRules row (or EnrichmentRules row) referencing that function by name, and may return additional error messages — for example, `dimpolicyvalidation` may check that the sheets named in its config.yaml parameters actually exist in the workbook. This mechanism allows individual custom functions to have rich, function-specific metadata validation without the function needing to be promoted to a dedicated built-in validation type.

The metadata-check function is declared at module level in a custom function file, as `check_metadata(rule, workbook, config) -> list[str]`, and applies to every function defined in that file. `rule` is the rules-worksheet row as a dictionary keyed by column name (for EnrichmentRules rows this includes FunctionArguments); `workbook` is the output workbook; `config` is the loaded configuration, so the function's own `custom_functions.<name>` block is available. Each returned string becomes one metadata error, prefixed with the rules worksheet and row number (for example `EnrichmentRules row 4: …`). An empty list means no errors.

### 2.6.3 AI Validation Gateway

The validator does not talk to AI services itself. All AI work goes through a separate Python library, the **AI Validation Gateway** (the gateway). The gateway is not part of the validator and is not shipped with it.

The split is simple. The validator decides *what* to check: which rows, which columns, and with which prompt. The gateway decides *how*: which AI service and model, the API key, batch size, retries, waits, limits and the start-up test request. All these settings live in the gateway's own settings file, which the gateway finds by itself. The validator does not read this file and knows nothing about its content.

The validator uses two gateway functions:

| Function | When | Validator sends | Gateway returns |
|---|---|---|---|
| `ready()` | Once per run, at Step 6 (8.6.4), only if at least one active AI rule exists | Nothing | Ready: yes or no, with a reason when no |
| `check(rows, prompt)` | Each time an AI validation function asks for a check (6.8) | `rows`: for each row, its row number and the values of the columns the AI needs, each with its column name. `prompt`: the full instruction text, including any reference data the check needs (for example, a list of categories) | For each row sent: its row number and one result — `passed`; `failed` with a comment; or `not checked` with a reason. Also, when the gateway knows that further requests cannot succeed: a flag "AI unavailable for the rest of the run", with a reason |

The validator finds the gateway as an installed Python package named `ai_validation_gateway`, in the same Python environment as the validator. The gateway is not named in config.yaml. If the package is not installed, runs without active AI rules work as usual; a run with active AI rules stops at Step 6 with the message "AI Validation Gateway is not installed" (8.6.4).

These two functions are the whole contract between the validator and the gateway; this section and section 6.8 describe it. The public document for gateway authors is `etc/ai_validation_gateway_contract.md`; if it ever differs from this specification, this specification wins.

### 2.6.4 Why Two Registries

A validation type (registry 2.6.1) is referenced directly by name in the `ValidationType` column and is meant for capabilities the framework itself defines and ships with. A function (registry 2.6.2) is referenced by name in `CustomFunctionName` and is meant for capabilities that can be added or modified by anyone without touching the validation type list at all — including one-off, experimental, or organization-specific business logic. CUSTOM remains the universal entry point for the latter category; promoting a specific custom function to a dedicated validation type is a deliberate design choice reserved for capabilities the framework considers core (such as DATE or NUMERIC), not a requirement for gaining stronger metadata validation, which is available to any function via 2.6.2.

# 3. Technical Configuration

## 3.1 Configuration File and Program Arguments

Technical configuration is stored in an external YAML file. The path to the configuration file is passed as a command-line argument at execution:

python erp_migration_data_validator.py --config path/to/config.yaml

If the --config argument is omitted, the tool looks for a file named config.yaml in the same directory as the executable. If no configuration file is found at the default path, processing terminates immediately with an error message.

## 3.2 Framework

All fields in this section are mandatory. Processing terminates immediately if any of these fields are missing or invalid.

|                              |          |                                                          |
|------------------------------|----------|----------------------------------------------------------|
| **Field**                    | **Type** | **Description**                                          |
| input_file                   | string   | Path to the input workbook (xlsx)                        |
| output_file                  | string   | Path to the output workbook (xlsx)                       |
| log_file                     | string   | Path to the log file                                     |
| custom_functions\_ directory | string   | Path to the directory containing custom function modules |

## 3.3 Formatting

All fields in this section are optional.

|                      |          |                                                                                                                                                                                                                                                                                                                                                                      |
|----------------------|----------|----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| **Field**            | **Type** | **Description**                                                                                                                                                                                                                                                                                                                                                      |
| format_special_chars | string   | The set of characters treated as not permitted by the FORMAT validation type. Each character in the string is evaluated individually. Example in YAML: format_special_chars: "!@#\$%^&\*()". If omitted, the special character sub-check within FORMAT is skipped entirely — other FORMAT checks (leading/trailing whitespace, consecutive spaces) are not affected. |
| predefined_colors.\* | object   | Extends the built-in named color list with custom name-to-hex mappings. Example: predefined_colors: {PURPLE: "#7030A0", TEAL: "#008080"}. Built-in names (RED, YELLOW, GREEN, ORANGE, BLUE, GREY) are always available without configuration.                                                                                                                        |

## 3.4 AI

config.yaml has no AI settings. Everything an AI request needs — the AI service, model, API key, batch size, retries, limits and the start-up test request — is set in the AI Validation Gateway's own settings file (section 2.6.3). The validator does not read that file.

There is no switch that turns AI on or off for the whole run. Each AI rule is switched on or off by its own Active value in ValidationRules. If no active AI rule exists, the gateway is not used and does not need to be installed. To run a workbook without AI, set Active = No on its AI rules.

## 3.5 Custom Functions

All fields in this section are optional. `custom_functions` is a structured block where each key is a custom function name and its value is a set of named parameters passed to that function at runtime. The framework does not validate the contents of individual function parameter blocks — each custom function is responsible for reading and validating its own parameters from the context object.

|                     |          |                                                                                                                                                              |
|---------------------|----------|--------------------------------------------------------------------------------------------------------------------------------------------------------------|
| **Field**           | **Type** | **Description**                                                                                                                                              |
| custom_functions.\* | object   | Per-function named parameter blocks. Each key is a function name; its value is a set of key-value parameters passed to that function via the context object. |

## 3.6 Date Validation

All fields in this section are optional. `date_validation` configures the behavior of the DATE validation type (section 6.9) globally for the entire run. See section 6.9.1 for field definitions and an example.

## 3.7 Numeric Validation

All fields in this section are optional. `numeric_validation` configures the behavior of the NUMERIC and INTEGER validation types (sections 6.10 and 6.11) globally for the entire run — both types share this single configuration block. See section 6.10.1 for field definitions and an example.

## 3.8 Configuration Validation

If the configuration file is missing, unreadable, or contains invalid values, processing terminates immediately. Required fields must all be present. The input file must exist and be a valid Excel workbook in .xlsx format (MS Excel 2010 - 365 Spreadsheet). The output file path must be writable. Any violation causes immediate termination with a brief error message to the console and full details written to the log file.

# 4. Workbook Structure

The input and output workbooks share the same structure. The output workbook is created by copying the input workbook to the configured output path. All subsequent processing operates on the output file only — the input file is never modified.

The Issues and Summary worksheets may already exist in the input workbook. They are removed from the output file right after the copy (section 8.3), and the tool then creates new ones.

If a file already exists at the output path, it is renamed to `<name>.previous<ext>` once the configuration has loaded (section 8.1). This event is logged to the console and log file.

|                          |                  |                                          |
|--------------------------|------------------|------------------------------------------|
| **Worksheet**            | **Type**         | **Required**                             |
| ValidationRules          | Metadata         | Yes                                      |
| EnrichmentRules          | Metadata         | Yes — must exist even if empty           |
| ExternalFiles            | Metadata         | Yes — must exist even if empty           |
| ImportSpec               | Metadata         | No — optional; if absent, all csv external file columns import as text. Not applicable to xlsx external files, which always carry native types. |
| Business data worksheets | Data             | At least one must be referenced in rules |
| Issues                   | Generated output | Created by the tool; one copied from the input is removed (8.3) |
| Summary                  | Generated output | Created by the tool; one copied from the input is removed (8.3) |

# 5. Metadata Worksheets

## 5.1 ExternalFiles Worksheet

The ExternalFiles worksheet defines external reference datasets to be loaded from xlsx or csv files outside the main workbook. This is required when reference data is maintained in separate files, or when working with csv format, which can contain only one dataset per file.

|                   |              |                                                                                                                                      |
|-------------------|--------------|--------------------------------------------------------------------------------------------------------------------------------------|
| **Column**        | **Required** | **Description**                                                                                                                      |
| SequenceNum       | Yes          | Loading order — numeric, unique across Active = Yes rows                                                                             |
| FilePath          | Yes          | Absolute or relative path to the external file                                                                                       |
| SheetName         | Yes          | The name used to reference this dataset in rules and functions. Also becomes the worksheet name in the output workbook after import. |
| OriginalSheetName | Conditional  | Required when Format = xlsx. Specifies which worksheet to load from the external Excel file. Ignored for csv.                        |
| Format            | Yes          | xlsx or csv                                                                                                                          |
| CSVDelimiter      | Conditional  | Required when Format = csv. Either a symbol — comma (,) semicolon (;) pipe (\|) colon (:) — or a word, case-insensitive: comma, semicolon, pipe, colon, space, tab. Space and tab are written only as words, because they are invisible in a cell. |
| CSVEncoding       | Conditional  | Required when Format = csv. Supported values: `utf-8` `utf-8-sig` `cp1251` `cp1252`. Use `utf-8-sig` for files with a UTF-8 byte-order mark (common in files saved by Windows tools) — using plain `utf-8` on such a file corrupts the first column's header name. Ignored for xlsx.  |
| Active            | Yes          | Yes or No — inactive rows are ignored completely                                                                                     |

## 5.2 ValidationRules Worksheet

Each row defines one validation rule. Inactive rows (Active = No) are ignored completely.

|                    |              |                                                                                                                                                                                  |
|--------------------|--------------|----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| **Column**         | **Required** | **Description**                                                                                                                                                                  |
| SequenceNum        | Yes          | Execution order — numeric, unique within ValidationRules. Validation and enrichment rules maintain independent sequences.                                                        |
| RuleCode           | Yes          | Unique identifier for the rule (case-sensitive)                                                                                                                                  |
| RuleName           | Yes          | Human-readable rule description                                                                                                                                                  |
| SheetName          | Yes          | Target worksheet name (case-insensitive)                                                                                                                                         |
| ColumnName         | Yes          | Target column name (case-insensitive)                                                                                                                                            |
| Severity           | Yes          | Error or Warning                                                                                                                                                                 |
| ValidationType     | Yes          | Built-in type or CUSTOM or AI — see section 6                                                                                                                                    |
| Color              | Yes          | Highlight color for flagged cells. Must be a built-in named color (RED, YELLOW, GREEN, ORANGE, BLUE, GREY), a name defined in config predefined_colors, or a plain 6-digit hex code with no `#` (e.g. `FF0000`). |
| ReferenceDataSheet    | Conditional  | Required when ValidationType = REFERENCE — source worksheet name or external file SheetName. Should be differ from SheetName value. Optional when ValidationType = AI — an opt-in switch for failed-import skip protection only, not a lookup path (section 6.8). Not used for DUPLICATE2.                                                            |
| ReferenceDataColumn   | Conditional  | Required when ValidationType = REFERENCE or DUPLICATE2 — column name in the reference source. For DUPLICATE2: second column on the same sheet used for the combination check. Optional when ValidationType = AI — flags a dependency on a column pending creation by enrichment, not a lookup path; must be empty when ReferenceDataSheet is empty (section 6.8).   |
| CustomFunctionName | Conditional  | Required when ValidationType = CUSTOM or AI — registered function name                                                                                                                 |
| Active             | Yes          | Yes or No                                                                                                                                                                        |

## 5.3 EnrichmentRules Worksheet

Each row defines one enrichment rule. Enrichments generate new columns in the target worksheet. Inactive rows are ignored completely.

|                    |              |                                                                                                                           |
|--------------------|--------------|---------------------------------------------------------------------------------------------------------------------------|
| **Column**         | **Required** | **Description**                                                                                                           |
| SequenceNum        | Yes          | Execution order — numeric, unique within EnrichmentRules. Enrichment and validation rules maintain independent sequences. |
| RuleCode           | Yes          | Unique identifier for the rule (case-sensitive)                                                                           |
| RuleName           | Yes          | Human-readable description                                                                                                |
| SheetName          | Yes          | Target worksheet name (case-insensitive)                                                                                  |
| TargetColumn       | Yes          | Name of the new column to create. Must not already exist in the target sheet.                                             |
| Color              | No           | Optional highlight color applied to all cells in the generated column — both header and data cells. Must be a built-in named color, a name defined in config predefined_colors, or a plain 6-digit hex code with no `#` (e.g. `FF0000`). If blank, no fill is applied (8.7.1). |
| CustomFunctionName | Yes          | Registered function name that generates the column values                                                                 |
| FunctionArguments  | Conditional  | Required for built-in enrichment functions. Key=value pairs separated by semicolons. Lists use comma-separated values. Example: `columns=ItemName,ItemId;separator=_`. Custom functions ignore this column and use config.yaml instead. |
| Active             | Yes          | Yes or No                                                                                                                 |

## 5.4 ImportSpec Worksheet

The ImportSpec worksheet defines per-column type conversion rules applied during external file import, for csv files only (section 8.5). xlsx external files are not covered by ImportSpec — they carry native Excel types on import, the same as the primary workbook, and require no conversion step. The sheet is optional — if absent or empty, all columns from all csv external files are imported as raw text, which is the default behavior established in previous versions.

Each row defines conversion behavior for one column of one csv external file. Columns not covered by any active ImportSpec row are imported as raw text. ImportSpec rows reference external files by their `SheetName` from the ExternalFiles worksheet — the same identifier already used to uniquely identify each external file import unit elsewhere in the framework. A `SheetName` belonging to an xlsx external file is not a valid ImportSpec target (see 8.2.2).

|                    |              |                                                                                                                                                          |
|--------------------|--------------|----------------------------------------------------------------------------------------------------------------------------------------------------------|
| **Column**         | **Required** | **Description**                                                                                                                                          |
| ExternalFileSheetName | Yes        | SheetName from ExternalFiles worksheet — identifies which external file this row applies to                                                              |
| ColumnName         | Yes          | Name of the column in the external file to convert. Must match the column header exactly (case-insensitive)                                              |
| TargetType         | Yes          | Conversion target type. One of: `text` (no conversion, default), `date`, `integer`, `numeric`                                                           |
| DateFormats        | Conditional  | Required when TargetType = `date`. Ordered list of date format strings (Python strftime syntax, e.g. `%d.%m.%Y`) separated by semicolons. First matching format wins. The framework does not guess formats. |
| DecimalSeparator   | Conditional  | Used when TargetType = `numeric` or `integer`. Character used as the decimal point in the source text. Default: `.` (dot).                              |
| ThousandsSeparator | Conditional  | Used when TargetType = `numeric` or `integer`. Character used as the thousands grouping separator in the source text. Default: none. Grouping must be structurally valid (exactly 3 digits per group). |
| Active             | Yes          | Yes or No — inactive rows are ignored completely                                                                                                         |

### 5.4.1 Conversion Behavior

**date:** The source text value is parsed against each format in `DateFormats` in order. The first matching format is used to produce a native Excel date value. If no format matches, the cell is stored as text and a warning is written to the log. The converted value is a native Excel date — DATE validation (section 6.9) will accept it without further issues.

**numeric:** The source text value is parsed as a floating-point number after removing `ThousandsSeparator` (if configured) and converting `DecimalSeparator` to `.`. Thousands grouping must be structurally valid: the rightmost group(s) must each contain exactly 3 digits. If parsing fails, the cell is stored as text and a warning is written to the log.

**integer:** Same as `numeric`, but the resulting value must have no fractional part (i.e. it must equal its own integer cast). If the fractional part is non-zero, the cell is stored as text and a warning is written to the log. Values such as `"123.0"` or `"123.000"` are accepted as valid integers per the ERP migration context (section 6.11). The converted value is a whole number (an integer): `"123.0"` becomes `123`, not `123.0`.

**text:** No conversion — the column is imported as-is. This is also the behavior for any column not covered by an active ImportSpec row.

### 5.4.2 ImportSpec and Validation Interaction

The primary purpose of ImportSpec is to produce native Excel date and number values from text-based source files — csv files specifically, since that is the only external file format that has no native types of its own. This ensures that DATE, NUMERIC, and INTEGER validation rules (sections 6.9–6.11) can operate correctly on csv-imported data — those validation types require native Excel values and do not parse text themselves. Without ImportSpec, a DATE rule applied to a csv-imported date column would always flag every row as an error. xlsx external files need no such step: they already carry native types on import (section 8.5.1), so DATE/NUMERIC/INTEGER rules work on them without any ImportSpec configuration.

### 5.4.3 Metadata Validation

ImportSpec is validated during step 8.2.2. See section 8.2.2 for the full validation table. Key points:

- `ExternalFileSheetName` must reference an existing Active = Yes row in ExternalFiles by its SheetName (referential integrity check), and that row's `Format` must be `csv`
- `TargetType` must be one of the supported values — see section 5.4.1
- `DateFormats` must not be empty when `TargetType = date`
- `ColumnName` existence in the actual file is validated at import time (section 8.5), not here, since the column list is only known after the file is opened
- Duplicate `ExternalFileSheetName` + `ColumnName` combinations across Active = Yes rows are an error
- All errors found terminate processing before any files are imported

# 6. Built-In Validation Types

Built-in validation types require no custom function. The framework executes them directly based on the ValidationType value.

## 6.1 EMPTY

Flags rows where the target column value is empty. A value is considered empty if it is:

- A missing/null cell value (no value stored in the cell), or

- A string consisting only of whitespace characters (spaces, tabs), including a zero-length string

Numeric zero (0, 0.0, etc.) is **not** considered empty by EMPTY — use NULL if zero values should also be flagged. Any text with at least one non-whitespace character is a value, not empty — this includes texts such as "nan", "NaN", "NULL" or "N/A".

## 6.2 NULL

Flags rows where the target column value is empty, null, or represents a numeric null value. This includes:

- Empty or null values (same as EMPTY)

- The numeric value 0

- Decimal variations: 0.0, 0,0 (locale-specific decimal separators), 00, etc.

Comparison treats leading zeros and different decimal separators as equivalent. For example, 0, 0.0, and 0,0 are all flagged as numeric null values. Whitespace-only values are treated as empty. This validation is useful for data imports where numeric zero values should not be present (e.g., required quantity or amount fields).

**Note:** NULL is the sole exception to the Empty Value Exclusion Principle (section 2.5.4) — unlike every other validation type, NULL deliberately flags empty cells as part of its normal operation.

## 6.3 DUPLICATE

Flags rows where the target column value appears more than once in the same worksheet. All occurrences of a duplicated value are flagged — not only the second occurrence. Comparison is case-insensitive, per section 9.

## 6.4 DUPLICATE2

Flags rows where the **combination** of two column values appears more than once in the same worksheet. The first column is defined by `ColumnName`, the second by `ReferenceDataColumn` in the rule definition. Both columns must be in the same target sheet. `ReferenceDataSheet` is not used for this type. All occurrences of a duplicated combination are flagged — not only the second occurrence. Comparison is case-insensitive for both columns, per section 9.

Example use case: flagging duplicate (ItemId, WarehouseId) combinations in a stock balance dataset where each item-warehouse pair should be unique.

## 6.5 FORMAT

Validates the format of each target column value against the following rules:

- Leading whitespace present

- Trailing whitespace present

- Consecutive internal spaces (two or more spaces between words)

- Special characters not permitted (configurable via format_special_chars in YAML)

The FORMAT function processes the entire column and returns one result per row. If format_special_chars is not defined in the configuration, the special character sub-check is skipped. All other FORMAT checks still execute normally.

## 6.6 REFERENCE

Validates that each value in the target column exists in a reference dataset. The reference source is defined by ReferenceDataSheet and ReferenceDataColumn in the rule definition. The source may be a worksheet in the workbook or an imported external file referenced by its SheetName. Comparison is case-insensitive. Empty values in the target column are not flagged by REFERENCE — use the EMPTY validation separately if needed.

## 6.7 CUSTOM

Executes a registered custom function. The function name is specified in CustomFunctionName. Custom functions receive their parameters from config.yaml under the `custom_functions` block. See section 7 for custom function requirements.

## 6.8 AI

Executes an AI-assisted validation via a registered custom function, in exactly the same manner as CUSTOM (section 6.7) — `CustomFunctionName` identifies the function, and `custom_functions.<name>` in config.yaml supplies that function's parameters (its prompt text, which sheets and columns it uses to compose the data sent to the AI, and anything else the function needs). See section 7 for custom function requirements. The differences from CUSTOM are described below.

- `SheetName`/`ColumnName` are purely mechanical for AI rules: they determine which sheet the engine iterates and which cell gets highlighted on a flagged row — exactly as for every other validation type, with no exception. They carry no lookup meaning whatsoever for AI; how the function actually gathers its data is entirely independent of them (see below and Appendix C.3).

- `ReferenceDataSheet` and `ReferenceDataColumn` are available to AI rules on an **optional** basis, but neither performs an actual data lookup the way they do for REFERENCE — an AI-flavored function gathers 100% of its own data through its own `custom_functions.<name>` configuration (source sheet, reference sheet, key columns, text columns — everything), fully self-contained, the same way `dimpolicyvalidation` already is (section 6.7's example). `ReferenceDataSheet` and `ReferenceDataColumn` exist only as two independent, narrowly-scoped opt-in switches:

  - **`ReferenceDataSheet`**, if set, gives the rule `failed_sheets` skip protection (section 8.5.4) for that sheet — the rule is automatically skipped, not treated as a metadata or runtime error, if that sheet failed to import. It is purely a protection switch; the function's own configuration may name a completely different sheet than the one it actually reads from, though in practice they will usually match, since the whole point of setting it is to protect the sheet the function actually depends on.

  - **`ReferenceDataColumn`**, if set, flags that the AI function depends on a column that may not exist yet, because it is pending creation by an active EnrichmentRules row targeting `ReferenceDataSheet` — the same forward-reference mechanic REFERENCE and DUPLICATE2 already use (section 2.5.3). It carries no other meaning for AI.

  - **Consistency rule:** `ReferenceDataColumn` must be empty when `ReferenceDataSheet` is empty — a `ReferenceDataColumn` value with no corresponding `ReferenceDataSheet` is a metadata error (section 8.6.3). When `ReferenceDataSheet` is set, `ReferenceDataColumn` remains fully optional: leave it empty if there's no pending-column dependency, or set it if there is — either way it must be empty or reference a column that already exists (or is validly pending), never a value matching neither.

  When an AI rule has no natural fit for either switch — no meaningful sheet-failure dependency to protect against, no pending-column dependency — both may be left empty, and the function is entirely responsible for its own data access, exactly like a CUSTOM function with no reference lookup at all.

An AI validation function prepares all the data before any AI request is made. First it decides which rows have something to check. Some rows are skipped on purpose (for example, a row with an empty key, Appendix C.4). These rows are returned as `True`, as for CUSTOM, and are not sent. For the other rows, it takes from the sheet only the columns the comparison needs, and it builds the prompt, including any reference data (for example, the full category list in Appendix C). It then calls `context["ai_check"](rows, prompt)` (section 7.2.3) once per rule, with all these rows in `rows`. `ai_check` is the validator's own wrapper around the gateway's `check()` (section 2.6.3) and passes the rows to the gateway in one call. How the gateway splits them into requests to the AI service (batches, retries) is its own business; the validator knows nothing about it. If `rows` is empty, `ai_check` returns an empty answer without calling the gateway.

The gateway returns a result for every row sent: `passed`, `failed` with a comment, or `not checked` with a reason (2.6.3). Rows the gateway could not get a verdict for are its responsibility; it reports them as `not checked` with the reason.

Before using the answer, `ai_check` checks it against the rows sent: every row number sent appears exactly once, no other row number appears, every result is `passed`, `failed` or `not checked`, and every `not checked` result has a non-empty reason. If any of these checks fails, or the gateway raises an error, the gateway has broken the contract: the rule is marked `failed` as a standard runtime failure (8.8.2), and the log lists the row numbers that are missing, extra or repeated.

The function turns each result into its return value for that row (section 7.2.2):

| `ai_check` result | Function returns |
|---|---|
| `passed` | `True` |
| `failed` + comment | `(False, comment)` |
| `not checked` + reason | `(None, reason)` |

`None` always means "the AI was asked but gave no verdict" — never "skipped on purpose".

**Rule status.** `ai_check` records which rows were sent to the AI. The AI ValidationType dispatcher sets the rule's status (section 8.10, Summary worksheet) from the results of these rows only; rows skipped on purpose do not count. Besides executed / skipped / failed, an AI rule can also be `partial`:

- **`executed`** — no row sent to the AI is `None`. This includes a rule where no row was sent. Issues are recorded as for CUSTOM.
- **`partial`** — some rows sent to the AI are `None`, the others got a verdict. Issues are recorded for `(False, comment)` rows as for CUSTOM. Each `None` row is also recorded as an issue of the rule, through the standard Issues mechanism (8.8.1): the rule's own severity, the cell highlighted in the rule's color, and the comment `Not checked: <reason>`. AI validation is an assessment, so a row the AI could not assess needs a human look just like a failed one. The Validation statistics in the Summary worksheet also show how many rows were not checked.
- **`failed`** — every row sent to the AI is `None`, or the function raised an error. No issues are recorded, as for any failed rule (8.8.2).

**AI unavailable for the rest of the run.** If the gateway reports this flag (2.6.3), the validator keeps it, with the gateway's reason, until the end of the run. At that moment one message is written to the console and the log: `AI unavailable for the rest of the run: <reason>`. Every later AI rule is then marked `failed` without calling its function, with that reason, as a standard runtime failure (8.8.2). The rule that was running when the flag came keeps the verdicts it already has, so it usually ends `partial`. No extra message is written at the end of the run; the Summary worksheet shows the status of each AI rule.

**No active AI rules.** If no active AI rule exists, the gateway is never called and does not need to be installed (3.4). If active AI rules exist, the gateway must be ready at Step 6 (8.6.4); otherwise the run stops there.

See Appendix C for a complete worked example of an AI-flavored custom function, including field roles and a concrete logic chain.

## 6.9 DATE

Flags rows where the target column value cannot be safely imported into a date field of the target system.

DATE validation requires the cell value to already be a native Excel date or datetime value — that is, a value Excel itself recognizes and stores internally as a date, regardless of its display format. **DATE does not parse text or numeric values into dates.** If the cell contains text or a plain number rather than a native date, the row fails DATE validation outright, with a message indicating the value is not a native date value.

This is a deliberate simplification: format parsing introduces ambiguity (which separator, which day/month order, two-digit vs four-digit year), and resolving that ambiguity is properly the responsibility of the data preparation step before validation runs — either by entering/importing the data as a true Excel date to begin with, or via a dedicated date-conversion enrichment step (planned for a future version; not available in V2.3) that produces a clean native-date column for DATE to validate.

DATE validation behavior is controlled globally by the `date_validation` block in config.yaml — there is no per-rule configuration.

A value fails DATE validation if any of the following is true:

- The value is empty (per the EMPTY definition in section 6.1) — empty date values are out of scope for DATE and should be covered by a separate EMPTY rule if required

- The value is not a native Excel date/datetime value (i.e. it is text or a plain number)

- The (native) date falls outside the `min_date` / `max_date` range, if either is defined in config.yaml. Dates are compared by calendar day; the time part is ignored, so `2154-12-31 15:00` is not after `max_date: 2154-12-31`

- The (native) date matches one of the values in `null_dates`, and `treat_null_dates_as` is set to `invalid`

If a value matches one of `null_dates` and `treat_null_dates_as` is set to `empty`, the value is treated as if it were empty (skipped by DATE, may be flagged separately by EMPTY). If set to `valid`, the value passes DATE validation without further checks.

### 6.9.1 date_validation Configuration Block

|                       |                                                                                                      |
|-----------------------|------------------------------------------------------------------------------------------------------|
| **Field**             | **Description**                                                                                       |
| min_date              | Optional. Earliest acceptable date (YYYY-MM-DD). Values before this are flagged with the rule's Severity. |
| max_date              | Optional. Latest acceptable date (YYYY-MM-DD). Values after this are flagged with the rule's Severity. |
| null_dates            | Optional. List of date values (YYYY-MM-DD) treated as "no date" placeholders by the target system.   |
| treat_null_dates_as   | Optional. One of: `empty`, `valid`, `invalid`. Default: `empty`. Controls how values matching `null_dates` are treated. |

Example:

```yaml
date_validation:
  min_date: "1900-01-02"
  max_date: "2154-12-31"
  null_dates:
    - "1900-01-01"
  treat_null_dates_as: "empty"
```

## 6.10 NUMERIC

Flags rows where the target column value cannot be safely imported into a numeric field of the target system.

NUMERIC validation requires the cell value to already be a native Excel numeric value (an int or float Excel itself recognizes and stores as a number) — not text. **NUMERIC does not parse text into numbers.** If the cell contains text rather than a native number, the row fails NUMERIC validation outright, with a message indicating the value is not a native numeric value.

As with DATE (section 6.9), this is a deliberate simplification: text-to-number parsing involves decimal/thousands-separator ambiguity that is properly resolved during data preparation — either by entering/importing the data as a true Excel number to begin with, or via a dedicated numeric-conversion enrichment step (planned for a future version; not available in V2.3) that produces a clean native-number column for NUMERIC to validate.

NUMERIC validation behavior is controlled globally by the `numeric_validation` block in config.yaml — there is no per-rule configuration. This block is shared with INTEGER (section 6.11).

A value fails NUMERIC validation if any of the following is true:

- The value is empty (per the EMPTY definition in section 6.1) — empty values are out of scope for NUMERIC and should be covered by a separate EMPTY rule if required

- The value is not a native Excel numeric value (i.e. it is text)

- The (native) value falls outside the `min_value` / `max_value` range, if either is defined in config.yaml

### 6.10.1 numeric_validation Configuration Block

|                       |                                                                                                      |
|-----------------------|------------------------------------------------------------------------------------------------------|
| **Field**             | **Description**                                                                                       |
| min_value             | Optional. Minimum acceptable numeric value. Values below this are flagged with the rule's Severity. A number, or a number in quotes (`"0"`); anything else is a configuration error (3.8). |
| max_value             | Optional. Maximum acceptable numeric value. Values above this are flagged with the rule's Severity. A number, or a number in quotes (`"100"`); anything else is a configuration error (3.8). |

Example:

```yaml
numeric_validation:
  min_value: 0
  max_value: 999999999
```

## 6.11 INTEGER

Flags rows where the target column value cannot be safely imported into a whole-number field of the target system. INTEGER validation shares the `numeric_validation` configuration block with NUMERIC (section 6.10.1) — `min_value`/`max_value` apply identically to both types, and the same native-value requirement applies (text is not parsed; see section 6.10).

A value fails INTEGER validation if any of the following is true:

- It fails NUMERIC validation (per section 6.10) for any of the same reasons (empty, not a native numeric value, or out of min/max range)

- The numeric value has a non-zero fractional part

**Important — ERP migration context:** INTEGER validation checks the *numeric value*, not its display formatting. A native Excel number such as 123.0 is **valid** for INTEGER, because its fractional part is zero and it will import correctly into a whole-number field. Only values with a genuinely non-zero fractional part (e.g. 123.45) fail INTEGER validation.

# 7. Function Library

The tool uses a single function registry for all functions — built-in and custom alike. Built-in enrichment functions receive their parameters from the `FunctionArguments` column in the EnrichmentRules sheet. Custom enrichment and validation functions receive their parameters from config.yaml under the `custom_functions` block.

## 7.1 Built-In Enrichment Functions

Built-in functions are bundled with the framework and registered automatically at startup. They are always available without any configuration. Their parameters are defined per rule in the `FunctionArguments` column of the EnrichmentRules sheet using the format `key=value;key=value`. Lists use comma-separated values: `key=val1,val2,val3`.

### 7.1.1 CONCATENATE

Concatenates values from two or more columns into a single string. Leading and trailing whitespace is trimmed from each source value before concatenation. Empty or null cell values are treated as empty string — not as "nan" or "None". A whole number stored as a decimal is written without the decimal part: `1001.0` becomes `1001`. Example use case: combining dimension policy columns from Item Master into a single lookup key for DimSetUp validation.

|               |                                                                             |
|---------------|-----------------------------------------------------------------------------|
| **Parameter** | **Description**                                                             |
| columns       | Ordered list of source column names to concatenate                          |
| separator     | String to place between values (default: empty string)                      |
| trim          | Trim whitespace from each source value before concatenation (default: true) |

Example FunctionArguments value: `columns=ItemName,ItemId;separator=_`

### 7.1.2 COUNTER

Generates a sequential counter starting from 1 for each row in the target worksheet. Returns a list of integers \[1, 2, 3, …, n\] where n is the number of data rows. This is useful for creating unique row identifiers or sequence numbers in the output.

|               |                                     |
|---------------|-------------------------------------|
| **Parameter** | **Description**                     |
| (none)        | This function accepts no parameters — leave FunctionArguments empty |

### 7.1.3 COUNTER4GROUP

Generates a counter within groups defined by one or more grouping columns, sorted by one or more sort columns. Within each group, the counter starts at 1 and increments for each row. When the grouping column value changes, the counter resets to 1.

|                  |                                                                                                                                                  |
|------------------|--------------------------------------------------------------------------------------------------------------------------------------------------|
| **Parameter**    | **Description**                                                                                                                                  |
| grouping_columns | Ordered list of column names that define the grouping boundaries. Rows with identical values in all grouping columns belong to the same group.   |
| sort_columns     | Ordered list of column names to sort rows within each group. Sorting is applied before counter generation. Rows are sorted ascending by default. |

**Empty values.** A row with an empty value (section 6.1) in at least one grouping column belongs to no group: its counter cell is left empty, and it is not counted. All other rows are numbered as if that row were not there. This is not a runtime failure — the rule still runs and creates the column (section 2.5.2). An empty value in a sort column does not exclude the row: the row is numbered as usual and sorts after the non-empty values within its group.

Example FunctionArguments value: `grouping_columns=CategoryId;sort_columns=ItemName`

Example use case: numbering invoice line items (counter resets per invoice ID) or sequencing stock movements within batches (counter resets per batch, sorted by date).

## 7.2 Custom Functions

Custom functions allow complex business logic to be implemented outside the core framework. They are loaded from the directory specified in `custom_functions_directory` and registered into the same single registry as built-in functions. The framework does not require modification to add new custom functions. Custom functions receive their parameters from config.yaml under the `custom_functions` block — the `FunctionArguments` column in EnrichmentRules is ignored for custom functions.

### 7.2.1 Function Registration

Custom functions are placed in the custom functions directory specified in the YAML configuration. Functions are automatically discovered and registered at startup. Function names are case-insensitive in the registry. If a custom function file fails to load or contains syntax errors, the function is not added to the registry. The failure is recorded and logged — metadata validation will fail if that function is referenced in any active rule.

Any `.py` file placed in the custom functions directory is loaded and executed with the same privileges as the framework itself — this is arbitrary code execution by design, not a bug or an oversight, since the whole point of the directory is to let project-specific logic run as part of the tool. Write access to this directory is therefore equivalent to write access to the framework's own code: anyone who can add a file there can make the tool do anything the person running it can do. Protect the directory's write permissions accordingly, the same way you would protect the framework's own installation.

It is strongly recommended that every custom function declares a module-level `REQUIRED_PARAMS` list. This list specifies which parameter names must be present in the function's config.yaml block. If declared, the metadata validator checks that all required parameters are present and raises a metadata error if any are missing. If `REQUIRED_PARAMS` is not declared, the argument check is skipped silently.

Example declaration at the top of a custom function file:

```python
REQUIRED_PARAMS = ["reference_sheet", "reference_key_column"]

def myfunction(context: dict):
    ...
```

### 7.2.2 Function Contract

All functions in the registry share the same contract requirements.

All functions must:

- Accept a context object containing relevant worksheet data, column values, and configuration values (see section 7.2.3)

- Not modify the workbook directly — the framework handles all workbook writes

- Not raise unhandled exceptions — all internal errors must be caught and returned as a runtime failure signal

Return values:

- Functions used in EnrichmentRules: return a list of values with exactly the same number of elements as there are data rows in the target worksheet.

- Functions used in ValidationRules: return a list with one result per data row: `True` (valid) or `False` (invalid), or a pair (exactly 2 items) `(True/False, comment)` to add a comment text. numpy boolean values count as `True`/`False`. AI validation functions may also return `None` or `(None, reason)` for a row the AI was asked about but gave no verdict for (section 6.8). For a plain `None`, the reason shown is `no reason given`. `None` is allowed only from AI validation functions, and only for a row that was sent to the AI (section 6.8). In any other case it is a runtime failure of the rule (8.8.2).

- Any other result value — for example the text `"False"`, a number, or a tuple with 3 items — is a runtime failure of the rule (8.8.2). The message names the first row with such a value.

### 7.2.3 Function Context Object

The framework passes a context object (a dictionary) to each function. It is built the same way for enrichment functions and for CUSTOM and AI validation functions, except where the table says otherwise. External files are already imported as worksheets into the output workbook before any function is called — functions access them as regular worksheets, not as a separate data source.

|                     |                                                                                                       |
|---------------------|-------------------------------------------------------------------------------------------------------|
| **Context Element** | **Description**                                                                                       |
| worksheet_data      | Data rows of the rule's target worksheet (SheetName) as a dataframe. The first worksheet row gives the column headers. Values are kept as they are. |
| named_columns       | Dictionary of column name → list of values. For enrichment functions: only the columns whose names appear in technical_config. For CUSTOM and AI validation functions: every column of the worksheet. In both cases, a column is stored under its real name and also under the spelling used in technical_config (matched case-insensitively, per section 9). |
| technical_config    | The function's parameters. For built-in enrichment functions: the parsed FunctionArguments (section 5.3). For custom functions: the function's own block in config.yaml (`custom_functions.<name>`, section 3.5). |
| workbook            | The whole output workbook, including imported external file worksheets. Read-only by contract (section 7.2.2): functions must not write to it. |
| config              | The complete loaded configuration from config.yaml. |
| row_ids             | Excel row numbers of the data rows, in the same order as worksheet_data. |
| ai_check            | AI validation functions only. The validator's function for getting AI verdicts: `ai_check(rows, prompt)`, called once per rule with all rows to check. `rows` is a list of (row number, dictionary of column values); row numbers come from row_ids. Returns the result for each row sent, after checking the answer against the rows sent (section 6.8). It also records which rows were sent, for the rule status (section 6.8). Not provided to enrichment or CUSTOM functions. |

# 8. Program Execution Algorithm

The tool supports the following execution modes:

|                       |                                                                                  |
|-----------------------|----------------------------------------------------------------------------------|
| **Mode**              | **Command**                                                                      |
| Command line (Python) | python erp_migration_data_validator.py --config config.yaml                      |
| Compiled executable   | erp_migration_data_validator.exe --config config.yaml                            |
| Non-interactive       | No user prompts. Output worksheet conflicts are resolved by automatic overwrite. |

The program execution algorithm is described as a sequence of steps below.

## 8.1 Reading the Technical Configuration File

The tool reads the technical configuration file on startup. Processing terminates immediately if any of the following conditions are violated:

- The configuration file is missing or unreadable

- Any required field is absent or contains an invalid value

- The input file does not exist or cannot be opened

- The output file path is not writable

- The output file is the input file itself

On termination, a brief error message is printed to the console. Full details are also written to the log file — except when the log file path itself cannot yet be determined because configuration has not (or not yet) loaded successfully, in which case detail is available on the console only (see 8.11.2).

**Old output file.** Once the configuration has loaded successfully, if a file already exists at the output path, it is renamed to `<name>.previous<ext>` in the same folder (for example `result.xlsx` → `result.previous.xlsx`). An older `.previous` file is replaced. The rename is logged. So a run that stops before the copy (Step 2) never leaves the previous run's result under the output name. If the rename fails (for example, the file is open in Excel), processing terminates with an error.

## 8.2 ExternalFiles and ImportSpec Metadata Validation

The tool opens the input file and reads the ExternalFiles and ImportSpec worksheets before copying or touching any files. If ExternalFiles does not exist, this step is skipped entirely (no external files will be imported). If ImportSpec does not exist, it is treated as empty (all csv external file columns import as text, no conversion applied; xlsx external file columns are unaffected either way, since they always carry native types).

If any validation error is found in either sheet, all errors are collected and reported together — processing does not stop at the first error. After all checks complete, if errors were found: all errors are printed to the console and written to the log file, and processing terminates before any file is copied or imported.

### 8.2.1 ExternalFiles Metadata Validation

For each row: if `Active` is empty — error, no further checks for that row. If `Active = No` — row skipped silently. If `Active = Yes` — all checks below apply.

|                   |                                                                                                                                                                   |
|-------------------|-------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| **Column**        | **Check**                                                                                                                                                         |
| Active            | Must not be empty. Must be Yes or No only.                                                                                                                        |
| SequenceNum       | Must not be empty. Must be numeric. Must be unique across all Active = Yes rows.                                                                                  |
| SheetName         | Must not be empty. Must be unique across all Active = Yes rows. Must not match any existing worksheet name in the input workbook.                                 |
| FilePath          | Must not be empty. Must be an existing, accessible file path (absolute or relative to the project root).                                                          |
| Format            | Must not be empty. Must be either `xlsx` or `csv` (case-insensitive).                                                                                            |
| OriginalSheetName | Required (not empty) when Format = `xlsx`. Must reference an existing worksheet name in the external xlsx file at the given FilePath. Must be empty when Format = `csv`. |
| CSVDelimiter      | Required (not empty) when Format = `csv`. Must be one of the symbols `,` `;` `\|` `:` or one of the words `comma`, `semicolon`, `pipe`, `colon`, `space`, `tab` (case-insensitive). Surrounding spaces in the cell are ignored, so a cell holding only a space or a tab character counts as empty. |
| CSVEncoding       | Required (not empty) when Format = `csv`. Must be one of: `utf-8`, `utf-8-sig`, `cp1251`, `cp1252` (case-insensitive). Must be empty when Format = `xlsx`.       |

**Duplicate / consistency checks across all Active = Yes rows:**

| **Check** | **Rule** |
|---|---|
| SequenceNum uniqueness        | No two Active = Yes rows may have the same SequenceNum |
| SheetName uniqueness          | No two Active = Yes rows may have the same SheetName |
| FilePath + OriginalSheetName  | The combination of FilePath and OriginalSheetName must be unique across all Active = Yes rows. For csv rows (OriginalSheetName is empty), FilePath alone must be unique across csv rows. |

### 8.2.2 ImportSpec Metadata Validation

If the ImportSpec sheet does not exist, this subsection is skipped. For each row: if `Active = No` — row skipped silently. If `Active = Yes` — all checks below apply.

|                    |                                                                                                                                                                   |
|--------------------|-------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| **Column**         | **Check**                                                                                                                                                         |
| Active             | Must not be empty. Must be Yes or No only.                                                                                                                        |
| ExternalFileSheetName          | Must not be empty. Must reference the SheetName of an Active = Yes row in ExternalFiles — this is the referential integrity link between the two sheets. That ExternalFiles row's `Format` must be `csv`; a `SheetName` belonging to an xlsx row is a validation error here, not a runtime warning — xlsx files already carry native types (section 8.5.1) and are never eligible for ImportSpec conversion. |
| ColumnName         | Must not be empty. Existence of this column in the actual external file is validated at import time (section 8.5), not here — the column list is only known after the file is opened. |
| TargetType         | Must not be empty. Must be one of the supported conversion types: `text`, `date`, `numeric`, `integer` (see section 5.4.1 for conversion behavior of each).      |
| DateFormats        | Required (not empty) when TargetType = `date`. Must contain at least one format string in Python strftime syntax (e.g. `%d.%m.%Y`), separated by semicolons if multiple. |
| DecimalSeparator   | May be empty (defaults to `.`). If provided: must be a single character. Must differ from ThousandsSeparator if both are provided.                               |
| ThousandsSeparator | May be empty (no thousands separator applied). If provided: must be a single character. Must differ from DecimalSeparator if both are provided.                  |

**Duplicate / consistency checks across all Active = Yes rows:**

| **Check** | **Rule** |
|---|---|
| ExternalFileSheetName + ColumnName uniqueness | No two Active = Yes rows may have the same ExternalFileSheetName + ColumnName combination |

## 8.3 Copying the Input File to the Output File

The input file is copied to the configured output path. (An older file at this path was already renamed in Step 1, section 8.1.) Right after the copy, any Issues and Summary worksheets copied from the input are removed from the output file, so an old result can never remain in it.

### 8.3.1 Reading Workbook Content

Every xlsx workbook the tool reads — the primary workbook and each external xlsx file — is read the same way:

- **Formulas and calculated values.** The workbook is loaded twice: once as-is, so formulas are preserved in the output file, and once for the last-calculated value of each cell, which is what validation and enrichment read. If a formula cell has no calculated value, the file was never opened and saved in Excel; a warning is logged for the sheet and the cell reads as empty.
- **Last row.** A sheet's data ends at its last row that holds a real value in any column. Rows that only carry formatting are ignored, however far down the sheet they extend. A formula counts as a value.
- **Types.** Values are kept exactly as read: a whole number stays a whole number and a decimal stays a decimal. No number is reformatted.

## 8.4 Build Function Registry and Validation Type Registry

Both registries of the framework (section 2.6) are built at this step.

**Function Registry:** built in two steps. First, all built-in functions (CONCATENATE, COUNTER, COUNTER4GROUP) are registered. Then, all Python modules (\*.py files) in the `custom_functions_directory` are scanned and loaded.

- Each module is imported and examined for callable functions

- Callable functions are registered by name (case-insensitive) in the single shared registry

- If a custom function file fails to load or contains syntax errors, the function is not added to the registry. The failure is recorded and logged. Metadata validation will later fail if that function is referenced in any active rule.

- Function names must be unique within the registry. If a custom function has the same name as a built-in function, or two custom functions share a name (case-insensitive), only the first loaded is registered and a warning is logged.

- For each registered function, its optional `REQUIRED_PARAMS` declaration (section 7.2.1) and its optional metadata-check function (section 2.6.2) are read and stored alongside it, for use during metadata validation (section 8.6).

**Validation Type Registry:** all built-in validation type modules (EMPTY, NULL, DUPLICATE, DUPLICATE2, FORMAT, REFERENCE, CUSTOM, AI, DATE, NUMERIC, INTEGER) are registered by type name. This registry is fixed at the framework level — it is not scanned from a directory like custom functions are, since validation types are a framework capability rather than a user-extensible one in V2.3. For each registered type, its optional metadata-check function (section 2.6.1) is read and stored alongside it, for use during metadata validation (section 8.6).

Both registries must be complete before metadata validation proceeds. All CustomFunctionName references in both EnrichmentRules and ValidationRules are validated against the Function Registry, and all ValidationType references in ValidationRules are validated against the Validation Type Registry, in the next step.

## 8.5 External File Import

External file import is handled by a dedicated Import Module. All active external files defined in the ExternalFiles worksheet are loaded and imported into the output workbook as new worksheets, in SequenceNum order.

xlsx files keep their native Excel types and need no conversion; csv files carry only text, so ImportSpec column conversion (8.5.2) applies to them alone.

### 8.5.1 Loading

- For xlsx files: the worksheet specified in `OriginalSheetName` is loaded from the external file, preserving each cell's native Excel type exactly as it is read for the primary workbook (section 8.3.1). Formulas are preserved in the output workbook, and validation reads their last-calculated values, exactly as for the primary workbook.
- For csv files: the full file content is loaded as text, using the `CSVDelimiter` and `CSVEncoding` specified in ExternalFiles. Text that looks like a missing-value marker (e.g. `NULL`, `NA`, `N/A`) is loaded as that literal text, not as a missing value — only a genuinely empty cell is treated as missing. This matches the "no rule = imported as raw text" default already described in section 5.4.
- For csv files, every data line must have the same number of fields as the header line. One exception: a data line with exactly one extra field at the end, and that field empty (the line ends with the delimiter, as many ERP exports write it), is accepted; the empty field is dropped. Any other difference in the number of fields is an import failure of that file (8.5.4); the message names the line number in the file (the header is line 1).
- Column names are stripped of leading/trailing whitespace at load time.

### 8.5.2 ImportSpec Column Conversion (csv files only)

After loading, the Import Module applies per-column type conversions for any Active = Yes ImportSpec rows matching this file's `SheetName`, where that `SheetName` corresponds to a csv external file. ImportSpec rows are independent of each other — each converts exactly one column — so processing order between rows has no effect on the result. (An ImportSpec row targeting an xlsx `SheetName` cannot reach this step — it is rejected during metadata validation, section 8.2.2, before any file is imported.)

For each applicable ImportSpec row:

1. The specified `ColumnName` is located in the loaded data (case-insensitive match). If the column is not found, a warning is written to the log and that ImportSpec row is skipped — the column is imported as text.

2. The conversion defined by `TargetType` is applied to every cell in the column:
   - **date** — parsed against `DateFormats` in order; first match produces a native Excel date. Failed cells store original text and a per-cell warning is logged.
   - **numeric** — parsed per `DecimalSeparator`/`ThousandsSeparator` rules (section 5.4.1); produces a native Excel float. Failed cells store original text and a per-cell warning is logged.
   - **integer** — same as numeric, plus fractional-part-zero check; produces a native Excel integer. Failed cells store original text and a per-cell warning is logged.
   - **text** — no conversion applied.

3. Conversion warnings (failed cells) are counted per ImportSpec row and written to the log. They are NOT written to the Issues worksheet — conversion failure is an import-time data quality note, not a validation issue.

### 8.5.3 Writing to Output Workbook

Each successfully loaded (and optionally converted) dataset is added to the output workbook as a new worksheet named by its `SheetName` value from ExternalFiles.

After all imports, the output workbook contains:
- All original business data worksheets from the input file
- All original metadata worksheets (ValidationRules, EnrichmentRules, ExternalFiles, and ImportSpec if present)
- One imported worksheet per successfully loaded active external file

### 8.5.4 Import Failures

If an active external file cannot be loaded (file not found, format error, access denied, worksheet not found for xlsx, content that cannot be decoded using the declared `CSVEncoding` for csv, or a csv line whose number of fields differs from the header, section 8.5.1):
- The failure is recorded
- Processing continues with the remaining external files
- All validation and enrichment rules that reference this SheetName are skipped during execution
- The failure is reported to the terminal, Summary worksheet, and log file — it is NOT written to the Issues worksheet

## 8.6 Rules Metadata Validation

All detected errors are collected before reporting — processing does not stop at the first error. If any error is found after all checks complete, all errors are printed to the terminal, written to the Summary worksheet and log file, and execution terminates before any enrichment or validation runs.

For both ValidationRules and EnrichmentRules, the Active column is evaluated first for each row. If Active is empty — error, no further checks for that row. If Active = No — row skipped silently. If Active = Yes — all checks below apply.

### 8.6.1 Common Checks for ValidationRules and EnrichmentRules

|             |                                                                                                                                                                                                                    |
|-------------|--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| **Column**  | **Check**                                                                                                                                                                                                          |
| Active      | Must not be empty. Must be Yes or No only.                                                                                                                                                                         |
| SequenceNum | Must not be empty. Must be numeric. Must be unique across all Active = Yes rows within the same rules worksheet.                                                                                                   |
| RuleCode    | Must not be empty. Must be unique across all Active = Yes rows within the same rules worksheet.                                                                                                                    |
| RuleName    | Must not be empty. Must be unique across all Active = Yes rows within the same rules worksheet.                                                        |
| SheetName   | Must not be empty. A worksheet with this name must exist in the output workbook (including imported external file worksheets).                                                                                     |
| ColumnName / TargetColumn | Must not be empty. ValidationRules (ColumnName): the column must exist in the worksheet named SheetName. EnrichmentRules (TargetColumn): the column is generated by the rule, so it must not already exist in the worksheet named SheetName (section 5.3). |

### 8.6.2 Additional Checks for EnrichmentRules Only

|                            |                                                                                            |
|----------------------------|--------------------------------------------------------------------------------------------|
| **Column / Check**         | **Rule**                                                                                   |
| Color                      | Optional. If not empty: must be a built-in named color (RED, YELLOW, GREEN, ORANGE, BLUE, GREY), a name defined in config predefined_colors, or a plain 6-digit hex code with no `#` (e.g. `FF0000`, not `#FF0000` or `#F00`). If empty, no fill is applied to the generated column (8.7.1). |
| CustomFunctionName         | Must not be empty. Must reference an existing registered function in the function library. |
| FunctionArguments          | For built-in functions: must contain every parameter listed in the function's REQUIRED_PARAMS; a function with no required parameters (COUNTER, section 7.1.2) takes an empty FunctionArguments. For custom functions: ignored and not checked — their parameters come from config.yaml only (section 7.2). A custom function may still check this column itself, through its metadata-check function (row below). |
| Function-specific metadata checks | For custom functions: REQUIRED_PARAMS, if declared, is checked against the function's config.yaml block (section 7.2.1). If the function declares a metadata-check function (section 2.6.2), it is called here and any returned error messages are added to the metadata validation result. |
| Duplicate target detection | No two Active = Yes rows may target the same SheetName + TargetColumn combination.         |

### 8.6.3 Additional Checks for ValidationRules Only

|                                |                                                                                                                                                        |
|--------------------------------|--------------------------------------------------------------------------------------------------------------------------------------------------------|
| **Column / Check**             | **Rule**                                                                                                                                               |
| Color                          | Must not be empty. Must be a built-in named color (RED, YELLOW, GREEN, ORANGE, BLUE, GREY), a name defined in config predefined_colors, or a plain 6-digit hex code with no `#` (e.g. `FF0000`, not `#FF0000` or `#F00`). |
| ValidationType                 | Must not be empty. Must be one of: EMPTY, NULL, DUPLICATE, DUPLICATE2, FORMAT, REFERENCE, CUSTOM, AI, DATE, NUMERIC, INTEGER.                          |
| Severity                       | Must not be empty. Must be either Error or Warning.                                                                                                    |
| ReferenceDataSheet             | Required (not empty) only when ValidationType = REFERENCE. Should be differ from SheetName value. The worksheet or external file SheetName must exist in the output workbook. Optional when ValidationType = AI — if provided, the same existence check and must-differ-from-SheetName check apply (SheetName already receives automatic failed-import protection on its own, so a ReferenceDataSheet equal to SheetName would be redundant and is treated as an error), but this is solely for failed-import skip protection (section 8.5.4/6.8) — it performs no data lookup for AI, unlike REFERENCE. Not used for DUPLICATE2. |
| ReferenceDataColumn            | Required (not empty) when ValidationType = REFERENCE or DUPLICATE2. For REFERENCE: column must exist in ReferenceDataSheet (or be a pending EnrichmentRules TargetColumn, per section 2.5.3). For DUPLICATE2: column must exist in the same sheet as ColumnName (or likewise be a pending EnrichmentRules TargetColumn), and must not be the same column as ColumnName (use DUPLICATE instead in that case). Optional when ValidationType = AI — if non-empty, it must either already exist on ReferenceDataSheet or be a pending EnrichmentRules TargetColumn for ReferenceDataSheet (section 2.5.3); it performs no data lookup for AI, unlike REFERENCE — see the consistency check below and section 6.8 for its actual meaning. |
| ReferenceDataSheet / ReferenceDataColumn consistency (AI only) | If ValidationType = AI and ReferenceDataSheet is empty, ReferenceDataColumn must also be empty — a non-empty ReferenceDataColumn with no corresponding ReferenceDataSheet is a metadata error. If ReferenceDataSheet is not empty, ReferenceDataColumn remains fully optional in either direction: it may be left empty (no pending-column dependency), or set to a value that satisfies the ReferenceDataColumn check above. This check does not apply to REFERENCE or DUPLICATE2, where ReferenceDataColumn has its own independent requiredness rule regardless of ReferenceDataSheet. |
| CustomFunctionName             | Required (not empty) when ValidationType = CUSTOM or AI. Must reference an existing registered function in the function library. |
| Duplicate validation detection | No two Active = Yes rows may have an identical combination of: SheetName + ColumnName + ValidationType + CustomFunctionName + ReferenceDataSheet + ReferenceDataColumn. Empty cells count as the same value; names are compared per section 9. Example: two DUPLICATE2 rules on the same ColumnName with different ReferenceDataColumn values are not duplicates. |
| Type-specific metadata checks  | If the rule's ValidationType module declares an optional metadata-check function (section 2.6.1), it is called here and any returned error messages are added to the metadata validation result. |
| Function-specific metadata checks | If ValidationType = CUSTOM or AI, and the referenced function declares an optional metadata-check function (section 2.6.2), it is called here and any returned error messages are added to the metadata validation result, in addition to the REQUIRED_PARAMS check (section 7.2.1). |

### 8.6.4 AI Validation Gateway Readiness Check

This check runs only after all checks in 8.6.1–8.6.3 have passed, and only if at least one active ValidationRules row has ValidationType = AI. If there is no such row, the gateway is not called and does not need to be installed (section 3.4).

The validator calls the gateway's `ready()` (section 2.6.3). Processing terminates at this step, before any enrichment or validation runs, if:

- the AI Validation Gateway package is not installed — message: `AI Validation Gateway is not installed`;
- `ready()` answers "not ready" — message: `AI Validation Gateway is not ready: <reason>`;
- `ready()` raises an error — message: `AI Validation Gateway is not ready: <error text>`.

The message is handled like a metadata error (8.6): it is printed to the console and written to the Summary worksheet and the log file, and the output file is saved. What `ready()` checks — its settings file, the API key, a test request to the AI service — is the gateway's business.

## 8.7 Enrichment Execution

All enrichment rules execute before any validation rules. Enrichments are processed in ascending SequenceNum order.

### 8.7.1 Generated Columns

Each enrichment rule creates one new column in the target worksheet. Generated columns are:

- Appended after the last non-empty column in the worksheet

- Added in enrichment execution order (left to right)

- Permanently retained in the output workbook and visible to the user

- Available to all subsequent validation rules that reference them

- Filled with the rule's Color (both header and data cells) if Color is not empty; left with no fill if Color is empty

Temporary columns are not supported. All generated columns appear in the output workbook.

### 8.7.2 Enrichment Function Output

An enrichment function must return a list of values with exactly the same number of elements as there are data rows in the target worksheet. If the returned list size does not match, this is treated as a runtime failure (see section 8.7.3).

The values are written as plain cell values. A text value that starts with `=`, `+`, `-` or `@` is written as text, never as a formula. A missing value (NaN, NaT) is written as an empty cell.

### 8.7.3 Enrichment Runtime Failures

Enrichment rules are independent of each other — no enrichment-to-enrichment dependencies exist or are permitted by the metadata structure. If an enrichment function raises an unhandled exception or returns an invalid result:

- The target generated column is not created

- The enrichment is marked as failed

- All validation rules that reference the column this enrichment was intended to generate are skipped

- The failure is written to the terminal, Summary worksheet, and log file

- Processing continues with the next enrichment rule

## 8.8 Validation Execution

Validation rules are processed in ascending SequenceNum order. For each active validation rule, the engine looks up the rule's `ValidationType` in the Validation Type Registry (section 2.6.1) and delegates execution to that type's module — the engine itself contains no type-specific logic. Execution then consists of two steps:

1.  The resolved validation type module evaluates the business data according to the rule definition (for `ValidationType = CUSTOM` or `AI`, this module in turn looks up `CustomFunctionName` in the Function Registry and calls it, per section 2.6.2)
2.  Apply the Issues Worksheet Population Algorithm to the results

### 8.8.1 Issues Worksheet Population Algorithm

The Issues worksheet is populated during validation execution, not as a separate post-processing step. For each validation rule, a single combined module handles both cell highlighting and Issues row generation. This module is called once per validation rule, immediately after the rule function returns its results.

The combined module performs the following steps:

1.  Iterate over all rows in the validation result set.
2.  For each row where the result is False (validation failed): highlight the target cell in the business data worksheet using the Color defined in the validation rule.
3.  For the same failed row: append one new row to the Issues worksheet.

The highlights and Issues rows of a rule are collected first and written only when the rule ends `executed` or `partial`. If the rule ends `failed`, everything collected for it is discarded: no Issues rows and no highlighted cells (8.8.2).

In an AI rule that ends `partial` (section 6.8), a row whose result is `None` is handled like a `False` row: its cell is highlighted and an Issues row is added, with the comment `Not checked: <reason>`.

|                   |                                       |                                                                                                                       |
|-------------------|---------------------------------------|-----------------------------------------------------------------------------------------------------------------------|
| **Issues Column** | **Source**                            | **Value**                                                                                                             |
| IssueNum          | Auto-counter                          | Next sequential integer, incremented for each issue row added                                                         |
| SheetName         | ValidationRules                       | SheetName from the current validation rule                                                                            |
| ColumnName        | ValidationRules                       | ColumnName from the current validation rule                                                                           |
| RowNumber         | Business data                         | Excel row number in the source worksheet (the header is row 1)                                                        |
| CellContent       | Business data                         | Current value of the target cell in the failed row                                                                    |
| RuleCode          | ValidationRules                       | RuleCode from the current validation rule                                                                             |
| RuleName          | ValidationRules                       | RuleName from the current validation rule                                                                             |
| Severity          | ValidationRules                       | Severity from the current validation rule                                                                             |
| Comment           | AI function or custom function result | Comment text returned by an AI validation or a custom validation function. For a row the AI did not check: `Not checked: <reason>`, built by the validator from the reason the function returned. Empty if the function returned no comment. |

The same business data cell may appear in multiple Issues rows if more than one validation rule flagged it. Each violation generates its own independent Issues row with its own IssueNum. If multiple rules flag the same cell with different colors, the last applied color takes effect.

Issues rows are written in the order validation rules execute (ascending SequenceNum). No sorting or grouping is applied. IssueNum reflects insertion order. The Issues worksheet header row is created once before validation execution begins.

### 8.8.2 Validation Runtime Failures

Validation rules are independent of each other — no validation-to-validation dependencies exist. If a validation function raises an unhandled exception, or a CUSTOM or AI function returns a result list whose length differs from the number of data rows in the target worksheet (section 7.2.2), or a function returns a result value that section 7.2.2 does not allow (for example `None` where it is not allowed, or the text `"False"`), or an AI rule fails for one of the reasons in section 6.8 (no row sent to the AI got a verdict, the gateway broke its contract, or AI is unavailable for the rest of the run):

- The validation is marked as failed

- No issues are recorded and no cells are highlighted for this rule, even for rows the rule had already found before it failed (8.8.1)

- The failure is written to the terminal, Summary worksheet, and log file

- Processing continues with the next validation rule

**AI rules:** an AI rule can also end `partial` (section 6.8). This is not a runtime failure: issues are recorded both for failed rows and for rows the AI did not check.

### 8.8.3 Dependency Skip Chain

The only cross-phase dependency supported is: a validation rule referencing a column generated by an enrichment rule. If that enrichment failed at runtime, all dependent validation rules are skipped automatically. Skip events are written to the terminal, Summary worksheet, and log file with the failed enrichment identified as the cause.

## 8.9 Issues Worksheet Formatting

After all validation rules have executed, auto-filter and auto-width are applied to all columns of the Issues worksheet.

## 8.10 Summary Worksheet Generation

The Summary worksheet is generated after Issues formatting completes. It provides high-level statistics for the entire processing run.

|                       |                                                                                                                                                                                                                   |
|-----------------------|-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| **Section**           | **Contents**                                                                                                                                                                                                      |
| Run information       | Execution timestamp, input file name, output file name (file names only, no folder path)                                                                                                                          |
| Worksheet statistics  | One row per worksheet referenced by an active rule — as SheetName in either rules worksheet, or as ReferenceDataSheet in ValidationRules — including imported external file worksheets, with the number of data rows in each (header row excluded). A referenced worksheet that does not exist in the output workbook (for example, after a failed external file import) is not listed; the failure is shown under External files. |
| Enrichment statistics | One row per enrichment rule showing RuleCode, RuleName, and execution status (executed / skipped / failed). Total row at the bottom with counts for each status.                                                  |
| Validation statistics | One row per validation rule showing RuleCode, RuleName, execution status (executed / skipped / failed / partial), and issue count for that rule. `partial` applies only to AI validation rules where some rows got no verdict from the AI (section 6.8); for such a rule, the row also shows how many rows were not checked. Total row at the bottom with counts for each status and total issue count. |
| Issue statistics      | One row per validation rule showing RuleCode, RuleName, count by severity (Error / Warning), and count by worksheet. Total row at the bottom with overall counts.                                                 |
| External files        | Successfully loaded files, failed files, and (if ImportSpec is present) count of cell-level conversion warnings per file                                                                                          |

All issue counts — in every table above and in the console's final line — count the same Issues rows, so they always agree. A `failed` rule has no Issues rows (8.8.2). Sheet and column names are matched case-insensitively (section 9), so a rule that writes `items` / `itemid` is counted under `Items` / `ItemId`.

## 8.11 Logging

### 8.11.1 Console Output

The console displays processing progress at each major step, validation messages, runtime warnings, and runtime failures. All messages displayed on the console are also written to the log file — with one narrow exception during Step 1, before the log file's location is known; see 8.11.2.

### 8.11.2 Log File

The log file contains full technical detail including stack traces for runtime failures, dependency skip chains, skipped rule lists, external file loading results, and AI rule results (rows not checked and their reasons, the AI-unavailable message). The log file path is defined in the YAML configuration.

Because the log file path is itself part of the configuration, no log file exists yet while Step 1 (8.1) — reading and validating configuration — is in progress. During this window, all output is shown live on console and simultaneously held in memory at the same level of detail the log file would otherwise show, rather than written to a file (there is none yet to write to).

- If configuration loads successfully: everything logged since process start — not only from this point forward — is written into the now-known log file before processing continues. The log file therefore ends up complete, with no gap. Logging then continues to both console and the log file for the remainder of the run (8.11.1).
- If configuration fails to load: the termination error is shown on console only. Nothing from Step 1, including that error, is persisted to a log file, because no log file destination was ever established for this run.

## 8.12 Unexpected Errors

An unexpected error is an error in Steps 4–11 that the sections above do not handle (for example a bug in the tool, or running out of memory). When one happens:

- the error and its full traceback are written to the log file, and the error is shown on the console;
- a Summary worksheet is written that says `RUN FAILED at Step N: <error text>` (the error text is cut to about 300 characters);
- the output file is saved, and the program ends with exit code 1.

If saving the output file also fails, this is logged too, and the program still ends with exit code 1. A run that ends this way never leaves a file that looks like a finished result.

# 9. Case Sensitivity Rules

The framework default is **case-insensitive** for all data value comparisons. The only exception is RuleCode, which is an identifier (analogous to a variable name) and is therefore case-sensitive.

|                                            |                                       |
|---------------------------------------------|-----------------------------------------|
| **Element**                                  | **Case Sensitivity**                    |
| RuleCode values                              | Case-sensitive (identifiers)            |
| Worksheet names                              | Case-insensitive                        |
| Column names                                 | Case-insensitive                        |
| Function names                               | Case-insensitive                        |
| SheetName values in ExternalFiles            | Case-insensitive                        |
| ColumnName values in ImportSpec               | Case-insensitive                        |
| Standard (non-CUSTOM) validation execution   | Case-insensitive — framework default    |
| Built-in function execution                  | Case-insensitive — framework default    |
| Default for custom function execution        | Case-insensitive — framework default. Custom functions may implement different behavior internally if their business logic requires it, but should document any deviation. |

For all case-insensitive comparisons, leading/trailing whitespace is also trimmed before comparison.

**Numbers in comparisons.** REFERENCE, DUPLICATE and DUPLICATE2 compare values as text. Before the comparison, a whole number stored as a decimal is written without the decimal part, so `1001`, `1001.0` and the text `"1001"` are the same value. Other numbers are compared as written (`1001.5`).

# 10. Out of Scope for V2

- Graphical user interface

- Web interface

- Direct ERP system connectivity

- AI enrichment (AI validations only in V2)

- Parallel or multi-threaded processing

- Partial worksheet execution or row filtering

- Metadata-level conditional logic engine

- Automatic dependency declaration — all dependencies are inferred from metadata structure

# Appendix A: Validation Type Quick Reference

| **ValidationType** | **Built-in Logic** | **Requires CustomFunctionName** | **Requires ReferenceDataSheet** | **Requires ReferenceDataColumn** | **Requires AI Config**                                          |
|--------------------|--------------|---------------------------------|---------------------------------|----------------------------------|-----------------------------------------------------------------|
| EMPTY              | Yes          | No                              | No                              | No                               | No                                                              |
| NULL               | Yes          | No                              | No                              | No                               | No                                                              |
| DUPLICATE          | Yes          | No                              | No                              | No                               | No                                                              |
| DUPLICATE2         | Yes          | No                              | No                              | Yes — second column on same sheet| No                                                              |
| FORMAT             | Yes          | No                              | No                              | No                               | No                                                              |
| REFERENCE          | Yes          | No                              | Yes                             | Yes                              | No                                                              |
| CUSTOM             | No           | Yes                             | Optional                        | Optional                         | No                                                              |
| AI                 | No           | Yes | Optional — failed-import protection switch only, no lookup (6.8) | Optional — pending-enrichment-column flag only, no lookup (6.8) | No config.yaml keys. The AI Validation Gateway must be installed and ready (2.6.3, 8.6.4) |
| DATE               | Yes          | No                              | No                              | No                               | No — date_validation block in config.yaml is optional; requires the cell to be a native Excel date value |
| NUMERIC            | Yes          | No                              | No                              | No                               | No — numeric_validation block in config.yaml is optional; requires the cell to be a native Excel numeric value |
| INTEGER            | Yes          | No                              | No                              | No                               | No — numeric_validation block in config.yaml is optional (shared with NUMERIC); requires the cell to be a native Excel numeric value |

# Appendix B: Stock Balance Dimension Validation

## B.1 Purpose

This is a predefined custom function included in the V2 distribution. It validates stock balance records against configurable dimension policies — the required, forbidden, and quantity-restricted attributes each stock record must carry before ERP import. It is registered as a standard custom function and is available for use, but not mandatory.

## B.2 Business Problem

When loading opening stock balances into an ERP system, each stock record must provide exactly the dimension values its governing policy requires. Missing required dimensions cause import errors. Unexpected dimension values cause loss of dimension information during import. This function catches both categories before import, and also validates quantity restrictions defined per policy where applicable.

A stock record's governing policy can be driven by different combinations of business entities depending on the ERP and the client's configuration — by the item alone, by the item together with the warehouse, or by other combinations. This function's key-composition mechanism (B.3) is configurable enough to express any of these.

## B.3 Design Overview

This function is invoked like any other custom validation function: through a ValidationRules row with `ValidationType = CUSTOM` and `CustomFunctionName = dimpolicyvalidation`. The sheet holding the stock balance records is the sheet named in that row's `SheetName` field — the same mechanical role `SheetName` plays for every other validation type. The function's own parameters, described below, are configured separately in config.yaml, under `custom_functions.dimpolicyvalidation`.

The dimension policy lookup key is composed from one or more **lookup blocks**, defined in the `policy_key_lookups` parameter. Each block specifies: a Stock Balance column whose value drives a lookup, the reference sheet and column to match it against, and one or more attribute columns to pull from the matched reference row.

All attribute values from all blocks, taken in list order (block order, then within-block column order), are concatenated with `dim_policy_key_delimiter` to form the final composed key. Example configuration shapes:

|                              |                                                                                                            |
|------------------------------|------------------------------------------------------------------------------------------------------------|
| **Policy driven by**         | **Configuration shape**                                                                                    |
| Item alone                   | One block: Item ID → Item Master → one or more key columns                                                 |
| Item and warehouse together  | Two blocks: Item ID → Item Master → key column(s); Warehouse ID → Warehouse Master → key column(s)          |
| Any other combination        | Any number of blocks, each pulling any number of key columns                                                |

Once the composed key is built, the function looks it up in the Dim Policy sheet to find the one governing policy row (B.6). That row's mapped columns are then checked, one by one, against the corresponding cells on the Stock Balance row: each mapped dimension must be present or absent depending on whether its Dim Policy value is Yes or No, and if the policy row specifies a quantity restriction, the stock quantity must match it. The full step-by-step procedure is in B.7.

## B.4 YAML Configuration Parameters

All parameters below are configured under `custom_functions.dimpolicyvalidation` in config.yaml.

**`policy_key_lookups`** — a list of one or more lookup blocks. Each block builds one segment of the composed policy key, and blocks are combined in list order (B.3). Each block contains:

- **`source_column`** — the Stock Balance column whose value drives this block's lookup
- **`reference_sheet`** — the sheet to look up that value in (nested under this block, describes where to search for the value read from `source_column`)
- **`reference_key_column`** — the column on `reference_sheet` to match against (nested under this block, together with `reference_sheet` these two fields locate the matching row)
- **`policy_key_columns`** — an ordered list of one or more column names on that same `reference_sheet`; once the matching row is found (via `reference_key_column`), these are the column(s) whose values are pulled from it into the composed key, in list order

In short: within each block, `source_column` says which stock value to look up; `reference_sheet` + `reference_key_column` say where and how to look it up; `policy_key_columns` says what to extract once found.

Top-level (scalar) parameters, alongside `policy_key_lookups`:

|                                       |                                                                                                                                    |
|----------------------------------------|--------------------------------------------------------------------------------------------------------------------------------------|
| **Field**                              | **Role**                                                                                                                              |
| dim_policy_key_delimiter               | Separator used when concatenating all key components across all blocks, in the order described above. Optional; default is empty string. |
| dim_policy_sheet                       | Sheet holding the dimension policy table                                                                                             |
| dim_policy_key_column                  | Column on `dim_policy_sheet` holding the composed policy key, to be matched against the key built in B.3                            |
| stock_to_dim_policy_columns_mapping    | Mapping of Stock Balance column names to Dim Policy column names, for the Yes/No required/forbidden check (B.7, step 4)             |
| stock_quantity_column                  | Column on Stock Balance holding the quantity to check against the policy's Quantity Restriction (B.7, step 5)                       |

## B.5 Config Validation

### B.5.1 Config Schema Validation (structural — checked at config load time, before any file is touched)

|      |                                                                                                     |
|------|-------------------------------------------------------------------------------------------------------|
| **#**| **Check**                                                                                              |
| A.1  | `policy_key_lookups` is present and is a non-empty list                                               |
| A.2  | Every block has all four required keys: `source_column`, `reference_sheet`, `reference_key_column`, `policy_key_columns` |
| A.3  | `policy_key_columns` in every block is a non-empty list (at least one entry)                          |
| A.4  | `dim_policy_sheet` and `dim_policy_key_column` are present and non-empty strings                      |
| A.5  | `stock_to_dim_policy_columns_mapping` is present and is a non-empty mapping                           |
| A.6  | `stock_quantity_column` is present and non-empty                                                      |
| A.7  | `dim_policy_key_delimiter` — optional; if absent, defaults to empty string                            |

All schema errors found are collected and reported together, not stopped at the first one, per the framework's standard config-validation behavior (section 8.1/8.6). Processing terminates before any row is touched if any error is found.

### B.5.2 Cross-Reference Validation (checked once at load time, against the actual workbook — before row-by-row processing begins)

|      |                                                                                                     |
|------|-------------------------------------------------------------------------------------------------------|
| **#**| **Check**                                                                                              |
| B.1  | Each `source_column` exists as a column on the Stock Balance sheet                                    |
| B.2  | Each `reference_sheet` exists (worksheet or registered external file)                                 |
| B.3  | Each `reference_key_column` exists as a column on its corresponding `reference_sheet`                 |
| B.4  | Every column named in `policy_key_columns` exists as a column on that same `reference_sheet`          |
| B.5  | `dim_policy_sheet` exists                                                                              |
| B.6  | `dim_policy_key_column` exists as a column on `dim_policy_sheet`                                      |
| B.7  | Every key and value in `stock_to_dim_policy_columns_mapping` exists as a column on the Stock Balance sheet and `dim_policy_sheet` respectively |
| B.8  | `stock_quantity_column` exists as a column on the Stock Balance sheet                                 |

Same collect-and-report-together, hard-stop-before-processing behavior as schema validation.

### B.5.3 Data Integrity Validation (checked once, against the loaded reference data — not per stock row)

|      |                                            |                                                                              |
|------|--------------------------------------------|--------------------------------------------------------------------------------|
| **#**| **Check**                                  | **Why**                                                                         |
| C.1  | No duplicate values in `dim_policy_key_column` on `dim_policy_sheet` | A duplicate composed key makes policy lookup ambiguous            |
| C.2  | Every cell in the mapped dimension columns on `dim_policy_sheet` contains only `Yes` or `No` | Anything else is unparseable by the row-level Yes/No check |
| C.3  | `Quantity Restriction` column values, where non-empty, are numeric | Feeds a numeric comparison per row                          |

C.1 is a hard stop, same as schema and cross-reference validation — a duplicate policy key is a corrupted lookup table, not a row-level ambiguity.

### B.5.4 Delimiter Selection — Consultant Responsibility

The Dim Policy sheet and its composed-key column are authored manually by the consultant setting up the migration. The chosen delimiter must not collide with the actual data feeding the key — if a delimiter character can appear inside a key-component value, differently-composed keys can concatenate into the same string and silently resolve to the wrong policy. Avoiding this is the consultant's responsibility when authoring the Dim Policy sheet and choosing a delimiter; the tool does not scan for this at runtime.

## B.6 Dim Policy Sheet Structure

The Dim Policy sheet must contain at minimum the following columns:

|                          |                                                                                                                             |
|--------------------------|---------------------------------------------------------------------------------------------------------------------------|
| **Column**               | **Description**                                                                                                           |
| Dim Policy Key Column    | Policy lookup key — must match the composed key built per B.3/B.7. Column name is defined in `dim_policy_key_column`.     |
| Mapped dimension columns | One column per mapped dimension. Each cell contains Yes or No. Column names are defined in `stock_to_dim_policy_columns_mapping` values. |
| Quantity Restriction     | Optional numeric column. If a cell is not empty, the stock quantity for rows matching this policy must equal this value. |

## B.7 Logic Chain

For each row on the Stock Balance sheet, the function executes the following steps in order:

**Step 1 — Build the composed key.**

For each block in `policy_key_lookups`, in list order:

&nbsp;&nbsp;a. Read the value of `source_column` on the current row. If this value is empty (per section 2.5.2/6.1), the row is skipped entirely — it passes this validation without producing an issue. A separate EMPTY rule should be used on that column if empty values need to be flagged in their own right.

&nbsp;&nbsp;b. Look up that value in `reference_sheet`, matching `reference_key_column`. If no matching row is found, the row fails this validation, with a message naming the block's source column and reference sheet (B.8).

&nbsp;&nbsp;c. Otherwise, read the value of each column listed in `policy_key_columns` from the matched row, in list order, and append them to the growing sequence of key components.

**Step 2 — Compose the final key**, by concatenating all key components collected across all blocks — in block order, then within-block order — using `dim_policy_key_delimiter`.

**Step 3 — Look up the composed key** in `dim_policy_sheet` (`dim_policy_key_column`). If no matching row is found, the row fails this validation (B.8).

**Step 4 — Check the mapped dimension columns.** For each pair in `stock_to_dim_policy_columns_mapping`, read the Yes/No value in the corresponding Dim Policy column on the matched policy row:

- **Yes** → the mapped cell on the Stock Balance row must be **not empty**
- **No** → the mapped cell on the Stock Balance row must be **empty**

Any mismatch adds a failure message for that specific column (B.8); the check continues across all mapped columns rather than stopping at the first mismatch.

**Step 5 — Check the quantity restriction.** Read the `Quantity Restriction` value on the matched policy row — this column is numeric and optional, so an empty value means no restriction applies and this step is skipped. If not empty, the cell in `stock_quantity_column` on the Stock Balance row must equal this value; a mismatch adds a failure message (B.8).

**Step 6 — Report.** If the row failed at step 1b or step 3, that single failure message is written to the Comment column in the Issues worksheet, and steps 4–5 are not evaluated for that row. Otherwise, any failure messages accumulated across steps 4 and 5 are written together to the Comment column, semicolon-separated.

## B.8 Validation Result Messages

- '\[source_column\] value \[value\] not found in \[reference_sheet\] — dimension policy cannot be determined'

- 'Dimension policy key \[key\] not found in Dim Policy sheet'

- 'Dimension column \[Stock Column Name\] is required by policy \[policy key\] but is empty'

- 'Dimension column \[Stock Column Name\] must be absent for policy \[policy key\] but value \[value\] is present'

- 'Quantity restriction for policy \[policy key\] requires \[N\] but found \[M\] in column \[Stock Quantity Column\]'

# Appendix C: AI Item/Category Fit Validation

## C.1 Purpose

This is a predefined custom function included in the V2 distribution, registered as a standard AI-flavored custom function (`ValidationType = AI`, `CustomFunctionName = ai_itemcategoryfit`). It judges whether an item's name is semantically relevant to the category it's assigned to, using an AI model. It is available for use — but not mandatory — and serves as the reference example for writing other AI-flavored validation functions, per section 6.8.

The function never talks to the AI service itself. It prepares the rows and the prompt; the validator passes them to the AI Validation Gateway (section 2.6.3), which does the rest (section 6.8). Which AI service and model are used is set in the gateway, not here.

## C.2 Business Problem

Item master data is often maintained by many different people over time, and category assignment is sometimes done quickly or inconsistently — an item can end up filed under a category that doesn't actually describe it. Rule-based validation types (REFERENCE, DUPLICATE, etc.) can only confirm a Category ID exists; they cannot judge whether the assignment actually makes sense. This function uses an AI model to make that semantic judgment and flag likely misclassifications for human review, without blocking the migration outright — it reports at Warning severity, not Error.

## C.3 Field Roles

Two completely independent layers of information are in play here, and neither one substitutes for the other:

**On the ValidationRules row — purely mechanical, no data-gathering role:**

| Field | Role | In this example |
|---|---|---|
| `SheetName` | Which sheet the engine iterates, giving the function its row data (`context["worksheet_data"]`, same as CUSTOM, section 6.7) | ItemData |
| `ColumnName` | The **highlighted cell** on a flagged row — always `ColumnName`, exactly as for every other validation type, with no exception for AI | CategoryId — **not** Item Name, even though Item Name is the text actually being judged |
| `ReferenceDataSheet` | Optional. An opt-in switch for `failed_sheets` protection only (section 6.8) — no lookup role | CategoryMaster |
| `ReferenceDataColumn` | Optional. Flags a pending-enrichment-column dependency only (section 6.8) — no lookup role | (empty — Category Description already exists, nothing pending) |

**In `custom_functions.ai_itemcategoryfit` — everything the function actually needs to gather and compare data, fully self-contained:**

| Parameter | Role | In this example |
|---|---|---|
| `source_sheet` | Sheet the function reads its source text from | ItemData |
| `source_key_column` | Join key on the source side | CategoryId |
| `source_text_column` | Column holding the text to evaluate | Item Name |
| `reference_sheet` | Sheet the function reads its reference text from | CategoryMaster |
| `reference_key_column` | Join key on the reference side | CategoryId |
| `reference_text_column` | Column holding the text to compare against | Category Description |

**One hard constraint, not just a convention:** `source_sheet` **must** match `SheetName` exactly. `SheetName` is what the framework already loads into `context["worksheet_data"]`, and CUSTOM's existing dispatch mechanism (section 6.7) maps a function's returned per-row results back to that data *positionally* — row 1 of the response to row 1 of `context["worksheet_data"]`, and so on. If `source_sheet` named a different sheet, the function would need to discard the data it was already handed and reload something else independently, and the positional mapping back to `SheetName`'s rows would no longer correspond to anything meaningful. `source_key_column`, by contrast, has no such constraint — it doesn't need to relate to `ColumnName` at all, since `ColumnName` is purely a highlight target and never participates in the function's own lookup logic.

`reference_sheet` has a softer version of the same concern: it isn't positionally mapped the way `source_sheet` is (reference rows are found by key lookup, not by row order), so it *can* technically differ from `ReferenceDataSheet` without breaking anything mechanically — but if it does, `ReferenceDataSheet`'s `failed_sheets` protection would be protecting the wrong sheet, which defeats its purpose. In practice, keep them matching.

## C.4 Logic Chain

For each active row on `SheetName` (ItemData):

1.  If `source_key_column`'s value (CategoryId) is empty, the row is skipped — it passes without producing an issue. A separate EMPTY rule should be used if empty CategoryId values need to be flagged.
2.  The CategoryId is looked up in `reference_sheet` (CategoryMaster), matching `reference_key_column`. **If not found, the row is skipped** — it passes without producing an issue. A separate REFERENCE rule should be used if invalid CategoryId values need to be flagged; this function's only concern is relevance, not existence.
3.  The function reads the text in `source_text_column` on the primary row, and the text in `reference_text_column` on the matched reference row.
4.  For every row that passed steps 1–2, the function prepares its row number and two values, each with its column name: the item text (`source_text_column`) and the assigned category text (`reference_text_column`).
5.  The function builds the prompt: the `prompt` parameter (C.5), followed by the **full list of `reference_text_column` values across every row of `reference_sheet`** (Category Description only — `reference_key_column`/Category ID values are never sent). This gives the AI the complete set of real categories to recommend from when it judges that a row's assigned category doesn't fit, rather than only the one category already assigned to that row.
6.  All rows prepared in step 4 are sent for the AI check in one call, together with the prompt. They go to the AI Validation Gateway, and the answer is checked before it is used (section 6.8).
7.  Rows returned as `failed` fail with the severity configured on the rule (Warning, in the reference example); the AI's comment text — including any recommended category, in the AI's own words — is written to the Comment column in the Issues worksheet exactly as returned, with no verification against the real category list (the same plain pass-through every other validation type already uses for its own comment/message text). `ColumnName`'s cell (CategoryId on ItemData, per C.3 — never `source_text_column`'s cell) is highlighted.
8.  Rows returned as `not checked`, and the rule status (`executed` / `partial` / `failed`), are handled as described in section 6.8 — nothing specific to this function.

**Prompt requirement:** the `prompt` parameter must explicitly instruct the AI to (a) use a category's exact name as given in the supplied list when recommending it, so the comment stays grounded in real categories even without code-level verification, and (b) say so plainly if it judges that *no* category in the supplied list fits the item at all, rather than forcing a recommendation from a list that doesn't actually contain a good match. See C.5 for the reference example's exact wording.

## C.5 YAML Configuration Parameters

|                        |                                                                                          |
|------------------------|------------------------------------------------------------------------------------------|
| **Parameter**          | **Description**                                                                          |
| prompt                 | Natural-language instruction describing what the AI should judge for each row.           |
| source_sheet           | Must match SheetName on the ValidationRules row exactly (see C.3 — this is a hard requirement, not a convention). |
| source_key_column      | Join key column on source_sheet. Independent of ColumnName — no relationship required.   |
| source_text_column     | Column on source_sheet holding the text to evaluate.                                     |
| reference_sheet        | Sheet holding the reference data. Should match ReferenceDataSheet if that's set, so its failed-import protection actually covers the sheet in use (see C.3). |
| reference_key_column   | Join key column on reference_sheet.                                                       |
| reference_text_column  | Column on reference_sheet holding the text to compare against. Also the source of the full category list added to the prompt (C.4, step 5), across every row of reference_sheet, not just matched rows. |

## C.6 Validation Result Messages

- The AI's own returned comment text, written verbatim to the Comment column, for rows returned as `failed` only — no verification or matching against the real category list, per C.4. Typical examples, depending on what the AI decides:
  - A recommendation: *"Item name doesn't match Widgets — closer to Fasteners."*
  - No fit found in the supplied list at all: *"Item name doesn't match Widgets, and no category in the supplied list looks like a good fit either."*

- For rows the AI did not check: `Not checked: <reason>` (section 6.8).

- If the rule fails: standard runtime failure handling and message per section 8.8.2, not a custom message specific to this function.

# Appendix D: Example YAML Configuration

The following example shows a complete configuration for the Stock Balance Dimension Validation scenario, using an item+warehouse policy (B.3) — the shape needed by ERPs such as SAP or Infor LN, where dimension control isn't a pure item attribute:

```yaml
# --- Framework (mandatory) ---
input_file: data/stock_migration.xlsx
output_file: data/stock_migration_checked.xlsx
log_file: logs/run_20260501.log
custom_functions_directory: functions/

# --- Formatting (optional) ---
format_special_chars: "!@#$%^&*()"
predefined_colors:
  PURPLE: "#7030A0"
  TEAL: "#008080"

# --- Custom Functions (optional) ---
custom_functions:
  dimpolicyvalidation:
    policy_key_lookups:
      - source_column: Item ID
        reference_sheet: ItemsMaster
        reference_key_column: Item ID
        policy_key_columns:
          - Tracking Numbers
      - source_column: Warehouse ID
        reference_sheet: WarehousesMaster
        reference_key_column: Warehouse ID
        policy_key_columns:
          - Location Control
    dim_policy_key_delimiter: "|"
    dim_policy_sheet: DimPolicy
    dim_policy_key_column: DimPolicySetUp
    stock_to_dim_policy_columns_mapping:
      Lot Number: Lot Number
      Serial Number: Serial Number
      Location ID: Location ID
    stock_quantity_column: On-Hand
  ai_itemcategoryfit:
    prompt: "Evaluate whether the item name is relevant to the assigned
      category description. If not, recommend a better-fitting category
      from the supplied category list, using its name exactly as given
      in that list. If no category in the supplied list fits the item
      at all, say so directly rather than forcing a recommendation from
      the list."
    source_sheet: ItemData
    source_key_column: CategoryId
    source_text_column: "Item Name"
    reference_sheet: CategoryMaster
    reference_key_column: CategoryId
    reference_text_column: "Category Description"
```

See Appendix C for the full worked example of this function — logic chain, business rationale, and configuration reference.

The `ai_itemcategoryfit` function above pairs with a ValidationRules row like:

```
SheetName=ItemData, ColumnName=CategoryId,
ReferenceDataSheet=CategoryMaster, ReferenceDataColumn=(empty),
ValidationType=AI, CustomFunctionName=ai_itemcategoryfit,
Severity=Warning
```

`ReferenceDataColumn` is empty here because Category Description already exists — there's no pending enrichment dependency to flag. `ReferenceDataSheet` is set purely to give this rule failed-import skip protection for CategoryMaster; the function's own `reference_sheet`/`reference_key_column`/`reference_text_column` above are what it actually uses to gather data.

A pure item-level policy (the AX/D365 shape, B.3) needs only a single lookup block, pulling multiple columns from Item Master instead of combining two sheets:

```yaml
custom_functions:
  dimpolicyvalidation:
    policy_key_lookups:
      - source_column: Item ID
        reference_sheet: ItemsMaster
        reference_key_column: Item ID
        policy_key_columns:
          - Tracking Group
          - Storage Group
    dim_policy_key_delimiter: "|"
    dim_policy_sheet: DimPolicy
    dim_policy_key_column: DimPolicySetUp
    stock_to_dim_policy_columns_mapping:
      Lot Number: Lot Number
      Serial Number: Serial Number
      Location ID: Location ID
    stock_quantity_column: On-Hand
```

Both examples share identical Stock Balance and Dim Policy sheet/column naming — only the shape of `policy_key_lookups` differs, per the mechanism described in B.3.

# Appendix E: Glossary

|                      |                                                                                                                                                  |
|----------------------|--------------------------------------------------------------------------------------------------------------------------------------------------|
| **Term**             | **Definition**                                                                                                                                   |
| Active rule          | A rule row where Active = Yes                                                                                                                    |
| AI Validation Gateway | Separate library that sends AI requests for AI validation rules. Not part of the validator and not shipped with it (section 2.6.3). |
| DimSetUp             | Worksheet defining mandatory dimension profiles per policy key                                                                                   |
| Enrichment           | The process of generating new derived columns in the workbook                                                                                    |
| Generated column     | A column created by an enrichment function; not present in the original input                                                                    |
| Item Master          | Worksheet or external file containing item definitions including dimension policy                                                                |
| Metadata             | Rules and configuration stored within the workbook that control processing                                                                       |
| Runtime failure      | An unexpected error during function execution — distinct from a data validation issue                                                            |
| Severity             | Classification of a validation issue: Error (blocking) or Warning (advisory)                                                                     |
| SheetName (external) | The name assigned to an external file dataset. Used to reference it in rules and becomes the worksheet name in the output workbook after import. |
| Stock Balance        | Worksheet containing opening inventory quantities to be loaded into the ERP system                                                               |
| ValidationType       | The category of built-in or custom validation logic to apply to a column                                                                         |
| Validator            | The ERP Migration Data Validator itself — this tool. The word is used mainly to tell it apart from the AI Validation Gateway (section 2.6.3). |
