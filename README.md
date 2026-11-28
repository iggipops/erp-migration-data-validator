# ERP Migration Data Validator

A metadata-driven validation and enrichment tool for Excel master and transactional data, run at the final checkpoint before ERP import.

## What it does

The tool reads an Excel workbook containing your business data alongside metadata rules that define what "valid" means for that data. It runs enrichment functions to generate derived columns, then runs validation rules to check data quality — flagging issues with cell-level highlighting and a Summary worksheet, so problems are visible and traceable before the data ever reaches the ERP system.

Built-in validation types include EMPTY, NULL, DUPLICATE, DUPLICATE2, FORMAT, REFERENCE, DATE, NUMERIC, and INTEGER checks, CUSTOM for your own validation functions, plus an AI-assisted validation type for judgment calls — like flagging an item that looks miscategorized — that plain rule matching can't catch. A ready-to-use AI validation function (`ai_itemcategoryfit`) ships with the tool — usable as-is once an AI Validation Gateway is installed (see [AI validation](#ai-validation) below), and also the reference implementation to follow when writing your own AI-flavored validation functions. Custom, project-specific validation and enrichment functions can be added through an extensibility framework, including a predefined dimension-policy validator covering common ERP dimensional control patterns (SAP, Infor LN, Dynamics AX/D365 style key structures).

## What it does not do

- Replicate ERP business logic
- Connect directly to ERP systems
- Perform data cleansing, transformation, or general ETL
- Act as a workflow or BPM engine

This tool sits at one specific point in a migration project: the last validation pass on Excel data before import, not a data preparation or transformation platform.

## Why on-site execution matters

The tool runs entirely on your own machine or infrastructure. No data is uploaded anywhere as part of core validation — input files, configuration, and results all stay local. This is intentional: it's built for engagements (particularly in European industrial environments) where client data cannot leave client infrastructure. The one exception is AI validation: an active AI rule sends only the columns it needs, through the AI Validation Gateway, to the AI service the gateway is set up for. Without active AI rules (switch a rule off with Active = No), everything stays fully local.

**Custom functions run as code.** Every `.py` file in the custom functions directory (`custom_functions_directory` in `config.yaml`) is loaded and run with the same rights as the tool itself. This is how custom functions work, not a bug: anyone who can add a file to that folder can make the tool do anything you can do. Protect the folder like the tool's own code, and put only files you trust there (Functional Specification, section 7.2.1).

## AI validation

AI validation rules (ValidationType `AI`) do not call an AI service directly. They go through a separate Python package, the **AI Validation Gateway**, installed in the same Python environment. The author's gateway is not public.

- Runs without active AI rules do not need the gateway at all.
- With active AI rules and no gateway, the run stops at start-up with "AI Validation Gateway is not installed".

To build your own gateway, see the contract in [etc/ai_validation_gateway_contract.md](etc/ai_validation_gateway_contract.md): two functions, `ready()` and `check(rows, prompt)`. You can give that document to a coding agent. The author's gateway keeps the API key in the environment variable `AI_GATEWAY_API_KEY`, never in a file.

## Installation

Requires Python 3.14 — the only version this has been tested against. Older versions may or may not work; none have been verified.

```bash
git clone https://github.com/iggipops/erp-migration-data-validator.git
cd erp-migration-data-validator
pip install -r requirements.txt
```

## Configuration

The tool is driven by a YAML configuration file. Two example configs are provided as starting points:

- `src/v2/config_universal.example.yaml` — general-purpose starting point
- `src/v2/config_ax.example.yaml` — geared toward Dynamics AX/D365-style dimension policy setups

Copy whichever fits your situation to `config.yaml` and adjust from there:

```bash
cp src/v2/config_universal.example.yaml src/v2/config.yaml
```

Edit `config.yaml` to point at your input workbook and output path, and to set up the custom and AI functions you use (`custom_functions`). AI service settings are not in `config.yaml`: they belong to the AI Validation Gateway. See the Functional Specification in `functional_spec/` for the full configuration reference.

The tool does not create its output directory automatically — make sure the folder set as `output_file`'s directory already exists before running, e.g.:

```bash
mkdir -p output/v2
```

## Usage

Run from the repository root, so that the paths you set in `config.yaml` (input workbook, output file, custom functions directory) resolve correctly:

```bash
python src/v2/erp_migration_data_validator.py
```

With no `--config` flag, the tool looks for `config.yaml` next to the script itself (`src/v2/config.yaml`) — which is exactly where the Configuration step above puts it, regardless of your current directory.

`--config` accepts a path to use a different config file instead, resolved relative to wherever you run the command from (not relative to the script) — for example `--config /path/to/other-config.yaml`.

The tool copies your input workbook to the configured output path, applies enrichments and validations in sequence, and writes the results back into that output file — the original input is never modified.

If the output file already exists, it is first renamed to `<name>.previous.xlsx` (an older `.previous` file is replaced), so a run that stops early never leaves an old result under the output name.

## Known limitations

- FunctionArguments: a comma or a semicolon cannot be used as a CONCATENATE separator, and unknown parameter names are ignored.
- Duplicate column headers in a sheet are not detected — keep headers unique.
- COUNTER4GROUP: column names and group values are case-sensitive.
- If a sheet that a CUSTOM function reads only through its configuration fails to import, the run stops at metadata validation.
- External sheet names are not checked against Excel's limits (31 characters, no `/ \ ? * [ ] :`, not Issues, Summary or a metadata sheet name).
- Duplicate keys in the reference sheets used by `dimpolicyvalidation` and `ai_itemcategoryfit` are not reported.
- The Summary shows that a rule failed or was skipped; the reason is in the log file.
- One parameter block per custom function, and one numeric range for all NUMERIC/INTEGER rules, per run.
- Relative paths are resolved from the folder you run the tool from.
- The output file is a copy of the input, so it keeps your metadata sheets, and FilePath values in ExternalFiles (also shown in the Summary) appear as entered. Use relative paths if the output is shared with people who organize and use their files in a different way.

## Documentation

The full behavior of the tool — every validation type, configuration field, and processing rule — is documented in the Functional Specification:

- [`functional_spec/`](functional_spec/) — the current version is the file with the highest version number; earlier versions are kept for reference

## License

Licensed under the [Apache License 2.0](LICENSE).

## About

Built and maintained by [Igor Gindin](https://github.com/iggipops) ([email](mailto:igbgindin@gmail.com)), an independent ERP migration consultant. This tool grew out of real client migration work and is shared publicly under Apache 2.0.
