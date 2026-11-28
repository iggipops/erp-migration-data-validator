"""
ERP Migration Data Validator V2
Entry point — executes the full processing sequence per spec section 8.
"""
import argparse
import sys
from datetime import datetime
from pathlib import Path

from __version__ import __version__


def parse_args() -> str:
    # FS 3.1: if --config is omitted, look for config.yaml next to the
    # executable itself, not in the current working directory.
    default_config = str(Path(__file__).resolve().parent / "config.yaml")
    parser = argparse.ArgumentParser(
        description="ERP Migration Data Validator V2"
    )
    parser.add_argument(
        "--config",
        default=default_config,
        help="Path to YAML configuration file (default: config.yaml in the executable's directory)"
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}"
    )
    return parser.parse_args().config


def main() -> int:
    """
    Full execution sequence. Steps 1-10 follow FS sections 8.1-8.10; console and log
    output use the same numbers.

    1  Load and validate technical configuration            (FS 8.1)
    2  Validate ExternalFiles and ImportSpec metadata        (FS 8.2)
    3  Copy input workbook to output path                    (FS 8.3)
    4  Build function registry and validation type registry (FS 8.4)
    5  Import external files as worksheets                  (FS 8.5)
    6  Validate ValidationRules and EnrichmentRules metadata (FS 8.6),
       then the AI Validation Gateway readiness check       (FS 8.6.4)
    7  Execute enrichments in SequenceNum order              (FS 8.7)
    8  Execute validations in SequenceNum order              (FS 8.8)
    9  Format Issues worksheet                               (FS 8.9)
    10 Generate Summary worksheet                            (FS 8.10)
    11 Save workbook and log completion
    """

    start_time = datetime.now()
    config_path = parse_args()

    # No log file path is known yet — it lives inside the config we're
    # about to read. Console-only logging until then; everything logged
    # in the meantime is buffered and replayed into the real log file
    # once config.log_file is known (FS 8.11.2).
    from utils.logger import setup_logger, get_logger
    bootstrap_logger = setup_logger()
    bootstrap_logger.info("=" * 60)
    bootstrap_logger.info(f"ERP Migration Data Validator V2 — starting (version {__version__})")
    bootstrap_logger.info(f"Config: {config_path}")

    # -----------------------------------------------------------------------
    # 1  Load and validate technical configuration (FS 8.1)
    # -----------------------------------------------------------------------
    bootstrap_logger.info("Step 1 — Loading and validating technical configuration")
    from config.config_loader import ConfigLoader
    try:
        config = ConfigLoader().load(config_path)
    except (FileNotFoundError, ValueError) as exc:
        bootstrap_logger.error(f"Configuration error: {exc}")
        print(f"\nConfiguration error:\n{exc}", file=sys.stderr)
        return 1

    # Re-setup logger with the correct log file from config — replays
    # everything buffered above into it first (FS 8.11.2).
    setup_logger(config.log_file)
    logger = get_logger()
    logger.info("  Configuration loaded successfully")

    # FS 8.1: rename an existing output file to .previous, so a run that
    # stops before the copy never leaves the old result under this name.
    from workbook.workbook_manager import WorkbookManager, retire_previous_output
    try:
        previous = retire_previous_output(config.output_file)
    except OSError as exc:
        logger.error(
            f"Cannot rename the existing output file '{config.output_file}' "
            f"(is it open in Excel?): {exc}"
        )
        return 1
    if previous is not None:
        logger.info(f"  Existing output file renamed to '{previous}'")

    # -----------------------------------------------------------------------
    # 2  ExternalFiles and ImportSpec metadata — structural checks (FS 8.2),
    #    before touching the filesystem (no copy, no import yet)
    # -----------------------------------------------------------------------
    from metadata.metadata_reader  import MetadataReader

    logger.info("Step 2 — Validating ExternalFiles and ImportSpec metadata (structural)")
    try:
        # We need to open the source workbook briefly to read ExternalFiles/ImportSpec
        from workbook.excel_utils import open_workbook
        source_wb      = open_workbook(config.input_file)
        reader_source  = MetadataReader(source_wb)
        external_files = reader_source.read_external_files()
        import_spec    = reader_source.read_import_spec()
        logger.info(
            f"  Found {len(external_files)} external file rule(s), "
            f"{len(import_spec)} ImportSpec rule(s)"
        )

        from metadata.preflight_validator import PreflightValidator
        preflight = PreflightValidator(source_wb, config)
        preflight_errors = preflight.validate()

        if preflight_errors:
            print(
                "\nExternalFiles/ImportSpec metadata errors:\n"
                + "\n".join(f"  - {e}" for e in preflight_errors),
                file=sys.stderr,
            )
            return 1

    except Exception as exc:
        logger.error(f"ExternalFiles/ImportSpec metadata read failed: {exc}", exc_info=True)
        return 1

    # -----------------------------------------------------------------------
    # 3  Copy input workbook to output path (FS 8.3)
    # -----------------------------------------------------------------------
    logger.info("Step 3 — Copying input workbook to output path")
    wb_manager = WorkbookManager(config)
    try:
        workbook = wb_manager.copy_and_open()
    except Exception as exc:
        logger.error(f"Failed to copy/open workbook: {exc}", exc_info=True)
        return 1

    # -----------------------------------------------------------------------
    # 4-11  Any unexpected error from here on (FS 8.12): log the traceback,
    #       write a "RUN FAILED" Summary, save, exit code 1.
    # -----------------------------------------------------------------------
    progress = {"step": 4}
    try:
        return _run_steps_4_to_11(
            config, wb_manager, workbook, external_files, import_spec,
            start_time, logger, progress,
        )
    except Exception as exc:
        return _report_run_failure(
            progress["step"], exc, workbook, wb_manager, config, start_time, logger
        )


def _report_run_failure(step, exc, workbook, wb_manager, config, start_time, logger) -> int:
    """FS 8.12: unexpected error in Steps 4-11."""
    error_text = f"{type(exc).__name__}: {exc}"
    if len(error_text) > 300:
        error_text = error_text[:297] + "..."
    message = f"RUN FAILED at Step {step}: {error_text}"
    logger.error(message, exc_info=exc)
    try:
        from output.summary_writer import SummaryWriter
        SummaryWriter(workbook, config, None).write_run_failed(message, start_time)
        wb_manager.save()
    except Exception as save_exc:
        logger.error(
            f"Could not save the output file after the failure: {save_exc}",
            exc_info=save_exc,
        )
    return 1


def _run_steps_4_to_11(
    config, wb_manager, workbook, external_files, import_spec,
    start_time, logger, progress,
) -> int:
    """Steps 4-11 of main(). progress["step"] is the step running now."""
    from metadata.metadata_reader import MetadataReader

    # -----------------------------------------------------------------------
    # 4  Build function registry and validation type registry (FS 8.4)
    # -----------------------------------------------------------------------
    progress["step"] = 4
    logger.info("Step 4 — Building function registry and validation type registry")

    from registry.function_registry import FunctionRegistry
    registry = FunctionRegistry()
    registry.register_builtins()
    load_result = registry.register_custom_directory(
        config.custom_functions_directory
    )
    if load_result["failed"]:
        for msg in load_result["failed"]:
            logger.warning(f"  Custom function load failed: {msg}")
    logger.info(
        f"  Function registry ready — {len(registry.list_names())} function(s): "
        f"{registry.list_names()}"
    )

    from validators.registry import ValidationTypeRegistry
    vtype_registry = ValidationTypeRegistry()
    vtype_registry.register_builtins()
    logger.info(
        f"  Validation type registry ready — {len(vtype_registry.list_types())} type(s)"
    )

    # -----------------------------------------------------------------------
    # 5  Import external files as worksheets (FS 8.5, Import Module)
    # -----------------------------------------------------------------------
    progress["step"] = 5
    logger.info("Step 5 — Importing external files")
    from importer.importer import Importer
    ef_result = {"loaded": [], "failed": [], "failed_sheets": set(), "conversion_warnings": {}}
    if external_files:
        importer_instance = Importer(workbook, config)
        ef_result = importer_instance.import_external_files(external_files, import_spec)
        if ef_result["failed"]:
            for msg in ef_result["failed"]:
                logger.error(f"  External file import failed: {msg}")
            # Failed imports are logged; we continue — validation/enrichment
            # rules that depend on a failed SheetName are skipped individually
            # (FS 8.5.4) rather than failing metadata validation for everyone
        total_warnings = sum(ef_result.get("conversion_warnings", {}).values())
        if total_warnings:
            logger.warning(
                f"  ImportSpec conversion warnings: {total_warnings} cell(s) "
                f"could not be converted and were kept as text"
            )
    else:
        logger.info("  No active external file rules — skipping")

    # -----------------------------------------------------------------------
    # 6  Validate ValidationRules and EnrichmentRules metadata (FS 8.6),
    #    then the AI Validation Gateway readiness check (FS 8.6.4)
    # -----------------------------------------------------------------------
    progress["step"] = 6
    logger.info("Step 6 — Validating rules metadata")
    reader = MetadataReader(workbook)
    validation_rules  = reader.read_validation_rules()
    enrichment_rules  = reader.read_enrichment_rules()

    from metadata.metadata_validator import MetadataValidator
    mv = MetadataValidator(
        workbook, config, registry, vtype_registry,
        failed_sheets=ef_result.get("failed_sheets", set()),
    )
    errors = mv.validate()

    # --- FS 8.6.4: AI Validation Gateway readiness — only after 8.6.1–8.6.3
    # passed, and only if at least one active AI rule exists. Not installed /
    # not ready / ready() error terminates here, handled like a metadata
    # error (console, log, Summary, output saved).
    from utils.ai_gateway import AIRunState, check_gateway_ready
    ai_state = AIRunState()
    has_active_ai_rule = any(
        str(r.get("Active", "")).strip().upper() == "YES"
        and str(r.get("ValidationType", "")).strip().upper() == "AI"
        for r in validation_rules
    )
    gateway_failed = False
    if not errors and has_active_ai_rule:
        logger.info("  Checking AI Validation Gateway readiness")
        gateway, gateway_error = check_gateway_ready()
        if gateway_error:
            logger.error(gateway_error)
            errors = [gateway_error]
            gateway_failed = True
        else:
            ai_state.gateway = gateway
            logger.info("  AI Validation Gateway is ready")

    if errors:
        logger.error(
            "AI Validation Gateway readiness check failed. Terminating."
            if gateway_failed else "Metadata validation failed. Terminating."
        )
        print("\nMetadata validation errors:", file=sys.stderr)
        for err in errors:
            print(f"  - {err}", file=sys.stderr)

        # FS 8.6: errors are written to the Summary worksheet before
        # terminating, so the output file explains why it stopped here.
        from output.issues_writer import IssuesWriter
        from output.summary_writer import SummaryWriter
        issues_writer  = IssuesWriter(workbook, config)
        summary_writer = SummaryWriter(workbook, config, issues_writer)
        summary_writer.write_metadata_errors(
            errors, start_time=start_time,
            external_files_result=ef_result,
            external_files_rules=external_files,
        )
        try:
            wb_manager.save()
        except Exception as exc:
            logger.error(f"Failed to save workbook: {exc}", exc_info=True)

        return 1

    # -----------------------------------------------------------------------
    # 7  Execute enrichments in SequenceNum order (FS 8.7)
    # -----------------------------------------------------------------------
    from output.issues_writer   import IssuesWriter
    from engine.enrichment_engine import EnrichmentEngine

    progress["step"] = 7
    logger.info("Step 7 — Executing enrichment rules")
    issues_writer     = IssuesWriter(workbook, config)
    enrichment_engine = EnrichmentEngine(workbook, config, registry)
    enrichment_stats  = enrichment_engine.execute(
        enrichment_rules, failed_sheets=ef_result.get("failed_sheets", set())
    )

    # -----------------------------------------------------------------------
    # 8  Execute validations in SequenceNum order (FS 8.8)
    # -----------------------------------------------------------------------
    from engine.validation_engine import ValidationEngine
    from workbook.excel_utils import normalize_string

    # Collect (SheetName, TargetColumn) of enrichment rules that failed at
    # runtime (FS 2.5.3), scoped per worksheet and matched case-insensitively
    # (FS section 9 — column/worksheet names are case-insensitive framework-
    # wide) so a column name that happens to collide with an unrelated
    # column of the same name on a different sheet isn't treated as a
    # dependency.
    failed_enrichment_columns = {
        (normalize_string(stat["SheetName"]), normalize_string(stat["ColumnName"]))
        for stat in enrichment_stats
        if stat["status"] == "failed" and stat["ColumnName"]
    }
    if failed_enrichment_columns:
        logger.warning(
            f"Failed enrichment target columns (dependent validations will be skipped): "
            f"{sorted(failed_enrichment_columns)}"
        )

    progress["step"] = 8
    logger.info("Step 8 — Executing validation rules")
    validation_engine = ValidationEngine(
        workbook, config, registry, vtype_registry, issues_writer,
        ai_state=ai_state,
    )
    validation_stats  = validation_engine.execute(
        validation_rules, failed_enrichment_columns,
        failed_sheets=ef_result.get("failed_sheets", set()),
    )

    # -----------------------------------------------------------------------
    # 9  Issues worksheet is already written by IssuesWriter during execution (FS 8.9)
    # -----------------------------------------------------------------------
    progress["step"] = 9
    issues_writer.apply_column_widths()
    logger.info(
        f"Step 9 — Issues recorded: "
        f"{issues_writer.error_counter} error(s), "
        f"{issues_writer.warning_counter} warning(s)"
    )

    # -----------------------------------------------------------------------
    # 10  Generate Summary worksheet (FS 8.10)
    # -----------------------------------------------------------------------
    from output.summary_writer import SummaryWriter

    progress["step"] = 10
    logger.info("Step 10 — Generating Summary worksheet")
    summary_writer = SummaryWriter(workbook, config, issues_writer)
    summary_writer.write(
        enrichment_stats=enrichment_stats,
        validation_stats=validation_stats,
        external_files_result=ef_result,
        external_files_rules=external_files,
        start_time=start_time,
        validation_rules=validation_rules,
        enrichment_rules=enrichment_rules,
    )

    # -----------------------------------------------------------------------
    # 11  Save workbook
    # -----------------------------------------------------------------------
    progress["step"] = 11
    logger.info("Step 11 — Saving output workbook")
    try:
        wb_manager.save()
    except Exception as exc:
        logger.error(f"Failed to save workbook: {exc}", exc_info=True)
        return 1

    elapsed = (datetime.now() - start_time).total_seconds()
    logger.info("=" * 60)
    logger.info(
        f"Completed in {elapsed:.1f}s — "
        f"{issues_writer.error_counter} error(s), "
        f"{issues_writer.warning_counter} warning(s). "
        f"Output: {config.output_file}"
    )
    print(
        f"\nDone in {elapsed:.1f}s — "
        f"{issues_writer.error_counter} error(s) and "
        f"{issues_writer.warning_counter} warning(s). "
        f'See output file "{config.output_file}"'
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
