import os
from pathlib import Path

from openpyxl.workbook import Workbook

from config.config_loader import AppConfig, ISSUES_SHEET, SUMMARY_SHEET
from workbook.excel_utils import (
    copy_workbook, find_sheet_name, get_values_twin, open_workbook,
    remove_sheet_if_exists, save_workbook,
)
from utils.logger import get_logger


def retire_previous_output(output_file: str) -> Path | None:
    """
    FS 8.1: rename an existing output file to <stem>.previous<suffix> (an
    older .previous file is replaced), so a run that stops early never
    leaves the previous result under the output name. Returns the new
    path, or None if there was no output file. Raises OSError on failure.
    """
    out = Path(output_file)
    if not out.exists():
        return None
    previous = out.with_name(f"{out.stem}.previous{out.suffix}")
    os.replace(out, previous)
    return previous


class WorkbookManager:
    """
    Handles copy/open/save of the main input/output workbook.
    External file import is handled separately by importer.Importer
    (FS section 8.5, architectural split from V2.3.r2+).
    """

    def __init__(self, config: AppConfig):
        self.config   = config
        self.logger   = get_logger()
        self.workbook: Workbook | None = None

    # -----------------------------------------------------------------------
    # Section 8.3 — Copy input to output
    # -----------------------------------------------------------------------

    def copy_and_open(self) -> Workbook:
        """
        Copy input workbook to output path and open it.
        All subsequent operations apply to the output file only.
        Issues and Summary sheets copied from the input are removed (FS 8.3),
        so an old result can never remain in the output file.
        """
        self.logger.info(
            f"Copying input workbook: "
            f"{self.config.input_file} -> {self.config.output_file}"
        )
        copy_workbook(self.config.input_file, self.config.output_file)
        self.workbook = open_workbook(self.config.output_file)
        twin = get_values_twin(self.workbook)
        for name in (ISSUES_SHEET, SUMMARY_SHEET):
            if find_sheet_name(self.workbook, name) is not None:
                remove_sheet_if_exists(self.workbook, name)
                if twin is not None:
                    remove_sheet_if_exists(twin, name)
                self.logger.info(f"  Removed the old '{name}' worksheet copied from the input")
        self.logger.info("Output workbook opened successfully")
        return self.workbook

    def save(self) -> None:
        if self.workbook is None:
            raise RuntimeError("Workbook is not open")
        save_workbook(self.workbook, self.config.output_file)
        self.logger.info(f"Output workbook saved: {self.config.output_file}")
