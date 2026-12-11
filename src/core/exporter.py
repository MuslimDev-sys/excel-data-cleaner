"""Styled Excel report export service.

The exporter owns every workbook detail: sheet layout, fonts, fills,
borders, filters, and column widths. It knows nothing about the user
interface.
"""

from __future__ import annotations

from collections.abc import Iterable
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from src import config
from src.core.cleaner import CleaningStats


class ExcelReportExporter:
    """Write a cleaned data set and a summary into a styled workbook."""

    DATA_SHEET = "Cleaned Data"
    SUMMARY_SHEET = "Executive Summary"

    def export(
        self,
        data: pd.DataFrame,
        stats: CleaningStats,
        output_path: str,
        source_name: str = "",
    ) -> str:
        """Create the workbook and return the saved file path."""
        target = Path(output_path)
        if target.suffix.lower() != ".xlsx":
            target = target.with_suffix(".xlsx")
        target.parent.mkdir(parents=True, exist_ok=True)

        workbook = Workbook()
        workbook.properties.title = "Data Cleaning Report"
        workbook.properties.subject = "Cleaned data and executive summary"

        data_sheet = workbook.active
        data_sheet.title = self.DATA_SHEET
        self._write_data_sheet(data_sheet, data)

        summary_sheet = workbook.create_sheet(self.SUMMARY_SHEET)
        self._write_summary_sheet(summary_sheet, stats, source_name)

        try:
            workbook.save(target)
        except PermissionError as exc:
            raise RuntimeError(
                f"Cannot write '{target.name}'. Close the file if it is open and try again."
            ) from exc

        return str(target.resolve())

    # ------------------------------------------------------------------
    # Cleaned Data sheet
    # ------------------------------------------------------------------
    def _write_data_sheet(self, sheet: Worksheet, data: pd.DataFrame) -> None:
        sheet.sheet_view.showGridLines = False
        sheet.sheet_properties.tabColor = config.EXCEL_HEADER_FILL

        columns = [str(column) for column in data.columns]
        sheet.append(columns)

        header_fill = PatternFill("solid", fgColor=config.EXCEL_HEADER_FILL)
        header_font = Font(name="Calibri", size=11, bold=True, color=config.EXCEL_HEADER_TEXT)
        header_alignment = Alignment(horizontal="center", vertical="center")
        thin = Side(style="thin", color=config.EXCEL_BORDER)
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        zebra_fill = PatternFill("solid", fgColor=config.EXCEL_ZEBRA_FILL)

        for index in range(1, len(columns) + 1):
            cell = sheet.cell(row=1, column=index)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_alignment
            cell.border = border

        sheet.row_dimensions[1].height = 26

        widths = [len(name) for name in columns]

        for row_index, record in enumerate(
            data.itertuples(index=False, name=None), start=2
        ):
            for column_index, value in enumerate(record, start=1):
                normalised = self._normalise_value(value)
                cell = sheet.cell(row=row_index, column=column_index, value=normalised)
                cell.border = border
                cell.alignment = Alignment(vertical="center")

                if row_index % 2 == 1:
                    cell.fill = zebra_fill

                if isinstance(normalised, (datetime, date)):
                    cell.number_format = "yyyy-mm-dd"
                elif isinstance(normalised, bool):
                    cell.number_format = "General"
                elif isinstance(normalised, int):
                    cell.number_format = "#,##0"
                elif isinstance(normalised, float):
                    cell.number_format = "#,##0.00"

                widths[column_index - 1] = max(
                    widths[column_index - 1], len(self._display_text(value))
                )

        for index, width in enumerate(widths, start=1):
            sheet.column_dimensions[get_column_letter(index)].width = max(
                11, min(55, width + 4)
            )

        last_column = get_column_letter(max(len(columns), 1))
        last_row = max(len(data) + 1, 1)
        sheet.auto_filter.ref = f"A1:{last_column}{last_row}"
        sheet.freeze_panes = "A2"

    # ------------------------------------------------------------------
    # Executive Summary sheet
    # ------------------------------------------------------------------
    def _write_summary_sheet(
        self, sheet: Worksheet, stats: CleaningStats, source_name: str
    ) -> None:
        sheet.sheet_view.showGridLines = False
        sheet.sheet_properties.tabColor = "3B82F6"

        title_font = Font(name="Calibri", size=16, bold=True, color=config.EXCEL_TITLE_TEXT)
        muted_font = Font(name="Calibri", size=10, color=config.EXCEL_MUTED_TEXT)
        section_font = Font(name="Calibri", size=12, bold=True, color=config.EXCEL_TITLE_TEXT)

        sheet.merge_cells("A1:E1")
        sheet["A1"] = "Cleaning Report Summary"
        sheet["A1"].font = title_font
        sheet["A1"].alignment = Alignment(vertical="center")
        sheet.row_dimensions[1].height = 28

        sheet.merge_cells("A2:E2")
        sheet["A2"] = f"Source file: {source_name or 'Not specified'}"
        sheet["A2"].font = muted_font

        sheet.merge_cells("A3:E3")
        sheet["A3"] = f"Report date: {datetime.now():%Y-%m-%d %H:%M}"
        sheet["A3"].font = muted_font

        metrics = [
            ("Rows Before", stats.rows_before),
            ("Rows After", stats.rows_after),
            ("Duplicates Removed", stats.duplicates_removed),
            ("Empty Rows Removed", stats.empty_rows_removed),
            ("Missing Values Handled", stats.missing_values_handled),
        ]

        header_row = 5
        self._write_table_header(sheet, header_row, ["Cleaning Metric", "Value"])

        thin = Side(style="thin", color=config.EXCEL_BORDER)
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        zebra_fill = PatternFill("solid", fgColor=config.EXCEL_ZEBRA_FILL)

        for offset, (label, value) in enumerate(metrics, start=1):
            row = header_row + offset
            label_cell = sheet.cell(row=row, column=1, value=label)
            value_cell = sheet.cell(row=row, column=2, value=int(value))

            label_cell.font = Font(name="Calibri", size=11, color=config.EXCEL_TITLE_TEXT)
            value_cell.font = Font(name="Calibri", size=11, bold=True)
            value_cell.number_format = "#,##0"
            value_cell.alignment = Alignment(horizontal="right")

            for cell in (label_cell, value_cell):
                cell.border = border
                if offset % 2 == 0:
                    cell.fill = zebra_fill

        numeric_title_row = header_row + len(metrics) + 2
        sheet.cell(row=numeric_title_row, column=1, value="Numeric Column Summary").font = (
            section_font
        )

        numeric_header_row = numeric_title_row + 1
        numeric_headers = ["Column Name", "Sum", "Average", "Min", "Max"]
        self._write_table_header(sheet, numeric_header_row, numeric_headers)

        if stats.numeric_summary:
            for offset, (column_name, values) in enumerate(
                stats.numeric_summary.items(), start=1
            ):
                row = numeric_header_row + offset
                name_cell = sheet.cell(row=row, column=1, value=column_name)
                name_cell.font = Font(name="Calibri", size=11, color=config.EXCEL_TITLE_TEXT)

                for column_index, key in enumerate(
                    ("sum", "average", "min", "max"), start=2
                ):
                    value_cell = sheet.cell(
                        row=row, column=column_index, value=float(values[key])
                    )
                    value_cell.number_format = "#,##0.00"
                    value_cell.alignment = Alignment(horizontal="right")
                    value_cell.font = Font(name="Calibri", size=11)

                for column_index in range(1, 6):
                    cell = sheet.cell(row=row, column=column_index)
                    cell.border = border
                    if offset % 2 == 0:
                        cell.fill = zebra_fill
        else:
            note_row = numeric_header_row + 1
            sheet.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=5)
            note_cell = sheet.cell(
                row=note_row, column=1, value="No numeric columns were found in this data set."
            )
            note_cell.font = Font(
                name="Calibri", size=11, italic=True, color=config.EXCEL_MUTED_TEXT
            )

        sheet.column_dimensions["A"].width = 34
        for letter in ("B", "C", "D", "E"):
            sheet.column_dimensions[letter].width = 18

    @staticmethod
    def _write_table_header(sheet: Worksheet, row: int, headers: Iterable[str]) -> None:
        header_fill = PatternFill("solid", fgColor=config.EXCEL_HEADER_FILL)
        header_font = Font(name="Calibri", size=11, bold=True, color=config.EXCEL_HEADER_TEXT)
        alignment = Alignment(horizontal="center", vertical="center")
        thin = Side(style="thin", color=config.EXCEL_BORDER)
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for column_index, text in enumerate(headers, start=1):
            cell = sheet.cell(row=row, column=column_index, value=text)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = alignment
            cell.border = border

        sheet.row_dimensions[row].height = 22

    # ------------------------------------------------------------------
    # Value helpers
    # ------------------------------------------------------------------
    @staticmethod
    def _normalise_value(value: Any) -> Any:
        if value is None:
            return None

        try:
            if pd.isna(value):
                return None
        except (TypeError, ValueError):
            pass

        if isinstance(value, pd.Timestamp):
            return value.to_pydatetime()
        if isinstance(value, (datetime, date, bool, int, float, str)):
            return value
        if hasattr(value, "item"):
            try:
                return value.item()
            except (ValueError, AttributeError):
                return value
        return value

    @staticmethod
    def _display_text(value: Any) -> str:
        if value is None:
            return ""
        if isinstance(value, (datetime, date)):
            return value.strftime("%Y-%m-%d")
        return str(value)
