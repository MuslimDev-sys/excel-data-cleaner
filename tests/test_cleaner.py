"""Tests for the cleaning and export services.

These tests import only the service layer, so they run on a headless CI
machine without a display server or the GUI toolkit.
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from src.core.cleaner import CleaningOptions, CleaningStats, DataCleaner
from src.core.exporter import ExcelReportExporter

COLUMNS = ["Order ID", "Customer Name", "City", "Quantity", "Unit Price", "Order Date"]


def make_frame(rows: list[list[object]]) -> pd.DataFrame:
    return pd.DataFrame(rows, columns=COLUMNS)


@pytest.fixture()
def messy_frame() -> pd.DataFrame:
    return make_frame(
        [
            ["ORD-1001", "  ahmed hassan ", " cairo", 5, "$12.50", "2024-01-05"],
            ["ORD-1001", "  ahmed hassan ", " cairo", 5, "$12.50", "2024-01-05"],
            [None, None, None, None, None, None],
            ["ORD-1002", "MONA SALEH", "GIZA ", None, " 20.00 ", "Jan 9, 2024"],
            ["ORD-1003", "nora  samir", "alexandria", 2, None, "2/14/2024"],
        ]
    )


def test_load_xlsx_file(tmp_path: Path, messy_frame: pd.DataFrame) -> None:
    source = tmp_path / "orders.xlsx"
    messy_frame.to_excel(source, index=False)

    loaded = DataCleaner().load_file(str(source))

    assert len(loaded) == len(messy_frame)
    assert list(loaded.columns) == COLUMNS


def test_load_csv_file(tmp_path: Path) -> None:
    source = tmp_path / "orders.csv"
    source.write_text(
        "Order ID,Customer Name,City,Quantity\nORD-1,Ahmed,Cairo,3\n",
        encoding="utf-8",
    )

    loaded = DataCleaner().load_file(str(source))

    assert len(loaded) == 1
    assert loaded.loc[0, "City"] == "Cairo"


def test_missing_file_raises() -> None:
    with pytest.raises(FileNotFoundError):
        DataCleaner().load_file("does_not_exist.xlsx")


def test_unsupported_extension_raises(tmp_path: Path) -> None:
    source = tmp_path / "orders.txt"
    source.write_text("data", encoding="utf-8")

    with pytest.raises(ValueError, match="Unsupported file type"):
        DataCleaner().load_file(str(source))


def test_trim_whitespace(messy_frame: pd.DataFrame) -> None:
    cleaned, stats = DataCleaner().clean(messy_frame, CleaningOptions())

    assert cleaned.loc[0, "Customer Name"] == "Ahmed Hassan"
    assert cleaned.loc[0, "City"] == "Cairo"
    assert stats.cells_trimmed > 0


def test_remove_duplicates(messy_frame: pd.DataFrame) -> None:
    cleaned, stats = DataCleaner().clean(
        messy_frame, CleaningOptions(remove_duplicates=True)
    )

    assert stats.duplicates_removed == 1
    assert cleaned["Order ID"].tolist().count("ORD-1001") == 1


def test_drop_empty_rows(messy_frame: pd.DataFrame) -> None:
    cleaned, stats = DataCleaner().clean(messy_frame, CleaningOptions())

    assert stats.empty_rows_removed == 1
    assert len(cleaned) == 3
    assert cleaned["Order ID"].notna().all()


def test_fill_missing_numbers(messy_frame: pd.DataFrame) -> None:
    cleaned, stats = DataCleaner().clean(
        messy_frame, CleaningOptions(fill_missing_numeric_zero=True)
    )

    assert stats.missing_values_handled == 2
    assert cleaned["Quantity"].isna().sum() == 0
    assert cleaned["Unit Price"].isna().sum() == 0
    assert (cleaned.loc[cleaned["Order ID"] == "ORD-1002", "Quantity"] == 0).all()


def test_options_can_keep_empty_rows(messy_frame: pd.DataFrame) -> None:
    cleaned, stats = DataCleaner().clean(
        messy_frame,
        CleaningOptions(drop_empty_rows=False, remove_duplicates=False),
    )

    assert stats.empty_rows_removed == 0
    assert len(cleaned) == 5


def test_stats_counts_and_numeric_summary(messy_frame: pd.DataFrame) -> None:
    cleaned, stats = DataCleaner().clean(messy_frame, CleaningOptions())

    assert isinstance(stats, CleaningStats)
    assert stats.rows_before == 5
    assert stats.rows_after == len(cleaned) == 3
    assert stats.numeric_summary["Quantity"]["sum"] == 7.0
    assert stats.numeric_summary["Quantity"]["max"] == 5.0
    assert stats.numeric_summary["Unit Price"]["sum"] == 32.5
    assert stats.numeric_summary["Unit Price"]["min"] == 0.0


def test_numeric_currency_text_is_converted(messy_frame: pd.DataFrame) -> None:
    cleaned, _ = DataCleaner().clean(messy_frame, CleaningOptions())

    assert pd.api.types.is_numeric_dtype(cleaned["Unit Price"])
    assert cleaned.loc[0, "Unit Price"] == 12.5


def test_date_column_is_parsed(messy_frame: pd.DataFrame) -> None:
    cleaned, _ = DataCleaner().clean(messy_frame, CleaningOptions())

    assert pd.api.types.is_datetime64_any_dtype(cleaned["Order Date"])


def test_portable_sample_pipeline(tmp_path: Path) -> None:
    source = tmp_path / "messy.xlsx"
    make_frame(
        [
            ["ORD-1", " ahmed ", " cairo", 2, "$5.00", "2024-03-01"],
            ["ORD-1", " ahmed ", " cairo", 2, "$5.00", "2024-03-01"],
            [None, None, None, None, None, None],
            ["ORD-2", "MONA", "giza", None, "7.5", "2024-03-02"],
        ]
    ).to_excel(source, index=False)

    cleaner = DataCleaner()
    cleaned, stats = cleaner.clean(cleaner.load_file(str(source)), CleaningOptions())
    output = ExcelReportExporter().export(
        cleaned, stats, str(tmp_path / "report.xlsx"), source_name=source.name
    )

    workbook = load_workbook(output)
    assert stats.rows_before == 4
    assert stats.duplicates_removed == 1
    assert stats.empty_rows_removed == 1
    assert set(workbook.sheetnames) == {"Cleaned Data", "Executive Summary"}


def test_export_writes_expected_sheets(tmp_path: Path, messy_frame: pd.DataFrame) -> None:
    cleaner = DataCleaner()
    cleaned, stats = cleaner.clean(messy_frame, CleaningOptions())
    target = tmp_path / "nested" / "report.xlsx"

    result = ExcelReportExporter().export(
        cleaned, stats, str(target), source_name="orders.xlsx"
    )

    assert Path(result).is_file()
    workbook = load_workbook(result)
    assert workbook.sheetnames == ["Cleaned Data", "Executive Summary"]

    data_sheet = workbook["Cleaned Data"]
    assert [cell.value for cell in data_sheet[1]] == list(cleaned.columns)
    assert data_sheet.freeze_panes == "A2"
    assert data_sheet.auto_filter.ref is not None

    summary = workbook["Executive Summary"]
    labels = [summary.cell(row=row, column=1).value for row in range(6, 11)]
    values = [summary.cell(row=row, column=2).value for row in range(6, 11)]
    assert labels == [
        "Rows Before",
        "Rows After",
        "Duplicates Removed",
        "Empty Rows Removed",
        "Missing Values Handled",
    ]
    assert values == [5, 3, 1, 1, 2]
    assert summary["A2"].value == "Source file: orders.xlsx"


def test_export_adds_xlsx_suffix(tmp_path: Path, messy_frame: pd.DataFrame) -> None:
    cleaner = DataCleaner()
    cleaned, stats = cleaner.clean(messy_frame, CleaningOptions())

    result = ExcelReportExporter().export(cleaned, stats, str(tmp_path / "report"))

    assert result.endswith(".xlsx")
    assert Path(result).is_file()


def test_exporter_handles_empty_numeric_summary(tmp_path: Path) -> None:
    frame = make_frame(
        [
            ["ORD-1", "Ahmed", "Cairo", None, None, None],
            ["ORD-2", "Mona", "Giza", None, None, None],
        ]
    )
    frame = frame[["Order ID", "Customer Name", "City"]]
    stats = CleaningStats(rows_before=2, rows_after=2)

    result = ExcelReportExporter().export(frame, stats, str(tmp_path / "empty.xlsx"))

    sheet = load_workbook(result)["Executive Summary"]
    merged_values = [cell.value for cell in sheet["A"] if cell.value]
    assert "No numeric columns were found in this data set." in merged_values
