"""File loading and data cleaning services.

This module has no dependency on the user interface. It reads spreadsheets,
applies a configurable set of cleaning rules, and returns a clean DataFrame
together with statistics that describe what changed.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pandas as pd
from pandas.api import types as ptypes

from src import config

# Column names that hold identifiers or dates. These columns are skipped by
# text-case standardisation and numeric conversion to protect their values.
_CODE_TOKENS = {
    "id",
    "code",
    "date",
    "time",
    "email",
    "phone",
    "zip",
    "postal",
    "sku",
    "ref",
    "number",
    "no",
}

_TEXT_VALUE_PATTERN = re.compile(r"[A-Za-z][A-Za-z' .\-]*")
_COLUMN_WORD_PATTERN = re.compile(r"[A-Za-z0-9]+")


@dataclass(frozen=True)
class CleaningOptions:
    """Select which cleaning steps to apply to a data set."""

    remove_duplicates: bool = True
    trim_whitespace: bool = True
    standardize_text_case: bool = True
    drop_empty_rows: bool = True
    fill_missing_numeric_zero: bool = True
    parse_dates: bool = True


@dataclass
class CleaningStats:
    """Counts and numeric summaries from one cleaning run."""

    rows_before: int = 0
    rows_after: int = 0
    duplicates_removed: int = 0
    empty_rows_removed: int = 0
    cells_trimmed: int = 0
    missing_values_handled: int = 0
    numeric_summary: dict[str, dict[str, float]] = field(default_factory=dict)


class DataCleaner:
    """Load spreadsheets and apply repeatable cleaning rules."""

    def load_file(self, file_path: str) -> pd.DataFrame:
        """Load a CSV, XLSX, or XLS file into a DataFrame.

        CSV files are read as UTF-8 first and fall back to Latin-1 when the
        file contains legacy characters.
        """
        path = Path(file_path)
        if not path.exists():
            raise FileNotFoundError(f"File not found: {path}")
        if not path.is_file():
            raise ValueError(f"Path is not a file: {path}")

        suffix = path.suffix.lower()
        if suffix not in config.SUPPORTED_EXTENSIONS:
            supported = ", ".join(config.SUPPORTED_EXTENSIONS)
            raise ValueError(f"Unsupported file type '{suffix}'. Use one of: {supported}.")

        if suffix == ".csv":
            frame = self._load_csv(path)
        else:
            frame = self._load_excel(path, suffix)

        if frame.empty:
            raise ValueError("The selected file does not contain any data rows.")
        return frame

    def clean(
        self, df: pd.DataFrame, options: CleaningOptions
    ) -> tuple[pd.DataFrame, CleaningStats]:
        """Apply the selected cleaning rules and return the result and stats."""
        if not isinstance(df, pd.DataFrame):
            raise TypeError("clean() expects a pandas DataFrame.")
        if df.empty:
            raise ValueError("The data set is empty and cannot be cleaned.")

        stats = CleaningStats(rows_before=len(df))
        frame = df.copy()
        frame.columns = self._clean_column_names(frame.columns)

        if options.trim_whitespace:
            frame, stats.cells_trimmed = self._trim_string_cells(frame)
        if options.standardize_text_case:
            frame = self._standardize_text_case(frame)

        frame = self._coerce_numeric_columns(frame)

        if options.drop_empty_rows:
            frame, stats.empty_rows_removed = self._drop_empty_rows(frame)
        if options.remove_duplicates:
            frame, stats.duplicates_removed = self._remove_duplicates(frame)
        if options.fill_missing_numeric_zero:
            frame, stats.missing_values_handled = self._fill_missing_numbers(frame)
        if options.parse_dates:
            frame = self._parse_date_columns(frame)

        frame = frame.reset_index(drop=True)
        if frame.empty:
            raise ValueError("No data rows remain after cleaning. Check the selected options.")

        stats.rows_after = len(frame)
        stats.numeric_summary = self._build_numeric_summary(frame)
        return frame, stats

    # ------------------------------------------------------------------
    # Loading helpers
    # ------------------------------------------------------------------
    @staticmethod
    def _load_csv(path: Path) -> pd.DataFrame:
        last_error: Exception | None = None
        for encoding in ("utf-8", "utf-8-sig", "latin1"):
            try:
                return pd.read_csv(path, encoding=encoding, low_memory=False)
            except UnicodeDecodeError as exc:
                last_error = exc
            except pd.errors.ParserError as exc:
                raise ValueError(f"CSV file could not be parsed: {exc}") from exc

        raise ValueError("CSV file could not be decoded as UTF-8 or Latin-1.") from last_error

    @staticmethod
    def _load_excel(path: Path, suffix: str) -> pd.DataFrame:
        engine = "openpyxl" if suffix == ".xlsx" else "xlrd"
        try:
            return pd.read_excel(path, engine=engine)
        except ImportError as exc:
            raise ValueError(
                "Reading legacy .xls files requires the 'xlrd' package. "
                "Install it with: pip install xlrd"
            ) from exc
        except ValueError as exc:
            raise ValueError(f"Excel file could not be read: {exc}") from exc

    # ------------------------------------------------------------------
    # Column names and cell text
    # ------------------------------------------------------------------
    @staticmethod
    def _clean_column_names(columns: pd.Index) -> list[str]:
        cleaned: list[str] = []
        seen: set[str] = set()

        for position, raw_name in enumerate(columns, start=1):
            name = str(raw_name).replace("\n", " ")
            name = re.sub(r"\s+", " ", name).strip()
            if not name or name.lower().startswith("unnamed"):
                name = f"Column {position}"
            name = _COLUMN_WORD_PATTERN.sub(DataCleaner._format_column_word, name)

            candidate = name
            suffix = 2
            while candidate in seen:
                candidate = f"{name}_{suffix}"
                suffix += 1

            seen.add(candidate)
            cleaned.append(candidate)

        return cleaned

    @staticmethod
    def _format_column_word(match: re.Match[str]) -> str:
        word = match.group(0)
        if word.isupper() and 2 <= len(word) <= 4:
            return word
        return word[:1].upper() + word[1:].lower()

    @staticmethod
    def _trim_string_cells(frame: pd.DataFrame) -> tuple[pd.DataFrame, int]:
        trimmed_cells = 0

        for column in frame.columns:
            series = frame[column]
            if not (ptypes.is_object_dtype(series) or ptypes.is_string_dtype(series)):
                continue

            updated = series.copy()
            for index, value in series.items():
                if isinstance(value, str):
                    cleaned_value = re.sub(r"\s+", " ", value).strip()
                    if cleaned_value != value:
                        updated.at[index] = cleaned_value
                        trimmed_cells += 1
            frame[column] = updated

        return frame, trimmed_cells

    @staticmethod
    def _standardize_text_case(frame: pd.DataFrame) -> pd.DataFrame:
        for column in frame.columns:
            if DataCleaner._is_identifier_column(column):
                continue

            series = frame[column]
            if not (ptypes.is_object_dtype(series) or ptypes.is_string_dtype(series)):
                continue

            updated = series.copy()
            changed = False
            for index, value in series.items():
                if not isinstance(value, str):
                    continue
                if not _TEXT_VALUE_PATTERN.fullmatch(value):
                    continue
                titled = value.title()
                if titled != value:
                    updated.at[index] = titled
                    changed = True

            if changed:
                frame[column] = updated

        return frame

    @staticmethod
    def _is_identifier_column(column: Any) -> bool:
        tokens = re.split(r"[^a-z0-9]+", str(column).lower())
        return any(token in _CODE_TOKENS for token in tokens if token)

    # ------------------------------------------------------------------
    # Row and value cleaning
    # ------------------------------------------------------------------
    @staticmethod
    def _is_blank(value: Any) -> bool:
        if value is None:
            return True
        try:
            if pd.isna(value):
                return True
        except (TypeError, ValueError):
            return False
        return isinstance(value, str) and value.strip() == ""

    def _drop_empty_rows(self, frame: pd.DataFrame) -> tuple[pd.DataFrame, int]:
        blank_mask = frame.apply(
            lambda row: all(self._is_blank(value) for value in row), axis=1
        )
        removed = int(blank_mask.sum())
        if removed:
            frame = frame.loc[~blank_mask]
        return frame, removed

    @staticmethod
    def _remove_duplicates(frame: pd.DataFrame) -> tuple[pd.DataFrame, int]:
        rows_before = len(frame)
        frame = frame.drop_duplicates(keep="first")
        return frame, rows_before - len(frame)

    @staticmethod
    def _coerce_numeric_columns(frame: pd.DataFrame) -> pd.DataFrame:
        for column in frame.columns:
            if DataCleaner._is_identifier_column(column):
                continue

            series = frame[column]
            if ptypes.is_bool_dtype(series) or ptypes.is_numeric_dtype(series):
                continue
            if not (ptypes.is_object_dtype(series) or ptypes.is_string_dtype(series)):
                continue

            non_null = series.dropna()
            if non_null.empty:
                continue

            textual = non_null.map(lambda value: str(value).strip())
            numeric = pd.to_numeric(
                textual.str.replace(r"[\s,$€£]", "", regex=True), errors="coerce"
            )
            if numeric.notna().mean() < 0.9:
                continue

            frame[column] = pd.to_numeric(
                series.map(lambda value: "" if pd.isna(value) else str(value))
                .str.replace(r"[\s,$€£]", "", regex=True),
                errors="coerce",
            )

        return frame

    @staticmethod
    def _fill_missing_numbers(frame: pd.DataFrame) -> tuple[pd.DataFrame, int]:
        handled = 0
        for column in frame.columns:
            series = frame[column]
            if ptypes.is_bool_dtype(series) or not ptypes.is_numeric_dtype(series):
                continue
            missing = int(series.isna().sum())
            if missing:
                frame[column] = series.fillna(0)
                handled += missing
        return frame, handled

    @staticmethod
    def _parse_date_columns(frame: pd.DataFrame) -> pd.DataFrame:
        for column in frame.columns:
            series = frame[column]
            if ptypes.is_datetime64_any_dtype(series):
                continue

            name = str(column).lower()
            if "date" not in name and "time" not in name:
                continue
            if ptypes.is_numeric_dtype(series):
                continue

            try:
                converted = pd.to_datetime(
                    series, errors="coerce", format="mixed", dayfirst=False
                )
            except (TypeError, ValueError):
                continue

            if converted.notna().mean() >= 0.6:
                frame[column] = converted

        return frame

    @staticmethod
    def _build_numeric_summary(frame: pd.DataFrame) -> dict[str, dict[str, float]]:
        summary: dict[str, dict[str, float]] = {}
        for column in frame.columns:
            series = frame[column]
            if ptypes.is_bool_dtype(series) or not ptypes.is_numeric_dtype(series):
                continue

            valid = series.dropna()
            if valid.empty:
                continue

            summary[str(column)] = {
                "sum": float(valid.sum()),
                "average": float(valid.mean()),
                "min": float(valid.min()),
                "max": float(valid.max()),
            }
        return summary
