"""Application-wide constants and theme definitions."""

from __future__ import annotations

APP_TITLE = "DataFlow Excel Cleaner & Report Generator"
APP_SUBTITLE = "Automated Data Cleaning & Styled Excel Reporting"
APP_VERSION = "1.0.0"

WINDOW_WIDTH = 880
WINDOW_HEIGHT = 620
MIN_WINDOW_WIDTH = 860
MIN_WINDOW_HEIGHT = 600

FONT_FAMILY = "Segoe UI"
MONO_FONT_FAMILY = "Consolas"

SUPPORTED_EXTENSIONS = (".xlsx", ".xls", ".csv")

FILE_DIALOG_TYPES = [
    ("Spreadsheet files", "*.xlsx *.xls *.csv"),
    ("Excel workbook", "*.xlsx *.xls"),
    ("CSV file", "*.csv"),
    ("All files", "*.*"),
]

OUTPUT_DIR_NAME = "outputs"
SAMPLE_OUTPUT_NAME = "messy_orders_sample.xlsx"

# UI colours are stored as separate palettes. The UI uses tuples of
# (light, dark) so CustomTkinter switches them without extra work.
LIGHT = {
    "bg": "#F4F6FA",
    "surface": "#FFFFFF",
    "surface_alt": "#EEF2F8",
    "border": "#D7DEEA",
    "text": "#152033",
    "text_muted": "#5B6B84",
    "accent": "#2563EB",
    "accent_hover": "#1D4ED8",
    "accent_text": "#FFFFFF",
    "success": "#15803D",
    "warning": "#B45309",
    "danger": "#B91C1C",
}

DARK = {
    "bg": "#0B1220",
    "surface": "#141D2F",
    "surface_alt": "#1B263B",
    "border": "#26344C",
    "text": "#E8EEF9",
    "text_muted": "#93A3BA",
    "accent": "#3B82F6",
    "accent_hover": "#2563EB",
    "accent_text": "#FFFFFF",
    "success": "#22C55E",
    "warning": "#F59E0B",
    "danger": "#EF4444",
}

# Workbook styling colours
EXCEL_HEADER_FILL = "1F2A44"
EXCEL_HEADER_TEXT = "FFFFFF"
EXCEL_ZEBRA_FILL = "F3F6FA"
EXCEL_BORDER = "C9D2E0"
EXCEL_TITLE_TEXT = "1F2A44"
EXCEL_MUTED_TEXT = "5B6B84"
