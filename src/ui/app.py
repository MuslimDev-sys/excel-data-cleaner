"""CustomTkinter interface for DataFlow Excel Cleaner & Report Generator.

The window only handles presentation and user actions. All reading,
cleaning, and workbook writing run in a worker thread through the service
layer; results return to the UI with ``after(0, ...)``.
"""

from __future__ import annotations

import os
import subprocess
import sys
import threading
import tkinter as tk
from collections.abc import Callable
from datetime import datetime
from pathlib import Path
from tkinter import filedialog

import customtkinter as ctk

PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from sample_data.create_sample_data import generate_messy_excel
from src import config
from src.core.cleaner import CleaningOptions, CleaningStats, DataCleaner
from src.core.exporter import ExcelReportExporter

OUTPUT_DIR = PROJECT_ROOT / config.OUTPUT_DIR_NAME
SAMPLE_DIR = PROJECT_ROOT / "sample_data"

OPTION_LABELS = (
    ("remove_duplicates", "Remove duplicate rows"),
    ("trim_whitespace", "Trim whitespace"),
    ("standardize_text_case", "Standardize text case"),
    ("drop_empty_rows", "Drop empty rows"),
    ("fill_missing_numeric_zero", "Fill missing numbers with 0"),
    ("parse_dates", "Parse date columns"),
)

METRIC_CARDS = (
    ("rows", "Rows Processed"),
    ("duplicates", "Duplicates Removed"),
    ("empty", "Empty Rows Dropped"),
    ("missing", "Missing Values Fixed"),
)


class App(ctk.CTk):
    """Main application window."""

    def __init__(self) -> None:
        super().__init__()
        self._colors = {
            key: (config.LIGHT[key], config.DARK[key]) for key in config.LIGHT
        }
        self._busy = False
        self._selected_file: Path | None = None
        self._last_output: Path | None = None
        self._option_vars: dict[str, tk.BooleanVar] = {}
        self._metric_labels: dict[str, ctk.CTkLabel] = {}
        self._theme_var = ctk.BooleanVar(value=True)

        self._configure_window()
        self._build_layout()
        self._log("Ready. Select an Excel or CSV file to start.", "info")

    # ------------------------------------------------------------------
    # Layout
    # ------------------------------------------------------------------
    def _configure_window(self) -> None:
        self.title(config.APP_TITLE)
        self.geometry(f"{config.WINDOW_WIDTH}x{config.WINDOW_HEIGHT}")
        self.minsize(config.MIN_WINDOW_WIDTH, config.MIN_WINDOW_HEIGHT)
        self.configure(fg_color=self._colors["bg"])
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

    def _build_layout(self) -> None:
        self._build_header()

        content = ctk.CTkFrame(self, fg_color="transparent")
        content.grid(row=1, column=0, sticky="nsew", padx=22, pady=(0, 8))
        content.grid_columnconfigure(0, weight=1, uniform="column")
        content.grid_columnconfigure(1, weight=1, uniform="column")
        content.grid_rowconfigure(0, weight=1)

        left = ctk.CTkFrame(content, fg_color="transparent")
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        left.grid_columnconfigure(0, weight=1)

        right = ctk.CTkFrame(content, fg_color="transparent")
        right.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(1, weight=1)

        self._build_source_card(left)
        self._build_options_card(left)
        self._build_actions(left)
        self._build_results(right)
        self._build_log(right)
        self._build_footer()

    def _build_header(self) -> None:
        colors = self._colors
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=22, pady=(18, 10))
        header.grid_columnconfigure(0, weight=1)

        title = ctk.CTkLabel(
            header,
            text=config.APP_TITLE,
            font=(config.FONT_FAMILY, 21, "bold"),
            text_color=colors["text"],
            anchor="w",
        )
        title.grid(row=0, column=0, sticky="w")

        subtitle = ctk.CTkLabel(
            header,
            text=config.APP_SUBTITLE,
            font=(config.FONT_FAMILY, 11),
            text_color=colors["text_muted"],
            anchor="w",
        )
        subtitle.grid(row=1, column=0, sticky="w", pady=(2, 0))

        theme_switch = ctk.CTkSwitch(
            header,
            text="Dark mode",
            variable=self._theme_var,
            command=self._toggle_theme,
            font=(config.FONT_FAMILY, 11),
            text_color=colors["text_muted"],
            progress_color=colors["accent"],
            button_color=colors["text"],
            button_hover_color=colors["accent_hover"],
        )
        theme_switch.grid(row=0, column=1, rowspan=2, sticky="e", padx=(12, 0))

    def _build_source_card(self, parent: ctk.CTkFrame) -> None:
        colors = self._colors
        card = self._card(parent, "Source file")
        card.grid(row=0, column=0, sticky="ew", pady=(0, 10))

        self._browse_button = ctk.CTkButton(
            card,
            text="Browse File (.xlsx / .csv)",
            command=self._browse_file,
            height=36,
            corner_radius=8,
            font=(config.FONT_FAMILY, 12, "bold"),
            fg_color=colors["accent"],
            hover_color=colors["accent_hover"],
            text_color=colors["accent_text"],
        )
        self._browse_button.grid(row=1, column=0, sticky="ew", padx=16, pady=(2, 6))

        self._sample_button = ctk.CTkButton(
            card,
            text="Generate Sample Messy File",
            command=self._generate_sample,
            height=34,
            corner_radius=8,
            font=(config.FONT_FAMILY, 12),
            fg_color=colors["surface_alt"],
            hover_color=colors["border"],
            text_color=colors["text"],
            border_width=1,
            border_color=colors["border"],
        )
        self._sample_button.grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 8))

        self._file_label = ctk.CTkLabel(
            card,
            text="No file selected",
            anchor="w",
            justify="left",
            wraplength=340,
            font=(config.FONT_FAMILY, 11),
            text_color=colors["text_muted"],
        )
        self._file_label.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 12))

    def _build_options_card(self, parent: ctk.CTkFrame) -> None:
        colors = self._colors
        card = self._card(parent, "Cleaning options")
        card.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        card.grid_columnconfigure(0, weight=1, uniform="option")
        card.grid_columnconfigure(1, weight=1, uniform="option")

        for index, (field_name, label) in enumerate(OPTION_LABELS):
            variable = tk.BooleanVar(value=True)
            self._option_vars[field_name] = variable
            row = 1 + index % 3
            column = index // 3
            checkbox = ctk.CTkCheckBox(
                card,
                text=label,
                variable=variable,
                font=(config.FONT_FAMILY, 11),
                text_color=colors["text"],
                fg_color=colors["accent"],
                hover_color=colors["accent_hover"],
                border_color=colors["border"],
                border_width=2,
                checkbox_width=18,
                checkbox_height=18,
                corner_radius=4,
            )
            checkbox.grid(
                row=row,
                column=column,
                sticky="w",
                padx=(16 if column == 0 else 8, 8),
                pady=(2, 4),
            )

    def _build_actions(self, parent: ctk.CTkFrame) -> None:
        colors = self._colors
        actions = ctk.CTkFrame(parent, fg_color="transparent")
        actions.grid(row=2, column=0, sticky="ew", pady=(2, 0))
        actions.grid_columnconfigure(0, weight=1)

        self._clean_button = ctk.CTkButton(
            actions,
            text="Clean & Export Report",
            command=self._start_cleaning,
            height=42,
            corner_radius=9,
            font=(config.FONT_FAMILY, 13, "bold"),
            fg_color=colors["accent"],
            hover_color=colors["accent_hover"],
            text_color=colors["accent_text"],
        )
        self._clean_button.grid(row=0, column=0, sticky="ew")

        self._open_folder_button = ctk.CTkButton(
            actions,
            text="Open Output Folder",
            command=self._open_output_folder,
            height=34,
            corner_radius=8,
            font=(config.FONT_FAMILY, 12),
            fg_color="transparent",
            hover_color=colors["surface_alt"],
            text_color=colors["accent"],
            border_width=1,
            border_color=colors["border"],
            state="disabled",
        )
        self._open_folder_button.grid(row=1, column=0, sticky="ew", pady=(8, 0))

    def _build_results(self, parent: ctk.CTkFrame) -> None:
        colors = self._colors
        card = self._card(parent, "Results")
        card.grid(row=0, column=0, sticky="ew", pady=(0, 10))

        metrics = ctk.CTkFrame(card, fg_color="transparent")
        metrics.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 12))
        for column in range(2):
            metrics.grid_columnconfigure(column, weight=1, uniform="metric")
        for row in range(2):
            metrics.grid_rowconfigure(row, weight=1)

        for index, (key, title) in enumerate(METRIC_CARDS):
            tile = ctk.CTkFrame(
                metrics,
                fg_color=colors["surface_alt"],
                corner_radius=10,
                border_width=1,
                border_color=colors["border"],
            )
            tile.grid(
                row=index // 2,
                column=index % 2,
                sticky="nsew",
                padx=4,
                pady=4,
            )
            tile.grid_columnconfigure(0, weight=1)

            value_label = ctk.CTkLabel(
                tile,
                text="\u2014",
                font=(config.FONT_FAMILY, 20, "bold"),
                text_color=colors["accent"],
                anchor="w",
            )
            value_label.grid(row=0, column=0, sticky="w", padx=12, pady=(8, 0))

            title_label = ctk.CTkLabel(
                tile,
                text=title,
                font=(config.FONT_FAMILY, 10),
                text_color=colors["text_muted"],
                anchor="w",
            )
            title_label.grid(row=1, column=0, sticky="w", padx=12, pady=(0, 8))

            self._metric_labels[key] = value_label

    def _build_log(self, parent: ctk.CTkFrame) -> None:
        colors = self._colors
        card = self._card(parent, "Activity log", expand=True)
        card.grid(row=1, column=0, sticky="nsew")

        self._log_box = ctk.CTkTextbox(
            card,
            state="disabled",
            wrap="word",
            fg_color=colors["surface_alt"],
            corner_radius=8,
            border_width=0,
            font=(config.MONO_FONT_FAMILY, 11),
            text_color=colors["text"],
            scrollbar_button_color=colors["border"],
            scrollbar_button_hover_color=colors["text_muted"],
        )
        self._log_box.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))

        self._log_box.tag_config("info", foreground=config.DARK["text_muted"])
        self._log_box.tag_config("success", foreground=config.DARK["success"])
        self._log_box.tag_config("error", foreground=config.DARK["danger"])

    def _build_footer(self) -> None:
        colors = self._colors
        footer = ctk.CTkFrame(self, fg_color="transparent")
        footer.grid(row=2, column=0, sticky="ew", padx=22, pady=(0, 10))
        footer.grid_columnconfigure(0, weight=1)

        self._status_label = ctk.CTkLabel(
            footer,
            text="Ready",
            font=(config.FONT_FAMILY, 10),
            text_color=colors["text_muted"],
            anchor="w",
        )
        self._status_label.grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            footer,
            text=f"v{config.APP_VERSION}  |  .xlsx  .xls  .csv",
            font=(config.FONT_FAMILY, 10),
            text_color=colors["text_muted"],
            anchor="e",
        ).grid(row=0, column=1, sticky="e")

    def _card(self, parent: ctk.CTkFrame, title: str, expand: bool = False) -> ctk.CTkFrame:
        colors = self._colors
        card = ctk.CTkFrame(
            parent,
            fg_color=colors["surface"],
            corner_radius=12,
            border_width=1,
            border_color=colors["border"],
        )
        card.grid_columnconfigure(0, weight=1)
        if expand:
            card.grid_rowconfigure(1, weight=1)

        ctk.CTkLabel(
            card,
            text=title,
            font=(config.FONT_FAMILY, 11, "bold"),
            text_color=colors["text_muted"],
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 6))

        return card

    # ------------------------------------------------------------------
    # Theme
    # ------------------------------------------------------------------
    def _toggle_theme(self) -> None:
        ctk.set_appearance_mode("Dark" if self._theme_var.get() else "Light")

    # ------------------------------------------------------------------
    # User actions
    # ------------------------------------------------------------------
    def _browse_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Select a spreadsheet",
            initialdir=str(PROJECT_ROOT),
            filetypes=config.FILE_DIALOG_TYPES,
        )
        if not path:
            return

        selected = Path(path)
        if selected.suffix.lower() not in config.SUPPORTED_EXTENSIONS:
            self._log(
                f"Unsupported file type '{selected.suffix or 'unknown'}'. "
                "Choose an .xlsx, .xls, or .csv file.",
                "error",
            )
            return

        self._set_selected_file(selected)
        self._log(f"Selected file: {selected.name}", "info")
        self._status_label.configure(text="File selected.")

    def _generate_sample(self) -> None:
        target = SAMPLE_DIR / config.SAMPLE_OUTPUT_NAME

        def work() -> None:
            saved = Path(generate_messy_excel(str(target)))
            self._log(f"Sample workbook created: {saved.name}", "success")
            self.after(0, self._sample_ready, saved)

        self._run_task(work, "Creating a messy sample workbook ...")

    def _start_cleaning(self) -> None:
        if self._selected_file is None:
            self._log("Select a file first, or create the sample workbook.", "error")
            self._status_label.configure(text="No file selected.")
            return

        options = CleaningOptions(
            remove_duplicates=self._option_vars["remove_duplicates"].get(),
            trim_whitespace=self._option_vars["trim_whitespace"].get(),
            standardize_text_case=self._option_vars["standardize_text_case"].get(),
            drop_empty_rows=self._option_vars["drop_empty_rows"].get(),
            fill_missing_numeric_zero=self._option_vars["fill_missing_numeric_zero"].get(),
            parse_dates=self._option_vars["parse_dates"].get(),
        )

        self._run_task(
            lambda: self._clean_and_export(options),
            f"Starting cleaning run for {self._selected_file.name} ...",
        )

    def _open_output_folder(self) -> None:
        folder = self._last_output.parent if self._last_output else OUTPUT_DIR
        try:
            folder.mkdir(parents=True, exist_ok=True)
            if os.name == "nt":
                os.startfile(str(folder))  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(folder)])
            else:
                subprocess.Popen(["xdg-open", str(folder)])
        except OSError as exc:
            self._log(f"Could not open the output folder: {exc}", "error")

    # ------------------------------------------------------------------
    # Background work
    # ------------------------------------------------------------------
    def _run_task(self, work: Callable[[], None], busy_message: str) -> None:
        if self._busy:
            return

        self._set_busy(True)
        self._log(busy_message, "info")
        threading.Thread(target=self._task_runner, args=(work,), daemon=True).start()

    def _task_runner(self, work: Callable[[], None]) -> None:
        try:
            work()
        except Exception as exc:  # noqa: BLE001 - the UI reports every failure
            self.after(0, self._handle_error, exc)
        finally:
            self.after(0, self._set_busy, False)

    def _clean_and_export(self, options: CleaningOptions) -> None:
        if self._selected_file is None:
            return

        selected = self._selected_file
        cleaner = DataCleaner()
        exporter = ExcelReportExporter()

        self._log(f"Reading {selected.name} ...", "info")
        frame = cleaner.load_file(str(selected))
        self._log(
            f"Loaded {len(frame):,} rows and {len(frame.columns)} columns.", "info"
        )

        cleaned, stats = cleaner.clean(frame, options)
        self._log("Cleaning rules applied.", "info")

        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = OUTPUT_DIR / f"{selected.stem}_cleaned_{stamp}.xlsx"
        exporter.export(
            cleaned,
            stats,
            str(output_path),
            source_name=selected.name,
        )

        self.after(0, self._cleaning_finished, stats, Path(output_path))

    def _cleaning_finished(self, stats: CleaningStats, output_path: Path) -> None:
        self._last_output = output_path
        self._metric_labels["rows"].configure(text=f"{stats.rows_after:,}")
        self._metric_labels["duplicates"].configure(text=f"{stats.duplicates_removed:,}")
        self._metric_labels["empty"].configure(text=f"{stats.empty_rows_removed:,}")
        self._metric_labels["missing"].configure(text=f"{stats.missing_values_handled:,}")

        self._open_folder_button.configure(state="normal")
        self._status_label.configure(text="Report ready.")
        self._log(
            f"Rows before: {stats.rows_before:,}  |  rows after: {stats.rows_after:,}"
            f"  |  trimmed cells: {stats.cells_trimmed:,}",
            "info",
        )
        self._log(f"Report saved: {output_path}", "success")

    def _sample_ready(self, saved: Path) -> None:
        self._set_selected_file(saved)
        self._status_label.configure(text="Sample file ready.")
        self._log("Click 'Clean & Export Report' to process the sample.", "info")

    def _handle_error(self, error: Exception) -> None:
        self._log(f"Error: {error}", "error")
        self._status_label.configure(text="Stopped with an error.")

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        state = "disabled" if busy else "normal"
        self._browse_button.configure(state=state)
        self._sample_button.configure(state=state)
        self._clean_button.configure(
            state=state,
            text="Working ..." if busy else "Clean & Export Report",
        )
        folder_state = "normal" if self._last_output is not None and not busy else "disabled"
        self._open_folder_button.configure(state=folder_state)

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------
    def _set_selected_file(self, path: Path) -> None:
        self._selected_file = path
        self._file_label.configure(
            text=str(path),
            text_color=self._colors["text"],
        )

    def _log(self, message: str, level: str = "info") -> None:
        line = f"[{datetime.now():%H:%M:%S}] {message}\n"
        self.after(0, self._append_log, line, level)

    def _append_log(self, line: str, level: str) -> None:
        self._log_box.configure(state="normal")
        self._log_box.insert("end", line, level)
        self._log_box.see("end")
        self._log_box.configure(state="disabled")
