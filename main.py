"""Entry point for DataFlow Excel Cleaner & Report Generator."""

from __future__ import annotations

import customtkinter as ctk

from src.ui.app import App


def main() -> None:
    """Start the desktop application."""
    ctk.set_appearance_mode("Dark")
    ctk.set_default_color_theme("blue")
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
