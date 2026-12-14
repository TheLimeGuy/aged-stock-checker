"""Portable path discovery helpers for Aged Stock Checker."""

from __future__ import annotations

import sys
from pathlib import Path

DEFAULT_SALES_FILENAME = "SALESAN.TXT"
DEFAULT_STOCK_FILENAME = "STOCK.TXT"


def get_app_directory() -> Path:
    """Return the directory containing the running executable or project root."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def find_file_case_insensitive(directory: Path, target_name: str) -> Path | None:
    """Find a file in `directory` matching `target_name` regardless of casing."""
    if not directory.is_dir():
        return None

    exact = directory / target_name
    if exact.is_file():
        return exact

    target_lower = target_name.lower()
    try:
        for entry in directory.iterdir():
            if entry.is_file() and entry.name.lower() == target_lower:
                return entry
    except OSError:
        return None
    return None


def discover_fincon_files(directory: Path) -> tuple[Path | None, Path | None]:
    """Locate SALESAN.TXT and STOCK.TXT inside `directory`."""
    sales_path = find_file_case_insensitive(directory, DEFAULT_SALES_FILENAME)
    stock_path = find_file_case_insensitive(directory, DEFAULT_STOCK_FILENAME)
    return sales_path, stock_path
