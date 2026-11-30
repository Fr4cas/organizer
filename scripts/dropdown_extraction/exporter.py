
import os
import tempfile
import tkinter as tk
import unicodedata
from datetime import date, datetime, time
from pathlib import Path
from tkinter import filedialog

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from scripts.dropdown_extraction.extractor import value_display


# --------------------------------------------------
# Configuration
# --------------------------------------------------

PROJECT_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "output" / "dropdown_extracted"

EXPORT_EXTENSION = ".xlsx"
MAX_PART_LENGTH = 40
MAX_NAME_LENGTH = 120
MAX_SHEET_TITLE_LENGTH = 31
MAX_COLUMN_WIDTH = 60

INVALID_FILE_CHARS = '<>:"/\\|?*'
INVALID_SHEET_CHARS = "[]:*?/\\"
RESERVED_FILE_NAMES = {"CON", "PRN", "AUX", "NUL"} | {f"{prefix}{number}" for prefix in ("COM", "LPT") for number in range(1, 10)}

HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")


class ExportError(Exception):

    pass


# --------------------------------------------------
# 1. Filenames and destinations
# --------------------------------------------------

def default_output_dir():

    return DEFAULT_OUTPUT_DIR


def clean_part(text, max_length):

    cleaned = "".join(
        "_" if char in INVALID_FILE_CHARS or ord(char) < 32 else char
        for char in str(text)
    )

    return cleaned.strip()[:max_length].rstrip(". ")


def build_export_name(workbook_name, column_name, value_name):

    parts = [
        clean_part(workbook_name, MAX_PART_LENGTH),
        clean_part(column_name, MAX_PART_LENGTH),
        clean_part(value_name, MAX_PART_LENGTH)
    ]

    stem = "_".join(part for part in parts if part)[:MAX_NAME_LENGTH].rstrip(". ") or "export"

    if stem.upper() in RESERVED_FILE_NAMES:
        stem = f"_{stem}"

    return stem + EXPORT_EXTENSION


def sanitize_file_name(user_text):

    stem = user_text.strip()

    if stem.lower().endswith(EXPORT_EXTENSION):
        stem = stem[:-len(EXPORT_EXTENSION)]

    stem = clean_part(stem, MAX_NAME_LENGTH)

    if not stem:
        return None

    if stem.upper() in RESERVED_FILE_NAMES:
        stem = f"_{stem}"

    return stem + EXPORT_EXTENSION


def unique_path(folder, file_name):

    path = folder / file_name
    stem = Path(file_name).stem
    counter = 2

    # Existing exports are never replaced; a numbered name is used instead
    while path.exists():
        path = folder / f"{stem} ({counter}){EXPORT_EXTENSION}"
        counter += 1

    return path


def pick_output_folder():

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    initial = DEFAULT_OUTPUT_DIR if DEFAULT_OUTPUT_DIR.exists() else PROJECT_ROOT

    try:
        selected = filedialog.askdirectory(
            title="Select an export destination folder",
            initialdir=str(initial)
        )
    finally:
        root.destroy()

    if not selected:
        return None

    return Path(selected).resolve()


# --------------------------------------------------
# 2. Workbook construction
# --------------------------------------------------

def safe_sheet_title(name):

    cleaned = "".join(
        "_" if char in INVALID_SHEET_CHARS else char
        for char in name
    ).strip("'")[:MAX_SHEET_TITLE_LENGTH]

    if cleaned.lower() == "history":
        cleaned = "History_"

    return cleaned or "Sheet"


def write_cell(cell, value):

    cell.value = value

    # Text that starts with "=" must stay text, not become a live formula
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"

    if isinstance(value, datetime):
        cell.number_format = "yyyy-mm-dd" if value.time() == time(0) else "yyyy-mm-dd hh:mm:ss"
    elif isinstance(value, date):
        cell.number_format = "yyyy-mm-dd"
    elif isinstance(value, time):
        cell.number_format = "hh:mm:ss"


def display_width(text):

    # East Asian wide characters (e.g. Chinese) take two columns in Excel
    return sum(2 if unicodedata.east_asian_width(char) in ("W", "F") else 1 for char in text)


def format_sheet(sheet, headers, rows):

    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"

    for number, header in enumerate(headers, start=1):

        texts = [header] + ["" if row[number - 1] is None else value_display(row[number - 1]) for row in rows]
        width = max(display_width(text) for text in texts) + 2

        sheet.column_dimensions[get_column_letter(number)].width = min(max(width, 8), MAX_COLUMN_WIDTH)


def build_workbook(extraction):

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = safe_sheet_title(extraction["worksheet"])

    headers = extraction["headers"]
    rows = [record["values"] for record in extraction["records"]]

    # Header is row 1, so no empty rows come before it
    for row_number, values in enumerate([headers, *rows], start=1):
        for col_number, value in enumerate(values, start=1):
            write_cell(sheet.cell(row=row_number, column=col_number), value)

    format_sheet(sheet, headers, rows)

    return workbook


# --------------------------------------------------
# 3. Export
# --------------------------------------------------

def remove_partial(partial):

    if partial is None:
        return

    try:
        if partial.exists():
            partial.unlink()
    except OSError:
        pass


def export_records(extraction, folder, file_name):

    if folder.exists() and not folder.is_dir():
        raise ExportError(f"The destination is not a folder: {folder}")

    try:
        folder.mkdir(parents=True, exist_ok=True)
    except OSError as error:
        raise ExportError(f"The destination folder cannot be created: {error}") from error

    path = unique_path(folder, file_name)
    partial = None

    # Write to a temporary file first, so a failed export never leaves a partial workbook behind
    try:
        handle, partial_name = tempfile.mkstemp(dir=folder, suffix=".partial")
        os.close(handle)
        partial = Path(partial_name)

        build_workbook(extraction).save(partial)

        # os.rename fails rather than replacing if the name was taken in the meantime
        os.rename(partial, path)

    except OSError as error:
        remove_partial(partial)
        raise ExportError(f"The workbook could not be written: {error}") from error

    except Exception:
        remove_partial(partial)
        raise

    return path
