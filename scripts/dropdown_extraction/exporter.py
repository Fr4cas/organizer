
import os
import re
import tempfile
import tkinter as tk
import unicodedata
from datetime import date, datetime, time
from math import ceil
from pathlib import Path
from tkinter import filedialog

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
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
STANDARD_ENGLISH_FILL = PatternFill("solid", fgColor="DDEBF7")
STANDARD_CHINESE_FILL = PatternFill("solid", fgColor="BDD7EE")
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
)
STANDARD_SUBJECT_FIELD = "pSubject"
STANDARD_SUBJECT_WIDTH = 60
STANDARD_MAX_WIDTH = 30
RECEIPT_HEADERS = ("收文日編號", "收文單號")
RECEIPT_PREFIXED_PATTERN = re.compile(r"2300A-([0-9]{6})-([0-9]{3})")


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


def build_export_name(workbook_name, column_name, value_name, suffix=""):

    parts = [
        clean_part(workbook_name, MAX_PART_LENGTH),
        clean_part(column_name, MAX_PART_LENGTH),
        clean_part(value_name, MAX_PART_LENGTH)
    ]

    stem = "_".join(part for part in parts if part)[:MAX_NAME_LENGTH].rstrip(". ") or "export"

    if stem.upper() in RESERVED_FILE_NAMES:
        stem = f"_{stem}"

    return stem + suffix + EXPORT_EXTENSION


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


def format_formula_receipt(value):

    # A calculated receipt number is YYMMDD followed by a sequence of two or three digits.
    # The sequence is read as a number and written with at least two digits (250701009 -> 250701-09)
    if isinstance(value, float) and value.is_integer():
        value = int(value)

    if isinstance(value, bool):
        return None

    # A 2300A- prefixed receipt number loses its prefix; the whole sequence is kept (2300A-111111-100 -> 111111-100)
    if isinstance(value, str):
        prefixed = RECEIPT_PREFIXED_PATTERN.fullmatch(value)

        if prefixed:
            return f"{prefixed.group(1)}-{int(prefixed.group(2)):02d}"

    if isinstance(value, int):
        text = str(value)
    elif isinstance(value, str):
        text = value
    else:
        return None

    # Anything that is not eight or nine ASCII digits is left unchanged (this also rejects negatives)
    if len(text) not in (8, 9) or not (text.isascii() and text.isdigit()):
        return None

    date_part = text[:6]
    sequence_number = int(text[6:])

    return f"{date_part}-{sequence_number:02d}"


def receipt_cell_value(value, number_format, correct_receipt_numbers):

    # The user's choice alone decides whether a receipt number is corrected; formula status does not
    if correct_receipt_numbers:
        formatted = format_formula_receipt(value)

        if formatted is not None:
            return formatted, "@"

    return value, number_format


def write_cell(cell, value, date_separator="-", number_format=None):

    cell.value = value

    # Text that starts with "=" must stay text, not become a live formula
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"

    # The source workbook's own format wins when there is one; otherwise the default date formats apply
    if number_format and number_format != "General":
        cell.number_format = number_format
    elif isinstance(value, datetime):
        cell.number_format = (
            f"yyyy{date_separator}mm{date_separator}dd"
            if value.time() == time(0)
            else f"yyyy{date_separator}mm{date_separator}dd hh:mm:ss"
        )
    elif isinstance(value, date):
        cell.number_format = f"yyyy{date_separator}mm{date_separator}dd"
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
    formats = [record.get("formats") for record in extraction["records"]]

    # Each record carries its own extraction's choice; a single extraction falls back to its own setting
    corrections = [
        record.get("correct_receipt_numbers", extraction.get("correct_receipt_numbers", False))
        for record in extraction["records"]
    ]

    # The receipt number column is found by either of its headers, not by position; ambiguous matches are left alone
    receipt_matches = [index for index, header in enumerate(headers) if header in RECEIPT_HEADERS]
    receipt_index = receipt_matches[0] if len(receipt_matches) == 1 else None

    # Header is row 1, so no empty rows come before it
    for row_number, values in enumerate([headers, *rows], start=1):
        row_formats = formats[row_number - 2] if row_number > 1 else None
        correct = corrections[row_number - 2] if row_number > 1 else False
        for col_number, value in enumerate(values, start=1):
            number_format = row_formats[col_number - 1] if row_formats else None
            if col_number - 1 == receipt_index:
                value, number_format = receipt_cell_value(value, number_format, correct)
            write_cell(sheet.cell(row=row_number, column=col_number), value, number_format=number_format)

    format_sheet(sheet, headers, rows)

    return workbook


def format_standard_sheet(sheet, headers, rows):

    column_count = len(headers)
    last_column = get_column_letter(column_count)
    last_row = 2 + len(rows)

    for row_index, fill in ((1, STANDARD_ENGLISH_FILL), (2, STANDARD_CHINESE_FILL)):
        for cell in sheet[row_index]:
            cell.font = Font(bold=True)
            cell.fill = fill
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    subject_index = headers.index(STANDARD_SUBJECT_FIELD)

    for row in sheet.iter_rows(min_row=3, max_row=last_row, max_col=column_count):
        for cell in row:
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=cell.column - 1 == subject_index)

    sheet.freeze_panes = "A3"
    sheet.auto_filter.ref = f"A2:{last_column}{last_row}"

    for number in range(1, column_count + 1):

        if number - 1 == subject_index:
            width = STANDARD_SUBJECT_WIDTH
        else:
            texts = [sheet.cell(row=1, column=number).value, sheet.cell(row=2, column=number).value]
            texts += ["" if row[number - 1] is None else value_display(row[number - 1]) for row in rows]
            width = min(max(display_width(str(text)) for text in texts) + 2, STANDARD_MAX_WIDTH)

        sheet.column_dimensions[get_column_letter(number)].width = max(width, 10)

    # Excel does not fit wrapped rows automatically when the file is written, so set the height for long subjects
    for row_number, row in enumerate(rows, start=3):

        text = "" if row[subject_index] is None else value_display(row[subject_index])
        lines = ceil(display_width(text) / STANDARD_SUBJECT_WIDTH) if text else 1

        if lines > 1:
            sheet.row_dimensions[row_number].height = 15 * lines


def build_standard_workbook(standard):

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = safe_sheet_title(standard["worksheet"])

    rows = [record["values"] for record in standard["records"]]
    formats = [record.get("formats") for record in standard["records"]]

    # Each record carries its own extraction's choice; a single extraction falls back to the standard payload setting
    corrections = [
        record.get("correct_receipt_numbers", standard.get("correct_receipt_numbers", False))
        for record in standard["records"]
    ]

    # Row 1 holds the English field names and row 2 the Chinese headers; data starts in row 3
    for col_number, value in enumerate(standard["headers"], start=1):
        write_cell(sheet.cell(row=1, column=col_number), value)

    for col_number, value in enumerate(standard["chinese_headers"], start=1):
        write_cell(sheet.cell(row=2, column=col_number), value)

    # recvNum is always the first standard column, so only that column can be a corrected receipt number
    for row_number, values in enumerate(rows, start=3):
        row_formats = formats[row_number - 3]
        correct = corrections[row_number - 3]
        for col_number, value in enumerate(values, start=1):
            number_format = row_formats[col_number - 1] if row_formats else None
            if col_number == 1:
                value, number_format = receipt_cell_value(value, number_format, correct)
            write_cell(
                sheet.cell(row=row_number, column=col_number),
                value,
                date_separator="/",
                number_format=number_format
            )

    format_standard_sheet(sheet, standard["headers"], rows)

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


def export_records(extraction, folder, file_name, standard=False):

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

        workbook = build_standard_workbook(extraction) if standard else build_workbook(extraction)
        workbook.save(partial)

        # os.rename fails rather than replacing if the name was taken in the meantime
        os.rename(partial, path)

    except OSError as error:
        remove_partial(partial)
        raise ExportError(f"The workbook could not be written: {error}") from error

    except Exception:
        remove_partial(partial)
        raise

    return path
