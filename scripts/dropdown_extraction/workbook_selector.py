

from pathlib import Path
import os

import tkinter as tk
from tkinter import filedialog

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException


# --------------------------------------------------
# Configuration
# --------------------------------------------------

SUPPORTED_EXTENSIONS = (".xlsx", ".xlsm")

# Encrypted (password-protected) OOXML files and legacy .xls files use this
# OLE container signature instead of the zip signature used by .xlsx/.xlsm
OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


class WorkbookLoadError(Exception):

    pass


# --------------------------------------------------
# 1. Workbook selection
# --------------------------------------------------

def file_identity(path):

    try:
        info = os.stat(path)
    except OSError:
        info = None

    # The same file reached through a mapped drive or a network (UNC) path shares its volume and file index
    if info is not None and info.st_ino:
        return ("file", info.st_dev, info.st_ino)

    return ("path", os.path.normcase(os.path.abspath(path)))


def add_workbooks(selected, candidates):

    # Adds to the selected list in place and keeps everything already selected
    known = {file_identity(path) for path in selected}
    added = []
    duplicates = []

    for path in candidates:

        identity = file_identity(path)

        if identity in known:
            duplicates.append(path)
            continue

        known.add(identity)
        selected.append(path)
        added.append(path)

    return added, duplicates


def pick_workbooks():

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    try:
        selected = filedialog.askopenfilenames(
            title="Select Excel workbooks",
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm")]
        )
    finally:
        root.destroy()

    if not selected:
        return None

    # Paths keep the order in which the dialog returned them
    return [Path(path).resolve() for path in selected]


# --------------------------------------------------
# 2. Workbook loading
# --------------------------------------------------

def load_workbook_file(path):

    if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise WorkbookLoadError("Unsupported file type. Select a .xlsx or .xlsm file.")

    try:
        with path.open("rb") as file:
            signature = file.read(len(OLE_SIGNATURE))
    except OSError as error:
        raise WorkbookLoadError(f"The file could not be read: {error}")

    if signature == OLE_SIGNATURE:
        raise WorkbookLoadError(
            "The workbook is password-protected or uses an unsupported format."
        )

    try:
        # keep_vba preserves the macro project of .xlsm files; the workbook is
        # only read here and is never saved back to disk
        return openpyxl.load_workbook(path, keep_vba=path.suffix.lower() == ".xlsm")

    except InvalidFileException as error:
        raise WorkbookLoadError(f"The workbook is not a valid Excel file: {error}")

    except Exception as error:
        # openpyxl raises many different exception types for damaged XML,
        # so any remaining failure is reported as a corrupted workbook
        raise WorkbookLoadError(f"The workbook is corrupted or could not be read: {error}")


def load_values_workbook(path):

    # Calculated results of formula cells. Used only for AutoFilter extraction and never saved
    try:
        return openpyxl.load_workbook(path, data_only=True)

    except Exception as error:
        raise WorkbookLoadError(f"The calculated values could not be read: {error}")


def close_workbook(workbook):

    workbook.close()

    # keep_vba opens a separate in-memory archive that workbook.close() does not release
    if getattr(workbook, "vba_archive", None):
        workbook.vba_archive.close()


# --------------------------------------------------
# 3. Worksheet selection
# --------------------------------------------------

def ask_yes_no(question):

    while True:

        answer = input(question).strip().upper()

        if answer == "Y":
            return True

        if answer == "N":
            return False

        print("Please enter Y or N.")


def print_worksheet_menu(sheet_names):

    print("\nAVAILABLE WORKSHEETS\n")

    for number, name in enumerate(sheet_names, start=1):
        print(f"[{number}] {name}")

    print("\n[A] Select all worksheets")
    print("[B] Back")


def parse_worksheet_numbers(text, sheet_count):

    # Returns (0-based indexes in workbook order, error message); the order entered does not matter
    cleaned = text.strip().upper()

    if cleaned == "A":
        return list(range(sheet_count)), None

    numbers = []

    for part in (item.strip() for item in cleaned.split(",")):

        if not part.isdigit():
            return None, f"Invalid worksheet entry: '{part}'"

        number = int(part)

        if not 1 <= number <= sheet_count:
            return None, f"Invalid worksheet number: {number}"

        if number in numbers:
            return None, f"Duplicate worksheet number: {number}"

        numbers.append(number)

    return sorted(number - 1 for number in numbers), None


def print_selected_worksheets(workbook_name, worksheets):

    print("\nSELECTED WORKSHEETS")
    print(f"\nWorkbook: {workbook_name}\n")

    for number, worksheet in enumerate(worksheets, start=1):
        print(f"[{number}] {worksheet.title}")

    print(f"\nTotal worksheets selected: {len(worksheets)}")


def select_worksheets(workbook, workbook_name):

    sheet_names = workbook.sheetnames

    while True:

        print_worksheet_menu(sheet_names)

        choice = input("\nSelect worksheets (e.g. 1,3): ").strip().upper()

        if choice == "B":
            return None

        indexes, error = parse_worksheet_numbers(choice, len(sheet_names))

        if error:
            print(error)
            continue

        worksheets = [workbook[sheet_names[index]] for index in indexes]

        print_selected_worksheets(workbook_name, worksheets)

        if ask_yes_no("\nContinue with these worksheets? (Y/N): "):
            return worksheets
