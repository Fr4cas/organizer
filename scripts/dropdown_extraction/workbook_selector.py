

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


def close_workbook(workbook):

    workbook.close()

    # keep_vba opens a separate in-memory archive that workbook.close() does not release
    if getattr(workbook, "vba_archive", None):
        workbook.vba_archive.close()


# --------------------------------------------------
# 3. Worksheet selection
# --------------------------------------------------

def print_worksheet_menu(sheet_names):

    print("\nAvailable worksheets:\n")

    for number, name in enumerate(sheet_names, start=1):
        print(f"[{number}] {name}")

    print("\n[B] Back")


def select_worksheet(workbook):

    sheet_names = workbook.sheetnames

    while True:

        print_worksheet_menu(sheet_names)

        choice = input("\nSelect worksheet: ").strip().upper()

        if choice == "B":
            return None

        if choice.isdigit() and 1 <= int(choice) <= len(sheet_names):
            return workbook[sheet_names[int(choice) - 1]]

        print("Invalid worksheet number.")
