

from scripts.dropdown_extraction.workbook_selector import (
    pick_workbook,
    load_workbook_file,
    select_worksheet,
    close_workbook,
    WorkbookLoadError
)
from scripts.dropdown_extraction.dropdown_detector import detect_dropdowns
from scripts.dropdown_extraction.autofilter_detector import detect_autofilters


# --------------------------------------------------
# Configuration
# --------------------------------------------------

MENU_OPTIONS = {
    "1": "Run dropdown extraction",
    "Q": "Quit",
}


# --------------------------------------------------
# 1. Console display
# --------------------------------------------------

def print_menu():

    print("\nDROPDOWN EXTRACTION")

    for key, label in MENU_OPTIONS.items():
        print(f"[{key}] {label}")


# --------------------------------------------------
# 2. Dropdown column selection
# --------------------------------------------------

def print_skipped_rules(skipped):

    if not skipped:
        return

    print("\nSkipped list validation rules:")

    for rule in skipped:
        print(f"  {rule['sqref']}: {rule['reason']}")


def print_dropdown_columns(columns):

    print("\nAvailable dropdown columns:\n")

    for number, column in enumerate(columns, start=1):
        print(f"[{number}] {column['header']} ({', '.join(column['ranges'])})")

    print("\n[B] Back")


def select_dropdown_column(columns):

    while True:

        print_dropdown_columns(columns)

        choice = input("\nSelect dropdown column: ").strip().upper()

        if choice == "B":
            return None

        if choice.isdigit() and 1 <= int(choice) <= len(columns):
            return columns[int(choice) - 1]

        print("Invalid column number.")


def print_column_choices(column):

    print(f"\nDropdown column: {column['header']} ({', '.join(column['ranges'])})")

    for entry in column["entries"]:

        print(f"\nSource: {entry['source']} ({entry['kind']})")
        print(f"Ranges: {', '.join(entry['ranges'])}")
        print("Available choices:")

        if not entry["choices"]:
            print("  (none)")

        for choice in entry["choices"]:
            print(f"  - {choice}")


def run_dropdown_selection(worksheet):

    result = detect_dropdowns(worksheet)

    print_skipped_rules(result["skipped"])

    if not result["columns"]:
        print("\nNo dropdown lists found in this worksheet.")
        return

    column = select_dropdown_column(result["columns"])

    if column is None:
        print("Dropdown column selection cancelled.")
        return

    print_column_choices(column)


# --------------------------------------------------
# 3. AutoFilter column selection
# --------------------------------------------------

def print_autofilter_columns(columns):

    print("\nAVAILABLE FILTER COLUMNS\n")

    for number, column in enumerate(columns, start=1):
        print(f"[{number}] {column['header']} ({column['range'] or 'no data rows'})")

    print("\n[B] Back")


def select_autofilter_column(columns):

    while True:

        print_autofilter_columns(columns)

        choice = input("\nSelect column: ").strip().upper()

        if choice == "B":
            return None

        if choice.isdigit() and 1 <= int(choice) <= len(columns):
            return columns[int(choice) - 1]

        print("Invalid column number.")


def print_column_values(column):

    print(f"\nFILTER COLUMN: {column['header']} ({column['range'] or 'no data rows'})")
    print(f"Source: {column['source']}")
    print(f"Distinct values: {len(column['values'])}")

    for value in column["values"]:
        print(f"  - {value['display']}")


def run_autofilter_selection(worksheet):

    result = detect_autofilters(worksheet)

    if not result["columns"]:
        print("\nNo AutoFilter or Excel Table filters found in this worksheet.")
        return

    column = select_autofilter_column(result["columns"])

    if column is None:
        print("Filter column selection cancelled.")
        return

    print_column_values(column)


# --------------------------------------------------
# 4. Filtering method selection
# --------------------------------------------------

def print_filter_methods():

    print("\nSELECT FILTERING METHOD\n")
    print("[1] Excel AutoFilter")
    print("[2] Data Validation Dropdown")
    print("[B] Back")


def run_filter_method_selection(worksheet):

    while True:

        print_filter_methods()

        choice = input("\nSelect option: ").strip().upper()

        if choice == "B":
            return

        if choice == "1":
            run_autofilter_selection(worksheet)

        elif choice == "2":
            run_dropdown_selection(worksheet)

        else:
            print("Invalid choice.")


# --------------------------------------------------
# 5. Workbook and worksheet selection
# --------------------------------------------------

def run_workbook_selection():

    path = pick_workbook()

    if path is None:
        print("No workbook selected.")
        return

    print(f"\nSelected workbook: {path.name}")
    print(f"Full path: {path}")

    try:
        workbook = load_workbook_file(path)
    except WorkbookLoadError as error:
        print(f"Could not load workbook: {error}")
        return

    try:
        worksheet = select_worksheet(workbook)

        if worksheet is None:
            print("Worksheet selection cancelled.")
            return

        print(f"\nSelected worksheet: {worksheet.title}")
        print("Workbook loaded successfully.")

        run_filter_method_selection(worksheet)

    finally:
        close_workbook(workbook)


# --------------------------------------------------
# 6. Interactive loop
# --------------------------------------------------

def run_menu():

    while True:

        print_menu()

        choice = input("\nSelect option: ").strip().upper()

        if choice == "Q":
            return

        if choice == "1":
            run_workbook_selection()

        else:
            print("Invalid choice.")
