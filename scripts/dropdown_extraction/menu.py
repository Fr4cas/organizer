


from scripts.dropdown_extraction.workbook_selector import (
    pick_workbook,
    load_workbook_file,
    select_worksheet,
    close_workbook,
    WorkbookLoadError
)
from scripts.dropdown_extraction.dropdown_detector import detect_dropdowns
from scripts.dropdown_extraction.autofilter_detector import detect_autofilters
from scripts.dropdown_extraction.extractor import extract_records
from scripts.dropdown_extraction.standardizer import standardize_records
from scripts.dropdown_extraction.exporter import (
    build_export_name,
    default_output_dir,
    export_records,
    pick_output_folder,
    sanitize_file_name,
    ExportError
)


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
# 2. Shared value selection and extraction
# --------------------------------------------------

def print_values(values):

    print("\nAVAILABLE VALUES\n")

    for number, value in enumerate(values, start=1):
        print(f"[{number}] {value['display']}")

    print("\n[B] Back")


def select_value(values):

    while True:

        print_values(values)

        choice = input("\nSelect value: ").strip().upper()

        if choice == "B":
            return None

        if choice.isdigit() and 1 <= int(choice) <= len(values):
            return values[int(choice) - 1]

        print("Invalid value number.")


def print_extraction_preview(worksheet, column, selected, count):

    print("\nEXTRACTION PREVIEW")
    print(f"\nWorksheet: {worksheet.title}")
    print(f"Selected column: {column['header']}")
    print(f"Selected value: {selected['display']}")
    print(f"\nMatching records: {count}")


def run_extraction(worksheet, column):

    if not column["values"]:
        print("\nNo values are available in this column.")
        return None

    selected = select_value(column["values"])

    if selected is None:
        print("Value selection cancelled.")
        return None

    extraction = extract_records(worksheet, column, selected)
    count = len(extraction["records"])

    print_extraction_preview(worksheet, column, selected, count)

    if count == 0:
        print("\nNo matching records.")
        return None

    if input("\nProceed with extraction? (Y/N): ").strip().upper() != "Y":
        print("Extraction cancelled.")
        return None

    print(f"\nExtraction confirmed. {count} records ready for export.")

    return {
        "worksheet": worksheet.title,
        "column": column["header"],
        "value": selected["display"],
        **extraction
    }


# --------------------------------------------------
# 3. Data Validation dropdown selection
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


def run_dropdown_selection(worksheet):

    result = detect_dropdowns(worksheet)

    print_skipped_rules(result["skipped"])

    if not result["columns"]:
        print("\nNo dropdown lists found in this worksheet.")
        return None

    column = select_dropdown_column(result["columns"])

    if column is None:
        print("Dropdown column selection cancelled.")
        return None

    return run_extraction(worksheet, column)


# --------------------------------------------------
# 4. AutoFilter column selection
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


def run_autofilter_selection(worksheet):

    result = detect_autofilters(worksheet)

    if not result["columns"]:
        print("\nNo AutoFilter or Excel Table filters found in this worksheet.")
        return None

    column = select_autofilter_column(result["columns"])

    if column is None:
        print("Filter column selection cancelled.")
        return None

    return run_extraction(worksheet, column)


# --------------------------------------------------
# 5. Filtering method selection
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
            return None

        if choice == "1":
            extraction = run_autofilter_selection(worksheet)

        elif choice == "2":
            extraction = run_dropdown_selection(worksheet)

        else:
            print("Invalid choice.")
            continue

        # A confirmed extraction ends the filtering stage
        if extraction:
            return extraction


# --------------------------------------------------
# 6. Export
# --------------------------------------------------

def print_export_options(file_name):

    print("\nEXPORT OPTIONS")
    print(f"\nFilename: {file_name}")
    print(f"Default destination: {default_output_dir()}\n")
    print("[1] Export to default output folder")
    print("[2] Choose a different destination folder")
    print("[3] Change filename")
    print("[4] Cancel export")


def change_file_name(file_name):

    new_name = sanitize_file_name(input("\nNew filename: "))

    if new_name is None:
        print("Filename not changed.")
        return file_name

    print(f"Filename set to: {new_name}")
    return new_name


def print_export_completed(path, extraction):

    print("\nEXPORT COMPLETED")
    print(f"\nFilename: {path.name}")
    print(f"Records exported: {len(extraction['records'])}")
    print(f"Columns exported: {len(extraction['headers'])}")
    print(f"Output location: {path}")


def print_export_formats():

    print("\nEXPORT FORMAT\n")
    print("[1] Original format export")
    print("[2] Standardised format export")
    print("[3] Cancel export")


def select_export_format():

    while True:

        print_export_formats()

        choice = input("\nSelect option: ").strip().upper()

        if choice == "1":
            return "original"

        if choice == "2":
            return "standard"

        if choice == "3":
            return None

        print("Invalid choice.")


def print_unmatched_fields(unmatched):

    if not unmatched:
        return

    print("\nSource columns not found (target columns will be blank):")

    for item in unmatched:
        print(f"  {item['field']} <- {item['source']} ({item['reason']})")


def run_export_menu(extraction):

    export_format = select_export_format()

    if export_format is None:
        print("Export cancelled.")
        return

    standard = export_format == "standard"

    # The filename is built from the source extraction, which carries the workbook name
    file_name = build_export_name(
        extraction["workbook"],
        extraction["column"],
        extraction["value"],
        suffix="_standard" if standard else ""
    )

    if standard:
        payload = standardize_records(extraction)
        print_unmatched_fields(payload["unmatched"])
    else:
        payload = extraction

    while True:

        print_export_options(file_name)

        choice = input("\nSelect option: ").strip().upper()

        if choice == "1":
            destination = default_output_dir()

        elif choice == "2":

            destination = pick_output_folder()

            if destination is None:
                print("Folder selection cancelled.")
                continue

        elif choice == "3":
            file_name = change_file_name(file_name)
            continue

        elif choice == "4":
            print("Export cancelled.")
            return

        else:
            print("Invalid choice.")
            continue

        count = len(payload["records"])

        if input(f"\nExport {count} records to {destination / file_name}? (Y/N): ").strip().upper() != "Y":
            print("Export not confirmed.")
            continue

        try:
            path = export_records(payload, destination, file_name, standard=standard)
        except ExportError as error:
            print(f"Export failed: {error}")
            continue

        if path.name != file_name:
            print(f"A file with this name already exists. Saved as: {path.name}")

        print_export_completed(path, payload)
        input("\nPress Enter to return to the main menu...")
        return


# --------------------------------------------------
# 7. Workbook and worksheet selection
# --------------------------------------------------

def run_workbook_selection():

    path = pick_workbook()

    if path is None:
        print("No workbook selected.")
        return None

    print(f"\nSelected workbook: {path.name}")
    print(f"Full path: {path}")

    try:
        workbook = load_workbook_file(path)
    except WorkbookLoadError as error:
        print(f"Could not load workbook: {error}")
        return None

    try:
        worksheet = select_worksheet(workbook)

        if worksheet is None:
            print("Worksheet selection cancelled.")
            return None

        print(f"\nSelected worksheet: {worksheet.title}")
        print("Workbook loaded successfully.")

        extraction = run_filter_method_selection(worksheet)

        if extraction:
            extraction["workbook"] = path.stem
            run_export_menu(extraction)

    finally:
        close_workbook(workbook)


# --------------------------------------------------
# 8. Interactive loop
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
