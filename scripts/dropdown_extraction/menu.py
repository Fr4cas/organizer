

from scripts.dropdown_extraction.workbook_selector import (
    pick_workbook,
    load_workbook_file,
    select_worksheet,
    close_workbook,
    WorkbookLoadError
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
# 2. Workbook and worksheet selection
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

    finally:
        close_workbook(workbook)


# --------------------------------------------------
# 3. Interactive loop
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
