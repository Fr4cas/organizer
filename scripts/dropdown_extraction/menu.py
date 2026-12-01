


from scripts.dropdown_extraction.workbook_selector import (
    pick_workbooks,
    add_workbooks,
    load_workbook_file,
    load_values_workbook,
    select_worksheets,
    ask_yes_no,
    close_workbook,
    WorkbookLoadError
)
from scripts.dropdown_extraction.dropdown_detector import detect_dropdowns
from scripts.dropdown_extraction.autofilter_detector import detect_autofilters, find_uncached_formulas
from scripts.dropdown_extraction.extractor import attach_number_formats, extract_records
from scripts.dropdown_extraction.standardizer import standardize_worksheet
from scripts.dropdown_extraction.batch_processor import (
    consolidate_original,
    consolidate_standard,
    original_format_problem,
    processed_results,
    standard_gaps,
    summarise_batch,
    unprocessed_result,
    workbook_count,
    workbook_result
)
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
    "1": "Run extraction",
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


def ask_receipt_correction(count):

    print("\n" + "-" * 40)
    print("RECEIPT NUMBER CORRECTION")
    print("-" * 40)

    print(
        f"\nWould you like to correct receipt numbers "
        f"in these {count} extracted records?"
    )

    print("\n[Y] Yes, correct receipt numbers")
    print("[N] No, keep original receipt numbers")

    while True:

        choice = input("\nSelect option (Y/N): ").strip().upper()

        if choice == "Y":
            print("\nReceipt number correction enabled.")
            return True

        if choice == "N":
            print("\nReceipt number correction disabled.")
            return False

        print("Invalid choice. Please enter Y or N.")


def print_extraction_preview(worksheet, column, selected, count):

    print("\nEXTRACTION PREVIEW")
    print(f"\nWorksheet: {worksheet.title}")
    print(f"Selected column: {column['header']}")
    print(f"Selected value: {selected['display']}")
    print(f"\nMatching records: {count}")


def run_extraction(worksheet, column, keep_formats=False, formula_worksheet=None):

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

    # The user chooses once per confirmed extraction whether receipt numbers are corrected
    correct_receipt_numbers = ask_receipt_correction(count)

    # AutoFilter extraction keeps each cell's source number format for export
    if keep_formats:
        attach_number_formats(worksheet, extraction, column["region"]["min_col"], formula_worksheet)

    result = {
        "worksheet": worksheet.title,
        "column": column["header"],
        "value": selected["display"],
        "header_row": column["region"]["header_row"],
        "correct_receipt_numbers": correct_receipt_numbers,
        **extraction
    }

    # Built while the workbook is still open, so mapped columns outside the filter range can be read
    result["standard"] = standardize_worksheet(
        worksheet,
        result,
        keep_formats=keep_formats,
        formula_worksheet=formula_worksheet
    )

    return result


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


def report_uncached_formulas(formula_worksheet, values_worksheet, columns):

    regions = {id(column["region"]): column["region"] for column in columns}.values()

    cells = [
        coordinate
        for region in regions
        for coordinate in find_uncached_formulas(formula_worksheet, values_worksheet, region)
    ]

    if cells:
        shown = ", ".join(cells[:20])
        more = " ..." if len(cells) > 20 else ""
        print(
            f"\nWARNING: {len(cells)} formula cell(s) have no calculated result in the file "
            f"and appear blank: {shown}{more}"
        )


def run_autofilter_selection(worksheet, source):

    # Calculated results come from a second, data-only instance. It is used only for this AutoFilter extraction
    values_workbook = load_values_workbook(source["path"])

    try:
        values_worksheet = values_workbook[worksheet.title]

        result = detect_autofilters(values_worksheet)

        if not result["columns"]:
            print("\nNo AutoFilter or Excel Table filters found in this worksheet.")
            return None

        report_uncached_formulas(worksheet, values_worksheet, result["columns"])

        column = select_autofilter_column(result["columns"])

        if column is None:
            print("Filter column selection cancelled.")
            return None

        return run_extraction(values_worksheet, column, keep_formats=True, formula_worksheet=worksheet)

    finally:
        close_workbook(values_workbook)


# --------------------------------------------------
# 5. Filtering method selection
# --------------------------------------------------

def print_filter_methods():

    print("\nSELECT FILTERING METHOD\n")
    print("[1] Excel AutoFilter")
    print("[2] Data Validation Dropdown")
    print("[B] Back")


def run_filter_method_selection(worksheet, source):

    while True:

        print_filter_methods()

        choice = input("\nSelect option: ").strip().upper()

        if choice == "B":
            return None

        if choice == "1":
            extraction = run_autofilter_selection(worksheet, source)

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
        payload = extraction["standard"]
        print_unmatched_fields(payload["unmatched"])
    else:
        payload = extraction

    run_export_destination(payload, file_name, standard)


def run_export_destination(payload, file_name, standard):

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
# 7. Consolidated export
# --------------------------------------------------

def print_consolidated_export_formats():

    print("\nEXPORT FORMAT\n")
    print("[1] Standardised consolidated export")
    print("[2] Original format export (only when all workbooks have the same columns)")
    print("[3] Cancel export")


def run_consolidated_export(results):

    while True:

        print_consolidated_export_formats()

        choice = input("\nSelect option: ").strip().upper()

        if choice == "3":
            print("Export cancelled.")
            return

        if choice == "1":
            standard = True
            break

        if choice == "2":

            problem = original_format_problem(results)

            if problem:
                print(f"Original format export is not available: {problem}")
                continue

            standard = False
            break

        print("Invalid choice.")

    processed = processed_results(results)
    payload = consolidate_standard(results) if standard else consolidate_original(results)

    file_name = build_export_name(
        f"consolidated_{workbook_count(results)}_workbooks",
        "",
        "",
        suffix="_standard" if standard else ""
    )

    run_export_destination(payload, file_name, standard)


# --------------------------------------------------
# 8. Workbook selection
# --------------------------------------------------

def print_workbook_list(title, paths):

    print(f"\n{title}\n")

    for number, path in enumerate(paths, start=1):
        print(f"[{number}] {path.name}")
        print(f"    {path}")


def select_workbooks():

    selected = []

    print("\nSELECT WORKBOOKS")

    while True:

        print(f"\nSelect {'another' if selected else 'the first'} workbook...")

        picked = pick_workbooks()

        if not picked:

            # Cancelling with nothing selected ends the workflow; otherwise the selection is kept
            if not selected:
                print("No workbooks selected.")
                return []

            print("No workbook added.")

        else:

            added, duplicates = add_workbooks(selected, picked)

            for path in duplicates:
                print(f"Already selected, not added again: {path.name}")

        print_workbook_list("SELECTED WORKBOOKS", selected)

        if not ask_yes_no("\nAdd another workbook? (Y/N): "):
            return selected


def open_sources(paths):

    sources = []

    for path in paths:

        source = {"name": path.name, "path": path, "workbook": None, "reason": None}

        try:
            source["workbook"] = load_workbook_file(path)
        except WorkbookLoadError as error:
            source["reason"] = f"could not be loaded: {error}"

        sources.append(source)

    return sources


def close_sources(sources):

    for source in sources:
        if source["workbook"] is not None:
            close_workbook(source["workbook"])


# --------------------------------------------------
# 9. Workbook and worksheet processing
# --------------------------------------------------

def process_worksheet(source, worksheet, number, total):

    print(f"\nWORKSHEET {number} of {total}: {worksheet.title}")

    try:
        extraction = run_filter_method_selection(worksheet, source)

    except Exception as error:

        # A failing worksheet is reported and the remaining worksheets are still processed
        print(f"Failed: {error}")
        return unprocessed_result(source, "failed", f"unexpected error: {error}", worksheet.title)

    if not extraction:
        print("Skipped: no extraction confirmed.")
        return unprocessed_result(source, "skipped", "no extraction confirmed", worksheet.title)

    extraction["workbook"] = source["path"].stem

    return workbook_result(source, extraction)


def process_workbook(source, number, total):

    print(f"\nWORKBOOK {number} of {total}: {source['name']}")
    print(f"Full path: {source['path']}")

    if source["workbook"] is None:
        print(f"Skipped: {source['reason']}")
        return [unprocessed_result(source, "skipped", source["reason"])]

    worksheets = select_worksheets(source["workbook"], source["name"])

    if worksheets is None:
        print("Skipped: no worksheet selected.")
        return [unprocessed_result(source, "skipped", "no worksheet selected")]

    return [
        process_worksheet(source, worksheet, index, len(worksheets))
        for index, worksheet in enumerate(worksheets, start=1)
    ]


def print_extraction_summary(results, workbook_total):

    summary = summarise_batch(results)

    print("\nEXTRACTION SUMMARY")
    print(f"\nWorkbooks selected: {workbook_total}")
    print(f"Worksheets processed: {summary['processed']} of {summary['selected']}")
    print(f"Worksheets not processed: {summary['not_processed']}")
    print("\nRecords per workbook and worksheet:")

    for number, result in enumerate(results, start=1):

        if result["status"] == "processed":

            extraction = result["extraction"]

            print(
                f"  [{number}] {result['name']} / {result['worksheet']} "
                f"({extraction['column']} = {extraction['value']}): {len(result['records'])} records"
            )

        else:

            where = result["name"] if result["worksheet"] is None else f"{result['name']} / {result['worksheet']}"
            print(f"  [{number}] {where}: {result['status'].upper()} - {result['reason']}")

    print(f"\nTotal extracted records: {summary['records']}")

    gaps = standard_gaps(results)

    if gaps:
        print("\nStandardised fields not found (blank for that workbook's records):")

        for gap in gaps:
            print(f"  {gap['name']} / {gap['worksheet']}: {gap['field']} <- {gap['source']} ({gap['reason']})")


# --------------------------------------------------
# 10. Extraction session
# --------------------------------------------------

def run_extraction_session():

    paths = select_workbooks()

    if not paths:
        return

    print_workbook_list("FINAL WORKBOOK SELECTION", paths)
    print(f"\nTotal workbooks selected: {len(paths)}")

    if not ask_yes_no("\nContinue with these workbooks? (Y/N): "):
        print("Extraction cancelled.")
        return

    print("\nStarting extraction...")

    sources = open_sources(paths)

    try:
        results = []

        for number, source in enumerate(sources, start=1):
            results.extend(process_workbook(source, number, len(sources)))
    finally:
        close_sources(sources)

    print_extraction_summary(results, len(sources))

    summary = summarise_batch(results)

    if summary["processed"] == 0:
        print("\nNo workbook was processed. Nothing to export.")
        return

    if summary["records"] == 0:
        print("\nNo records were extracted from any workbook. No export was created.")
        return

    # A single workbook uses the same export as before; several workbooks are consolidated
    if summary["processed"] == 1:
        run_export_menu(processed_results(results)[0]["extraction"])
    else:
        run_consolidated_export(results)


# --------------------------------------------------
# 11. Interactive loop
# --------------------------------------------------

def run_menu():

    while True:

        print_menu()

        choice = input("\nSelect option: ").strip().upper()

        if choice == "Q":
            return

        if choice == "1":
            run_extraction_session()

        else:
            print("Invalid choice.")
