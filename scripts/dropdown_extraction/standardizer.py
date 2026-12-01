
from scripts.dropdown_extraction.extractor import is_formula_cell

# Target structure and source mapping. Source columns are matched by header text, never by position.
TARGET_FIELDS = [
    {"column": "A", "field": "recvNum", "header": "收文單號", "source": "收文日編號"},
    {"column": "B", "field": "recvDate", "header": "收文日期", "source": "收文日期"},
    {"column": "C", "field": "fromNum", "header": "來文字號", "source": "來文字號"},
    {"column": "D", "field": "fromDate", "header": "來文日期", "source": "來文日期"},
    {"column": "E", "field": "fromObj", "header": "發文機關", "source": "來文單位"},
    {"column": "F", "field": "docuType", "header": "文別", "source": "正、副本"},
    {"column": "G", "field": "pSubject", "header": "主旨", "source": "主旨"},
    {"column": "H", "field": "deptCode", "header": "收文部門", "source": "工地別"},
]


# --------------------------------------------------
# 1. Source header matching
# --------------------------------------------------

def find_source_index(headers, source_header):

    matches = [index for index, header in enumerate(headers) if header == source_header]

    if not matches:
        return None, "source column not found"

    # A repeated header cannot be resolved safely, so the target is left blank
    if len(matches) > 1:
        return None, "source header appears more than once"

    return matches[0], None


def find_target_index(headers, target):

    index, reason = find_source_index(headers, target["source"])

    # The fallback is tried only when the configured heading is absent; an ambiguous heading is never replaced
    if reason != "source column not found" or target["header"] == target["source"]:
        return index, reason, target["source"]

    index, reason = find_source_index(headers, target["header"])

    return index, reason, f"{target['source']} or {target['header']}"


def map_target_fields(headers):

    mapping = []
    unmatched = []

    for target in TARGET_FIELDS:

        index, reason, label = find_target_index(headers, target)

        mapping.append(index)

        if reason:
            unmatched.append({"field": target["field"], "source": label, "reason": reason})

    return mapping, unmatched


# --------------------------------------------------
# 2. Record transformation
# --------------------------------------------------

def build_template(worksheet_name, records, unmatched, correct_receipt_numbers=False):

    # The output always has the same eight fields in the same order, whatever the source columns were
    return {
        "worksheet": worksheet_name,
        "headers": [target["field"] for target in TARGET_FIELDS],
        "chinese_headers": [target["header"] for target in TARGET_FIELDS],
        "records": records,
        "unmatched": unmatched,
        "correct_receipt_numbers": correct_receipt_numbers
    }


def standardize_records(extraction):

    mapping, unmatched = map_target_fields(extraction["headers"])

    records = []

    for record in extraction["records"]:

        values = [
            record["values"][index] if index is not None else None
            for index in mapping
        ]

        # Other keys such as the source workbook name travel with the record
        records.append({**record, "values": values})

    return build_template(
        extraction["worksheet"],
        records,
        unmatched,
        extraction.get("correct_receipt_numbers", False)
    )


# --------------------------------------------------
# 3. Whole-sheet standardisation
# --------------------------------------------------

def read_sheet_headers(worksheet, header_row):

    headers = []

    # Every column of the sheet is searched, not only the filter range, so a source column is never missed
    for col in range(1, worksheet.max_column + 1):

        value = worksheet.cell(row=header_row, column=col).value

        if value is None or str(value).strip() == "":
            headers.append(None)
        else:
            headers.append(str(value).strip())

    return headers


def standardize_worksheet(worksheet, extraction, keep_formats=False, formula_worksheet=None):

    # Without a header row (e.g. a Data Validation region on row 1) only the extracted columns are available
    if extraction["header_row"] is None:
        return standardize_records(extraction)

    headers = read_sheet_headers(worksheet, extraction["header_row"])
    mapping, unmatched = map_target_fields(headers)

    records = []

    for record in extraction["records"]:

        values = [
            worksheet.cell(row=record["row"], column=index + 1).value if index is not None else None
            for index in mapping
        ]

        standard_record = {**record, "values": values}

        # Only the AutoFilter path asks for source formats; other paths keep their output unchanged
        if keep_formats:
            standard_record["formats"] = [
                worksheet.cell(row=record["row"], column=index + 1).number_format if index is not None else None
                for index in mapping
            ]

        # Formula status is read from the original workbook at each mapped source column
        if formula_worksheet is not None:
            standard_record["is_formula"] = [
                is_formula_cell(formula_worksheet.cell(row=record["row"], column=index + 1)) if index is not None else False
                for index in mapping
            ]

        records.append(standard_record)

    return build_template(
        extraction["worksheet"],
        records,
        unmatched,
        extraction.get("correct_receipt_numbers", False)
    )
