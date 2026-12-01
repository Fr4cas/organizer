
from datetime import date, datetime, time

from openpyxl.utils import get_column_letter


# --------------------------------------------------
# Configuration
# --------------------------------------------------

BLANK_LABEL = "(Blanks)"
EMPTY_TEXT_LABEL = "(Empty text)"


# --------------------------------------------------
# 1. Value identity and display
# --------------------------------------------------

def format_value(value):

    # Excel stores whole numbers as floats internally, e.g. 3.0 displays as 3
    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value)


def value_key(value):

    # Keys keep types apart, so the number 1 and the text "1" stay distinct
    if value is None:
        return ("blank",)

    if isinstance(value, str) and value == "":
        return ("empty text",)

    if isinstance(value, bool):
        return ("bool", value)

    if isinstance(value, (int, float)):
        return ("number", float(value))

    if isinstance(value, (date, time)):
        return (type(value).__name__, value)

    return ("text", str(value))


def value_display(value):

    if value is None:
        return BLANK_LABEL

    if isinstance(value, str) and value == "":
        return EMPTY_TEXT_LABEL

    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"

    if isinstance(value, (int, float)):
        return format_value(value)

    if isinstance(value, datetime):
        if value.time() == time(0):
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M:%S")

    if isinstance(value, date):
        return value.isoformat()

    if isinstance(value, time):
        return value.strftime("%H:%M:%S")

    return str(value)


# --------------------------------------------------
# 2. Row spans
# --------------------------------------------------

def merge_spans(spans):

    merged = []

    for first, last in sorted(spans):

        if merged and first <= merged[-1][1] + 1:
            merged[-1] = (merged[-1][0], max(merged[-1][1], last))
        else:
            merged.append((first, last))

    return merged


# --------------------------------------------------
# 3. Record extraction
# --------------------------------------------------

def read_headers(worksheet, region):

    headers = []

    for col in range(region["min_col"], region["max_col"] + 1):

        value = None

        if region["header_row"] is not None:
            value = worksheet.cell(row=region["header_row"], column=col).value

        if value is None or str(value).strip() == "":
            headers.append(get_column_letter(col))
        else:
            headers.append(str(value).strip())

    return headers


def extract_records(worksheet, column, selected):

    region = column["region"]
    target = value_key(selected["value"])
    index = column["col"] - region["min_col"]

    records = []

    # Spans are merged so overlapping ranges cannot return the same row twice
    for first, last in merge_spans(region["row_spans"]):

        rows = worksheet.iter_rows(
            min_row=first,
            max_row=last,
            min_col=region["min_col"],
            max_col=region["max_col"],
            values_only=True
        )

        for row_number, values in enumerate(rows, start=first):

            if value_key(values[index]) == target:
                records.append({"row": row_number, "values": list(values)})

    return {"headers": read_headers(worksheet, region), "records": records}


def is_formula_cell(cell):

    # openpyxl marks real formulas with data_type "f"; text that merely starts with "=" is stored as text
    return cell.data_type == "f"


def attach_number_formats(worksheet, extraction, min_col, formula_worksheet=None):

    # Each cell's source number format travels with its record, so receipt numbers and dates export as they display
    width = len(extraction["headers"])

    for record in extraction["records"]:
        record["formats"] = [
            worksheet.cell(row=record["row"], column=min_col + offset).number_format
            for offset in range(width)
        ]

        # Formula status comes from the original workbook, because the data-only cell holds only the result
        if formula_worksheet is not None:
            record["is_formula"] = [
                is_formula_cell(formula_worksheet.cell(row=record["row"], column=min_col + offset))
                for offset in range(width)
            ]
