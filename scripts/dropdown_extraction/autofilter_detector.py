
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange

from scripts.dropdown_extraction.extractor import value_key, value_display


# --------------------------------------------------
# 1. Filter range discovery
# --------------------------------------------------

def find_filter_ranges(worksheet):

    filter_ranges = []

    if worksheet.auto_filter.ref:
        filter_ranges.append({
            "source": "AutoFilter",
            "ref": worksheet.auto_filter.ref,
            "header_rows": 1,
            "totals_rows": 0,
            "table_columns": None
        })

    for table in worksheet.tables.values():

        # A table without an autoFilter element shows no filter buttons
        if table.autoFilter is None:
            continue

        filter_ranges.append({
            "source": f"Table {table.name}",
            "ref": table.ref,
            "header_rows": table.headerRowCount if table.headerRowCount is not None else 1,
            "totals_rows": table.totalsRowCount or 0,
            "table_columns": table.tableColumns
        })

    return filter_ranges


# --------------------------------------------------
# 2. Headers and data ranges
# --------------------------------------------------

def read_header(worksheet, filter_range, col, index, header_row):

    if header_row is not None:

        value = worksheet.cell(row=header_row, column=col).value

        if value is not None and str(value).strip():
            return str(value).strip()

    # Table column names are the authoritative header text when the cell is empty
    table_columns = filter_range["table_columns"]

    if table_columns and index < len(table_columns):
        return table_columns[index].name

    return get_column_letter(col)


def build_filter_columns(worksheet, filter_range):

    bounds = CellRange(filter_range["ref"])

    header_row = bounds.min_row if filter_range["header_rows"] else None
    first_row = bounds.min_row + filter_range["header_rows"]
    last_row = bounds.max_row - filter_range["totals_rows"]

    has_data = last_row >= first_row

    # The whole filter range is one extraction region: every column of the range, rows below the header
    region = {
        "header_row": header_row,
        "min_col": bounds.min_col,
        "max_col": bounds.max_col,
        "row_spans": [(first_row, last_row)] if has_data else []
    }

    columns = []

    for index, col in enumerate(range(bounds.min_col, bounds.max_col + 1)):

        letter = get_column_letter(col)

        if has_data:
            data_range = CellRange(min_col=col, min_row=first_row, max_col=col, max_row=last_row).coord
            values = collect_distinct_values(worksheet, col, first_row, last_row)
        else:
            data_range = None
            values = []

        columns.append({
            "col": col,
            "letter": letter,
            "header": read_header(worksheet, filter_range, col, index, header_row),
            "range": data_range,
            "source": filter_range["source"],
            "values": values,
            "region": region
        })

    return columns


# --------------------------------------------------
# 3. Distinct values
# --------------------------------------------------

def collect_distinct_values(worksheet, col, first_row, last_row):

    distinct = {}

    rows = worksheet.iter_rows(
        min_row=first_row,
        max_row=last_row,
        min_col=col,
        max_col=col,
        values_only=True
    )

    # Dict insertion order keeps values in their order of first appearance
    for (value,) in rows:

        key = value_key(value)

        if key not in distinct:
            distinct[key] = {"value": value, "display": value_display(value)}

    return list(distinct.values())


# --------------------------------------------------
# 4. Detection
# --------------------------------------------------

def detect_autofilters(worksheet):

    columns = []

    for filter_range in find_filter_ranges(worksheet):
        columns.extend(build_filter_columns(worksheet, filter_range))

    return {"columns": columns}
