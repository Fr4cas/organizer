
import re

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange

from scripts.dropdown_extraction.extractor import value_key, value_display


# --------------------------------------------------
# Configuration
# --------------------------------------------------

LIST_TYPE = "list"

# Matches A1, $A$1, A1:A5 and optionally prefixed by a sheet name ('Sheet name'!A1:A5)
RANGE_PATTERN = re.compile(
    r"^(?:(?P<sheet>'(?:[^']|'')+'|[^'!\[\]]+)!)?"
    r"(?P<cells>\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)$",
    re.IGNORECASE
)

NAME_PATTERN = re.compile(r"^[A-Za-z_\\][A-Za-z0-9_.]*$")


class UnsupportedSource(Exception):

    pass


# --------------------------------------------------
# 1. Source resolution
# --------------------------------------------------

def parse_direct_list(formula):

    # Excel stores a literal quote inside a direct list as ""
    return formula[1:-1].replace('""', '"').split(",")


def make_choice(value):

    # Choices keep their typed value so they match cells of the same type
    return {"value": value, "display": value_display(value)}


def find_sheet(workbook, name):

    for sheet in workbook.worksheets:
        if sheet.title.lower() == name.lower():
            return sheet

    return None


def find_defined_name(name, worksheet):

    # Worksheet-scoped names take precedence over workbook-level names
    for scope in (worksheet.defined_names, worksheet.parent.defined_names):
        for key, defined in scope.items():
            if key.lower() == name.lower():
                return defined

    return None


def read_range(worksheet, match):

    sheet_name = match.group("sheet")

    if sheet_name:

        if sheet_name.startswith("'"):
            sheet_name = sheet_name[1:-1].replace("''", "'")

        worksheet = find_sheet(worksheet.parent, sheet_name)

        if worksheet is None:
            raise UnsupportedSource(f"referenced worksheet not found: {sheet_name}")

    cells = worksheet[match.group("cells").replace("$", "")]

    # A single cell comes back as one Cell rather than a row-wise tuple
    if not isinstance(cells, tuple):
        cells = ((cells,),)

    choices = []

    for row in cells:
        for cell in row:
            if cell.value is None or str(cell.value).strip() == "":
                continue

            choices.append(make_choice(cell.value))

    return choices


def resolve_named_range(name, worksheet):

    defined = find_defined_name(name, worksheet)

    if defined is None:
        raise UnsupportedSource(f"named range not found: {name}")

    _, choices = resolve_source(defined.attr_text, worksheet, allow_name=False)

    return "named range", choices


def resolve_source(formula, worksheet, allow_name=True):

    if not formula:
        raise UnsupportedSource("no source formula")

    text = formula.strip()

    if len(text) >= 2 and text.startswith('"') and text.endswith('"'):
        return "direct list", [make_choice(text) for text in parse_direct_list(text)]

    if "[" in text or "]" in text:
        raise UnsupportedSource("external workbook reference is not supported")

    match = RANGE_PATTERN.match(text)

    if match:
        return "range", read_range(worksheet, match)

    if allow_name and NAME_PATTERN.match(text):
        return resolve_named_range(text, worksheet)

    raise UnsupportedSource(f"formula is not supported: {text}")


# --------------------------------------------------
# 2. Column grouping
# --------------------------------------------------

def split_by_column(cell_range):

    for col in range(cell_range.min_col, cell_range.max_col + 1):

        piece = CellRange(
            min_col=col,
            min_row=cell_range.min_row,
            max_col=col,
            max_row=cell_range.max_row
        )

        yield col, piece.coord


def find_header(worksheet, col, first_row):

    letter = get_column_letter(col)

    if first_row <= 1:
        return letter

    value = worksheet.cell(row=first_row - 1, column=col).value

    if value is None or str(value).strip() == "":
        return letter

    return str(value).strip()


# --------------------------------------------------
# 3. Detection
# --------------------------------------------------

def distinct_choices(entries):

    seen = set()
    values = []

    # The same value can come from several rules in one column; it is offered once
    for entry in entries:
        for choice in entry["choices"]:

            key = value_key(choice["value"])

            if key not in seen:
                seen.add(key)
                values.append(choice)

    return values


def detect_dropdowns(worksheet):

    columns = {}
    skipped = []

    rules = [
        rule for rule in worksheet.data_validations.dataValidation
        if rule.type == LIST_TYPE
    ]

    for rule_number, rule in enumerate(rules):

        try:
            kind, choices = resolve_source(rule.formula1, worksheet)

        except UnsupportedSource as error:
            skipped.append({
                "sqref": str(rule.sqref),
                "source": rule.formula1,
                "reason": str(error)
            })
            continue

        except Exception as error:
            # A damaged rule must not stop the other dropdowns from being detected
            skipped.append({
                "sqref": str(rule.sqref),
                "source": rule.formula1,
                "reason": f"could not be read: {error}"
            })
            continue

        for cell_range in rule.sqref.ranges:
            for col, coord in split_by_column(cell_range):

                column = columns.setdefault(col, {"entries": {}, "first_row": cell_range.min_row, "spans": []})
                column["first_row"] = min(column["first_row"], cell_range.min_row)
                column["spans"].append((cell_range.min_row, cell_range.max_row))

                entry = column["entries"].setdefault(rule_number, {
                    "ranges": [],
                    "source": rule.formula1,
                    "kind": kind,
                    "choices": choices
                })
                entry["ranges"].append(coord)

    dropdown_columns = []

    for col in sorted(columns):

        column = columns[col]
        entries = list(column["entries"].values())
        header_row = column["first_row"] - 1 if column["first_row"] > 1 else None

        dropdown_columns.append({
            "col": col,
            "header": find_header(worksheet, col, column["first_row"]),
            "ranges": [coord for entry in entries for coord in entry["ranges"]],
            "entries": entries,
            "values": distinct_choices(entries),
            "region": {
                "header_row": header_row,
                "min_col": 1,
                "max_col": worksheet.max_column,
                "row_spans": column["spans"]
            }
        })

    return {"columns": dropdown_columns, "skipped": skipped}
