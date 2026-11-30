
# Target structure and source mapping. Source columns are matched by header text, never by position.
TARGET_FIELDS = [
    {"column": "A", "field": "recvNum", "header": "收文單號", "source": "收文日編號"},
    {"column": "B", "field": "recvDate", "header": "收文日期", "source": "收文日期"},
    {"column": "C", "field": "fromNum", "header": "來文字號", "source": "來文字號"},
    {"column": "D", "field": "fromDate", "header": "來文日期", "source": "來文日期"},
    {"column": "E", "field": "fromObj", "header": "發文機關", "source": "來文單位"},
    {"column": "F", "field": "docuType", "header": "文別", "source": "正、副本"},
    {"column": "G", "field": "pSubject", "header": "主旨", "source": "主旨"},
    {"column": "H", "field": "deptCode", "header": "收文部門", "source": "地形別"},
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


def map_target_fields(headers):

    mapping = []
    unmatched = []

    for target in TARGET_FIELDS:

        index, reason = find_source_index(headers, target["source"])

        mapping.append(index)

        if reason:
            unmatched.append({"field": target["field"], "source": target["source"], "reason": reason})

    return mapping, unmatched


# --------------------------------------------------
# 2. Record transformation
# --------------------------------------------------

def standardize_records(extraction):

    mapping, unmatched = map_target_fields(extraction["headers"])

    records = []

    for record in extraction["records"]:

        values = [
            record["values"][index] if index is not None else None
            for index in mapping
        ]

        records.append({"row": record["row"], "values": values})

    return {
        "worksheet": extraction["worksheet"],
        "headers": [target["field"] for target in TARGET_FIELDS],
        "chinese_headers": [target["header"] for target in TARGET_FIELDS],
        "records": records,
        "unmatched": unmatched
    }
