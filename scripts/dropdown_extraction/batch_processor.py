

# --------------------------------------------------
# 1. Per-workbook results
# --------------------------------------------------

def workbook_result(source, extraction):

    # Every record keeps the workbook it came from as internal metadata
    records = [{**record, "source": source["name"]} for record in extraction["records"]]

    return {
        "name": source["name"],
        "path": source["path"],
        "status": "processed",
        "reason": None,
        "worksheet": extraction["worksheet"],
        "headers": extraction["headers"],
        "records": records,
        "extraction": extraction
    }


def unprocessed_result(source, status, reason, worksheet=None):

    return {
        "name": source["name"],
        "path": source["path"],
        "status": status,
        "reason": reason,
        "worksheet": worksheet,
        "headers": None,
        "records": [],
        "extraction": None
    }


# --------------------------------------------------
# 2. Summary
# --------------------------------------------------

def processed_results(results):

    return [result for result in results if result["status"] == "processed"]


def summarise_batch(results):

    processed = processed_results(results)

    return {
        "selected": len(results),
        "processed": len(processed),
        "not_processed": len(results) - len(processed),
        "records": sum(len(result["records"]) for result in processed)
    }


def workbook_count(results):

    return len({result["name"] for result in processed_results(results)})


def standard_gaps(results):

    gaps = []

    for result in processed_results(results):
        for item in result["extraction"]["standard"]["unmatched"]:
            gaps.append({"name": result["name"], "worksheet": result["worksheet"], **item})

    return gaps


# --------------------------------------------------
# 3. Consolidation
# --------------------------------------------------

def consolidated_title(processed):

    titles = {result["worksheet"] for result in processed}

    return titles.pop() if len(titles) == 1 else "Consolidated"


def original_format_problem(results):

    processed = processed_results(results)

    if not processed:
        return "no workbooks were processed"

    first = processed[0]

    for result in processed[1:]:
        if result["headers"] != first["headers"]:
            return (
                f"{result['name']} has different columns from {first['name']}. "
                "Use the standardised export for this extraction."
            )

    return None


def attribute(record, result):

    # Internal attribution only; the exported template does not include these keys.
    # The correction choice belongs to the extraction, so it is kept per record for consolidated exports
    return {
        **record,
        "source": result["name"],
        "source_path": result["path"],
        "source_worksheet": result["worksheet"],
        "correct_receipt_numbers": result["extraction"].get("correct_receipt_numbers", False)
    }


def consolidate_standard(results):

    # Each worksheet was mapped with its own headers when it was processed; here the records are only joined in order
    processed = processed_results(results)
    standards = [result["extraction"]["standard"] for result in processed]

    return {
        "worksheet": consolidated_title(processed),
        "headers": standards[0]["headers"],
        "chinese_headers": standards[0]["chinese_headers"],
        "records": [
            attribute(record, result)
            for result, standard in zip(processed, standards)
            for record in standard["records"]
        ]
    }


def consolidate_original(results):

    processed = processed_results(results)

    return {
        "worksheet": consolidated_title(processed),
        "headers": processed[0]["headers"],
        "records": [
            attribute(record, result)
            for result in processed
            for record in result["records"]
        ]
    }
