"""Module to hande queue population"""

import sys

import os

import asyncio
import json
import logging

from io import BytesIO

import pandas as pd

from openpyxl import load_workbook

from automation_server_client import Workqueue

from mbu_msoffice_integration.sharepoint_class import Sharepoint

from helpers import config, helper_functions

logger = logging.getLogger(__name__)

DBCONNECTIONSTRINGPROD = os.getenv("DBCONNECTIONSTRINGPROD")
DBCONNECTIONSTRINGFAELLESSQL = os.getenv("DBCONNECTIONSTRINGFAELLESSQL")


def retrieve_items_for_queue() -> list[dict]:
    """Function to populate queue"""

    references = []
    data = []

    rules = []     # will hold rules from the Excel file

    sharepoint_api = Sharepoint(**config.SHAREPOINT_KWARGS)
    file_name = "Kvalitetsikring af tillægsdata.xlsx"

    file_bytes = sharepoint_api.fetch_file_using_open_binary(
        file_name=file_name,
        folder_name=""
    )

    excel = pd.ExcelFile(BytesIO(file_bytes))

    # Define the sheet you expect
    required_sheet = "tillægs_kontrol"   # <-- adjust to your exact name

    if required_sheet not in excel.sheet_names:
        raise ValueError(
            f"Sheet '{required_sheet}' not found in Excel file. "
            f"Available sheets: {excel.sheet_names}"
        )

    df = excel.parse(required_sheet)

    for idx, row in df.iterrows():
        sd_stilling = row["SD Stilling"]
        sd_loenklasse = row["Lønklasse"]
        sd_tillaegsnummer = row["Tillægs-nummer (SD)"]

        # --- Skip empty rows safely ---
        if pd.isna(sd_loenklasse) or not isinstance(sd_loenklasse, str):
            continue

        # Now safe to split
        a, b, c = sd_loenklasse.split("-")
        overenskomst = a + b
        loenklasse = c

        # Tillæg
        tillaeg_required = [
            x.strip() for x in str(sd_tillaegsnummer).split(",")
            if x and str(x).strip()
        ]

        # Afdelinger columns
        afdelinger_raw = row.get("Afdelinger")
        afviger_raw = row.get("Afdelinger der afviger")

        def parse_dept_list(value):
            if isinstance(value, str) and value.strip():
                return [x.strip() for x in value.split(",")]
            return []

        afdelinger = parse_dept_list(afdelinger_raw)
        afdelinger_afviger = parse_dept_list(afviger_raw)

        rule = {
            "sd_stilling": sd_stilling,
            "overenskomst": overenskomst,
            "loenklasse": loenklasse,
            "tillaeg_required": tillaeg_required,
            "afdelinger": afdelinger,
            "afdelinger_afviger": afdelinger_afviger,
        }

        rules.append(rule)

    print(f"rules:\n{rules}")

    # --- NEW: Build dynamic SQL ---
    sql, params = helper_functions.build_dynamic_employee_sql(rules)

    print("\nSQL params:")
    print(params)

    retrieved_items = helper_functions.get_items_from_query_with_params(connection_string=DBCONNECTIONSTRINGFAELLESSQL, query=sql, params=params)

    print(f"len of retrieved items: {len(retrieved_items)}")

    print(f"\n{retrieved_items[0]}")

    # --- Build fast lookup table for rules ---
    # Key = (overenskomst, loenklasse) → required tillæg list
    rule_lookup = {}
    for r in rules:
        key = (r["overenskomst"], r["loenklasse"])
        rule_lookup[key] = r["tillaeg_required"]

    print(rule_lookup)

    # --- Now validate each employee ---
    for emp in retrieved_items:
        tjenestenummer = emp["Tjenestenummer"]
        overenskomst = emp["Overenskomst"]
        loenklasse = emp["Lønklasse"]
        stilling = emp["Stillingsbetegnelse"]
        afdeling = emp.get("Afdeling") or ""

        # if tjenestenummer != "00331":
        #     continue

        # Split tillæg string into list (or empty)
        actual_tillaeg = []
        if emp["TillaegListe"]:
            actual_tillaeg = [x.strip() for x in emp["TillaegListe"].split(",")]

        # Find all rules that match this overenskomst + lønklasse + afdeling
        applicable_rules = []

        for r in rules:
            if r["overenskomst"] != overenskomst or r["loenklasse"] != loenklasse:
                continue

            incl = r["afdelinger"]
            excl = r["afdelinger_afviger"]

            # If Afdelinger is specified: rule applies ONLY to those departments
            if incl:
                if afdeling in incl:
                    applicable_rules.append(r)
                continue

            # If Afdelinger der afviger is specified: rule applies to everyone EXCEPT those
            if excl:
                if afdeling not in excl:
                    applicable_rules.append(r)
                continue

            # No dept restrictions → applies to all
            if not incl and not excl:
                applicable_rules.append(r)

        # If no rules match this employee, skip
        if not applicable_rules:
            continue

        # Now validate against each applicable rule (usually 1)
        for r in applicable_rules:
            required_tillaeg = r["tillaeg_required"]

            missing = sorted(set(required_tillaeg) - set(actual_tillaeg))

            if missing:
                references.append(tjenestenummer)

                data.append({
                    "tjenestenummer": tjenestenummer,
                    "stilling": stilling,
                    "afdeling": afdeling,
                    "overenskomst": overenskomst,
                    "loenklasse": loenklasse,
                    "rule_sd_stilling": r["sd_stilling"],
                    "required_tillaeg": required_tillaeg,
                    "actual_tillaeg": actual_tillaeg,
                    "missing_tillaeg": missing,
                })

    print(f"\nlen of missing: {len(references)}")

    print(f"\n{data[0]}")

    sys.exit()

    # --- Write results to Excel in memory and upload to SharePoint ---
    print("\nWriting results to Excel (multi-sheet) and uploading to SharePoint...")

    df_out = pd.DataFrame(data)

    # Write Excel to BytesIO (in-memory)
    output_stream = BytesIO()

    with pd.ExcelWriter(output_stream, engine="openpyxl") as writer:

        # Group by overenskomst + loenklasse into separate sheets
        for (o, l), group in df_out.groupby(["overenskomst", "loenklasse"]):
            sheet_name = f"{o}-{l}"[:31]  # Excel's max sheet name length is 31 chars
            group.to_excel(writer, sheet_name=sheet_name, index=False)

    # Convert memory stream to raw bytes
    excel_bytes = output_stream.getvalue()

    # Upload using your SharePoint function
    sharepoint_api.upload_file_from_bytes(
        binary_content=excel_bytes,
        file_name="missing_tillaeg.xlsx",   # Change name if needed
        folder_name=""                      # Empty string = root of document library
    )

    # Fetch sheet names by reading the file again
    binary_file = sharepoint_api.fetch_file_using_open_binary(
        file_name="missing_tillaeg.xlsx",
        folder_name=""
    )

    wb = load_workbook(BytesIO(binary_file))
    sheet_names = wb.sheetnames

    print(f"Sorting and formatting sheets: {sheet_names}")

    # Loop through each sheet and format
    for sheet in sheet_names:
        print(f"Formatting sheet: {sheet}")

        sharepoint_api.format_and_sort_excel_file(
            folder_name="",
            excel_file_name="missing_tillaeg.xlsx",
            sheet_name=sheet,
            sorting_keys=[{"key": "A", "ascending": False, "type": "int"}],
            bold_rows=[1],              # header row bold
            italic_rows=None,
            column_widths="auto",           # or "auto"
            freeze_panes="A2",          # freeze header row
            align_horizontal="left"
        )

    sys.exit()

    # Later this will build queue items using "data" only
    items = [{"reference": ref, "data": d}
             for ref, d in zip(references, data, strict=True)]

    return items


def create_sort_key(item: dict) -> str:
    """
    Create a sort key based on the entire JSON structure.
    Converts the item to a sorted JSON string for consistent ordering.
    """
    return json.dumps(item, sort_keys=True, ensure_ascii=False)


async def concurrent_add(workqueue: Workqueue, items: list[dict]) -> None:
    """
    Populate the workqueue with items to be processed.
    Uses concurrency and retries with exponential backoff.

    Args:
        workqueue (Workqueue): The workqueue to populate.
        items (list[dict]): List of items to add to the queue.

    Returns:
        None

    Raises:
        Exception: If adding an item fails after all retries.
    """
    sem = asyncio.Semaphore(config.MAX_CONCURRENCY)

    async def add_one(it: dict):
        reference = str(it.get("reference") or "")
        data = {"item": it}

        async with sem:
            for attempt in range(1, config.MAX_RETRIES + 1):
                try:
                    await asyncio.to_thread(workqueue.add_item, data, reference)
                    logger.info("Added item to queue with reference: %s", reference)
                    return True

                except Exception as e:
                    if attempt >= config.MAX_RETRIES:
                        logger.error(
                            "Failed to add item %s after %d attempts: %s",
                            reference,
                            attempt,
                            e,
                        )
                        return False

                    backoff = config.RETRY_BASE_DELAY * (2 ** (attempt - 1))

                    logger.warning(
                        "Error adding %s (attempt %d/%d). Retrying in %.2fs... %s",
                        reference,
                        attempt,
                        config.MAX_RETRIES,
                        backoff,
                        e,
                    )
                    await asyncio.sleep(backoff)

    if not items:
        logger.info("No new items to add.")
        return

    sorted_items = sorted(items, key=create_sort_key)
    logger.info(
        "Processing %d items sorted by complete JSON structure", len(sorted_items)
    )

    results = await asyncio.gather(*(add_one(i) for i in sorted_items))
    successes = sum(1 for r in results if r)
    failures = len(results) - successes

    logger.info(
        "Summary: %d succeeded, %d failed out of %d", successes, failures, len(results)
    )
