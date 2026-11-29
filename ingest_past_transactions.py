"""
=============================================================================
EXPENSO — THE EXPENSE TRACKER: PAST TRANSACTION INGESTION ENGINE
=============================================================================
Takes past transaction details from CSV, Excel, or JSON files, standardizes
them into the immutable Expenso schema, prevents duplicates, saves them into
the local vault, exports to the Google Drive Vault folder, and rebuilds the
master workbook.
=============================================================================
"""

import os
import sys
import json
import math
import re
import tempfile
import uuid
from collections import Counter
import csv
import datetime
import argparse
import openpyxl
from generate_tracker import BILL_PAYMENT_SHEET, generate_populated_tracker, load_config

VAULT_DIR = "data"
LOCAL_VAULT_FILE = os.path.join(VAULT_DIR, "expenso_master_transactions.jsonl")
DRIVE_VAULT_DIR = os.path.join(VAULT_DIR, "Expenso_Drive_Vault")
DRIVE_VAULT_FILE = os.path.join(DRIVE_VAULT_DIR, "expenso_master_transactions.jsonl")

def normalize_date(val, date_format=None):
    if isinstance(val, (datetime.date, datetime.datetime)):
        return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    if not s:
        raise ValueError("Missing date")
    formats = [date_format] if date_format else ["%Y-%m-%d", "%Y-%m-%d %H:%M:%S"]
    for fmt in formats:
        try:
            return datetime.datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            continue
    raise ValueError("Invalid date; specify --date-format for non-ISO dates.")


def bill_cycle_key(record):
    if record.get("Transaction Type") == "Card Bill Payment" and not record.get("Covered Due Cycles"):
        return record.get("Billing Cycle"), record.get("Destination Card")
    return None


def make_signature(tx):
    d = tx.get("Date", "")
    a = float(tx.get("Amount (₹)", 0))
    c = tx.get("Category", "")
    m = tx.get("Payment Mode / Bank", "")
    desc = tx.get("Description", "")
    return f"{d}_{a:.2f}_{c}_{m}_{desc}"

def load_existing_vault_signatures(vault_file):
    sigs = set()
    records = []
    if os.path.exists(vault_file):
        try:
            with open(vault_file, "r", encoding="utf-8") as f:
                for line in f:
                    if line.strip():
                        item = json.loads(line)
                        sigs.add(make_signature(item))
                        records.append(item)
        except Exception as e:
            raise ValueError(f"Could not read existing vault {vault_file}") from e
    return sigs, records

def ingest_from_file(input_file, date_format=None, mapping=None):
    """
    Ingests transactions from CSV, JSON, or Excel.
    """
    ext = os.path.splitext(input_file)[1].lower()
    raw_rows = []

    if ext in (".json", ".jsonl"):
        with open(input_file, "r", encoding="utf-8-sig") as f:
            if ext == ".json":
                parsed = json.load(f)
                raw_rows = parsed if isinstance(parsed, list) else [parsed]
            else:
                raw_rows = [json.loads(line) for line in f if line.strip()]
    elif ext == ".csv":
        with open(input_file, "r", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                raw_rows.append(row)
    elif ext == ".xlsx":
        wb = openpyxl.load_workbook(input_file, data_only=True, read_only=True)
        try:
            ws = wb["Raw_Expenses"] if "Raw_Expenses" in wb.sheetnames else wb.active
            rows = ws.values
            headers = [str(value).strip() if value else None for value in next(rows, ())]
            if ws.title != BILL_PAYMENT_SHEET:
                raw_rows.extend({
                    key: value for key, value in zip(headers, row) if key is not None
                } for row in rows if any(value is not None for value in row))
            if BILL_PAYMENT_SHEET in wb:
                for cycle, card, date, amount, bank, notes, status, timestamp, payment_id, coverage in wb[BILL_PAYMENT_SHEET].iter_rows(
                    min_row=2, max_col=10, values_only=True
                ):
                    if str(status or "").strip().title() not in ("Paid", "Partial"):
                        continue
                    if isinstance(cycle, (datetime.date, datetime.datetime)):
                        cycle = cycle.strftime("%Y-%m")
                    raw_rows.append({
                        "Billing Cycle": cycle, "Destination Card": card, "Date": date,
                        "Amount (₹)": amount, "Payment Mode / Bank": bank, "Description": notes,
                        "Category": "Credit Card Bill Settlement", "Transaction Type": "Card Bill Payment",
                        "Submission Time Stamp": timestamp, "Transaction ID": payment_id,
                        "Payment Status": str(status).strip().title(), "Covered Due Cycles": coverage,
                    })
        finally:
            wb.close()
    else:
        raise ValueError(f"Unsupported file format: {ext}. Use .csv, .xlsx, or .json")

    return process_raw_records(raw_rows, date_format, mapping)

def process_raw_records(raw_rows, date_format=None, mapping=None):
    mapping = mapping or {}
    categories = mapping.get("categories", {})
    accounts = mapping.get("accounts", {})
    processed = []
    for index, r in enumerate(raw_rows, 1):
        if not isinstance(r, dict):
            raise ValueError(f"Row {index}: expected a transaction object")
        # Resolve Date
        date_val = r.get("Date") or r.get("date") or r.get("Expense Date") or r.get("Txn Date") or ""
        try:
            norm_date = normalize_date(date_val, date_format)
        except ValueError as error:
            raise ValueError(f"Row {index}: {error}") from error

        # Resolve Amount
        amt_raw = r.get("Amount (₹)") or r.get("Amount") or r.get("amount") or r.get("Spend") or 0
        try:
            clean_amt = str(amt_raw).replace("₹", "").replace(",", "").strip()
            amt = float(clean_amt)
        except (ValueError, TypeError):
            amt = 0.0

        if not math.isfinite(amt) or amt <= 0:
            raise ValueError(f"Row {index}: expected a finite amount above zero")

        # Resolve Category
        cat_raw = r.get("Category") or r.get("category") or r.get("Envelope") or ""
        norm_cat = str(cat_raw).strip() or "Uncategorized"
        norm_cat = categories.get(norm_cat, norm_cat)

        # Resolve Payment Mode
        mode_raw = r.get("Payment Mode / Bank") or r.get("Payment Mode") or r.get("Bank") or r.get("Account") or ""
        norm_mode = str(mode_raw).strip() or "Unassigned"
        norm_mode = accounts.get(norm_mode, norm_mode)

        # Resolve Description & Tags
        desc = str(r.get("Description") or r.get("description") or r.get("Notes") or r.get("Remark") or "").strip()
        tags = str(r.get("Tags") or r.get("tags") or "#PastData").strip()
        if not tags.startswith("#"):
            tags = f"#{tags}"

        # Resolve Timestamp
        ts = r.get("Submission Time Stamp") or r.get("timestamp") or f"{norm_date} 12:00:00"

        # Resolve Month_Year
        month_year = norm_date[:7]

        record = {
            "Submission Time Stamp": str(ts),
            "Date": norm_date,
            "Amount (₹)": amt,
            "Category": norm_cat,
            "Payment Mode / Bank": norm_mode,
            "Description": desc,
            "Tags": tags,
            "Month_Year": month_year,
            "Transaction ID": r.get("Transaction ID") or r.get("id"),
            "Transaction Type": r.get("Transaction Type") or ("Settlement" if "bill settlement" in norm_cat.lower() else "Expense"),
            "Destination Card": accounts.get(r.get("Destination Card"), r.get("Destination Card"))
        }
        if record["Transaction Type"] == "Card Bill Payment":
            cycle = str(r.get("Billing Cycle") or "")
            if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", cycle) or not record["Destination Card"] or not mode_raw:
                raise ValueError(f"Row {index}: a paid card bill requires its due cycle, card and paying account")
            record["Billing Cycle"] = cycle
            status = str(r.get("Payment Status") or "Paid").strip().title()
            coverage = str(r.get("Covered Due Cycles") or ("||" if status == "Partial" else ""))
            if status not in ("Paid", "Partial"):
                raise ValueError(f"Row {index}: invalid card payment status")
            record["Payment Status"] = status
            record["Covered Due Cycles"] = coverage
        processed.append(record)

    return processed

def write_ledger(destination, records):
    with tempfile.TemporaryDirectory(dir=os.path.dirname(destination)) as staging:
        staged = os.path.join(staging, "ledger.jsonl")
        with open(staged, "w", encoding="utf-8") as ledger:
            ledger.writelines(json.dumps(record, ensure_ascii=False) + "\n" for record in records)
        os.replace(staged, destination)


def save_and_sync_transactions(new_records):
    """
    Saves records to local vault and Google Drive Vault folder.
    """
    os.makedirs(VAULT_DIR, exist_ok=True)
    os.makedirs(DRIVE_VAULT_DIR, exist_ok=True)

    _, existing_records = load_existing_vault_signatures(LOCAL_VAULT_FILE)
    ids = {record.get("Transaction ID") for record in existing_records if record.get("Transaction ID")}
    signatures = Counter(make_signature(record) for record in existing_records)
    cycles = {key for record in existing_records if (key := bill_cycle_key(record))}
    pending = []
    for record in new_records:
        record = record.copy()
        tx_id = record.get("Transaction ID")
        signature = make_signature(record)
        cycle = bill_cycle_key(record)
        if (tx_id and tx_id in ids) or (cycle and cycle in cycles):
            continue
        if not cycle and not tx_id and signatures[signature]:
            signatures[signature] -= 1
            continue
        record["Transaction ID"] = tx_id or str(uuid.uuid4())
        ids.add(record["Transaction ID"])
        if cycle:
            cycles.add(cycle)
        pending.append(record)

    existing_records.extend(pending)
    appended_count = len(pending)
    write_ledger(LOCAL_VAULT_FILE, existing_records)
    write_ledger(DRIVE_VAULT_FILE, existing_records)

    print()
    print("=" * 70)
    print(f"📦 INGESTION COMPLETE: Appended {appended_count} new transaction(s).")
    print(f"📊 Total Transactions in Vault: {len(existing_records)}")
    print(f"📁 Local Vault: {LOCAL_VAULT_FILE}")
    print(f"☁️ Google Drive Export File: {DRIVE_VAULT_FILE}")
    print("=" * 70)

    # Rebuild Master Tracker Workbook
    print("\n🔄 Rebuilding Expenso_Master_Tracker.xlsx...")
    generate_populated_tracker()
    print("✅ Master Tracker updated with newly ingested transactions!")

    print("\n☁️ GOOGLE DRIVE SYNC INSTRUCTIONS:")
    print("1. Locate the Drive vault assigned to this spreadsheet in the Apps Script setup summary.")
    print(f"2. Review and merge the export into your live cloud ledger: {DRIVE_VAULT_FILE}")
    print("3. Open your Expenso Google Sheet -> click menu:")
    print("   '💳 Expenso > 4. 🔄 Rebuild Sheet from Drive Vault'")
    print("   This adds missing transactions and retains current sheet rows.")
    print("=" * 70)

    return appended_count, len(existing_records)

def main():
    parser = argparse.ArgumentParser(description="Expenso — The Expense Tracker: Ingestion Engine")
    parser.add_argument("--file", "-f", type=str, help="Path to CSV, Excel, or JSON file to ingest")
    parser.add_argument("--date-format", help="Python strptime format for the source date")
    parser.add_argument("--mapping", help="JSON file containing categories and accounts maps")
    parser.add_argument("--apply", action="store_true", help="Write validated transactions to the local ledger")
    args = parser.parse_args()

    if args.file:
        if not os.path.exists(args.file):
            print(f"Error: File not found: {args.file}")
            sys.exit(1)
        print(f"🔍 Reading transactions from: {args.file}")
        mapping = None
        if args.mapping:
            with open(args.mapping, encoding="utf-8") as source:
                mapping = json.load(source)
            if not isinstance(mapping, dict) or any(
                not isinstance(mapping.get(key, {}), dict) or
                any(not isinstance(value, str) or not value.strip() for value in mapping.get(key, {}).values())
                for key in ("categories", "accounts")
            ):
                parser.error("Mappings must contain category and account dictionaries with nonempty names.")
        records = ingest_from_file(args.file, args.date_format, mapping)
        print(f"✅ Parsed {len(records)} valid transactions from {args.file}")
        if args.apply:
            save_and_sync_transactions(records)
        else:
            known = load_config()
            print("Unmapped categories:", ", ".join(sorted({r["Category"] for r in records} - {c["name"] for c in known["budget_categories"]})) or "None")
            print("Unmapped accounts:", ", ".join(sorted({r["Payment Mode / Bank"] for r in records} - set(known["payment_sources"]))) or "None")
            signatures = Counter(make_signature(record) for record in records)
            print("Repeated source rows:", sum(count - 1 for count in signatures.values()))
            print("Dry run. Add --apply to write these records.")
    else:
        print("Usage:")
        print("  python ingest_past_transactions.py --file past_expenses.csv")
        print("  python ingest_past_transactions.py --file past_expenses.xlsx")
        print("  python ingest_past_transactions.py --file past_expenses.json")

if __name__ == "__main__":
    main()
