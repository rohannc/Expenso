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
import csv
import datetime
import argparse
import openpyxl
from generate_tracker import generate_populated_tracker, load_config

VAULT_DIR = "data"
LOCAL_VAULT_FILE = os.path.join(VAULT_DIR, "expenso_master_transactions.jsonl")
DRIVE_VAULT_DIR = os.path.join(VAULT_DIR, "Expenso_Drive_Vault")
DRIVE_VAULT_FILE = os.path.join(DRIVE_VAULT_DIR, "expenso_master_transactions.jsonl")

# Standard Categories Map
STANDARD_CATEGORIES = [
    "🏠 Housing And Rent",
    "👨‍👩‍👧 Family and Home",
    "💡 Bills And Utilities",
    "✈️ Flight And Commute",
    "🍱 Food In Office",
    "🏡 Spends While In Home",
    "🍕 Food In BLR ( Outside )",
    "🛍️ Shopping And Apparel In BLR",
    "📈 SIP And Investments",
    "💳 Credit Card Bill Settlement",
    "📦 Others"
]

# Standard Payment Modes Map (Grouped by 3 Payment Categories)
PAYMENT_MODES = {
    "Bank Account": [
        "🏦 HDFC Bank",
        "🏦 Federal Bank",
        "🏦 State Bank Of India",
        "🏦 Slice Small Finance Bank"
    ],
    "Credit": [
        "💳 Google Pay Flex SBI Card",
        "💳 Amazon Pay Later"
    ],
    "Wallet": [
        "💵 Cash",
        "📱 Amazon Pay Balance",
        "📱 Paytm Wallet"
    ]
}

def normalize_date(val):
    if isinstance(val, (datetime.date, datetime.datetime)):
        return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    if not s:
        return datetime.date.today().strftime("%Y-%m-%d")
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y", "%Y/%m/%d", "%d.%m.%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            dt = datetime.datetime.strptime(s, fmt)
            return dt.strftime("%Y-%m-%d")
        except ValueError:
            pass
    return s[:10]

def normalize_category(cat_str):
    s = str(cat_str).strip().lower() if cat_str else ""
    if not s:
        return "📦 Others"
    if "settle" in s or "bill payment" in s or "card payment" in s:
        return "💳 Credit Card Bill Settlement"
    if "house" in s or "rent" in s:
        return "🏠 Housing And Rent"
    if "family" in s or "home" in s and "spend" not in s:
        return "👨‍👩‍👧 Family and Home"
    if "bill" in s or "utilit" in s or "electric" in s or "wifi" in s:
        return "💡 Bills And Utilities"
    if "flight" in s or "commute" in s or "travel" in s or "metro" in s or "cab" in s or "uber" in s or "ola" in s:
        return "✈️ Flight And Commute"
    if "office food" in s or "lunch" in s or "cafeteria" in s:
        return "🍱 Food In Office"
    if "spends while in home" in s or "home spend" in s:
        return "🏡 Spends While In Home"
    if "blr" in s and "food" in s or "swiggy" in s or "zomato" in s or "restaurant" in s or "dine" in s:
        return "🍕 Food In BLR ( Outside )"
    if "shopping" in s or "apparel" in s or "clothes" in s or "myntra" in s or "amazon" in s:
        return "🛍️ Shopping And Apparel In BLR"
    if "sip" in s or "invest" in s or "mutual" in s or "stock" in s or "groww" in s or "zerodha" in s:
        return "📈 SIP And Investments"
    for std in STANDARD_CATEGORIES:
        if s in std.lower():
            return std
    return "📦 Others"

def normalize_payment_mode(mode_str):
    s = str(mode_str).strip().lower() if mode_str else ""
    if not s:
        return "💵 Cash", "Wallet"
    if "gpay flex" in s or "sbi card" in s or ("sbi" in s and "card" in s):
        return "💳 Google Pay Flex SBI Card", "Credit"
    if "amazon pay later" in s or "pay later" in s:
        return "💳 Amazon Pay Later", "Credit"
    if "card" in s or "credit" in s:
        return "💳 Google Pay Flex SBI Card", "Credit"
    if "hdfc" in s:
        return "🏦 HDFC Bank", "Bank Account"
    if "federal" in s:
        return "🏦 Federal Bank", "Bank Account"
    if "state bank" in s or "sbi" in s:
        return "🏦 State Bank Of India", "Bank Account"
    if "slice" in s:
        return "🏦 Slice Small Finance Bank", "Bank Account"
    if "amazon pay" in s or "pay balance" in s:
        return "📱 Amazon Pay Balance", "Wallet"
    if "paytm" in s:
        return "📱 Paytm Wallet", "Wallet"
    if "cash" in s:
        return "💵 Cash", "Wallet"
    return "🏦 HDFC Bank", "Bank Account"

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
            print(f"Notice: Could not read existing vault ({e})")
    return sigs, records

def ingest_from_file(input_file):
    """
    Ingests transactions from CSV, JSON, or Excel.
    """
    ext = os.path.splitext(input_file)[1].lower()
    raw_rows = []

    if ext == ".json" or ext == ".jsonl":
        with open(input_file, "r", encoding="utf-8") as f:
            for line in f:
                if line.strip():
                    raw_rows.append(json.loads(line))
    elif ext == ".csv":
        with open(input_file, "r", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for row in reader:
                raw_rows.append(row)
    elif ext in (".xlsx", ".xls"):
        wb = openpyxl.load_workbook(input_file, data_only=True)
        ws = wb.active
        headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
        for r in range(2, ws.max_row + 1):
            row_dict = {}
            for c_idx, h in enumerate(headers, start=1):
                if h:
                    row_dict[str(h).strip()] = ws.cell(row=r, column=c_idx).value
            if any(v is not None for v in row_dict.values()):
                raw_rows.append(row_dict)
        wb.close()
    else:
        raise ValueError(f"Unsupported file format: {ext}. Use .csv, .xlsx, or .json")

    return process_raw_records(raw_rows)

def process_raw_records(raw_rows):
    processed = []
    for r in raw_rows:
        # Resolve Date
        date_val = r.get("Date") or r.get("date") or r.get("Expense Date") or r.get("Txn Date") or ""
        norm_date = normalize_date(date_val)

        # Resolve Amount
        amt_raw = r.get("Amount (₹)") or r.get("Amount") or r.get("amount") or r.get("Spend") or 0
        try:
            clean_amt = str(amt_raw).replace("₹", "").replace(",", "").strip()
            amt = float(clean_amt)
        except (ValueError, TypeError):
            amt = 0.0

        if amt <= 0:
            continue

        # Resolve Category
        cat_raw = r.get("Category") or r.get("category") or r.get("Envelope") or ""
        norm_cat = normalize_category(cat_raw)

        # Resolve Payment Mode
        mode_raw = r.get("Payment Mode / Bank") or r.get("Payment Mode") or r.get("Bank") or r.get("Account") or ""
        norm_mode, pay_cat = normalize_payment_mode(mode_raw)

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
            "Payment Category": pay_cat,
            "Description": desc,
            "Tags": tags,
            "Month_Year": month_year
        }
        processed.append(record)

    return processed

def save_and_sync_transactions(new_records):
    """
    Saves records to local vault and Google Drive Vault folder.
    """
    os.makedirs(VAULT_DIR, exist_ok=True)
    os.makedirs(DRIVE_VAULT_DIR, exist_ok=True)

    existing_sigs, existing_records = load_existing_vault_signatures(LOCAL_VAULT_FILE)
    appended_count = 0

    with open(LOCAL_VAULT_FILE, "a", encoding="utf-8") as f_local, \
         open(DRIVE_VAULT_FILE, "a", encoding="utf-8") as f_drive:
        for rec in new_records:
            sig = make_signature(rec)
            if sig not in existing_sigs:
                line = json.dumps(rec, ensure_ascii=False)
                f_local.write(line + "\n")
                f_drive.write(line + "\n")
                existing_sigs.add(sig)
                existing_records.append(rec)
                appended_count += 1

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
    print("1. Open your Google Drive -> 'Expenso_Drive_Vault' folder.")
    print(f"2. Upload the file: {DRIVE_VAULT_FILE}")
    print("3. Open your Expenso Google Sheet -> click menu:")
    print("   '💳 Expenso > 7. 🔄 Rebuild Sheet from Drive JSONL Vault'")
    print("   All transactions will instantly populate in Google Sheets!")
    print("=" * 70)

    return appended_count, len(existing_records)

def main():
    parser = argparse.ArgumentParser(description="Expenso — The Expense Tracker: Ingestion Engine")
    parser.add_argument("--file", "-f", type=str, help="Path to CSV, Excel, or JSON file to ingest")
    args = parser.parse_args()

    if args.file:
        if not os.path.exists(args.file):
            print(f"Error: File not found: {args.file}")
            sys.exit(1)
        print(f"🔍 Reading transactions from: {args.file}")
        records = ingest_from_file(args.file)
        print(f"✅ Parsed {len(records)} valid transactions from {args.file}")
        save_and_sync_transactions(records)
    else:
        print("Usage:")
        print("  python ingest_past_transactions.py --file past_expenses.csv")
        print("  python ingest_past_transactions.py --file past_expenses.xlsx")
        print("  python ingest_past_transactions.py --file past_expenses.json")

if __name__ == "__main__":
    main()
