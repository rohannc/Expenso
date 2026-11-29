from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import tempfile
import uuid
import datetime
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker
from openpyxl.chart.series import SeriesLabel
import os
import shutil
import json
import argparse
import re
from copy import copy
import unicodedata
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import DoughnutChart, BarChart, LineChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation

# =============================================================================
# DEFAULT CONFIGURATION (Generic Fallback)
# =============================================================================
DEFAULT_CONFIG = {
    "user_profile": {
        "name": "",
        "currency_symbol": "₹",
        "currency_code": "INR",
        "currency_format": '"₹"#,##,##0.00',
        "currency_format_no_dec": '"₹"#,##,##0',
        "number_system": "indian",
        "percentage_format": "0.0%"
    },
    "budget_categories": [],
    "payment_methods": {
        "bank_accounts": [],
        "credit_options": [],
        "wallets": [
            "💵 Cash"
        ]
    },
    "payment_sources": [
        "💵 Cash"
    ],
    "credit_cards": [],
    "timeline": {"active_year": datetime.date.today().year},
    "historical_data": []
}

PAYMENT_STRATEGIES = {
    "two_part": "Two-Part Payment",
    "single_payment": "Single Due-Date Payment",
}


def normalize_payment_strategy(value):
    return "single_payment" if str(value).strip().lower() in {
        "option2", "single_payment", PAYMENT_STRATEGIES["single_payment"].lower()
    } else "two_part"


def get_default_config():
    """Returns a deep copy of the default configuration."""
    return json.loads(json.dumps(DEFAULT_CONFIG))

def load_config(config_source="expenso_config.json"):
    """
    Loads configuration from a JSON file or dict, falling back smoothly to DEFAULT_CONFIG.
    """
    cfg = get_default_config()
    if config_source is None:
        config_source = "expenso_config.json"
    
    if isinstance(config_source, dict):
        cfg.update(config_source)
        return cfg
    
    if isinstance(config_source, str) and os.path.exists(config_source):
        try:
            with open(config_source, "r", encoding="utf-8") as f:
                user_cfg = json.load(f)
            if isinstance(user_cfg, dict):
                for k, v in user_cfg.items():
                    if isinstance(v, dict) and k in cfg and isinstance(cfg[k], dict):
                        cfg[k].update(v)
                    else:
                        cfg[k] = v
            print(f"⚙️ Loaded configuration from: {config_source}")
        except Exception as e:
            print(f"Notice: Could not parse {config_source} ({e}), using default configuration.")
    return cfg

BILL_PAYMENT_SHEET = "Card_Bill_Payments"
BILL_PAYMENT_HEADERS = (
    "Due Cycle", "Credit Card", "Paid On", "Payment Amount", "Paid From",
    "Notes", "Status", "Recorded At", "Payment ID", "Covered Due Cycles",
)


def load_bill_payments(source_file, vault_file=None):
    payments = []
    if os.path.exists(source_file):
        book = openpyxl.load_workbook(source_file, read_only=True)
        try:
            if BILL_PAYMENT_SHEET in book:
                payments = [
                    list(row) for row in book[BILL_PAYMENT_SHEET].iter_rows(
                        min_row=2, max_col=len(BILL_PAYMENT_HEADERS), values_only=True
                    ) if any(value is not None for value in row)
                ]
        finally:
            book.close()
    if vault_file and os.path.exists(vault_file):
        ids = {row[8] for row in payments if row[8]}
        legacy_cycles = {(str(row[0]), row[1]) for row in payments if not row[9]}
        with open(vault_file, encoding="utf-8") as file:
            for line in file:
                if not line.strip():
                    continue
                record = json.loads(line)
                if record.get("Transaction Type") != "Card Bill Payment":
                    continue
                key = record["Billing Cycle"], record["Destination Card"]
                payment_id = record["Transaction ID"]
                coverage = record.get("Covered Due Cycles") or None
                if payment_id in ids or (not coverage and key in legacy_cycles):
                    continue
                payments.append([
                    *key, record["Date"], record["Amount (₹)"], record["Payment Mode / Bank"],
                    record.get("Description") or None, record.get("Payment Status") or "Paid",
                    record["Submission Time Stamp"], payment_id, coverage,
                ])
                ids.add(payment_id)
                if not coverage:
                    legacy_cycles.add(key)
    return payments


def card_transaction_view(transactions, bill_payments, cards):
    """Apply each payment to the oldest purchases on its card, in currency cents."""
    def cents(value):
        try:
            return max(0, int((Decimal(str(value)) * 100).quantize(Decimal(1), rounding=ROUND_HALF_UP)))
        except (InvalidOperation, ValueError, OverflowError):
            return 0

    def date_key(value):
        return str(value or "")[:10]

    movements = {card["name"]: [] for card in cards}
    for index, source in enumerate(transactions):
        row = list(source) + [None] * max(0, 11 - len(source))
        settlement = row[9] == "Settlement" or "bill settlement" in str(row[3]).lower()
        name = row[10] if settlement else row[4]
        if name not in movements:
            continue
        date, value = date_key(row[1]), cents(row[2])
        if date and value:
            movements[name].append((date, settlement, index, value, row[3], row[4], row[5]))
    for index, row in enumerate(bill_payments):
        if row[1] in movements and row[6] in ("Paid", "Partial"):
            date, value = date_key(row[2]), cents(row[3])
            if date and value:
                movements[row[1]].append((date, True, index, value, None, row[4], None))

    output = []
    for name, entries in movements.items():
        purchases, credits = [], []
        first_open = first_credit = 0
        for date, is_payment, _, value, category, bank, description in sorted(entries, key=lambda row: row[:3]):
            if is_payment:
                left = value
                bank = bank or "Bank not recorded"
                while left and first_open < len(purchases):
                    charge = purchases[first_open]
                    applied = min(left, charge["left"])
                    charge["banks"][bank] += applied
                    charge["left"] -= applied
                    left -= applied
                    if not charge["left"]:
                        first_open += 1
                if left:
                    credits.append([bank, left])
            else:
                charge = {"date": date, "category": category, "description": description,
                          "amount": value, "left": value, "banks": defaultdict(int)}
                while charge["left"] and first_credit < len(credits):
                    credit = credits[first_credit]
                    applied = min(credit[1], charge["left"])
                    charge["banks"][credit[0]] += applied
                    charge["left"] -= applied
                    credit[1] -= applied
                    if not credit[1]:
                        first_credit += 1
                purchases.append(charge)
                if not charge["left"]:
                    first_open += 1
        for charge in purchases:
            via = " · ".join(f"{bank} ({amount / 100:.2f})" for bank, amount in charge["banks"].items())
            output.append([charge["date"], name, charge["category"], charge["description"], charge["amount"] / 100,
                           (charge["amount"] - charge["left"]) / 100, charge["left"] / 100, via or None])
    return sorted(output, key=lambda row: (row[0], row[1]), reverse=True)


def load_workbook_configuration(source_file):
    """Recover the profile and reference data from an existing Expenso workbook."""
    config = get_default_config()
    workbook = openpyxl.load_workbook(source_file, read_only=True)
    try:
        settings = workbook["Settings_and_Categories"]
        preferences = {}
        accounts = {}
        categories = []
        for category, budget, _, account, kind, _, key, value in settings.iter_rows(
            min_row=2, max_col=8, values_only=True
        ):
            if category and category != "TOTAL MONTHLY BUDGET":
                categories.append({"name": category, "monthly_budget": budget})
            if account:
                accounts[account] = kind
            if key:
                preferences[key] = value

        config["budget_categories"] = categories
        config["payment_sources"] = list(accounts)
        config["account_types"] = accounts
        for kind, key in (("Bank Account", "bank_accounts"), ("Credit", "credit_options"), ("Wallet", "wallets")):
            config["payment_methods"][key] = [name for name, account_type in accounts.items() if account_type == kind]
        config["workbook_preferences"] = preferences
        code = config["user_profile"]["currency_code"]
        base_currency = re.fullmatch(r"(.+?) \((.+)\)", str(preferences.get("Base Currency", "")))
        if base_currency:
            code, symbol = base_currency.groups()
            config["user_profile"].update(currency_code=code, currency_symbol=symbol)
        symbol = preferences.get("Currency Symbol", config["user_profile"]["currency_symbol"])
        currency_format = preferences.get("Currency Format") or workbook["Raw_Expenses"]["C2"].number_format
        if currency_format == "General":
            currency_format = f'"{symbol}"#,##,##0.00' if code == "INR" else f'"{symbol}"#,##0.00'
        config["user_profile"].update(
            currency_symbol=symbol,
            currency_format=currency_format,
            currency_format_no_dec=currency_format.replace(".00", ""),
            number_system="indian" if "#,##,##" in currency_format else "international",
        )
        report_year = preferences.get("Active Calendar Year")
        if not isinstance(report_year, int):
            first_month = str(workbook["Monthly_Matrix"]["B4"].value)
            first_formula = str(workbook["Monthly_Matrix"]["B5"].value)
            year = re.search(r"\b(\d{4})\b", first_month) or re.search(r'"(\d{4})-01"', first_formula)
            report_year = int(year.group(1)) if year else datetime.date.today().year
        config["timeline"]["active_year"] = report_year

        for row in workbook["Credit_Cards"].iter_rows(min_row=6, max_col=12, values_only=True):
            name, limit = row[:2]
            if name == "TOTAL PORTFOLIO":
                break
            if not name or not isinstance(limit, (int, float)):
                continue
            statement, due = [int(re.match(r"\d+", str(value)).group()) for value in row[8:10]]
            strategy = row[11]
            if not strategy:
                # Legacy reminder formulas use the due-day lead time for single payments.
                reminder = re.search(r"DAY\(TODAY\(\)\)<=(\d+)", str(row[10]))
                statement_target = statement - 3 if statement > 3 else 28
                due_target = due - 3 if due > 3 else 2
                strategy = "single_payment" if (
                    reminder and int(reminder.group(1)) == due_target != statement_target
                ) else "two_part"
            config["credit_cards"].append({
                "name": name, "credit_limit": limit, "statement_day": statement,
                "due_day": due, "preferred_strategy": normalize_payment_strategy(strategy),
            })

        annual_notes = {}
        for label, budget, spend, _, _, _, note in workbook["Historical_Archive"].iter_rows(
            min_row=7, max_col=7, values_only=True
        ):
            if isinstance(label, int) and 1900 <= label <= 9999:
                annual_notes[label] = note
            elif isinstance(label, str) and isinstance(budget, (int, float)) and isinstance(spend, (int, float)):
                month = datetime.datetime.strptime(label, "%B %Y")
                config["historical_data"].append({
                    "month_name": label, "month_code": month.strftime("%Y-%m"),
                    "budget": budget, "spend": spend, "notes": note,
                })
        config["annual_notes"] = annual_notes
        return config
    finally:
        workbook.close()


def extract_transactions_from_workbook(source_file="Expenso_Master_Tracker.xlsx"):
    """
    Extracts transaction rows from Raw_Expenses of an existing Excel workbook.
    """
    extracted = []
    if os.path.exists(source_file):
        try:
            prev_wb = openpyxl.load_workbook(source_file, data_only=False)
            if "Raw_Expenses" in prev_wb.sheetnames:
                prev_raw = prev_wb["Raw_Expenses"]
                if prev_raw.max_row >= 2:
                    for r in range(2, prev_raw.max_row + 1):
                        row_vals = [prev_raw.cell(row=r, column=c).value for c in range(1, 12)]
                        if any(v is not None and str(v).strip() != "" for v in row_vals):
                            if len(row_vals) >= 9 and (row_vals[2] == "Expense" or row_vals[2] is None or isinstance(row_vals[2], str)):
                                mode = str(row_vals[5]).strip() if row_vals[5] else ""
                                cat = str(row_vals[4]).strip() if row_vals[4] else ""
                                converted = [row_vals[0], row_vals[1], row_vals[3], cat, mode, row_vals[6], row_vals[7], row_vals[8]]
                                extracted.append(converted)
                            else:
                                mode = str(row_vals[4]).strip() if len(row_vals) > 4 and row_vals[4] else ""
                                row_vals[4] = mode
                                cat = str(row_vals[3]).strip() if len(row_vals) > 3 and row_vals[3] else ""
                                row_vals[3] = cat
                                extracted.append(row_vals[:11])
            prev_wb.close()
        except Exception as e:
            raise ValueError(f"Could not read transactions from {source_file}") from e
    return extracted

def extract_transactions_from_vault(vault_file=None):
    """
    Extracts transactions from the local JSONL backup vault.
    """
    if vault_file is None:
        vault_file = os.path.join("data", "expenso_master_transactions.jsonl")
    extracted = []
    if os.path.exists(vault_file):
        try:
            with open(vault_file, "r", encoding="utf-8") as f:
                for line in f:
                    if line.strip():
                        item = json.loads(line)
                        if item.get("Transaction Type") == "Card Bill Payment":
                            continue
                        mode = str(item.get("Payment Mode / Bank", "")).strip()
                        cat = str(item.get("Category", "")).strip()
                        extracted.append([
                            item.get("Submission Time Stamp"),
                            item.get("Date"),
                            float(item.get("Amount (₹)", 0)) if item.get("Amount (₹)") else 0,
                            cat,
                            mode,
                            item.get("Description"),
                            item.get("Tags"),
                            item.get("Month_Year"),
                            item.get("Transaction ID"),
                            item.get("Transaction Type"),
                            item.get("Destination Card")
                        ])
            print(f"📦 Restored {len(extracted)} transactions from local JSONL vault")
        except Exception as e:
            raise ValueError(f"Could not read ledger {vault_file}") from e
    return extracted

def load_transactions(source_file="Expenso_Master_Tracker.xlsx", vault_file=None):
    """Reconcile both sources while retaining multiplicity of legacy rows."""
    workbook_rows = extract_transactions_from_workbook(source_file)
    vault_rows = extract_transactions_from_vault(vault_file)

    def legacy_key(row):
        return tuple(str(value or "").strip() for value in row[:2]) + (
            float(row[2] or 0),
        ) + tuple(str(value or "").strip() for value in row[3:7])

    workbook_ids = {row[8] for row in workbook_rows if len(row) > 8 and row[8]}
    workbook_legacy = Counter(legacy_key(row) for row in workbook_rows)
    for row in vault_rows:
        tx_id = row[8]
        if tx_id and tx_id in workbook_ids:
            continue
        key = legacy_key(row)
        if (not tx_id) and workbook_legacy[key]:
            workbook_legacy[key] -= 1
            continue
        workbook_rows.append(row)
        if tx_id:
            workbook_ids.add(tx_id)
    return workbook_rows

def build_tracker_workbook(config=None, transactions=None, bill_payments=None):
    """
    CORE WORKBOOK BUILDER:
    Constructs the complete 7-sheet Expenso financial workbook.
    - If transactions is None or empty ([]), builds the complete blank structure ready for fresh deployment.
    - If transactions has data, populates Raw_Expenses and mirrors into Credit_Cards Zone 3.
    """
    if config is None:
        config = load_config()
    if transactions is None:
        transactions = []

    profile = config.get("user_profile", {})
    cur_code = profile.get("currency_code", "INR")
    INR_FORMAT = profile.get("currency_format", '"₹"#,##,##0.00')
    INR_NO_DEC = profile.get("currency_format_no_dec", '"₹"#,##,##0')
    PCT_FORMAT = profile.get("percentage_format", "0.0%")

    user_budget_categories = [
        (c["name"], c["monthly_budget"]) if isinstance(c, dict) else c
        for c in config.get("budget_categories", [])
    ]
    if not user_budget_categories:
        user_budget_categories = [("📦 General Expenses", 5000)]

    user_payment_sources = config.get("payment_sources", [])
    if not user_payment_sources:
        user_payment_sources = ["💵 Cash"]

    report_accounts = list(dict.fromkeys(
        user_payment_sources + [str(row[4]) for row in transactions if row[4]]
    ))
    report_categories = list(dict.fromkeys(
        [name for name, _ in user_budget_categories] +
        [str(row[3]) for row in transactions if row[3] and "bill settlement" not in str(row[3]).lower()]
    ))
    configured_cards = config.get("credit_cards", [])
    historical_data = [
        (h["month_name"], h["month_code"], h["budget"], h["spend"], h["notes"]) if isinstance(h, dict) else h
        for h in config.get("historical_data", [])
    ]
    active_year = int(config.get("timeline", {}).get("active_year") or datetime.date.today().year)
    rolling_forward_months = [
        (datetime.date(active_year, month, 1).strftime("%b"), f"{active_year}-{month:02d}")
        for month in range(1, 13)
    ]
    budget_total = f"Settings_and_Categories!$B${len(user_budget_categories) + 2}"

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # =========================================================================
    # MODERN FINTECH COLOR PALETTE & ENRICHED CONTENT ROW STYLING
    # =========================================================================
    NAVY_900 = "221638"       # Deep Midnight / Premium Dark
    NAVY_800 = "35254E"       # Slate Navy Header
    EMERALD_600 = "0D766E"    # FinTech Green (Income / Success)
    EMERALD_700 = "115E59"    # Deep Emerald
    EMERALD_100 = "DCD2F3"    # Rich Emerald Accent Tint
    EMERALD_50 = "ECFDF5"     # Soft Emerald Tint
    
    # Enriched Content Row Colors (Subtle, professional, distinct)
    ROW_A_COLOR = "FAF8FD"    # Crisp soft slate
    ROW_B_COLOR = "F1EDF8"    # Soft ice-slate tint
    ROW_ACCENT_COLOR = "E6F4EA" # Soft mint tint
    TOTAL_COLOR = "DCD2F3"    # Bold emerald summary fill
    CARD_BG_COLOR = "FAF8FD"  # Card background
    WHITE = "FFFFFF"
    
    ROSE_500 = "F43F5E"       # Vibrant Rose (Expense Accent)
    AMBER_500 = "F59E0B"      # Amber Gold (Warning / Burn Rate)
    BLUE_500 = "3B82F6"       # Sky Indigo (Budget Accent)
    VIOLET_500 = "8B5CF6"     # Violet (Investments Accent)
    SLATE_200 = "E2E8F0"      # Crisp Grid Borders
    SLATE_400 = "94A3B8"      # Subtitles
    SLATE_600 = "475569"      # Labels

    FONT_FAMILY = "Aptos"

    font_brand = Font(name=FONT_FAMILY, size=16, bold=True, color=WHITE)
    font_tagline = Font(name=FONT_FAMILY, size=9, italic=True, color=SLATE_400)
    font_section = Font(name=FONT_FAMILY, size=11, bold=True, color=NAVY_900)
    font_th = Font(name=FONT_FAMILY, size=9, bold=True, color=WHITE)
    font_td = Font(name=FONT_FAMILY, size=9, color=NAVY_900)
    font_td_bold = Font(name=FONT_FAMILY, size=9, bold=True, color=NAVY_900)
    font_kpi_label = Font(name=FONT_FAMILY, size=8, bold=True, color=SLATE_600)
    font_kpi_val = Font(name=FONT_FAMILY, size=17, bold=True, color=NAVY_900)
    font_kpi_sub = Font(name=FONT_FAMILY, size=7, color=SLATE_400)
    font_control_label = Font(name=FONT_FAMILY, size=9, bold=True, color=SLATE_600)
    font_control_val = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY_900)

    # Fills
    fill_navy = PatternFill(start_color=NAVY_900, end_color=NAVY_900, fill_type="solid")
    fill_subnav = PatternFill(start_color=NAVY_800, end_color=NAVY_800, fill_type="solid")
    fill_emerald = PatternFill(start_color=EMERALD_600, end_color=EMERALD_600, fill_type="solid")
    fill_card = PatternFill(start_color=CARD_BG_COLOR, end_color=CARD_BG_COLOR, fill_type="solid")
    fill_white = PatternFill(start_color=WHITE, end_color=WHITE, fill_type="solid")
    fill_highlight = PatternFill(start_color=EMERALD_50, end_color=EMERALD_50, fill_type="solid")
    
    # Enriched row fills
    fill_row_a = PatternFill(start_color=ROW_A_COLOR, end_color=ROW_A_COLOR, fill_type="solid")
    fill_row_b = PatternFill(start_color=ROW_B_COLOR, end_color=ROW_B_COLOR, fill_type="solid")
    fill_row_accent = PatternFill(start_color=ROW_ACCENT_COLOR, end_color=ROW_ACCENT_COLOR, fill_type="solid")
    fill_total_emerald = PatternFill(start_color=TOTAL_COLOR, end_color=TOTAL_COLOR, fill_type="solid")

    # Borders
    border_subtle = Side(border_style="thin", color=SLATE_200)
    card_border = Border(left=border_subtle, right=border_subtle, top=border_subtle, bottom=border_subtle)
    border_thick = Side(border_style="medium", color=NAVY_900)
    border_double = Side(border_style="double", color=NAVY_900)
    th_border = Border(bottom=border_thick, left=border_subtle, right=border_subtle, top=border_subtle)
    total_border = Border(top=border_subtle, bottom=border_double, left=border_subtle, right=border_subtle)

    def kpi_card_border(top_color):
        top_side = Side(border_style="medium", color=top_color)
        return Border(left=border_subtle, right=border_subtle, top=top_side, bottom=border_subtle)

    # =========================================================================
    # TAB: Settings_and_Categories (Row 1 = Headers)
    # =========================================================================
    ws_settings = wb.create_sheet(title="Settings_and_Categories")
    ws_settings.views.sheetView[0].showGridLines = True

    settings_cols = [
        ("A", "Expense Category", 34),
        ("B", f"Monthly Budget ({cur_code})", 20),
        ("C", "", 3),
        ("D", "Payment Modes & Accounts", 32),
        ("E", "Payment Category", 20),
        ("F", "", 3),
        ("G", "Configuration Key", 24),
        ("H", "Value", 24)
    ]
    for col, title, width in settings_cols:
        ws_settings.column_dimensions[col].width = width
        if title:
            c = ws_settings[f"{col}1"]
            c.value = title
            c.font = font_th
            c.fill = fill_subnav
            c.alignment = Alignment(horizontal="center", vertical="center")
    ws_settings.row_dimensions[1].height = 28

    for idx, (cat, bud) in enumerate(user_budget_categories, start=2):
        ws_settings[f"A{idx}"] = cat
        ws_settings[f"A{idx}"].font = font_td
        ws_settings[f"A{idx}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_settings[f"A{idx}"].border = card_border
        ws_settings[f"A{idx}"].fill = fill_row_a if idx % 2 == 0 else fill_row_b

        ws_settings[f"B{idx}"] = bud
        ws_settings[f"B{idx}"].font = font_td
        ws_settings[f"B{idx}"].number_format = INR_FORMAT
        ws_settings[f"B{idx}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_settings[f"B{idx}"].border = card_border
        ws_settings[f"B{idx}"].fill = fill_row_a if idx % 2 == 0 else fill_row_b

    # Settings Total Row
    set_tot_row = len(user_budget_categories) + 2
    ws_settings[f"A{set_tot_row}"] = "TOTAL MONTHLY BUDGET"
    ws_settings[f"A{set_tot_row}"].font = font_td_bold
    ws_settings[f"A{set_tot_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_settings[f"A{set_tot_row}"].fill = fill_total_emerald
    ws_settings[f"A{set_tot_row}"].border = total_border

    ws_settings[f"B{set_tot_row}"] = f"=SUM(B2:B{set_tot_row-1})"
    ws_settings[f"B{set_tot_row}"].font = font_td_bold
    ws_settings[f"B{set_tot_row}"].number_format = INR_FORMAT
    ws_settings[f"B{set_tot_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_settings[f"B{set_tot_row}"].fill = fill_total_emerald
    ws_settings[f"B{set_tot_row}"].border = total_border

    # Payment Modes & Accounts (starts row 2) with 3 Categories: Bank Account, Credit, Wallet
    for idx, acc in enumerate(user_payment_sources, start=2):
        c = ws_settings[f"D{idx}"]
        c.value = acc
        c.data_type = "s"
        c.font = font_td
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c.border = card_border
        c.fill = fill_row_a if idx % 2 == 0 else fill_row_b

        # Column E: Payment Category
        default_type = "Bank Account" if "🏦" in acc else "Credit" if "💳" in acc else "Wallet"
        p_cat = config.get("account_types", {}).get(acc, default_type)
        e_cell = ws_settings[f"E{idx}"]
        e_cell.value = p_cat
        e_cell.font = font_td_bold
        e_cell.border = card_border
        e_cell.alignment = Alignment(horizontal="center", vertical="center")
        e_cell.fill = fill_row_a if idx % 2 == 0 else fill_row_b

    cur_sym = profile.get("currency_symbol", "₹")
    config_items = [
        ("Base Currency", f"{cur_code} ({cur_sym})"),
        ("Currency Symbol", cur_sym),
        ("Currency Format", INR_FORMAT),
        ("Currency Preview", 123456.78),
        ("Locale", "en-IN" if profile.get("number_system", "indian") == "indian" else "en-US"),
        ("Active Calendar Year", active_year),
        ("Active Month Code", '=TEXT(TODAY(),"yyyy-mm")'),
        ("Active Month Name", '=TEXT(TODAY(),"mmmm yyyy")'),
        ("Tracking Mode", "Pure Expense Tracking")
    ]
    config_items = dict(config_items)
    config_items.update(config.get("workbook_preferences", {}))
    for idx, (k, v) in enumerate(config_items.items(), start=2):
        ws_settings[f"G{idx}"] = k
        ws_settings[f"G{idx}"].font = font_td_bold
        ws_settings[f"G{idx}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_settings[f"G{idx}"].border = card_border
        ws_settings[f"G{idx}"].fill = fill_row_a if idx % 2 == 0 else fill_row_b

        ws_settings[f"H{idx}"] = v
        if k == "Currency Format":
            ws_settings[f"H{idx}"].number_format = "@"
        elif k == "Currency Preview":
            ws_settings[f"H{idx}"].number_format = INR_FORMAT
        ws_settings[f"H{idx}"].font = font_td
        ws_settings[f"H{idx}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_settings[f"H{idx}"].border = card_border
        ws_settings[f"H{idx}"].fill = fill_row_a if idx % 2 == 0 else fill_row_b

    # =========================================================================
    # TAB: Raw_Expenses (Row 1 = Headers; Preserves all user transactions)
    # =========================================================================
    ws_raw = wb.create_sheet(title="Raw_Expenses")
    ws_raw.views.sheetView[0].showGridLines = True

    raw_headers = [
        ("A", "Submission Time Stamp", 24),
        ("B", "Date", 13),
        ("C", "Amount (₹)", 16),
        ("D", "Category", 34),
        ("E", "Payment Mode / Bank", 30),
        ("F", "Description", 32),
        ("G", "Tags", 18),
        ("H", "Month_Year", 13),
        ("I", "Transaction ID", 39),
        ("J", "Transaction Type", 22),
        ("K", "Destination Card", 32)
    ]
    for col, title, width in raw_headers:
        c = ws_raw[f"{col}1"]
        c.value = title
        c.font = font_th
        c.fill = fill_emerald
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws_raw.column_dimensions[col].width = width
    ws_raw.row_dimensions[1].height = 28

    # Native Data Validation dropdowns for Category (Col D) and Payment Account (Col E)
    cat_last_row = len(user_budget_categories) + 1
    cat_dv = DataValidation(type="list", formula1=f"=Settings_and_Categories!$A$2:$A${cat_last_row}", allow_blank=True)
    cat_dv.error = "Select a valid category envelope from the dropdown"
    cat_dv.errorTitle = "Invalid Category"
    cat_dv.prompt = "Choose from configured budget envelopes"
    cat_dv.promptTitle = "Expense Category"
    ws_raw.add_data_validation(cat_dv)
    cat_dv.add("D2:D1048576")

    pay_last_row = len(user_payment_sources) + 1
    pay_dv = DataValidation(type="list", formula1=f"=Settings_and_Categories!$D$2:$D${pay_last_row}", allow_blank=True)
    pay_dv.error = "Select a valid payment account from the dropdown"
    pay_dv.errorTitle = "Invalid Payment Mode"
    pay_dv.prompt = "Choose bank, card, or wallet"
    pay_dv.promptTitle = "Payment Mode"
    ws_raw.add_data_validation(pay_dv)
    pay_dv.add("E2:E1048576")

    # Preserve and re-insert any existing transaction data with enriched alternating rows
    if transactions:
        for r_offset, row_vals in enumerate(transactions):
            curr_r = 2 + r_offset
            row_fill = fill_row_a if r_offset % 2 == 0 else fill_row_b
            row_vals = list(row_vals) + [None] * (11 - len(row_vals))
            if not row_vals[9]:
                row_vals[9] = "Settlement" if "bill settlement" in str(row_vals[3]).lower() else "Expense"
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws_raw.cell(row=curr_r, column=c_idx, value=None if val == "" else val)
                if isinstance(val, str) and val.startswith("="):
                    cell.data_type = "s"
                cell.font = font_td
                cell.border = card_border
                cell.fill = row_fill
                if c_idx == 3:
                    cell.number_format = INR_FORMAT
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx in (1, 2, 8):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
            ws_raw.row_dimensions[curr_r].height = 20
        print(f"📦 Preserved {len(transactions)} existing transaction rows in Raw_Expenses!")

    # =========================================================================
    # TAB: Monthly_Matrix (12-Month Category Spending Distribution)
    # SECTION 1: Category Budget Distribution across 12 calendar months (Real-time live SUMIFS)
    # =========================================================================
    ws_matrix = wb.create_sheet(title="Monthly_Matrix")
    ws_matrix.views.sheetView[0].showGridLines = True

    ws_matrix.merge_cells("A1:O1")
    ws_matrix["A1"] = "📊 EXPENSO — CATEGORY SPENDING MATRIX (12-MONTH VIEW)"
    ws_matrix["A1"].font = font_brand
    ws_matrix["A1"].fill = fill_navy
    ws_matrix["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_matrix.row_dimensions[1].height = 34

    ws_matrix.merge_cells("A2:O2")
    ws_matrix["A2"] = '="✨ Active Rolling Period: " & TEXT(TODAY(),"mmmm yyyy") & " Onwards  •  Live Category Envelope Allocation  •  Real-Time Dynamic Tracking"'
    ws_matrix["A2"].font = font_tagline
    ws_matrix["A2"].fill = fill_subnav
    ws_matrix["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_matrix.row_dimensions[2].height = 20

    # -------------------------------------------------------------------------
    # SECTION 1: DETAILED CATEGORY BUDGET DISTRIBUTION (12-MONTH VIEW)
    # -------------------------------------------------------------------------
    ws_matrix.merge_cells("A3:O3")
    ws_matrix["A3"] = "📊 SECTION 1: DETAILED CATEGORY BUDGET DISTRIBUTION (12-MONTH VIEW • REAL-TIME)"
    ws_matrix["A3"].font = font_section
    ws_matrix["A3"].fill = fill_highlight
    ws_matrix["A3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_i in range(1, 16):
        ws_matrix[f"{get_column_letter(c_i)}3"].border = card_border
    ws_matrix.row_dimensions[3].height = 24

    ws_matrix["A4"] = "User Budget Category"
    ws_matrix["A4"].font = font_th
    ws_matrix["A4"].fill = fill_emerald
    ws_matrix["A4"].alignment = Alignment(horizontal="center", vertical="center")
    ws_matrix["A4"].border = th_border
    ws_matrix.column_dimensions["A"].width = 34

    for m_idx, (m_lbl, m_code) in enumerate(rolling_forward_months, start=1):
        col_letter = get_column_letter(m_idx + 1)
        c = ws_matrix[f"{col_letter}4"]
        c.value = m_lbl
        c.font = font_th
        c.fill = fill_emerald
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = th_border
        ws_matrix.column_dimensions[col_letter].width = 13

    ws_matrix["N4"] = "Tracked Total (₹)"
    ws_matrix["N4"].font = font_th
    ws_matrix["N4"].fill = fill_subnav
    ws_matrix["N4"].alignment = Alignment(horizontal="center", vertical="center")
    ws_matrix["N4"].border = th_border
    ws_matrix.column_dimensions["N"].width = 16

    ws_matrix["O4"] = "Monthly Avg (₹)"
    ws_matrix["O4"].font = font_th
    ws_matrix["O4"].fill = fill_subnav
    ws_matrix["O4"].alignment = Alignment(horizontal="center", vertical="center")
    ws_matrix["O4"].border = th_border
    ws_matrix.column_dimensions["O"].width = 16
    ws_matrix.row_dimensions[4].height = 24

    num_cats = len(user_budget_categories)
    for idx, (cat, _) in enumerate(user_budget_categories, start=1):
        cat_idx = idx + 4
        cat_fill = fill_row_a if idx % 2 == 1 else fill_row_b
        ws_matrix[f"A{cat_idx}"] = cat
        ws_matrix[f"A{cat_idx}"].font = font_td
        ws_matrix[f"A{cat_idx}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_matrix[f"A{cat_idx}"].border = card_border
        ws_matrix[f"A{cat_idx}"].fill = cat_fill

        for m_idx, (_, m_code) in enumerate(rolling_forward_months, start=1):
            col_letter = get_column_letter(m_idx + 1)
            c = ws_matrix[f"{col_letter}{cat_idx}"]
            c.value = f'=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$D:$D, $A{cat_idx}, Raw_Expenses!$H:$H, "{m_code}",Raw_Expenses!$J:$J,"<>Settlement",Raw_Expenses!$D:$D,"<>*Bill Settlement*")'
            c.number_format = INR_NO_DEC
            c.font = font_td
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.border = card_border
            c.fill = cat_fill

        ws_matrix[f"N{cat_idx}"] = f"=SUM(B{cat_idx}:M{cat_idx})"
        ws_matrix[f"N{cat_idx}"].number_format = INR_NO_DEC
        ws_matrix[f"N{cat_idx}"].font = font_td_bold
        ws_matrix[f"N{cat_idx}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_matrix[f"N{cat_idx}"].border = card_border
        ws_matrix[f"N{cat_idx}"].fill = cat_fill

        ws_matrix[f"O{cat_idx}"] = f"=AVERAGE(B{cat_idx}:M{cat_idx})"
        ws_matrix[f"O{cat_idx}"].number_format = INR_NO_DEC
        ws_matrix[f"O{cat_idx}"].font = font_td
        ws_matrix[f"O{cat_idx}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_matrix[f"O{cat_idx}"].border = card_border
        ws_matrix[f"O{cat_idx}"].fill = cat_fill
        ws_matrix.row_dimensions[cat_idx].height = 20

    matrix_tot_row = num_cats + 5
    ws_matrix[f"A{matrix_tot_row}"] = "TOTAL EXPENSES (₹)"
    ws_matrix[f"A{matrix_tot_row}"].font = font_td_bold
    ws_matrix[f"A{matrix_tot_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_matrix[f"A{matrix_tot_row}"].fill = fill_total_emerald
    ws_matrix[f"A{matrix_tot_row}"].border = total_border

    for m_idx in range(1, 13):
        col_letter = get_column_letter(m_idx + 1)
        c = ws_matrix[f"{col_letter}{matrix_tot_row}"]
        c.value = f"=SUM({col_letter}5:{col_letter}{matrix_tot_row-1})"
        c.number_format = INR_NO_DEC
        c.font = font_td_bold
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.fill = fill_total_emerald
        c.border = total_border

    ws_matrix[f"N{matrix_tot_row}"] = f"=SUM(N5:N{matrix_tot_row-1})"
    ws_matrix[f"N{matrix_tot_row}"].number_format = INR_NO_DEC
    ws_matrix[f"N{matrix_tot_row}"].font = font_td_bold
    ws_matrix[f"N{matrix_tot_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_matrix[f"N{matrix_tot_row}"].fill = fill_total_emerald
    ws_matrix[f"N{matrix_tot_row}"].border = total_border

    ws_matrix[f"O{matrix_tot_row}"] = f"=AVERAGE(B{matrix_tot_row}:M{matrix_tot_row})"
    ws_matrix[f"O{matrix_tot_row}"].number_format = INR_NO_DEC
    ws_matrix[f"O{matrix_tot_row}"].font = font_td_bold
    ws_matrix[f"O{matrix_tot_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_matrix[f"O{matrix_tot_row}"].fill = fill_total_emerald
    ws_matrix[f"O{matrix_tot_row}"].border = total_border
    ws_matrix.row_dimensions[matrix_tot_row].height = 22

    # Monthly Budget Cap Row
    bud_row = matrix_tot_row + 1
    ws_matrix[f"A{bud_row}"] = "MONTHLY BUDGET CAP (₹)"
    ws_matrix[f"A{bud_row}"].font = font_td_bold
    ws_matrix[f"A{bud_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_matrix[f"A{bud_row}"].fill = fill_row_b
    ws_matrix[f"A{bud_row}"].border = card_border
    for m_idx in range(1, 13):
        col_letter = get_column_letter(m_idx + 1)
        c = ws_matrix[f"{col_letter}{bud_row}"]
        c.value = f"={budget_total}"
        c.number_format = INR_NO_DEC
        c.font = font_td_bold
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.fill = fill_row_b
        c.border = card_border
    ws_matrix[f"N{bud_row}"] = f"={budget_total}*12"
    ws_matrix[f"N{bud_row}"].number_format = INR_NO_DEC
    ws_matrix[f"N{bud_row}"].font = font_td_bold
    ws_matrix[f"N{bud_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_matrix[f"N{bud_row}"].fill = fill_row_b
    ws_matrix[f"N{bud_row}"].border = card_border

    ws_matrix[f"O{bud_row}"] = f"={budget_total}"
    ws_matrix[f"O{bud_row}"].number_format = INR_NO_DEC
    ws_matrix[f"O{bud_row}"].font = font_td
    ws_matrix[f"O{bud_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_matrix[f"O{bud_row}"].fill = fill_row_b
    ws_matrix[f"O{bud_row}"].border = card_border
    ws_matrix.row_dimensions[bud_row].height = 20

    # Remaining Budget Variance Row
    var_row = bud_row + 1
    ws_matrix[f"A{var_row}"] = "REMAINING BUDGET VARIANCE (₹)"
    ws_matrix[f"A{var_row}"].font = font_td_bold
    ws_matrix[f"A{var_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_matrix[f"A{var_row}"].fill = fill_row_accent
    ws_matrix[f"A{var_row}"].border = total_border
    for m_idx in range(1, 13):
        col_letter = get_column_letter(m_idx + 1)
        c = ws_matrix[f"{col_letter}{var_row}"]
        c.value = f"={col_letter}{bud_row}-{col_letter}{matrix_tot_row}"
        c.number_format = INR_NO_DEC
        c.font = font_td_bold
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.fill = fill_row_accent
        c.border = total_border
    ws_matrix[f"N{var_row}"] = f"=N{bud_row}-N{matrix_tot_row}"
    ws_matrix[f"N{var_row}"].number_format = INR_NO_DEC
    ws_matrix[f"N{var_row}"].font = font_td_bold
    ws_matrix[f"N{var_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_matrix[f"N{var_row}"].fill = fill_row_accent
    ws_matrix[f"N{var_row}"].border = total_border

    ws_matrix[f"O{var_row}"] = f"=AVERAGE(B{var_row}:M{var_row})"
    ws_matrix[f"O{var_row}"].number_format = INR_NO_DEC
    ws_matrix[f"O{var_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_matrix[f"O{var_row}"].font = font_td
    ws_matrix[f"O{var_row}"].fill = fill_row_accent
    ws_matrix[f"O{var_row}"].border = total_border
    ws_matrix.row_dimensions[var_row].height = 22

    # Spacer
    ws_matrix.row_dimensions[var_row + 1].height = 14

    # =========================================================================
    # TAB: Historical_Archive (Pre-Expenso Historical Spends & Multi-Year Ledger)
    # SECTION 1: 2026 Historical Monthly Spends & Budget Caps (Jan 2026 – Oct 2026)
    # SECTION 2: Multi-Year Annual Performance Archive (Consolidating Historical + Live)
    # =========================================================================
    ws_hist = wb.create_sheet(title="Historical_Archive")
    ws_hist.views.sheetView[0].showGridLines = True

    hist_col_widths = {
        "A": 24, # Calendar Month / Year
        "B": 22, # Monthly Budget Cap / Total Spend
        "C": 20, # Actual Spend / Annual Budget Cap
        "D": 22, # Surplus / Under/Over Budget
        "E": 16, # % Budget Spent / Used
        "F": 20, # Budget Status
        "G": 38  # Historical Tracking Notes / Consolidation Notes
    }
    for col, width in hist_col_widths.items():
        ws_hist.column_dimensions[col].width = width

    ws_hist.merge_cells("A1:G1")
    ws_hist["A1"] = "📜 EXPENSO — HISTORICAL SPENDING & ANNUAL ARCHIVE"
    ws_hist["A1"].font = font_brand
    ws_hist["A1"].fill = fill_navy
    ws_hist["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_hist.row_dimensions[1].height = 34

    ws_hist.merge_cells("A2:G2")
    ws_hist["A2"] = '="Imported historical summaries"'
    ws_hist["A2"].font = font_tagline
    ws_hist["A2"].fill = fill_subnav
    ws_hist["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_hist.row_dimensions[2].height = 20

    # Spacer
    ws_hist.row_dimensions[3].height = 12

    # -------------------------------------------------------------------------
    # SECTION 1: 2026 HISTORICAL PRE-EXPENSO TOTALS (JAN 2026 – OCT 2026)
    # -------------------------------------------------------------------------
    sec1_hdr_row = 4
    ws_hist.merge_cells(f"A{sec1_hdr_row}:G{sec1_hdr_row}")
    ws_hist[f"A{sec1_hdr_row}"] = "HISTORICAL MONTHLY SUMMARIES"
    ws_hist[f"A{sec1_hdr_row}"].font = font_section
    ws_hist[f"A{sec1_hdr_row}"].fill = fill_highlight
    ws_hist[f"A{sec1_hdr_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_i in range(1, 8):
        ws_hist[f"{get_column_letter(c_i)}{sec1_hdr_row}"].border = card_border
    ws_hist.row_dimensions[sec1_hdr_row].height = 24

    sec1_sub_row = sec1_hdr_row + 1
    ws_hist.merge_cells(f"A{sec1_sub_row}:G{sec1_sub_row}")
    ws_hist[f"A{sec1_sub_row}"] = "Pre-Expenso monthly spend totals • Jan–Jun budget: ₹60,000/mo • Jul–Oct budget: ₹1,00,000/mo • Grounded historical baseline"
    ws_hist[f"A{sec1_sub_row}"].font = font_kpi_sub
    ws_hist[f"A{sec1_sub_row}"].fill = fill_card
    ws_hist[f"A{sec1_sub_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_i in range(1, 8):
        ws_hist[f"{get_column_letter(c_i)}{sec1_sub_row}"].border = card_border
    ws_hist.row_dimensions[sec1_sub_row].height = 20

    sec1_th_row = sec1_sub_row + 1
    hist_cols = [
        ("A", "Calendar Month", 24),
        ("B", "Monthly Budget Cap (₹)", 22),
        ("C", "Actual Spend (₹)", 20),
        ("D", "Surplus / Remaining (₹)", 22),
        ("E", "% Budget Spent", 16),
        ("F", "Budget Status", 20),
        ("G", "Historical Tracking Notes", 38)
    ]
    for col, title, width in hist_cols:
        c = ws_hist[f"{col}{sec1_th_row}"]
        c.value = title
        c.font = font_th
        c.fill = fill_subnav
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = th_border
    ws_hist.row_dimensions[sec1_th_row].height = 24

    hist_start_row = sec1_th_row + 1  # Row 7
    for h_i, (m_name, m_code, b_cap, s_val, note) in enumerate(historical_data):
        curr_h_row = hist_start_row + h_i
        h_fill = fill_row_a if h_i % 2 == 0 else fill_row_b

        ws_hist[f"A{curr_h_row}"] = m_name
        ws_hist[f"A{curr_h_row}"].font = font_td_bold
        ws_hist[f"A{curr_h_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws_hist[f"B{curr_h_row}"] = b_cap
        ws_hist[f"B{curr_h_row}"].font = font_td
        ws_hist[f"B{curr_h_row}"].number_format = INR_NO_DEC
        ws_hist[f"B{curr_h_row}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_hist[f"C{curr_h_row}"] = s_val
        ws_hist[f"C{curr_h_row}"].font = font_td_bold
        ws_hist[f"C{curr_h_row}"].number_format = INR_NO_DEC
        ws_hist[f"C{curr_h_row}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_hist[f"D{curr_h_row}"] = f"=B{curr_h_row}-C{curr_h_row}"
        ws_hist[f"D{curr_h_row}"].font = font_td
        ws_hist[f"D{curr_h_row}"].number_format = INR_NO_DEC
        ws_hist[f"D{curr_h_row}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_hist[f"E{curr_h_row}"] = f"=IF(B{curr_h_row}>0, C{curr_h_row}/B{curr_h_row}, 0)"
        ws_hist[f"E{curr_h_row}"].font = font_td
        ws_hist[f"E{curr_h_row}"].number_format = PCT_FORMAT
        ws_hist[f"E{curr_h_row}"].alignment = Alignment(horizontal="center", vertical="center")

        ws_hist[f"F{curr_h_row}"] = f'=IF(C{curr_h_row}=0, "⚪ Mostly At Home", IF(E{curr_h_row}<=0.75, "🟢 Safe (<75%)", IF(E{curr_h_row}<=1, "🟢 Under Budget", "🔴 Over Budget")))'
        ws_hist[f"F{curr_h_row}"].font = font_td
        ws_hist[f"F{curr_h_row}"].alignment = Alignment(horizontal="center", vertical="center")

        ws_hist[f"G{curr_h_row}"] = note
        ws_hist[f"G{curr_h_row}"].font = font_tagline
        ws_hist[f"G{curr_h_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        for col in ["A", "B", "C", "D", "E", "F", "G"]:
            c = ws_hist[f"{col}{curr_h_row}"]
            c.border = card_border
            c.fill = h_fill
        ws_hist.row_dimensions[curr_h_row].height = 20

    hist_tot_row = hist_start_row + max(1, len(historical_data))
    ws_hist[f"A{hist_tot_row}"] = "HISTORICAL TOTAL"
    ws_hist[f"A{hist_tot_row}"].font = font_td_bold
    ws_hist[f"A{hist_tot_row}"].fill = fill_total_emerald
    ws_hist[f"A{hist_tot_row}"].border = total_border
    ws_hist[f"A{hist_tot_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws_hist[f"B{hist_tot_row}"] = f"=SUM(B{hist_start_row}:B{hist_tot_row-1})"
    ws_hist[f"B{hist_tot_row}"].font = font_td_bold
    ws_hist[f"B{hist_tot_row}"].number_format = INR_NO_DEC
    ws_hist[f"B{hist_tot_row}"].fill = fill_total_emerald
    ws_hist[f"B{hist_tot_row}"].border = total_border
    ws_hist[f"B{hist_tot_row}"].alignment = Alignment(horizontal="right", vertical="center")

    ws_hist[f"C{hist_tot_row}"] = f"=SUM(C{hist_start_row}:C{hist_tot_row-1})"
    ws_hist[f"C{hist_tot_row}"].font = font_td_bold
    ws_hist[f"C{hist_tot_row}"].number_format = INR_NO_DEC
    ws_hist[f"C{hist_tot_row}"].fill = fill_total_emerald
    ws_hist[f"C{hist_tot_row}"].border = total_border
    ws_hist[f"C{hist_tot_row}"].alignment = Alignment(horizontal="right", vertical="center")

    ws_hist[f"D{hist_tot_row}"] = f"=B{hist_tot_row}-C{hist_tot_row}"
    ws_hist[f"D{hist_tot_row}"].font = font_td_bold
    ws_hist[f"D{hist_tot_row}"].number_format = INR_NO_DEC
    ws_hist[f"D{hist_tot_row}"].fill = fill_total_emerald
    ws_hist[f"D{hist_tot_row}"].border = total_border
    ws_hist[f"D{hist_tot_row}"].alignment = Alignment(horizontal="right", vertical="center")

    ws_hist[f"E{hist_tot_row}"] = f"=IF(B{hist_tot_row}>0, C{hist_tot_row}/B{hist_tot_row}, 0)"
    ws_hist[f"E{hist_tot_row}"].font = font_td_bold
    ws_hist[f"E{hist_tot_row}"].number_format = PCT_FORMAT
    ws_hist[f"E{hist_tot_row}"].fill = fill_total_emerald
    ws_hist[f"E{hist_tot_row}"].border = total_border
    ws_hist[f"E{hist_tot_row}"].alignment = Alignment(horizontal="center", vertical="center")

    ws_hist[f"F{hist_tot_row}"] = '="🟢 Under Budget"'
    ws_hist[f"F{hist_tot_row}"].font = font_td_bold
    ws_hist[f"F{hist_tot_row}"].fill = fill_total_emerald
    ws_hist[f"F{hist_tot_row}"].border = total_border
    ws_hist[f"F{hist_tot_row}"].alignment = Alignment(horizontal="center", vertical="center")

    ws_hist[f"G{hist_tot_row}"] = "Aggregated Pre-Expenso Spend Baseline"
    ws_hist[f"G{hist_tot_row}"].font = font_td_bold
    ws_hist[f"G{hist_tot_row}"].fill = fill_total_emerald
    ws_hist[f"G{hist_tot_row}"].border = total_border
    ws_hist.row_dimensions[hist_tot_row].height = 22

    # Spacer
    ws_hist.row_dimensions[hist_tot_row + 1].height = 14

    # -------------------------------------------------------------------------
    # SECTION 2: MULTI-YEAR ANNUAL PERFORMANCE ARCHIVE
    # -------------------------------------------------------------------------
    annual_hdr_row = hist_tot_row + 2
    ws_hist.merge_cells(f"A{annual_hdr_row}:G{annual_hdr_row}")
    ws_hist[f"A{annual_hdr_row}"] = "📈 SECTION 2: MULTI-YEAR ANNUAL PERFORMANCE ARCHIVE (CONTINUOUS YEAR-OVER-YEAR)"
    ws_hist[f"A{annual_hdr_row}"].font = font_section
    ws_hist[f"A{annual_hdr_row}"].fill = fill_highlight
    ws_hist[f"A{annual_hdr_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_i in range(1, 8):
        ws_hist[f"{get_column_letter(c_i)}{annual_hdr_row}"].border = card_border
    ws_hist.row_dimensions[annual_hdr_row].height = 24

    annual_sub_row = annual_hdr_row + 1
    ws_hist.merge_cells(f"A{annual_sub_row}:G{annual_sub_row}")
    ws_hist[f"A{annual_sub_row}"] = "Year totals from the transaction ledger"
    ws_hist[f"A{annual_sub_row}"].font = font_kpi_sub
    ws_hist[f"A{annual_sub_row}"].fill = fill_card
    ws_hist[f"A{annual_sub_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_i in range(1, 8):
        ws_hist[f"{get_column_letter(c_i)}{annual_sub_row}"].border = card_border
    ws_hist.row_dimensions[annual_sub_row].height = 20

    annual_cols = [
        ("A", "Calendar Year", 16),
        ("B", "Total Spend (₹)", 20),
        ("C", "Annual Budget Cap (₹)", 22),
        ("D", "Under/Over Budget (₹)", 22),
        ("E", "% Budget Used", 16),
        ("F", "Budget Status", 20),
        ("G", "Consolidation Notes", 38)
    ]
    for col, title, width in annual_cols:
        c = ws_hist[f"{col}{annual_sub_row+1}"]
        c.value = title
        c.font = font_th
        c.fill = fill_subnav
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = th_border
    ws_hist.row_dimensions[annual_sub_row+1].height = 22

    annual_notes = config.get("annual_notes", {})
    historical_rows = {month[1]: hist_start_row + i for i, month in enumerate(historical_data)}
    years = sorted({active_year, *annual_notes, *(int(code[:4]) for code in historical_rows), *(int(str(row[1])[:4]) for row in transactions
                                      if str(row[1])[:4].isdigit())})
    for offset, year in enumerate(years, start=2):
        row = annual_sub_row + offset
        ws_hist[f"A{row}"] = year
        months = [f"{year}-{month:02d}" for month in range(1, 13)]
        recorded = [historical_rows[month] for month in months if month in historical_rows]
        if recorded:
            spend_parts = [f"C{source_row}" for source_row in recorded]
            spend_parts.extend(
                f'SUMIFS(Raw_Expenses!$C:$C,Raw_Expenses!$H:$H,"{month}",Raw_Expenses!$J:$J,"<>Settlement",Raw_Expenses!$D:$D,"<>*Bill Settlement*")'
                for month in months if month not in historical_rows
            )
            ws_hist[f"B{row}"] = "=" + "+".join(spend_parts)
            budget_parts = [f"B{source_row}" for source_row in recorded]
            ws_hist[f"C{row}"] = "=" + "+".join([*budget_parts, f"{budget_total}*{12-len(recorded)}"])
        else:
            ws_hist[f"B{row}"] = f'=SUMIFS(Raw_Expenses!$C:$C,Raw_Expenses!$H:$H,"{year}-*",Raw_Expenses!$J:$J,"<>Settlement",Raw_Expenses!$D:$D,"<>*Bill Settlement*")'
            ws_hist[f"C{row}"] = f"={budget_total}*12"
        ws_hist[f"D{row}"] = f"=C{row}-B{row}"
        ws_hist[f"E{row}"] = f"=IF(C{row}>0,B{row}/C{row},0)"
        ws_hist[f"F{row}"] = f'=IF(D{row}>=0,"Under budget","Over budget")'
        ws_hist[f"G{row}"] = annual_notes.get(year) or "Transaction ledger"
        for col in "ABCDEFG":
            cell = ws_hist[f"{col}{row}"]
            cell.font = font_td
            cell.fill = fill_row_a if offset % 2 == 0 else fill_row_b
            cell.alignment = Alignment(vertical="center")
            if col in "BCD":
                cell.number_format = INR_NO_DEC
            elif col == "E":
                cell.number_format = PCT_FORMAT
        ws_hist.row_dimensions[row].height = 22

    # =========================================================================
    # TAB: Dashboard (DYNAMIC CURRENT-MONTH & MULTI-YEAR COMMAND CENTER)
    # Direct formula calculation: Zero dependency on Budget_vs_Actual!
    # Clean Row 3: E3, F3:H3, I3:Q3 are removed!
    # =========================================================================
    ws_dash = wb.create_sheet(title="Dashboard", index=0)
    ws_dash.views.sheetView[0].showGridLines = True

    widescreen_col_widths = {
        "A": 32, "B": 16, "C": 16, "D": 16, "E": 16,
        "F": 4,  "G": 16, "H": 20, "I": 20, "J": 20, "K": 20,
        "L": 4,  "M": 32, "N": 16, "O": 16, "P": 16, "Q": 16,
    }
    for col, width in widescreen_col_widths.items():
        ws_dash.column_dimensions[col].width = width

    ws_dash.merge_cells("A1:Q1")
    ws_dash["A1"] = "EXPENSO  /  SPENDING OVERVIEW"
    ws_dash["A1"].font = font_brand
    ws_dash["A1"].fill = fill_navy
    ws_dash["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[1].height = 36

    ws_dash.merge_cells("A2:Q2")
    ws_dash["A2"] = "Monthly budgets, spending and account activity"
    ws_dash["A2"].font = font_tagline
    ws_dash["A2"].fill = fill_subnav
    ws_dash["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[2].height = 20

    ws_dash.merge_cells("A3:Q3")
    ws_dash["A3"] = '="REPORTING MONTH   •   " & TEXT(TODAY(),"mmmm yyyy")'
    ws_dash["A3"].font = Font(name=FONT_FAMILY, size=12, bold=True, color=NAVY_900)
    ws_dash["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash["A3"].fill = fill_total_emerald
    ws_dash.row_dimensions[3].height = 30

    # Category Breakdown total row dynamically computed to prevent formula mismatches
    tot_cat_row = len(user_budget_categories) + 11

    # 6 DYNAMIC KPI CARDS (Calculates directly from Category Breakdown summary on Dashboard!)
    kpi_cards = [
        ("A", "C", '="💸 " & UPPER(TEXT(TODAY(),"mmmm")) & " TOTAL SPENT"', '=SUMIFS(Raw_Expenses!$C:$C,Raw_Expenses!$H:$H,TEXT(TODAY(),"yyyy-mm"),Raw_Expenses!$J:$J,"<>Settlement",Raw_Expenses!$D:$D,"<>*Bill Settlement*")', INR_NO_DEC, "⚡ Current Month Outflow", ROSE_500),
        ("D", "E", "🎯 MONTHLY BUDGET", f"=B{tot_cat_row}", INR_NO_DEC, "📋 Monthly Cap Allocation", BLUE_500),
        ("G", "I", "🛡️ REMAINING BUDGET RUNWAY", f"=B{tot_cat_row}-A6", INR_NO_DEC, "🟢 Remaining Unspent Balance", EMERALD_600),
        ("J", "K", "📊 BUDGET UTILIZED", f"=IF(B{tot_cat_row}>0, A6/B{tot_cat_row}, 0)", PCT_FORMAT, "🎯 % of Monthly Budget Envelope", VIOLET_500),
        ("M", "N", "⚡ DAILY BURN RATE", f"=IF(DAY(TODAY())>0, A6/DAY(TODAY()), 0)", INR_NO_DEC, "🔥 Daily Outflow Velocity", AMBER_500),
        ("O", "Q", "⏳ SAFE DAILY RUNWAY", f'=IF((DAY(DATE(YEAR(TODAY()), MONTH(TODAY())+1, 1)-1) - DAY(TODAY())) > 0, (B{tot_cat_row}-A6) / (DAY(DATE(YEAR(TODAY()), MONTH(TODAY())+1, 1)-1) - DAY(TODAY())), (B{tot_cat_row}-A6))', INR_NO_DEC, "🛡️ Safe Spend / Day Left", EMERALD_600),
    ]

    for start_col, end_col, label, formula, num_fmt, subtext, accent_color in kpi_cards:
        ws_dash.merge_cells(f"{start_col}5:{end_col}5")
        l_cell = ws_dash[f"{start_col}5"]
        l_cell.value = label
        l_cell.font = font_kpi_label
        l_cell.alignment = Alignment(horizontal="center", vertical="center")
        l_cell.fill = fill_card

        ws_dash.merge_cells(f"{start_col}6:{end_col}6")
        v_cell = ws_dash[f"{start_col}6"]
        v_cell.value = formula
        v_cell.font = font_kpi_val
        v_cell.alignment = Alignment(horizontal="center", vertical="center")
        v_cell.number_format = num_fmt
        v_cell.fill = fill_card

        ws_dash.merge_cells(f"{start_col}7:{end_col}7")
        s_cell = ws_dash[f"{start_col}7"]
        s_cell.value = subtext
        s_cell.font = font_kpi_sub
        s_cell.alignment = Alignment(horizontal="center", vertical="center")
        s_cell.fill = fill_card

        col_start_idx = openpyxl.utils.column_index_from_string(start_col)
        col_end_idx = openpyxl.utils.column_index_from_string(end_col)
        for r in range(5, 8):
            for c_idx in range(col_start_idx, col_end_idx + 1):
                cell_ref = f"{get_column_letter(c_idx)}{r}"
                if r == 5:
                    ws_dash[cell_ref].border = kpi_card_border(accent_color)
                else:
                    ws_dash[cell_ref].border = card_border

    ws_dash.row_dimensions[4].height = 6
    ws_dash.row_dimensions[5].height = 18
    ws_dash.row_dimensions[6].height = 28
    ws_dash.row_dimensions[7].height = 16
    ws_dash.row_dimensions[8].height = 12  # Symmetrical 1-row gap between KPI cards and Section headers

    # SECTION 1 (A:E): Category Spending Breakdown for CURRENT MONTH
    # Pulls directly from Settings_and_Categories & Raw_Expenses!
    ws_dash.merge_cells("A9:E9")
    ws_dash["A9"] = '="📊 Category Budget vs Actual (" & TEXT(TODAY(), "mmmm yyyy") & ")"'
    ws_dash["A9"].font = font_section
    ws_dash.row_dimensions[9].height = 24

    cat_headers = [("A", "User Budget Category"), ("B", "Budget (₹)"), ("C", "Spent (₹)"), ("D", "% Used"), ("E", "Health Status")]
    for col, title in cat_headers:
        c = ws_dash[f"{col}10"]
        c.value = title
        c.font = font_th
        c.fill = fill_subnav
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = th_border
    ws_dash.row_dimensions[10].height = 22

    for idx, (cat, _) in enumerate(user_budget_categories, start=11):
        src_row = idx - 9
        row_fill = fill_row_a if idx % 2 == 1 else fill_row_b
        ws_dash[f"A{idx}"] = f"=Settings_and_Categories!A{src_row}"
        ws_dash[f"B{idx}"] = f"=Settings_and_Categories!B{src_row}"
        ws_dash[f"C{idx}"] = f'=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$D:$D, A{idx}, Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"),Raw_Expenses!$J:$J,"<>Settlement",Raw_Expenses!$D:$D,"<>*Bill Settlement*")'
        ws_dash[f"D{idx}"] = f"=IF(B{idx}>0, C{idx}/B{idx}, 0)"
        ws_dash[f"E{idx}"] = f'=IF(C{idx}=0, "⚪ Unused", IF(D{idx}<=0.75, "🟢 Safe", IF(D{idx}<=1, "🟡 Warning", "🔴 Over Budget")))'

        for col in ["A", "B", "C", "D", "E"]:
            c = ws_dash[f"{col}{idx}"]
            c.font = font_td
            c.border = card_border
            c.fill = row_fill

        ws_dash[f"A{idx}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_dash[f"B{idx}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"B{idx}"].number_format = INR_NO_DEC
        ws_dash[f"C{idx}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"C{idx}"].number_format = INR_NO_DEC
        ws_dash[f"D{idx}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"D{idx}"].number_format = PCT_FORMAT
        ws_dash[f"E{idx}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.row_dimensions[idx].height = 20

    ws_dash[f"A{tot_cat_row}"] = "MONTH TOTAL"
    ws_dash[f"A{tot_cat_row}"].font = font_td_bold
    ws_dash[f"A{tot_cat_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash[f"A{tot_cat_row}"].fill = fill_total_emerald
    ws_dash[f"A{tot_cat_row}"].border = total_border

    ws_dash[f"B{tot_cat_row}"] = f"=SUM(B11:B{tot_cat_row-1})"
    ws_dash[f"B{tot_cat_row}"].font = font_td_bold
    ws_dash[f"B{tot_cat_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_dash[f"B{tot_cat_row}"].number_format = INR_NO_DEC
    ws_dash[f"B{tot_cat_row}"].fill = fill_total_emerald
    ws_dash[f"B{tot_cat_row}"].border = total_border

    ws_dash[f"C{tot_cat_row}"] = "=A6"
    ws_dash[f"C{tot_cat_row}"].font = font_td_bold
    ws_dash[f"C{tot_cat_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_dash[f"C{tot_cat_row}"].number_format = INR_NO_DEC
    ws_dash[f"C{tot_cat_row}"].fill = fill_total_emerald
    ws_dash[f"C{tot_cat_row}"].border = total_border

    ws_dash[f"D{tot_cat_row}"] = f"=IF(B{tot_cat_row}>0, A6/B{tot_cat_row}, 0)"
    ws_dash[f"D{tot_cat_row}"].font = font_td_bold
    ws_dash[f"D{tot_cat_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_dash[f"D{tot_cat_row}"].number_format = PCT_FORMAT
    ws_dash[f"D{tot_cat_row}"].fill = fill_total_emerald
    ws_dash[f"D{tot_cat_row}"].border = total_border

    ws_dash[f"E{tot_cat_row}"] = f'=IF(C{tot_cat_row}=0, "⚪ Unused", IF(D{tot_cat_row}<=1, "🟢 On Track", "🔴 Over Limit"))'
    ws_dash[f"E{tot_cat_row}"].font = font_td_bold
    ws_dash[f"E{tot_cat_row}"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash[f"E{tot_cat_row}"].fill = fill_total_emerald
    ws_dash[f"E{tot_cat_row}"].border = total_border
    ws_dash.row_dimensions[tot_cat_row].height = 22

    # SECTION 2 (G:K): 12-Month Performance Trend for 2026
    # Connects Jan–Oct to Monthly_Matrix Section 2 historical data, and Nov–Dec to live Raw_Expenses!
    ws_dash.merge_cells("G9:K9")
    ws_dash["G9"] = f"Budget vs. spending · {active_year}"
    ws_dash["G9"].font = font_section

    trend_headers = [("G", "Month"), ("H", "Monthly Budget (₹)"), ("I", "Actual Spend (₹)"), ("J", "Remaining Runway (₹)"), ("K", "% Spent")]
    for col, title in trend_headers:
        c = ws_dash[f"{col}10"]
        c.value = title
        c.font = font_th
        c.fill = fill_emerald
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = th_border

    months_short = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    for m_idx in range(1, 13):
        row_pos = m_idx + 10
        row_fill = fill_row_a if m_idx % 2 == 1 else fill_row_b

        ws_dash[f"G{row_pos}"] = months_short[m_idx - 1]

        code = f"{active_year}-{m_idx:02d}"
        ws_dash[f"H{row_pos}"] = f"={budget_total}"
        ws_dash[f"I{row_pos}"] = f'=SUMIFS(Raw_Expenses!$C:$C,Raw_Expenses!$H:$H,"{code}",Raw_Expenses!$J:$J,"<>Settlement",Raw_Expenses!$D:$D,"<>*Bill Settlement*")'

        if code in historical_rows:
            archive_row = historical_rows[code]
            ws_dash[f"H{row_pos}"] = f"=Historical_Archive!B{archive_row}"
            ws_dash[f"I{row_pos}"] = f"=Historical_Archive!C{archive_row}"

        ws_dash[f"J{row_pos}"] = f"=H{row_pos}-I{row_pos}"
        ws_dash[f"K{row_pos}"] = f"=IF(H{row_pos}>0, I{row_pos}/H{row_pos}, 0)"

        for col in ["G", "H", "I", "J", "K"]:
            c = ws_dash[f"{col}{row_pos}"]
            c.font = font_td
            c.border = card_border
            c.fill = row_fill

        ws_dash[f"G{row_pos}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash[f"G{row_pos}"].font = font_td_bold
        ws_dash[f"H{row_pos}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"H{row_pos}"].number_format = INR_NO_DEC
        ws_dash[f"I{row_pos}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"I{row_pos}"].number_format = INR_NO_DEC
        ws_dash[f"J{row_pos}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"J{row_pos}"].number_format = INR_NO_DEC
        ws_dash[f"J{row_pos}"].font = font_td_bold
        ws_dash[f"K{row_pos}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"K{row_pos}"].number_format = PCT_FORMAT
        ws_dash.row_dimensions[row_pos].height = 20

    tot_trend_row = 23
    ws_dash[f"G{tot_trend_row}"] = "YEAR TOTAL"
    ws_dash[f"G{tot_trend_row}"].font = font_td_bold
    ws_dash[f"G{tot_trend_row}"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash[f"G{tot_trend_row}"].fill = fill_total_emerald
    ws_dash[f"G{tot_trend_row}"].border = total_border

    ws_dash[f"H{tot_trend_row}"] = f"=SUM(H11:H22)"
    ws_dash[f"H{tot_trend_row}"].font = font_td_bold
    ws_dash[f"H{tot_trend_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_dash[f"H{tot_trend_row}"].number_format = INR_NO_DEC
    ws_dash[f"H{tot_trend_row}"].fill = fill_total_emerald
    ws_dash[f"H{tot_trend_row}"].border = total_border

    ws_dash[f"I{tot_trend_row}"] = f"=SUM(I11:I22)"
    ws_dash[f"I{tot_trend_row}"].font = font_td_bold
    ws_dash[f"I{tot_trend_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_dash[f"I{tot_trend_row}"].number_format = INR_NO_DEC
    ws_dash[f"I{tot_trend_row}"].fill = fill_total_emerald
    ws_dash[f"I{tot_trend_row}"].border = total_border

    ws_dash[f"J{tot_trend_row}"] = f"=H{tot_trend_row}-I{tot_trend_row}"
    ws_dash[f"J{tot_trend_row}"].font = font_td_bold
    ws_dash[f"J{tot_trend_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_dash[f"J{tot_trend_row}"].number_format = INR_NO_DEC
    ws_dash[f"J{tot_trend_row}"].fill = fill_total_emerald
    ws_dash[f"J{tot_trend_row}"].border = total_border

    ws_dash[f"K{tot_trend_row}"] = f"=IF(H{tot_trend_row}>0, I{tot_trend_row}/H{tot_trend_row}, 0)"
    ws_dash[f"K{tot_trend_row}"].font = font_td_bold
    ws_dash[f"K{tot_trend_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_dash[f"K{tot_trend_row}"].number_format = PCT_FORMAT
    ws_dash[f"K{tot_trend_row}"].fill = fill_total_emerald
    ws_dash[f"K{tot_trend_row}"].border = total_border
    ws_dash.row_dimensions[tot_trend_row].height = 22

    # SECTION 3 (M:Q): USER PAYMENT SOURCES & BANK DISTRIBUTION (7 Sources)
    ws_dash.merge_cells("M9:Q9")
    ws_dash["M9"] = '="🏦 Payment Sources & Banks (" & TEXT(TODAY(),"mmmm") & ")"'
    ws_dash["M9"].font = font_section

    acc_headers = [("M", "Payment Mode / Bank"), ("N", "Total Outflow (₹)"), ("O", "% Share"), ("P", "Tx Count"), ("Q", "Avg / Tx (₹)")]
    for col, title in acc_headers:
        c = ws_dash[f"{col}10"]
        c.value = title
        c.font = font_th
        c.fill = fill_subnav
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = th_border

    for a_offset, acc in enumerate(report_accounts):
        a_idx = 11 + a_offset
        acc_fill = fill_row_a if a_offset % 2 == 0 else fill_row_b
        ws_dash[f"M{a_idx}"] = acc
        ws_dash[f"N{a_idx}"] = f'=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, M{a_idx}, Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))'
        ws_dash[f"O{a_idx}"] = f'=IF($A$6>0,N{a_idx}/$A$6,0)'
        ws_dash[f"P{a_idx}"] = f'=COUNTIFS(Raw_Expenses!$E:$E, M{a_idx}, Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))'
        ws_dash[f"Q{a_idx}"] = f'=IF(P{a_idx}>0, N{a_idx}/P{a_idx}, 0)'

        for col in ["M", "N", "O", "P", "Q"]:
            c = ws_dash[f"{col}{a_idx}"]
            c.font = font_td
            c.border = card_border
            c.fill = acc_fill

        ws_dash[f"M{a_idx}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_dash[f"N{a_idx}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"N{a_idx}"].number_format = INR_NO_DEC
        ws_dash[f"O{a_idx}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"O{a_idx}"].number_format = PCT_FORMAT
        ws_dash[f"P{a_idx}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash[f"Q{a_idx}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"Q{a_idx}"].number_format = INR_NO_DEC
        ws_dash.row_dimensions[a_idx].height = 20

    # =========================================================================
    # CREDIT LIABILITY & BANK SETTLEMENT RECONCILIATION COMMAND CENTER
    # Clear dual visibility:
    # 1. Amount paid by Bank Accounts/Cash (X)
    # 2. Amount paid by Credit Cards (Y) to pay later by Bank
    # 3. Credit Card Bills Settled via Bank (Z)
    # 4. Outstanding balance across all recorded cycles
    # Dynamic positioning guarantees at least 1 blank row gap after Payment Sources
    # =========================================================================
    sec3a_end_row = 10 + len(report_accounts)
    recon_spacer_row = max(sec3a_end_row + 1, 18)
    ws_dash.row_dimensions[recon_spacer_row].height = 12

    recon_hdr_row = recon_spacer_row + 1
    ws_dash.merge_cells(f"M{recon_hdr_row}:Q{recon_hdr_row}")
    ws_dash[f"M{recon_hdr_row}"] = "💳 Credit Liability & Bank Settlement Tracker"
    ws_dash[f"M{recon_hdr_row}"].font = font_section
    ws_dash[f"M{recon_hdr_row}"].fill = fill_highlight
    for c_i in range(13, 18):
        ws_dash[f"{get_column_letter(c_i)}{recon_hdr_row}"].border = card_border
    ws_dash.row_dimensions[recon_hdr_row].height = 24

    r_cc_spend = recon_hdr_row + 2
    r_tot_spend = recon_hdr_row + 3
    recon_metrics = [
        ("M", "O", "🏦 Direct Bank & Cash Outflows", '=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, "🏦*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm")) + SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, "💵*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm")) + SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, "📱*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm")) - SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$D:$D, "*Bill Settlement*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))', INR_NO_DEC, "P", "Q"),
        ("M", "O", "💳 Credit Card Incurred Spends", '=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, "💳*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))', INR_NO_DEC, "P", "Q"),
        ("M", "O", "⚡ Total True Monthly Spends", f"=C{tot_cat_row}", INR_NO_DEC, "P", "Q"),
        ("M", "O", "🔄 Credit Card Bills Settled via Bank", '=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$D:$D, "*Bill Settlement*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))+SUMIFS(Card_Bill_Payments!$D:$D,Card_Bill_Payments!$C:$C,TEXT(TODAY(),"yyyy-mm")&"-*",Card_Bill_Payments!$G:$G,"<>")', INR_NO_DEC, "P", "Q"),
        ("M", "O", "🛡️ Outstanding card balance", '=INDEX(Credit_Cards!C:C,MATCH("TOTAL PORTFOLIO",Credit_Cards!A:A,0))', INR_NO_DEC, "P", "Q"),
        ("M", "O", "📊 Credit Spend Share %", f"=IF(P{r_tot_spend}>0, P{r_cc_spend}/P{r_tot_spend}, 0)", PCT_FORMAT, "P", "Q")
    ]
    for m_offset, (c1, c2, m_name, m_form, m_fmt, c3, c4) in enumerate(recon_metrics, start=1):
        m_i = recon_hdr_row + m_offset
        ws_dash.merge_cells(f"{c1}{m_i}:{c2}{m_i}")
        mc = ws_dash[f"{c1}{m_i}"]
        mc.value = m_name
        mc.font = font_td_bold
        mc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        mc.border = card_border
        mc.fill = fill_highlight

        ws_dash.merge_cells(f"{c3}{m_i}:{c4}{m_i}")
        tc = ws_dash[f"{c3}{m_i}"]
        tc.value = m_form
        tc.font = font_td_bold
        tc.number_format = m_fmt
        tc.alignment = Alignment(horizontal="right", vertical="center")
        tc.border = card_border
        tc.fill = fill_row_a
        ws_dash.row_dimensions[m_i].height = 20

    recon_end_row = recon_hdr_row + len(recon_metrics)

    # =========================================================================
    # DYNAMIC LIVE RECENT ACTIVITY FEED (AUTOMATIC REVERSE-CHRONOLOGICAL LOOKUP)
    # Positions cleanly below all sections with a guaranteed 1-row gap buffer
    # =========================================================================
    recent = wb.create_sheet("Recent_Activity")
    recent.merge_cells("A1:E1")
    recent["A1"] = "RECENT TRANSACTIONS"
    recent["A1"].font = font_brand
    recent["A1"].fill = fill_navy
    recent["A1"].alignment = Alignment(horizontal="center", vertical="center")
    recent.row_dimensions[1].height = 34
    for column, (header, source, width) in enumerate(
        [("Date", "B", 18), ("Category", "D", 34), ("Account", "E", 34),
         ("Description", "F", 52), ("Amount", "C", 20)], start=1
    ):
        recent.column_dimensions[get_column_letter(column)].width = width
        cell = recent.cell(3, column, header)
        cell.fill, cell.font = fill_subnav, font_th
        for offset in range(12):
            count = "COUNTA(Raw_Expenses!$B:$B)"
            ref = f"Raw_Expenses!{source}:{source}"
            formula = f'=IF({count}>{offset+1},INDEX({ref},{count}-{offset}),"")'
            cell = recent.cell(4 + offset, column, formula)
            cell.fill, cell.font = (fill_row_a if offset % 2 == 0 else fill_row_b), font_td
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if source == "C":
                cell.number_format = INR_FORMAT
            elif source == "B":
                cell.number_format = "yyyy-mm-dd"
            recent.row_dimensions[4 + offset].height = 26
    recent.freeze_panes = "B4"

    # =========================================================================
    # TAB: Visual_Charts (Dedicated Tab for All Visual Charts)
    # Symmetrical 2x2 grid, perfectly sized (15.5cm x 8.5cm)
    # Clean dedicated spacer rows: Zero overlap with headers or adjacent charts!
    # =========================================================================
    ws_charts = wb.create_sheet(title="Visual_Charts")
    ws_charts.views.sheetView[0].showGridLines = True

    # Symmetrical Widescreen Column Grid (Two Equal 10-Col Columns: B-K and M-V)
    chart_col_widths = {
        "A": 3,
        "B": 9.5, "C": 9.5, "D": 9.5, "E": 9.5, "F": 9.5,
        "G": 9.5, "H": 9.5, "I": 9.5, "J": 9.5, "K": 9.5,
        "L": 4,   # Center gutter separating Left & Right columns
        "M": 9.5, "N": 9.5, "O": 9.5, "P": 9.5, "Q": 9.5,
        "R": 9.5, "S": 9.5, "T": 9.5, "U": 9.5, "V": 9.5,
        "W": 3    # Right margin
    }
    for col, width in chart_col_widths.items():
        ws_charts.column_dimensions[col].width = width

    # Row 1: Executive Brand Banner
    ws_charts.merge_cells("A1:W1")
    ws_charts["A1"] = "📊 EXPENSO — VISUAL FINANCIAL INTELLIGENCE & PORTFOLIO CHARTS"
    ws_charts["A1"].font = font_brand
    ws_charts["A1"].fill = fill_navy
    ws_charts["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_charts.row_dimensions[1].height = 36

    # Row 2: Subtitle Context Banner (Direct YEAR(TODAY()): No dependency on E3!)
    ws_charts.merge_cells("A2:W2")
    ws_charts["A2"] = 'Spending, budget and account activity'
    ws_charts["A2"].font = font_tagline
    ws_charts["A2"].fill = fill_subnav
    ws_charts["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_charts.row_dimensions[2].height = 20

    # Row 3: Spacer
    ws_charts.row_dimensions[3].height = 10

    # Row 4: Top Row Primary Headers
    ws_charts.merge_cells("B4:K4")
    ws_charts["B4"] = "🥧 01. CURRENT MONTH CATEGORY ALLOCATION"
    ws_charts["B4"].font = font_th
    ws_charts["B4"].fill = fill_emerald
    ws_charts["B4"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(2, 12):
        ws_charts[f"{get_column_letter(c_i)}4"].border = th_border
        ws_charts[f"{get_column_letter(c_i)}4"].fill = fill_emerald

    ws_charts.merge_cells("M4:V4")
    ws_charts["M4"] = f"Budget vs. actual · {active_year}"
    ws_charts["M4"].font = font_th
    ws_charts["M4"].fill = fill_emerald
    ws_charts["M4"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(13, 23):
        ws_charts[f"{get_column_letter(c_i)}4"].border = th_border
        ws_charts[f"{get_column_letter(c_i)}4"].fill = fill_emerald
    ws_charts.row_dimensions[4].height = 26

    # Row 5: Top Row Subtitles
    ws_charts.merge_cells("B5:K5")
    ws_charts["B5"] = '=TEXT(TODAY(),"mmmm yyyy")'
    ws_charts["B5"].font = font_kpi_sub
    ws_charts["B5"].fill = fill_card
    ws_charts["B5"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(2, 12):
        ws_charts[f"{get_column_letter(c_i)}5"].border = card_border

    ws_charts.merge_cells("M5:V5")
    ws_charts["M5"] = '="Monthly spending outflow vs approved budget cap trajectory across 12 calendar months"'
    ws_charts["M5"].font = font_kpi_sub
    ws_charts["M5"].fill = fill_card
    ws_charts["M5"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(13, 23):
        ws_charts[f"{get_column_letter(c_i)}5"].border = card_border
    ws_charts.row_dimensions[5].height = 18

    # Symmetrical, perfectly calibrated chart dimensions matching merged headers (B4:K4, M4:V4)

    # Top Chart Plot Area (Rows 6 to 23: 18 rows of height 18)
    for r in range(6, 24):
        ws_charts.row_dimensions[r].height = 18

    # 1. Donut Chart: Current Month Spending Distribution (Anchored B6)
    chart_donut = DoughnutChart()
    chart_donut.title = None
    chart_donut.style = 10
    chart_donut.holeSize = 55
    chart_donut.visible_cells_only = False
    ws_charts["AA1"] = "Category"
    ws_charts["AB1"] = "Spending"
    for row, name in enumerate(report_categories, start=2):
        label = ws_charts.cell(row, 27, name)
        label.data_type = "s"
        ws_charts.cell(row, 28, f'=SUMIFS(Raw_Expenses!$C:$C,Raw_Expenses!$D:$D,AA{row},Raw_Expenses!$H:$H,TEXT(TODAY(),"yyyy-mm"),Raw_Expenses!$J:$J,"<>Settlement")')
    ws_charts.column_dimensions["AA"].hidden = True
    ws_charts.column_dimensions["AB"].hidden = True
    data_donut = Reference(ws_charts, min_col=28, min_row=1, max_row=1 + len(report_categories))
    cats_donut = Reference(ws_charts, min_col=27, min_row=2, max_row=1 + len(report_categories))
    chart_donut.add_data(data_donut, titles_from_data=True)
    chart_donut.set_categories(cats_donut)
    chart_donut.anchor = TwoCellAnchor(_from=AnchorMarker(col=1, row=5), to=AnchorMarker(col=11, row=23))
    ws_charts.add_chart(chart_donut)

    # 2. Bar Chart: 12-Month Spending vs Budget Trajectory (Anchored M6)
    # References Dashboard rows 11 to 22 (Jan to Dec with historical + live data!)
    chart_bar = BarChart()
    chart_bar.type = "col"
    chart_bar.style = 11
    chart_bar.title = None
    chart_bar.y_axis.title = f"Amount ({cur_code})"
    chart_bar.x_axis.title = "Month"
    data_bar = Reference(ws_dash, min_col=8, min_row=10, max_col=9, max_row=22)
    cats_bar = Reference(ws_dash, min_col=7, min_row=11, max_row=22)
    chart_bar.add_data(data_bar, titles_from_data=True)
    for series, label, color in zip(chart_bar.series, ("Budget", "Actual"), ("A58BDE", "0D766E")):
        series.title = SeriesLabel(v=label)
        series.graphicalProperties.solidFill = color
        series.graphicalProperties.line.solidFill = color
    chart_bar.set_categories(cats_bar)
    chart_bar.anchor = TwoCellAnchor(_from=AnchorMarker(col=12, row=5), to=AnchorMarker(col=22, row=23))
    ws_charts.add_chart(chart_bar)

    # Row 24: Center Horizontal Spacer Row (Guarantees zero overlap with Bottom Headers!)
    ws_charts.row_dimensions[24].height = 20

    # Row 25: Bottom Row Primary Headers
    ws_charts.merge_cells("B25:K25")
    ws_charts["B25"] = "Payment account activity"
    ws_charts["B25"].font = font_th
    ws_charts["B25"].fill = fill_subnav
    ws_charts["B25"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(2, 12):
        ws_charts[f"{get_column_letter(c_i)}25"].border = th_border
        ws_charts[f"{get_column_letter(c_i)}25"].fill = fill_subnav

    ws_charts.merge_cells("M25:V25")
    ws_charts["M25"] = f"Budget remaining · {active_year}"
    ws_charts["M25"].font = font_th
    ws_charts["M25"].fill = fill_subnav
    ws_charts["M25"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(13, 23):
        ws_charts[f"{get_column_letter(c_i)}25"].border = th_border
        ws_charts[f"{get_column_letter(c_i)}25"].fill = fill_subnav
    ws_charts.row_dimensions[25].height = 26

    # Row 26: Bottom Row Subtitles
    ws_charts.merge_cells("B26:K26")
    ws_charts["B26"] = '="Outflow volume across Banks, Credit Options & Cash"'
    ws_charts["B26"].font = font_kpi_sub
    ws_charts["B26"].fill = fill_card
    ws_charts["B26"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(2, 12):
        ws_charts[f"{get_column_letter(c_i)}26"].border = card_border

    ws_charts.merge_cells("M26:V26")
    ws_charts["M26"] = '="Tracking unspent surplus balance vs budget limit across calendar months"'
    ws_charts["M26"].font = font_kpi_sub
    ws_charts["M26"].fill = fill_card
    ws_charts["M26"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(13, 23):
        ws_charts[f"{get_column_letter(c_i)}26"].border = card_border
    ws_charts.row_dimensions[26].height = 18

    # Bottom Chart Plot Area (Rows 27 to 44: 18 rows of height 18)
    for r in range(27, 45):
        ws_charts.row_dimensions[r].height = 18

    # 3. Bar Chart: Payment Sources & Bank Outflow Distribution (Anchored B27)
    chart_acc = BarChart()
    chart_acc.type = "bar"
    chart_acc.style = 13
    chart_acc.title = None
    chart_acc.legend = None
    chart_acc.x_axis.title = f"Account activity ({cur_code})"
    chart_acc.y_axis.title = "Payment Source / Bank"
    data_acc = Reference(ws_dash, min_col=14, min_row=10, max_row=10 + len(report_accounts))
    cats_acc = Reference(ws_dash, min_col=13, min_row=11, max_row=10 + len(report_accounts))
    chart_acc.add_data(data_acc, titles_from_data=True)
    chart_acc.series[0].graphicalProperties.solidFill = "8B70C1"
    chart_acc.set_categories(cats_acc)
    chart_acc.anchor = TwoCellAnchor(_from=AnchorMarker(col=1, row=26), to=AnchorMarker(col=11, row=44))
    ws_charts.add_chart(chart_acc)

    # 4. Line Chart: 12-Month Remaining Budget Runway Trajectory (Anchored M27)
    chart_line = LineChart()
    chart_line.title = None
    chart_line.legend = None
    chart_line.smooth = False
    chart_line.x_axis.tickLblPos = "low"
    chart_line.style = 12
    chart_line.y_axis.title = f"Budget remaining ({cur_code})"
    chart_line.x_axis.title = "Month"
    data_line = Reference(ws_dash, min_col=10, min_row=10, max_row=22)
    cats_line = Reference(ws_dash, min_col=7, min_row=11, max_row=22)
    chart_line.add_data(data_line, titles_from_data=True)
    chart_line.series[0].graphicalProperties.line.solidFill = "0D766E"
    chart_line.set_categories(cats_line)
    chart_line.anchor = TwoCellAnchor(_from=AnchorMarker(col=12, row=26), to=AnchorMarker(col=22, row=44))
    ws_charts.add_chart(chart_line)

    # Row 45: Spacer
    ws_charts.row_dimensions[45].height = 20

    # Row 46: System Status / Footer Bar
    ws_charts.merge_cells("B46:V46")
    ws_charts["B46"] = '="⚡ Real-Time Connected: All 4 analytical engines update dynamically when expenses are logged via the Expenso Web App into Raw_Expenses  •  Data source: Dashboard"'
    ws_charts["B46"].font = font_control_label
    ws_charts["B46"].fill = fill_highlight
    ws_charts["B46"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(2, 23):
        ws_charts[f"{get_column_letter(c_i)}46"].border = card_border
    ws_charts.row_dimensions[46].height = 26

    # =========================================================================
    # TAB: Credit_Cards (Executive Credit Card Intelligence & CIBIL Strategy)
    # Dynamically populates user's configured credit cards & payment strategies
    # =========================================================================
    ws_cards = wb.create_sheet(title="Credit_Cards")
    ws_cards.views.sheetView[0].showGridLines = True

    card_col_widths = {
        "A": 32, # Card Name
        "B": 18, # Approved Credit Limit / Live Spends
        "C": 26, # Current Spends / Mid-Cycle Target
        "D": 24, # Available Limit / Statement Pre-Pay Date
        "E": 20, # CUR % / Final Due Date
        "F": 34, # CIBIL Health Status / Best Single Pay Date
        "G": 46, # Safe Spend Cap (30%) / Strategy Rationale & Action
        "H": 22, # Optimal Target (15%) / 100% Bill Amount
        "I": 18, # Statement Day / Calendar Sync
        "J": 34  # Due Day / Strategy Status
    }
    for col, width in card_col_widths.items():
        ws_cards.column_dimensions[col].width = width

    # Row 1: Brand Banner
    ws_cards.merge_cells("A1:M1")
    ws_cards["A1"] = "💳 EXPENSO CREDIT CARD INTELLIGENCE & CIBIL SCORE OPTIMIZER"
    ws_cards["A1"].font = font_brand
    ws_cards["A1"].fill = fill_navy
    ws_cards["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_cards.row_dimensions[1].height = 36

    # Row 2: Subtitle Context Banner
    ws_cards.merge_cells("A2:M2")
    ws_cards.column_dimensions["L"].width = 22
    ws_cards.column_dimensions["M"].width = 38
    ws_cards["A2"] = 'Outstanding balance, utilization and billing dates'
    ws_cards["A2"].font = font_tagline
    ws_cards["A2"].fill = fill_subnav
    ws_cards["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_cards.row_dimensions[2].height = 20

    ws_cards.row_dimensions[3].height = 10

    # Zone 1 Section Header (Row 4)
    ws_cards.merge_cells("A4:M4")
    ws_cards["A4"] = "CREDIT CARD BALANCES"
    ws_cards["A4"].font = font_section
    ws_cards["A4"].fill = fill_highlight
    ws_cards["A4"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_i in range(1, 11):
        ws_cards[f"{get_column_letter(c_i)}4"].border = card_border
    ws_cards.row_dimensions[4].height = 24

    # Zone 1 Table Headers (Row 5)
    headers_z1 = [
        ("A", "Credit Card Name"),
        ("B", "Approved Limit (₹)"),
        ("C", "Current Spends (₹)"),
        ("D", "Available Limit (₹)"),
        ("E", "CUR %"),
        ("F", "CIBIL Status"),
        ("G", "Safe Spend Cap (30%)"),
        ("H", "Optimal Target (15%)"),
        ("I", "Statement Day"),
        ("J", "Due Day"),
        ("K", "Next Reminder"),
        ("L", "Payment Strategy"),
        ("M", "Bill Payment Record")
    ]
    for col, title in headers_z1:
        c = ws_cards[f"{col}5"]
        c.value = title
        c.font = font_th
        c.fill = fill_emerald
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = th_border
    ws_cards.row_dimensions[5].height = 28

    # Populate Cards in Zone 1 (Rows 6 & 7)
    z1_start_row = 6
    if not configured_cards:
        r = z1_start_row
        ws_cards[f"A{r}"] = "No credit cards configured."
        ws_cards[f"A{r}"].font = font_tagline
        ws_cards[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_cards.merge_cells(f"A{r}:F{r}")
        for c_i in range(1, 7):
            cell = ws_cards[f"{get_column_letter(c_i)}{r}"]
            cell.border = card_border
            cell.fill = fill_row_a
        ws_cards.row_dimensions[r].height = 24

        tot_row = r + 1
        ws_cards[f"A{tot_row}"] = "TOTAL PORTFOLIO"
        ws_cards[f"A{tot_row}"].font = font_td_bold
        ws_cards[f"A{tot_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_cards[f"B{tot_row}"] = 0
        ws_cards[f"B{tot_row}"].font = font_td_bold
        ws_cards[f"B{tot_row}"].number_format = INR_NO_DEC
        ws_cards[f"B{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_cards[f"C{tot_row}"] = 0
        ws_cards[f"C{tot_row}"].font = font_td_bold
        ws_cards[f"C{tot_row}"].number_format = INR_FORMAT
        ws_cards[f"C{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_cards[f"D{tot_row}"] = 0
        ws_cards[f"D{tot_row}"].font = font_td
        ws_cards[f"D{tot_row}"].number_format = INR_FORMAT
        ws_cards[f"D{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_cards[f"E{tot_row}"] = 0
        ws_cards[f"E{tot_row}"].font = font_td_bold
        ws_cards[f"E{tot_row}"].number_format = PCT_FORMAT
        ws_cards[f"E{tot_row}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_cards[f"F{tot_row}"] = "⚪ No Spends"
        ws_cards[f"F{tot_row}"].font = font_td_bold
        ws_cards[f"F{tot_row}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_cards[f"G{tot_row}"] = 0
        ws_cards[f"G{tot_row}"].font = font_td_bold
        ws_cards[f"G{tot_row}"].number_format = INR_NO_DEC
        ws_cards[f"G{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_cards[f"H{tot_row}"] = 0
        ws_cards[f"H{tot_row}"].font = font_td_bold
        ws_cards[f"H{tot_row}"].number_format = INR_NO_DEC
        ws_cards[f"H{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_cards[f"I{tot_row}"] = "-"
        ws_cards[f"I{tot_row}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_cards[f"J{tot_row}"] = "-"
        ws_cards[f"J{tot_row}"].alignment = Alignment(horizontal="center", vertical="center")
        for c_i in range(1, 14):
            c = ws_cards[f"{get_column_letter(c_i)}{tot_row}"]
            c.border = total_border
            c.fill = fill_total_emerald
        ws_cards.row_dimensions[tot_row].height = 24
        z1_end_row = r
    else:
        z1_end_row = z1_start_row + len(configured_cards) - 1
        for i, card in enumerate(configured_cards):
            r = z1_start_row + i
            card_fill = fill_row_a if i % 2 == 0 else fill_row_b

            ws_cards[f"A{r}"] = card["name"]
            ws_cards[f"A{r}"].font = font_td_bold
            ws_cards[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

            ws_cards[f"B{r}"] = card.get("credit_limit", 40000)
            ws_cards[f"B{r}"].font = font_td
            ws_cards[f"B{r}"].number_format = INR_NO_DEC
            ws_cards[f"B{r}"].alignment = Alignment(horizontal="right", vertical="center")

            ws_cards[f"C{r}"] = f'=SUMIFS(Raw_Expenses!$C:$C,Raw_Expenses!$E:$E,A{r},Raw_Expenses!$J:$J,"<>Settlement")-SUMIFS(Raw_Expenses!$C:$C,Raw_Expenses!$K:$K,A{r},Raw_Expenses!$J:$J,"Settlement")-SUMIF(Card_Bill_Payments!$B:$B,A{r},Card_Bill_Payments!$D:$D)'
            ws_cards[f"C{r}"].font = font_td_bold
            ws_cards[f"C{r}"].number_format = INR_FORMAT
            ws_cards[f"C{r}"].alignment = Alignment(horizontal="right", vertical="center")

            ws_cards[f"D{r}"] = f"=B{r}-C{r}"
            ws_cards[f"D{r}"].font = font_td
            ws_cards[f"D{r}"].number_format = INR_FORMAT
            ws_cards[f"D{r}"].alignment = Alignment(horizontal="right", vertical="center")

            ws_cards[f"E{r}"] = f"=IF(B{r}>0, C{r}/B{r}, 0)"
            ws_cards[f"E{r}"].font = font_td_bold
            ws_cards[f"E{r}"].number_format = PCT_FORMAT
            ws_cards[f"E{r}"].alignment = Alignment(horizontal="center", vertical="center")

            ws_cards[f"F{r}"] = f'=IF(C{r}=0, "⚪ No Spends", IF(E{r}<=0.15, "🟢 Optimal (<15%)", IF(E{r}<=0.30, "🟡 Caution (15-30%)", "🔴 High Risk (>30%)")))'
            ws_cards[f"F{r}"].font = font_td_bold
            ws_cards[f"F{r}"].alignment = Alignment(horizontal="center", vertical="center")

            ws_cards[f"G{r}"] = f"=B{r}*0.30"
            ws_cards[f"G{r}"].font = font_td
            ws_cards[f"G{r}"].number_format = INR_NO_DEC
            ws_cards[f"G{r}"].alignment = Alignment(horizontal="right", vertical="center")

            ws_cards[f"H{r}"] = f"=B{r}*0.15"
            ws_cards[f"H{r}"].font = font_td
            ws_cards[f"H{r}"].number_format = INR_NO_DEC
            ws_cards[f"H{r}"].alignment = Alignment(horizontal="right", vertical="center")

            stmt_day = card.get("statement_day", 15)
            due_day = card.get("due_day", 5)
            ws_cards[f"I{r}"] = stmt_day
            ws_cards[f"I{r}"].number_format = '0" of month"'
            ws_cards[f"I{r}"].font = font_td
            ws_cards[f"I{r}"].alignment = Alignment(horizontal="center", vertical="center")

            ws_cards[f"J{r}"] = due_day
            ws_cards[f"J{r}"].number_format = '0" of month"'
            ws_cards[f"J{r}"].font = font_td
            ws_cards[f"J{r}"].alignment = Alignment(horizontal="center", vertical="center")

            strategy = normalize_payment_strategy(card.get("preferred_strategy", card.get("payment_strategy")))
            ws_cards[f"L{r}"] = PAYMENT_STRATEGIES[strategy]
            ws_cards[f"L{r}"].font = font_td
            def paid_count(cycle):
                coverage = f'COUNTIFS(Card_Bill_Payments!$J:$J,"*|"&{cycle}&"|*",Card_Bill_Payments!$B:$B,A{r})'
                legacy = (f'COUNTIFS(Card_Bill_Payments!$A:$A,{cycle},Card_Bill_Payments!$B:$B,A{r},'
                          'Card_Bill_Payments!$G:$G,"Paid",Card_Bill_Payments!$J:$J,"")')
                return f"({coverage}+{legacy})"

            current_cycle = 'TEXT(TODAY(),"yyyy-mm")'
            partial = (f'COUNTIFS(Card_Bill_Payments!$A:$A,{current_cycle},Card_Bill_Payments!$B:$B,A{r},'
                       'Card_Bill_Payments!$G:$G,"Partial")')
            ws_cards[f"M{r}"] = (
                f'=TEXT(TODAY(),"mmm yyyy") & " · " & IF({paid_count(current_cycle)}>0,"Paid",'
                f'IF({partial}>0,"Partial payment logged","No payment logged"))'
            )
            ws_cards[f"M{r}"].alignment = Alignment(horizontal="center", vertical="center")
            ws_cards[f"M{r}"].font = font_td

            def reminder_date(column, offset):
                return f"DATE(YEAR(TODAY()),MONTH(TODAY())+{offset},MIN({column}{r},DAY(EOMONTH(TODAY(),{offset}))))-3"

            no_reminder = "DATE(9999,1,1)"
            eligible_dates = []
            for offset in range(3):
                due = reminder_date("J", offset)
                cycle = f'TEXT(EDATE(TODAY(),{offset}),"yyyy-mm")'
                paid = paid_count(cycle)
                eligible_dates.append(f"IF(AND(TODAY()<={due},{paid}=0),{due},{no_reminder})")
            for offset in range(2):
                statement = reminder_date("I", offset)
                eligible_dates.append(
                    f'IF(AND(L{r}<>"{PAYMENT_STRATEGIES["single_payment"]}",TODAY()<={statement}),{statement},{no_reminder})'
                )
            earliest = f'MIN({",".join(eligible_dates)})'
            ws_cards[f"K{r}"] = f'=IF({earliest}={no_reminder},"",{earliest})'
            ws_cards[f"L{r}"].alignment = Alignment(horizontal="center", vertical="center")
            ws_cards[f"K{r}"].font = font_td_bold
            ws_cards[f"K{r}"].number_format = "dd mmm yyyy"
            ws_cards[f"K{r}"].alignment = Alignment(horizontal="center", vertical="center")

            for c_i in range(1, 14):
                cell = ws_cards[f"{get_column_letter(c_i)}{r}"]
                cell.border = card_border
                cell.fill = card_fill
            ws_cards.row_dimensions[r].height = 22

        # Portfolio Total Row (Row 8)
        tot_row = z1_end_row + 1
        ws_cards[f"A{tot_row}"] = "TOTAL PORTFOLIO"
        ws_cards[f"A{tot_row}"].font = font_td_bold
        ws_cards[f"A{tot_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws_cards[f"B{tot_row}"] = f"=SUM(B{z1_start_row}:B{z1_end_row})"
        ws_cards[f"B{tot_row}"].font = font_td_bold
        ws_cards[f"B{tot_row}"].number_format = INR_NO_DEC
        ws_cards[f"B{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_cards[f"C{tot_row}"] = f"=SUM(C{z1_start_row}:C{z1_end_row})"
        ws_cards[f"C{tot_row}"].font = font_td_bold
        ws_cards[f"C{tot_row}"].number_format = INR_FORMAT
        ws_cards[f"C{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_cards[f"D{tot_row}"] = f"=SUM(D{z1_start_row}:D{z1_end_row})"
        ws_cards[f"D{tot_row}"].font = font_td_bold
        ws_cards[f"D{tot_row}"].number_format = INR_FORMAT
        ws_cards[f"D{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_cards[f"E{tot_row}"] = f"=IF(B{tot_row}>0, C{tot_row}/B{tot_row}, 0)"
        ws_cards[f"E{tot_row}"].font = font_td_bold
        ws_cards[f"E{tot_row}"].number_format = PCT_FORMAT
        ws_cards[f"E{tot_row}"].alignment = Alignment(horizontal="center", vertical="center")

        ws_cards[f"F{tot_row}"] = f'=IF(C{tot_row}=0, "⚪ No Spends", IF(E{tot_row}<=0.15, "🟢 Optimal (<15%)", IF(E{tot_row}<=0.30, "🟡 Caution (15-30%)", "🔴 High Risk (>30%)")))'
        ws_cards[f"F{tot_row}"].font = font_td_bold
        ws_cards[f"F{tot_row}"].alignment = Alignment(horizontal="center", vertical="center")

        ws_cards[f"G{tot_row}"] = f"=SUM(G{z1_start_row}:G{z1_end_row})"
        ws_cards[f"G{tot_row}"].font = font_td_bold
        ws_cards[f"G{tot_row}"].number_format = INR_NO_DEC
        ws_cards[f"G{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_cards[f"H{tot_row}"] = f"=SUM(H{z1_start_row}:H{z1_end_row})"
        ws_cards[f"H{tot_row}"].font = font_td_bold
        ws_cards[f"H{tot_row}"].number_format = INR_NO_DEC
        ws_cards[f"H{tot_row}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_cards[f"I{tot_row}"] = "-"
        ws_cards[f"I{tot_row}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_cards[f"J{tot_row}"] = "-"
        ws_cards[f"J{tot_row}"].alignment = Alignment(horizontal="center", vertical="center")

        for c_i in range(1, 14):
            c = ws_cards[f"{get_column_letter(c_i)}{tot_row}"]
            c.border = total_border
            c.fill = fill_total_emerald
        ws_cards.row_dimensions[tot_row].height = 24

    # Spacer row after Zone 1 Total (Guarantees at least 1 blank row gap)
    z1_spacer_row = tot_row + 1
    ws_cards.row_dimensions[z1_spacer_row].height = 14

    # Zone 2: The 2-Part Payment Strategy
    ws_bills = wb.create_sheet(BILL_PAYMENT_SHEET)
    for column, (heading, width) in enumerate(zip(
        BILL_PAYMENT_HEADERS, (17, 34, 17, 24, 34, 50, 14, 26, 42, 26)
    ), start=1):
        cell = ws_bills.cell(1, column, heading)
        cell.fill, cell.font, cell.border = fill_subnav, font_th, th_border
        ws_bills.column_dimensions[cell.column_letter].width = width
    for index, payment in enumerate(bill_payments or [], start=2):
        for column in range(1, len(BILL_PAYMENT_HEADERS) + 1):
            value = payment[column - 1] if column <= len(payment) else None
            cell = ws_bills.cell(index, column, None if value == "" else value)
            if value and isinstance(value, str):
                cell.data_type = "s"
            cell.fill, cell.font, cell.border = (fill_row_a if index % 2 == 0 else fill_row_b), font_td, card_border
            horizontal = "right" if column == 4 else "center" if column in (1, 3, 7, 8) else "left"
            cell.alignment = Alignment(horizontal=horizontal, vertical="center", wrap_text=True)
            cell.number_format = INR_FORMAT if column == 4 else "@" if column in (1, 3, 8, 9) else "General"
        ws_bills.row_dimensions[index].height = 30
    ws_bills.freeze_panes = "C2"
    ws_bills.auto_filter.ref = f"A1:G{ws_bills.max_row}"
    for column in "HIJ":
        ws_bills.column_dimensions[column].hidden = True

    ws_card_activity = wb.create_sheet("Credit Card Transactions")
    activity_headers = ("Purchase Date", "Credit Card", "Category", "Description", "Purchase Amount",
                        "Paid Amount", "Remaining", "Paid Via Bank")
    for column, (heading, width) in enumerate(zip(
        activity_headers, (19, 34, 31, 44, 23, 20, 20, 57)
    ), start=1):
        cell = ws_card_activity.cell(1, column, heading)
        cell.fill, cell.font, cell.border = fill_subnav, font_th, th_border
        ws_card_activity.column_dimensions[cell.column_letter].width = width
    for index, values in enumerate(card_transaction_view(transactions, bill_payments or [], configured_cards), start=2):
        for column, value in enumerate(values, start=1):
            cell = ws_card_activity.cell(index, column, value)
            if isinstance(value, str):
                cell.data_type = "s"
            cell.fill, cell.font, cell.border = (fill_row_a if index % 2 == 0 else fill_row_b), font_td, card_border
            horizontal = "right" if 5 <= column <= 7 else "center" if column == 1 else "left"
            cell.alignment = Alignment(horizontal=horizontal, vertical="center", wrap_text=True)
            if 5 <= column <= 7:
                cell.number_format = INR_FORMAT
        ws_card_activity.row_dimensions[index].height = 30
    ws_card_activity.freeze_panes = "C2"
    ws_card_activity.auto_filter.ref = f"A1:H{ws_card_activity.max_row}"

    ws_cards.freeze_panes = "B6"
    strategy_list = DataValidation(
        type="list", formula1='"' + ",".join(PAYMENT_STRATEGIES.values()) + '"',
        allow_blank=True, showErrorMessage=True,
    )
    ws_cards.add_data_validation(strategy_list)
    if configured_cards:
        strategy_list.add(f"L6:L{tot_row - 1}")
    ws_cards.auto_filter.ref = f"A5:M{max(5, tot_row - 1)}"

    ws_raw.freeze_panes = "C2"
    ws_raw.auto_filter.ref = f"A1:F{ws_raw.max_row}"
    for column in "GHIJK":
        ws_raw.column_dimensions[column].hidden = True
    ws_settings.freeze_panes = "A2"
    ws_matrix.freeze_panes = "B5"
    ws_hist.freeze_panes = "A7"

    table_headers = [
        (ws_settings, [1]), (ws_raw, [1]), (ws_matrix, [4]),
        (ws_hist, [6, annual_sub_row + 1]), (ws_dash, [10]),
        (recent, [3]), (ws_cards, [5]), (ws_bills, [1]), (ws_card_activity, [1]),
    ]
    for table, rows in table_headers:
        for row in rows:
            table.row_dimensions[row].height = max(table.row_dimensions[row].height or 0, 29)
            for cell in table[row]:
                if cell.value is None:
                    continue
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                if table == ws_dash:
                    continue  # Keep the dashboard panels matched, wrapping longer labels.
                # Include filter icons when sizing the card and ledger headings.
                padding = 5 if table in (ws_raw, ws_cards) else 3
                width = len(str(cell.value)) + padding
                dimension = table.column_dimensions[cell.column_letter]
                dimension.width = max(dimension.width or 0, width)

    for table, columns, first_row, last_row in [
        (ws_settings, "ADEGH", 2, ws_settings.max_row),
        (ws_raw, "ADEFGK", 2, ws_raw.max_row),
        (ws_cards, "AL", 6, tot_row - 1),
        (ws_hist, "AG", hist_start_row, hist_tot_row - 1),
    ]:
        for column in columns:
            dimension = table.column_dimensions[column]
            for row in range(first_row, last_row + 1):
                cell = table[f"{column}{row}"]
                if cell.data_type == "f" or not isinstance(cell.value, str):
                    continue
                length = sum(
                    0 if unicodedata.category(char) in {"Mn", "Cf"} else
                    2 if unicodedata.east_asian_width(char) in {"F", "W"} else 1
                    for char in cell.value
                )
                dimension.width = max(dimension.width, min(66, length + 5))
                if length + 5 > dimension.width:
                    alignment = copy(cell.alignment)
                    alignment.wrap_text = True
                    cell.alignment = alignment
                    table.row_dimensions[row].height = max(
                        table.row_dimensions[row].height or 0, 16 * (1 + length // 55)
                    )
    for cell in (ws_dash["A9"], ws_dash["G9"], ws_dash["M9"], ws_cards["A4"], ws_hist["A4"]):
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for sheet in wb:
        sheet.sheet_view.showGridLines = False

    desired_order = ['Dashboard', 'Visual_Charts', 'Credit_Cards', 'Credit Card Transactions', BILL_PAYMENT_SHEET, 'Recent_Activity', 'Raw_Expenses', 'Monthly_Matrix', 'Historical_Archive', 'Settings_and_Categories']
    wb._sheets = [wb[s] for s in desired_order if s in wb.sheetnames]


    return wb

def save_workbook(wb, target_file):
    target_file = os.path.abspath(target_file)
    folder = os.path.dirname(target_file)
    with tempfile.TemporaryDirectory(dir=folder) as staging:
        staged = os.path.join(staging, "tracker.xlsx")
        wb.save(staged)
        verification = openpyxl.load_workbook(staged, read_only=True)
        try:
            actual = list(verification["Raw_Expenses"].values)
            expected = list(wb["Raw_Expenses"].values)
            if actual != expected:
                raise ValueError("Staged workbook rows differ from the generated ledger")
            if list(verification[BILL_PAYMENT_SHEET].values) != list(wb[BILL_PAYMENT_SHEET].values):
                raise ValueError("Staged workbook rows differ from the generated card bill register")
        finally:
            verification.close()
        if os.path.exists(target_file):
            backup_dir = os.path.join(folder, "data", "archive_backups")
            os.makedirs(backup_dir, exist_ok=True)
            backup = f"{os.path.splitext(os.path.basename(target_file))[0]}_{uuid.uuid4().hex}.xlsx"
            shutil.copy2(target_file, os.path.join(backup_dir, backup))
        os.replace(staged, target_file)
    return target_file


def generate_blank_tracker(target_file="Expenso_New_Tracker.xlsx", config=None):
    if os.path.exists(target_file) and (extract_transactions_from_workbook(target_file) or load_bill_payments(target_file)):
        raise ValueError("Choose an empty output filename for fresh setup.")
    return save_workbook(build_tracker_workbook(config=config, transactions=[]), target_file)


def rebuild_configuration(source_file, overrides=None):
    if os.path.exists(source_file):
        config = load_workbook_configuration(source_file)
    else:
        config = load_config() if overrides is None else get_default_config()
    if overrides is None:
        return config

    for key, value in overrides.items():
        if isinstance(config.get(key), dict) and isinstance(value, dict):
            config[key].update(value)
        else:
            config[key] = value
    if "payment_methods" in overrides and "payment_sources" not in overrides:
        config["payment_sources"] = [
            name for names in config["payment_methods"].values() for name in names
        ]

    # Recompute generated display settings when their source configuration is changed.
    preferences = config.get("workbook_preferences", {})
    source_preferences = overrides.get("workbook_preferences", {})
    profile_keys = {
        "currency_code": ("Base Currency",),
        "currency_symbol": ("Base Currency", "Currency Symbol"),
        "currency_format": ("Currency Format",),
        "number_system": ("Locale",),
    }
    for field, labels in profile_keys.items():
        if field in overrides.get("user_profile", {}):
            for label in labels:
                if label not in source_preferences:
                    preferences.pop(label, None)
    if "active_year" in overrides.get("timeline", {}) and "Active Calendar Year" not in source_preferences:
        preferences.pop("Active Calendar Year", None)
    return config


def generate_populated_tracker(target_file="Expenso_Master_Tracker.xlsx", config=None, transactions=None,
                               source_file=None, bill_payments=None):
    source = source_file or target_file
    if config is None:
        config = rebuild_configuration(source)
    if transactions is None:
        transactions = load_transactions(source_file=source)
    if bill_payments is None:
        bill_payments = load_bill_payments(source, os.path.join("data", "expenso_master_transactions.jsonl"))
    print(f"Generating populated tracker with {len(transactions)} transactions and {len(bill_payments)} paid bills")
    return save_workbook(build_tracker_workbook(config, transactions, bill_payments), target_file)


def create_expenso_glide_ready_tracker():
    """Legacy compatibility alias: builds the populated master tracker."""
    return generate_populated_tracker()

def main():
    parser = argparse.ArgumentParser(description="Expenso — The Expense Tracker Engine")
    parser.add_argument("--blank", "-b", action="store_true", help="Generate blank tracker template (0 transactions)")
    parser.add_argument("--populated", "-p", action="store_true", help="Generate populated master tracker with existing transactions")
    parser.add_argument("--all", "-a", action="store_true", help="Generate both blank template and populated master tracker")
    parser.add_argument("--config", "-c", type=str, help="Explicit JSON settings to apply to the generated tracker")
    parser.add_argument("--target", "-t", type=str, help="Custom output target path")
    parser.add_argument("--from-workbook", help="Read settings, cards, history, and transactions from this tracker")
    args = parser.parse_args()
    overrides = None
    if args.config:
        try:
            with open(args.config, encoding="utf-8-sig") as source:
                overrides = json.load(source)
            if not isinstance(overrides, dict):
                raise ValueError("expected a JSON object")
        except (OSError, ValueError) as error:
            parser.error(f"Unable to read --config: {error}")

    if args.from_workbook:
        if not args.target or os.path.abspath(args.target) == os.path.abspath(args.from_workbook):
            parser.error("--from-workbook requires a separate --target")
        if args.blank or args.all:
            parser.error("--from-workbook generates a populated review copy")
        generate_populated_tracker(
            args.target, config=rebuild_configuration(args.from_workbook, overrides),
            transactions=extract_transactions_from_workbook(args.from_workbook),
            bill_payments=load_bill_payments(args.from_workbook),
        )
        return

    if args.all:
        master_target = args.target or "Expenso_Master_Tracker.xlsx"
        generate_blank_tracker(config=load_config() if overrides is None else load_config(overrides))
        generate_populated_tracker(master_target, config=rebuild_configuration(master_target, overrides))
    elif args.blank:
        target = args.target or "Expenso_New_Tracker.xlsx"
        generate_blank_tracker(target, config=load_config() if overrides is None else load_config(overrides))
    else:
        target = args.target or "Expenso_Master_Tracker.xlsx"
        generate_populated_tracker(target, config=rebuild_configuration(target, overrides))

if __name__ == "__main__":
    main()
