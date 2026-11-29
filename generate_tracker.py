import os
import shutil
import json
import argparse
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
    "timeline": {
        "active_year": 2026,
        "rolling_forward_months": [
            {"label": "Jan 2026", "code": "2026-01"},
            {"label": "Feb 2026", "code": "2026-02"},
            {"label": "Mar 2026", "code": "2026-03"},
            {"label": "Apr 2026", "code": "2026-04"},
            {"label": "May 2026", "code": "2026-05"},
            {"label": "Jun 2026", "code": "2026-06"},
            {"label": "Jul 2026", "code": "2026-07"},
            {"label": "Aug 2026", "code": "2026-08"},
            {"label": "Sep 2026", "code": "2026-09"},
            {"label": "Oct 2026", "code": "2026-10"},
            {"label": "Nov 2026", "code": "2026-11"},
            {"label": "Dec 2026", "code": "2026-12"}
        ]
    },
    "historical_data": []
}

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
                        row_vals = [prev_raw.cell(row=r, column=c).value for c in range(1, 10)]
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
                                extracted.append(row_vals[:8])
            prev_wb.close()
        except Exception as e:
            print(f"Notice: Could not read existing transactions from workbook ({e})")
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
                            item.get("Month_Year")
                        ])
            print(f"📦 Restored {len(extracted)} transactions from local JSONL vault")
        except Exception as e:
            print(f"Notice: Could not read JSONL vault ({e})")
    return extracted

def load_transactions(source_file="Expenso_Master_Tracker.xlsx", vault_file=None):
    """
    Loads transactions first from existing workbook, falling back to JSONL vault.
    """
    txns = extract_transactions_from_workbook(source_file)
    if not txns:
        txns = extract_transactions_from_vault(vault_file)
    return txns

def build_tracker_workbook(config=None, transactions=None):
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

    configured_cards = config.get("credit_cards", [])
    historical_2026_data = [
        (h["month_name"], h["month_code"], h["budget"], h["spend"], h["notes"]) if isinstance(h, dict) else h
        for h in config.get("historical_data", [])
    ]
    if not historical_2026_data:
        # Standard 10-month pre-Expenso historical calendar baseline (Jan–Oct 2026)
        historical_2026_data = [
            ("January 2026", "2026-01", 60000, 0, "Pre-Expenso historical ledger baseline"),
            ("February 2026", "2026-02", 60000, 0, "Pre-Expenso historical ledger baseline"),
            ("March 2026", "2026-03", 60000, 0, "Pre-Expenso historical ledger baseline"),
            ("April 2026", "2026-04", 60000, 0, "Pre-Expenso historical ledger baseline"),
            ("May 2026", "2026-05", 60000, 0, "Pre-Expenso historical ledger baseline"),
            ("June 2026", "2026-06", 60000, 0, "Pre-Expenso historical ledger baseline"),
            ("July 2026", "2026-07", 100000, 0, "Pre-Expenso historical ledger baseline"),
            ("August 2026", "2026-08", 100000, 0, "Pre-Expenso historical ledger baseline"),
            ("September 2026", "2026-09", 100000, 0, "Pre-Expenso historical ledger baseline"),
            ("October 2026", "2026-10", 100000, 0, "Pre-Expenso historical ledger baseline"),
        ]
    rolling_forward_months = [
        (m["label"], m["code"]) if isinstance(m, dict) else m
        for m in config.get("timeline", {}).get("rolling_forward_months", [])
    ]

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    # =========================================================================
    # MODERN FINTECH COLOR PALETTE & ENRICHED CONTENT ROW STYLING
    # =========================================================================
    NAVY_900 = "0A0F1D"       # Deep Midnight / Premium Dark
    NAVY_800 = "151E32"       # Slate Navy Header
    EMERALD_600 = "059669"    # FinTech Green (Income / Success)
    EMERALD_700 = "047857"    # Deep Emerald
    EMERALD_100 = "D1FAE5"    # Rich Emerald Accent Tint
    EMERALD_50 = "ECFDF5"     # Soft Emerald Tint
    
    # Enriched Content Row Colors (Subtle, professional, distinct)
    ROW_A_COLOR = "F8FAFC"    # Crisp soft slate
    ROW_B_COLOR = "EEF4F8"    # Soft ice-slate tint
    ROW_ACCENT_COLOR = "E6F4EA" # Soft mint tint
    TOTAL_COLOR = "D1FAE5"    # Bold emerald summary fill
    CARD_BG_COLOR = "F8FAFC"  # Card background
    WHITE = "FFFFFF"
    
    ROSE_500 = "F43F5E"       # Vibrant Rose (Expense Accent)
    AMBER_500 = "F59E0B"      # Amber Gold (Warning / Burn Rate)
    BLUE_500 = "3B82F6"       # Sky Indigo (Budget Accent)
    VIOLET_500 = "8B5CF6"     # Violet (Investments Accent)
    SLATE_200 = "E2E8F0"      # Crisp Grid Borders
    SLATE_400 = "94A3B8"      # Subtitles
    SLATE_600 = "475569"      # Labels

    FONT_FAMILY = "Poppins"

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

    def ordinal_day(d):
        if 11 <= (d % 100) <= 13:
            return f"{d}th of month"
        elif d % 10 == 1:
            return f"{d}st of month"
        elif d % 10 == 2:
            return f"{d}nd of month"
        elif d % 10 == 3:
            return f"{d}rd of month"
        else:
            return f"{d}th of month"


    # =========================================================================
    # TAB: Settings_and_Categories (Row 1 = Headers)
    # =========================================================================
    ws_settings = wb.create_sheet(title="Settings_and_Categories")
    ws_settings.views.sheetView[0].showGridLines = True

    settings_cols = [
        ("A", "Expense Category", 34),
        ("B", "Monthly Budget (₹)", 20),
        ("C", "", 4),
        ("D", "Payment Modes & Accounts", 32),
        ("E", "Payment Category", 20),
        ("F", "", 4),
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
        c.font = font_td
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c.border = card_border
        c.fill = fill_row_a if idx % 2 == 0 else fill_row_b

        # Column E: Payment Category
        p_cat = "Bank Account" if "🏦" in acc else "Credit" if "💳" in acc else "Wallet"
        e_cell = ws_settings[f"E{idx}"]
        e_cell.value = p_cat
        e_cell.font = font_td_bold
        e_cell.border = card_border
        e_cell.alignment = Alignment(horizontal="center", vertical="center")
        e_cell.fill = fill_row_a if idx % 2 == 0 else fill_row_b

    cur_code = profile.get("currency_code", "INR")
    cur_sym = profile.get("currency_symbol", "₹")
    config_items = [
        ("Base Currency", f"{cur_code} ({cur_sym})"),
        ("Active Calendar Year", "=YEAR(TODAY())"),
        ("Active Month Code", '=TEXT(TODAY(),"yyyy-mm")'),
        ("Active Month Name", '=TEXT(TODAY(),"mmmm yyyy")'),
        ("Tracking Mode", "Pure Expense Tracking")
    ]
    for idx, (k, v) in enumerate(config_items, start=2):
        ws_settings[f"G{idx}"] = k
        ws_settings[f"G{idx}"].font = font_td_bold
        ws_settings[f"G{idx}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_settings[f"G{idx}"].border = card_border
        ws_settings[f"G{idx}"].fill = fill_row_a if idx % 2 == 0 else fill_row_b

        ws_settings[f"H{idx}"] = v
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
        ("H", "Month_Year", 13)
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
    cat_dv.add("D2:D2000")

    pay_last_row = len(user_payment_sources) + 1
    pay_dv = DataValidation(type="list", formula1=f"=Settings_and_Categories!$D$2:$D${pay_last_row}", allow_blank=True)
    pay_dv.error = "Select a valid payment account from the dropdown"
    pay_dv.errorTitle = "Invalid Payment Mode"
    pay_dv.prompt = "Choose bank, card, or wallet"
    pay_dv.promptTitle = "Payment Mode"
    ws_raw.add_data_validation(pay_dv)
    pay_dv.add("E2:E2000")

    # Preserve and re-insert any existing transaction data with enriched alternating rows
    if transactions:
        for r_offset, row_vals in enumerate(transactions):
            curr_r = 2 + r_offset
            row_fill = fill_row_a if r_offset % 2 == 0 else fill_row_b
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws_raw.cell(row=curr_r, column=c_idx, value=val)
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
            c.value = f'=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$D:$D, $A{cat_idx}, Raw_Expenses!$H:$H, "{m_code}")'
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
        c.value = "=Settings_and_Categories!$B$12"
        c.number_format = INR_NO_DEC
        c.font = font_td_bold
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.fill = fill_row_b
        c.border = card_border
    ws_matrix[f"N{bud_row}"] = "=Settings_and_Categories!$B$12*12"
    ws_matrix[f"N{bud_row}"].number_format = INR_NO_DEC
    ws_matrix[f"N{bud_row}"].font = font_td_bold
    ws_matrix[f"N{bud_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_matrix[f"N{bud_row}"].fill = fill_row_b
    ws_matrix[f"N{bud_row}"].border = card_border

    ws_matrix[f"O{bud_row}"] = "=Settings_and_Categories!$B$12"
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
    ws_hist["A2"] = '="Pre-Expenso Historical Spends (Jan–Oct 2026) • Multi-Year Ledger Archive • Consolidated Trajectory"'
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
    ws_hist[f"A{sec1_hdr_row}"] = "📜 SECTION 1: 2026 HISTORICAL MONTHLY SPENDS & BUDGET CAPS (JAN 2026 – OCT 2026)"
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
    for h_i, (m_name, m_code, b_cap, s_val, note) in enumerate(historical_2026_data):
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

    hist_tot_row = hist_start_row + len(historical_2026_data)
    ws_hist[f"A{hist_tot_row}"] = "TOTAL JAN–OCT 2026 (HISTORICAL)"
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
    ws_hist[f"A{annual_sub_row}"] = "Consolidates Historical Baseline + Live Expenso Tracking across calendar years"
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

    # Year 2026 (Historical Jan-Oct + Live Nov-Dec)
    y2026_row = annual_sub_row + 2
    ws_hist[f"A{y2026_row}"] = 2026
    ws_hist[f"A{y2026_row}"].font = font_td_bold
    ws_hist[f"A{y2026_row}"].alignment = Alignment(horizontal="center", vertical="center")

    # Jan-Oct spend (C{hist_tot_row}) + Nov-Dec spend from Raw_Expenses
    ws_hist[f"B{y2026_row}"] = f'=C{hist_tot_row}+SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$H:$H, ">=2026-11", Raw_Expenses!$H:$H, "<=2026-12")'
    ws_hist[f"B{y2026_row}"].number_format = INR_NO_DEC
    ws_hist[f"B{y2026_row}"].font = font_td_bold
    ws_hist[f"B{y2026_row}"].alignment = Alignment(horizontal="right", vertical="center")

    # 2026 Total Budget Cap: Jan-Oct budget (B{hist_tot_row}) + Nov-Dec budget (200,000)
    ws_hist[f"C{y2026_row}"] = f'=B{hist_tot_row}+Settings_and_Categories!$B$12*2'
    ws_hist[f"C{y2026_row}"].number_format = INR_NO_DEC
    ws_hist[f"C{y2026_row}"].font = font_td
    ws_hist[f"C{y2026_row}"].alignment = Alignment(horizontal="right", vertical="center")

    ws_hist[f"D{y2026_row}"] = f'=C{y2026_row}-B{y2026_row}'
    ws_hist[f"D{y2026_row}"].number_format = INR_NO_DEC
    ws_hist[f"D{y2026_row}"].font = font_td_bold
    ws_hist[f"D{y2026_row}"].alignment = Alignment(horizontal="right", vertical="center")

    ws_hist[f"E{y2026_row}"] = f'=IF(C{y2026_row}>0, B{y2026_row}/C{y2026_row}, 0)'
    ws_hist[f"E{y2026_row}"].number_format = PCT_FORMAT
    ws_hist[f"E{y2026_row}"].font = font_td
    ws_hist[f"E{y2026_row}"].alignment = Alignment(horizontal="right", vertical="center")

    ws_hist[f"F{y2026_row}"] = f'=IF(D{y2026_row}>=0, "🟢 Under Budget", "🔴 Over Budget")'
    ws_hist[f"F{y2026_row}"].font = font_td_bold
    ws_hist[f"F{y2026_row}"].alignment = Alignment(horizontal="center", vertical="center")

    ws_hist[f"G{y2026_row}"] = "Consolidated: Jan–Oct Historical + Nov–Dec Live Expenso"
    ws_hist[f"G{y2026_row}"].font = font_tagline
    ws_hist[f"G{y2026_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for col in ["A", "B", "C", "D", "E", "F", "G"]:
        ws_hist[f"{col}{y2026_row}"].border = card_border
        ws_hist[f"{col}{y2026_row}"].fill = fill_row_a
    ws_hist.row_dimensions[y2026_row].height = 20

    # Years 2027, 2028, 2029 (Full 12-Month Live Tracking)
    future_years = [2027, 2028, 2029]
    for f_idx, yr in enumerate(future_years, start=1):
        y_r = y2026_row + f_idx
        y_fill = fill_row_b if f_idx % 2 == 1 else fill_row_a

        ws_hist[f"A{y_r}"] = yr
        ws_hist[f"A{y_r}"].font = font_td_bold
        ws_hist[f"A{y_r}"].alignment = Alignment(horizontal="center", vertical="center")

        ws_hist[f"B{y_r}"] = f'=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$H:$H, ">="&"{yr}-01", Raw_Expenses!$H:$H, "<="&"{yr}-12")'
        ws_hist[f"B{y_r}"].number_format = INR_NO_DEC
        ws_hist[f"B{y_r}"].font = font_td
        ws_hist[f"B{y_r}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_hist[f"C{y_r}"] = "=Settings_and_Categories!$B$12*12"
        ws_hist[f"C{y_r}"].number_format = INR_NO_DEC
        ws_hist[f"C{y_r}"].font = font_td
        ws_hist[f"C{y_r}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_hist[f"D{y_r}"] = f'=C{y_r}-B{y_r}'
        ws_hist[f"D{y_r}"].number_format = INR_NO_DEC
        ws_hist[f"D{y_r}"].font = font_td_bold
        ws_hist[f"D{y_r}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_hist[f"E{y_r}"] = f'=IF(C{y_r}>0, B{y_r}/C{y_r}, 0)'
        ws_hist[f"E{y_r}"].number_format = PCT_FORMAT
        ws_hist[f"E{y_r}"].font = font_td
        ws_hist[f"E{y_r}"].alignment = Alignment(horizontal="right", vertical="center")

        ws_hist[f"F{y_r}"] = f'=IF(B{y_r}=0, "⏳ Upcoming", IF(D{y_r}>=0, "🟢 Under Budget", "🔴 Over Budget"))'
        ws_hist[f"F{y_r}"].font = font_td
        ws_hist[f"F{y_r}"].alignment = Alignment(horizontal="center", vertical="center")

        ws_hist[f"G{y_r}"] = "Full 12-Month Live Tracking"
        ws_hist[f"G{y_r}"].font = font_tagline
        ws_hist[f"G{y_r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        for col in ["A", "B", "C", "D", "E", "F", "G"]:
            ws_hist[f"{col}{y_r}"].border = card_border
            ws_hist[f"{col}{y_r}"].fill = y_fill
        ws_hist.row_dimensions[y_r].height = 20

    # =========================================================================
    # TAB: Dashboard (DYNAMIC CURRENT-MONTH & MULTI-YEAR COMMAND CENTER)
    # Direct formula calculation: Zero dependency on Budget_vs_Actual!
    # Clean Row 3: E3, F3:H3, I3:Q3 are removed!
    # =========================================================================
    ws_dash = wb.create_sheet(title="Dashboard", index=0)
    ws_dash.views.sheetView[0].showGridLines = True

    widescreen_col_widths = {
        "A": 34, "B": 15, "C": 15, "D": 14, "E": 18,
        "F": 4,  "G": 14, "H": 16, "I": 16, "J": 16, "K": 13,
        "L": 4,  "M": 32, "N": 16, "O": 12, "P": 11, "Q": 16,
    }
    for col, width in widescreen_col_widths.items():
        ws_dash.column_dimensions[col].width = width

    ws_dash.merge_cells("A1:Q1")
    ws_dash["A1"] = "🏛️ EXPENSO — FINANCIAL INTELLIGENCE COMMAND CENTER"
    ws_dash["A1"].font = font_brand
    ws_dash["A1"].fill = fill_navy
    ws_dash["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[1].height = 36

    ws_dash.merge_cells("A2:Q2")
    ws_dash["A2"] = "✨ Expenso — The Expense Tracker • Real-Time Dynamic Financial Intelligence • Connected to Expenso Mobile App"
    ws_dash["A2"].font = font_tagline
    ws_dash["A2"].fill = fill_subnav
    ws_dash["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[2].height = 20

    # Row 3: CLEAN CONTEXT BAR (Only Active Month in A3:D3; E3, F3:H3, I3:Q3 completely cleared)
    ws_dash.merge_cells("A3:B3")
    ws_dash["A3"] = "📅 Active Month:"
    ws_dash["A3"].font = font_control_label
    ws_dash["A3"].alignment = Alignment(horizontal="right", vertical="center")
    ws_dash["A3"].fill = fill_highlight
    ws_dash["B3"].fill = fill_highlight

    ws_dash.merge_cells("C3:D3")
    ws_dash["C3"] = '=TEXT(TODAY(), "mmmm yyyy")'
    ws_dash["C3"].font = font_control_val
    ws_dash["C3"].alignment = Alignment(horizontal="left", vertical="center")
    ws_dash["C3"].fill = fill_highlight
    ws_dash["D3"].fill = fill_highlight

    # Cells E3 through Q3: Clean & empty without any content or formulas
    for c_idx in range(5, 18):
        col_let = get_column_letter(c_idx)
        cell = ws_dash[f"{col_let}3"]
        cell.value = None
        cell.fill = fill_white
    ws_dash.row_dimensions[3].height = 22

    # Category Breakdown total row dynamically computed to prevent formula mismatches
    tot_cat_row = len(user_budget_categories) + 11

    # 6 DYNAMIC KPI CARDS (Calculates directly from Category Breakdown summary on Dashboard!)
    kpi_cards = [
        ("A", "C", '="💸 " & UPPER(TEXT(TODAY(),"mmmm")) & " TOTAL SPENT"', f'=C{tot_cat_row}', INR_NO_DEC, "⚡ Current Month Outflow", ROSE_500),
        ("D", "E", "🎯 MONTHLY BUDGET", f"=B{tot_cat_row}", INR_NO_DEC, "📋 Monthly Cap Allocation", BLUE_500),
        ("G", "I", "🛡️ REMAINING BUDGET RUNWAY", f"=B{tot_cat_row}-C{tot_cat_row}", INR_NO_DEC, "🟢 Remaining Unspent Balance", EMERALD_600),
        ("J", "K", "📊 BUDGET UTILIZED", f"=IF(B{tot_cat_row}>0, C{tot_cat_row}/B{tot_cat_row}, 0)", PCT_FORMAT, "🎯 % of Monthly Budget Envelope", VIOLET_500),
        ("M", "N", "⚡ DAILY BURN RATE", f"=IF(DAY(TODAY())>0, C{tot_cat_row}/DAY(TODAY()), 0)", INR_NO_DEC, "🔥 Daily Outflow Velocity", AMBER_500),
        ("O", "Q", "⏳ SAFE DAILY RUNWAY", f'=IF((DAY(DATE(YEAR(TODAY()), MONTH(TODAY())+1, 1)-1) - DAY(TODAY())) > 0, (B{tot_cat_row}-C{tot_cat_row}) / (DAY(DATE(YEAR(TODAY()), MONTH(TODAY())+1, 1)-1) - DAY(TODAY())), (B{tot_cat_row}-C{tot_cat_row}))', INR_NO_DEC, "🛡️ Safe Spend / Day Left", EMERALD_600),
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
        ws_dash[f"C{idx}"] = f'=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$D:$D, A{idx}, Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))'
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

    tot_cat_row = len(user_budget_categories) + 11
    ws_dash[f"A{tot_cat_row}"] = "TOTAL BUDGET"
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

    ws_dash[f"C{tot_cat_row}"] = f"=SUM(C11:C{tot_cat_row-1})"
    ws_dash[f"C{tot_cat_row}"].font = font_td_bold
    ws_dash[f"C{tot_cat_row}"].alignment = Alignment(horizontal="right", vertical="center")
    ws_dash[f"C{tot_cat_row}"].number_format = INR_NO_DEC
    ws_dash[f"C{tot_cat_row}"].fill = fill_total_emerald
    ws_dash[f"C{tot_cat_row}"].border = total_border

    ws_dash[f"D{tot_cat_row}"] = f"=IF(B{tot_cat_row}>0, C{tot_cat_row}/B{tot_cat_row}, 0)"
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
    ws_dash["G9"] = '="📈 12-Month Budget vs Spending Trajectory (" & YEAR(TODAY()) & ")"'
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

        if m_idx <= 10:
            # Jan to Oct: Pulls from Historical_Archive Section 1 Historical Table (Rows 7 to 16)
            hist_r = 6 + m_idx
            ws_dash[f"H{row_pos}"] = f"=Historical_Archive!$B${hist_r}"
            ws_dash[f"I{row_pos}"] = f"=Historical_Archive!$C${hist_r}"
        elif m_idx == 11:
            # Nov 2026: Upgraded budget ₹1,00,000 + Live Real-Time Spend from Raw_Expenses
            ws_dash[f"H{row_pos}"] = "=Settings_and_Categories!$B$12"
            ws_dash[f"I{row_pos}"] = '=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$H:$H, "2026-11")'
        else:
            # Dec 2026: Upgraded budget ₹1,00,000 + Live Real-Time Spend from Raw_Expenses
            ws_dash[f"H{row_pos}"] = "=Settings_and_Categories!$B$12"
            ws_dash[f"I{row_pos}"] = '=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$H:$H, "2026-12")'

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

    for a_offset, acc in enumerate(user_payment_sources):
        a_idx = 11 + a_offset
        acc_fill = fill_row_a if a_offset % 2 == 0 else fill_row_b
        ws_dash[f"M{a_idx}"] = acc
        ws_dash[f"N{a_idx}"] = f'=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, M{a_idx}, Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))'
        ws_dash[f"O{a_idx}"] = f'=IF($C${tot_cat_row}>0, N{a_idx}/$C${tot_cat_row}, 0)'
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
    # 4. Net Credit Debt Pending to Pay Later (Y - Z)
    # Dynamic positioning guarantees at least 1 blank row gap after Payment Sources
    # =========================================================================
    sec3a_end_row = 10 + len(user_payment_sources)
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
    r_cc_settled = recon_hdr_row + 4
    recon_metrics = [
        ("M", "O", "🏦 Direct Bank & Cash Outflows", '=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, "🏦*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm")) + SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, "💵*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm")) + SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, "📱*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm")) - SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$D:$D, "*Bill Settlement*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))', INR_NO_DEC, "P", "Q"),
        ("M", "O", "💳 Credit Card Incurred Spends", '=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, "💳*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))', INR_NO_DEC, "P", "Q"),
        ("M", "O", "⚡ Total True Monthly Spends", f"=C{tot_cat_row}", INR_NO_DEC, "P", "Q"),
        ("M", "O", "🔄 Credit Card Bills Settled via Bank", '=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$D:$D, "*Bill Settlement*", Raw_Expenses!$H:$H, TEXT(TODAY(),"yyyy-mm"))', INR_NO_DEC, "P", "Q"),
        ("M", "O", "🛡️ Net Credit Debt Pending (Pay Later)", f"=P{r_cc_spend}-P{r_cc_settled}", INR_NO_DEC, "P", "Q"),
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
    max_sec_row = max(tot_cat_row, tot_trend_row, recon_end_row)
    feed_spacer_row = max_sec_row + 1
    ws_dash.row_dimensions[feed_spacer_row].height = 16

    feed_hdr_row = feed_spacer_row + 1
    ws_dash.merge_cells(f"A{feed_hdr_row}:Q{feed_hdr_row}")
    ws_dash[f"A{feed_hdr_row}"] = '="⚡ Live Recent Activity Feed (" & TEXT(TODAY(), "mmmm yyyy") & " Entries)"'
    ws_dash[f"A{feed_hdr_row}"].font = font_section
    ws_dash.row_dimensions[feed_hdr_row].height = 24

    feed_th_row = feed_hdr_row + 1
    recent_headers = [
        ("A", "C", "Expense Date"),
        ("D", "G", "Category Envelope"),
        ("H", "K", "Payment Mode / Bank"),
        ("L", "O", "Description / Note"),
        ("P", "Q", "Amount (₹)")
    ]
    for c1, c2, title in recent_headers:
        ws_dash.merge_cells(f"{c1}{feed_th_row}:{c2}{feed_th_row}")
        c = ws_dash[f"{c1}{feed_th_row}"]
        c.value = title
        c.font = font_th
        c.fill = fill_subnav
        c.alignment = Alignment(horizontal="center", vertical="center")
        col_start = openpyxl.utils.column_index_from_string(c1)
        col_end = openpyxl.utils.column_index_from_string(c2)
        for col_idx in range(col_start, col_end + 1):
            ws_dash[f"{get_column_letter(col_idx)}{feed_th_row}"].border = th_border
    ws_dash.row_dimensions[feed_th_row].height = 22

    # Dynamic reverse-chronological lookup formulas for the 6 most recent entries
    for feed_i in range(1, 7):
        target_r = feed_th_row + feed_i
        feed_fill = fill_row_a if feed_i % 2 == 1 else fill_row_b

        # A:C Date the expense was done (Newest first, pulled from Raw_Expenses Column B)
        ws_dash.merge_cells(f"A{target_r}:C{target_r}")
        ws_dash[f"A{target_r}"] = f'=IF(COUNTA(Raw_Expenses!$B:$B)>={1+feed_i}, INDEX(Raw_Expenses!$B:$B, COUNTA(Raw_Expenses!$B:$B)-{feed_i-1}), "-")'
        ws_dash[f"A{target_r}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_dash[f"A{target_r}"].number_format = "yyyy-mm-dd"

        # D:G Category Envelope
        ws_dash.merge_cells(f"D{target_r}:G{target_r}")
        ws_dash[f"D{target_r}"] = f'=IF(COUNTA(Raw_Expenses!$B:$B)>={1+feed_i}, INDEX(Raw_Expenses!$D:$D, COUNTA(Raw_Expenses!$B:$B)-{feed_i-1}), "-")'
        ws_dash[f"D{target_r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        # H:K Bank Account Debited
        ws_dash.merge_cells(f"H{target_r}:K{target_r}")
        ws_dash[f"H{target_r}"] = f'=IF(COUNTA(Raw_Expenses!$B:$B)>={1+feed_i}, INDEX(Raw_Expenses!$E:$E, COUNTA(Raw_Expenses!$B:$B)-{feed_i-1}), "-")'
        ws_dash[f"H{target_r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        # L:O Description / Note
        ws_dash.merge_cells(f"L{target_r}:O{target_r}")
        ws_dash[f"L{target_r}"] = f'=IF(COUNTA(Raw_Expenses!$B:$B)>={1+feed_i}, INDEX(Raw_Expenses!$F:$F, COUNTA(Raw_Expenses!$B:$B)-{feed_i-1}), "-")'
        ws_dash[f"L{target_r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

        # P:Q Amount (₹)
        ws_dash.merge_cells(f"P{target_r}:Q{target_r}")
        ws_dash[f"P{target_r}"] = f'=IF(COUNTA(Raw_Expenses!$B:$B)>={1+feed_i}, INDEX(Raw_Expenses!$C:$C, COUNTA(Raw_Expenses!$B:$B)-{feed_i-1}), "-")'
        ws_dash[f"P{target_r}"].number_format = INR_FORMAT
        ws_dash[f"P{target_r}"].alignment = Alignment(horizontal="right", vertical="center")
        ws_dash[f"P{target_r}"].font = font_td_bold

        for col_letter in [get_column_letter(i) for i in range(1, 18)]:
            cell = ws_dash[f"{col_letter}{target_r}"]
            if col_letter not in ["P", "Q"]:
                cell.font = font_td
            cell.border = card_border
            cell.fill = feed_fill
        ws_dash.row_dimensions[target_r].height = 20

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
    ws_charts["A2"] = '="✨ 4 Real-Time Analytical Engines Grounded in Dashboard Live Data  •  Active Year: " & YEAR(TODAY()) & "  •  Updated Dynamically"'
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
    ws_charts["M4"] = '="📈 02. 12-MONTH BUDGET VS ACTUAL TRAJECTORY (" & YEAR(TODAY()) & ")"'
    ws_charts["M4"].font = font_th
    ws_charts["M4"].fill = fill_emerald
    ws_charts["M4"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(13, 23):
        ws_charts[f"{get_column_letter(c_i)}4"].border = th_border
        ws_charts[f"{get_column_letter(c_i)}4"].fill = fill_emerald
    ws_charts.row_dimensions[4].height = 26

    # Row 5: Top Row Subtitles
    ws_charts.merge_cells("B5:K5")
    ws_charts["B5"] = '="Proportional spend breakdown across 10 budget envelopes for " & TEXT(TODAY(), "mmmm yyyy")'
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
    CHART_WIDTH = 20.2
    CHART_HEIGHT = 11.2

    # Top Chart Plot Area (Rows 6 to 23: 18 rows of height 18)
    for r in range(6, 24):
        ws_charts.row_dimensions[r].height = 18

    # 1. Donut Chart: Current Month Spending Distribution (Anchored B6)
    chart_donut = DoughnutChart()
    chart_donut.title = "Category Spending Share (in ₹)"
    chart_donut.style = 10
    data_donut = Reference(ws_dash, min_col=3, min_row=10, max_row=20)
    cats_donut = Reference(ws_dash, min_col=1, min_row=11, max_row=20)
    chart_donut.add_data(data_donut, titles_from_data=True)
    chart_donut.set_categories(cats_donut)
    chart_donut.width = CHART_WIDTH
    chart_donut.height = CHART_HEIGHT
    ws_charts.add_chart(chart_donut, "B6")

    # 2. Bar Chart: 12-Month Spending vs Budget Trajectory (Anchored M6)
    # References Dashboard rows 11 to 22 (Jan to Dec with historical + live data!)
    chart_bar = BarChart()
    chart_bar.type = "col"
    chart_bar.style = 11
    chart_bar.title = "Monthly Outflow vs Budget Cap (₹)"
    chart_bar.y_axis.title = "Amount (₹)"
    chart_bar.x_axis.title = "Month"
    data_bar = Reference(ws_dash, min_col=8, min_row=10, max_col=9, max_row=22)
    cats_bar = Reference(ws_dash, min_col=7, min_row=11, max_row=22)
    chart_bar.add_data(data_bar, titles_from_data=True)
    chart_bar.set_categories(cats_bar)
    chart_bar.width = CHART_WIDTH
    chart_bar.height = CHART_HEIGHT
    ws_charts.add_chart(chart_bar, "M6")

    # Row 24: Center Horizontal Spacer Row (Guarantees zero overlap with Bottom Headers!)
    ws_charts.row_dimensions[24].height = 20

    # Row 25: Bottom Row Primary Headers
    ws_charts.merge_cells("B25:K25")
    ws_charts["B25"] = '="🏦 03. PAYMENT SOURCE & BANK OUTFLOW (" & TEXT(TODAY(),"mmmm") & ")"'
    ws_charts["B25"].font = font_th
    ws_charts["B25"].fill = fill_subnav
    ws_charts["B25"].alignment = Alignment(horizontal="center", vertical="center")
    for c_i in range(2, 12):
        ws_charts[f"{get_column_letter(c_i)}25"].border = th_border
        ws_charts[f"{get_column_letter(c_i)}25"].fill = fill_subnav

    ws_charts.merge_cells("M25:V25")
    ws_charts["M25"] = '="🛡️ 04. 12-MONTH REMAINING BUDGET RUNWAY TRAJECTORY (" & YEAR(TODAY()) & ")"'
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
    chart_acc.title = "Outflow by Payment Source / Bank (in ₹)"
    chart_acc.x_axis.title = "Total Spent (₹)"
    chart_acc.y_axis.title = "Payment Source / Bank"
    data_acc = Reference(ws_dash, min_col=14, min_row=10, max_row=10 + len(user_payment_sources))
    cats_acc = Reference(ws_dash, min_col=13, min_row=11, max_row=10 + len(user_payment_sources))
    chart_acc.add_data(data_acc, titles_from_data=True)
    chart_acc.set_categories(cats_acc)
    chart_acc.width = CHART_WIDTH
    chart_acc.height = CHART_HEIGHT
    ws_charts.add_chart(chart_acc, "B27")

    # 4. Line Chart: 12-Month Remaining Budget Runway Trajectory (Anchored M27)
    chart_line = LineChart()
    chart_line.title = "Monthly Unspent Surplus Trend (in ₹)"
    chart_line.style = 12
    chart_line.y_axis.title = "Remaining Variance (₹)"
    chart_line.x_axis.title = "Month"
    data_line = Reference(ws_dash, min_col=10, min_row=10, max_row=22)
    cats_line = Reference(ws_dash, min_col=7, min_row=11, max_row=22)
    chart_line.add_data(data_line, titles_from_data=True)
    chart_line.set_categories(cats_line)
    chart_line.width = CHART_WIDTH
    chart_line.height = CHART_HEIGHT
    ws_charts.add_chart(chart_line, "M27")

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
    ws_cards.merge_cells("A1:J1")
    ws_cards["A1"] = "💳 EXPENSO CREDIT CARD INTELLIGENCE & CIBIL SCORE OPTIMIZER"
    ws_cards["A1"].font = font_brand
    ws_cards["A1"].fill = fill_navy
    ws_cards["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_cards.row_dimensions[1].height = 36

    # Row 2: Subtitle Context Banner
    ws_cards.merge_cells("A2:J2")
    ws_cards["A2"] = '="⚡ Real-Time Utilization Monitor • Mid-Cycle Pre-Payment Strategy • Zero-Interest Settlement • Active Year: " & YEAR(TODAY())'
    ws_cards["A2"].font = font_tagline
    ws_cards["A2"].fill = fill_subnav
    ws_cards["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_cards.row_dimensions[2].height = 20

    ws_cards.row_dimensions[3].height = 10

    # Zone 1 Section Header (Row 4)
    ws_cards.merge_cells("A4:J4")
    ws_cards["A4"] = "📊 ZONE 1: ACTIVE CREDIT CARDS & LIVE CIBIL UTILIZATION (CUR) MONITOR"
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
        ("J", "Due Day")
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
        ws_cards[f"A{r}"] = "No credit cards configured. Add cards in setup wizard to enable CIBIL CUR optimization."
        ws_cards[f"A{r}"].font = font_tagline
        ws_cards[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_cards.merge_cells(f"A{r}:J{r}")
        for c_i in range(1, 11):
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
        for c_i in range(1, 11):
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

            ws_cards[f"C{r}"] = f'=SUMIFS(Raw_Expenses!$C:$C, Raw_Expenses!$E:$E, A{r})'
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
            ws_cards[f"I{r}"] = ordinal_day(stmt_day)
            ws_cards[f"I{r}"].font = font_td
            ws_cards[f"I{r}"].alignment = Alignment(horizontal="center", vertical="center")

            ws_cards[f"J{r}"] = ordinal_day(due_day)
            ws_cards[f"J{r}"].font = font_td
            ws_cards[f"J{r}"].alignment = Alignment(horizontal="center", vertical="center")

            for c_i in range(1, 11):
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

        for c_i in range(1, 11):
            c = ws_cards[f"{get_column_letter(c_i)}{tot_row}"]
            c.border = total_border
            c.fill = fill_total_emerald
        ws_cards.row_dimensions[tot_row].height = 24

    # Spacer row after Zone 1 Total (Guarantees at least 1 blank row gap)
    z1_spacer_row = tot_row + 1
    ws_cards.row_dimensions[z1_spacer_row].height = 14

    # Zone 2: The 2-Part Payment Strategy
    z2_title_row = z1_spacer_row + 1
    ws_cards.merge_cells(f"A{z2_title_row}:J{z2_title_row}")
    ws_cards[f"A{z2_title_row}"] = "🎯 ZONE 2: THE 2-PART PAYMENT STRATEGY & CYCLE ACTION PLAN (CIBIL SCORE HACK)"
    ws_cards[f"A{z2_title_row}"].font = font_section
    ws_cards[f"A{z2_title_row}"].fill = fill_highlight
    ws_cards[f"A{z2_title_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_i in range(1, 11):
        ws_cards[f"{get_column_letter(c_i)}{z2_title_row}"].border = card_border
    ws_cards.row_dimensions[z2_title_row].height = 24

    z2_sub_row = z2_title_row + 1
    ws_cards.merge_cells(f"A{z2_sub_row}:J{z2_sub_row}")
    ws_cards[f"A{z2_sub_row}"] = '="💡 CIBIL Hack: Banks report balances on Statement Date, NOT Due Date. Pay Part 1 (Mid-Cycle) 3-5 days before statement date to lock reported CUR ≤15%. Pay Part 2 (Full Balance) 3-5 days before due date for zero interest."'
    ws_cards[f"A{z2_sub_row}"].font = font_kpi_sub
    ws_cards[f"A{z2_sub_row}"].fill = fill_card
    ws_cards[f"A{z2_sub_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_i in range(1, 11):
        ws_cards[f"{get_column_letter(c_i)}{z2_sub_row}"].border = card_border
    ws_cards.row_dimensions[z2_sub_row].height = 24

    z2_th_row = z2_sub_row + 1
    headers_z2 = [
        ("A", "Credit Card Name"),
        ("B", "Live Spends (₹)"),
        ("C", "Option 1: Mid-Cycle Target (₹)"),
        ("D", "Option 1: Statement Pre-Pay Date"),
        ("E", "Option 1: Final Due Date"),
        ("F", "Option 2: Best Single Pay Date"),
        ("G", "Option 2: Strategy Rationale & Action"),
        ("H", "Option 2: 100% Bill Amount (₹)"),
        ("I", "Calendar Sync"),
        ("J", "Strategy Status")
    ]
    for col, title in headers_z2:
        c = ws_cards[f"{col}{z2_th_row}"]
        c.value = title
        c.font = font_th
        c.fill = fill_subnav
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = th_border
    ws_cards.row_dimensions[z2_th_row].height = 28

    z2_start_row = z2_th_row + 1
    if not configured_cards:
        r = z2_start_row
        ws_cards[f"A{r}"] = "No credit cards configured."
        ws_cards[f"A{r}"].font = font_tagline
        ws_cards[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_cards.merge_cells(f"A{r}:J{r}")
        for c_i in range(1, 11):
            cell = ws_cards[f"{get_column_letter(c_i)}{r}"]
            cell.border = card_border
            cell.fill = fill_row_a
        ws_cards.row_dimensions[r].height = 24
        z2_end_row = r
    else:
        for i, card in enumerate(configured_cards):
            r = z2_start_row + i
            card_ref_r = z1_start_row + i
            card_fill = fill_row_a if i % 2 == 0 else fill_row_b
            stmt_day = card.get("statement_day", 15)
            due_day = card.get("due_day", 5)
            mid_cycle_day = (stmt_day - 3) if stmt_day > 3 else 28
            final_pay_day = (due_day - 3) if due_day > 3 else 2

            ws_cards[f"A{r}"] = card["name"]
            ws_cards[f"A{r}"].font = font_td_bold
            ws_cards[f"A{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

            ws_cards[f"B{r}"] = f"=C{card_ref_r}"
            ws_cards[f"B{r}"].font = font_td_bold
            ws_cards[f"B{r}"].number_format = INR_FORMAT
            ws_cards[f"B{r}"].alignment = Alignment(horizontal="right", vertical="center")

            # Option 1: 2-Part Payment Strategy (Mid-Cycle Pre-Payment + Due Date Settlement)
            ws_cards[f"C{r}"] = f"=MAX(0, B{r}-H{card_ref_r})"
            ws_cards[f"C{r}"].font = font_td_bold
            ws_cards[f"C{r}"].number_format = INR_FORMAT
            ws_cards[f"C{r}"].alignment = Alignment(horizontal="right", vertical="center")

            ws_cards[f"D{r}"] = ordinal_day(mid_cycle_day)
            ws_cards[f"D{r}"].font = font_td
            ws_cards[f"D{r}"].alignment = Alignment(horizontal="center", vertical="center")

            ws_cards[f"E{r}"] = ordinal_day(final_pay_day)
            ws_cards[f"E{r}"].font = font_td
            ws_cards[f"E{r}"].alignment = Alignment(horizontal="center", vertical="center")

            # Option 2: Single-Payment Optimizer (Best Single Date based on CUR)
            ws_cards[f"F{r}"] = f'=IF(E{card_ref_r}>0.15, "{ordinal_day(mid_cycle_day)} (3d Pre-Statement)", "{ordinal_day(final_pay_day)} (3d Pre-Due Date)")'
            ws_cards[f"F{r}"].font = font_td_bold
            ws_cards[f"F{r}"].alignment = Alignment(horizontal="center", vertical="center")

            ws_cards[f"G{r}"] = f'=IF(E{card_ref_r}>0.15, "CUR > 15%: Pay 100% early to report ₹0 to CIBIL & boost score", "CUR <= 15%: Safe utilization; pay on due date to maximize liquidity & interest")'
            ws_cards[f"G{r}"].font = font_tagline
            ws_cards[f"G{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)

            ws_cards[f"H{r}"] = f"=B{r}"
            ws_cards[f"H{r}"].font = font_td_bold
            ws_cards[f"H{r}"].number_format = INR_FORMAT
            ws_cards[f"H{r}"].alignment = Alignment(horizontal="right", vertical="center")

            ws_cards[f"I{r}"] = "🔔 Auto-set on 1st"
            ws_cards[f"I{r}"].font = font_td
            ws_cards[f"I{r}"].alignment = Alignment(horizontal="center", vertical="center")

            ws_cards[f"J{r}"] = f'=IF(B{r}=0, "⚪ No Spends", IF(E{card_ref_r}<=0.15, "🟢 Safe (Single Pay on Due Date)", "⚡ High CUR (Single Pay Pre-Statement)"))'
            ws_cards[f"J{r}"].font = font_td_bold
            ws_cards[f"J{r}"].alignment = Alignment(horizontal="center", vertical="center")

            for c_i in range(1, 11):
                cell = ws_cards[f"{get_column_letter(c_i)}{r}"]
                cell.border = card_border
                cell.fill = card_fill
            ws_cards.row_dimensions[r].height = 22
        z2_end_row = z2_start_row + len(configured_cards) - 1

    # Spacer row after Zone 2 (Guarantees at least 1 blank row gap)
    z2_spacer_row = z2_end_row + 1
    ws_cards.row_dimensions[z2_spacer_row].height = 14

    # Zone 3: Dedicated Credit Cards Transaction Feed
    z3_title_row = z2_spacer_row + 1
    ws_cards.merge_cells(f"A{z3_title_row}:H{z3_title_row}")
    ws_cards[f"A{z3_title_row}"] = "📜 ZONE 3: DEDICATED CREDIT CARDS TRANSACTION FEED"
    ws_cards[f"A{z3_title_row}"].font = font_section
    ws_cards[f"A{z3_title_row}"].fill = fill_highlight
    ws_cards[f"A{z3_title_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_i in range(1, 9):
        ws_cards[f"{get_column_letter(c_i)}{z3_title_row}"].border = card_border
    ws_cards.row_dimensions[z3_title_row].height = 24

    z3_sub_row = z3_title_row + 1
    ws_cards.merge_cells(f"A{z3_sub_row}:H{z3_sub_row}")
    ws_cards[f"A{z3_sub_row}"] = '="All credit card transactions logged via Expenso App. Sorted chronologically • Grounded in Raw_Expenses"'
    ws_cards[f"A{z3_sub_row}"].font = font_kpi_sub
    ws_cards[f"A{z3_sub_row}"].fill = fill_card
    ws_cards[f"A{z3_sub_row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c_i in range(1, 9):
        ws_cards[f"{get_column_letter(c_i)}{z3_sub_row}"].border = card_border
    ws_cards.row_dimensions[z3_sub_row].height = 20

    z3_th_row = z3_sub_row + 1
    headers_z3 = [
        ("A", "Submission Time Stamp"),
        ("B", "Expense Date"),
        ("C", "Amount (₹)"),
        ("D", "Category"),
        ("E", "Card Used"),
        ("F", "Description"),
        ("G", "Tags"),
        ("H", "Month_Year")
    ]
    for col, title in headers_z3:
        c = ws_cards[f"{col}{z3_th_row}"]
        c.value = title
        c.font = font_th
        c.fill = fill_emerald
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = th_border
    ws_cards.row_dimensions[z3_th_row].height = 28

    # Filter credit card transactions from transactions
    filtered_card_txns = []
    for r_row in transactions:
        mode_val = str(r_row[4]) if len(r_row) > 4 and r_row[4] else ""
        if "💳" in mode_val or "card" in mode_val.lower():
            filtered_card_txns.append(r_row)

    z3_start_row = z3_th_row + 1
    if filtered_card_txns:
        for idx, r_row in enumerate(filtered_card_txns):
            curr_r = z3_start_row + idx
            card_tx_fill = fill_row_a if idx % 2 == 0 else fill_row_b
            for c_idx in range(1, 9):
                val = r_row[c_idx - 1] if (c_idx - 1) < len(r_row) else None
                cell = ws_cards.cell(row=curr_r, column=c_idx, value=val)
                cell.font = font_td
                cell.border = card_border
                cell.fill = card_tx_fill

                if c_idx == 1:
                    cell.number_format = 'yyyy-mm-dd hh:mm:ss'
                    cell.alignment = Alignment(horizontal="center")
                elif c_idx == 2:
                    cell.number_format = 'yyyy-mm-dd'
                    cell.alignment = Alignment(horizontal="center")
                elif c_idx == 3:
                    cell.number_format = INR_FORMAT
                    cell.alignment = Alignment(horizontal="right")
                elif c_idx == 8:
                    cell.number_format = 'yyyy-mm'
                    cell.alignment = Alignment(horizontal="center")
            ws_cards.row_dimensions[curr_r].height = 20
    else:
        curr_r = z3_start_row
        ws_cards[f"A{curr_r}"] = "No credit card transactions logged yet. New card expenses appear here automatically."
        ws_cards[f"A{curr_r}"].font = font_tagline
        ws_cards[f"A{curr_r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_cards.merge_cells(f"A{curr_r}:H{curr_r}")
        for c_i in range(1, 9):
            ws_cards[f"{get_column_letter(c_i)}{curr_r}"].border = card_border
            ws_cards[f"{get_column_letter(c_i)}{curr_r}"].fill = fill_row_a
        ws_cards.row_dimensions[curr_r].height = 24

    # Reorder sheets for clean 7-tab browsing
    desired_order = ['Dashboard', 'Visual_Charts', 'Credit_Cards', 'Raw_Expenses', 'Monthly_Matrix', 'Historical_Archive', 'Settings_and_Categories']
    wb._sheets = [wb[s] for s in desired_order if s in wb.sheetnames]


    return wb

def generate_blank_tracker(target_file="Expenso_Master_Tracker.xlsx", config=None):
    """
    FUNCTION A: Creates the complete 7-sheet Excel structure WITHOUT any transactions.
    Leaves Raw_Expenses with headers only (max_row = 1).
    """
    if os.path.exists(target_file):
        os.makedirs(os.path.join("data", "archive_backups"), exist_ok=True)
        backup_file = os.path.join("data", "archive_backups", "Expenso_Master_Tracker_Backup.xlsx")
        try:
            shutil.copy2(target_file, backup_file)
            print(f"🛡️ Safety Backup created: {backup_file}")
        except Exception:
            pass

    print(f"🏗️ Generating Blank Expenso Tracker Template...")
    wb = build_tracker_workbook(config=config, transactions=[])
    wb.save(target_file)
    print(f"✅ Generated Blank Tracker Template: {target_file}")
    return target_file

def generate_populated_tracker(target_file="Expenso_Master_Tracker.xlsx", config=None, transactions=None, source_file=None):
    """
    FUNCTION B: Creates the complete 7-sheet Excel structure and POPULATES it with transactions.
    Preserves all existing data and creates safety backup.
    """
    if transactions is None:
        transactions = load_transactions(source_file=source_file or target_file)

    if os.path.exists(target_file) and transactions:
        os.makedirs(os.path.join("data", "archive_backups"), exist_ok=True)
        backup_file = os.path.join("data", "archive_backups", "Expenso_Master_Tracker_Backup.xlsx")
        try:
            shutil.copy2(target_file, backup_file)
            print(f"🛡️ Safety Backup created: {backup_file}")
        except Exception as e:
            pass

    print(f"🏗️ Generating Populated Expenso Master Tracker ({len(transactions)} transactions)...")
    wb = build_tracker_workbook(config=config, transactions=transactions)
    wb.save(target_file)
    print(f"✅ Generated Populated Master Tracker: {target_file} ({len(transactions)} transactions)")
    return target_file

def create_expenso_glide_ready_tracker():
    """Legacy compatibility alias: builds the populated master tracker."""
    return generate_populated_tracker()

def main():
    parser = argparse.ArgumentParser(description="Expenso — The Expense Tracker Engine")
    parser.add_argument("--blank", "-b", action="store_true", help="Generate blank tracker template (0 transactions)")
    parser.add_argument("--populated", "-p", action="store_true", help="Generate populated master tracker with existing transactions")
    parser.add_argument("--all", "-a", action="store_true", help="Generate both blank template and populated master tracker")
    parser.add_argument("--config", "-c", type=str, default="expenso_config.json", help="Path to custom JSON configuration file")
    parser.add_argument("--target", "-t", type=str, help="Custom output target path")
    args = parser.parse_args()

    cfg = load_config(args.config)

    if args.all:
        master_target = args.target or "Expenso_Master_Tracker.xlsx"
        generate_populated_tracker(master_target, config=cfg)
    elif args.blank:
        target = args.target or "Expenso_Master_Tracker.xlsx"
        generate_blank_tracker(target, config=cfg)
    else:
        target = args.target or "Expenso_Master_Tracker.xlsx"
        generate_populated_tracker(target, config=cfg)

if __name__ == "__main__":
    main()
