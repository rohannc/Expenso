"""
=============================================================================
EXPENSO — THE EXPENSE TRACKER (Interactive CLI Onboarding)
=============================================================================
Guides any user through configuring their personal finance settings,
generating a custom expenso_config.json, and building their initial tracker.
=============================================================================
"""

import os
import sys
import json
import datetime
from generate_tracker import (
    load_config,
    get_default_config,
    generate_blank_tracker
)

def prompt_input(prompt_text, default_val=""):
    if default_val:
        res = input(f"{prompt_text} [{default_val}]: ").strip()
        return res if res else default_val
    return input(f"{prompt_text}: ").strip()

def prompt_int(prompt_text, default_val=0):
    val_str = prompt_input(prompt_text, str(default_val))
    try:
        return int(val_str.replace(",", "").strip())
    except ValueError:
        return default_val

def run_wizard():
    print("=" * 70)
    print("💳 WELCOME TO EXPENSO — THE EXPENSE TRACKER")
    print("Interactive Setup & Personalization Wizard")
    print("=" * 70)
    print()

    config = get_default_config()

    # 1. Profile & Currency
    print("Step 1: Personal Profile & Currency")
    print("-" * 50)
    name = prompt_input("Enter your name / family name", "")
    config["user_profile"]["name"] = name
    
    print("\nSelect Base Currency & Numbering Convention:")
    print("  1. Indian Rupee (₹ INR) - Lakhs & Crores formatting [Default]")
    print("  2. US Dollar ($ USD) - International Millions formatting")
    print("  3. Euro (€ EUR) - International Millions formatting")
    print("  4. British Pound (£ GBP) - International Millions formatting")
    print("  5. Custom Currency")
    cur_choice = prompt_input("Choose option (1-5)", "1").strip()
    
    if cur_choice == "2":
        config["user_profile"]["currency_symbol"] = "$"
        config["user_profile"]["currency_code"] = "USD"
        config["user_profile"]["currency_format"] = '"$"#,##0.00'
        config["user_profile"]["currency_format_no_dec"] = '"$"#,##0'
        config["user_profile"]["number_system"] = "international"
        print("✅ Currency set to US Dollar ($, USD, Millions formatting)\n")
    elif cur_choice == "3":
        config["user_profile"]["currency_symbol"] = "€"
        config["user_profile"]["currency_code"] = "EUR"
        config["user_profile"]["currency_format"] = '"€"#,##0.00'
        config["user_profile"]["currency_format_no_dec"] = '"€"#,##0'
        config["user_profile"]["number_system"] = "international"
        print("✅ Currency set to Euro (€, EUR, Millions formatting)\n")
    elif cur_choice == "4":
        config["user_profile"]["currency_symbol"] = "£"
        config["user_profile"]["currency_code"] = "GBP"
        config["user_profile"]["currency_format"] = '"£"#,##0.00'
        config["user_profile"]["currency_format_no_dec"] = '"£"#,##0'
        config["user_profile"]["number_system"] = "international"
        print("✅ Currency set to British Pound (£, GBP, Millions formatting)\n")
    elif cur_choice == "5":
        c_sym = prompt_input("Currency Symbol (e.g. ¥, AED, C$)", "₹").strip() or "₹"
        c_code = prompt_input("Currency Code (e.g. JPY, AED, CAD)", "INR").strip().upper() or "INR"
        c_sys = prompt_input("Number System: 1 for Indian (Lakhs), 2 for International (Millions)", "1").strip()
        config["user_profile"]["currency_symbol"] = c_sym
        config["user_profile"]["currency_code"] = c_code
        if c_sys == "2":
            config["user_profile"]["currency_format"] = f'"{c_sym}"#,##0.00'
            config["user_profile"]["currency_format_no_dec"] = f'"{c_sym}"#,##0'
            config["user_profile"]["number_system"] = "international"
            print(f"✅ Currency set to {c_sym} ({c_code}, International Millions formatting)\n")
        else:
            config["user_profile"]["currency_format"] = f'"{c_sym}"#,##,##0.00'
            config["user_profile"]["currency_format_no_dec"] = f'"{c_sym}"#,##,##0'
            config["user_profile"]["number_system"] = "indian"
            print(f"✅ Currency set to {c_sym} ({c_code}, Indian Lakhs formatting)\n")
    else:
        config["user_profile"]["currency_symbol"] = "₹"
        config["user_profile"]["currency_code"] = "INR"
        config["user_profile"]["currency_format"] = '"₹"#,##,##0.00'
        config["user_profile"]["currency_format_no_dec"] = '"₹"#,##,##0'
        config["user_profile"]["number_system"] = "indian"
        print("✅ Currency set to Indian Rupee (₹, INR, Lakhs/Crores formatting)\n")

    # 2. Budget Categories
    print("Step 2: Spending Categories & Monthly Budget Envelopes")
    print("-" * 50)
    custom_cats = []
    print("Enter categories one by one. Leave name empty when finished.")
    while True:
        cat_name = prompt_input("Category Name (e.g. 🏠 Housing, 🍕 Dining, 💡 Utilities)")
        if not cat_name:
            break
        cat_budget = prompt_int("Monthly Budget Cap", 5000)
        custom_cats.append({"name": cat_name, "monthly_budget": cat_budget})
    
    if not custom_cats:
        print("Notice: Starting with base envelope: 📦 General Spends (₹10,000)")
        custom_cats = [{"name": "📦 General Spends", "monthly_budget": 10000}]
    config["budget_categories"] = custom_cats

    total_budget = sum(c["monthly_budget"] for c in config["budget_categories"])
    print(f"✅ Configured {len(config['budget_categories'])} categories totaling ₹{total_budget:,}/month\n")

    # 3. Payment Methods & Accounts
    print("Step 3: Payment Methods & Accounts (Bank, Credit, Wallet)")
    print("-" * 50)
    
    # 3A. Bank Accounts
    print("Category A: Bank Accounts (Savings / Checking)")
    banks_input = prompt_input("Enter your bank accounts (comma-separated, e.g. HDFC Bank, ICICI Bank, SBI)", "")
    if banks_input.strip():
        bank_list = [f"🏦 {b.strip().replace('🏦', '').strip()}" for b in banks_input.split(",") if b.strip()]
        config["payment_methods"]["bank_accounts"] = bank_list
    else:
        config["payment_methods"]["bank_accounts"] = []
    print(f"✅ Configured {len(config['payment_methods']['bank_accounts'])} bank accounts\n")

    # 3B. Credit Options
    print("Category B: Credit Options (Credit Cards & Pay Later)")
    has_cards = prompt_input("Do you use credit cards or Pay Later options? (y/N)", "N").lower().startswith("y")
    if has_cards:
        custom_cards = []
        print("Enter cards one by one. Leave name empty when finished.")
        while True:
            c_name = prompt_input("Card Name (e.g. Rewards Credit Card, Amazon Pay Later)")
            if not c_name:
                break
            if not c_name.startswith("💳"):
                c_name = f"💳 {c_name}"
            c_limit = prompt_int("Approved Credit Limit", 50000)
            stmt_day = prompt_int("Statement Day of Month (1-31)", 15)
            due_day = prompt_int("Due Day of Month (1-31)", 5)
            print("1. Two-Part Payment (statement and due-date reminders)")
            print("2. Single Due-Date Payment (due-date reminder)")
            strategy = "single_payment" if prompt_input("Payment strategy (1-2)", "1") == "2" else "two_part"
            c_id = f"card_{len(custom_cards)+1}"
            custom_cards.append({
                "id": c_id,
                "name": c_name,
                "credit_limit": c_limit,
                "statement_day": stmt_day,
                "due_day": due_day,
                "preferred_strategy": strategy
            })
        config["credit_cards"] = custom_cards
        config["payment_methods"]["credit_options"] = [c["name"] for c in custom_cards]
    else:
        config["credit_cards"] = []
        config["payment_methods"]["credit_options"] = []
    print(f"✅ Configured {len(config['credit_cards'])} credit cards\n")

    # 3C. Wallets & Cash
    wallets = ["💵 Cash"]
    add_wallets = prompt_input("Do you use digital wallets like Paytm or Amazon Pay? (y/N)", "N").lower().startswith("y")
    if add_wallets:
        w_input = prompt_input("Enter digital wallets (comma-separated, e.g. Amazon Pay, Paytm)", "")
        for w in w_input.split(","):
            if w.strip():
                wallets.append(f"📱 {w.strip().replace('📱', '').strip()}")
    config["payment_methods"]["wallets"] = wallets
    print(f"✅ Configured wallets: {', '.join(wallets)}")

    # Combine into active payment sources
    all_sources = config["payment_methods"]["bank_accounts"] + config["payment_methods"]["credit_options"] + wallets
    config["payment_sources"] = all_sources
    print(f"✅ Total {len(all_sources)} active payment sources configured\n")

    # 4. Save Configuration
    config_file = "expenso_config.json"
    with open(config_file, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2, ensure_ascii=False)
    print(f"💾 Configuration saved to: {config_file}\n")

    # 5. Workbook Generation
    print("Step 4: Workbook Generation")
    print("-" * 50)
    target = "Expenso_New_Tracker.xlsx"
    print(f"⚡ Compiling clean production template: {target} (0 transactions)...")
    generate_blank_tracker(target, config=config)

    print()
    print("=" * 70)
    print("🎉 EXPENSO SETUP COMPLETE!")
    print(f"Clean Master Workbook generated: {target}")
    print("=" * 70)

if __name__ == "__main__":
    run_wizard()
