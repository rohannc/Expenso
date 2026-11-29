import json
import tempfile
import subprocess
import sys
import unittest
from pathlib import Path

from generate_tracker import (
    build_tracker_workbook,
    card_transaction_view,
    extract_transactions_from_workbook,
    generate_blank_tracker,
    generate_populated_tracker,
    get_default_config,
    load_bill_payments,
    load_transactions,
    load_workbook_configuration,
)
from ingest_past_transactions import ingest_from_file


class LedgerRegressionTests(unittest.TestCase):
    def test_rebuild_retains_existing_rows_and_merges_vault(self):
        existing = [
            "2028-01-02 12:00:00", "2028-01-02", 25, "Dining",
            "Checking", "Lunch", None, "2028-01",
        ]
        imported = {
            "Date": "2028-01-03", "Amount (\u20b9)": 12,
            "Category": "Dining", "Payment Mode / Bank": "Checking",
            "Month_Year": "2028-01", "Transaction ID": "imported-record",
        }
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory)
            workbook = path / "tracker.xlsx"
            vault = path / "ledger.jsonl"
            cfg = get_default_config()
            generate_populated_tracker(workbook, config=cfg, transactions=[existing, existing])
            vault.write_text(json.dumps(imported) + "\n", encoding="utf-8")
            rows = load_transactions(workbook, vault)
            self.assertEqual(len(rows), 3)
            self.assertEqual([row[:8] for row in rows[:2]], [existing, existing])
            self.assertEqual(rows[2][8], "imported-record")
            with self.assertRaises(ValueError):
                generate_blank_tracker(workbook, config=cfg)
            self.assertEqual(len(extract_transactions_from_workbook(workbook)), 2)

    def test_json_array_import_uses_explicit_mappings(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "transactions.json"
            source.write_text(json.dumps([{
                "Date": "03/02/2028", "Amount": 19, "Account": "Source bank",
            }]), encoding="utf-8")
            rows = ingest_from_file(source, "%d/%m/%Y", {"accounts": {"Source bank": "Checking"}})
            self.assertEqual(rows[0]["Date"], "2028-02-03")
            self.assertEqual(rows[0]["Payment Mode / Bank"], "Checking")

    def test_paid_bill_round_trips_apart_from_expenses(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            vault = root / "data.jsonl"
            target = root / "tracker.xlsx"
            payment = {
                "Billing Cycle": "2028-02", "Destination Card": "Personal Card",
                "Date": "2028-01-30", "Amount (₹)": 125.75, "Payment Mode / Bank": "Checking",
                "Category": "Credit Card Bill Settlement", "Transaction Type": "Card Bill Payment",
                "Submission Time Stamp": "2028-01-31 11:00:00", "Transaction ID": "payment-test-0001",
            }
            vault.write_text(json.dumps(payment) + "\n", encoding="utf-8")
            self.assertEqual(ingest_from_file(vault)[0]["Billing Cycle"], "2028-02")
            self.assertEqual(load_transactions(target, vault), [])
            rows = load_bill_payments(target, vault)
            self.assertEqual(rows[0][:5], ["2028-02", "Personal Card", "2028-01-30", 125.75, "Checking"])
            config = get_default_config()
            config["credit_cards"] = [{"name": "Personal Card"}]
            generate_populated_tracker(target, config=config, transactions=[], bill_payments=rows)
            self.assertEqual(load_bill_payments(target, vault), rows)
            imported = ingest_from_file(target)
            self.assertEqual(len(imported), 1)
            self.assertEqual(imported[0]["Billing Cycle"], payment["Billing Cycle"])
            self.assertEqual(imported[0]["Destination Card"], payment["Destination Card"])
            self.assertEqual(imported[0]["Transaction ID"], payment["Transaction ID"])
            self.assertEqual(imported[0]["Transaction Type"], "Card Bill Payment")
            self.assertEqual(extract_transactions_from_workbook(target), [])
            with self.assertRaises(ValueError):
                generate_blank_tracker(target, config=config)

    def test_xlsx_import_cli_merges_bills_and_can_be_repeated(self):
        cfg = get_default_config()
        cfg["budget_categories"] = [{"name": "Dining", "monthly_budget": 100}]
        cfg["payment_sources"] = ["Personal Card", "Checking"]
        cfg["account_types"] = {"Personal Card": "Credit", "Checking": "Bank Account"}
        cfg["credit_cards"] = [{"name": "Personal Card"}]
        expense = [
            "2028-01-02 12:00:00", "2028-01-02", 25, "Dining", "Personal Card",
            None, None, "2028-01", "expense-test-000001", "Expense", None,
        ]
        partial = [
            "2028-02", "Personal Card", "2028-01-29", 10, "Checking", None,
            "Partial", "2028-01-29 12:00:00", "payment-test-000001", "||",
        ]
        bill = [
            "2028-02", "Personal Card", "2028-01-30", 15, "Checking", None,
            "Paid", "2028-01-30 12:00:00", "payment-test-000002", "|2028-02|",
        ]
        ingester = Path(__file__).resolve().parents[1] / "ingest_past_transactions.py"
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            target = root / "Expenso_Master_Tracker.xlsx"
            incoming = root / "incoming.xlsx"
            generate_populated_tracker(target, config=cfg, transactions=[], bill_payments=[])
            reference = load_workbook_configuration(target)
            generate_populated_tracker(incoming, config=cfg, transactions=[expense], bill_payments=[partial,bill])
            for _ in range(2):
                result = subprocess.run(
                    [sys.executable, str(ingester), "--file", incoming.name, "--apply"],
                    cwd=root, capture_output=True, text=True,
                )
                self.assertEqual(result.returncode, 0, result.stderr)
                rows = extract_transactions_from_workbook(target)
                self.assertEqual(len(rows), 1)
                self.assertEqual(rows[0][8], expense[8])
                self.assertEqual(load_bill_payments(target), [partial, bill])
                actual = load_workbook_configuration(target)
                self.assertEqual(actual.pop("annual_notes"), {**reference["annual_notes"], 2028: "Transaction ledger"})
                self.assertEqual(actual, {key: value for key, value in reference.items() if key != "annual_notes"})

    def test_default_cli_rebuild_uses_existing_workbook_configuration(self):
        config = get_default_config()
        config["budget_categories"] = [{"name": "Dining", "monthly_budget": 125}]
        config["payment_sources"] = ["Checking", "Personal Card"]
        config["account_types"] = {"Checking": "Bank Account", "Personal Card": "Credit"}
        config["credit_cards"] = [{
            "name": "Personal Card", "credit_limit": 2500,
            "statement_day": 7, "due_day": 26, "preferred_strategy": "single_payment",
        }]
        config["timeline"]["active_year"] = 2028
        config["historical_data"] = [{
            "month_name": "January 2028", "month_code": "2028-01",
            "budget": 125, "spend": 48, "notes": "Historical data",
        }]
        rows = [["2028-02-01 08:00:00", "2028-02-01", 10, "Dining", "Checking", None, None, "2028-02"]]
        generator = Path(__file__).resolve().parents[1] / "generate_tracker.py"
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            tracker = root / "Expenso_Master_Tracker.xlsx"
            (root / "expenso_config.json").write_text('{"budget_categories": [], "credit_cards": []}', encoding="utf-8")
            generate_populated_tracker(tracker, config=config, transactions=rows, bill_payments=[])
            original = load_workbook_configuration(tracker)
            original_rows = extract_transactions_from_workbook(tracker)
            subprocess.run(
                [sys.executable, str(generator)], cwd=root, capture_output=True, text=True, check=True,
            )
            self.assertEqual(load_workbook_configuration(tracker), original)
            self.assertEqual(extract_transactions_from_workbook(tracker), original_rows)
            self.assertEqual(len(list((root / "data" / "archive_backups").glob("*.xlsx"))), 1)
            override = root / "patch.json"
            override.write_text('{"budget_categories":[{"name":"Dining","monthly_budget":130}]}', encoding="utf-8")
            subprocess.run(
                [sys.executable, str(generator), "--config", str(override)],
                cwd=root, capture_output=True, text=True, check=True,
            )
            updated = load_workbook_configuration(tracker)
            self.assertEqual(updated["budget_categories"][0]["monthly_budget"], 130)
            self.assertEqual(updated["credit_cards"], original["credit_cards"])
            self.assertEqual(updated["historical_data"], original["historical_data"])
            self.assertEqual(extract_transactions_from_workbook(tracker), original_rows)

    def test_card_activity_attributes_split_payments_without_extra_expenses(self):
        card = {"name": "Demo card"}
        purchases = [
            ["2028-01-02", "2028-01-02", 3000, "Food", card["name"], "Older", None, "2028-01"],
            ["2028-01-04", "2028-01-04", 2000, "Fuel", card["name"], "Newer", None, "2028-01"],
        ]
        bills = [
            ["2028-01", card["name"], "2028-01-05", 2000, "SBI", None, "Partial", None, "demo-1", "||"],
            ["2028-01", card["name"], "2028-01-06", 3000, "HDFC", None, "Paid", None, "demo-2", "|2028-01|"],
        ]
        oldest = card_transaction_view(purchases, bills, [card])[-1]
        self.assertEqual(oldest[4:8], [3000, 3000, 0, "SBI (2000.00) · HDFC (1000.00)"])
        cfg = get_default_config()
        cfg["credit_cards"] = [card]
        workbook = build_tracker_workbook(cfg, purchases, bills)
        self.assertEqual(workbook["Raw_Expenses"].max_row, 3)
        self.assertEqual(workbook["Credit Card Transactions"]["H2"].value, "HDFC (2000.00)")
        self.assertTrue(workbook["Raw_Expenses"].column_dimensions["I"].hidden)
        self.assertTrue(workbook["Card_Bill_Payments"].column_dimensions["J"].hidden)
        self.assertNotIn("Card_Bill_Payments", workbook["Dashboard"]["A6"].value)
        self.assertIn("SUMIF(Card_Bill_Payments!", workbook["Credit_Cards"]["C6"].value)

    def test_variable_budget_and_year_use_actual_ranges(self):
        config = get_default_config()
        config["budget_categories"] = [{"name": "Dining", "monthly_budget": 75}]
        config["timeline"]["active_year"] = 2028
        book = build_tracker_workbook(config)
        self.assertIn("$B$3", book["Dashboard"]["H11"].value)
        self.assertIn("2028-01", book["Dashboard"]["I11"].value)
        self.assertIn("Settlement", book["Dashboard"]["A6"].value)
        for chart in book["Visual_Charts"]._charts:
            self.assertEqual(chart.anchor.to.col - chart.anchor._from.col, 10)
            self.assertEqual(chart.anchor.to.row - chart.anchor._from.row, 18)


if __name__ == "__main__":
    unittest.main()
