import hashlib
import json
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from build_starter import verify_starter
from setup_tracker import save_new_workbook
from tracker_workbook import STARTER, SHEETS, generate_tracker, part, q, validate_config


def config(count=1):
    return {
        "preferences": {"start_month": "2024-02", "time_zone": "UTC"},
        "categories": [{"name": f"Test Category {index}", "budget": index * 100}
                       for index in range(1, count + 1)],
        "banks": ["Sample Bank"] if count > 1 else [],
        "cards": [{"name": f"Sample Card {index}", "limit": 10000, "statement_day": 20,
                   "due_day": 31, "strategy": "two_part"} for index in range(1, 6)] if count > 1 else [],
    }


def value(sheet, address):
    cell = sheet.find(f'.//{q("c")}[@r="{address}"]')
    if cell is None:
        return None
    return cell.findtext(f'{q("is")}/{q("t")}') or cell.findtext(q("v"))


class SetupTests(unittest.TestCase):
    def test_public_starter_is_sanitized(self):
        verify_starter(STARTER)

    def test_cash_only_and_extended_card_setup(self):
        original = hashlib.sha256(STARTER.read_bytes()).digest()
        for count in (1, 14):
            with self.subTest(count=count), ZipFile(BytesIO(generate_tracker(config(count)))) as workbook:
                self.assertIsNone(workbook.testzip())
                sheets = {name: ET.fromstring(workbook.read(part(name))) for name in SHEETS}
                for name in ("All Expenses", "Credit Transactions", "Card Bill Payments"):
                    for row in sheets[name].find(q("sheetData")):
                        if int(row.get("r")) >= 6:
                            self.assertTrue(all(len(cell) == 0 for cell in row))
                settings = sheets["Settings"]
                self.assertEqual(value(settings, "F7"), "💵 Cash")
                self.assertEqual(value(settings, "J16"), "UTC")
                self.assertIsNone(value(settings, "L7"))
                self.assertEqual(value(sheets["Dashboard"], "G4"), "February 2024")
                self.assertEqual(value(sheets["Trends"], "A4"), "2024")
                self.assertEqual(value(sheets["Dashboard"], "A7"), "0")
                self.assertEqual(value(sheets["Dashboard"], f"A{11 + count}"), f"Test Category {count}")
                self.assertEqual(value(sheets["Trends"], f"A{41 + count}"), f"Test Category {count}")
                self.assertEqual(value(sheets["Trends"], f"A{42 + max(12, count)}"), "Total Spending")
                if count > 1:
                    merges = {cell.get("ref") for cell in sheets["Dashboard"].find(q("mergeCells"))}
                    self.assertIn("B25:D25", merges)
                    self.assertIn("I25:K25", merges)
                    self.assertEqual(value(settings, "D7"), "💳 Sample Card 1")
                    self.assertEqual(value(settings, "F8"), "🏦 Sample Bank")
                    self.assertEqual(value(sheets["Credit Cards"], "A10"), "💳 Sample Card 5")
                    self.assertEqual(value(sheets["Credit Cards"], "A12"), "Portfolio total")
                else:
                    self.assertIsNone(value(sheets["Credit Cards"], "A6"))
                    self.assertEqual(value(sheets["Credit Cards"], "A8"), "Portfolio total")
        self.assertEqual(hashlib.sha256(STARTER.read_bytes()).digest(), original)

    def test_validation_rejects_duplicate_names_and_invalid_values(self):
        bad = config(14)
        bad["banks"].append("💳 sample card 1")
        with self.assertRaisesRegex(ValueError, "Duplicate"):
            validate_config(bad)
        bad = config(14)
        bad["cards"][0]["due_day"] = 32
        with self.assertRaisesRegex(ValueError, "Due day"):
            validate_config(bad)
        bad = config()
        bad["categories"][0]["budget"] = "10.123"
        with self.assertRaisesRegex(ValueError, "Monthly budget"):
            validate_config(bad)
        bad = config()
        bad["preferences"]["start_month"] = "2024-13"
        with self.assertRaisesRegex(ValueError, "tracking start month"):
            validate_config(bad)

    def test_cli_refuses_to_overwrite_files(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            inputs = root / "expenso_config.json"
            inputs.write_text(json.dumps(config()), encoding="utf-8")
            for name in ("Expenso_Master_Tracker.xlsx", "Expenso_Starter.xlsx"):
                with self.assertRaisesRegex(ValueError, "new filename"):
                    save_new_workbook(inputs, root / name)
            with self.assertRaisesRegex(ValueError, "must end in .xlsx"):
                save_new_workbook(inputs, root / "tracker.txt")
            output = root / "Expenso_New_Tracker.xlsx"
            output.write_bytes(b"original")
            with self.assertRaises(FileExistsError):
                save_new_workbook(inputs, output)
            self.assertEqual(output.read_bytes(), b"original")


if __name__ == "__main__":
    unittest.main()
