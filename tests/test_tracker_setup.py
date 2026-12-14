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
from build_starter import FIXED_PARTS, check_design_layout, verify_starter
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

    def test_design_copy_requires_the_starter_parts_and_sheet_mapping(self):
        book_part = "xl/workbook.xml"
        links_part = "xl/_rels/workbook.xml.rels"
        changed = BytesIO()
        with ZipFile(STARTER) as original:
            check_design_layout(original)
            links = ET.fromstring(original.read(links_part))
            worksheet = next(link for link in links if link.get("Type", "").endswith("/worksheet"))
            worksheet.set("Target", "worksheets/sheet8.xml")
            with ZipFile(changed, "w") as fake:
                for part_name in FIXED_PARTS - {book_part, links_part}:
                    fake.writestr(part_name, b"")
                fake.writestr(book_part, original.read(book_part))
                fake.writestr(links_part, ET.tostring(links))
        incomplete = BytesIO()
        with ZipFile(incomplete, "w") as empty:
            empty.writestr(book_part, b"")
        for source in (changed, incomplete):
            with ZipFile(source) as workbook, self.assertRaisesRegex(ValueError, "design copy of the current Expenso starter"):
                check_design_layout(workbook)

    def test_cash_only_and_extended_card_setup(self):
        original = hashlib.sha256(STARTER.read_bytes()).digest()
        for count in (1, 28):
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
                offset = max(0, count - 12)
                report_last = max(3091, 3027 + 2 * count + 9) + offset
                def setting_formula(address):
                    return settings.find(f'.//{q("c")}[@r="{address}"]/{q("f")}')
                self.assertIn("$J$18", setting_formula("R27").text)
                self.assertEqual(value(settings, "J18"), "45323")
                self.assertEqual(setting_formula("R33").text, "TODAY()")
                self.assertIn("$R$33", setting_formula("J17").text)
                self.assertTrue(setting_formula("R28").text.endswith("MONTH($R$27)+1)"))
                self.assertEqual(setting_formula("R29").text, f"{30 + offset}+$R$7")
                self.assertEqual(setting_formula("R8").text, "$R$31+$R$30+4")
                self.assertEqual(setting_formula("AV2").get("ref"), f"AV2:AV{report_last - 26 - offset}")
                self.assertIn(f"ROW()+{24 + offset}", setting_formula("AW2").text)
                for address in ("AY2", "AY3001"):
                    formula = setting_formula(address).text
                    self.assertIn('"<>For Someone Else"', formula)
                    self.assertIn('"<"&($R$33+1)', formula)
                for column, fragment in {"C": 'TEXT(Settings!$R$33,"dd mmm yyyy")',
                                         "H": '&" Included"'}.items():
                    formula = sheets["Dashboard"].find(f'.//{q("c")}[@r="{column}{28 + offset}"]/{q("f")}').text
                    self.assertIn(fragment, formula)
                for column, fragments in {
                    "H": ('"Avg. Left"', 'INDEX(Settings!$AB$2:$AB$3001'),
                    "I": ('"Total Budget Left"', 'ROUND(INDEX($H:$H,ROW())*Settings!$R$28,2)'),
                    "K": ('"Avg. Left"', 'TEXT(INDEX($H:$H,'),
                    "L": ('"Total Budget Left"', 'INDEX($I:$I,Settings!$R$29+2+'),
                }.items():
                    address = f"{column}{28 + offset}"
                    formula = sheets["Dashboard"].find(f'.//{q("c")}[@r="{address}"]/{q("f")}').text
                    for fragment in fragments:
                        self.assertIn(fragment, formula, address)
                total_rule = sheets["Dashboard"].find(
                    f'{q("conditionalFormatting")}[@sqref="K{28 + offset}:L{report_last}"]'
                )
                self.assertEqual(total_rule[0].findtext(q("formula")),
                                 f"AND(COUNT($L{28 + offset})=1,$L{28 + offset}<0)")
                styles = ET.fromstring(workbook.read("xl/styles.xml"))
                formats = {item.get("numFmtId"): item.get("formatCode") for item in styles.find(q("numFmts"))}
                cell_styles = styles.find(q("cellXfs"))
                amount = '"₹"#,##0.00'
                date = "dd mmm yyyy"
                timestamp = "dd mmm yyyy hh:mm:ss"
                expected_formats = {
                    "All Expenses": {"A6": date, "B6": amount, "G6": timestamp},
                    "Credit Transactions": {"A6": date, "E6": amount, "F6": amount, "G6": amount},
                    "Credit Cards": {"B6": amount, "G6": amount, "K6": date},
                    "Card Bill Payments": {"C6": date, "D6": date, "E6": amount, "H6": timestamp},
                    "Dashboard": {"A7": amount, **{f"{col}{28 + offset}": amount for col in "BHIL"}},
                    "Trends": {"G25": amount, "B42": amount},
                    "Settings": {"B7": amount, "J10": amount},
                }
                for name, cells in expected_formats.items():
                    for address, expected in cells.items():
                        cell = sheets[name].find(f'.//{q("c")}[@r="{address}"]')
                        style = cell_styles[int(cell.get("s", "0"))]
                        self.assertEqual(formats.get(style.get("numFmtId")), expected, (name, address))
                self.assertEqual(value(sheets["Dashboard"], "G4"), "February 2024")
                self.assertEqual(value(sheets["Trends"], "A4"), "2024")
                self.assertEqual(value(sheets["Dashboard"], "A7"), "0")
                last_visible = {"Dashboard": 12, "All Expenses": 9, "Credit Transactions": 9,
                                "Credit Cards": 15, "Card Bill Payments": 8, "Trends": 15, "Settings": 15}
                for name, last in last_visible.items():
                    hidden = set()
                    for col in sheets[name].findall(f'{q("cols")}/{q("col")}'):
                        if col.get("hidden") == "1":
                            hidden.update(range(int(col.get("min")), int(col.get("max")) + 1))
                    expected_hidden = set(range(last + 1, 27))
                    if name == "All Expenses":
                        expected_hidden.add(8)
                    self.assertEqual(hidden.intersection(range(1, 27)), expected_hidden, name)
                self.assertEqual(value(sheets["All Expenses"], "I5"), "Spending For")
                self.assertEqual(value(sheets["Credit Transactions"], "I5"), "Spending For")
                self.assertEqual(value(sheets["Dashboard"], "J6"), "Personal Purchases")
                filters = {"Dashboard": "A7", "Trends": "B42", "Settings": "R4"}
                for name, address in filters.items():
                    formula = sheets[name].find(f'.//{q("c")}[@r="{address}"]/{q("f")}').text
                    self.assertIn("'All Expenses'!$I:$I,\"<>For Someone Else\"", formula)
                formula = sheets["Settings"].find(f'.//{q("c")}[@r="AP2"]/{q("f")}').text
                self.assertIn("INDEX('All Expenses'!$I:$I,ROW()+4)<>\"For Someone Else\"", formula)
                for address, fragment in {"C6": "'Credit Transactions'!$G:$G", "N6": '"For Someone Else"', "O6": "REPT("}.items():
                    formula = sheets["Credit Cards"].find(f'.//{q("c")}[@r="{address}"]/{q("f")}').text
                    self.assertIn(fragment, formula)
                limit_rules = sheets["Credit Cards"].find(f'{q("conditionalFormatting")}[@sqref="D6:D1004"]')
                bands = [("$E6<=0.15", "FFE1F3E9"), ("$E6>0.15,$E6<=0.3", "FFFFF0D8"), ("$E6>0.3", "FFFCE5E9")]
                dxfs = styles.find(q("dxfs"))
                self.assertEqual(len(limit_rules), len(bands))
                for rule, (band, color) in zip(limit_rules, bands):
                    formula = rule.findtext(q("formula"))
                    self.assertTrue(formula.endswith(band + ")"))
                    self.assertIn('$A6<>"Portfolio total"', formula)
                    fill = dxfs[int(rule.get("dxfId"))].find(f'{q("fill")}/{q("patternFill")}/{q("bgColor")}')
                    self.assertEqual(fill.get("rgb"), color)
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
