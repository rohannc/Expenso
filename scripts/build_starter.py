"""Build and audit the public starter from an explicitly supplied design workbook."""

from calendar import month_name
from copy import deepcopy
from pathlib import Path
import argparse
import re
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from tracker_workbook import (
    AVERAGE_DATE_FORMULA, AVERAGE_DATE_LABEL, AVERAGE_END_CRITERION, AVERAGE_MONTH_COUNT_FORMULA,
    AVERAGE_MONTHS_LABEL, AVERAGE_NOT_STARTED, BUDGET_LEFT_DISPLAY_FORMAT, CASH, CURRENT_MONTH_FORMULA,
    SHEETS, STARTER, TOTAL_BUDGET_LEFT_LABEL, archive, configure_budget_left, configure_live_average,
    expand_dashboard, get_cell, indexed_rows,
    move_row, part, q, resize_table, set_cell, split_address, trend_categories, write_cell,
)


def line(row, columns, labels):
    return dict(zip((f"{col}{row}" for col in columns), labels.split("|")))


LEDGER_HEADERS = {
    "All Expenses": "Date|Amount|Category|Payment Account|Account Type|Description|Recorded At|Transaction ID|Spending For",
    "Credit Transactions": "Purchase Date|Credit Card|Category|Description|Purchase Amount|Paid Amount|Remaining|Paid Via Bank|Spending For|Transaction ID",
    "Credit Cards": "Credit Card|Credit Limit|Outstanding|Available Limit|Utilization|CIBIL Status|30% Threshold|15% Target|Statement Day|Due Day|Next Bill Payment Date|Payment Strategy|Personal Outstanding|Others Outstanding|Utilization Bar",
    "Card Bill Payments": "Due Cycle|Credit Card|Statement Through|Paid On|Amount|Paid From|Status|Recorded At|Transaction ID|Covered Due Cycles",
}
STATIC = {
    "Dashboard": {
        "A2": "Expenso Dashboard", "A4": "Reporting Month :", "A11": "Spending By Category",
        "H11": "Expense Spending By Account", "A26": "Category Detail", "H26": "Account Activity",
        **line(6, "ACHJ", "Spending|Monthly Budget|Budget Remaining|Personal Purchases"),
        **line(27, "ABCDEHIJK", "Category|Budget|Spent|Remaining|Used|Account|Spent|Share|Purchases"),
    },
    "Trends": {
        "A2": "Spending Trends", "A3": "Change the reporting year below to update the charts and spending tables.",
        "B8": "Budget Vs. Actual", "J8": "Budget Remaining", "E23": "Monthly Summary",
        "E38": "Imported totals take precedence in the summary. Category totals use recorded expenses.",
        "A40": "Category Spending By Month", "A52": "Total Spending",
        **line(24, "EFGHIJKP", "Month|Budget|Actual|Remaining|Used|Records|Spending Source|Month"),
        **line(41, "ABCDEFGHIJKLMNO", "Category|Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec|Year Total|Monthly Avg"),
    },
    "Settings": {
        "A2": "Settings", "A3": "Edit categories, budgets, payment accounts and preferences here.",
        **line(5, "ADFIL", "Category And Budget|Credit Accounts|Debit Accounts|Preferences|Imported Monthly Totals"),
        **line(6, "ABDFGIJLMNO", "Category|Monthly Budget|Payment Account|Payment Account|Account Kind|Preference|Value|Month|Budget|Actual Spend|Original Note"),
        **{f"I{row}": label for row, label in enumerate(
            ("Base Currency", "Currency Symbol", "Currency Format", "Currency Preview", "Locale", "Current Calendar Year",
             "Current Month Code", "Current Month Name", "Tracking Mode", "Tracker Time Zone", "Current Month", "Tracking Start Month"), 7)},
        **{f"R{row}": name for row, name in enumerate(month_name[1:], 12)},
        "S27": "Category Average Start",
        "S28": AVERAGE_MONTHS_LABEL, "S29": "Monthly Average Title Row",
        "S30": "Category Comparison Rows", "S31": "Budget Comparison Chart Row",
        "S32": "Budget And Average Chart Scale",
        "S33": AVERAGE_DATE_LABEL,
        "AY1": "Average Monthly Spend",
        "J7": "INR (₹)", "J8": "₹", "J9": "Indian", "J10": 123456.78, "J11": "en-IN",
        "J15": "Pure Expense Tracking", "J16": "Asia/Kolkata", "F7": CASH, "G7": "Wallet",
    },
}
for name, subtitle in {
    "All Expenses": "Original expenses, including card purchases. Sort newest first by Date, then Recorded At.",
    "Credit Transactions": "Track credit purchases and the bank used to pay them. The original purchases are in All Expenses.",
    "Credit Cards": "Outstanding balances, credit limits and billing dates.",
    "Card Bill Payments": "Record the statement cutoff, the payment date and the bank that paid the bill.",
}.items():
    STATIC[name] = {"A2": name, "A3": subtitle, **line(5, "ABCDEFGHIJKLMNO", LEDGER_HEADERS[name])}
FIXED_PARTS = {
    "[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels",
    "xl/styles.xml", "xl/theme/theme1.xml", "xl/drawings/_rels/drawing4.xml.rels",
    *(f"xl/worksheets/sheet{number}.xml" for number in range(1, 8)),
    *(f"xl/worksheets/_rels/sheet{number}.xml.rels" for number in range(1, 8)),
    *(f"xl/drawings/drawing{number}.xml" for number in range(1, 8)),
    *(f"xl/tables/table{number}.xml" for number in range(1, 10)),
    "xl/charts/chart1.xml", "xl/charts/chart2.xml",
}

FORMULA_STRINGS = {
    "Amount", "Category", "Caution (15–30%)", "Date", "Description", "Enter a reporting month above",
    "Enter a reporting month such as November 2026", "Expenses · ", "High risk (>30%)", "Imported + ledger",
    "Imported summary", "Ledger", "Monthly Expenses", "Monthly spending, budget and account activity",
    "No Account Activity", "No Categories Configured", "No Expenses Recorded", "No account activity",
    "No entries", "No expenses recorded", "No expenses recorded for ", "No spends", "Optimal (≤15%)",
    "Monthly Average vs Budget", "Budget vs Average Spend", "Monthly Budget", "Avg. Spend", "Avg. Left",
    "Budget Used", "Average Spend", "From ", "Through ", " Completed Month", "s", "−",
    TOTAL_BUDGET_LEFT_LABEL, BUDGET_LEFT_DISPLAY_FORMAT,
    "No categories configured", "No completed months", AVERAGE_NOT_STARTED, "dd mmm yyyy", " Month", " Included",
    "Other Accounts (", "Other Categories (", "Paid", "Partial", "Payment Account", "Select A Reporting Month",
    "The selected month exceeds the prepared Dashboard rows. Full records are in All Expenses.",
    "Two-Part Payment", "Unspecified", "mmm", "mmmm yyyy", "yyyy-mm", "<>For Someone Else", "For Someone Else",
    "", " ", ")", "*", ". Edit the reporting month below to switch months.", "0000",
    "<", ">", ">0", ">=", "=", "?", "~", "~*", "~?", "~~", "█", "Enter a reporting month such as ",
}


def formula_allowed(sheet, addr):
    col, row = split_address(addr)
    if sheet == "Dashboard":
        return row >= 12 or addr in {"A3", "A7", "C7", "H7", "J7"}
    if sheet == "Trends":
        return (25 <= row <= 36 or 42 <= row <= 52) and col != "A"
    if sheet == "Settings":
        return col in {"R", "T", "U", "V", "W", "X", "Y", "Z"} or len(col) == 2 or addr in {"J12", "J13", "J14", "J17"}
    return sheet == "Credit Cards" and row == 6 and col in "CDEFGHKMNO"


def take_design(source, name):
    sheet = ET.fromstring(source.read(part(name)))
    for tag in ("customSheetViews", "extLst", "hyperlinks"):
        node = sheet.find(q(tag))
        if node is not None:
            sheet.remove(node)
    for attribute in list(sheet.attrib):
        if attribute.endswith("}Ignorable"):
            del sheet.attrib[attribute]
    rows = indexed_rows(sheet)
    for node in rows.values():
        number = int(node.get("r"))
        card_footer = name == "Credit Cards" and number > 6 and any(
            cell.get("r") == f"B{number}" and (cell.findtext(q("f")) or "").startswith("SUM(") for cell in node)
        for cell in node:
            addr = cell.get("r")
            f = cell.find(q("f"))
            value = "Portfolio total" if card_footer and addr == f"A{number}" else STATIC[name].get(addr)
            if f is None or value is not None or not formula_allowed(name, addr):
                write_cell(cell, value)
            else:
                literals = set(re.findall(r'"([^"]*)"', f.text or ""))
                if literals - FORMULA_STRINGS:
                    raise ValueError(f"Unrecognized formula literal at {name}!{addr}.")
                cell.attrib.pop("t", None)
                for cached in list(cell):
                    if cached is not f:
                        cell.remove(cached)
    for addr, value in STATIC[name].items():
        style = 59 if name == "Settings" and addr == "I18" else None
        set_cell(rows, addr, value, style=style)
    return sheet


def card_template(sheet):
    rows = indexed_rows(sheet)
    for col in "CDEFGHKMNO":
        cell = get_cell(rows, f"{col}6")
        formula = cell.findtext(q("f"))
        if not formula.startswith('IF($A6="","",'):
            write_cell(cell, formula=f'IF($A6="","",{formula})')
    region = sheet.find(q("sheetData"))
    anchor = list(region).index(rows[6]) + 1
    footer = next(number for number, row in rows.items() if number > 6 and
                  row.findtext(f'{q("c")}[@r="A{number}"]/{q("is")}/{q("t")}') == "Portfolio total")
    spacer, total = deepcopy(rows[footer - 1]), deepcopy(rows[footer])
    for number, row in rows.items():
        if 7 <= number <= footer:
            region.remove(row)
    move_row(spacer, 7)
    move_row(total, 8)
    region.insert(anchor, spacer)
    region.insert(anchor + 1, total)
    for col in "BCDGHMN":
        set_cell({8: total}, f"{col}8", 0, formula=f"SUM({col}6:{col}6)")
    set_cell({8: total}, "E8", 0, formula="IFERROR(MAX(0,C8)/B8,0)")
    sheet.find(f'{q("dataValidations")}/{q("dataValidation")}').set("sqref", "L6")


def strip_package(parts):
    for path, predicate in (
        ("[Content_Types].xml", lambda node: node.get("PartName") in ("/xl/metadata", "/docProps/core.xml", "/xl/sharedStrings.xml")),
        ("_rels/.rels", lambda node: node.get("Target") == "docProps/core.xml"),
        ("xl/_rels/workbook.xml.rels", lambda node: node.get("Target") in ("metadata", "sharedStrings.xml")),
    ):
        root = ET.fromstring(parts[path])
        for node in list(root):
            if predicate(node):
                root.remove(node)
        parts[path] = root
    book = ET.fromstring(parts["xl/workbook.xml"])
    for tag in ("extLst", "customWorkbookViews"):
        node = book.find(q(tag))
        if node is not None:
            book.remove(node)
    names = book.find(q("definedNames"))
    for node in list(names):
        if node.get("name") not in {"DashboardExpenseCount", "DashboardCategoryCount", "DashboardExpenseStart", "DashboardAccountCount"}:
            names.remove(node)
    book.find(q("calcPr")).attrib.update(
        calcMode="autoNoTable", fullCalcOnLoad="1", forceFullCalc="1",
        iterate="1", iterateCount="100", iterateDelta="0.001",
    )
    parts["xl/workbook.xml"] = book
    for path in ("xl/charts/chart1.xml", "xl/charts/chart2.xml"):
        chart = ET.fromstring(parts[path])
        for parent in chart.iter():
            for child in list(parent):
                if child.tag.split("}")[-1] in ("numCache", "strCache", "multiLvlStrCache", "externalData", "extLst"):
                    parent.remove(child)
        parts[path] = chart


def check_design_layout(source):
    message = "Use a design copy of the current Expenso starter with its sheets and charts intact."
    if not FIXED_PARTS.issubset(source.namelist()):
        raise ValueError(message)
    book = ET.fromstring(source.read("xl/workbook.xml"))
    relationships = ET.fromstring(source.read("xl/_rels/workbook.xml.rels"))
    targets = {link.get("Id"): link.get("Target") for link in relationships}
    relationship_id = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    sheets = {}
    for tab in book.findall(f'{q("sheets")}/{q("sheet")}'):
        target = targets.get(tab.get(relationship_id)) or ""
        sheets[tab.get("name")] = target.lstrip("/") if target.startswith("/") else "xl/" + target
    if sheets != {name: part(name) for name in SHEETS}:
        raise ValueError(message)


def build_starter(design):
    with ZipFile(design) as source:
        check_design_layout(source)
        parts = {name: source.read(name) for name in sorted(FIXED_PARTS)}
        sheets = {name: take_design(source, name) for name in SHEETS}
    strip_package(parts)
    dashboard, settings, trends = (sheets[name] for name in ("Dashboard", "Settings", "Trends"))
    settings_rows = indexed_rows(settings)
    if get_cell(settings_rows, "R29") is None:
        raise ValueError("Use a design copy with the Dashboard monthly average section.")
    f = get_cell(settings_rows, "R2").findtext(q("f"))
    f = f.replace("$R$25>=2026", "$R$25>=1901").replace("DATE(2026,11,1)", 'IF(ISNUMBER($J$18),$J$18,DATE(1901,1,1))')
    set_cell(settings_rows, "R2", formula=f)
    set_cell(settings_rows, "J18", style=53)
    set_cell(settings_rows, "R27", formula='IF($J$18="",$J$17,$J$18)')
    configure_live_average(dashboard, settings)
    parts["xl/styles.xml"] = ET.fromstring(parts["xl/styles.xml"])
    configure_budget_left(dashboard, parts["xl/styles.xml"])
    dashboard_rows = indexed_rows(dashboard)
    set_cell(dashboard_rows, "G4", formula="Settings!$J$14")
    message = get_cell(dashboard_rows, "A3").findtext(q("f"))
    message = message.replace('"Enter a reporting month such as November 2026"', '"Enter a reporting month such as "&Settings!$J$14')
    set_cell(dashboard_rows, "A3", formula=message)
    set_cell(indexed_rows(trends), "A4", formula="Settings!$J$12")
    expand_dashboard(dashboard, settings, [])
    trend_categories(trends, 0)
    card_template(sheets["Credit Cards"])
    for index, ref in enumerate(("A5:I6", "A5:J6", "A5:O6", "A5:J6", "A6:B7", "D6:D7", "F6:G7", "I6:J18", "L6:O7"), 1):
        resize_table(parts, index, ref)
    parts.update({part(name): sheet for name, sheet in sheets.items()})
    return archive(parts)


def verify_starter(path):
    with ZipFile(path) as workbook:
        if set(workbook.namelist()) != FIXED_PARTS or len(workbook.namelist()) != len(FIXED_PARTS) or workbook.testzip():
            raise ValueError("The starter contains unexpected package parts.")
        book = ET.fromstring(workbook.read("xl/workbook.xml"))
        if [sheet.get("name") for sheet in book.find(q("sheets"))] != list(SHEETS):
            raise ValueError("Unexpected starter tab order.")
        for name in SHEETS:
            sheet = ET.fromstring(workbook.read(part(name)))
            if name == "Dashboard":
                rows = indexed_rows(sheet)
                for address in ("I28", "L28"):
                    cell = get_cell(rows, address)
                    if cell is None or TOTAL_BUDGET_LEFT_LABEL not in (cell.findtext(q("f")) or ""):
                        raise ValueError(f"The starter is missing Total Budget Left at Dashboard!{address}.")
            if name == "Settings":
                rows = indexed_rows(sheet)
                for address, fragment in {
                    "R27": "$J$18", "R29": "$R$7", "AY2": AVERAGE_END_CRITERION, "AY3001": AVERAGE_END_CRITERION,
                }.items():
                    cell = get_cell(rows, address)
                    if cell is None or fragment not in (cell.findtext(q("f")) or ""):
                        raise ValueError(f"The starter is missing the monthly average formula at Settings!{address}.")
                for address, formula in {
                    "J17": CURRENT_MONTH_FORMULA, "R28": AVERAGE_MONTH_COUNT_FORMULA, "R33": AVERAGE_DATE_FORMULA,
                }.items():
                    cell = get_cell(rows, address)
                    if cell is None or cell.findtext(q("f")) != formula:
                        raise ValueError(f"The starter is missing the live date formula at Settings!{address}.")
            expected = dict(STATIC[name])
            if name == "Credit Cards":
                expected["A8"] = "Portfolio total"
            elif name == "Trends":
                expected["A54"] = expected.pop("A52")
            actual = {}
            for cell in sheet.iter(q("c")):
                addr = cell.get("r")
                formula = cell.find(q("f"))
                value = cell.findtext(q("v"))
                text = cell.findtext(f'{q("is")}/{q("t")}')
                if formula is not None:
                    literals = set(re.findall(r'"([^"]*)"', formula.text or ""))
                    if literals - FORMULA_STRINGS or (value not in (None, "", "0", "No Account Activity")):
                        raise ValueError(f"Unexpected formula content or cache at {name}!{addr}.")
                elif value is not None or text is not None:
                    actual[addr] = text if text is not None else float(value)
            if actual != expected:
                raise ValueError(f"Unexpected stored inputs in public tab {name}.")
        for name in ("xl/charts/chart1.xml", "xl/charts/chart2.xml"):
            allowed = {"Budget", "Actual", "Remaining", *(f"Trends!${col}$25:${col}$36" for col in "PFGH")}
            for node in ET.fromstring(workbook.read(name)).iter():
                if (node.tag.split("}")[-1] in {"numCache", "strCache", "multiLvlStrCache"}
                    or (node.text and node.text.strip() and node.text not in allowed)):
                    raise ValueError("Public charts must rebuild their data from the empty workbook.")
        for name in workbook.namelist():
            if name.endswith(".rels") and any(
                node.get("TargetMode") == "External" for node in ET.fromstring(workbook.read(name))
            ):
                raise ValueError("The public starter cannot contain external workbook relationships.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("design", type=Path, nargs="?")
    parser.add_argument("--check", action="store_true", help="Audit the public starter without reading a design workbook.")
    args = parser.parse_args()
    if args.check:
        verify_starter(STARTER)
    elif args.design:
        STARTER.parent.mkdir(exist_ok=True)
        staged = STARTER.with_suffix(".tmp")
        try:
            staged.write_bytes(build_starter(args.design))
            verify_starter(staged)
            staged.replace(STARTER)
        except (BadZipFile, ValueError, OSError, ET.ParseError) as error:
            parser.error(str(error))
        finally:
            staged.unlink(missing_ok=True)
    else:
        parser.error("Provide a design workbook or use --check.")
    print("Verified public seven-tab starter.")


if __name__ == "__main__":
    main()
