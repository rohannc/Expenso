"""Generate a new Expenso tracker from its public seven-tab starter."""

from calendar import month_name
from copy import deepcopy
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from io import BytesIO
from pathlib import Path
import re
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile


ROOT = Path(__file__).resolve().parents[1]
STARTER = ROOT / "templates" / "Expenso_Starter.xlsx"
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
ET.register_namespace("", NS)
ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
ET.register_namespace("c", "http://schemas.openxmlformats.org/drawingml/2006/chart")
ET.register_namespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
SHEETS = {
    "Dashboard": 1, "All Expenses": 2, "Credit Transactions": 3, "Credit Cards": 5,
    "Card Bill Payments": 6, "Trends": 4, "Settings": 7,
}
STRATEGIES = {"single_payment": "Single Due-Date Payment", "two_part": "Two-Part Payment"}
PERSONAL_SPEND_CRITERION = ',\'All Expenses\'!$I:$I,"<>For Someone Else"'
AVERAGE_DATE_FORMULA = "TODAY()"
CURRENT_MONTH_FORMULA = "DATE(YEAR($R$33),MONTH($R$33),1)"
AVERAGE_MONTH_COUNT_FORMULA = "IF($R$33<$R$27,0,12*(YEAR($J$17)-YEAR($R$27))+MONTH($J$17)-MONTH($R$27)+1)"
AVERAGE_END_CRITERION = '"<"&($R$33+1)'
AVERAGE_NOT_STARTED = "Tracking starts later"
AVERAGE_MONTHS_LABEL = "Months Included In Average"
AVERAGE_DATE_LABEL = "Average As Of Date"
TOTAL_BUDGET_LEFT_LABEL = "Total Budget Left"
BUDGET_LEFT_DISPLAY_FORMAT = "₹#,##0.00"
CASH = "💵 Cash"
MAX_CATEGORIES = 2995
MAX_ACCOUNTS = 14995
DASHBOARD_BASE_LAST_ROW = 3027
TIME_ZONES = {"Asia/Kolkata": timezone(timedelta(hours=5, minutes=30)), "UTC": timezone.utc}


def q(local):
    return f"{{{NS}}}{local}"


def serialize(element):
    return ET.tostring(element, encoding="utf-8", xml_declaration=True)


def part(sheet):
    return f"xl/worksheets/sheet{SHEETS[sheet]}.xml"


def split_address(address):
    column, row = re.fullmatch(r"([A-Z]+)(\d+)", address).groups()
    return column, int(row)


def column_number(column):
    result = 0
    for letter in column:
        result = result * 26 + ord(letter) - 64
    return result


def data(sheet):
    return sheet.find(q("sheetData"))


def indexed_rows(sheet):
    return {int(row.get("r")): row for row in data(sheet)}


def row_cell(row, column):
    address = column + row.get("r")
    for index, cell in enumerate(row):
        current, _ = split_address(cell.get("r"))
        if current == column:
            return cell
        if column_number(current) > column_number(column):
            cell = ET.Element(q("c"), {"r": address})
            row.insert(index, cell)
            return cell
    return ET.SubElement(row, q("c"), {"r": address})


def write_cell(cell, value=None, *, formula=None, style=None):
    address = cell.get("r")
    style = cell.get("s") if style is None else str(style)
    cell.clear()
    cell.set("r", address)
    if style is not None:
        cell.set("s", style)
    if formula is not None:
        ET.SubElement(cell, q("f")).text = formula
    if isinstance(value, str):
        if formula is None:
            cell.set("t", "inlineStr")
            ET.SubElement(ET.SubElement(cell, q("is")), q("t")).text = value
        else:
            cell.set("t", "str")
            ET.SubElement(cell, q("v")).text = value
    elif value is not None:
        ET.SubElement(cell, q("v")).text = str(value)


def set_cell(rows, address, value=None, *, formula=None, style=None):
    column, row = split_address(address)
    write_cell(row_cell(rows[row], column), value, formula=formula, style=style)


def get_cell(rows, address):
    column, row = split_address(address)
    return rows[row].find(f'{q("c")}[@r="{column}{row}"]')


def move_row(row, new_number):
    row.set("r", str(new_number))
    for cell in row:
        address = split_address(cell.get("r"))[0] + str(new_number)
        cell.set("r", address)
        formula = cell.find(q("f"))
        if formula is not None and formula.get("t") == "array":
            formula.set("ref", address)


def archive(parts):
    stream = BytesIO()
    with ZipFile(stream, "w", compression=ZIP_DEFLATED, compresslevel=6) as workbook:
        for name, content in parts.items():
            workbook.writestr(name, content if isinstance(content, bytes) else serialize(content))
    return stream.getvalue()


def resize_table(parts, index, ref):
    path = f"xl/tables/table{index}.xml"
    table = ET.fromstring(parts[path]) if isinstance(parts[path], bytes) else parts[path]
    table.set("ref", ref)
    for filter_node in table.findall(q("autoFilter")):
        filter_node.set("ref", ref)
    parts[path] = table


def clean_name(value):
    if not isinstance(value, str):
        raise ValueError("Enter a name for every category and account.")
    name = re.sub(r"^[🏦💳📱💵]\s*", "", value.strip()).strip()
    if not name or len(name.encode("utf-16-le")) // 2 > 77 or any(ord(ch) < 32 for ch in name):
        raise ValueError("Use names between 1 and 77 characters without line breaks.")
    return name


def money(value, minimum, label):
    try:
        amount = Decimal(str(value))
        if not amount.is_finite() or amount < minimum or amount > 999999999999 or amount != amount.quantize(Decimal(".01")):
            raise ValueError
    except (InvalidOperation, ValueError):
        raise ValueError(f"{label} must be a valid rupee amount with at most two decimal places.") from None
    return amount


def billing_day(value, label):
    if isinstance(value, bool) or not isinstance(value, int) or not 1 <= value <= 31:
        raise ValueError(f"{label} must be a whole number from 1 to 31.")
    return value


def current_month(zone="Asia/Kolkata"):
    return datetime.now(TIME_ZONES[zone]).strftime("%Y-%m")


def validate_config(payload):
    if not isinstance(payload, dict):
        raise ValueError("Setup requires a preferences object and lists of categories, banks, and cards.")
    prefs = payload.get("preferences", {})
    if not isinstance(prefs, dict):
        raise ValueError("Invalid preferences.")
    zone = prefs.get("time_zone", "Asia/Kolkata")
    if not isinstance(zone, str) or zone not in TIME_ZONES:
        raise ValueError("Choose Asia/Kolkata or UTC for the starter.")
    month = prefs.get("start_month") or current_month(zone)
    if not isinstance(month, str) or not re.fullmatch(r"\d{4}-\d{2}", month):
        raise ValueError("Enter a tracking start month in YYYY-MM format.")
    try:
        start = date.fromisoformat(month + "-01")
        if not 1901 <= start.year <= 9998:
            raise ValueError
    except ValueError:
        raise ValueError("Choose a valid tracking start month from 1901 through 9998.") from None

    groups = [payload.get(key, []) for key in ("categories", "banks", "cards")]
    if not all(isinstance(group, list) for group in groups):
        raise ValueError("Categories, banks, and cards must be lists.")
    categories, banks, cards = groups
    if not 1 <= len(categories) <= MAX_CATEGORIES:
        raise ValueError(f"Set up between 1 and {MAX_CATEGORIES} categories.")
    if len(banks) + 1 > MAX_ACCOUNTS or len(cards) > MAX_ACCOUNTS:
        raise ValueError("The account lists exceed the prepared Settings rows.")

    category_rows = []
    category_names = set()
    for category in categories:
        if not isinstance(category, dict):
            raise ValueError("Each category needs a name and a monthly budget.")
        label = category.get("name")
        key = clean_name(label).casefold()
        if key in category_names:
            raise ValueError(f"Duplicate category: {label}.")
        category_names.add(key)
        category_rows.append((label.strip(), money(category.get("budget"), 0, "Monthly budget")))

    account_names = {"cash"}

    def account_name(value, icon):
        name = clean_name(value)
        if name.casefold() in account_names:
            raise ValueError(f"Duplicate or reserved payment account: {name}.")
        account_names.add(name.casefold())
        return f"{icon} {name}"

    bank_rows = [account_name(bank, "🏦") for bank in banks]
    card_rows = []
    for card in cards:
        if not isinstance(card, dict):
            raise ValueError("Each card needs its limit, billing days, and payment strategy.")
        strategy = card.get("strategy")
        if not isinstance(strategy, str) or strategy not in STRATEGIES:
            raise ValueError("Choose a supported card payment strategy.")
        card_rows.append((
            account_name(card.get("name"), "💳"), money(card.get("limit"), Decimal(".01"), "Credit limit"),
            billing_day(card.get("statement_day"), "Statement day"),
            billing_day(card.get("due_day"), "Due day"), STRATEGIES[strategy],
        ))
    return start, zone, category_rows, bank_rows, card_rows


def dashboard_month(start):
    return f"{month_name[start.month]} {start.year}"


def excel_day(value):
    return (value - date(1899, 12, 30)).days


def configure_live_average(dashboard, settings):
    """Keep the comparison current with the workbook's local date."""
    rows = indexed_rows(settings)
    set_cell(rows, "R33", formula=AVERAGE_DATE_FORMULA, style=get_cell(rows, "R27").get("s"))
    set_cell(rows, "J17", formula=CURRENT_MONTH_FORMULA)
    set_cell(rows, "R28", formula=AVERAGE_MONTH_COUNT_FORMULA)
    set_cell(rows, "S28", AVERAGE_MONTHS_LABEL)
    set_cell(rows, "S33", AVERAGE_DATE_LABEL, style=get_cell(rows, "S28").get("s"))
    for cell in settings.iter(q("c")):
        if cell.get("r").startswith("AY") and (formula := cell.find(q("f"))) is not None:
            formula.text = formula.text.replace('"<"&$J$17', AVERAGE_END_CRITERION)

    replacements = (
        ('"No completed months"', f'"{AVERAGE_NOT_STARTED}"'),
        ('TEXT(EDATE(Settings!$J$17,-1),"mmmm yyyy")', 'TEXT(Settings!$R$33,"dd mmm yyyy")'),
        ('&" Completed Month"&IF(Settings!$R$28=1,"","s")', '&" Month"&IF(Settings!$R$28=1,"","s")&" Included"'),
    )
    for formula in dashboard.iter():
        if formula.tag in (q("f"), q("formula")) and formula.text:
            for before, after in replacements:
                formula.text = formula.text.replace(before, after)


def configure_budget_left(dashboard, styles):
    """Extend the average table and its chart within the existing dashboard columns."""
    rows = indexed_rows(dashboard)
    first = next(number for number, row in rows.items() if any(
        label in (row.findtext(f'{q("c")}[@r="I{number}"]/{q("f")}') or "")
        for label in ("Avg. Left", TOTAL_BUDGET_LEFT_LABEL)
    ))
    if TOTAL_BUDGET_LEFT_LABEL in get_cell(rows, f"I{first}").findtext(q("f")):
        return

    currency = get_cell(rows, f"I{first}").get("s")
    formats = styles.find(q("cellXfs"))
    mixed_style = deepcopy(formats[int(get_cell(rows, f"H{first}").get("s"))])
    mixed_style.set("numFmtId", formats[int(currency)].get("numFmtId"))
    mixed_style.set("applyNumberFormat", "1")
    chart_bars_and_currency = str(len(formats))
    formats.append(mixed_style)
    chart_average_style = deepcopy(formats[int(get_cell(rows, f"K{first}").get("s"))])
    chart_average_style.find(q("alignment")).set("horizontal", "right")
    chart_average_style.set("applyAlignment", "1")
    right_aligned = str(len(formats))
    formats.append(chart_average_style)
    formats.set("count", str(len(formats)))

    for number in range(first, max(rows) + 1):
        h, i, k, l = (get_cell(rows, f"{col}{number}") for col in "HIKL")
        left = i.find(q("f"))
        role, index = re.search(r"(Settings!\$AV\d+).*?(Settings!\$AW\d+)", left.text).groups()
        visible = f"AND({index}<=Settings!$R$26,Settings!$R$28>0)"
        table_row = f"Settings!$R$29+2+{index}"
        average = f"INDEX(Settings!$AB$2:$AB$3001,{index})-INDEX(Settings!$AY$2:$AY$3001,{index})"
        # The unrounded monthly remainder times the month count equals budget less actual spending.
        total = "ROUND(INDEX($H:$H,ROW())*Settings!$R$28,2)"
        h_formula = h.find(q("f"))
        chart_start = f'IF({role}=10,"Average Spend"'
        h_formula.text = h_formula.text.replace(
            chart_start, f'IF({role}=7,"Avg. Left",IF({role}=8,IF({visible},{average},""),{chart_start}', 1
        ) + "))"
        h.set("s", chart_bars_and_currency)
        left.text = left.text.replace(f'"Avg. Left",IF({role}=8,IF({visible},{average},"")',
                                     f'"{TOTAL_BUDGET_LEFT_LABEL}",IF({role}=8,IF({visible},{total},"")', 1)
        k_formula = k.find(q("f"))
        # Keep the account purchase counts in this column numeric with their existing format.
        k_formula.text = k_formula.text.removesuffix('"")') + (
            f'IF({role}=10,"Avg. Left",IF(AND({role}=11,{visible}),'
            f'TEXT(INDEX($H:$H,{table_row}),"{BUDGET_LEFT_DISPLAY_FORMAT}"),"")))'
        )
        k.set("s", right_aligned)
        l.set("s", currency)
        ET.SubElement(l, q("f"), {"t": "array", "ref": l.get("r")}).text = (
            f'IF({role}=10,"{TOTAL_BUDGET_LEFT_LABEL}",IF(AND({role}=11,{visible}),'
            f'INDEX($I:$I,{table_row}),""))'
        )

    for col in dashboard.find(q("cols")):
        if col.get("min") in {"9", "12"}:
            col.set("width", "17")
    rules = dashboard.findall(q("conditionalFormatting"))
    last = max(rows)
    overspend = next(entry[0] for entry in rules if entry.get("sqref") == f"I{first}:I{last}")
    priority = max(int(rule.get("priority")) for entry in rules for rule in entry) + 1
    position = list(dashboard).index(rules[-1]) + 1
    for offset, (area, expression) in enumerate((
        (f"H{first}:H{last}", f"AND(COUNT($C{first},$D{first},$H{first})=3,$H{first}<0)"),
        (f"K{first}:L{last}", f"AND(COUNT($L{first})=1,$L{first}<0)"),
    )):
        entry = ET.Element(q("conditionalFormatting"), {"sqref": area})
        rule = ET.SubElement(entry, q("cfRule"), {"type": "expression", "dxfId": overspend.get("dxfId"),
                                                  "priority": str(priority + offset)})
        ET.SubElement(rule, q("formula")).text = expression
        dashboard.insert(position + offset, entry)


def trend_categories(sheet, count, *, labels=()):
    rows = indexed_rows(sheet)
    current_total = max(number for number, row in rows.items()
                        if row.find(f'{q("c")}[@r="A{number}"]/{q("is")}/{q("t")}') is not None)
    total = deepcopy(rows[current_total])
    templates = [deepcopy(rows[42]), deepcopy(rows[43])]
    slots = max(12, count)
    last = 41 + slots
    row_data = data(sheet)
    anchor = list(row_data).index(rows[42])
    for number in sorted(set(rows) & set(range(42, max(current_total, last + 1) + 1))):
        row_data.remove(rows[number])

    for number in range(42, last + 1):
        row = deepcopy(templates[(number - 42) % 2])
        move_row(row, number)
        row_data.insert(anchor + number - 42, row)
        source = number - 40
        label = labels[number - 42] if number - 42 < len(labels) else ""
        write_cell(row_cell(row, "A"), label, formula=f'IF(Settings!$AA{source}="","",Settings!$AA{source})')
        category = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($A{number},"~","~~"),"*","~*"),"?","~?")'
        for offset, column in enumerate("BCDEFGHIJKLM"):
            month = 25 + offset
            formula = (f'IF(OR($A{number}="",$E${month}="",$K${month}="Imported summary"),"",'
                       f'IF($J${month}=0,0,SUMIFS(\'All Expenses\'!$B:$B,\'All Expenses\'!$A:$A,">="&E{month},'
                       f'\'All Expenses\'!$A:$A,"<"&EDATE(E{month},1),\'All Expenses\'!$C:$C,"="&{category}'
                       f'{PERSONAL_SPEND_CRITERION})))')
            write_cell(row_cell(row, column), 0 if label else "", formula=formula)
        write_cell(row_cell(row, "N"), 0 if label else "", formula=f'IF(OR($A{number}="",$E$25=""),"",SUM(B{number}:M{number}))')
        write_cell(row_cell(row, "O"), 0 if label else "",
                   formula=f'IF(OR($A{number}="",$E$25=""),"",IFERROR(N{number}/COUNTIF($J$25:$J$36,">0"),0))')
    move_row(total, last + 1)
    row_data.insert(anchor + slots, total)
    for column in "BCDEFGHIJKLM":
        area = f"{column}42:{column}{last}"
        write_cell(row_cell(total, column), 0 if count else "",
                   formula=f'IF(COUNT({area})=0,"",SUM({area}))')
    number = last + 1
    write_cell(row_cell(total, "N"), 0, formula=f'IF($E$25="","",SUM(B{number}:M{number}))')
    write_cell(row_cell(total, "O"), 0, formula=f'IF($E$25="","",IFERROR(N{number}/COUNTIF($J$25:$J$36,">0"),0))')


def extend_dashboard_projection(dashboard, helper_rows, last, target, heading_offset):
    region = data(dashboard)
    template = indexed_rows(dashboard)[last]
    first_helper = last + 1 - heading_offset
    last_helper = target - heading_offset
    for number in range(last + 1, target + 1):
        row = deepcopy(template)
        move_row(row, number)
        for cell in row:
            formula = cell.find(q("f"))
            if formula is not None:
                formula.text = re.sub(r"(Settings!\$A[VW])\d+", lambda match: match[1] + str(number - heading_offset), formula.text)
        region.append(row)
    for column in ("AV", "AW"):
        anchor = get_cell(helper_rows, column + "2")
        formula = anchor.find(q("f"))
        formula.set("ref", f"{column}2:{column}{last_helper}")
        for number in range(first_helper, last_helper + 1):
            cell = row_cell(helper_rows[number], column)
            write_cell(cell, style=anchor.get("s"))
            ET.SubElement(cell, q("f"), {"t": "shared", "si": formula.get("si")})
    for rule in dashboard.findall(q("conditionalFormatting")):
        rule.set("sqref", re.sub(rf"(?<=[A-Z]){last}\b", str(target), rule.get("sqref")))


def expand_dashboard(dashboard, settings, labels):
    slots = max(12, len(labels))
    delta = slots - 12
    bottom = 11 + slots
    rows = indexed_rows(dashboard)
    last_row = max(rows) + delta
    helper_rows = indexed_rows(settings)
    average_section = get_cell(helper_rows, "R29") is not None
    if delta:
        for number, row in rows.items():
            if number >= 23:
                move_row(row, number + delta)
        for i in range(delta):
            number = 23 + i
            row = deepcopy(rows[21 + (number % 2 == 0)])
            move_row(row, number)
            data(dashboard).insert(list(data(dashboard)).index(rows[23]), row)
        shift = lambda m: m[1] + str(int(m[2]) + delta) if int(m[2]) >= 24 else m[0]
        for tag, attr in (("mergeCell", "ref"), ("conditionalFormatting", "sqref")):
            for node in dashboard.iter(q(tag)):
                node.set(attr, re.sub(r"([A-Z]+)(\d+)", shift, node.get(attr)))
                for formula in node.iter(q("formula")):
                    formula.text = re.sub(r"(\$?[A-Z]+\$?)(\d+)", shift, formula.text)
                    formula.text = formula.text.replace("ROW()-28", f"ROW()-{28 + delta}")
        merges = dashboard.find(q("mergeCells"))
        for number in range(24, bottom + 1):
            for first, last in (("B", "D"), ("I", "K")):
                ET.SubElement(merges, q("mergeCell"), {"ref": f"{first}{number}:{last}{number}"})
        merges.set("count", str(len(merges)))
        for column in ("AV", "AW"):
            formula = get_cell(helper_rows, column + "2").find(q("f"))
            formula.text = re.sub(r"ROW\(\)\+(2[456])\b", lambda match: f"ROW()+{int(match[1]) + delta}", formula.text)
        set_cell(helper_rows, "R29" if average_section else "R8", formula=f"{30 + delta}+$R$7")
    if average_section:
        target = max(last_row, DASHBOARD_BASE_LAST_ROW + delta + 2 * max(1, len(labels)) + 9)
        if target > last_row:
            extend_dashboard_projection(dashboard, helper_rows, last_row, target, 26 + delta)
            last_row = target
    if delta or average_section:
        set_cell(helper_rows, "R9", formula=f"OR($R$4>$R$11,$R$5>$R$26,$R$8+1+$R$11>{last_row})")
    rows = indexed_rows(dashboard)
    for number in range(12, bottom + 1):
        src = number - 10
        label = labels[number - 12] if number - 12 < len(labels) else ""
        category = f'IF(Settings!$R$2="",IF(ROW()=12,"Select A Reporting Month",""),Settings!$AA{src})'
        set_cell(rows, f"A{number}", label, formula=category)
        set_cell(rows, f"E{number}", 0 if label else "", formula=f'IF($A{number}="","",IF(Settings!$R$2="","",Settings!$AC{src}))')
        for column, amount in (("B", "E"), ("I", "L")):
            value = f"${amount}{number}"
            band = f"${amount}$12:${amount}${bottom}"
            set_cell(rows, f"{column}{number}", "", formula=f'IF(OR(NOT(ISNUMBER({value})),{value}=0),"",REPT("█",MAX(1,ROUND(ABS({value})/MAX(MAX({band}),-MIN({band}))*40,0))))')
        account = f'IF(INDEX(Settings!$AN:$AN,ROW()-10)="","",INDEX(Settings!$AN:$AN,ROW()-10))'
        amount = f'INDEX(Settings!$AO:$AO,ROW()-10)'
        if number == bottom:
            account = f'IF(Settings!$R$6>{slots},"Other Accounts ("&(Settings!$R$6-{slots-1})&")",{account})'
            amount = f'IF(Settings!$R$6>{slots},SUM(Settings!$AO${src}:$AO$3001),{amount})'
        set_cell(rows, f"H{number}", "No Account Activity" if number == 12 else "", formula=account)
        set_cell(rows, f"L{number}", "", formula=f'IF(OR($H{number}="",Settings!$R$6=0),"",{amount})')
    if delta:
        for cf in dashboard.findall(q("conditionalFormatting")):
            if cf.get("sqref") in ("B12:D23", "I12:K23"):
                cf.set("sqref", cf.get("sqref").replace("23", str(bottom)))


def populate_cards(sheet, cards):
    rows = indexed_rows(sheet)
    base = deepcopy(rows[6])
    spacer, total = deepcopy(rows[7]), deepcopy(rows[8])
    row_data = data(sheet)
    last = 5 + max(1, len(cards))
    for row in list(row_data):
        if 6 <= int(row.get("r")) <= last + 2:
            row_data.remove(row)
    anchor = next((i for i, row in enumerate(row_data) if int(row.get("r")) > last + 2), len(row_data))
    for number in range(6, last + 1):
        row = deepcopy(base)
        move_row(row, number)
        if cards:
            name, limit, statement, due, strategy = cards[number - 6]
            for col, value in zip("ABIJL", (name, limit, statement, due, strategy)):
                write_cell(row_cell(row, col), value)
        for col in "CDEFGHKMNO":
            cell = row_cell(row, col)
            formula = re.sub(r"(\$?[A-Z]+\$?)6\b", lambda m: m[1] + str(number), cell.findtext(q("f")))
            write_cell(cell, formula=formula)
        row_data.insert(anchor + number - 6, row)
    move_row(spacer, last + 1)
    move_row(total, last + 2)
    for col in "BCDGHMN":
        write_cell(row_cell(total, col), 0, formula=f"SUM({col}6:{col}{last})")
    number = last + 2
    write_cell(row_cell(total, "E"), 0, formula=f"IFERROR(MAX(0,C{number})/B{number},0)")
    row_data.insert(anchor + last - 5, spacer)
    row_data.insert(anchor + last - 4, total)
    sheet.find(f'{q("dataValidations")}/{q("dataValidation")}').set("sqref", f"L6:L{last}")
    return last


def generate_tracker(payload, template=STARTER):
    start, zone, categories, banks, cards = validate_config(payload)
    with ZipFile(template) as workbook:
        parts = {name: workbook.read(name) for name in workbook.namelist()}
    dashboard, settings, trends, card_sheet = (
        ET.fromstring(parts[part(name)]) for name in ("Dashboard", "Settings", "Trends", "Credit Cards")
    )
    settings_rows = indexed_rows(settings)
    for number, (name, budget) in enumerate(categories, start=7):
        set_cell(settings_rows, f"A{number}", name, style=59)
        set_cell(settings_rows, f"B{number}", budget, style=27)
    for number, card in enumerate(cards, start=7):
        set_cell(settings_rows, f"D{number}", card[0], style=59)
    for number, name in enumerate([CASH, *banks], start=7):
        set_cell(settings_rows, f"F{number}", name, style=59)
        set_cell(settings_rows, f"G{number}", "Wallet" if name == CASH else "Bank Account", style=59)
    set_cell(settings_rows, "J16", zone)
    set_cell(settings_rows, "J18", excel_day(start), style=53)
    set_cell(indexed_rows(dashboard), "G4", dashboard_month(start))
    set_cell(indexed_rows(trends), "A4", start.year)
    labels = [name for name, _ in categories]
    expand_dashboard(dashboard, settings, labels)
    dashboard_rows = indexed_rows(dashboard)
    budget = sum(amount for _, amount in categories)
    for address, value in {"A7": 0, "C7": budget, "H7": budget, "J7": 0}.items():
        cell = get_cell(dashboard_rows, address)
        write_cell(cell, value, formula=cell.findtext(q("f")))
    trend_categories(trends, len(categories), labels=labels)
    last_card = populate_cards(card_sheet, cards)
    resize_table(parts, 3, f"A5:O{last_card}")
    resize_table(parts, 5, f"A6:B{len(categories)+6}")
    resize_table(parts, 6, f"D6:D{max(7,len(cards)+6)}")
    resize_table(parts, 7, f"F6:G{len(banks)+7}")
    for name, element in (("Dashboard", dashboard), ("Settings", settings), ("Trends", trends), ("Credit Cards", card_sheet)):
        parts[part(name)] = element
    return archive(parts)
