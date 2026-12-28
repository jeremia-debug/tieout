"""Create demo_exports/, demo_mapping.xlsx and demo_budget.xlsx for a fictional equipment-rental company.

Usage: py generate_demo_data.py

The files copy the layout of FocusX "Ledger detail" and "Trading and profit and loss"
exports. Names, codes and amounts are invented; the fixed seed gives the same figures
every time. Three problems are planted for the Control Room to find:

1. Material gap: the P&L is missing the July debits of Interest on Term Loan.
2. Duplicate ledger: Equipment Transport is exported in two files.
3. Untagged vouchers: two Domestic Travel vouchers have no division.

The budget tells three stories for the Variance tab: rental revenue beats budget, equipment
maintenance overruns in Material Handling, and margins slip slightly because the cost of goods
sold rises faster than sales. Everything else stays within a few percent.
"""

import datetime
import random
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

from engine import mapping
from engine.report import rupees
from engine.variance import BUDGET_COLUMNS

ROOT = Path(__file__).parent
FOLDER, MAPPING, BUDGET = ROOT / "demo_exports", ROOT / "demo_mapping.xlsx", ROOT / "demo_budget.xlsx"

GROUP, COMPANY, TAG = "Veltora Group", "Veltora Equipment Rentals Limited", "VER"
YEAR, MONTHS = 2026, (4, 5, 6, 7, 8)
DATE_RANGE = f"[Date range 01/04/{YEAR} to 31/08/{YEAR}]"
GAP_LEDGER, GAP_MONTH = "E5001", 7
DUPLICATE_LEDGER, DUPLICATE_FILE = "E2003", "Indirect Expenses.xlsx"
UNTAGGED_LEDGER = "E4004"

# Spelling and order as FocusX exports them
COLUMNS = [
    "Companies Name", "Narration", "Voucher", "Voucher name", "Date", "BillNo", "Date", "Account", "Account-2 Name",
    "Debit", "Credit", "Balance", "Document No.", "Currency Name", "Employee Name", "Branches Name",
    "Sub Divsions Name", "Reference Number", "Divisions Name", "Created user", "Created date",
    "Reference Bill Number", "Employee Code", "Fixed Asset Code", "Debit", "Credit", "Balance", "Debit", "Credit",
    "Balance", "Rate", "Net amount", "Base voucher No.", "TDS Voucher No", "TCS Voucher No", "Invoice No",
    "Invoice Value", "Created date", "Created time", "E-Way bill No", "Created User", "Reference Details",
    "Buyer Order No.", "Item Code", "Finance Tag Branch", "Branches",
]
PNL_COLUMNS = ["Particulars", "Code", "Dr (Op bal)", "Cr (Op bal)", "Debits for the period",
               "Credits for the period", "Dr (YTD)", "Cr (YTD)"]

UNITS = ["Access Rental", "Material Handling", "Equipment Sales", "Service and AMC", "Corporate"]
DIVISIONS = {
    ("Rental", "Boom Lift"): "Access Rental", ("Rental", "Scissor Lift"): "Access Rental",
    ("Rental", "Forklift"): "Material Handling", ("Rental", "Pallet Stacker"): "Material Handling",
    ("Sales", "Used Equipment"): "Equipment Sales", ("Sales", "Spare Parts"): "Equipment Sales",
    ("Service", "AMC"): "Service and AMC", ("Service", "Breakdown Repair"): "Service and AMC",
    ("Corporate", "Head Office"): "Corporate",
}
RENTAL = [d for d in DIVISIONS if d[0] == "Rental"]
SALES = [d for d in DIVISIONS if d[0] == "Sales"]
SERVICE = [d for d in DIVISIONS if d[0] == "Service"]
OFFICE = [("Corporate", "Head Office")]

CUSTOMERS = ["Zentrova Infra", "Quorvia Projects", "Maldren Logistics", "Tessaro Builders", "Ferrowen Steel",
             "Dravonik Power", "Ilvanta Foods", "Korvessa Warehousing"]
SUPPLIERS = ["Ombrexa Transport", "Pellwick Spares", "Harquist Machinery", "Lunetta Services", "Brontide Fuels"]
BRANCHES = ["Chennai", "Pune", "Hyderabad"]


@dataclass
class Account:
    code: str
    name: str
    side: str       # normal side: "Dr" or "Cr"
    per_month: int
    low: int
    high: int
    divisions: list
    head: str = ""  # management head, when it differs from the group's
    opening: float = 0.0
    entries: list = field(default_factory=list)


@dataclass
class Group:
    code: str
    name: str
    main_head: str
    parent: str
    head: str
    file: str
    accounts: list


GROUPS = [
    Group("R1000", "Revenue from Operations -  Rental and Services", "01. Revenue", "01. Rental and Services",
          "01. Rental and Service Income", "Revenue - Rental and Services.xlsx", [
              Account("R1001", "Income - Equipment Rental", "Cr", 70, 60_000, 420_000, RENTAL),
              Account("R1002", "Income - Operator Charges", "Cr", 16, 15_000, 60_000, RENTAL),
              Account("R1003", "Income - Mobilisation", "Cr", 14, 8_000, 45_000, RENTAL),
              Account("R1004", "Income - AMC and Repairs", "Cr", 12, 20_000, 140_000, SERVICE)]),
    Group("R2000", "Revenue from Operations -  Sale of Products", "01. Revenue", "02. Sale of Products",
          "02. Product Sales", "Revenue - Products.xlsx", [
              Account("R2001", "Sales - Used Equipment", "Cr", 4, 600_000, 2_400_000, [SALES[0]]),
              Account("R2002", "Sales - Spare Parts", "Cr", 14, 6_000, 90_000, [SALES[1]])]),
    Group("E1000", "Expenses -  Cost of Goods Sold", "02. Direct Expense", "03. Cost of Goods Sold",
          "03. Cost of Goods Sold", "Cost of Goods Sold.xlsx", [
              Account("E1001", "Cost of Goods Sold", "Dr", 16, 60_000, 620_000, SALES)]),
    Group("E2000", "Direct Expenses -  Operations", "02. Direct Expense", "04. Operations",
          "04. Direct Operating Costs", "Direct Expenses.xlsx", [
              Account("E2001", "Direct - Operator Wages", "Dr", 10, 90_000, 240_000, RENTAL),
              Account("E2002", "Direct - Machine Repairs", "Dr", 14, 8_000, 95_000, RENTAL + SERVICE,
                      head="05. Equipment Maintenance"),
              Account("E2003", "Direct - Equipment Transport", "Dr", 12, 12_000, 70_000, RENTAL),
              Account("E2004", "Direct - Machine Insurance", "Dr", 3, 40_000, 160_000, RENTAL),
              Account("E2005", "Direct - Yard Rent", "Dr", 3, 180_000, 260_000, RENTAL)]),
    Group("E3000", "Indirect Expenses -  Employees benefit expenses", "03. Indirect Expense", "05. Employee Benefits",
          "06. Employee Benefits", "Indirect Expenses.xlsx", [
              Account("E3001", "Indirect - Salaries", "Dr", 5, 380_000, 620_000, OFFICE),
              Account("E3002", "Indirect - Staff Welfare", "Dr", 6, 2_000, 18_000, OFFICE)]),
    Group("E4000", "Indirect Expenses -  Administration", "03. Indirect Expense", "06. Administration",
          "07. Administration", "Indirect Expenses.xlsx", [
              Account("E4001", "Indirect - Office Rent", "Dr", 1, 320_000, 320_000, OFFICE),
              Account("E4002", "Indirect - Professional Fees", "Dr", 3, 25_000, 150_000, OFFICE),
              Account("E4003", "Indirect - Software and IT", "Dr", 4, 6_000, 55_000, OFFICE),
              Account("E4004", "Indirect - Domestic Travel", "Dr", 9, 3_000, 28_000, OFFICE + SALES)]),
    Group("E5000", "Indirect Expenses -  Finance Cost", "03. Indirect Expense", "07. Finance Cost",
          "08. Finance Cost", "Finance Cost and Other Income.xlsx", [
              Account("E5001", "Interest on Term Loan", "Dr", 6, 110_000, 340_000, RENTAL),
              Account("E5002", "Indirect - Bank Charges", "Dr", 5, 1_500, 24_000, OFFICE)]),
    Group("R3000", "Other Income -  Other Income", "04. Other Income", "08. Other Income",
          "09. Other Income", "Finance Cost and Other Income.xlsx", [
              Account("R3001", "Interest Received - Deposits", "Cr", 1, 40_000, 65_000, OFFICE),
              Account("R3002", "Income - Scrap Sales", "Cr", 2, 8_000, 48_000, OFFICE)]),
]


def fill_accounts(rng):
    """Give every account its vouchers. About one in twelve is a reversal on the other side."""
    number = 0
    for group in GROUPS:
        for account in group.accounts:
            account.opening = round(rng.uniform(4, 9) * account.per_month * (account.low + account.high) / 2, 2)
            account.entries = []
            for month in MONTHS:
                for day in sorted(rng.randint(1, 28) for _ in range(account.per_month)):
                    number += 1
                    value = round(rng.uniform(account.low, account.high), 2)
                    side = account.side
                    if account.per_month > 5 and rng.random() < 1 / 12:
                        side, value = ("Cr" if side == "Dr" else "Dr"), round(value * 0.4, 2)
                    division, sub_division = rng.choice(account.divisions)
                    income = account.side == "Cr"
                    account.entries.append({
                        "date": datetime.datetime(YEAR, month, day), "number": f"{TAG}26-27{number:05d}",
                        "kind": ("Rental Invoices" if income else "Purchase Vouchers") if side == account.side
                        else ("Credit Note" if income else "Debit Note"),
                        "party": rng.choice(CUSTOMERS if income else SUPPLIERS),
                        "division": division, "sub_division": sub_division, "branch": rng.choice(BRANCHES),
                        "employee": rng.randint(1, 24),
                        "Dr": value if side == "Dr" else 0.0, "Cr": value if side == "Cr" else 0.0,
                    })


def amounts(debit, credit, balance):
    """The transaction, local and base currency blocks; all rupees here."""
    row = [None] * len(COLUMNS)
    for start in (9, 24, 27):
        row[start], row[start + 1], row[start + 2] = debit or None, credit or None, round(balance, 2)
    return row


def ledger_rows(account, with_subtotal):
    """Rows for one ledger, and its debit and credit totals including the opening balance."""
    rows = [[f"{account.name} {account.code}"]]
    debit, credit = (account.opening, 0.0) if account.side == "Dr" else (0.0, account.opening)
    sign = 1 if account.side == "Dr" else -1
    opening = amounts(debit, credit, account.opening)
    opening[7] = "Opening Balance"
    rows.append(opening)
    for e in account.entries:
        debit, credit = round(debit + e["Dr"], 2), round(credit + e["Cr"], 2)
        row = amounts(e["Dr"], e["Cr"], sign * (debit - credit))
        values = {
            0: COMPANY, 2: f"{TAG} : {e['number']}", 3: e["kind"], 4: e["date"], 6: e["date"], 7: e["party"],
            8: account.name, 12: e["number"], 13: "Indian Rupees", 14: f"Employee {e['employee']:02d}",
            15: e["branch"], 16: e["sub_division"], 17: "New Reference", 18: e["division"], 19: "demo.user",
            20: e["date"], 22: f"{TAG}{e['employee']:05d}", 31: e["Dr"] or e["Cr"], 37: e["date"], 38: "10:30:00",
            44: e["branch"].upper(), 45: e["branch"],
        }
        for column, value in values.items():
            row[column] = value
        rows.append(row)
    if with_subtotal:
        subtotal = amounts(debit, credit, sign * (debit - credit))
        subtotal[0] = "Sub Total"
        rows.append(subtotal)
    return rows, debit, credit


def save(path, sheet_name, rows, header_row, bold_rows, date_columns=()):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = sheet_name
    for row in rows:
        sheet.append(row)
    blue = PatternFill("solid", fgColor="3366FF")
    for cell in sheet[header_row]:
        cell.fill, cell.font = blue, Font(bold=True, color="FFFFFF")
    for number in bold_rows:
        for cell in sheet[number]:
            cell.font = Font(bold=True)
    for column in date_columns:
        for cell in sheet[column][header_row:]:
            cell.number_format = "dd/mm/yyyy"
    for column in sheet.columns:
        width = max(len(str(c.value)) for c in column if c.value is not None) if any(
            c.value is not None for c in column) else 8
        sheet.column_dimensions[column[0].column_letter].width = min(48, width + 2)
    book.save(path)


def title_rows(title, column, width):
    rows = []
    for text in (GROUP, title, f"Finance Tag Name = {TAG}", DATE_RANGE):
        row = [None] * width
        row[column] = text
        rows.append(row)
    return rows


def write_ledger_file(path, accounts):
    currencies = [None] * len(COLUMNS)
    currencies[11], currencies[26], currencies[29] = "Transaction", "Local", "Base"
    rows = title_rows("Ledger detail", 23, len(COLUMNS)) + [currencies, COLUMNS]
    bold, debit, credit = [], 0.0, 0.0
    for account in accounts:
        # FocusX prints no Sub Total when a file holds a single ledger.
        block, dr, cr = ledger_rows(account, with_subtotal=len(accounts) > 1)
        bold.append(len(rows) + 1)
        rows += block
        if len(accounts) > 1:
            bold.append(len(rows))
        debit, credit = round(debit + dr, 2), round(credit + cr, 2)
    total = amounts(debit, credit, abs(debit - credit))
    total[0] = "Grand Total"
    rows.append(total)
    save(path, "Ledger_detail", rows, 6, bold + [len(rows)], ("E", "G", "U", "AL"))


def write_pnl(path):
    rows = title_rows("Trading and profit and loss", 4, 8) + [[None] * 7 + ["Base"], PNL_COLUMNS]
    bold = []
    sums = [0.0] * 6  # opening Dr/Cr, period Dr/Cr, YTD Dr/Cr

    def closing(label, last=False):
        """Profit so far, printed as text on the debit side the way FocusX does."""
        profits = [round(sums[i + 1] - sums[i], 2) for i in (0, 2, 4)]
        row = [label, None] + [None] * 6
        for place, profit in zip((2, 4, 6), profits):
            if place != 4 or last:
                row[place if profit >= 0 else place + 1] = rupees(abs(profit))
        rows.append(row)
        bold.append(len(rows))

    for group in GROUPS:
        if group.code == "E3000":
            closing("To Gross Profit c/d")
        rows.append([group.name, group.code])
        bold.append(len(rows))
        for account in group.accounts:
            # Trap 1: the P&L was "printed" before the July interest was posted.
            counted = [e for e in account.entries
                       if not (account.code == GAP_LEDGER and e["date"].month == GAP_MONTH and e["Dr"])]
            debit = round(sum(e["Dr"] for e in counted), 2)
            credit = round(sum(e["Cr"] for e in counted), 2)
            opening = (account.opening, 0.0) if account.side == "Dr" else (0.0, account.opening)
            net = round(opening[0] + debit - opening[1] - credit, 2)
            values = [*opening, debit, credit, max(net, 0.0), max(-net, 0.0)]
            sums = [round(a + b, 2) for a, b in zip(sums, values)]
            rows.append([f"   {account.name}", account.code] + [v or None for v in values])
    closing("Profit for the period", last=True)
    total = [max(sums[i], sums[i + 1]) for i in (0, 2, 4)]
    rows.append(["Grand Total", None] + [t for t in total for _ in range(2)])
    bold.append(len(rows))
    save(path, "Trading_and_profit_and_loss", rows, 6, bold)


# Actual divided by budget: the planted stories. Everything else gets ordinary drift.
STORIES = {
    ("01. Rental and Service Income", "Access Rental"): 1.12,
    ("01. Rental and Service Income", "Material Handling"): 1.04,
    ("05. Equipment Maintenance", "Material Handling"): 1.38,
    ("03. Cost of Goods Sold", "Equipment Sales"): 1.20,
}
DRIFT = (1.02, 0.98, 1.01, 1.03, 0.99, 0.97)


def write_budget(path):
    """Budget by head and business unit, rounded to Rs 1,000. Costs are positive numbers.

    Equipment Transport is left out: TieOut blocks it as a duplicate, so it is not in Actual.
    """
    actual = {}
    for group in GROUPS:
        for account in group.accounts:
            if account.code == DUPLICATE_LEDGER:
                continue
            for e in account.entries:
                if e["division"]:
                    key = account.head or group.head, DIVISIONS[e["division"], e["sub_division"]]
                    net = e["Cr"] - e["Dr"] if account.side == "Cr" else e["Dr"] - e["Cr"]
                    actual[key] = actual.get(key, 0.0) + net
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Budget"
    sheet.append(BUDGET_COLUMNS)
    for number, (key, value) in enumerate(sorted(actual.items())):
        sheet.append([*key, round(value / STORIES.get(key, DRIFT[number % len(DRIFT)]), -3)])
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for cell in sheet["C"][1:]:
        cell.number_format = "#,##,##0"
    for letter, width in (("A", 34), ("B", 22), ("C", 16)):
        sheet.column_dimensions[letter].width = width
    sheet.freeze_panes = "A2"
    book.save(path)


def generate(folder=FOLDER, map_path=MAPPING, budget_path=None):
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    fill_accounts(random.Random(2026))
    accounts = {a.code: a for g in GROUPS for a in g.accounts}

    # Trap 3: two vouchers with no division
    for entry in [e for e in accounts[UNTAGGED_LEDGER].entries if e["Dr"]][10:12]:
        entry["division"] = entry["sub_division"] = None

    files = {}
    for group in GROUPS:
        files.setdefault(group.file, []).extend(group.accounts)
    files[DUPLICATE_FILE].insert(0, accounts[DUPLICATE_LEDGER])  # Trap 2
    for name, members in files.items():
        write_ledger_file(folder / name, members)
    write_pnl(folder / f"{TAG} P&L - 31.08.{YEAR}.xlsx")

    mapping.write(Path(map_path),
                  [[a.code, a.name, g.main_head, g.parent, a.head or g.head, mapping.CONFIRMED]
                   for g in GROUPS for a in g.accounts],
                  [[f"{d} - {s}", unit, mapping.CONFIRMED] for (d, s), unit in DIVISIONS.items()], UNITS)
    if budget_path:
        write_budget(budget_path)
    return len(files) + 1


if __name__ == "__main__":
    count = generate(budget_path=BUDGET)
    print(f"{count} files written to {FOLDER}")
    print(f"Mapping written to {MAPPING}")
    print(f"Budget written to {BUDGET}")
