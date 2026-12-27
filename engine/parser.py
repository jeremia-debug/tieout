"""Read FocusX ledger-detail and P&L exports.

Every row must be recognised. Anything unexpected raises ParseError, so no amount
is ever dropped or misfiled without saying so.
"""

import os
from concurrent.futures import ProcessPoolExecutor
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path

import openpyxl

ZERO = Decimal(0)
LEDGER_TITLE = "Ledger detail"
PNL_TITLE = "Trading and profit and loss"
WORKINGS_TABS = ("Main P&L", "Master Sheet")


class ParseError(Exception):
    pass


@dataclass
class Entry:
    file: str
    row: int
    date: object
    voucher: str
    voucher_type: str
    document_no: str
    account: str
    division: str
    sub_division: str
    debit: Decimal
    credit: Decimal


@dataclass
class Ledger:
    """One ledger block inside one file."""

    code: str
    name: str
    file: str
    row: int
    opening_debit: Decimal = ZERO
    opening_credit: Decimal = ZERO
    subtotal: tuple | None = None
    entries: list = field(default_factory=list)


@dataclass
class LedgerFile:
    file: str
    date_range: str
    ledgers: list
    grand_total: tuple | None
    grand_total_row: int | None


@dataclass
class PnlLine:
    code: str
    name: str
    opening_debit: Decimal
    opening_credit: Decimal
    debit: Decimal
    credit: Decimal
    group: str = ""  # ERP heading the ledger sits under


@dataclass
class Pnl:
    file: str
    date_range: str
    lines: dict
    stated_profit: Decimal | None


def amount(value, where):
    if value is None or str(value).strip() in ("", "-"):
        return ZERO
    try:
        number = Decimal(str(value).replace(",", "").strip())
    except InvalidOperation:
        raise ParseError(f"{where}: '{value}' is not an amount") from None
    return number.quantize(Decimal("0.0001"))


def text(value):
    return "" if value is None else str(value).strip()


def sheet_rows(sheet):
    """All rows of a sheet as lists of equal length."""
    sheet.reset_dimensions()  # some exporters declare the wrong size
    rows = [list(row) for row in sheet.iter_rows(values_only=True)]
    width = max(map(len, rows), default=0)
    return [row + [None] * (width - len(row)) for row in rows]


def report_header(rows):
    """Return (title, date range) from the lines above the column headings."""
    cells = [text(c) for row in rows[:6] for c in row if text(c)]
    title = next((c for c in cells if c in (LEDGER_TITLE, PNL_TITLE)), None)
    dates = next((c for c in cells if c.startswith("[Date range")), "")
    return title, dates


def find_header(rows, first_cell, path):
    for index, row in enumerate(rows[:12]):
        if row and text(row[0]) == first_cell:
            return index
    raise ParseError(f"{path.name}: heading row starting '{first_cell}' not found")


def parse_ledger_file(path, rows):
    head = find_header(rows, "Companies Name", path)
    names = [text(c) for c in rows[head]]

    # Debit/Credit appear three times (transaction, local, base). Base is the last.
    if "Base" not in [text(c) for c in rows[head - 1]]:
        raise ParseError(f"{path.name}: no 'Base' currency columns")

    def last(name):
        if name not in names:
            raise ParseError(f"{path.name}: column '{name}' not found")
        return len(names) - 1 - names[::-1].index(name)

    col = {
        "debit": last("Debit"),
        "credit": last("Credit"),
        "date": names.index("Date"),
        "voucher": names.index("Voucher"),
        "voucher_type": names.index("Voucher name"),
        "account": names.index("Account"),
        "document_no": names.index("Document No."),
        "division": last("Divisions Name"),
        "sub_division": last("Sub Divsions Name"),  # spelled this way by the ERP
    }

    ledgers, current = [], None
    grand_total, grand_total_row = None, None

    for index in range(head + 1, len(rows)):
        row, number = rows[index], index + 1
        where = f"{path.name} row {number}"
        if not any(text(c) for c in row):
            continue
        first = text(row[0])

        # Hard stop: nothing at or after the file's Grand Total belongs to a ledger.
        if grand_total_row is not None:
            raise ParseError(f"{where}: data found after the Grand Total row")

        def money(key):
            return amount(row[col[key]], where)

        if first.lower() == "grand total":
            grand_total, grand_total_row = (money("debit"), money("credit")), number
            current = None
            continue

        if first and not any(text(c) for c in row[1:]):
            current = Ledger(code=first.split()[-1], name=first.rsplit(None, 1)[0],
                             file=path.name, row=number)
            ledgers.append(current)
            continue

        if current is None:
            raise ParseError(f"{where}: amounts outside any ledger")

        if first.lower() == "sub total":
            current.subtotal = (money("debit"), money("credit"))
        elif text(row[col["account"]]) == "Opening Balance":
            current.opening_debit, current.opening_credit = money("debit"), money("credit")
        elif row[col["date"]] not in (None, ""):
            current.entries.append(Entry(
                file=path.name, row=number, date=row[col["date"]],
                voucher=text(row[col["voucher"]]),
                voucher_type=text(row[col["voucher_type"]]),
                document_no=text(row[col["document_no"]]),
                account=text(row[col["account"]]),
                division=text(row[col["division"]]),
                sub_division=text(row[col["sub_division"]]),
                debit=money("debit"), credit=money("credit"),
            ))
        else:
            raise ParseError(f"{where}: unrecognised row '{first}'")

    return LedgerFile(path.name, report_header(rows)[1], ledgers, grand_total, grand_total_row)


def parse_pnl(path, rows):
    head = find_header(rows, "Particulars", path)
    names = [text(c) for c in rows[head]]
    wanted = ["Code", "Dr (Op bal)", "Cr (Op bal)", "Debits for the period", "Credits for the period"]
    missing = [n for n in wanted if n not in names]
    if missing:
        raise ParseError(f"{path.name}: columns not found: {', '.join(missing)}")
    code_col, *money_cols = [names.index(n) for n in wanted]

    lines, stated_profit, group = {}, None, ""
    for index in range(head + 1, len(rows)):
        row, where = rows[index], f"{path.name} row {index + 1}"
        name, code = text(row[0]), text(row[code_col])
        if name == "Profit for the period":
            stated_profit = amount(row[money_cols[2]], where) - amount(row[money_cols[3]], where)
        if not code:
            continue  # ERP subtotal and profit rows carry no code
        values = [amount(row[c], where) for c in money_cols]
        if not any(values):
            group = name
            continue
        if code in lines:
            raise ParseError(f"{where}: ledger code {code} appears twice in the P&L")
        lines[code] = PnlLine(code, name, *values, group)

    return Pnl(path.name, report_header(rows)[1], lines, stated_profit)


def load_export(path):
    """Return (kind, parsed content) for one workbook in the export folder."""
    path = Path(path)
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if set(WORKINGS_TABS) <= set(workbook.sheetnames):
            return "workings", {tab: sheet_rows(workbook[tab]) for tab in WORKINGS_TABS}
        rows = sheet_rows(workbook.worksheets[0])
    finally:
        workbook.close()
    title = report_header(rows)[0]
    if title == LEDGER_TITLE:
        return "ledger", parse_ledger_file(path, rows)
    if title == PNL_TITLE:
        return "pnl", parse_pnl(path, rows)
    raise ParseError(f"{path.name}: not a ledger detail, P&L or GSheet workings file")


def load_all(folder):
    """Return (ledger files, P&L, GSheet workings or None)."""
    # Names starting ~$ are Excel's lock files for open workbooks.
    paths = [p for p in sorted(Path(folder).glob("*.xlsx")) if not p.name.startswith("~$")]
    if len(paths) > 3:
        with ProcessPoolExecutor(min(4, os.cpu_count() or 1)) as pool:
            loaded = list(pool.map(load_export, paths))
    else:
        loaded = [load_export(p) for p in paths]

    def of(kind):
        return [content for k, content in loaded if k == kind]

    ledger_files, pnls, workings = of("ledger"), of("pnl"), of("workings")
    if len(pnls) != 1 or not ledger_files or len(workings) > 1:
        raise ParseError("Need one P&L, at least one ledger file and at most one GSheet workings file; "
                         f"found {len(pnls)}, {len(ledger_files)} and {len(workings)}")
    ranges = {f.date_range for f in ledger_files} | {pnls[0].date_range}
    if len(ranges) != 1:
        raise ParseError(f"The exports cover different date ranges: {sorted(ranges)}")
    return ledger_files, pnls[0], workings[0] if workings else None


def load_folder(folder):
    return load_all(folder)[:2]
