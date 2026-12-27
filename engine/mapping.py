"""The editable mapping file: ledger -> heads, division -> business unit.

extract() creates it once from the GSheet workings. After that the Excel file is the
only source; the P&L builder reads it on every run.
"""

import os
import re
import shutil
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

UNALLOCATED = "Unallocated"
LEDGER_COLUMNS = ["Code", "Ledger", "Main Head", "Parent Account", "Management Head", "Status"]
DIVISION_COLUMNS = ["Division - Sub-Division", "Business Unit", "Status"]
UNIT_COLUMNS = ["Business Unit"]
SUGGESTED = "SUGGESTED - please confirm"
CONFIRMED = "Confirmed"
NEW = "New"

# Main P&L layout (0-based)
HEAD_ROW, FIRST_ROW = 7, 8
COL_MAIN_HEAD, COL_PARENT, COL_LEDGER, COL_CODE, COL_TOTAL = 0, 1, 4, 5, 10


class MappingError(Exception):
    pass


@dataclass
class LedgerMap:
    code: str
    name: str
    main_head: str
    parent: str
    head: str
    status: str


@dataclass
class Mapping:
    ledgers: dict     # code key -> LedgerMap, in P&L order
    divisions: dict   # division key -> (label, business unit), in column order
    units: list       # business units, in column order; Unallocated is separate
    division_status: dict = field(default_factory=dict)


def clean(value):
    return "" if value is None else str(value).strip()


def code_key(value):
    """Compare codes whether Excel holds them as text or as a number (01200003 / 1200003.0)."""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return clean(value).lstrip("0")


def text_key(value):
    """Case, spacing and dash style do not matter."""
    return re.sub(r"\s+", " ", clean(value).lower().replace("\u2013", "-").replace("\u2014", "-"))


def letters(value):
    """Loose match for headings that differ only in punctuation or numbering."""
    return re.sub(r"[^a-z0-9]", "", re.sub(r"^\d+\.\s*", "", clean(value).lower()))


def gsheet_columns(main):
    """Return ({division key: (label, unit, column)}, {unit: column}) from the Main P&L headings."""
    divisions, units = {}, {}
    for column in range(COL_TOTAL + 1, len(main[HEAD_ROW])):
        unit, label = clean(main[HEAD_ROW - 1][column]), clean(main[HEAD_ROW][column])
        if label and unit:
            divisions[text_key(label)] = (label, unit, column)
        elif label:
            units[label] = column
    return divisions, units


def gsheet_heads(master):
    """Return [(group, ledger name, head)] from the top of the Master Sheet, in order."""
    found, group = [], ""
    for row in master:
        if clean(row[0]) == "BU":
            break  # the calculated data starts here
        head, name = clean(row[0]), clean(row[1]) if len(row) > 1 else ""
        if name and (not head or not re.match(r"\d", head)):
            group = name
        elif name:
            found.append((group, name, head))
    return found


def extract(workings, pnl, path):
    """Create the mapping file. Never overwrites one that exists, as it may hold edits."""
    path = Path(path)
    if path.exists():
        raise MappingError(f"{path} already exists; delete or rename it to extract again")
    main, master = workings["Main P&L"], workings["Master Sheet"]

    # Group + name, because three ledger names are used twice under different groups.
    heads = {(letters(group), text_key(name)): head for group, name, head in gsheet_heads(master)}
    group_heads = defaultdict(set)
    for (group, _), head in heads.items():
        group_heads[group].add(head)

    # Main P&L columns A-B are out of step with its ledgers, so use them only as a list of
    # parent accounts and the main head each belongs to.
    parents = {}
    for row in main[FIRST_ROW:]:
        if clean(row[COL_PARENT]):
            parents.setdefault(letters(row[COL_PARENT]), (clean(row[COL_MAIN_HEAD]), clean(row[COL_PARENT])))

    ledger_rows = []
    for line in pnl.lines.values():
        group = letters(line.group)
        main_head, parent = parents.get(group, ("", ""))
        head, status = heads.get((group, text_key(line.name)), ""), "From GSheet"
        if not head:
            options = group_heads[group]
            head, status = (options.copy().pop() if len(options) == 1 else ""), SUGGESTED
        ledger_rows.append([line.code, line.name, main_head, parent, head, status])

    divisions, units = gsheet_columns(main)
    division_rows = []
    for label, unit, _ in divisions.values():
        if label == "Unmapped Combos":
            continue  # the old script's catch-all, not a real division
        if unit in units:
            division_rows.append([label, unit, "From GSheet"])
        else:
            division_rows.append([label, UNALLOCATED, f"'{unit}' in GSheet - please assign"])

    write(path, ledger_rows, division_rows, list(units))


def write(path, ledger_rows, division_rows, units):
    book = openpyxl.Workbook()
    book.remove(book.active)
    for title, header, rows in (("Ledgers", LEDGER_COLUMNS, ledger_rows),
                                ("Divisions", DIVISION_COLUMNS, division_rows),
                                ("Business Units", UNIT_COLUMNS, [[u] for u in units])):
        sheet = book.create_sheet(title)
        sheet.append(header)
        for row in rows:
            sheet.append(row)
        for cell in sheet[1]:
            cell.font = Font(bold=True)
        for column in sheet.columns:
            sheet.column_dimensions[column[0].column_letter].width = max(len(clean(c.value)) for c in column) + 3
        for cell in sheet["A"]:
            cell.number_format = "@"  # keep the leading zero of codes such as 01200003
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)


def editable(mapping, new_ledgers=(), new_divisions=()):
    """Rows for an editor: the saved mapping plus anything new in the exports."""
    ledgers = [[m.code, m.name, m.main_head, m.parent, m.head, m.status] for m in mapping.ledgers.values()]
    ledgers = [[r.code, r.name, "", "", "", NEW] for r in new_ledgers] + ledgers
    divisions = [[label, unit, mapping.division_status[key]] for key, (label, unit) in mapping.divisions.items()]
    return ledgers, [[label, UNALLOCATED, NEW] for label in new_divisions] + divisions


def save(path, ledger_rows, division_rows, units):
    """Check the edited rows, keep the old file as <name>_previous.xlsx, then replace it.

    A new ledger still without a head is left out, so it stays reported as not mapped.
    A row whose assignment changed is marked Confirmed.
    """
    path = Path(path)
    before = load(path)
    ledgers = []
    for row in ([clean(c) for c in r] for r in ledger_rows):
        old = before.ledgers.get(code_key(row[0]))
        if not old and not row[4]:
            continue
        if not old or (row[2:5] != [old.main_head, old.parent, old.head] and row[5] == old.status):
            row[5] = CONFIRMED
        ledgers.append(row)
    divisions = []
    for row in ([clean(c) for c in r] for r in division_rows):
        _, old_unit = before.divisions.get(text_key(row[0]), ("", UNALLOCATED))
        if row[1] != old_unit and row[2] == before.division_status.get(text_key(row[0]), NEW):
            row[2] = CONFIRMED
        divisions.append(row)

    # The file's order is the P&L's order, so undo any sorting on screen. New rows go last.
    ledger_order, division_order = list(before.ledgers), list(before.divisions)
    ledgers.sort(key=lambda r: ledger_order.index(code_key(r[0])) if code_key(r[0]) in before.ledgers
                 else len(ledger_order))
    divisions.sort(key=lambda r: division_order.index(text_key(r[0])) if text_key(r[0]) in before.divisions
                   else len(division_order))

    draft = path.with_name(f"{path.stem}_draft.xlsx")
    try:
        write(draft, ledgers, divisions, [clean(u) for u in units if clean(u)])
        load(draft)  # raises MappingError before the real file is touched
        shutil.copyfile(path, path.with_name(f"{path.stem}_previous.xlsx"))
        os.replace(draft, path)
    finally:
        draft.unlink(missing_ok=True)


def load(path):
    path = Path(path)
    book = openpyxl.load_workbook(path, data_only=True)  # small, read whole; leaves no open handle

    def read(title, columns):
        if title not in book.sheetnames:
            raise MappingError(f"{path.name}: tab '{title}' is missing")
        rows = list(book[title].iter_rows(values_only=True))
        header = [clean(c) for c in rows[0]]
        missing = [c for c in columns if c not in header]
        if missing:
            raise MappingError(f"{path.name} [{title}]: columns missing: {', '.join(missing)}")
        places = [header.index(c) for c in columns]
        for number, row in enumerate(rows[1:], 2):
            if any(clean(c) for c in row):
                yield f"{path.name} [{title}] row {number}", [row[p] for p in places]

    units = [clean(row[0]) for _, row in read("Business Units", UNIT_COLUMNS)]
    if len(set(units)) != len(units) or UNALLOCATED in units:
        raise MappingError(f"{path.name} [Business Units]: a unit is repeated, or '{UNALLOCATED}' is listed")

    ledgers = {}
    for where, row in read("Ledgers", LEDGER_COLUMNS):
        key = code_key(row[0])
        if not key or key in ledgers:
            raise MappingError(f"{where}: code '{clean(row[0])}' is blank or repeated")
        if not clean(row[4]):
            raise MappingError(f"{where}: Management Head is blank")
        code = str(int(row[0])) if isinstance(row[0], float) else clean(row[0])
        ledgers[key] = LedgerMap(code, *[clean(c) for c in row[1:]])

    divisions, status = {}, {}
    for where, row in read("Divisions", DIVISION_COLUMNS):
        label, unit = clean(row[0]), clean(row[1])
        if not label or text_key(label) in divisions:
            raise MappingError(f"{where}: division '{label}' is blank or repeated")
        if unit != UNALLOCATED and unit not in units:
            raise MappingError(f"{where}: '{unit}' is not in the Business Units tab")
        divisions[text_key(label)] = (label, unit)
        status[text_key(label)] = clean(row[2])
    return Mapping(ledgers, divisions, units, status)
