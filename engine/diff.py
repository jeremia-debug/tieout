"""Compare the P&L with the old GSheet, cell by cell, and explain each difference.

The old Apps Script's rules are replayed here on the same export files. A difference counts
as explained only when the replay gives exactly the number the GSheet shows; the entries the
two place differently are then the cause. Nothing is explained by guesswork.
"""

from collections import Counter, defaultdict
from dataclasses import dataclass
from decimal import Decimal

from .mapping import (COL_CODE, COL_LEDGER, COL_TOTAL, FIRST_ROW, HEAD_ROW, UNALLOCATED, clean, code_key,
                      gsheet_columns, gsheet_heads, text_key)
from .parser import ZERO
from .pnl import NO_DIVISION

PAISA = Decimal("0.01")
CATCH_ALL = "unmapped combos"

UNEXPLAINED = "UNEXPLAINED"
UNTAGGED = "Untagged entries dropped by old script"
SKIPPED = "Ledger not in GSheet: entries dropped"
MERGED = "Ledger not in GSheet: entries added to the ledger above it"
NOT_LISTED = "Ledger not in GSheet"
SAME_NAME = "Two ledgers share a name: old script used one head for both"
HEAD_CHANGED = "Head differs in mapping.xlsx"
UNIT_CHANGED = "Business unit differs in mapping.xlsx"


@dataclass
class Difference:
    area: str
    code: str
    ledger: str
    column: str
    gsheet: Decimal
    ours: Decimal
    cause: str

    @property
    def gap(self):
        return self.ours - self.gsheet


@dataclass
class Replayed:
    """Where we put an entry, and where the old script put it (old_code None = dropped)."""

    placed: object
    head: str
    old_code: object
    old_head: str
    old_unit: str
    cause: str


def money(value):
    return Decimal(str(value)).quantize(PAISA) if value not in (None, "") else ZERO


def replay(pnl, ledger_files, workings):
    main, master = workings["Main P&L"], workings["Master Sheet"]
    division_cols, unit_cols = gsheet_columns(main)
    sheet_names = {code_key(r[COL_CODE]): clean(r[COL_LEDGER]) for r in main[FIRST_ROW:] if clean(r[COL_CODE])}

    # The old script looked heads up by name alone, so the last of two equal names won.
    listed_heads = gsheet_heads(master)
    head_by_name = {text_key(name): head for _, name, head in listed_heads}
    repeated = {n for n, c in Counter(text_key(name) for _, name, _ in listed_heads).items() if c > 1}

    ours = {id(p.entry): p for p in pnl.placed}
    head_of = {code_key(r.ledger.code): r.ledger.head for r in pnl.rows}
    replayed = []
    for ledger_file in ledger_files:
        current = None  # a heading was recognised only if its code is in Main P&L
        for ledger in ledger_file.ledgers:
            key = code_key(ledger.code)
            if key in sheet_names:
                current = key
            for entry in ledger.entries:
                p = ours.get(id(entry))
                if p is None:
                    continue  # blocked duplicate, reported separately
                old_code, cause = current, ""
                if current is None:
                    cause = SKIPPED
                elif not entry.division and not entry.sub_division:
                    old_code, cause = None, UNTAGGED
                elif current != key:
                    cause = MERGED
                sheet_unit = division_cols.get(text_key(p.division), ("", "", 0))[1]
                old_unit = sheet_unit if sheet_unit in unit_cols else UNALLOCATED
                name = text_key(sheet_names.get(old_code, ""))
                old_head = head_by_name.get(name, "Unmapped Parent")
                if not cause and old_unit != p.unit:
                    cause = UNIT_CHANGED
                elif not cause and old_head != head_of[key]:
                    cause = SAME_NAME if name in repeated else HEAD_CHANGED
                replayed.append(Replayed(p, head_of[key], old_code, old_head, old_unit, cause))
    return replayed


def compare(pnl, ledger_files, workings):
    """Return (differences, cells compared by area, replayed entries)."""
    main, master = workings["Main P&L"], workings["Master Sheet"]
    division_cols, unit_cols = gsheet_columns(main)
    replayed = replay(pnl, ledger_files, workings)
    names = {code_key(r.ledger.code): r.ledger.name for r in pnl.rows}
    differences, counts = [], {}

    def check(area, sheet, our_key, old_key, extra=()):
        """Compare {cell: amount} from the GSheet with ours; a cell is (code, column)."""
        ours, old, causes = defaultdict(lambda: ZERO), defaultdict(lambda: ZERO), defaultdict(set)
        for r in replayed:
            mine, theirs = our_key(r), old_key(r) if r.old_code is not None else None
            ours[mine] += r.placed.net
            if theirs is not None:
                old[theirs] += r.placed.net
            if mine != theirs:
                causes[mine].add(r.cause)
                causes[theirs].add(r.cause)
        cells = set(sheet) | set(ours) | set(old) | set(extra)
        counts[area] = len(cells)
        for cell in sorted(cells):
            shown, mine, theirs = (v.quantize(PAISA) for v in (sheet.get(cell, ZERO), ours[cell], old[cell]))
            if shown != mine:
                cause = "; ".join(sorted(causes[cell])) if shown == theirs else ""
                differences.append(Difference(area, cell[0], names.get(cell[0], ""), cell[1],
                                              shown, mine, cause or UNEXPLAINED))
            elif shown != theirs:
                raise AssertionError(f"The replay is wrong for a cell that matches: {area} {cell}")

    # 1. Main P&L: every number in the sheet, ledger by ledger
    erp, totals, divisions, units = {}, {}, {}, {}
    erp_columns = {c: clean(main[HEAD_ROW][c]) for c in (6, 7, 8)}
    for row in main[FIRST_ROW:]:
        code = code_key(row[COL_CODE]) or clean(row[COL_LEDGER])
        if not code and any(isinstance(v, (int, float)) and v for v in row[6:]):
            code = "(no code)"
        if not code:
            continue
        for column, label in erp_columns.items():
            erp[code, label] = money(row[column])
        totals[code, "Ledger Total"] = money(row[COL_TOTAL])
        unmapped = ZERO
        for key, (label, unit, column) in division_cols.items():
            divisions[code, key] = money(row[column])
            if unit not in unit_cols:
                unmapped += money(row[column])
        for unit, column in unit_cols.items():
            units[code, unit] = money(row[column])
        units[code, UNALLOCATED] = unmapped  # the GSheet has no total for these

    ours_erp = {}
    for row in pnl.rows:
        code = code_key(row.ledger.code)
        ours_erp.update(zip([(code, label) for label in erp_columns.values()],
                            (row.erp_debit, row.erp_credit, row.erp_net)))
    listed = {code for code, _ in erp}
    area = "Main P&L: ERP columns"
    counts[area] = len(set(erp) | set(ours_erp))
    for cell in sorted(set(erp) | set(ours_erp)):
        shown, mine = erp.get(cell, ZERO), ours_erp.get(cell, ZERO).quantize(PAISA)
        if shown != mine:
            differences.append(Difference(area, cell[0], names.get(cell[0], ""), cell[1], shown, mine,
                                          UNEXPLAINED if cell[0] in listed else NOT_LISTED))

    codes = {code_key(r.ledger.code) for r in pnl.rows}
    check("Main P&L: ledger total", totals,
          lambda r: (r.placed.code, "Ledger Total"), lambda r: (r.old_code, "Ledger Total"),
          [(c, "Ledger Total") for c in codes])

    def old_division(r):
        key = text_key(r.placed.division)
        return r.old_code, key if key in division_cols else CATCH_ALL

    check("Main P&L: division columns", divisions,
          lambda r: (r.placed.code, text_key(r.placed.division)), old_division,
          [(c, text_key(NO_DIVISION)) for c in codes])
    check("Main P&L: business unit totals", units,
          lambda r: (r.placed.code, r.placed.unit), lambda r: (r.old_code, r.old_unit),
          [(c, u) for c in codes for u in pnl.unit_columns])

    # 2. Master Sheet data, which feeds the display tabs
    start = next(i for i, r in enumerate(master) if clean(r[0]) == "BU") + 1
    monthly, heads = defaultdict(lambda: ZERO), defaultdict(lambda: ZERO)
    for r in master[start:]:
        if clean(r[0]):
            unit = clean(r[0]) if clean(r[0]) in unit_cols else UNALLOCATED
            monthly[code_key(clean(r[2]).split()[-1]), f"{unit} / {clean(r[3])}"] += money(r[6])
            heads[clean(r[1]), unit] += money(r[6])

    def month(r):
        return r.placed.entry.date.strftime("%b")

    check("Master Sheet: unit by month", monthly,
          lambda r: (r.placed.code, f"{r.placed.unit} / {month(r)}"),
          lambda r: (r.old_code, f"{r.old_unit} / {month(r)}"))
    check("Master Sheet: management heads", heads,
          lambda r: (r.head, r.placed.unit), lambda r: (r.old_head, r.old_unit))

    labels = {text_key(label): label for label, _ in pnl.division_columns}
    for d in differences:
        if d.area == "Main P&L: division columns":
            d.column = labels.get(d.column, d.column)
    return differences, counts, replayed


def cause_summary(replayed):
    """[(cause, entries, net of those entries, effect on profit)], from the entries themselves."""
    groups = defaultdict(list)
    for r in replayed:
        if r.cause:
            groups[r.cause].append(r)
    return [(cause, len(found), sum((r.placed.net for r in found), ZERO),
             sum((r.placed.net for r in found if r.old_code is None), ZERO))
            for cause, found in groups.items()]
