"""Build the P&L from reconciled entries. Net is credit minus debit."""

from collections import defaultdict
from dataclasses import dataclass, field
from decimal import Decimal

from .mapping import UNALLOCATED, LedgerMap, code_key, text_key
from .parser import ZERO

NO_DIVISION = "No division tag"
UNMAPPED_HEAD = "UNMAPPED - add to mapping.xlsx"


class AllocationError(Exception):
    """Lock 2 failed: some amount is not in exactly one business unit column."""


@dataclass
class Row:
    ledger: LedgerMap
    erp_debit: object
    erp_credit: object
    total: object
    status: str
    divisions: dict = field(default_factory=lambda: defaultdict(Decimal))
    units: dict = field(default_factory=lambda: defaultdict(Decimal))

    @property
    def erp_net(self):
        return self.erp_credit - self.erp_debit


@dataclass
class Placed:
    """Where one entry landed."""

    code: str
    entry: object
    division: str
    unit: str
    problem: str = ""

    @property
    def net(self):
        return self.entry.credit - self.entry.debit


@dataclass
class ProfitAndLoss:
    rows: list
    placed: list
    division_columns: list  # (label, business unit)
    unit_columns: list
    new_ledgers: list


def place(code, entry, mapping):
    if not entry.division or not entry.sub_division:
        return Placed(code, entry, NO_DIVISION, UNALLOCATED, "No division or sub-division")
    label = f"{entry.division} - {entry.sub_division}"
    if text_key(label) not in mapping.divisions:
        return Placed(code, entry, label, UNALLOCATED, "New division, not in mapping.xlsx")
    label, unit = mapping.divisions[text_key(label)]
    return Placed(code, entry, label, unit,
                  "Division has no business unit in mapping.xlsx" if unit == UNALLOCATED else "")


def build(results, entries, mapping):
    """results and entries come from reconcile(); blocked duplicates are already excluded."""
    placed = [place(code_key(code), entry, mapping) for code, _, entry in entries]
    by_code = {code_key(r.code): r for r in results}

    new_ledgers = [r for key, r in by_code.items() if key not in mapping.ledgers]
    ledgers = dict(mapping.ledgers)
    for r in new_ledgers:
        ledgers[code_key(r.code)] = LedgerMap(r.code, r.name, "", "", UNMAPPED_HEAD, "New")

    rows = {}
    for key, ledger in ledgers.items():
        r = by_code.get(key)
        rows[key] = (Row(ledger, r.erp_debit, r.erp_credit, r.ledger_credit - r.ledger_debit, r.status)
                     if r else Row(ledger, ZERO, ZERO, ZERO, "NOT IN THIS EXPORT"))
    for item in placed:
        rows[item.code].divisions[item.division] += item.net
        rows[item.code].units[item.unit] += item.net

    columns = list(mapping.divisions.values())
    known = {label for label, _ in columns}
    extra = dict.fromkeys(p.division for p in placed if p.division not in known and p.division != NO_DIVISION)
    columns += [(label, UNALLOCATED) for label in extra] + [(NO_DIVISION, UNALLOCATED)]

    pnl = ProfitAndLoss(list(rows.values()), placed, columns, mapping.units + [UNALLOCATED], new_ledgers)
    lock_allocation(pnl, len(entries))
    return pnl


def lock_allocation(pnl, entry_count):
    """Lock 2, exact to the last decimal. Row totals come from the reconciliation, not from
    the columns, so the two sides are independent."""
    if len(pnl.placed) != entry_count:
        raise AllocationError(f"{entry_count} entries read but {len(pnl.placed)} placed")
    for row in pnl.rows:
        for kind, cells, columns in (("business units", row.units, pnl.unit_columns),
                                     ("divisions", row.divisions, [label for label, _ in pnl.division_columns])):
            shown = sum((cells.get(c, ZERO) for c in columns), ZERO)
            if shown != row.total:
                raise AllocationError(f"{row.ledger.code} {row.ledger.name}: total {row.total} "
                                      f"but {kind} add to {shown}")
