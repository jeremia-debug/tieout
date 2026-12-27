"""Compare parsed ledgers with the ERP P&L.

Amounts are period movements in base currency. Net is credit minus debit.
"""

from collections import defaultdict
from dataclasses import dataclass

from .parser import ZERO

THRESHOLD = 2  # rupees: larger gaps are material
UNALLOCATED = "Unallocated"


@dataclass
class Result:
    code: str
    name: str
    status: str  # MATCHED, ROUNDING, MATERIAL, BLOCKED, NOT IN ERP, NO LEDGER FILE
    ledger_debit: object
    ledger_credit: object
    erp_debit: object
    erp_credit: object
    note: str = ""

    @property
    def debit_gap(self):
        return self.ledger_debit - self.erp_debit

    @property
    def credit_gap(self):
        return self.ledger_credit - self.erp_credit


def division_of(entry):
    """An entry missing either tag is kept, under Unallocated."""
    if entry.division and entry.sub_division:
        return f"{entry.division} - {entry.sub_division}"
    return UNALLOCATED


def totals(entries):
    return sum((e.debit for e in entries), ZERO), sum((e.credit for e in entries), ZERO)


def month_hint(entries, gap):
    """Say so when a gap equals one month's debits or credits."""
    months = defaultdict(list)
    for entry in entries:
        if hasattr(entry.date, "strftime"):
            months[(entry.date.year, entry.date.month, entry.date.strftime("%b %Y"))].append(entry)
    for key in sorted(months):
        for side, value in zip(("debits", "credits"), totals(months[key])):
            if value and abs(abs(gap) - value) <= THRESHOLD:
                return f"gap equals all {key[2]} {side}"
    return ""


def reconcile(ledger_files, pnl):
    blocks = defaultdict(list)
    single_ledger_files = set()  # the ERP prints only a Grand Total in these, no Sub Total
    for ledger_file in ledger_files:
        if len(ledger_file.ledgers) == 1 and ledger_file.grand_total:
            single_ledger_files.add(ledger_file.file)
        for ledger in ledger_file.ledgers:
            blocks[ledger.code].append(ledger)

    results, duplicates, entries_used, control_failures = [], [], [], []

    for code, found in blocks.items():
        erp = pnl.lines.get(code)
        with_entries = [b for b in found if any(e.debit or e.credit for e in b.entries)]
        blocked = len(with_entries) > 1
        if len(found) > 1:
            duplicates.append((code, found[0].name, [b.file for b in found], blocked))

        for block in found:
            debit, credit = totals(block.entries)
            if block.subtotal and (
                abs(block.opening_debit + debit - block.subtotal[0]) > THRESHOLD
                or abs(block.opening_credit + credit - block.subtotal[1]) > THRESHOLD
            ):
                control_failures.append(f"{block.file}: {block.name} {code} does not add to its Sub Total")
            elif not block.subtotal and block.file not in single_ledger_files:
                control_failures.append(f"{block.file}: {block.name} {code} has no Sub Total")

        # A blocked ledger is never summed; otherwise at most one block has entries.
        entries = [] if blocked else [e for b in with_entries for e in b.entries]
        entries_used += [(code, found[0].name, e) for e in entries]
        debit, credit = totals(entries)
        erp_debit, erp_credit = (erp.debit, erp.credit) if erp else (ZERO, ZERO)

        note = ""
        if blocked:
            status = "BLOCKED"
            note = "entries in " + ", ".join(b.file for b in with_entries)
        elif erp is None and (debit or credit):
            status = "NOT IN ERP"
        else:
            gap = max(abs(debit - erp_debit), abs(credit - erp_credit))
            status = "MATERIAL" if gap > THRESHOLD else "ROUNDING" if gap >= 0.01 else "MATCHED"
            if status == "MATERIAL":
                note = month_hint(entries, (debit - erp_debit) or (credit - erp_credit))
        results.append(Result(code, found[0].name, status, debit, credit, erp_debit, erp_credit, note))

    for code, line in pnl.lines.items():
        if code not in blocks and (line.debit or line.credit):
            results.append(Result(code, line.name, "NO LEDGER FILE", ZERO, ZERO, line.debit, line.credit))

    return results, duplicates, entries_used, control_failures


def grand_total_checks(ledger_files):
    """Compare each file's Grand Total with the opening balances and entries parsed from it."""
    checks = []
    for f in ledger_files:
        if f.grand_total is None:
            checks.append((f.file, None, "no Grand Total row"))
            continue
        debit, credit = totals([e for b in f.ledgers for e in b.entries])
        debit_gap = f.grand_total[0] - debit - sum((b.opening_debit for b in f.ledgers), ZERO)
        credit_gap = f.grand_total[1] - credit - sum((b.opening_credit for b in f.ledgers), ZERO)
        message = "ignored; agrees with its ledgers"
        if max(abs(debit_gap), abs(credit_gap)) > THRESHOLD:
            message = (f"ignored; DIFFERS from its ledgers: debit {debit_gap:,.2f}, "
                       f"credit {credit_gap:,.2f}")
        checks.append((f.file, f.grand_total_row, message))
    return checks
