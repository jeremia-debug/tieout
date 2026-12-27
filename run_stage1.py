"""Stage 1: parse an export folder, reconcile it, print a summary and write an Excel report.

Usage: python run_stage1.py "ledger export folder"
"""

import sys
from collections import Counter
from pathlib import Path

import openpyxl

from engine.parser import ZERO, ParseError, load_folder
from engine.reconcile import THRESHOLD, UNALLOCATED, division_of, grand_total_checks, reconcile
from engine.report import (EXCEPTION_COLUMNS, RECONCILIATION_COLUMNS, add_sheet, control_exceptions, entry_exception,
                           reconciliation_rows, rupees, table, with_actions)

OUTPUT = Path(__file__).parent / "stage1_output" / "stage1_report.xlsx"


def main(folder):
    ledger_files, pnl = load_folder(folder)
    results, duplicates, used, control_failures = reconcile(ledger_files, pnl)
    status = Counter(r.status for r in results)

    print(f"STAGE 1: PARSER AND RECONCILIATION  {pnl.date_range}")
    table("1. LEDGERS PARSED vs ERP P&L", ["Measure", "Count"], [
        ["Ledger files read", len(ledger_files)],
        ["Ledger blocks read", sum(len(f.ledgers) for f in ledger_files)],
        ["Unique ledger codes", len({b.code for f in ledger_files for b in f.ledgers})],
        ["ERP P&L lines with amounts", len(pnl.lines)],
        ["Entries counted", len(used)],
        ["Matched exactly", status["MATCHED"]],
        [f"Rounding only (up to Rs {THRESHOLD})", status["ROUNDING"]],
        [f"Material gap (over Rs {THRESHOLD})", status["MATERIAL"]],
        ["Blocked (duplicate with entries)", status["BLOCKED"]],
        ["In files but not in ERP P&L (new)", status["NOT IN ERP"]],
        ["In ERP P&L but no file (missing)", status["NO LEDGER FILE"]],
    ])

    def gap_rows(wanted):
        return [[r.code, r.name, side, rupees(mine), rupees(erp), rupees(mine - erp), r.note]
                for r in results if r.status == wanted
                for side, mine, erp in (("Debit", r.ledger_debit, r.erp_debit),
                                        ("Credit", r.ledger_credit, r.erp_credit))
                if abs(mine - erp) >= 0.01]

    gap_header = ["Code", "Ledger", "Side", "Ledger files", "ERP P&L", "Gap", "Note"]
    table("2. MATERIAL GAPS", gap_header, gap_rows("MATERIAL"))

    unallocated = [(c, n, e) for c, n, e in used if division_of(e) == UNALLOCATED]
    table(f"3. ENTRIES ROUTED TO '{UNALLOCATED}' (kept in totals)",
          ["Voucher", "Document no.", "Code", "Ledger", "Net (Cr - Dr)"],
          [[e.voucher, e.document_no, c, n, rupees(e.credit - e.debit)] for c, n, e in unallocated])
    print(f"  Total: {len(unallocated)} entries, net {rupees(sum((e.credit - e.debit for _, _, e in unallocated), ZERO))}")

    totals_checks = grand_total_checks(ledger_files)
    table("4a. GRAND TOTAL ROWS", ["File", "Row", "Result"], [[f, r or "-", m] for f, r, m in totals_checks])
    table("4b. LEDGERS FOUND IN MORE THAN ONE FILE", ["Code", "Ledger", "Files", "Action"],
          [[c, n, len(f), "BLOCKED, not summed" if b else "flagged; no entries to double count"]
           for c, n, f, b in duplicates])

    table(f"5. ROUNDING VARIANCES (up to Rs {THRESHOLD})", gap_header, gap_rows("ROUNDING"))

    # Cross-checks: period profit, from three directions.
    erp_lines = sum((l.credit - l.debit for l in pnl.lines.values()), ZERO)
    from_files = sum((r.ledger_credit - r.ledger_debit for r in results), ZERO)
    checks = [["Ledger files", rupees(from_files)], ["Sum of ERP P&L lines", rupees(erp_lines)]]
    if pnl.stated_profit is not None:
        # The ERP prints profit in the debit column, so it parses as a positive number.
        checks.append(["ERP's printed 'Profit for the period'", rupees(pnl.stated_profit)])
        difference = erp_lines - pnl.stated_profit
        same = [f"{l.name} ({l.code})" for l in pnl.lines.values()
                if difference and abs(abs(l.credit - l.debit) - abs(difference)) < 0.01]
        checks.append(["Lines minus printed profit", rupees(difference)])
        if same:
            checks.append(["  same amount as", "; ".join(same)])
    table("6. PERIOD PROFIT CROSS-CHECK", ["Source", "Amount"], checks)
    table("7. OTHER CONTROL FAILURES", ["Problem"], [[c] for c in control_failures])

    book = openpyxl.Workbook()
    book.remove(book.active)
    add_sheet(book, "Reconciliation", RECONCILIATION_COLUMNS, reconciliation_rows(results))
    add_sheet(book, "Exceptions", EXCEPTION_COLUMNS,
              with_actions([entry_exception("Untagged entry", c, n, e, "No division or sub-division")
                            for c, n, e in unallocated]
                           + control_exceptions(results, duplicates, totals_checks, control_failures)))
    OUTPUT.parent.mkdir(exist_ok=True)
    book.save(OUTPUT)
    print(f"\nReport written to {OUTPUT}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    try:
        main(sys.argv[1])
    except ParseError as error:
        sys.exit(f"STOPPED: {error}")
