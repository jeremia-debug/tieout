"""Stage 2: build the P&L workbook and compare it with the GSheet.

Usage: py run_stage2.py "ledger export folder"
Needs config/mapping.xlsx (see extract_mapping.py).
"""

import sys
from collections import Counter
from pathlib import Path

from engine import diff, mapping, pipeline
from engine.parser import ZERO, ParseError, load_all
from engine.pnl import AllocationError
from engine.report import rupees, table

ROOT = Path(__file__).parent
MAPPING = ROOT / "config" / "mapping.xlsx"
OUTPUT = ROOT / "stage2_output" / "TieOut_PnL.xlsx"


def main(folder):
    if not MAPPING.exists():
        sys.exit(f'STOPPED: {MAPPING} not found. Run: py extract_mapping.py "{folder}"')
    maps = mapping.load(MAPPING)
    run = pipeline.compute(load_all(folder), maps)
    pnl, names, total = run.pnl, run.ledgers, run.profit

    print(f"STAGE 2: P&L BUILDER  {run.date_range}")
    status = Counter(r.status for r in run.results)
    table("1. BUILD", ["Measure", "Value"], [
        ["Ledgers in the P&L", len(pnl.rows)],
        ["Entries read / placed", f"{run.entry_count} / {len(pnl.placed)}"],
        ["Ledgers blocked and left out", status["BLOCKED"]],
        ["Ledgers not in mapping.xlsx", len(pnl.new_ledgers)],
        ["Ledgers with a suggested head to confirm", sum(r.ledger.status == mapping.SUGGESTED for r in pnl.rows)],
        ["Profit for the period (ledger files)", rupees(total)],
    ])
    by_unit = [[u, rupees(amount)] for u, amount in pipeline.unit_totals(pnl)]
    table("2. LOCK 2: PASSED, every ledger total equals its business units plus Unallocated",
          ["Business unit", "Net"], by_unit + [["TOTAL", rupees(total)]])

    table("3. ENTRIES IN UNALLOCATED", ["Reason", "Division", "Ledger", "Voucher", "Net"],
          [[p.problem, p.division, names[p.code].name, p.entry.voucher, rupees(p.net)] for p in run.unallocated])

    if run.differences is not None:
        differences, counts, replayed = run.differences, run.diff_counts, run.replayed
        found = Counter(d.area for d in differences)
        unexplained = Counter(d.area for d in differences if d.cause == diff.UNEXPLAINED)
        table("4. GSHEET DIFF: CELLS COMPARED TO THE PAISA", ["Area", "Compared", "Match", "Differ", "Unexplained"],
              [[a, n, n - found[a], found[a], unexplained[a]] for a, n in counts.items()]
              + [["TOTAL", sum(counts.values()), sum(counts.values()) - len(differences), len(differences),
                  sum(unexplained.values())]])
        summary = diff.cause_summary(replayed)
        old_total = sum((r.placed.net for r in replayed if r.old_code is not None), ZERO)
        table("5. ROOT CAUSES", ["Cause", "Entries", "Net of entries", "Effect on profit"],
              [[c, n, rupees(net), rupees(effect)] for c, n, net, effect in summary])
        table("6. PROFIT BRIDGE", ["", "Amount"],
              [["GSheet profit", rupees(old_total)]] + [[c, rupees(e)] for c, _, _, e in summary if e]
              + [["TieOut profit", rupees(total)]])
        table("7. EVERY DIFFERENCE", ["Area", "Code / head", "Ledger", "Column", "GSheet", "TieOut", "Gap", "Cause"],
              [[d.area, d.code, d.ledger, d.column, rupees(d.gsheet), rupees(d.ours), rupees(d.gap), d.cause]
               for d in differences])
    else:
        print("\nNo GSheet workings in the folder, so the diff was skipped.")

    OUTPUT.parent.mkdir(exist_ok=True)
    try:
        pipeline.workbook(run).save(OUTPUT)
    except PermissionError:
        sys.exit(f"STOPPED: close {OUTPUT.name} in Excel and run again")
    print(f"\nWorkbook written to {OUTPUT}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    try:
        main(sys.argv[1])
    except (ParseError, mapping.MappingError, AllocationError) as error:
        sys.exit(f"STOPPED: {error}")
