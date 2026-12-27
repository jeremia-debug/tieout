"""The full run, shared by run_stage2.py and the Streamlit app.

load_all() -> compute() -> Run, then workbook() or the table functions below.
"""

from collections import defaultdict
from dataclasses import dataclass, replace
from decimal import Decimal

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import diff, mapping
from .mapping import UNALLOCATED
from .parser import ZERO
from .pnl import NO_DIVISION, UNMAPPED_HEAD, build
from .reconcile import grand_total_checks, reconcile
from .report import (EXCEPTION_COLUMNS, MONEY, RECONCILIATION_COLUMNS, add_sheet, control_exceptions,
                     entry_exception, reconciliation_rows, with_actions)

NAVY = PatternFill("solid", fgColor="1F3864")
GREY = PatternFill("solid", fgColor="E7E9EE")
WHITE_BOLD, BOLD = Font(bold=True, color="FFFFFF"), Font(bold=True)

TRACE_COLUMNS = ["Code", "Ledger", "Management Head", "Business Unit", "Division - Sub-Division", "Date", "Month",
                 "Voucher", "Voucher type", "Document no.", "Account", "Debit", "Credit", "Net", "File", "Row"]
DIFF_COLUMNS = ["Area", "Code / head", "Ledger", "Column", "GSheet", "TieOut", "Gap", "Cause"]


@dataclass
class Run:
    date_range: str
    file_count: int
    entry_count: int  # entries handed to the P&L builder
    erp_profit: Decimal
    results: list
    duplicates: list
    file_checks: list
    control_failures: list
    pnl: object
    differences: list | None  # None when there is no GSheet to compare with
    diff_counts: dict
    replayed: list

    @property
    def profit(self):
        return sum((r.total for r in self.pnl.rows), ZERO)

    @property
    def unallocated(self):
        return [p for p in self.pnl.placed if p.unit == UNALLOCATED]

    @property
    def ledgers(self):
        return {mapping.code_key(r.ledger.code): r.ledger for r in self.pnl.rows}


def compute(loaded, maps):
    """Reconcile, build the P&L and compare it. Raises AllocationError if Lock 2 fails."""
    ledger_files, erp, workings = loaded
    results, duplicates, used, control_failures = reconcile(ledger_files, erp)
    pnl = build(results, used, maps)
    differences, counts, replayed = (diff.compare(pnl, ledger_files, workings) if workings else (None, {}, []))
    return Run(erp.date_range.strip("[]"), len(ledger_files), len(used),
               sum((line.credit - line.debit for line in erp.lines.values()), ZERO),
               results, duplicates, grand_total_checks(ledger_files), control_failures,
               pnl, differences, counts, replayed)


def summary(run):
    """Headline figures. A ledger's gap is its debit gap plus its credit gap, ignoring sign."""
    def group(*statuses):
        found = [r for r in run.results if r.status in statuses]
        return len(found), sum((abs(r.debit_gap) + abs(r.credit_gap) for r in found), ZERO)

    return {
        "ledgers": len(run.results),
        "matched": group("MATCHED")[0],
        "rounding": group("ROUNDING"),
        "material": group("MATERIAL"),
        "stopped": group("BLOCKED", "NOT IN ERP", "NO LEDGER FILE")[0],
        "unallocated": (len(run.unallocated), sum((p.net for p in run.unallocated), ZERO)),
        "profit": run.profit,
        "erp_profit": run.erp_profit,
    }


def unit_totals(pnl):
    return [(u, sum((r.units.get(u, ZERO) for r in pnl.rows), ZERO)) for u in pnl.unit_columns]


def exception_rows(run):
    ledgers = run.ledgers
    rows = [entry_exception("Untagged entry" if p.division == NO_DIVISION else "Unassigned division",
                            ledgers[p.code].code, ledgers[p.code].name, p.entry,
                            p.problem if p.division == NO_DIVISION else f"{p.problem}: {p.division}")
            for p in run.unallocated]
    rows += [["Ledger not mapped", r.code, r.name, "", "", "", "", None, None, UNMAPPED_HEAD]
             for r in run.pnl.new_ledgers]
    rows += [["Confirm mapping", r.ledger.code, r.ledger.name, "", "", "mapping.xlsx", "", None, None,
              f"Suggested head: {r.ledger.head}"] for r in run.pnl.rows if r.ledger.status == mapping.SUGGESTED]
    return with_actions(rows + control_exceptions(run.results, run.duplicates, run.file_checks, run.control_failures))


def trace_rows(run):
    ledgers = run.ledgers
    return [[ledgers[p.code].code, ledgers[p.code].name, ledgers[p.code].head, p.unit, p.division, p.entry.date,
             p.entry.date.strftime("%b %Y"), p.entry.voucher, p.entry.voucher_type, p.entry.document_no,
             p.entry.account, float(p.entry.debit), float(p.entry.credit), float(p.net), p.entry.file, p.entry.row]
            for p in run.pnl.placed]


def diff_rows(run):
    return [[d.area, d.code, d.ledger, d.column, float(d.gsheet), float(d.ours), float(d.gap), d.cause]
            for d in run.differences or []]


def without_entries(pnl):
    """The P&L rows alone: small, for screens that do not need the vouchers."""
    return replace(pnl, placed=[])


def pnl_view(pnl, by_head=False, units=(), divisions=False):
    """Return (columns, rows) for the screen.

    With units chosen, only those business units (and their divisions) are counted, and the
    ERP columns are left out because the ERP has no split by unit.
    """
    chosen = [u for u in pnl.unit_columns if not units or u in units]
    split = [label for label, unit in pnl.division_columns if unit in chosen] if divisions else []
    names = ["Management Head"] if by_head else ["Management Head", "Ledger", "Code"]
    erp = [] if units else ["Debits for the period", "Credits for the period", "Net Bal.", "Validation"]
    columns = names + erp + ["Selected total" if units else "Ledger Total"] + split + chosen

    groups = defaultdict(list)
    for row in pnl.rows:
        groups[row.ledger.head if by_head else row.ledger.code].append(row)
    if by_head:
        def number(head):
            digits = head.split(".")[0]
            return (int(digits) if digits.isdigit() else 999, head)
        groups = {head: groups[head] for head in sorted(groups, key=number)}

    rows = []
    for members in groups.values():
        ledger = members[0].ledger

        def add(value):
            return float(sum((value(r) for r in members), ZERO))

        cells = [ledger.head] if by_head else [ledger.head, ledger.name, ledger.code]
        if not units:
            cells += [add(lambda r: r.erp_debit), add(lambda r: r.erp_credit), add(lambda r: r.erp_net),
                      add(lambda r: r.total - r.erp_net)]
        cells.append(add(lambda r: sum((r.units.get(u, ZERO) for u in chosen), ZERO)))
        cells += [add(lambda r, d=d: r.divisions.get(d, ZERO)) for d in split]
        cells += [add(lambda r, u=u: r.units.get(u, ZERO)) for u in chosen]
        rows.append(cells)
    return columns, rows


def pnl_sheet(book, pnl, date_range):
    """Same column order as the GSheet's Main P&L, plus Unallocated and a live Lock 2 check."""
    sheet = book.create_sheet("Main P&L")
    fixed = ["Main Head", "Parent Account", "Management Head", "Ledger mapped", "Sub Parent Account", "Code",
             "Debits for the period", "Credits for the period", "Net Bal.", "Validation", "Ledger Total"]
    divisions = [label for label, _ in pnl.division_columns]
    sheet.append(["Main P&L"])
    sheet.append([date_range.strip("[]") + ". Net = credits less debits. Validation = ledger files less ERP P&L."])
    sheet.append([None] * len(fixed) + [unit for _, unit in pnl.division_columns]
                 + ["Business unit totals"] * len(pnl.unit_columns))
    sheet.append(fixed + divisions + pnl.unit_columns + ["Lock 2 check"])
    head_row, first_unit = 4, len(fixed) + len(divisions) + 1
    last_unit = first_unit + len(pnl.unit_columns) - 1
    span = f"{get_column_letter(first_unit)}{{0}}:{get_column_letter(last_unit)}{{0}}"

    group, ledger_rows = None, []
    for row in pnl.rows:
        ledger = row.ledger
        if ledger.parent != group:
            group = ledger.parent
            sheet.append([ledger.main_head, group])
            for cell in sheet[sheet.max_row][:last_unit + 1]:
                cell.font, cell.fill = BOLD, GREY
        mapped = {"New": "NOT MAPPED", mapping.SUGGESTED: "Confirm"}.get(ledger.status, "Mapped")
        number = sheet.max_row + 1
        sheet.append([ledger.main_head, ledger.parent, ledger.head, mapped, ledger.name, ledger.code,
                      float(row.erp_debit), float(row.erp_credit), float(row.erp_net),
                      float(row.total - row.erp_net), float(row.total)]
                     + [float(row.divisions.get(d, ZERO)) or None for d in divisions]
                     + [float(row.units.get(u, ZERO)) or None for u in pnl.unit_columns]
                     + [f"=ROUND(K{number}-SUM({span.format(number)}),2)"])
        ledger_rows.append(number)

    total = sheet.max_row + 1
    sheet.append(["Profit for the period"])
    for column in range(7, last_unit + 1):
        letter = get_column_letter(column)
        sheet.cell(total, column, f"=SUM({letter}{head_row + 1}:{letter}{total - 1})")
    sheet.cell(total, last_unit + 1, f"=ROUND(K{total}-SUM({span.format(total)}),2)")

    sheet["A1"].font = Font(bold=True, size=14)
    for number in (head_row - 1, head_row, total):
        for cell in sheet[number][:last_unit + 1]:
            cell.font, cell.fill = WHITE_BOLD, NAVY
            cell.alignment = Alignment(wrap_text=number != total, vertical="center")
    for line in sheet.iter_rows(min_row=head_row + 1, min_col=7, max_col=last_unit + 1):
        for cell in line:
            cell.number_format = MONEY
    for column in range(1, last_unit + 2):
        width = {1: 20, 2: 34, 3: 34, 4: 12, 5: 48, 6: 18}.get(column, 17)
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.row_dimensions[head_row].height = 32
    sheet.freeze_panes = sheet.cell(head_row + 1, 7)


def workbook(run):
    book = openpyxl.Workbook()
    book.remove(book.active)
    pnl_sheet(book, run.pnl, run.date_range)
    add_sheet(book, "Reconciliation", RECONCILIATION_COLUMNS, reconciliation_rows(run.results))
    add_sheet(book, "Exceptions", EXCEPTION_COLUMNS, exception_rows(run))
    add_sheet(book, "Trace Detail", TRACE_COLUMNS, trace_rows(run))
    trace = book["Trace Detail"]
    for cell in trace["F"][1:]:
        cell.number_format = "dd/mm/yyyy"
    trace.column_dimensions["F"].width = 13
    if run.differences is not None:
        add_sheet(book, "GSheet Diff", DIFF_COLUMNS, diff_rows(run))
    return book
