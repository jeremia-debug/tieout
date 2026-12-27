"""Printing and Excel helpers shared by the stage runners."""

from openpyxl.styles import Font

MONEY = "#,##,##0.00;[Red]-#,##,##0.00"
EXCEPTION_COLUMNS = ["Type", "Code", "Ledger", "Voucher", "Document no.", "File", "Row", "Debit", "Credit", "Note", "Action"]

# Most urgent first; this is also the order they are listed in.
ACTIONS = {
    "Material gap": "Ask finance; re-export this ledger and the P&L one after the other",
    "Blocked": "Remove one of the files holding this ledger, then refresh",
    "Not in erp": "Check this ledger's grouping in the ERP and re-export the P&L",
    "No ledger file": "Export this ledger from the ERP, then refresh",
    "Ledger not mapped": "Assign a head in the mapping",
    "Untagged entry": "Tag the voucher with a division in the ERP, then re-export",
    "Unassigned division": "Assign the division to a business unit in the mapping",
    "Confirm mapping": "Check the suggested head and set its status to Confirmed",
    "File control": "Re-export this file and compare its Grand Total",
    "Ledger control": "Re-export the file holding this ledger",
    "Duplicate ledger": "Export each ledger in one file only",
}


def with_actions(rows):
    order = list(ACTIONS)
    return [row + [ACTIONS[row[0]]] for row in sorted(rows, key=lambda row: order.index(row[0]))]


def rupees(value):
    """Indian digit grouping: 1,92,97,427.49"""
    whole, paise = f"{abs(value):.2f}".split(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        groups = []
        while head:
            groups.insert(0, head[-2:])
            head = head[:-2]
        whole = ",".join(groups + [tail])
    return f"{'-' if value < 0 else ''}{whole}.{paise}"


def table(title, header, rows):
    print(f"\n{title}")
    if not rows:
        print("  none")
        return
    cells = [header] + [[str(c) for c in row] for row in rows]
    widths = [max(len(row[i]) for row in cells) for i in range(len(header))]
    for number, row in enumerate(cells):
        print("  " + "  ".join(c.ljust(w) for c, w in zip(row, widths)))
        if number == 0:
            print("  " + "  ".join("-" * w for w in widths))


def add_sheet(book, title, header, rows):
    sheet = book.create_sheet(title)
    sheet.append(header)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in rows:
        sheet.append(row)
    sheet.freeze_panes = "A2"
    for column in sheet.columns:
        letter = column[0].column_letter
        sheet.column_dimensions[letter].width = min(60, max(len(str(c.value or "")) for c in column) + 4)
        for cell in column[1:]:
            if isinstance(cell.value, float):
                cell.number_format = MONEY


RECONCILIATION_COLUMNS = ["Code", "Ledger", "Status", "Ledger debit", "ERP debit", "Debit gap",
                          "Ledger credit", "ERP credit", "Credit gap", "Note"]


def reconciliation_rows(results):
    """Problems first, then rounding, then matched ledgers."""
    order = {"ROUNDING": 1, "MATCHED": 2}
    return [[r.code, r.name, r.status, float(r.ledger_debit), float(r.erp_debit), float(r.debit_gap),
             float(r.ledger_credit), float(r.erp_credit), float(r.credit_gap), r.note]
            for r in sorted(results, key=lambda r: (order.get(r.status, 0), r.status, r.code))]


def entry_exception(kind, code, name, entry, note):
    return [kind, code, name, entry.voucher, entry.document_no, entry.file, entry.row,
            float(entry.debit), float(entry.credit), note]


def control_exceptions(results, duplicates, file_checks, control_failures):
    rows = [["Material gap", r.code, r.name, "", "", "", "", float(r.debit_gap), float(r.credit_gap), r.note]
            for r in results if r.status == "MATERIAL"]
    rows += [[r.status.capitalize(), r.code, r.name, "", "", "", "", float(r.debit_gap), float(r.credit_gap), r.note]
             for r in results if r.status in ("BLOCKED", "NOT IN ERP", "NO LEDGER FILE")]
    rows += [["Duplicate ledger", c, n, "", "", ", ".join(f), "", None, None,
              "Blocked" if b else "Flagged, no entries"] for c, n, f, b in duplicates]
    rows += [["File control", "", "", "", "", f, r or "", None, None, m] for f, r, m in file_checks if "agrees" not in m]
    rows += [["Ledger control", "", "", "", "", "", "", None, None, c] for c in control_failures]
    return rows
