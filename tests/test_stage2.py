"""Stage 2 rules, checked on made-up data."""

import datetime
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

import openpyxl

from engine import diff, mapping
from engine.mapping import UNALLOCATED
from engine.parser import ZERO, Entry, Ledger, LedgerFile, Pnl, PnlLine
from engine.pnl import NO_DIVISION, AllocationError, build, lock_allocation
from engine.reconcile import reconcile


def entry(credit, division="Rental", sub="Lift"):
    return Entry("a.xlsx", 1, datetime.datetime(2026, 4, 2), "V1", "Journal", "V1", "Party",
                 division, sub, ZERO, Decimal(credit))


def ledger(code, name, *entries):
    return Ledger(code, name, "a.xlsx", 1, subtotal=(ZERO, sum((e.credit for e in entries), ZERO)),
                  entries=list(entries))


def workings(rows, heads, base, divisions=(("Rental - Lift", "Unit R"), ("Sales - Lift", "Unit S"))):
    """A small GSheet. rows: (code, name, total, {division or unit: amount})."""
    columns = [label for label, _ in divisions] + ["Unmapped Combos", "Unit R", "Unit S"]
    units = [unit for _, unit in divisions] + ["Unmapped", None, None]
    head = ["Main Head", "Parent Account", "Head", "Mapped", "Ledger", "Code", "Debits for the period",
            "Credits for the period", "Net Bal.", "Validation", "Ledger Total"]
    main = [[None] * (11 + len(columns)) for _ in range(6)] + [[None] * 11 + units, head + columns]
    for code, name, total, cells in rows:
        main.append(["Income", "01. Group", "wrong", "Mapped", name, code, None, total, total, None, total]
                    + [cells.get(c) for c in columns])
    master = [["Head", "Group"] + [None] * 5] + [[h, n] + [None] * 5 for n, h in heads]
    master += [["BU", "Head", "Ledger", "Month", "Quarter", "Half", "Amt"]] + [list(b) for b in base]
    return {"Main P&L": main, "Master Sheet": master}


class Fixtures(unittest.TestCase):
    """A made-up export, GSheet and mapping file."""

    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path = Path(temp.name) / "mapping.xlsx"

    def build(self, ledgers, sheet, edit=None):
        files = [LedgerFile("a.xlsx", "", ledgers, None, None)]
        lines = {l.code: PnlLine(l.code, l.name, ZERO, ZERO, ZERO, sum((e.credit for e in l.entries), ZERO), "Group")
                 for l in ledgers}
        erp = Pnl("p.xlsx", "", lines, None)
        if not self.path.exists():
            mapping.extract(sheet, erp, self.path)
        if edit:
            book = openpyxl.load_workbook(self.path)
            edit(book)
            book.save(self.path)
        results, _, used, _ = reconcile(files, erp)
        return build(results, used, mapping.load(self.path)), files

    def simple(self, sheet_total=100):
        sheet = workings([("A1", "Hire", sheet_total, {"Rental - Lift": sheet_total, "Unit R": sheet_total})],
                         [("Hire", "1.Income")], [("Unit R", "1.Income", "Hire - A1", "Apr", "Q1", "H1", sheet_total)])
        return [ledger("A1", "Hire", entry(100))], sheet

    def differences(self, ledgers, sheet, edit=None):
        pnl, files = self.build(ledgers, sheet, edit)
        return pnl, diff.compare(pnl, files, sheet)[0]


class Stage2(Fixtures):
    def test_matching_gsheet_has_no_differences(self):
        self.assertEqual(self.differences(*self.simple())[1], [])

    def test_number_the_old_script_cannot_produce_is_unexplained(self):
        _, found = self.differences(*self.simple(sheet_total=101))
        self.assertTrue(found)
        self.assertEqual({d.cause for d in found}, {diff.UNEXPLAINED})

    def test_untagged_and_new_divisions_go_to_unallocated(self):
        _, sheet = self.simple()
        pnl, _ = self.build([ledger("A1", "Hire", entry(100), entry(7, "", ""), entry(3, "Rental", "Crane"))], sheet)
        row = pnl.rows[0]
        self.assertEqual((row.total, row.units["Unit R"], row.units[UNALLOCATED]), (110, 100, 10))
        self.assertEqual((row.divisions[NO_DIVISION], row.divisions["Rental - Crane"]), (7, 3))

    def test_untagged_difference_is_explained(self):
        _, sheet = self.simple()
        _, found = self.differences([ledger("A1", "Hire", entry(100), entry(7, "", ""))], sheet)
        totals = [d for d in found if d.column == "Ledger Total"]
        self.assertEqual([(d.gap, d.cause) for d in totals], [(7, diff.UNTAGGED)])

    def test_unlisted_ledger_was_merged_into_the_one_above(self):
        sheet = workings([("A1", "Hire", 105, {"Rental - Lift": 105, "Unit R": 105})], [("Hire", "1.Income")],
                         [("Unit R", "1.Income", "Hire - A1", "Apr", "Q1", "H1", 105)])
        pnl, found = self.differences([ledger("A1", "Hire", entry(100)), ledger("A2", "New", entry(5))], sheet)
        self.assertEqual([r.total for r in pnl.rows], [100, 5])
        self.assertEqual({d.cause for d in found if d.column == "Ledger Total"}, {diff.MERGED})

    def test_ledger_missing_from_mapping_is_still_counted(self):
        ledgers, sheet = self.simple()
        self.build(ledgers, sheet)
        pnl, _ = self.build(ledgers + [ledger("A2", "Later", entry(5))], sheet)
        self.assertEqual([r.code for r in pnl.new_ledgers], ["A2"])
        self.assertEqual(sum(r.total for r in pnl.rows), 105)

    def test_editing_the_mapping_moves_the_figures_and_labels_the_difference(self):
        def edit(book):
            book["Divisions"]["B2"] = "Unit S"
        pnl, found = self.differences(*self.simple(), edit)
        self.assertEqual(pnl.rows[0].units["Unit S"], 100)
        self.assertEqual({d.cause for d in found}, {diff.UNIT_CHANGED})

    def test_lock_2_stops_a_row_that_does_not_add_up(self):
        pnl, _ = self.build(*self.simple())
        pnl.rows[0].units["Unit R"] -= Decimal("0.01")
        with self.assertRaises(AllocationError):
            lock_allocation(pnl, 1)

    def test_lock_2_stops_a_dropped_entry(self):
        pnl, _ = self.build(*self.simple())
        with self.assertRaises(AllocationError):
            lock_allocation(pnl, 2)

    def test_mapping_file_is_never_overwritten(self):
        ledgers, sheet = self.simple()
        self.build(ledgers, sheet)
        with self.assertRaises(mapping.MappingError):
            mapping.extract(sheet, Pnl("p", "", {}, None), self.path)

    def test_unknown_business_unit_is_rejected(self):
        def edit(book):
            book["Divisions"]["B2"] = "Typo"
        with self.assertRaises(mapping.MappingError):
            self.build(*self.simple(), edit)


if __name__ == "__main__":
    unittest.main()
