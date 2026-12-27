"""Stage 1 rules, checked on made-up exports."""

import datetime
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

import openpyxl

from engine.parser import ParseError, load_folder
from engine.reconcile import UNALLOCATED, division_of, grand_total_checks, reconcile

DATES = "[Date range 01/04/2026 to 30/04/2026]"
COLUMNS = ["Companies Name", "Voucher", "Voucher name", "Date", "Account", "Document No.",
           "Sub Divsions Name", "Divisions Name", "Debit", "Credit"]


def save(path, rows):
    book = openpyxl.Workbook()
    for row in rows:
        book.active.append(row)
    book.save(path)


def money(label, debit, credit, account=None):
    return [label, None, None, None, account, None, None, None, debit, credit]


def entry(debit, credit, division="Rental", sub="Lift", voucher="V1"):
    return ["Co", voucher, "Journal", datetime.datetime(2026, 4, 2), "Party", voucher, sub, division, debit, credit]


def block(code, *entries):
    debit, credit = sum(e[8] for e in entries), sum(e[9] for e in entries)
    return [[f"Ledger {code}"], *entries, money("Sub Total", debit, credit)]


def ledger_file(path, *blocks, after=()):
    body = [row for b in blocks for row in b]
    subtotals = [r for r in body if r[0] == "Sub Total"]
    save(path, [["Ledger detail"], [DATES], [None] * 8 + ["Base"], COLUMNS, *body,
                money("Grand Total", sum(r[8] for r in subtotals), sum(r[9] for r in subtotals)), *after])


def pnl_file(path, **lines):
    save(path, [["Trading and profit and loss"], [DATES],
                ["Particulars", "Code", "Dr (Op bal)", "Cr (Op bal)", "Debits for the period", "Credits for the period"],
                *[[f"Ledger {code}", code, None, None, d, c] for code, (d, c) in lines.items()]])


class Stage1(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)

    def run_engine(self):
        files, pnl = load_folder(self.folder)
        results, duplicates, used, failures = reconcile(files, pnl)
        return files, {r.code: r for r in results}, duplicates, used, failures

    def test_grand_total_is_not_added_to_last_ledger(self):
        ledger_file(self.folder / "a.xlsx", block("A1", entry(100, 0)), block("A2", entry(40, 0)))
        pnl_file(self.folder / "p.xlsx", A1=(100, 0), A2=(40, 0))
        files, results, _, _, failures = self.run_engine()
        self.assertEqual(results["A2"].ledger_debit, Decimal(40))
        self.assertEqual(failures, [])
        self.assertIn("agrees", grand_total_checks(files)[0][2])

    def test_single_ledger_file_without_subtotal_is_accepted(self):
        save(self.folder / "a.xlsx", [["Ledger detail"], [DATES], [None] * 8 + ["Base"], COLUMNS,
                                      ["Ledger A1"], entry(100, 0), money("Grand Total", 100, 0)])
        pnl_file(self.folder / "p.xlsx", A1=(100, 0))
        files, results, _, _, failures = self.run_engine()
        self.assertEqual((results["A1"].status, failures), ("MATCHED", []))
        self.assertIn("agrees", grand_total_checks(files)[0][2])

    def test_grand_total_that_differs_is_reported(self):
        save(self.folder / "a.xlsx", [["Ledger detail"], [DATES], [None] * 8 + ["Base"], COLUMNS,
                                      ["Ledger A1"], entry(100, 0), money("Grand Total", 100, 50)])
        pnl_file(self.folder / "p.xlsx", A1=(100, 0))
        self.assertIn("DIFFERS", grand_total_checks(self.run_engine()[0])[0][2])

    def test_rows_after_grand_total_stop_the_run(self):
        ledger_file(self.folder / "a.xlsx", block("A1", entry(1, 0)), after=[entry(5, 0)])
        pnl_file(self.folder / "p.xlsx", A1=(1, 0))
        with self.assertRaises(ParseError):
            load_folder(self.folder)

    def test_duplicate_with_entries_is_blocked_and_never_summed(self):
        ledger_file(self.folder / "a.xlsx", block("A1", entry(100, 0)))
        ledger_file(self.folder / "b.xlsx", block("A1", entry(100, 0)))
        pnl_file(self.folder / "p.xlsx", A1=(100, 0))
        _, results, duplicates, used, _ = self.run_engine()
        self.assertEqual(results["A1"].status, "BLOCKED")
        self.assertEqual((results["A1"].ledger_debit, used), (0, []))
        self.assertTrue(duplicates[0][3])

    def test_empty_duplicate_is_flagged_only(self):
        ledger_file(self.folder / "a.xlsx", block("A1", entry(100, 0)))
        ledger_file(self.folder / "b.xlsx", block("A1"))
        pnl_file(self.folder / "p.xlsx", A1=(100, 0))
        _, results, duplicates, _, _ = self.run_engine()
        self.assertEqual(results["A1"].status, "MATCHED")
        self.assertFalse(duplicates[0][3])

    def test_untagged_entry_is_unallocated_and_still_counted(self):
        ledger_file(self.folder / "a.xlsx", block("A1", entry(9, 0, "", "", "V9"), entry(1, 0)))
        pnl_file(self.folder / "p.xlsx", A1=(10, 0))
        _, results, _, used, _ = self.run_engine()
        self.assertEqual(results["A1"].status, "MATCHED")
        self.assertEqual([e.voucher for _, _, e in used if division_of(e) == UNALLOCATED], ["V9"])

    def test_two_rupees_separates_rounding_from_material(self):
        ledger_file(self.folder / "a.xlsx", block("A1", entry(102, 0)), block("A2", entry(103, 0)))
        pnl_file(self.folder / "p.xlsx", A1=(100, 0), A2=(100, 0))
        _, results, _, _, _ = self.run_engine()
        self.assertEqual((results["A1"].status, results["A2"].status), ("ROUNDING", "MATERIAL"))

    def test_missing_and_new_ledgers(self):
        ledger_file(self.folder / "a.xlsx", block("NEW", entry(5, 0)))
        pnl_file(self.folder / "p.xlsx", GONE=(7, 0))
        _, results, _, _, _ = self.run_engine()
        self.assertEqual(results["NEW"].status, "NOT IN ERP")
        self.assertEqual(results["GONE"].status, "NO LEDGER FILE")


if __name__ == "__main__":
    unittest.main()
