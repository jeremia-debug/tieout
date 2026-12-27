"""Pieces the app relies on: saving the mapping, on-screen P&L views, and caching."""

import pickle
import unittest

from engine import mapping, pipeline
from engine.mapping import UNALLOCATED
from tests import test_stage2 as base


class AppSupport(base.Fixtures):
    def rows(self, **kwargs):
        return mapping.editable(mapping.load(self.path), **kwargs)

    def test_save_applies_edits_confirms_them_and_keeps_the_old_file(self):
        self.build(*self.simple())
        ledgers, divisions = self.rows()
        ledgers[0][4], divisions[0][1] = "2.Other", "Unit S"
        mapping.save(self.path, ledgers, divisions, ["Unit R", "Unit S"])
        saved = mapping.load(self.path)
        self.assertEqual((saved.ledgers["A1"].head, saved.ledgers["A1"].status), ("2.Other", mapping.CONFIRMED))
        self.assertEqual(saved.divisions["rental - lift"][1], "Unit S")
        self.assertEqual(saved.division_status["rental - lift"], mapping.CONFIRMED)
        old = mapping.load(self.path.with_name("mapping_previous.xlsx"))
        self.assertEqual(old.ledgers["A1"].head, "1.Income")

    def test_a_bad_edit_leaves_the_file_untouched(self):
        self.build(*self.simple())
        before = self.path.read_bytes()
        ledgers, divisions = self.rows()
        divisions[0][1] = "Typo"
        with self.assertRaises(mapping.MappingError):
            mapping.save(self.path, ledgers, divisions, ["Unit R", "Unit S"])
        self.assertEqual(self.path.read_bytes(), before)
        self.assertEqual([p.name for p in self.path.parent.iterdir()], ["mapping.xlsx"])

    def test_saving_keeps_the_pnl_order(self):
        _, sheet = self.simple()
        self.build([base.ledger("A1", "Hire", base.entry(1)), base.ledger("A2", "Hire", base.entry(1))], sheet)
        ledgers, divisions = self.rows()
        mapping.save(self.path, ledgers[::-1], divisions[::-1], ["Unit R", "Unit S"])
        saved = mapping.load(self.path)
        self.assertEqual((list(saved.ledgers), list(saved.divisions)), (["A1", "A2"], ["rental - lift", "sales - lift"]))

    def test_new_ledger_is_saved_only_once_it_has_a_head(self):
        ledgers, sheet = self.simple()
        self.build(ledgers, sheet)
        pnl, _ = self.build(ledgers + [base.ledger("01200003", "Later", base.entry(5))], sheet)
        rows, divisions = self.rows(new_ledgers=pnl.new_ledgers, new_divisions=["Rental - Crane"])
        self.assertEqual(divisions[0], ["Rental - Crane", UNALLOCATED, mapping.NEW])
        mapping.save(self.path, rows, divisions, ["Unit R", "Unit S"])
        self.assertNotIn("1200003", mapping.load(self.path).ledgers)
        rows[0][4] = "1.Income"
        mapping.save(self.path, rows, divisions, ["Unit R", "Unit S"])
        self.assertEqual(mapping.load(self.path).ledgers["1200003"].code, "01200003")

    def test_views_agree_with_the_pnl(self):
        _, sheet = self.simple()
        pnl, _ = self.build([base.ledger("A1", "Hire", base.entry(100), base.entry(7, "", ""), base.entry(3, "Sales"))], sheet)
        columns, rows = pipeline.pnl_view(pnl)
        self.assertEqual(dict(zip(columns, rows[0]))["Ledger Total"], 110)
        columns, rows = pipeline.pnl_view(pnl, by_head=True, units=("Unit S", UNALLOCATED), divisions=True)
        shown = dict(zip(columns, rows[0]))
        self.assertEqual((shown["Selected total"], shown["Unit S"], shown[UNALLOCATED]), (10, 3, 7))
        self.assertNotIn("Unit R", shown)

    def test_pnl_can_be_cached(self):
        pnl, _ = self.build(*self.simple())
        self.assertEqual(pickle.loads(pickle.dumps(pnl)).rows[0].total, 100)


if __name__ == "__main__":
    unittest.main()
