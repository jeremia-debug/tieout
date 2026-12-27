"""The demo data must show the three planted problems and nothing else."""

import tempfile
import unittest
from collections import Counter
from pathlib import Path

import generate_demo_data as demo
from engine import mapping, pipeline
from engine.parser import load_all


class Demo(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(temp.cleanup)
        folder, maps = Path(temp.name) / "exports", Path(temp.name) / "mapping.xlsx"
        demo.generate(folder, maps)
        cls.loaded = load_all(folder)
        cls.run_ = pipeline.compute(cls.loaded, mapping.load(maps))

    def test_only_the_planted_exceptions_appear(self):
        kinds = Counter(row[0] for row in pipeline.exception_rows(self.run_))
        self.assertEqual(kinds, {"Material gap": 1, "Blocked": 1, "Duplicate ledger": 1, "Untagged entry": 2})

    def test_material_gap_is_the_july_interest(self):
        gap = next(r for r in self.run_.results if r.status == "MATERIAL")
        self.assertEqual((gap.code, gap.note), (demo.GAP_LEDGER, "gap equals all Jul 2026 debits"))
        self.assertGreater(gap.debit_gap, 0)

    def test_duplicate_is_blocked_and_not_summed(self):
        blocked = next(r for r in self.run_.results if r.status == "BLOCKED")
        self.assertEqual((blocked.code, blocked.ledger_debit), (demo.DUPLICATE_LEDGER, 0))

    def test_every_other_ledger_matches_and_the_erp_total_agrees(self):
        status = Counter(r.status for r in self.run_.results)
        self.assertEqual(status, {"MATCHED": len(self.run_.results) - 2, "MATERIAL": 1, "BLOCKED": 1})
        self.assertEqual(self.loaded[1].stated_profit, self.run_.erp_profit)
        self.assertGreater(self.run_.erp_profit, 0)


if __name__ == "__main__":
    unittest.main()
