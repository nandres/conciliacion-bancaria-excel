import tempfile
import unittest
from pathlib import Path

import openpyxl
import pandas as pd

from reconcile import extract_ref, load, reconcile, write


class ReconciliationTest(unittest.TestCase):
    def frames(self, descriptions, entries):
        day = pd.Timestamp("2026-10-12")
        bank = pd.DataFrame([{"description": text, "ref": extract_ref(text), "amount": 100.0,
                              "date": day, "balance": 100.0 * (i + 1)} for i, text in enumerate(descriptions)])
        ledger = pd.DataFrame([{"ref": ref, "party": party, "amount": 100.0, "date": day}
                               for ref, party in entries])
        return bank, ledger

    def export(self, bank, ledger, opening):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "example.xlsx"
        result = write(bank, ledger, opening, *reconcile(bank, ledger), path)
        book = openpyxl.load_workbook(path, data_only=True)
        self.addCleanup(book.close)
        return result, book

    def test_conflicting_references_are_pending_even_when_balances_agree(self):
        for party in ("DEF", "ABC"):
            with self.subTest(party=party):
                b, l = self.frames(["DEPOSIT INV-123 ABC"], [("INV-999", party)])
                self.assertEqual(reconcile(b, l), ([], [], [0], [0]))
                result, wb = self.export(b, l, 0)
                self.assertEqual(result, (False, 100.0, 100.0))
                self.assertIn("Manual review", wb["Reconciliation"]["A20"].value)
                self.assertEqual(wb["Review"]["H2"].value, "Conflicting references")
                self.assertEqual(wb["Reconciliation"]["B18"].value, 0)

    def test_unique_party_match_with_missing_bank_reference(self):
        b, l = self.frames(["ACH CREDIT PINE AND OAK"], [("INV-123", "Pine & Oak")])
        matches, diffs, only_b, only_l = reconcile(b, l)
        self.assertEqual([(x, y) for x, y, _ in matches], [(0, 0)])
        self.assertFalse(diffs or only_b or only_l)

    def test_different_party_or_missing_party(self):
        for name in ("Abc", "", None):
            with self.subTest(name=name):
                b, l = self.frames(["ACH DEBIT ABCD"], [("INV-123", name)])
                self.assertEqual(reconcile(b, l), ([], [], [0], [0]))

    def test_two_candidates_on_either_side(self):
        b, l = self.frames(["ACH CREDIT ABC"], [("INV-1", "ABC"), ("INV-2", "ABC")])
        l.at[1, "date"] += pd.Timedelta(days=1)
        self.assertEqual(reconcile(b, l), ([], [], [0], [0, 1]))
        b, l = self.frames(["ACH CREDIT ABC", "ABC"], [("INV-1", "ABC")])
        self.assertEqual(reconcile(b, l), ([], [], [0, 1], [0]))

    def test_duplicate_references(self):
        b, l = self.frames(["DEPOSIT INV-123 ABC"], [("INV-123", "ABC"), ("INV-123", "EFG")])
        self.assertEqual(reconcile(b, l), ([], [], [0], [0, 1]))

    def test_exact_reference_or_amount_mismatch(self):
        b, l = self.frames(["check #5012"], [("CHK-5012", "Acme")])
        self.assertEqual(reconcile(b, l), ([(0, 0, "Reference")], [], [], []))
        l.at[0, "amount"] = 101.0
        self.assertEqual(reconcile(b, l), ([], [(0, 0)], [], []))

    def test_monthly_report(self):
        b, l, opening = load()
        self.assertEqual([len(rows) for rows in reconcile(b, l)], [63, 1, 4, 5])
        result, wb = self.export(b, l, opening)
        self.assertEqual(result, (True, 141336.19, 141336.19))
        self.assertEqual(wb["Reconciliation"]["B8"].value, 141336.19)
        self.assertEqual(wb["Reconciliation"]["B16"].value, 141336.19)
        self.assertEqual(wb["Reconciliation"]["B18"].value, 0)
        self.assertEqual(wb["Reconciliation"]["E11"].value, 0)
