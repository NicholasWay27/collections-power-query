"""Offline tests for the submitted workbook and the independent reconciliation."""

import unittest
from base64 import b64decode
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from verify import ROOT, read_rows, reconcile, sheets, verify

BOOK = ROOT / "Collections.xlsx"
CLOSE = "2026-03-31"


class ReconciliationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pages = sheets(BOOK)
        cls.data = {
            k: read_rows(cls.pages, s, 4, [2])
            for k, s in [
                ("bills", "Invoices"),
                ("cash", "Payments"),
                ("cases", "Disputes"),
            ]
        }

    def test_workbook_matches_reference(self):
        results = verify()
        self.assertEqual(len(results["Exceptions"]), 14)
        self.assertEqual(sum(r[-1] for r in results["Queue"]), 88109)
        self.assertEqual(self.pages["Overview"]["E25"], 25724)
        self.assertEqual(self.pages["Overview"]["C14"], 157788)
        self.assertEqual(self.pages["Overview"]["I9"], 166141)
        self.assertEqual(self.pages["Overview"]["I10"], 154887)

    def test_four_invoices(self):
        small = {
            k: self.data[k][:n] for k, n in [("bills", 4), ("cash", 6), ("cases", 1)]
        }
        march = reconcile(small, CLOSE)
        self.assertEqual(sum(r[5] for r in march["Balances"]), 2100)
        self.assertEqual(sum(r[4] for r in march["Balances"]), 900)
        self.assertEqual([r[-1] for r in march["Queue"]], [600])
        self.assertEqual(
            [r[-1] for r in reconcile(small, "2026-04-01")["Queue"]], [500]
        )
        self.assertEqual(sum(r[3] for r in march["Exceptions"]), 440)

    def test_cutoff(self):
        april = reconcile(self.data, "2026-04-01")
        self.assertEqual(len(april["Queue"]), 47)
        self.assertEqual(sum(r[-1] for r in april["Queue"]), 89271)
        self.assertEqual(sum(r[5] for r in april["Balances"]), 157688)

    def test_disputes_conflicts_and_credits(self):
        rows = {r[0]: r for r in reconcile(self.data, CLOSE)["Balances"]}
        self.assertEqual(rows["I-108"][6], 405)
        self.assertEqual(sum(r[7] for r in rows.values()), 500)
        self.assertEqual(sum(r[5] for r in rows.values() if r[8] > 30), 103882)
        for key in ("I-144", "I-153"):
            self.assertEqual(rows[key][10], "Check payment")
            self.assertEqual(rows[key][11], 0)

    def test_bad_invoice_key(self):
        with self.assertRaises(ValueError):
            reconcile(dict(self.data, bills=self.data["bills"] * 2), CLOSE)

    def test_embedded_queries(self):
        with ZipFile(BOOK) as z:
            mashup = b64decode(ET.fromstring(z.read("customXml/item1.xml")).text)
            length = int.from_bytes(mashup[4:8], "little")
            with ZipFile(BytesIO(mashup[8 : 8 + length])) as package:
                text = (
                    package.read("Formulas/Section1.m")
                    .decode("utf-8-sig")
                    .replace("\r\n", "\n")
                )
            self.assertEqual(text.count("shared "), 4)
            for q in ("Reconcile", "Balances", "Queue", "Exceptions"):
                expected = (
                    (ROOT / "queries" / (q + ".pq")).read_text(encoding="utf8").strip()
                )
                self.assertIn(f"shared {q} = {expected}\n;", text)
            connections = ET.fromstring(z.read("xl/connections.xml"))
            self.assertEqual(len(connections), 3)
            for item in connections:
                self.assertIn(
                    "Data Source=$Workbook$;", item.find("{*}dbPr").get("connection")
                )


if __name__ == "__main__":
    unittest.main()
