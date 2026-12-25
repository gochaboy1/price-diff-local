import unittest
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory

from price_diff import changes, compare, price, read_list, render, write_report

EXAMPLES = Path(__file__).parent / "examples"
OLD = EXAMPLES / "old.xlsx"
NEW = EXAMPLES / "new.xlsx"


class PriceTests(unittest.TestCase):
    def test_price_formats(self):
        for value in ("1 250,50", "1\xa0250.5", "1\u202f250.50", 1250.5):
            self.assertEqual(price(value), Decimal("1250.50"))
        for value in (None, -1, "1 2", "0.123", "NaN", True, "=A2", "12,00 руб."):
            self.assertIsNone(price(value))

    def test_zero_and_missing(self):
        self.assertEqual(changes(price(0), price(20))[2:], ("+20,00", "—"))
        self.assertEqual(changes(price(20), price(0))[3], "-100,00 %")
        self.assertEqual(changes(None, price(0))[0], "added")
        self.assertEqual(changes(price(0), None)[0], "removed")

    def test_duplicates_and_invalid_prices(self):
        data = compare(read_list(OLD), read_list(NEW))
        self.assertEqual([r[0] for r in data["rows"]], [f"{n:05d}" for n in range(101, 109)])
        self.assertEqual([r[0] for r in data["issues"]], ["00109", "00109", "00110"])
        self.assertEqual([r[3] for r in data["issues"]], [9, 11, 10])
        self.assertEqual(changes(*data["rows"][0][2:])[2:], ("+60,00", "+4,80 %"))

    def test_missing_key_prevents_false_addition(self):
        data = compare({"": [(2, "Товар", 9, 9)]}, {"101": [(3, "Товар", 8, 8)]})
        self.assertEqual(data["rows"], [])
        self.assertEqual(len(data["issues"]), 2)

    def test_escape_both_tables(self):
        untrusted = '<img src="x">'
        html = render({"rows": [[untrusted, untrusted, None, price(3)]],
                       "issues": [[untrusted, untrusted, "Старый", 3, untrusted, "Ошибка"]]})
        self.assertNotIn("<img", html)
        self.assertEqual(html.count("&lt;img src=&quot;x&quot;&gt;"), 5)

    def test_report_matches_example_and_cannot_overwrite(self):
        with TemporaryDirectory() as folder:
            target = Path(folder) / "result.html"
            write_report(OLD, NEW, target)
            expected = (EXAMPLES / "report.html").read_text(encoding="utf-8")
            self.assertEqual(target.read_text(encoding="utf-8"), expected)
            with self.assertRaises(ValueError):
                write_report(NEW, OLD, target)
            self.assertEqual(target.read_text(encoding="utf-8"), expected)
