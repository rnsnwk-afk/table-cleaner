import sys
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from datetime import date, datetime
from io import StringIO
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).parents[1]
sys.path.insert(0, str(ROOT))
import tableclean as tc


class Values(unittest.TestCase):
    def test_phone(self):
        for raw in ("8 (701) 123-45-67", "+7 701 1234567", "7011234567", 87011234567.0, "77011234567", "8701\u00a01234567, 87770000000", "8 701 123 45 67 доб. 5"):
            self.assertEqual(tc.phone(raw), ("+7 701 123 45 67", ""), raw)
        self.assertEqual(tc.phone("+996 555 123456")[0], "+996555123456")
        for raw in ("12345", "нет", "0000000000", "+7 701"):
            self.assertTrue(tc.phone(raw)[1], raw)

    def test_email(self):
        self.assertEqual(tc.email(" Mail@Example.COM; "), ("mail@example.com", ""))
        for raw in ("a@b", "почта@example.com", "a..b@c.kz", "a@@c.kz"):
            self.assertTrue(tc.email(raw)[1], raw)

    def test_date_and_number(self):
        for raw in ("05.01.2027", "2027-01-05", "05.01.27", "2027-01-05 13:45", "05.01.2027 г.", datetime(2027, 1, 5, 3)):
            self.assertEqual(tc.day(raw), (date(2027, 1, 5), ""), raw)
        self.assertTrue(tc.day("31.02.2027")[1])
        for raw, want in {"12 500 ₸": 12500, "3 200,50": 3200.5, "1,299.50": 1299.5, "1.299,50": 1299.5, "-5": -5, "1.299.000 тг": 1299000, "100 руб.": 100}.items():
            self.assertEqual(tc.number(raw), (want, ""), raw)
        self.assertTrue(tc.number("NaN")[1] and tc.number("много")[1])

    def test_name(self):
        for raw, want in {"ИВАНОВА АННА-мария": "ИВАНОВА АННА-мария", "ИВАНОВА АННА-МАРИЯ": "Иванова Анна-Мария", "анна": "Анна", "ТОО": "ТОО", "  Анна \u00a0 К. ": "Анна К."}.items():
            self.assertEqual(tc.name(raw)[0], want)


class Merge(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)

    def cli(self, *args):
        with redirect_stdout(StringIO()) as out, redirect_stderr(StringIO()) as err:
            code = tc.main([str(a) for a in args])
        return code, out.getvalue() + err.getvalue()

    def test_example(self):
        out = self.dir / "r.xlsx"
        code, text = self.cli(ROOT / "example", "-o", out)
        self.assertEqual(code, 0, text)
        self.assertIn("не взяты колонки Комментарий", text)
        book = load_workbook(out)
        self.assertEqual(book.sheetnames, ["Данные", "Проверить", "Повторы"])
        rows = [r for r in book["Данные"].iter_rows(min_row=2, values_only=True)]
        self.assertEqual(len(rows), 5)
        # повтор дополнил первую строку датой
        self.assertEqual(rows[0][:4], ("Иванова Айгерим", "+7 701 000 00 01", "aigerim@example.com", "Алматы"))
        self.assertEqual(rows[0][4].date(), date(2026, 12, 21))
        self.assertEqual(book["Проверить"].max_row, 3)

    def test_formulas_stay_text(self):
        (self.dir / "a.csv").write_text("Имя;Город\n=1+1;=HYPERLINK(1)\n", encoding="utf-8")
        self.cli(self.dir / "a.csv", "-o", self.dir / "r.xlsx")
        cell = load_workbook(self.dir / "r.xlsx")["Данные"]["A2"]
        self.assertEqual((cell.value, cell.data_type), ("=1+1", "s"))
        self.cli(self.dir / "a.csv", "-o", self.dir / "r.csv")
        self.assertIn("'=1+1", (self.dir / "r.csv").read_text(encoding="utf-8-sig"))

    def test_unrecognised_phones_do_not_merge(self):
        (self.dir / "a.csv").write_text("Имя,Телефон\nА,нет\nБ,нет\n,\n", encoding="utf-8")
        _, text = self.cli(self.dir / "a.csv", "-o", self.dir / "r.xlsx")
        self.assertIn("В итоге строк: 2", text)

    def test_sheets_encoding_and_own_columns(self):
        book = Workbook()
        book.active.append(["Код", "Цена, тг"]); book.active.append(["A1", "1 000"])
        second = book.create_sheet("Два")
        second.append(["Наименование", "SKU"]); second.append(["Стол", "a1"])
        book.create_sheet("Пусто")
        book.save(self.dir / "b.xlsx")
        (self.dir / "c.csv").write_bytes("Арт;Название\nB2;Стул\n".encode("cp1251"))
        code, text = self.cli(self.dir / "b.xlsx", self.dir / "c.csv", "-c", ROOT / "columns.example.toml", "-o", self.dir / "r.xlsx")
        rows = [r[:3] for r in load_workbook(self.dir / "r.xlsx")["Данные"].iter_rows(min_row=2, values_only=True)]
        self.assertEqual(rows, [("A1", "Стол", 1000), ("B2", "Стул", None)])

    def test_errors(self):
        (self.dir / "a.csv").write_text("x;y\n1;2\n", encoding="utf-8")
        (self.dir / "bad.xlsx").write_text("не excel")
        for args in ([self.dir / "a.csv"], [self.dir / "bad.xlsx"], [self.dir / "нет.csv"]):
            self.assertEqual(self.cli(*args, "-o", self.dir / "r.xlsx")[0], 1)
        self.assertFalse((self.dir / "r.xlsx").exists())
        self.assertIn("--force", self.cli(self.dir / "a.csv", "-o", self.dir / "a.csv")[1])


if __name__ == "__main__":
    unittest.main()
