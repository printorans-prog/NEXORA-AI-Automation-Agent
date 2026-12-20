"""Run all tests:  python -m unittest discover -s tests -v"""
import io
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app import create_app
from nexora.excel_cleaner import CleaningError, clean_dataframe, load_file
from nexora.tasks import clean_and_report

SAMPLE = Path(__file__).resolve().parent.parent / "sample_data" / "messy_sales.xlsx"


class CleanerTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.result = clean_dataframe(load_file(SAMPLE))
        cls.df = cls.result.df

    def test_headers_are_snake_case(self):
        self.assertEqual(list(self.df.columns),
                         ["order_id", "customer_name", "order_date", "category",
                          "region", "quantity", "amount", "email"])

    def test_row_counts(self):
        s = self.result.stats
        self.assertEqual((s["rows_in"], s["rows_out"]), (13, 10))
        self.assertEqual(s["empty_rows_removed"], 1)
        self.assertEqual(s["duplicates_removed"], 2)   # exact dup + 'Ravi' dup after standardising

    def test_no_duplicate_ids(self):
        self.assertTrue(self.df["order_id"].is_unique)

    def test_text_is_standardised(self):
        self.assertEqual(self.df.loc[self.df.order_id == "1001", "customer_name"].iloc[0], "Ravi Kumar")
        self.assertEqual(set(self.df.category), {"Electronics", "Clothing", "Home"})
        self.assertEqual(self.df.loc[self.df.order_id == "1009", "email"].iloc[0], "arun@mail.com")

    def test_currency_converted_to_numbers(self):
        self.assertEqual(self.df.loc[self.df.order_id == "1003", "amount"].iloc[0], 2400.5)
        self.assertEqual(self.df.amount.sum(), 14540.5)

    def test_unreadable_number_replaced_by_median(self):
        self.assertEqual(self.df.loc[self.df.order_id == "1006", "amount"].iloc[0], 1200.0)

    def test_dates_parsed_correctly(self):
        d = self.df.set_index("order_id").order_date
        self.assertEqual(d["1002"], pd.Timestamp("2024-01-07"))   # ISO date must not be flipped
        self.assertEqual(d["1001"], pd.Timestamp("2024-01-05"))   # 05/01/2024 = 5 Jan (day first)
        self.assertEqual(d["1003"], pd.Timestamp("2024-01-08"))   # 08-Jan-2024
        self.assertTrue(pd.isna(d["1005"]))                       # 'not a date' stays blank

    def test_ids_stay_text(self):
        self.assertEqual(self.result.column_types["order_id"], "id")
        self.assertTrue(all(isinstance(v, str) for v in self.df.order_id))

    def test_missing_text_filled(self):
        self.assertEqual(self.df.loc[self.df.order_id == "1007", "region"].iloc[0], "Unknown")

    def test_clean_file_gives_empty_log(self):
        again = clean_dataframe(self.df)
        self.assertEqual(again.stats["duplicates_removed"], 0)
        self.assertEqual(again.stats["missing_filled"], 0)


class ErrorTests(unittest.TestCase):
    def test_empty_workbook(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "empty.xlsx"
            openpyxl.Workbook().save(path)
            with self.assertRaises(CleaningError):
                load_file(path)

    def test_corrupt_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "bad.xlsx"
            path.write_bytes(b"this is not excel")
            with self.assertRaises(CleaningError):
                load_file(path)

    def test_csv_works(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "data.csv"
            path.write_text("Name,Amount,Joined Date\n anu ,\"1,000\",2024-02-01\nANU,\"1,000\",2024-02-01\n", encoding="utf-8")
            res = clean_dataframe(load_file(path))
            self.assertEqual(len(res.df), 1)
            self.assertEqual(res.df.amount.iloc[0], 1000.0)


class ReportTests(unittest.TestCase):
    def test_report_workbook_structure(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = clean_and_report(SAMPLE, tmp)
            wb = openpyxl.load_workbook(out["output_path"])
            self.assertEqual(wb.sheetnames, ["Report", "Cleaned Data", "Cleaning Log"])
            self.assertEqual(wb["Cleaned Data"].max_row, 11)          # header + 10 rows
            formulas = [c.value for row in wb["Report"].iter_rows() for c in row
                        if isinstance(c.value, str) and c.value.startswith("=")]
            self.assertTrue(any(f.startswith("=SUM(") for f in formulas))
            self.assertTrue(any("SUMIFS" in f for f in formulas))
            self.assertEqual(len(wb["Report"]._charts), 1)


class FlaskTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        base = Path(self.tmp.name)
        self.app = create_app(upload_dir=base / "up", output_dir=base / "out")
        self.client = self.app.test_client()
        self.base = base

    def tearDown(self):
        self.tmp.cleanup()

    def _post(self, name, data):
        return self.client.post("/api/clean", data={"file": (io.BytesIO(data), name)},
                                content_type="multipart/form-data")

    def test_home_page(self):
        self.assertEqual(self.client.get("/").status_code, 200)

    def test_clean_and_download(self):
        r = self._post("messy_sales.xlsx", SAMPLE.read_bytes())
        body = r.get_json()
        self.assertEqual(r.status_code, 200)
        self.assertTrue(body["ok"])
        self.assertEqual(body["stats"]["rows_out"], 10)
        self.assertNotIn("output_path", body)
        self.assertTrue(body["output_file"].startswith("messy_sales_cleaned_"))   # no temp prefix leaks
        download = self.client.get(body["download_url"])
        self.assertEqual(download.status_code, 200)
        download.close()
        self.assertEqual(list((self.base / "up").iterdir()), [])     # upload deleted

    def test_rejects_wrong_type(self):
        r = self._post("notes.txt", b"hello")
        self.assertEqual(r.status_code, 400)
        self.assertFalse(r.get_json()["ok"])

    def test_no_file(self):
        self.assertEqual(self.client.post("/api/clean", data={}).status_code, 400)

    def test_corrupt_file_gives_friendly_error(self):
        r = self._post("bad.xlsx", b"not excel")
        self.assertEqual(r.status_code, 400)
        self.assertIn("Could not read", r.get_json()["error"])

    def test_path_traversal_blocked(self):
        self.assertEqual(self.client.get("/download/../app.py").status_code, 404)


if __name__ == "__main__":
    unittest.main()
