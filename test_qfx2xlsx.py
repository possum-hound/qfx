"""End-to-end tests for qfx2xlsx.py.

The script does all its work at import time (argparse + processing), so these
tests run it as a subprocess and inspect the resulting workbook with openpyxl.

Run with:  python -m unittest -v test_qfx2xlsx
"""

import subprocess
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
SCRIPT = HERE / "qfx2xlsx.py"

# The parser expects each transaction on a single line starting with <STMTTRN>.
# Field order matches the column layout the script formats (Date in B, Amount in F).
QFX_HEADER = """OFXHEADER:100
DATA:OFXSGML
VERSION:102

<OFX>
<BANKMSGSRSV1><STMTTRNRS><STMTRS><BANKTRANLIST>
"""
QFX_FOOTER = """</BANKTRANLIST></STMTRS></STMTTRNRS></BANKMSGSRSV1>
</OFX>
"""
TRANSACTIONS = [
    "<STMTTRN><FITID>1001<DTPOSTED>20250115120000<TRNTYPE>DEBIT"
    "<NAME>GROCERY STORE<CHECKNUM>0<TRNAMT>-42.50<MEMO>Food</STMTTRN>",
    "<STMTTRN><FITID>1002<DTPOSTED>20250116093000<TRNTYPE>CHECK"
    "<NAME>LANDLORD<CHECKNUM>1234<TRNAMT>-1500.00<MEMO>Rent</STMTTRN>",
    "<STMTTRN><FITID>1003<DTPOSTED>20250120000000<TRNTYPE>CREDIT"
    "<NAME>ACME PAYROLL<CHECKNUM>N/A<TRNAMT>2500.25<MEMO>Salary</STMTTRN>",
]

EXPECTED_HEADERS = ["Id", "Date", "Type", "Name", "Check Num", "Amount", "Memo"]


def run_script(qfx_path, xlsx_path):
    return subprocess.run(
        [sys.executable, str(SCRIPT), str(qfx_path), str(xlsx_path)],
        capture_output=True,
        text=True,
        timeout=60,
    )


class Qfx2XlsxTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = Path(self._tmp.name)
        self.qfx = self.tmp / "input.qfx"
        self.qfx.write_text(QFX_HEADER + "\n".join(TRANSACTIONS) + "\n" + QFX_FOOTER)

    def tearDown(self):
        self._tmp.cleanup()

    def convert(self):
        out = self.tmp / "output.xlsx"
        result = run_script(self.qfx, out)
        self.assertEqual(
            result.returncode, 0,
            f"script failed\nstdout:\n{result.stdout}\nstderr:\n{result.stderr}",
        )
        self.assertTrue(out.exists(), "output .xlsx was not created")
        return load_workbook(out)["Sheet1"]

    def test_headers(self):
        ws = self.convert()
        self.assertEqual([c.value for c in ws[1]], EXPECTED_HEADERS)

    def test_one_row_per_transaction(self):
        ws = self.convert()
        self.assertEqual(ws.max_row, 1 + len(TRANSACTIONS))

    def test_values_are_converted(self):
        ws = self.convert()
        rows = list(ws.iter_rows(min_row=2, values_only=True))

        first = dict(zip(EXPECTED_HEADERS, rows[0]))
        self.assertEqual(str(first["Id"]), "1001")
        self.assertEqual(first["Date"], datetime(2025, 1, 15, 12, 0, 0))
        self.assertEqual(first["Type"], "DEBIT")
        self.assertEqual(first["Name"], "GROCERY STORE")
        self.assertAlmostEqual(first["Amount"], -42.50)
        self.assertEqual(first["Memo"], "Food")

        second = dict(zip(EXPECTED_HEADERS, rows[1]))
        self.assertEqual(second["Check Num"], 1234)
        self.assertAlmostEqual(second["Amount"], -1500.00)

        third = dict(zip(EXPECTED_HEADERS, rows[2]))
        self.assertIsNone(third["Check Num"])  # non-numeric check number
        self.assertAlmostEqual(third["Amount"], 2500.25)

    def test_cell_formats(self):
        ws = self.convert()
        self.assertEqual(ws["B2"].number_format, "mm/dd/yyyy")
        self.assertEqual(ws["F2"].number_format, "$#,##0.00")

    def test_output_is_a_table(self):
        ws = self.convert()
        self.assertEqual(len(ws.tables), 1)
        table = next(iter(ws.tables.values()))
        self.assertEqual(table.ref, f"A1:G{1 + len(TRANSACTIONS)}")

    def test_multiline_sample_file(self):
        # sample.qfx puts each field on its own line, with closing tags and
        # comments, and has no CHECKNUM fields.
        self.qfx = HERE / "sample.qfx"
        ws = self.convert()
        self.assertEqual([c.value for c in ws[1]], EXPECTED_HEADERS)
        rows = [dict(zip(EXPECTED_HEADERS, r))
                for r in ws.iter_rows(min_row=2, values_only=True)]
        self.assertEqual(len(rows), 3)
        self.assertEqual(rows[0]["Name"], "ACME CORP PAYROLL")
        self.assertEqual(rows[0]["Date"], datetime(2026, 6, 15, 12, 0, 0))
        self.assertAlmostEqual(rows[0]["Amount"], 2500.00)
        self.assertEqual(rows[1]["Memo"], "Groceries")
        self.assertAlmostEqual(rows[1]["Amount"], -124.50)
        self.assertEqual(rows[2]["Type"], "CASH")
        self.assertIsNone(rows[2]["Memo"])  # no MEMO on this transaction
        self.assertTrue(all(r["Check Num"] is None for r in rows))

    def test_date_variants(self):
        dates = {
            "20250115120000[-5:EST]": datetime(2025, 1, 15, 12, 0, 0),
            "20250116093000.000": datetime(2025, 1, 16, 9, 30, 0),
            "20250117083015.123[-8:PST]": datetime(2025, 1, 17, 8, 30, 15),
            "20250118": datetime(2025, 1, 18),
        }
        lines = [
            f"<STMTTRN><FITID>{i}<DTPOSTED>{raw}<TRNTYPE>DEBIT"
            f"<NAME>X<CHECKNUM>1<TRNAMT>-1.00<MEMO>m</STMTTRN>"
            for i, raw in enumerate(dates)
        ]
        self.qfx.write_text(QFX_HEADER + "\n".join(lines) + "\n" + QFX_FOOTER)
        ws = self.convert()
        got = [r[1] for r in ws.iter_rows(min_row=2, values_only=True)]
        self.assertEqual(got, list(dates.values()))

    def test_bad_date_leaves_cell_blank(self):
        lines = [
            "<STMTTRN><FITID>1<DTPOSTED>20250115120000<TRNTYPE>DEBIT"
            "<NAME>GOOD<CHECKNUM>1<TRNAMT>-1.00<MEMO>m</STMTTRN>",
            "<STMTTRN><FITID>2<DTPOSTED>garbage<TRNTYPE>DEBIT"
            "<NAME>BAD<CHECKNUM>2<TRNAMT>-2.00<MEMO>m</STMTTRN>",
        ]
        self.qfx.write_text(QFX_HEADER + "\n".join(lines) + "\n" + QFX_FOOTER)
        ws = self.convert()
        self.assertEqual(ws["B2"].value, datetime(2025, 1, 15, 12, 0, 0))
        self.assertIsNone(ws["B3"].value)
        self.assertEqual(ws["D3"].value, "BAD")  # rest of the row still written
        self.assertAlmostEqual(ws["F3"].value, -2.00)

    def test_bad_or_missing_amount_leaves_cell_blank(self):
        lines = [
            "<STMTTRN><FITID>1<DTPOSTED>20250115120000<TRNTYPE>DEBIT"
            "<NAME>GOOD<CHECKNUM>1<TRNAMT>-1.00<MEMO>m</STMTTRN>",
            "<STMTTRN><FITID>2<DTPOSTED>20250116120000<TRNTYPE>DEBIT"
            "<NAME>BAD<CHECKNUM>2<TRNAMT>abc<MEMO>m</STMTTRN>",
            "<STMTTRN><FITID>3<DTPOSTED>20250117120000<TRNTYPE>DEBIT"
            "<NAME>MISSING<CHECKNUM>3<MEMO>m</STMTTRN>",
        ]
        self.qfx.write_text(QFX_HEADER + "\n".join(lines) + "\n" + QFX_FOOTER)
        ws = self.convert()
        self.assertAlmostEqual(ws["F2"].value, -1.00)
        self.assertIsNone(ws["F3"].value)
        self.assertIsNone(ws["F4"].value)
        self.assertEqual(ws["D3"].value, "BAD")  # rest of the row still written
        self.assertEqual(ws["B4"].value, datetime(2025, 1, 17, 12, 0, 0))

    def test_non_xlsx_extension_reports_error(self):
        result = run_script(self.qfx, self.tmp / "output.csv")
        self.assertIn(".xlsx", result.stdout)
        self.assertFalse((self.tmp / "output.csv").exists())


if __name__ == "__main__":
    unittest.main()
