"""เทสต์คอลัมน์ OLD Row / NEW Row (+ OLD File / NEW File) ในตาราง "Field ที่ต่างกัน" ของชีต Summary (F2: T6)

รัน:  python -m unittest discover -s tests -v
"""
import os
import sys
import tempfile
import unittest

import openpyxl

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import excel_compare_new as X  # noqa: E402

HDR = ("V_XX_BASE_ACCOUNT_NUMBER", "V_CONTRACT_CODE", "D_START_DATE", "N_EOP_BAL", "V_PROD_CODE")
BASE_HEADS = ["Field ที่ต่างกัน", "จำนวนที่ซ้ำกัน (คู่บัญชี)", "Account Pair", "Table",
              "OLD", "NEW", "Line", "OLD Row", "NEW Row"]


def make_sheet(rows, name="BILLS", path="book.xlsx"):
    data = [(1, HDR)] + [(i, tuple(r)) for i, r in enumerate(rows, start=2)]
    return X.SheetData(path, name, data)


def write_summary(res):
    out = os.path.join(tempfile.mkdtemp(), "r.xlsx")
    X.ReportWriter.write(res, out)
    wb = openpyxl.load_workbook(out)
    sm = wb["Summary"]
    head = next(r for r in range(1, sm.max_row + 1) if sm.cell(r, 1).value == "Field ที่ต่างกัน")
    return wb, sm, head


def field_rows(sm, head, ncols):
    """แถวข้อมูลของตาราง Field (ถึงแถวว่างแรกในคอลัมน์ 3)"""
    out = []
    r = head + 1
    while sm.cell(r, 3).value:
        out.append([sm.cell(r, c).value for c in range(1, ncols + 1)])
        r += 1
    return out


class SingleFileRowsTest(unittest.TestCase):
    def setUp(self):
        sd = make_sheet([
            ("63470056369", "a", "2026-10-05", "73563.360", "A"),
            ("63470056356", "a", "2026-10-05", "73563.370", "A"),
        ])
        self.res = X.analyze([sd], [("63470056369", "63470056356")])
        self.wb, self.sm, self.head = write_summary(self.res)

    def test_header_columns_1_to_9(self):   # AC-2.1
        self.assertEqual([self.sm.cell(self.head, c).value for c in range(1, 10)], BASE_HEADS)

    def test_row_numbers_are_ints(self):    # AC-2.2
        pair = self.res["sheets"][0]["pairs"][0]
        old_row = self.sm.cell(self.head + 1, 8).value
        new_row = self.sm.cell(self.head + 1, 9).value
        self.assertEqual((old_row, new_row), (2, 3))
        self.assertEqual((old_row, new_row), (pair["old_row"], pair["new_row"]))
        self.assertIsInstance(old_row, int)
        self.assertIsInstance(new_row, int)

    def test_line_hyperlink_unchanged(self):   # AC-2.3
        line = self.sm.cell(self.head + 1, 7).value
        report = self.wb.worksheets[0]
        self.assertEqual(report.cell(line, 1).value, "N_EOP_BAL")
        self.assertEqual(self.sm.cell(self.head + 1, 7).hyperlink.location,
                         "'{}'!A{}".format(report.title, line))
        self.assertEqual([self.sm.cell(self.head + 1, c).value for c in (1, 5, 6)],
                         ["N_EOP_BAL", "73563.360", "73563.370"])

    def test_no_file_columns(self):   # AC-2.5
        self.assertIsNone(self.sm.cell(self.head, 10).value)
        self.assertIsNone(self.sm.cell(self.head, 11).value)
        self.assertIsNone(self.sm.cell(self.head + 1, 10).value)

    def test_border_covers_new_columns(self):
        self.assertEqual(self.sm.cell(self.head, 9).border.left.style, "thin")
        self.assertEqual(self.sm.cell(self.head + 1, 9).border.left.style, "thin")


class CollapsedChildRowsTest(unittest.TestCase):
    """AC-2.4: field เดียวกันต่างใน 2 คู่ -> แถวย่อย (พับเก็บ) มีเลขแถวของคู่ตัวเอง"""

    def test_child_rows_filled(self):
        sd = make_sheet([
            ("63470056369", "a", "2026-10-05", "100", "A"),   # 2
            ("11111111111", "a", "2026-10-05", "200", "A"),   # 3
            ("63470056356", "a", "2026-10-05", "101", "A"),   # 4
            ("99999999999", "a", "2026-10-05", "201", "A"),   # 5
        ])
        res = X.analyze([sd], [("63470056369", "63470056356"), ("11111111111", "99999999999")])
        _wb, sm, head = write_summary(res)
        rows = field_rows(sm, head, 9)
        self.assertEqual(len(rows), 2)
        self.assertTrue(sm.row_dimensions[head + 2].hidden)   # แถวย่อยพับเก็บไว้
        got = {r[2]: (r[7], r[8]) for r in rows}
        want = {"{}  ->  {}".format(p["old_account"], p["new_account"]): (p["old_row"], p["new_row"])
                for p in res["sheets"][0]["pairs"]}
        self.assertEqual(got, want)
        self.assertEqual(sorted(got.values()), [(2, 4), (3, 5)])
        for r in rows:
            self.assertIsInstance(r[7], int)
            self.assertIsInstance(r[8], int)


class MultiFileRowsTest(unittest.TestCase):
    """AC-2.6 (ตาม design §0): 2 ไฟล์ แต่ละไฟล์มีทั้งแถว OLD และ NEW"""

    def test_file_columns(self):
        a = make_sheet([
            ("63470056369", "a", "2026-10-05", "100", "A"),
            ("63470056356", "a", "2026-10-05", "101", "A"),
        ], path=os.path.join("dir", "a.xlsx"))
        b = make_sheet([
            ("77777777", "x", "2026-10-05", "1", "A"),
            ("63470056369", "a", "2026-10-05", "300", "A"),
            ("63470056356", "a", "2026-10-05", "301", "A"),
        ], path=os.path.join("dir", "b.xlsx"))
        res = X.analyze([a, b], [("63470056369", "63470056356")])
        _wb, sm, head = write_summary(res)
        self.assertEqual([sm.cell(head, c).value for c in range(1, 12)],
                         BASE_HEADS + ["OLD File", "NEW File"])
        rows = field_rows(sm, head, 11)
        pairs = [p for s in res["sheets"] for p in s["pairs"] if p["changes"]]
        self.assertEqual(len(rows), 2)
        got = sorted((r[9], r[10], r[7], r[8]) for r in rows)
        want = sorted((p["old_file"], p["new_file"], p["old_row"], p["new_row"]) for p in pairs)
        self.assertEqual(got, want)
        self.assertEqual(got, [("a.xlsx", "a.xlsx", 2, 3), ("b.xlsx", "b.xlsx", 3, 4)])


if __name__ == "__main__":
    unittest.main()
