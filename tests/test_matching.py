"""เทสต์การจับคู่แถว OLD/NEW (สร้างจากข้อมูลจริงใน W3_20261117_092308.xlsx)

รัน:  python -m unittest discover -s tests -v
"""
import os
import sys
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import excel_compare_new as X  # noqa: E402

HDR = ("V_XX_BASE_ACCOUNT_NUMBER", "V_CONTRACT_CODE", "D_START_DATE", "N_EOP_BAL", "V_PROD_CODE")


def make_sheet(rows, name="BILLS", path="book.xlsx"):
    data = [(1, HDR)] + [(i, tuple(r)) for i, r in enumerate(rows, start=2)]
    return X.SheetData(path, name, data)


def matched_rows(result):
    sheet = result["sheets"][0]
    return sorted((p["old_row"], p["new_row"]) for p in sheet["pairs"]), sheet


class MultiRowAccountTest(unittest.TestCase):
    """บัญชีเดียวมีหลายแถว และไม่มีคอลัมน์วันที่/suffix ที่ใช้แยกได้ทั้งชีต
    ต้องจับแถวที่ข้อมูลเหมือนกันที่สุดเข้าคู่กัน ไม่ใช่จับตามลำดับแถวในไฟล์"""

    def test_rows_paired_by_content_not_file_order(self):
        sd = make_sheet([
            # OLD 63470056369 (แถว Excel 2, 3)
            ("63470056369", "16826634099963270099355000", "2026-10-05", "200000.050", "19960101010101"),
            ("63470056369", "16826634099963270099354000", "2026-11-02", "201104.100", "11610509010101"),
            # NEW 63470056356 (แถว Excel 4, 5) เรียงสลับกับฝั่ง OLD
            ("63470056356", "16826634099963270099356000", "2026-11-02", "201104.100", "11610509010101"),
            ("63470056356", "16826634099963270099359000", "2026-10-05", "200000.050", "19960101010101"),
            # บัญชีอื่นที่มีวันที่ซ้ำกันในบัญชีเดียว -> ทำให้ D_START_DATE ใช้แยกแถวไม่ได้ทั้งชีต
            ("68070064226", "1", "2026-01-01", "1", "A"),
            ("68070064226", "2", "2026-01-01", "2", "B"),
            ("68070064250", "1", "2026-01-01", "1", "A"),
            ("68070064250", "2", "2026-01-01", "2", "B"),
        ])
        res = X.analyze([sd], [("63470056369", "63470056356"), ("68070064226", "68070064250")])
        rows, _ = matched_rows(res)
        self.assertIn((2, 5), rows)   # 2026-10-05 / 200000.050 คู่กัน
        self.assertIn((3, 4), rows)   # 2026-11-02 / 201104.100 คู่กัน
        self.assertIn((6, 8), rows)
        self.assertIn((7, 9), rows)


class AccountKeyCollisionTest(unittest.TestCase):
    """เลขบัญชีจริงคนละเลข แต่ 6 หลักท้ายบังเอิญตรงกัน ต้องไม่ถูกนำมาเทียบ"""

    def test_long_number_with_same_last_6_digits_is_not_pulled_in(self):
        sd = make_sheet([
            ("68070062588", "a", "2026-01-01", "1", "A"),
            ("68070062527", "a", "2026-01-01", "1", "A"),
            # บัญชีอื่น: 16826683009001551062588000PRI01 -> ...1551062588 (6 หลักท้าย 046377 ตรงกัน)
            ("16826683009001551062588000PRI01", "x", "2026-01-01", "9", "Z"),
        ])
        res = X.analyze([sd], [("68070062588", "68070062527")])
        rows, sheet = matched_rows(res)
        self.assertEqual(rows, [(2, 3)])
        self.assertEqual(sheet["unpaired"], [])

    def test_long_format_of_same_account_still_matches(self):
        sd = make_sheet([
            ("16826680099968070064226000PRI01", "a", "2026-01-01", "1", "A"),
            ("16826680099968070064250000PRI01", "a", "2026-01-01", "1", "A"),
        ])
        res = X.analyze([sd], [("68070064226", "68070064250")])
        rows, _ = matched_rows(res)
        self.assertEqual(rows, [(2, 3)])


class AccountEquivalenceTest(unittest.TestCase):
    """ค่าที่ต่างกันแค่เลขบัญชี OLD -> NEW (ตามคู่ที่กรอก) ให้ถือว่าเหมือนกัน"""

    ROWS = [
        ("63470056369", "16826634099963270099354000", "2026-11-02", "1", "A"),
        ("63470056356", "16826634099963270099356000", "2026-11-02", "1", "A"),
    ]
    PAIRS = [("63470056369", "63470056356"), ("63270099354", "63270099356")]

    def diff_columns(self, options=None):
        res = X.analyze([make_sheet(self.ROWS)], self.PAIRS, options)
        return [c["column"] for p in res["sheets"][0]["pairs"] for c in p["changes"]]

    def test_account_only_differences_are_equal_by_default(self):
        self.assertEqual(self.diff_columns(), [])

    def test_unpaired_account_number_still_differs(self):
        self.ROWS = [self.ROWS[0], ("63470056356", "16826634099963270099377000",
                                    "2026-11-02", "1", "A")]
        self.assertEqual(self.diff_columns(), ["V_CONTRACT_CODE"])

    def test_option_off_reports_account_columns(self):
        self.assertEqual(self.diff_columns({"account_equiv": False}),
                         ["V_XX_BASE_ACCOUNT_NUMBER", "V_CONTRACT_CODE"])


class SimilarityCostTest(unittest.TestCase):
    """บัญชีที่มีหลายร้อยแถว x หลายร้อยคอลัมน์ ต้องเทียบเสร็จเร็ว (เดิมใช้ ~3 นาที)"""

    def test_many_rows_many_columns_is_fast(self):
        import time
        cols = tuple("C%d" % i for i in range(240))
        rows = [(1, ("ACCOUNT_NO",) + cols)]
        for i in range(300):
            rows.append((len(rows) + 1, ("68070064226",) + tuple("o%d_%d" % (i, j) for j in range(240))))
        for i in range(300):
            rows.append((len(rows) + 1, ("68070064250",) + tuple("n%d_%d" % (i, j) for j in range(240))))
        # CPU time ของ process นี้ (ไม่ใช่ wall clock) จึงไม่ fail เมื่อเครื่องโหลดหนัก (QA R-round)
        t = time.process_time()
        res = X.analyze([X.SheetData("big.xlsx", "S", rows)], [("68070064226", "68070064250")])
        self.assertLess(time.process_time() - t, 15)
        self.assertEqual(len(res["sheets"][0]["pairs"]), 300)

    def test_similarity_respects_number_date_and_account_rules(self):
        sd = make_sheet([
            ("63470056369", "63470056369", "2026-10-05", "1,000", "A"),
            ("63470056369", "X", "2026-11-02", "7", "B"),
            ("63470056356", "Y", "02/11/2026", "7.00", "B"),
            ("63470056356", "63470056356", "05-OCT-26", "1000", "A"),
        ])
        res = X.analyze([sd], [("63470056369", "63470056356")])
        rows, _ = matched_rows(res)
        self.assertEqual(rows, [(2, 5), (3, 4)])


ORDER_ROWS = [
    ("63470056369", "16826634099963270099355000", "2026-10-05", "200000.050", "19960101010101"),
    ("63470056369", "16826634099963270099354000", "2026-11-02", "201104.100", "11610509010101"),
    ("63470056356", "16826634099963270099356000", "2026-11-02", "201104.100", "11610509010101"),
    ("63470056356", "16826634099963270099359000", "2026-10-05", "200000.050", "19960101010101"),
    ("68070064226", "1", "2026-01-01", "1", "A"),
    ("68070064226", "2", "2026-01-01", "2", "B"),
    ("68070064250", "1", "2026-01-01", "1", "A"),
    ("68070064250", "2", "2026-01-01", "2", "B"),
    # คนละบัญชี แต่ 6 หลักท้าย (045664) ตรงกับ 68070064226
    ("16826683009001551064226000PRI01", "x", "2026-01-01", "9", "Z"),
]
ORDER_PAIRS = [("63470056369", "63470056356"), ("68070064226", "68070064250")]


class PreviewMatchesCompareTest(unittest.TestCase):
    """หน้าตรวจคู่บัญชี (preview) ต้องจับแถวแบบเดียวกับตอนเทียบจริง และไม่ดึงบัญชีอื่นมาปน"""

    def test_preview_rows_aligned_like_analyze(self):
        prev = X.preview_pairs([make_sheet(ORDER_ROWS)], ORDER_PAIRS)
        p = prev[0]
        self.assertEqual([(o["row"], n["row"]) for o, n in zip(p["old_hits"], p["new_hits"])],
                         [(2, 5), (3, 4)])

    def test_preview_excludes_other_account_with_same_last_6(self):
        prev = X.preview_pairs([make_sheet(ORDER_ROWS)], ORDER_PAIRS)
        self.assertEqual([h["row"] for h in prev[1]["old_hits"]], [6, 7])

    def test_gui_confirm_without_edits_does_not_pin_rows(self):
        import tkinter as tk
        try:
            root = tk.Tk()
        except tk.TclError:
            self.skipTest("no display")
        root.withdraw()
        orig = tk.Misc.wait_window
        tk.Misc.wait_window = lambda self, window=None: None   # เหมือนผู้ใช้กด Yes ทันทีโดยไม่แก้อะไร
        try:
            app = X.CBSAccountCompareApp(root)
            opts = app.current_options()
            _ok, o = app._confirm_pairs([make_sheet(ORDER_ROWS)], ORDER_PAIRS, opts)
        finally:
            tk.Misc.wait_window = orig
            root.destroy()
        self.assertEqual(o["pinned_rows"], {})
        res = X.analyze([make_sheet(ORDER_ROWS)], ORDER_PAIRS, o)
        rows, sheet = matched_rows(res)
        self.assertEqual(rows, [(2, 5), (3, 4), (6, 8), (7, 9)])
        self.assertEqual(sheet["unpaired"], [])


class SameLast6DigitsPairsTest(unittest.TestCase):
    def test_distinct_pairs_with_same_last_6_are_both_kept(self):
        uniq, rows, _ = X.dedupe_pairs([("1111195642", "5555888888"), ("9999195642", "6666888888")])
        self.assertEqual(len(uniq), 2)
        self.assertEqual(rows, 2)

    def test_old_and_new_sharing_last_6_digits_are_compared(self):
        sd = make_sheet([
            ("1111195642", "a", "2026-01-01", "500", "A"),
            ("9999195642", "a", "2026-01-01", "777", "A"),
        ])
        res = X.analyze([sd], [("1111195642", "9999195642")])
        rows, _ = matched_rows(res)
        self.assertEqual(rows, [(2, 3)])
        self.assertEqual(res["pair_stats"][0]["matched"], 1)


class AccountKeyConsistencyTest(unittest.TestCase):
    def test_number_and_text_give_same_key(self):
        self.assertEqual(X.AccountNormalizer.key(1956428370000), X.AccountNormalizer.key("1956428370000"))

    def test_account_list_keeps_accounts_with_same_last_6_apart(self):
        units = X.prepare_units([make_sheet([
            ("1111195642", "a", "2026-01-01", "1", "A"),
            ("9999195642", "a", "2026-01-01", "1", "A"),
            ("68070064226", "a", "2026-01-01", "1", "A"),
            ("16826680099968070064226000PRI01", "a", "2026-01-01", "1", "A"),  # บัญชีเดียวกัน แบบยาว
        ])], {})
        accs = X.scan_accounts(units)
        self.assertEqual(len(accs), 3)
        self.assertEqual(len({a["key"] for a in accs}), 3)
        idx = X.AccountLookup(accs)
        self.assertEqual(idx.find("9999195642")["display"], "9999195642")
        self.assertEqual(idx.find("1111195642")["display"], "1111195642")
        self.assertIsNone(idx.find("5555195642"))
        self.assertEqual(idx.find("68070064226")["rows"], 2)


class ValuePrecisionAndSwapTest(unittest.TestCase):
    def test_large_float_decimals_not_hidden(self):
        self.assertFalse(X.values_equal(19564283701.23, 19564283701.24))
        self.assertEqual(X.cell_text(19564283701.23), "19564283701.23")
        self.assertEqual(X.cell_text(0.1 + 0.2), "0.3")

    def test_swap_needs_account_boundary(self):
        s = X.AccountSwap([("10000000", "90000000")])
        self.assertFalse(X.values_equal("110000000", "190000000", account_swap=s))
        self.assertTrue(X.values_equal("10000000", "90000000", account_swap=s))
        # แบบยาว: เลขบัญชีฝังอยู่ในเลขยาวที่ลงท้าย 000 (หรือ 000 + ตัวอักษร) ยังต้องใช้ได้
        s2 = X.AccountSwap([("63470056369", "63470056356")])
        self.assertTrue(X.values_equal("16826634099963470056369000", "16826634099963470056356000",
                                       account_swap=s2))
        self.assertTrue(X.values_equal("16826634099963470056369000PRI01",
                                       "16826634099963470056356000PRI01", account_swap=s2))

    def test_similarity_counts_cells_equal_without_swap(self):
        # NEW ยังเก็บเลขเดิมในคอลัมน์ V_CONTRACT_CODE -> ต้องจับแถวที่ค่าตรงกันจริงเข้าคู่
        sd = make_sheet([
            ("63470056369", "4444444444", "2026-01-01", "1", "A"),
            ("63470056369", "2222222222", "2026-01-01", "1", "A"),
            ("63470056356", "2222222222", "2026-01-01", "1", "A"),
            ("63470056356", "4444444444", "2026-01-01", "1", "A"),
        ])
        res = X.analyze([sd], [("63470056369", "63470056356"), ("4444444444", "8888888888"),
                               ("2222222222", "3333333333")])
        rows, _ = matched_rows(res)
        self.assertEqual(rows, [(2, 5), (3, 4)])


class ReportTextSafetyTest(unittest.TestCase):
    def test_values_starting_with_equals_are_text(self):
        import tempfile
        import openpyxl
        sd = make_sheet([
            ("63470056369", "=1+1", "2026-01-01", "1", "A"),
            ("63470056356", "=2+2", "2026-01-01", "1", "A"),
        ])
        res = X.analyze([sd], [("63470056369", "63470056356")])
        out = os.path.join(tempfile.mkdtemp(), "r.xlsx")
        X.ReportWriter.write(res, out)
        wb = openpyxl.load_workbook(out)
        cells = [c for ws in wb.worksheets for row in ws.iter_rows() for c in row
                 if isinstance(c.value, str) and c.value.startswith("=")]
        self.assertTrue(cells)
        self.assertTrue(all(c.data_type == "s" for c in cells))


class FastReaderEdgeCasesTest(unittest.TestCase):
    """กรณีที่ตัวอ่านเร็วต้องให้ค่าเหมือน openpyxl หรือส่งต่อให้ openpyxl (ห้ามคืนค่าผิด)"""

    def read(self, cells):
        import io
        xml = ('<worksheet><sheetData><row r="1">' + cells + '</row></sheetData></worksheet>')
        try:
            return list(X._fx_iter_rows(io.BytesIO(xml.encode("utf-8")), [], None, set(), set()))
        except X._FastReadUnsupported:
            return "fallback"

    def test_rich_text_with_empty_self_closing_run(self):
        got = self.read('<c r="A1" t="inlineStr"><is><r><t xml:space="preserve"/></r>'
                        '<r><t>abc</t></r></is></c>')
        self.assertIn(got, ([(1, ("abc",))], "fallback"))

    def test_single_quoted_attributes(self):
        got = self.read("<c r='A1' t='str'><v>00123</v></c>")
        self.assertIn(got, ([(1, ("00123",))], "fallback"))

    def test_spaces_around_equals(self):
        got = self.read('<c r="A1" t = "str"><v>00123</v></c>')
        self.assertIn(got, ([(1, ("00123",))], "fallback"))

    def test_cdata(self):
        got = self.read('<c r="A1" t="inlineStr"><is><t><![CDATA[a<b]]></t></is></c>')
        self.assertIn(got, ([(1, ("a<b",))], "fallback"))


class SummaryFieldValuesTest(unittest.TestCase):
    """ตาราง 'Field ที่ต่างกัน' ในชีต Summary มีคอลัมน์ OLD / NEW / Line ของแต่ละแถว"""

    def test_old_new_line_columns(self):
        import tempfile
        import openpyxl
        sd = make_sheet([
            ("63470056369", "a", "2026-10-05", "73563.360", "A"),
            ("63470056356", "a", "2026-10-05", "73563.370", "A"),
        ])
        res = X.analyze([sd], [("63470056369", "63470056356")])
        out = os.path.join(tempfile.mkdtemp(), "r.xlsx")
        X.ReportWriter.write(res, out)
        wb = openpyxl.load_workbook(out)
        sm = wb["Summary"]
        head = next(r for r in range(1, sm.max_row + 1) if sm.cell(r, 1).value == "Field ที่ต่างกัน")
        self.assertEqual([sm.cell(head, c).value for c in range(5, 8)], ["OLD", "NEW", "Line"])
        self.assertEqual(sm.cell(head + 1, 1).value, "N_EOP_BAL")
        self.assertEqual([sm.cell(head + 1, c).value for c in range(5, 7)], ["73563.360", "73563.370"])
        line = sm.cell(head + 1, 7).value
        report = wb.worksheets[0]
        self.assertEqual(report.cell(line, 1).value, "N_EOP_BAL")   # Line ชี้ไปแถวของ field นั้นในรายงาน
        self.assertEqual(sm.cell(head + 1, 7).hyperlink.location, "'{}'!A{}".format(report.title, line))


class FastReaderTest(unittest.TestCase):
    def test_prefixed_xml_falls_back_instead_of_empty(self):
        import io
        xml = (b'<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
               b'<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>A</x:t></x:is>'
               b'</x:c></x:row></x:sheetData></x:worksheet>')
        with self.assertRaises(X._FastReadUnsupported):
            list(X._fx_iter_rows(io.BytesIO(xml), [], None, set(), set()))

    """ตัวอ่านเร็วต้องให้ค่าเหมือน openpyxl ทุกช่อง (รวมภาษาไทยที่ถูกตัดกลางก้อน)"""

    def test_matches_openpyxl(self):
        import datetime
        import tempfile
        import openpyxl
        tmp = tempfile.mkdtemp()
        path = os.path.join(tmp, "edge.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "ไทย"
        ws.append(["ACCOUNT_NO", "ชื่อ", "DATE", "AMT", "FLAG", "F"])
        ws.append(["68070064226", "สวัสดี & <ทดสอบ> \"q\" 'a'", datetime.date(2026, 1, 5),
                   1234.5, True, "=D2*2"])
        ws.append([68070064250, "line1\nline2", datetime.datetime(2026, 1, 5, 10, 30), 0.1,
                   False, None])
        ws["A6"] = "gap row"
        ws["D6"] = 1e20
        wb.create_sheet("empty")
        wb.save(path)

        ref = openpyxl.load_workbook(path, read_only=True, data_only=True)
        for sheet in ref.worksheets:
            sheet.reset_dimensions()
            want = [(i, tuple(v)) for i, v in enumerate(sheet.iter_rows(values_only=True), 1)
                    if v and any(x not in (None, "") for x in v)]
            with ref._archive.open(sheet._worksheet_path) as src:
                got = [(i, v) for i, v in X._fx_iter_rows(
                    src, sheet._shared_strings, ref.epoch, ref._date_formats,
                    ref._timedelta_formats, chunk=7)
                    if v and any(x not in (None, "") for x in v)]
            self.assertEqual(got, want, sheet.title)
        ref.close()
        self.assertEqual([s.rows for s in X.read_workbook(path)][0][0][1][1], "ชื่อ")

    def test_thai_inline_text_split_across_chunks(self):
        import io
        xml = ('<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>บัญชี</t></is></c>'
               '<c r="C1" s="2" t="inlineStr"><is><t>ทดสอบ &amp; ok</t></is></c></row>'
               '<row r="3"><c r="B3" t="inlineStr"><is><t>สวัสดี</t></is></c>'
               '<c r="C3"><v>12.5</v></c></row></sheetData></worksheet>').encode("utf-8")
        for chunk in (1, 2, 5, 7, 1 << 22):
            got = list(X._fx_iter_rows(io.BytesIO(xml), [], None, set(), set(), chunk=chunk))
            self.assertEqual(got, [(1, ("บัญชี", None, "ทดสอบ & ok")),
                                   (3, (None, "สวัสดี", 12.5))], chunk)


if __name__ == "__main__":
    unittest.main()
