"""QA: F3 (T7-T10) ชื่อคอลัมน์ไม่สนตัวพิมพ์/ช่องว่าง + คำเตือนคอลัมน์ 3 ที่
(ชีตรายงาน WARNING:, ตาราง "คำเตือนคอลัมน์" ใน Summary, บรรทัด [!] ของ format_summary)
และหน้าตรวจคู่ (_confirm_pairs.show_detail) รวมคอลัมน์ด้วย header_key

รัน:  python -m unittest discover -s tests -p "test_*.py"
ไม่แตะไฟล์ข้อมูลจริง: SheetData ในหน่วยความจำ + tempfile.TemporaryDirectory()
ตาม design §0: คอลัมน์ไม่ตรงกันเกิดได้จริงเฉพาะ pool_all_sheets (1 ไฟล์หลายชีต)
"""
import os
import sys
import tempfile
import unittest

import openpyxl

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import excel_compare_new as X  # noqa: E402

OLD, NEW = "63470056369", "63470056356"
PAIRS = [(OLD, NEW)]
WARN_HEAD = ["Table", "ประเภท", "Column", "มีใน", "ไม่มีใน / คอลัมน์ที่ข้าม"]
MISMATCH = "ไม่มีครบทุกไฟล์/ชีต"
DUP = "ชื่อหัวซ้ำ (ข้าม)"


def sd(name, hdr, rows, path="book.xlsx"):
    data = [(1, tuple(hdr))] + [(i, tuple(r)) for i, r in enumerate(rows, start=2)]
    return X.SheetData(path, name, data)


def changes(res):
    return {c["column"]: (c["old"], c["new"])
            for s in res["sheets"] for p in s["pairs"] for c in p["changes"]}


def write_and_read(res):
    """เขียนรายงานลง temp -> (rows ของชีตรายงาน, ws Summary (values), ข้อมูล hidden/outline)"""
    with tempfile.TemporaryDirectory() as d:
        path = os.path.join(d, "out.xlsx")
        X.ReportWriter.write(res, path)
        wb = openpyxl.load_workbook(path)
        rep = [list(r) for r in wb["Account Comparison Report"].iter_rows(values_only=True)]
        sm = wb["Summary"]
        summ = [list(r) for r in sm.iter_rows(values_only=True)]
        dims = {i: (bool(sm.row_dimensions[i].hidden), sm.row_dimensions[i].outlineLevel or 0)
                for i in range(1, sm.max_row + 1)}
        wb.close()
    return rep, summ, dims


def warn_table(summ):
    """-> (index แถวหัว 0-based, [แถวข้อมูล 5 คอลัมน์]) หรือ (None, None)"""
    for i, row in enumerate(summ):
        if list(row[:5]) == WARN_HEAD:
            out = []
            for r in summ[i + 1:]:
                if r[0] is None:
                    break
                out.append(list(r[:5]))
            return i, out
    return None, None


def warning_cells(rep):
    return [r[0] for r in rep if isinstance(r[0], str) and r[0].startswith("WARNING:")]


def bang_lines(res):
    return [x for x in X.format_summary(res).splitlines() if x.startswith("[!]")]


# =========================================================================== T7
class QAHeaderKeyTest(unittest.TestCase):

    def test_key_rules(self):
        k = X.header_key
        self.assertEqual(k("N_EOP_BAL"), k(" n_eop_bal "))
        self.assertEqual(k("CUST  NAME"), k("Cust Name"))
        self.assertEqual(k("Cust\t \nName"), "cust name")
        self.assertEqual(k("Straße"), k("STRASSE"))  # casefold
        self.assertNotEqual(k("ACCT_NO"), k("ACCT NO"))
        self.assertNotEqual(k("ACCTNO"), k("ACCT NO"))
        self.assertEqual(k(2024), "2024")
        self.assertEqual(k(""), "")

    def test_headers_from_row_edge(self):
        headers, dups, skipped = X.headers_from_row(())
        self.assertEqual((list(headers), dups, dict(skipped)), ([], [], {}))
        headers, dups, skipped = X.headers_from_row((None, " Amount ", "AMOUNT", "x", "amount"))
        self.assertEqual(list(headers.items()), [("Amount", 1), ("x", 3)])
        self.assertEqual(dups, ["Amount"])
        self.assertEqual(dict(skipped), {"Amount": [2, 4]})

    def test_unit_col_and_col_name(self):
        u = X.Unit(sd("S", ("V_ACCOUNT_NUMBER", "Cust  Name", "N_EOP_BAL"),
                      [(OLD, "a", "1"), (NEW, "b", "2")]))
        self.assertEqual(u.col("cust name"), 1)
        self.assertEqual(u.col("CUST NAME"), 1)
        self.assertEqual(u.col_name("cust   name"), "Cust  Name")
        self.assertIsNone(u.col("CUSTNAME"))
        self.assertIsNone(u.col_name("nope"))
        self.assertIsNone(u.col(""))
        self.assertEqual(u.dup_headers, [])

    def test_account_columns_override_case_and_space(self):
        s = sd("BILLS", ("ID", "Other  Ref", "N_EOP_BAL"),
               [("1", OLD, "1"), ("2", NEW, "2")])
        for name in ("other ref", "OTHER  REF", " Other Ref "):
            u = X.prepare_units([s], {"account_columns": {"BILLS": name}})[0]
            self.assertEqual((u.account_name, u.account_idx, u.note), ("Other  Ref", 1, None), name)
        res = X.analyze([s], PAIRS, {"account_columns": {"BILLS": "other ref"}})
        self.assertEqual(res["sheets"][0]["account_column"], "Other  Ref")
        self.assertEqual(len(res["sheets"][0]["pairs"]), 1)


# =========================================================================== T8
def mm_case():
    """pool: ชีต A (OLD) / B (NEW) หัวต่างตัวพิมพ์+ช่องว่าง + คอลัมน์ชื่อต่างจริง"""
    a = sd("A", ("V_ACCOUNT_NUMBER", "N_EOP_BAL", "CUST  NAME", "ACCT_NO", "ONLY_A"),
           [(OLD, "100", "Somchai", "1", "a")])
    b = sd("B", ("v_account_number", " n_eop_bal ", "Cust Name", "ACCT NO"),
           [(NEW, "200", "Somsak", "1")])
    return [a, b]


class QACommonColumnsTest(unittest.TestCase):

    def test_case_space_columns_compared_pool(self):
        res = X.analyze(mm_case(), PAIRS, {"pool_all_sheets": True})
        s = res["sheets"][0]
        self.assertIsNone(s["skipped"])
        self.assertEqual(s["compared_columns"], ["V_ACCOUNT_NUMBER", "N_EOP_BAL", "CUST  NAME"])
        self.assertEqual(changes(res), {"N_EOP_BAL": ("100", "200"),
                                        "CUST  NAME": ("Somchai", "Somsak")})
        cols = [m["column"] for m in s["column_mismatches"]]
        self.assertEqual(cols, ["ACCT_NO", "ONLY_A", "ACCT NO"])
        self.assertEqual(s["not_common_columns"], 3)
        for m in s["column_mismatches"]:
            for lab in m["present_in"] + m["missing_in"]:
                self.assertRegex(lab, r"^book\.xlsx \| [AB]$")

    def test_equal_values_case_header_no_change(self):
        a = sd("A", ("V_ACCOUNT_NUMBER", "N_EOP_BAL"), [(OLD, "100.00")])
        b = sd("B", ("V_ACCOUNT_NUMBER", "n_eop_bal"), [(NEW, "100")])
        res = X.analyze([a, b], PAIRS, {"pool_all_sheets": True})
        self.assertEqual(changes(res), {})
        self.assertEqual(res["sheets"][0]["column_mismatches"], [])
        self.assertEqual(res["total_pairs"], 1)

    def test_display_name_from_first_unit(self):
        a = sd("A", ("V_ACCOUNT_NUMBER", "n_eop_bal"), [(OLD, "1")])
        b = sd("B", ("V_ACCOUNT_NUMBER", "N_EOP_BAL"), [(NEW, "2")])
        res = X.analyze([a, b], PAIRS, {"pool_all_sheets": True})
        self.assertEqual(changes(res), {"n_eop_bal": ("1", "2")})

    def test_three_units_present_missing(self):
        a = sd("A", ("V_ACCOUNT_NUMBER", "N_X", "N_Y"), [(OLD, "1", "1")])
        b = sd("B", ("V_ACCOUNT_NUMBER", "n_x"), [(NEW, "1")])
        c = sd("C", ("V_ACCOUNT_NUMBER", "N_X ", "n_y"), [("77777777777", "1", "1")])
        s = X.analyze([a, b, c], PAIRS, {"pool_all_sheets": True})["sheets"][0]
        self.assertEqual(s["compared_columns"], ["V_ACCOUNT_NUMBER", "N_X"])
        self.assertEqual(s["column_mismatches"], [
            {"column": "N_Y", "present_in": ["book.xlsx | A", "book.xlsx | C"],
             "missing_in": ["book.xlsx | B"]}])

    def test_dup_header_by_key_first_column_used(self):
        hdr = ("V_ACCOUNT_NUMBER", "B", "C", "N_EOP_BAL", "E", "F", "n_eop_bal")
        rows = [(OLD, "b", "c", "100", "e", "f", "1"), (NEW, "b", "c", "100", "e", "f", "999")]
        res = X.analyze([sd("S", hdr, rows)], PAIRS, {})
        s = res["sheets"][0]
        self.assertEqual(changes(res), {})
        self.assertEqual(s["dup_headers"], ["N_EOP_BAL"])
        self.assertEqual(s["dup_header_details"], [
            {"column": "N_EOP_BAL", "file": "book.xlsx", "sheet": "S", "skipped_letters": ["G"]}])
        rows = [(OLD, "b", "c", "100", "e", "f", "1"), (NEW, "b", "c", "101", "e", "f", "1")]
        self.assertEqual(changes(X.analyze([sd("S", hdr, rows)], PAIRS, {})),
                         {"N_EOP_BAL": ("100", "101")})

    def test_dup_in_one_unit_and_case_in_other(self):
        a = sd("A", ("V_ACCOUNT_NUMBER", "Amount", "AMOUNT"), [(OLD, "5", "6")])
        b = sd("B", ("V_ACCOUNT_NUMBER", "amount"), [(NEW, "5")])
        s = X.analyze([a, b], PAIRS, {"pool_all_sheets": True})
        sh = s["sheets"][0]
        self.assertEqual(sh["compared_columns"], ["V_ACCOUNT_NUMBER", "Amount"])
        self.assertEqual(changes(s), {})
        self.assertEqual(sh["column_mismatches"], [])
        self.assertEqual([(d["column"], d["sheet"], d["skipped_letters"])
                          for d in sh["dup_header_details"]], [("Amount", "A", ["C"])])

    def test_date_column_option_any_case_pool(self):
        a = sd("A", ("V_ACCOUNT_NUMBER", "D_START_DATE", "N_EOP_BAL"),
               [(OLD, "2026-01-01", "1"), (OLD, "2026-02-01", "2")])
        b = sd("B", ("V_ACCOUNT_NUMBER", "d_start_date", "N_EOP_BAL"),
               [(NEW, "2026-02-01", "2"), (NEW, "2026-01-01", "1")])
        for opt in ("D_START_DATE", "d_start_date", "  D_start_DATE  "):
            res = X.analyze([a, b], PAIRS, {"pool_all_sheets": True, "date_column": opt})
            s = res["sheets"][0]
            self.assertEqual(s["date_column"], "D_START_DATE", opt)
            self.assertEqual(changes(res), {}, opt)
            for p in s["pairs"]:
                self.assertEqual(p["match_by"], "date")
                self.assertEqual(p["old_date"], p["new_date"])

    def test_date_column_unknown_name(self):
        hdr = ("V_ACCOUNT_NUMBER", "D_START_DATE", "N_EOP_BAL")
        rows = [(OLD, "2026-01-01", "1"), (NEW, "2026-01-01", "1")]
        s = X.analyze([sd("S", hdr, rows)], PAIRS, {"date_column": "NOPE"})["sheets"][0]
        self.assertIsNone(s["date_column"])
        self.assertEqual(len(s["pairs"]), 1)

    def test_suffix_column_option_any_case_pool(self):
        a = sd("A", ("V_ACCOUNT_NUMBER", "V_REF", "N_EOP_BAL"),
               [(OLD, "1682668009996807PRI01", "1"), (OLD, "1682668009996807POT01", "2")])
        b = sd("B", ("V_ACCOUNT_NUMBER", "v_ref", "N_EOP_BAL"),
               [(NEW, "1682668009996807POT01", "2"), (NEW, "1682668009996807PRI01", "1")])
        for opt in ("V_REF", "v_ref", " V_Ref "):
            res = X.analyze([a, b], PAIRS, {"pool_all_sheets": True, "suffix_column": opt})
            s = res["sheets"][0]
            self.assertEqual(s["suffix_column"], "V_REF", opt)
            self.assertEqual({p["match_by"] for p in s["pairs"]}, {"suffix"}, opt)
            self.assertEqual(changes(res), {}, opt)

    def test_ignore_and_excluded_any_case(self):
        a = sd("A", ("V_ACCOUNT_NUMBER", "GRP", "N_EOP_BAL", "V_NOTE"), [(OLD, "1", "1", "x")])
        b = sd("B", ("V_ACCOUNT_NUMBER", "grp", "n_eop_bal", "v_note"), [(NEW, "2", "1", "y")])
        s = X.analyze([a, b], PAIRS, {"pool_all_sheets": True, "ignore": ["NOTE"]})
        sh = s["sheets"][0]
        self.assertEqual(sh["excluded_columns"], ["GRP"])
        self.assertEqual(sh["ignored_columns"], ["V_NOTE"])
        self.assertEqual(sh["compared_columns"], ["V_ACCOUNT_NUMBER", "N_EOP_BAL"])
        self.assertEqual(changes(s), {})

    def test_exact_headers_unchanged_normal_mode(self):
        """AC-3.9: หัวตรงเป๊ะ ไม่มีคำเตือน และผลเหมือนการเทียบตรงตัว"""
        hdr = ("V_ACCOUNT_NUMBER", "N_EOP_BAL", "V_NAME")
        s = sd("S", hdr, [(OLD, "1", "x"), (NEW, "2", "x")])
        res = X.analyze([s], PAIRS, {})
        sh = res["sheets"][0]
        self.assertEqual(sh["compared_columns"], list(hdr))
        self.assertEqual(sh["column_mismatches"], [])
        self.assertEqual(sh["dup_header_details"], [])
        self.assertEqual(sh["not_common_columns"], 0)
        self.assertEqual(changes(res), {"N_EOP_BAL": ("1", "2")})
        self.assertEqual(bang_lines(res), [])


# =========================================================================== T9 / T10
def many_case(n_extra=30, n_accounts=6):
    """pool 2 ชีต: n_extra คอลัมน์มีแค่ชีต A, หลายคู่ต่างกันที่ N_EOP_BAL (มีแถวย่อยพับเก็บ)
    + หัวซ้ำในชีต B"""
    extra = tuple("X_COL_%02d" % i for i in range(n_extra))
    pairs, rows_a, rows_b = [], [], []
    for i in range(n_accounts):
        o, n = "4859%07d" % (i * 2 + 10), "4859%07d" % (i * 2 + 11)
        pairs.append((o, n))
        rows_a.append((o, str(i), "same") + ("v",) * n_extra)
        rows_b.append((n, str(i + 100), "SAME" if i == 0 else "same", "dup"))
    a = sd("A", ("V_ACCOUNT_NUMBER", "N_EOP_BAL", "V_TXT") + extra, rows_a)
    b = sd("B", ("V_ACCOUNT_NUMBER", "n_eop_bal", "v_txt", "N_EOP_BAL "), rows_b)
    return [a, b], pairs


class QAReportWarningTest(unittest.TestCase):

    def test_three_places_mismatch_and_dup(self):
        res = X.analyze(mm_case() + [sd("D", ("V_ACCOUNT_NUMBER", "N_EOP_BAL", "n_eop_bal"),
                                        [("88888888888", "1", "2")])],
                        PAIRS, {"pool_all_sheets": True})
        s = res["sheets"][0]
        name = s["sheet_name"]
        rep, summ, _ = write_and_read(res)
        # 1) ชีตรายงาน
        warns = warning_cells(rep)
        for col in ("ACCT_NO", "ACCT NO", "ONLY_A"):
            self.assertTrue(any(": {}  |".format(col) in w and "present in" in w
                                and "missing in" in w for w in warns), (col, warns))
        self.assertTrue(any("Duplicate" in w and "N_EOP_BAL" in w and "book.xlsx | D" in w
                            and w.endswith(": C") for w in warns), warns)
        texts = [r[0] for r in rep if isinstance(r[0], str)]
        self.assertFalse(any(t.startswith("Columns not in every file") for t in texts))
        self.assertFalse(any(t.startswith("Duplicate column names") for t in texts))
        # WARNING อยู่ในส่วนหัวของชีตนั้น (หลัง "Sheet:" และก่อนตารางแรก)
        sheet_row = next(i for i, r in enumerate(rep) if r[0] == "Sheet: " + name)
        first_tbl = next(i for i, r in enumerate(rep) if r[0] == "Field")
        warn_rows = [i for i, r in enumerate(rep)
                     if isinstance(r[0], str) and r[0].startswith("WARNING:")]
        self.assertTrue(all(sheet_row < i < first_tbl for i in warn_rows))
        # 2) Summary
        _, table = warn_table(summ)
        n_mm, n_dup = len(s["column_mismatches"]), len(s["dup_header_details"])
        self.assertGreaterEqual(n_mm, 4)  # ACCT_NO, ONLY_A, ACCT NO, + คอลัมน์ที่ D ไม่มี
        self.assertEqual(len(table), n_mm + n_dup)
        self.assertEqual([r[1] for r in table], [MISMATCH] * n_mm + [DUP] * n_dup)
        self.assertTrue(all(r[0] == name for r in table))
        self.assertIn([name, DUP, "N_EOP_BAL",
                       "book.xlsx | D", "C"], table)
        only_a = next(r for r in table if r[2] == "ONLY_A")
        self.assertEqual(only_a[3], "book.xlsx | A")
        self.assertEqual(only_a[4], "book.xlsx | B, book.xlsx | D")
        # 3) format_summary
        lines = bang_lines(res)
        for col in ("ACCT_NO", "ACCT NO", "ONLY_A"):
            self.assertTrue(any(x.startswith("[!] {}:".format(name)) and "'{}'".format(col) in x
                                for x in lines), (col, lines))
        self.assertTrue(any("'N_EOP_BAL'" in x and "book.xlsx | D" in x and x.endswith("C")
                            for x in lines), lines)

    def test_dup_only_normal_mode_three_places(self):
        hdr = ("V_ACCOUNT_NUMBER", "N_EOP_BAL", "n_eop_bal", "N_EOP_BAL")
        res = X.analyze([sd("LOANS", hdr, [(OLD, "1", "2", "3"), (NEW, "1", "9", "9")])],
                        PAIRS, {})
        rep, summ, _ = write_and_read(res)
        self.assertEqual(len(warning_cells(rep)), 1)
        self.assertIn("skipped column(s): C, D", warning_cells(rep)[0])
        _, table = warn_table(summ)
        self.assertEqual(table, [["LOANS", DUP, "N_EOP_BAL", "book.xlsx | LOANS", "C, D"]])
        lines = bang_lines(res)
        self.assertEqual(len(lines), 1)
        self.assertIn("LOANS", lines[0])
        self.assertIn("C, D", lines[0])

    def test_no_warnings_anywhere_when_exact(self):
        hdr = ("V_ACCOUNT_NUMBER", "N_EOP_BAL")
        a = sd("A", hdr, [(OLD, "1")])
        b = sd("B", hdr, [(NEW, "2")])
        res = X.analyze([a, b], PAIRS, {"pool_all_sheets": True})
        rep, summ, _ = write_and_read(res)
        self.assertEqual(warning_cells(rep), [])
        self.assertEqual(warn_table(summ), (None, None))
        self.assertEqual(bang_lines(res), [])
        self.assertFalse(any(isinstance(c, str) and c in WARN_HEAD[1:]
                             for row in summ for c in row))

    def test_layout_many_mismatches_no_overlap(self):
        sheets, pairs = many_case(n_extra=30, n_accounts=6)
        res = X.analyze(sheets, pairs, {"pool_all_sheets": True})
        s = res["sheets"][0]
        self.assertEqual(len(s["pairs"]), 6)
        self.assertEqual(len(s["column_mismatches"]), 30)
        self.assertEqual(len(s["dup_header_details"]), 1)
        rep, summ, dims = write_and_read(res)
        # หาตาราง Field
        r2 = next(i for i, r in enumerate(summ) if r[0] == "Field ที่ต่างกัน")
        hidx, table = warn_table(summ)
        self.assertIsNotNone(hidx)
        field_rows = summ[r2 + 1:hidx]
        filled = [r for r in field_rows if any(v is not None for v in r)]
        # 6 คู่ต่างที่ N_EOP_BAL + 1 คู่ต่างที่ V_TXT = 7 แถว (รวมแถวย่อยที่พับเก็บ)
        self.assertEqual(len(filled), 7)
        for r in filled:
            self.assertIsNotNone(r[2])            # Account Pair
            self.assertIsInstance(r[7], int)      # OLD Row
            self.assertIsInstance(r[8], int)      # NEW Row
        self.assertEqual(sum(1 for r in filled if r[0] == "N_EOP_BAL"), 1)
        # มีแถวว่างอย่างน้อย 1 แถวคั่น และไม่มีแถวพับเก็บ/outline ในตารางคำเตือน
        self.assertTrue(all(v is None for v in summ[hidx - 1]))
        hidden_field = [i for i in range(r2 + 2, hidx + 1) if dims[i][0]]
        self.assertEqual(len(hidden_field), 5)
        for xl_row in range(hidx + 1, hidx + 2 + len(table)):
            self.assertEqual(dims.get(xl_row, (False, 0)), (False, 0), xl_row)
        self.assertEqual(len(table), 31)
        self.assertEqual([r[1] for r in table], [MISMATCH] * 30 + [DUP])
        self.assertEqual([r[2] for r in table[:30]], ["X_COL_%02d" % i for i in range(30)])
        # ไม่มีอะไรเขียนทับคอลัมน์ 6+ ของแถวคำเตือน
        for r in summ[hidx:hidx + 1 + len(table)]:
            self.assertTrue(all(v is None for v in r[5:]), r)
        # ตารางแรก (Sheet summary) ไม่ถูกแตะ
        self.assertEqual(summ[0][0], "Sheet")

    def test_layout_no_field_diffs_with_warnings(self):
        a = sd("A", ("V_ACCOUNT_NUMBER", "N_EOP_BAL", "ONLY_A"), [(OLD, "1", "z")])
        b = sd("B", ("V_ACCOUNT_NUMBER", "N_EOP_BAL"), [(NEW, "1")])
        res = X.analyze([a, b], PAIRS, {"pool_all_sheets": True})
        rep, summ, _ = write_and_read(res)
        r2 = next(i for i, r in enumerate(summ) if r[0] == "Field ที่ต่างกัน")
        self.assertEqual(summ[r2 + 1][0], "ไม่มี field ที่ต่างกัน")
        hidx, table = warn_table(summ)
        self.assertGreater(hidx, r2 + 2)
        self.assertEqual(table, [["(ทุกชีตที่เลือก)", MISMATCH, "ONLY_A", "book.xlsx | A",
                                  "book.xlsx | B"]])

    def test_skipped_group_no_common_columns_warns_everywhere(self):
        """กลุ่มที่ถูกข้ามเพราะไม่มีคอลัมน์ร่วมเลย: ทั้ง 3 ที่ต้องบอกชื่อคอลัมน์ที่ไม่ได้เทียบ"""
        a = sd("A", ("V_ACCOUNT_NUMBER", "N_A"), [(OLD, "1")])
        b = sd("B", ("ACCT_NO", "N_B"), [(NEW, "1")])
        res = X.analyze([a, b], PAIRS, {"pool_all_sheets": True})
        s = res["sheets"][0]
        self.assertTrue(s["skipped"])
        self.assertEqual(len(s["column_mismatches"]), 4)
        rep, summ, _ = write_and_read(res)
        _, table = warn_table(summ)
        self.assertEqual(len(table), 4)
        self.assertEqual(len([x for x in bang_lines(res) if "ไม่ได้เทียบ" in x]), 4)
        self.assertEqual(len(warning_cells(rep)), 4, "AC-3.6: detail sheet has no WARNING lines")

    # ---- T9 re-test หลังแก้สาขา skipped ใน ReportWriter.write
    @staticmethod
    def _skipped_pool_file(path="f1.xlsx"):
        a = sd("A", ("V_ACCOUNT_NUMBER", "N_A"), [(OLD, "1")], path=path)
        b = sd("B", ("ACCT_NO", "N_B"), [(NEW, "1")], path=path)
        return [a, b]

    def test_skipped_group_warning_block_layout(self):
        """skipped + mismatch: Sheet-title, ว่าง 1, WARNING x4 ติดกัน, ว่าง 1 ตามด้วยของถัดไป"""
        a, b = self._skipped_pool_file("book.xlsx")
        c = sd("C", ("V_ACCOUNT_NUMBER",), [], path="book.xlsx")  # unit skip (ไม่มีข้อมูล)
        res = X.analyze([a, b, c], PAIRS, {"pool_all_sheets": True})
        names = [(s["sheet_name"], bool(s["skipped"]), len(s["column_mismatches"]))
                 for s in res["sheets"]]
        self.assertEqual(names[0][1:], (True, 4))
        self.assertEqual(names[1], ("C", True, 0))
        rep, _, _ = write_and_read(res)
        col_a = [r[0] for r in rep]
        t0 = next(i for i, v in enumerate(col_a)
                  if isinstance(v, str) and v.startswith("Sheet: " + names[0][0]))
        self.assertIn("ไม่มีคอลัมน์ร่วม", col_a[t0])
        self.assertIsNone(col_a[t0 + 1])
        block = col_a[t0 + 2:t0 + 6]
        self.assertTrue(all(isinstance(v, str) and v.startswith("WARNING:") for v in block), block)
        for col in ("V_ACCOUNT_NUMBER", "N_A", "ACCT_NO", "N_B"):
            self.assertTrue(any(": {}  |".format(col) in w for w in block), (col, block))
        self.assertIsNone(col_a[t0 + 6])
        self.assertEqual(col_a[t0 + 7], "Sheet: C  (ข้าม - {})".format(res["sheets"][1]["skipped"]))
        # ชีต C ที่ไม่มี mismatch -> หัวเรื่องแล้วว่าง ไม่มี WARNING ก่อนบล็อก "Summary:" ท้ายชีต
        self.assertIsNone(col_a[t0 + 8])
        tail = [v for v in col_a[t0 + 8:] if v is not None]
        self.assertEqual(tail[0], "Summary:")
        self.assertEqual(len(warning_cells(rep)), 4)

    def test_skipped_without_mismatch_keeps_old_layout(self):
        """skipped ที่ไม่มีรายการคอลัมน์ -> หัวเรื่อง + เว้น 1 แถว (เหมือนเดิม) ไม่มี WARNING"""
        s1 = sd("E1", ("V_ACCOUNT_NUMBER",), [])                      # ไม่มีข้อมูล
        s2 = sd("E2", ("V_ACCOUNT_NUMBER", "N_X"), [("abc", "1")])   # ไม่มีเลขบัญชี
        ok = sd("OK", ("V_ACCOUNT_NUMBER", "N_X"), [(OLD, "1"), (NEW, "2")])
        res = X.analyze([s1, s2, ok], PAIRS, {})
        self.assertEqual([(s["sheet_name"], bool(s["skipped"])) for s in res["sheets"]],
                         [("E1", True), ("E2", True), ("OK", False)])
        rep, _, _ = write_and_read(res)
        col_a = [r[0] for r in rep]
        self.assertTrue(col_a[0].startswith("Account Comparison Report:"))
        self.assertIsNone(col_a[1])
        self.assertEqual(col_a[2], "Sheet: E1  (ข้าม - {})".format(res["sheets"][0]["skipped"]))
        self.assertIsNone(col_a[3])
        self.assertEqual(col_a[4], "Sheet: E2  (ข้าม - {})".format(res["sheets"][1]["skipped"]))
        self.assertIsNone(col_a[5])
        self.assertEqual(col_a[6], "Sheet: OK")
        self.assertEqual(warning_cells(rep), [])
        # ชีตปกติยังมีตารางและค่าที่ต่าง
        self.assertIn("Field", col_a)
        flat = [v for r in rep for v in r]
        self.assertIn("N_X", flat)

    def test_skipped_without_keys_no_extra_rows(self):
        """entry เก่าที่ไม่มี key column_mismatches/dup_header_details -> ไม่เขียนอะไรเพิ่ม"""
        ok = sd("OK", ("V_ACCOUNT_NUMBER", "N_X"), [(OLD, "1"), (NEW, "2")])
        res = X.analyze([ok], PAIRS, {})
        legacy = {"sheet_name": "OLDSKIP", "files": ["book.xlsx"], "account_column": None,
                  "total_rows": 0, "compared_columns": [], "excluded_columns": [],
                  "ignored_columns": [], "not_common_columns": 0, "dup_headers": [],
                  "headerless": [], "notes": [], "pairs": [], "unpaired": [],
                  "difference_pairs": 0, "date_column": None, "skipped": "เก่า"}
        res["sheets"].insert(0, legacy)
        rep, _, _ = write_and_read(res)
        col_a = [r[0] for r in rep]
        self.assertEqual(col_a[2], "Sheet: OLDSKIP  (ข้าม - เก่า)")
        self.assertIsNone(col_a[3])
        self.assertEqual(col_a[4], "Sheet: OK")

    def test_skipped_group_then_normal_group_not_overwritten(self):
        """2 ไฟล์ pool: ไฟล์แรกถูกข้าม (มี WARNING), ไฟล์ที่สองเทียบปกติ -> หัวเรื่อง/ตารางของ
        ไฟล์ที่สองอยู่ครบ ไม่ถูกเขียนทับ และ WARNING ไม่ปนเข้าส่วนของไฟล์ที่สอง"""
        hdr = ("V_ACCOUNT_NUMBER", "N_EOP_BAL")
        c = sd("C", hdr, [(OLD, "100")], path="f2.xlsx")
        d = sd("D", hdr, [(NEW, "200")], path="f2.xlsx")
        res = X.analyze(self._skipped_pool_file("f1.xlsx") + [c, d], PAIRS,
                        {"pool_all_sheets": True})
        s1, s2 = res["sheets"]
        self.assertTrue(s1["skipped"])
        self.assertEqual(len(s1["column_mismatches"]), 4)
        self.assertIsNone(s2["skipped"])
        self.assertEqual(s2["column_mismatches"], [])
        self.assertEqual(changes(res), {"N_EOP_BAL": ("100", "200")})
        rep, summ, _ = write_and_read(res)
        col_a = [r[0] for r in rep]
        t1 = col_a.index("Sheet: {}  (ข้าม - {})".format(s1["sheet_name"], s1["skipped"]))
        t2 = col_a.index("Sheet: {}".format(s2["sheet_name"]))
        self.assertEqual(t2, t1 + 7)  # title, ว่าง, 4 WARNING, ว่าง
        warn_rows = [i for i, v in enumerate(col_a)
                     if isinstance(v, str) and v.startswith("WARNING:")]
        self.assertEqual(warn_rows, list(range(t1 + 2, t1 + 6)))
        self.assertTrue(all("f1.xlsx" in col_a[i] for i in warn_rows))
        # ส่วนหัวของไฟล์ที่สองครบ (Files/Account Column/... ไม่ถูกแทนที่)
        after = [v for v in col_a[t2 + 1:] if isinstance(v, str)]
        self.assertTrue(any(v.startswith("Account Column: V_ACCOUNT_NUMBER") for v in after), after)
        self.assertTrue(any(v.startswith("Rows in sheet:") for v in after), after)
        self.assertIn("Field", col_a[t2 + 1:])
        flat = [v for r in rep[t2:] for v in r]
        self.assertIn("N_EOP_BAL", flat)
        self.assertTrue({"100", "200"} <= set(map(str, flat)), flat)
        # Summary: ตารางคำเตือน 4 แถวของกลุ่มที่ถูกข้ามเท่านั้น
        _, table = warn_table(summ)
        self.assertEqual(len(table), 4)
        self.assertTrue(all(r[0] == s1["sheet_name"] for r in table))


class QAFormatSummaryLimitTest(unittest.TestCase):

    def _res(self, n_extra, n_dup=0):
        extra = tuple("X_COL_%02d" % i for i in range(n_extra))
        dups = tuple("x_col_%02d" % i for i in range(n_dup))
        a = sd("A", ("V_ACCOUNT_NUMBER", "N_EOP_BAL") + extra + dups,
               [(OLD, "1") + ("v",) * (n_extra + n_dup)])
        b = sd("B", ("V_ACCOUNT_NUMBER", "N_EOP_BAL"), [(NEW, "1")])
        return X.analyze([a, b], PAIRS, {"pool_all_sheets": True})

    def _sheet_lines(self, res):
        name = res["sheets"][0]["sheet_name"]
        return [x for x in bang_lines(res) if x.startswith("[!] {}:".format(name))]

    def test_exactly_20_no_more_line(self):
        lines = self._sheet_lines(self._res(20))
        self.assertEqual(len(lines), 20)
        self.assertFalse(any("... อีก" in x for x in lines))

    def test_21_items(self):
        lines = self._sheet_lines(self._res(21))
        self.assertEqual(len(lines), 21)
        self.assertTrue(lines[-1].endswith("... อีก 1 รายการ"), lines[-1])
        self.assertIn("'X_COL_19'", lines[-2])

    def test_mismatch_then_dup_combined_limit(self):
        res = self._res(18, n_dup=5)  # 18 mismatch + 5 dup = 23
        s = res["sheets"][0]
        self.assertEqual((len(s["column_mismatches"]), len(s["dup_header_details"])), (18, 5))
        lines = self._sheet_lines(res)
        self.assertEqual(len(lines), 21)
        self.assertTrue(all("ไม่ได้เทียบ" in x for x in lines[:18]))
        self.assertTrue(all("ซ้ำ" in x for x in lines[18:20]))
        self.assertTrue(lines[-1].endswith("... อีก 3 รายการ"))
        # Summary ในไฟล์ไม่จำกัดจำนวน
        _, summ, _ = write_and_read(res)
        self.assertEqual(len(warn_table(summ)[1]), 23)

    def test_limit_is_per_sheet(self):
        r1 = self._res(25)
        extra = tuple("Y_%02d" % i for i in range(22))
        c = sd("C", ("V_ACCOUNT_NUMBER", "N_EOP_BAL") + extra, [(OLD, "1") + ("v",) * 22],
               path="two.xlsx")
        d = sd("D", ("V_ACCOUNT_NUMBER", "N_EOP_BAL"), [(NEW, "1")], path="two.xlsx")
        a_b = [sd("A", ("V_ACCOUNT_NUMBER", "N_EOP_BAL") + tuple("X_%02d" % i for i in range(25)),
                  [(OLD, "1") + ("v",) * 25]),
               sd("B", ("V_ACCOUNT_NUMBER", "N_EOP_BAL"), [(NEW, "1")])]
        res = X.analyze(a_b + [c, d], PAIRS, {"pool_all_sheets": True})
        names = [s["sheet_name"] for s in res["sheets"]]
        self.assertEqual(len(names), 2)
        lines = bang_lines(res)
        for nm, more in zip(names, (5, 2)):
            mine = [x for x in lines if x.startswith("[!] {}:".format(nm))]
            self.assertEqual(len(mine), 21, nm)
            self.assertTrue(mine[-1].endswith("... อีก {} รายการ".format(more)), mine[-1])
        self.assertTrue(r1)

    def test_warning_block_position(self):
        res = self._res(2)
        text = X.format_summary(res).splitlines()
        i_field = next(i for i, x in enumerate(text) if x.startswith("Field ที่ต่างกัน"))
        i_warn = next(i for i, x in enumerate(text) if "ไม่ได้เทียบ" in x)
        self.assertGreater(i_warn, i_field)


# =========================================================================== confirm dialog
class QAConfirmDialogMergeTest(unittest.TestCase):

    def test_show_detail_merges_by_header_key(self):
        import tkinter as tk
        from tkinter import ttk
        try:
            root = tk.Tk()
        except tk.TclError:
            self.skipTest("no display")
        root.withdraw()
        captured = {}

        def fake_wait(win, window=None):
            win.update()
            stack = [win]
            while stack:
                w = stack.pop()
                stack.extend(w.winfo_children())
                if isinstance(w, ttk.Treeview) and tuple(w["columns"]) == ("field", "old", "new"):
                    captured["rows"] = [(tuple(w.item(i, "values")), tuple(w.item(i, "tags")))
                                        for i in w.get_children()]

        orig = tk.Misc.wait_window
        tk.Misc.wait_window = fake_wait
        try:
            app = X.CBSAccountCompareApp(root)
            opts = app.current_options()
            opts["pool_all_sheets"] = True
            app._confirm_pairs(mm_case(), PAIRS, opts)
        finally:
            tk.Misc.wait_window = orig
            root.destroy()
        rows = captured.get("rows")
        self.assertTrue(rows, "detail tree not found / empty")
        body = {v[0]: (v[1], v[2], "diff" in t) for v, t in rows[1:]}
        names = [v[0] for v, _ in rows[1:]]
        # N_EOP_BAL / n_eop_bal เป็นแถวเดียว
        self.assertEqual(len([n for n in names if X.header_key(n) == "n_eop_bal"]), 1)
        self.assertEqual(len([n for n in names if X.header_key(n) == "cust name"]), 1)
        self.assertEqual(len([n for n in names if X.header_key(n) == "v_account_number"]), 1)
        self.assertEqual(body["N_EOP_BAL"], ("100", "200", True))
        self.assertEqual(body["CUST  NAME"], ("Somchai", "Somsak", True))
        # ชื่อต่างจริงยังแยกแถว และมีค่าฝั่งเดียว
        self.assertEqual(body["ACCT_NO"][:2], ("1", ""))
        self.assertEqual(body["ACCT NO"][:2], ("", "1"))
        self.assertEqual(body["ONLY_A"][:2], ("a", ""))
        # V_ACCOUNT_NUMBER, N_EOP_BAL, CUST  NAME, ACCT_NO, ONLY_A, ACCT NO
        self.assertEqual(len(names), 6)


if __name__ == "__main__":
    unittest.main()
