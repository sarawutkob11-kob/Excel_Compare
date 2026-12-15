"""QA: T5 (GUI คู่เลขลูกค้า + checkbox + หน้าตรวจคู่), T6 (OLD Row/NEW Row/OLD File/NEW File ใน Summary)
และ float fix ของคู่เลขลูกค้า (_pair_item_text)

รัน:  python -m unittest discover -s tests -p "test_*.py"
ไม่แตะไฟล์ข้อมูลจริง: ใช้ SheetData ในหน่วยความจำ + tempfile.TemporaryDirectory()
"""
import json
import os
import sys
import tempfile
import unittest

import openpyxl

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import excel_compare_new as X  # noqa: E402

HDR = ("V_XX_BASE_ACCOUNT_NUMBER", "V_CONTRACT_CODE", "D_START_DATE", "N_EOP_BAL", "V_PROD_CODE")
ACCT = [("63470056369", "63470056356")]
CUST = [("96054409", "96054673")]
OLD30 = "001600000000000000000096054409"
NEW30 = "001600000000000000000096054673"
BASE_HEADS = ["Field ที่ต่างกัน", "จำนวนที่ซ้ำกัน (คู่บัญชี)", "Account Pair", "Table",
              "OLD", "NEW", "Line", "OLD Row", "NEW Row"]


def make_sheet(rows, name="BILLS", path="book.xlsx", start=2, header_at=1, step=1):
    data = [(header_at, HDR)] + [(start + i * step, tuple(r)) for i, r in enumerate(rows)]
    return X.SheetData(path, name, data)


def contract_sheet(old_code, new_code):
    return make_sheet([
        ("63470056369", old_code, "2026-01-01", "1", "A"),
        ("63470056356", new_code, "2026-01-01", "1", "A"),
    ])


def changes_of(res):
    return [c for s in res["sheets"] for p in s["pairs"] for c in p["changes"]]


# ---------------------------------------------------------------------------
# float fix
# ---------------------------------------------------------------------------
class QAPairItemTextTest(unittest.TestCase):
    def test_float_integral(self):
        self.assertEqual(X._pair_item_text(96054409.0), "96054409")
        self.assertEqual(X._pair_item_text(0.0), "0")

    def test_other_values(self):
        self.assertEqual(X._pair_item_text(96054409), "96054409")
        self.assertEqual(X._pair_item_text(" 0096054409 "), "0096054409")
        self.assertEqual(X._pair_item_text(1.5), "1.5")
        nan = float("nan")
        self.assertEqual(X._pair_item_text(nan), "nan")       # ไม่ error
        self.assertEqual(X._pair_item_text(float("inf")), "inf")
        self.assertEqual(X._pair_item_text(1e20), str(1e20))  # ใหญ่เกินไม่แปลง ไม่ error

    def test_float_pairs_through_config(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "cfg.json")
            with open(path, "w", encoding="utf-8") as fh:
                json.dump({"version": 3, "pairs": [list(ACCT[0])],
                           "customer_pairs": [[96054409.0, 96054673.0]]}, fh)
            opts, _pairs = X.load_config(path)[:2]
        self.assertEqual(opts["customer_pairs"], [("96054409", "96054673")])

    def test_float_pairs_end_to_end(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT,
                        {"customer_pairs": [(96054409.0, 96054673.0)]})
        self.assertEqual(changes_of(res), [])
        self.assertEqual(res["customer_pairs"], [("96054409", "96054673")])


# ---------------------------------------------------------------------------
# T5 GUI
# ---------------------------------------------------------------------------
class QAGuiBase(unittest.TestCase):
    def setUp(self):
        import tkinter as tk
        try:
            self.root = tk.Tk()
        except tk.TclError:
            self.skipTest("no display")
        self.root.withdraw()
        self.app = X.CBSAccountCompareApp(self.root)

    def tearDown(self):
        self.root.destroy()

    def set_text(self, text):
        import tkinter as tk
        self.app.cust_text.delete("1.0", tk.END)
        self.app.cust_text.insert("1.0", text)
        self.app._update_cust_info()

    def text(self):
        import tkinter as tk
        return self.app.cust_text.get("1.0", tk.END)


class QAGuiTextParsingTest(QAGuiBase):
    def test_widget_class_and_thai_ctrl_binding(self):
        import tkinter as tk
        self.assertIsInstance(self.app.cust_text, tk.Text)
        self.assertEqual(self.app.cust_text.winfo_class(), "Text")
        self.assertTrue(self.root.bind_class("Text", "<Control-KeyPress>"))
        # ช่องคู่ลูกค้าไม่ได้ตัด class binding ออก (bindtags ยังมี Text)
        self.assertIn("Text", self.app.cust_text.bindtags())

    def test_initial_badge(self):
        self.assertEqual(self.app.cust_info_var.get(), "0 คู่")
        self.assertTrue(self.app.custeq_var.get())

    def test_blank_and_empty(self):
        self.set_text("")
        self.assertEqual(self.app.current_options()["customer_pairs"], [])
        self.assertEqual(self.app.cust_info_var.get(), "0 คู่")
        self.set_text("\n\n   \n\t\n")
        self.assertEqual(self.app.current_options()["customer_pairs"], [])
        self.assertEqual(self.app.cust_info_var.get(), "0 คู่")

    def test_mixed_separators_header_blank_thai(self):
        self.set_text(
            "﻿OLD\tNEW\n"
            "\n"
            "เลขลูกค้าเก่า\tเลขลูกค้าใหม่\n"
            "# comment 77777777 11111111\n"
            "96054409\t96054673\r\n"
            "  11111111 , 99999999  \n"
            "55555555;66666666\n"
            "44444444 -> 22222222\n"
            "88888888 → 33333333\n"
            "19191919 | 56565656\n"
            "42424242    83838383\n"
            "\"70707070\"\t'10101010'\n"
        )
        o = self.app.current_options()
        self.assertEqual(o["customer_pairs"], [
            ("96054409", "96054673"), ("11111111", "99999999"), ("55555555", "66666666"),
            ("44444444", "22222222"), ("88888888", "33333333"), ("19191919", "56565656"),
            ("42424242", "83838383"), ("70707070", "10101010")])
        self.assertEqual(self.app.cust_info_var.get(), "8 คู่")

    def test_invalid_lines_counted(self):
        self.set_text("96054409\t96054673\n123 456 789\nลูกค้า 96054409\n77777777\n")
        o = self.app.current_options()
        self.assertEqual(o["customer_pairs"], [("96054409", "96054673")])
        self.assertEqual(self.app.cust_info_var.get(), "1 คู่, ข้าม 3 บรรทัด")

    def test_excel_paste_with_trailing_tab_columns(self):
        # copy 2 คอลัมน์จาก Excel ได้ "OLD\tNEW\r\n..." และมีบรรทัดว่างท้าย
        self.set_text("OLD\tNEW\r\n96054409\t96054673\r\n11111111\t99999999\r\n")
        self.assertEqual(self.app.current_options()["customer_pairs"],
                         [("96054409", "96054673"), ("11111111", "99999999")])
        self.assertEqual(self.app.cust_info_var.get(), "2 คู่")

    def test_thousands_badge(self):
        self.set_text("\n".join("{}\t{}".format(10000000 + i, 90000000 + i) for i in range(1200)))
        self.assertEqual(self.app.cust_info_var.get(), "1,200 คู่")


class QAGuiApplyOptionsTest(QAGuiBase):
    def test_round_trip_many_pairs(self):
        pairs = [("96054409", "96054673"), ("0011111111", "99999999"), ("12345", "67890")]
        self.app.apply_options({"customer_pairs": pairs, "customer_equiv": False})
        o = self.app.current_options()
        self.assertEqual(o["customer_pairs"], pairs)
        self.assertFalse(o["customer_equiv"])
        self.assertEqual(self.text().strip().splitlines(),
                         ["96054409\t96054673", "0011111111\t99999999", "12345\t67890"])
        self.assertEqual(self.app.cust_info_var.get(), "3 คู่")

    def test_round_trip_then_back_on(self):
        self.app.apply_options({"customer_pairs": CUST, "customer_equiv": False})
        self.app.apply_options({"customer_equiv": True})
        o = self.app.current_options()
        self.assertTrue(o["customer_equiv"])
        self.assertEqual(o["customer_pairs"], CUST)

    def test_apply_empty_clears(self):
        self.set_text("96054409\t96054673\n")
        self.app.apply_options({"customer_pairs": []})
        self.assertEqual(self.app.current_options()["customer_pairs"], [])
        self.assertEqual(self.text().strip(), "")
        self.assertEqual(self.app.cust_info_var.get(), "0 คู่")

    def test_apply_same_pairs_keeps_user_text(self):
        typed = "OLD,NEW\n96054409, 96054673\nbad line 1 2 3\n"
        self.set_text(typed)
        self.app.apply_options({"customer_pairs": CUST})
        self.assertEqual(self.text().rstrip("\n"), typed.rstrip("\n"))
        self.assertEqual(self.app.cust_info_var.get(), "1 คู่, ข้าม 1 บรรทัด")

    def test_apply_text_value_and_floats(self):
        self.app.apply_options({"customer_pairs": "96054409,96054673\n11111111 99999999"})
        self.assertEqual(self.app.current_options()["customer_pairs"],
                         [("96054409", "96054673"), ("11111111", "99999999")])
        self.app.apply_options({"customer_pairs": [[96054409.0, 96054673.0]]})
        self.assertEqual(self.text().strip(), "96054409\t96054673")
        self.assertEqual(self.app.current_options()["customer_pairs"], CUST)

    def test_apply_malformed_raises_and_keeps_widget(self):
        self.set_text("96054409\t96054673")
        with self.assertRaises(ValueError):
            self.app.apply_options({"customer_pairs": [["only-one"]]})
        self.assertEqual(self.app.current_options()["customer_pairs"], CUST)

    def test_apply_does_not_touch_other_options(self):
        self.app.digits_var.set("6")
        self.app.accteq_var.set(False)
        self.app.apply_options({"customer_pairs": CUST, "customer_equiv": False})
        o = self.app.current_options()
        self.assertEqual(o["digits"], 6)
        self.assertFalse(o["account_equiv"])

    def test_undo_after_apply_does_not_restore_old_text(self):
        self.set_text("11111111\t99999999")
        self.app.apply_options({"customer_pairs": CUST})
        import tkinter as tk
        try:
            self.app.cust_text.edit_undo()
        except tk.TclError:
            pass   # ไม่มี undo stack = ถูกต้อง
        self.assertEqual(self.app.current_options()["customer_pairs"], CUST)


class QAGuiConfigTest(QAGuiBase):
    def test_save_load_apply(self):
        self.set_text("OLD\tNEW\n96054409\t96054673\n11111111\t99999999\n")
        self.app.custeq_var.set(False)
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "cfg.json")
            X.save_config(path, self.app.current_options(), ACCT)
            with open(path, encoding="utf-8") as fh:
                data = json.load(fh)
            self.assertEqual(data["customer_pairs"],
                             [["96054409", "96054673"], ["11111111", "99999999"]])
            self.assertIs(data["customer_equiv"], False)
            # ล้างช่อง + ติ๊กกลับ แล้วโหลด
            self.set_text("")
            self.app.custeq_var.set(True)
            opts, pairs = X.load_config(path)[:2]
        self.app.apply_options(opts)
        o = self.app.current_options()
        self.assertEqual(o["customer_pairs"], [("96054409", "96054673"), ("11111111", "99999999")])
        self.assertFalse(o["customer_equiv"])
        self.assertEqual(self.app.cust_info_var.get(), "2 คู่")
        self.assertEqual(pairs, ACCT)

    def test_old_config_without_keys(self):
        self.set_text("96054409\t96054673\n")
        self.app.custeq_var.set(False)
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "old.json")
            with open(path, "w", encoding="utf-8") as fh:
                json.dump({"version": 2, "digits": 8, "numeric_equiv": True,
                           "pairs": [list(ACCT[0])]}, fh)
            opts, pairs = X.load_config(path)[:2]
        self.assertNotIn("customer_pairs", opts)
        self.assertNotIn("customer_equiv", opts)
        self.app.apply_options(opts)
        o = self.app.current_options()
        self.assertEqual(o["customer_pairs"], CUST)
        self.assertFalse(o["customer_equiv"])
        self.assertEqual(o["digits"], 8)

    def test_load_config_via_app(self):
        """ปุ่มโหลด config ของ GUI (load_config_file) ใช้ค่าคู่ลูกค้าด้วย"""
        if not hasattr(self.app, "load_config_file"):
            self.skipTest("no load_config_file")
        import tkinter.messagebox as mb
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "cfg.json")
            X.save_config(path, {"customer_pairs": CUST, "customer_equiv": False}, ACCT)
            orig = {n: getattr(mb, n) for n in ("showinfo", "showwarning", "showerror",
                                                "askyesno", "askokcancel", "askyesnocancel")}
            for n in orig:
                setattr(mb, n, lambda *a, **k: True)
            try:
                self.app.load_config_file(path)
            finally:
                for n, f in orig.items():
                    setattr(mb, n, f)
        o = self.app.current_options()
        self.assertEqual(o["customer_pairs"], CUST)
        self.assertFalse(o["customer_equiv"])


class QAGuiAnalyzeTest(QAGuiBase):
    def test_checkbox_on_no_change(self):
        self.set_text("96054409\t96054673")
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT, self.app.current_options())
        self.assertEqual(changes_of(res), [])

    def test_checkbox_off_reports_change(self):
        self.set_text("96054409\t96054673")
        self.app.custeq_var.set(False)
        o = self.app.current_options()
        self.assertFalse(o["customer_equiv"])
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT, o)
        ch = changes_of(res)
        self.assertEqual([c["column"] for c in ch], ["V_CONTRACT_CODE"])
        self.assertEqual(res["customer_pairs"], [])
        self.assertEqual(res["customer_pair_warnings"], [])

    def test_empty_box_reports_change(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT, self.app.current_options())
        self.assertEqual(len(changes_of(res)), 1)


class QAGuiConfirmPairsTest(QAGuiBase):
    def run_confirm(self, opts_in, sheets=None):
        import tkinter as tk
        captured = {}
        orig_swap, orig_wait = X._make_value_swap, tk.Misc.wait_window

        def spy(pairs, opts):
            captured["args"] = (list(pairs), dict(opts))
            captured["swap"] = orig_swap(pairs, opts)
            return captured["swap"]

        X._make_value_swap = spy
        tk.Misc.wait_window = lambda self, window=None: None
        try:
            self.app.apply_options(opts_in)
            opts = self.app.current_options()
            out = self.app._confirm_pairs(sheets or [contract_sheet(OLD30, NEW30)], ACCT, opts)
        finally:
            X._make_value_swap = orig_swap
            tk.Misc.wait_window = orig_wait
        return captured, out

    def test_both_rules_chain(self):
        cap, (_ok, o) = self.run_confirm({"customer_pairs": CUST, "customer_equiv": True,
                                          "account_equiv": True})
        self.assertIsInstance(cap["swap"], X.ChainSwap)
        self.assertEqual(cap["args"][0], ACCT)
        self.assertEqual(cap["args"][1]["customer_pairs"], CUST)
        self.assertTrue(X.values_equal(OLD30, NEW30, account_swap=cap["swap"]))
        self.assertEqual(o["pinned_rows"], {})

    def test_customer_only(self):
        cap, _ = self.run_confirm({"customer_pairs": CUST, "customer_equiv": True,
                                   "account_equiv": False})
        self.assertIsInstance(cap["swap"], X.CustomerSwap)
        self.assertTrue(X.values_equal(OLD30, NEW30, account_swap=cap["swap"]))

    def test_customer_off(self):
        cap, _ = self.run_confirm({"customer_pairs": CUST, "customer_equiv": False,
                                   "account_equiv": True})
        self.assertIsInstance(cap["swap"], X.AccountSwap)
        self.assertFalse(X.values_equal(OLD30, NEW30, account_swap=cap["swap"]))

    def test_both_off(self):
        cap, _ = self.run_confirm({"customer_pairs": CUST, "customer_equiv": False,
                                   "account_equiv": False})
        self.assertIsNone(cap["swap"])

    def test_no_customer_pairs_plain_account_swap(self):
        cap, _ = self.run_confirm({"customer_pairs": [], "customer_equiv": True})
        self.assertIsInstance(cap["swap"], X.AccountSwap)


class QAManualStepsDocumentedTest(unittest.TestCase):
    def test_ac_1_16_manual_steps_in_tasks(self):
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "docs", "tasks.md")
        with open(path, encoding="utf-8") as fh:
            text = fh.read()
        self.assertIn("ขั้นตอนตรวจด้วยมือ (AC-1.16)", text)
        self.assertIn("ต่างกันแค่เลขลูกค้าตามคู่ที่กรอก = เหมือนกัน", text)


# ---------------------------------------------------------------------------
# T6 Summary "Field ที่ต่างกัน"
# ---------------------------------------------------------------------------
class QASummaryBase(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()

    def tearDown(self):
        self._tmp.cleanup()

    def write(self, res):
        out = os.path.join(self._tmp.name, "r.xlsx")
        X.ReportWriter.write(res, out)
        wb = openpyxl.load_workbook(out)
        sm = wb["Summary"]
        head = next(r for r in range(1, sm.max_row + 1)
                    if sm.cell(r, 1).value == "Field ที่ต่างกัน")
        return wb, sm, head

    @staticmethod
    def data_rows(sm, head):
        r, out = head + 1, []
        while sm.cell(r, 3).value:
            out.append(r)
            r += 1
        return out

    def check_rows(self, res, wb, sm, head, ncols):
        """ทุกแถว: เลขแถว int ตรง pair, Line ชี้ field ถูก, ไม่มีข้อมูลเกิน ncols"""
        report = wb.worksheets[0]
        fields = X.diff_field_details(res)
        rows = self.data_rows(sm, head)
        expected = [(fname, sheet, p) for fname, occ in fields for sheet, p in occ]
        self.assertEqual(len(rows), len(expected))
        for r, (fname, sheet, p) in zip(rows, expected):
            self.assertEqual(sm.cell(r, 3).value,
                             "{}  ->  {}".format(p["old_account"], p["new_account"]))
            self.assertEqual(sm.cell(r, 4).value, sheet)
            o, n = sm.cell(r, 8).value, sm.cell(r, 9).value
            self.assertIs(type(o), int)
            self.assertIs(type(n), int)
            self.assertEqual((o, n), (p["old_row"], p["new_row"]))
            line = sm.cell(r, 7).value
            self.assertIsInstance(line, int)
            self.assertEqual(report.cell(line, 1).value, fname)
            self.assertEqual(sm.cell(r, 7).hyperlink.location,
                             "'{}'!A{}".format(report.title, line))
            ch = next(c for c in p["changes"] if c["column"] == fname)
            self.assertEqual(sm.cell(r, 5).value, X.cell_display(ch["old"]))
            self.assertEqual(sm.cell(r, 6).value, X.cell_display(ch["new"]))
            for c in range(1, ncols + 1):
                self.assertEqual(sm.cell(r, c).border.right.style, "thin", (r, c))
            for c in range(ncols + 1, ncols + 4):
                self.assertIsNone(sm.cell(r, c).value, (r, c))
        return rows


class QASummarySingleFileTest(QASummaryBase):
    def test_exactly_9_columns(self):
        sd = make_sheet([
            ("63470056369", "a", "2026-10-05", "100", "A"),
            ("63470056356", "b", "2026-10-05", "101", "B"),
        ])
        res = X.analyze([sd], ACCT)
        wb, sm, head = self.write(res)
        self.assertEqual(sm.max_column, 9)   # ตรวจก่อน sm.cell() สร้างเซลล์ใหม่
        self.assertEqual([sm.cell(head, c).value for c in range(1, 10)], BASE_HEADS)
        for c in range(10, 14):
            self.assertIsNone(sm.cell(head, c).value)
        self.assertEqual(sm.cell(head, 9).border.right.style, "thin")
        self.assertIsNone(sm.cell(head, 10).border.left.style)
        rows = self.check_rows(res, wb, sm, head, 9)
        self.assertEqual(len(rows), 3)   # 3 field ต่างในคู่เดียว

    def test_rows_not_starting_at_2(self):
        """หัวที่แถว 5, ข้อมูลแถว 10, 13 -> OLD Row/NEW Row = 10/13 (เลขแถวจริงใน Excel)"""
        sd = make_sheet([
            ("63470056369", "a", "2026-10-05", "100", "A"),
            ("63470056356", "a", "2026-10-05", "101", "A"),
        ], header_at=5, start=10, step=3)
        res = X.analyze([sd], ACCT)
        wb, sm, head = self.write(res)
        rows = self.check_rows(res, wb, sm, head, 9)
        self.assertEqual((sm.cell(rows[0], 8).value, sm.cell(rows[0], 9).value), (10, 13))

    def test_new_before_old(self):
        sd = make_sheet([
            ("63470056356", "a", "2026-10-05", "101", "A"),   # NEW แถว 2
            ("63470056369", "a", "2026-10-05", "100", "A"),   # OLD แถว 3
        ])
        res = X.analyze([sd], ACCT)
        wb, sm, head = self.write(res)
        rows = self.check_rows(res, wb, sm, head, 9)
        self.assertEqual((sm.cell(rows[0], 8).value, sm.cell(rows[0], 9).value), (3, 2))

    def test_collapsed_children_many_pairs_many_fields(self):
        rows_in = []
        pairs = []
        for i in range(4):
            o, n = "6347005636{}".format(i), "4747005636{}".format(i)
            pairs.append((o, n))
            rows_in.append((o, "a", "2026-10-05", str(100 + i), "A"))
        for i in range(4):
            n = "4747005636{}".format(i)
            rows_in.append((n, "a" if i % 2 else "z", "2026-10-05", str(200 + i), "A"))
        res = X.analyze([make_sheet(rows_in)], pairs)
        wb, sm, head = self.write(res)
        rows = self.check_rows(res, wb, sm, head, 9)
        # N_EOP_BAL ต่าง 4 คู่ (1 แถวหลัก + 3 แถวย่อยพับ), V_CONTRACT_CODE 2 คู่
        self.assertEqual(len(rows), 6)
        self.assertEqual(sm.cell(rows[0], 1).value, "N_EOP_BAL")
        self.assertEqual(sm.cell(rows[0], 2).value, 4)
        for r in rows[1:4]:
            self.assertTrue(sm.row_dimensions[r].hidden)
            self.assertEqual(sm.row_dimensions[r].outlineLevel, 1)
        self.assertFalse(sm.row_dimensions[rows[0]].hidden)
        got = sorted((sm.cell(r, 8).value, sm.cell(r, 9).value) for r in rows[:4])
        self.assertEqual(got, [(2, 6), (3, 7), (4, 8), (5, 9)])

    def test_no_differences(self):
        sd = make_sheet([
            ("63470056369", "a", "2026-10-05", "100", "A"),
            ("63470056356", "a", "2026-10-05", "100", "A"),
        ])
        res = X.analyze([sd], ACCT)
        _wb, sm, head = self.write(res)
        self.assertEqual([sm.cell(head, c).value for c in range(1, 10)], BASE_HEADS)
        self.assertIsNone(sm.cell(head, 10).value)
        self.assertEqual(sm.cell(head + 1, 1).value, "ไม่มี field ที่ต่างกัน")
        self.assertIsNone(sm.cell(head + 1, 8).value)

    def test_two_sheets_one_file_no_file_columns(self):
        a = make_sheet([("63470056369", "a", "2026-10-05", "1", "A"),
                        ("63470056356", "a", "2026-10-05", "2", "A")], name="S1")
        b = make_sheet([("63470056369", "a", "2026-10-05", "1", "A"),
                        ("63470056356", "b", "2026-10-05", "1", "A")], name="S2")
        res = X.analyze([a, b], ACCT)
        self.assertEqual(len(res["files"]), 1)
        wb, sm, head = self.write(res)
        self.assertIsNone(sm.cell(head, 10).value)
        self.check_rows(res, wb, sm, head, 9)


class QASummaryMultiFileTest(QASummaryBase):
    def make(self, path, rows, **kw):
        return make_sheet(rows, path=path, **kw)

    def test_three_files_names_and_rows(self):
        base = os.path.join("some dir", "sub")
        a = self.make(os.path.join(base, "a.xlsx"), [
            ("63470056369", "a", "2026-10-05", "100", "A"),
            ("63470056356", "a", "2026-10-05", "101", "A")])
        b = self.make(os.path.join(base, "b เทส.xlsx"), [
            ("1", "x", "2026-10-05", "1", "A"),
            ("63470056369", "a", "2026-10-05", "300", "A"),
            ("63470056356", "q", "2026-10-05", "301", "A")])
        c = self.make(os.path.join(base, "c.xlsx"), [   # ไม่มีผลต่าง
            ("63470056369", "a", "2026-10-05", "1", "A"),
            ("63470056356", "a", "2026-10-05", "1", "A")])
        res = X.analyze([a, b, c], ACCT)
        wb, sm, head = self.write(res)
        self.assertEqual([sm.cell(head, i).value for i in range(1, 12)],
                         BASE_HEADS + ["OLD File", "NEW File"])
        self.assertIsNone(sm.cell(head, 12).value)
        self.assertEqual(sm.cell(head, 11).border.right.style, "thin")
        rows = self.check_rows(res, wb, sm, head, 11)
        fields = X.diff_field_details(res)
        expected = [p for _f, occ in fields for _s, p in occ]
        for r, p in zip(rows, expected):
            self.assertEqual(sm.cell(r, 10).value, p["old_file"])
            self.assertEqual(sm.cell(r, 11).value, p["new_file"])
            self.assertNotIn(os.sep, sm.cell(r, 10).value)
        names = sorted(set((sm.cell(r, 10).value, sm.cell(r, 11).value,
                            sm.cell(r, 8).value, sm.cell(r, 9).value) for r in rows))
        self.assertEqual(names, [("a.xlsx", "a.xlsx", 2, 3), ("b เทส.xlsx", "b เทส.xlsx", 3, 4)])
        # N_EOP_BAL ต่างใน 2 ไฟล์ -> แถวย่อยพับ มีชื่อไฟล์ของตัวเอง
        child = rows[1]
        self.assertTrue(sm.row_dimensions[child].hidden)
        self.assertIsNotNone(sm.cell(child, 10).value)

    def test_multi_file_only_one_has_diff(self):
        a = self.make("a.xlsx", [("63470056369", "a", "2026-10-05", "1", "A"),
                                 ("63470056356", "a", "2026-10-05", "2", "A")])
        b = self.make("b.xlsx", [("63470056369", "a", "2026-10-05", "1", "A"),
                                 ("63470056356", "a", "2026-10-05", "1", "A")])
        res = X.analyze([a, b], ACCT)
        wb, sm, head = self.write(res)
        self.assertEqual(sm.cell(head, 10).value, "OLD File")
        rows = self.check_rows(res, wb, sm, head, 11)
        self.assertEqual([(sm.cell(r, 10).value, sm.cell(r, 11).value) for r in rows],
                         [("a.xlsx", "a.xlsx")])

    def test_multi_file_no_diff_header_still_11(self):
        a = self.make("a.xlsx", [("63470056369", "a", "2026-10-05", "1", "A"),
                                 ("63470056356", "a", "2026-10-05", "1", "A")])
        b = self.make("b.xlsx", [("63470056369", "a", "2026-10-05", "1", "A"),
                                 ("63470056356", "a", "2026-10-05", "1", "A")])
        res = X.analyze([a, b], ACCT)
        _wb, sm, head = self.write(res)
        self.assertEqual([sm.cell(head, i).value for i in (10, 11)], ["OLD File", "NEW File"])
        self.assertEqual(sm.cell(head + 1, 1).value, "ไม่มี field ที่ต่างกัน")


if __name__ == "__main__":
    unittest.main()
