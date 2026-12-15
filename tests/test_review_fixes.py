"""เทสต์รอบแก้ตาม review (R1-R4 ใน docs/tasks.md)

R1: กฎขอบซ้ายของเลขลูกค้า (0 >= 2 ตัว หรือเลขลูกค้า/0 นำหน้าอยู่ต้นกลุ่มตัวเลข)
R2: กลุ่มที่ไม่มีคอลัมน์ร่วมไม่นับคู่ว่าจับคู่แล้ว
R3: _poll ทำงานต่อแม้ callback โยน exception และคืนสถานะปุ่ม COMPARE
R4: preview_pairs รันในเธรดเบื้องหลังก่อนเปิดหน้าตรวจคู่

รัน:  python -m unittest discover -s tests -p "test_*.py"
"""
import os
import sys
import tempfile
import threading
import time
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import excel_compare_new as X  # noqa: E402

CUST = [("96054409", "96054673")]
OLD30 = "001600000000000000000096054409"
NEW30 = "001600000000000000000096054673"
OLD, NEW = "63470056369", "63470056356"
PAIRS = [(OLD, NEW)]
HDR = ("V_XX_BASE_ACCOUNT_NUMBER", "V_CONTRACT_CODE", "N_EOP_BAL")


def sd(name, hdr, rows, path="book.xlsx"):
    data = [(1, tuple(hdr))] + [(i, tuple(r)) for i, r in enumerate(rows, start=2)]
    return X.SheetData(path, name, data)


def contract_sheet(old_code, new_code, name="BILLS"):
    return sd(name, HDR, [(OLD, old_code, "1"), (NEW, new_code, "1")])


# ---------------------------------------------------------------- R1
class R1CustomerLeftBoundaryTest(unittest.TestCase):
    def setUp(self):
        self.sw = X.CustomerSwap(CUST)

    def eq(self, a, b):
        return X.values_equal(a, b, account_swap=self.sw)

    def test_single_zero_after_nonzero_digit_not_swapped(self):
        for old, new in (("9096054409", "9096054673"), ("1096054409", "1096054673"),
                         ("7096054409", "7096054673"), ("A-4096054409", "A-4096054673")):
            self.assertEqual(self.sw.apply(old), old, old)
            self.assertFalse(self.eq(old, new), old)

    def test_three_zeros_after_nonzero_is_swapped(self):
        # '400096054409' = '5' + '000' + '96054409': มี 0 ติดกัน 3 ตัว -> ผ่านกฎ >= 2 ตัว
        # (ดูคำถามเปิดในรายงาน: review ยกตัวอย่างนี้เป็นกรณีที่ไม่ควรแทน)
        self.assertEqual(self.sw.apply("400096054409"), "400096054673")

    def test_min_lead_zeros_is_configurable(self):
        class Strict(X.CustomerSwap):
            MIN_LEAD_ZEROS = 4
        sw = Strict(CUST)
        self.assertEqual(sw.apply("400096054409"), "400096054409")
        self.assertEqual(sw.apply("4000096054409"), "4000096054673")
        self.assertEqual(sw.apply(OLD30), NEW30)
        self.assertEqual(sw.apply("00096054409"), "00096054673")

    def test_many_zeros_before_still_swapped(self):
        self.assertEqual(self.sw.apply(OLD30), NEW30)
        self.assertTrue(self.eq(OLD30, NEW30))

    def test_two_zeros_after_nonzero_swapped(self):
        self.assertEqual(self.sw.apply("70096054409"), "70096054673")
        self.assertEqual(self.sw.apply("1600096054409"), "1600096054673")

    def test_start_of_run(self):
        self.assertEqual(self.sw.apply("96054409"), "96054673")
        self.assertEqual(self.sw.apply("X-96054409"), "X-96054673")
        self.assertEqual(self.sw.apply("0096054409"), "0096054673")

    def test_only_zeros_to_start_of_run(self):
        # มีแต่ 0 ถึงต้นกลุ่ม (ไม่มีเลขอื่นนำหน้า) = เลขลูกค้าเติม 0 -> แทน
        self.assertEqual(self.sw.apply("096054409"), "096054673")
        self.assertEqual(self.sw.apply("A-096054409"), "A-096054673")

    def test_length_preserved_with_longer_new(self):
        sw = X.CustomerSwap([("96054409", "196054673")])
        self.assertEqual(sw.apply(OLD30), "001600000000000000000196054673")
        self.assertEqual(sw.apply("70096054409"), "70196054673")

    def test_single_zero_longest_match_falls_through_to_shorter(self):
        # คู่ที่ยาวกว่า (เริ่มหลัง 0 ตัวเดียว) ใช้ไม่ได้ แต่คู่สั้นที่อยู่หลัง 0 สองตัวยังใช้ได้
        sw = X.CustomerSwap([("6100960544", "1111111111"), ("960544", "960577")])
        self.assertEqual(sw.apply("706100960544"), "706100960577")

    def test_analyze_end_to_end(self):
        res = X.analyze([contract_sheet("9096054409", "9096054673")], PAIRS,
                        {"customer_pairs": CUST})
        cols = [c["column"] for p in res["sheets"][0]["pairs"] for c in p["changes"]]
        self.assertEqual(cols, ["V_CONTRACT_CODE"])
        res = X.analyze([contract_sheet(OLD30, NEW30)], PAIRS, {"customer_pairs": CUST})
        self.assertEqual(res["total_differences"], 0)


# ---------------------------------------------------------------- R2
class R2NoCommonColumnsTest(unittest.TestCase):
    def skipped_case(self):
        a = sd("A", ("V_ACCOUNT_NUMBER", "N_A"), [(OLD, "1")])
        b = sd("B", ("ACCT_NO", "N_B"), [(NEW, "1")])
        return X.analyze([a, b], PAIRS, {"pool_all_sheets": True})

    def test_pairs_not_counted_as_matched(self):
        res = self.skipped_case()
        s = res["sheets"][0]
        self.assertTrue(s["skipped"])
        self.assertEqual(s["pairs"], [])
        self.assertEqual(s["difference_pairs"], 0)
        self.assertEqual(res["total_pairs"], 0)
        st = res["pair_stats"][0]
        self.assertEqual(st["matched"], 0)
        self.assertTrue(st["old_found"] and st["new_found"])
        self.assertNotIn(X.NO_COMMON_FLAG, st)

    def test_pair_listed_in_not_found_with_reason(self):
        res = self.skipped_case()
        self.assertEqual(len(res["pairs_not_found"]), 1)
        p = res["pairs_not_found"][0]
        self.assertEqual((p["old"], p["new"]), (OLD, NEW))
        self.assertIn("ไม่มีคอลัมน์ร่วมที่เทียบได้", p["reason"])

    def test_format_summary_and_report_footer_consistent(self):
        res = self.skipped_case()
        text = X.format_summary(res)
        total_line = [x for x in text.splitlines() if x.startswith("รวม")][0]
        self.assertEqual(total_line.split()[-2:], ["0", "0"])
        self.assertIn("[!] คู่ที่ไม่ได้จับคู่เลย 1 คู่:", text)
        self.assertIn(X.REASON_NO_COMMON, text)
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "out.xlsx")
            X.ReportWriter.write(res, path)
            wb = openpyxl.load_workbook(path)
            col_a = [r[0] for r in wb["Account Comparison Report"].iter_rows(values_only=True)]
            wb.close()
        self.assertIn("Total matched account pairs: 0", col_a)
        never = [v for v in col_a if isinstance(v, str) and v.startswith("Pairs never matched")]
        self.assertEqual(len(never), 1)
        self.assertIn(X.REASON_NO_COMMON, never[0])

    def test_pair_matched_in_other_group_is_not_reported(self):
        # คู่เดียวกันจับได้ในอีกไฟล์ที่มีคอลัมน์ร่วม -> นับ matched จากกลุ่มนั้นเท่านั้น
        a = sd("A", ("V_ACCOUNT_NUMBER", "N_A"), [(OLD, "1")], path="f1.xlsx")
        b = sd("B", ("ACCT_NO", "N_B"), [(NEW, "1")], path="f1.xlsx")
        c = sd("C", ("V_ACCOUNT_NUMBER", "N_A"), [(OLD, "1"), (NEW, "2")], path="f2.xlsx")
        res = X.analyze([a, b, c], PAIRS, {"pool_all_sheets": True})
        self.assertEqual(res["total_pairs"], 1)
        self.assertEqual(res["pair_stats"][0]["matched"], 1)
        self.assertEqual(res["pairs_not_found"], [])

    def test_normal_group_unchanged(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], PAIRS)
        self.assertEqual(res["total_pairs"], 1)
        self.assertEqual(res["pair_stats"][0]["matched"], 1)
        self.assertEqual(set(res["pair_stats"][0]),
                         {"old", "new", "old_found", "new_found", "old_rows", "new_rows",
                          "matched"})


# ---------------------------------------------------------------- GUI (R3/R4)
class _GuiBase(unittest.TestCase):
    def setUp(self):
        import tkinter as tk
        from tkinter import messagebox
        self.tk = tk
        try:
            self.root = tk.Tk()
        except tk.TclError:
            self.skipTest("no display")
        self.root.withdraw()
        self.app = X.CBSAccountCompareApp(self.root)
        self.errors = []
        self._orig_showerror = messagebox.showerror
        messagebox.showerror = lambda *a, **k: self.errors.append(a)
        self.addCleanup(setattr, messagebox, "showerror", self._orig_showerror)
        self._orig_stderr = sys.stderr
        sys.stderr = _Sink()
        self.addCleanup(setattr, sys, "stderr", self._orig_stderr)

    def tearDown(self):
        try:
            for job in self.root.tk.splitlist(self.root.tk.call("after", "info")):
                self.root.after_cancel(job)
            self.root.destroy()
        except Exception:
            pass

    def pump(self, cond, timeout=20.0):
        end = time.time() + timeout
        while time.time() < end:
            self.root.update()
            if cond():
                return True
            time.sleep(0.02)
        return cond()


class _Sink(object):
    def __init__(self):
        self.text = []

    def write(self, s):
        self.text.append(s)

    def flush(self):
        pass


class R3PollTest(_GuiBase):
    def test_poll_survives_callback_exception(self):
        calls = []

        def bad(_):
            raise RuntimeError("boom")

        self.app._queue.put(("done", bad, 1))
        self.app._queue.put(("done", calls.append, 2))
        self.app._poll()
        self.assertEqual(calls, [2], "callback หลังตัวที่พังต้องยังถูกเรียก")
        self.assertEqual(len(self.errors), 1)
        self.assertIn("boom", self.app.status_var.get())
        self.assertIn("RuntimeError", "".join(sys.stderr.text))
        # poll ยังถูกตั้งเวลาไว้ -> งานที่เข้าคิวทีหลังยังถูกเรียก
        self.app._queue.put(("done", calls.append, 3))
        self.assertTrue(self.pump(lambda: calls == [2, 3], timeout=3))

    def test_error_callback_exception_also_caught(self):
        def bad(_):
            raise ValueError("bad error handler")
        self.app._queue.put(("error", bad, Exception("x"), "tb\n"))
        self.app._poll()
        self.assertEqual(len(self.errors), 1)

    def test_compare_done_failure_releases_busy(self):
        self.app._busy = True
        self.app.compare_btn.configure(state=self.tk.DISABLED)
        self.app._run_bg(lambda report: {"bad": "result"}, self.app._compare_done,
                         self.app._compare_failed, owns_busy=True)
        self.assertTrue(self.pump(lambda: not self.app._busy, timeout=5))
        self.assertEqual(str(self.app.compare_btn.cget("state")), "normal")
        self.assertEqual(len(self.errors), 1)

    def test_without_owns_busy_state_untouched(self):
        self.app._busy = True
        done = []

        def bad(_):
            done.append(1)
            raise RuntimeError("x")
        self.app._run_bg(lambda report: 1, bad, bad)
        self.assertTrue(self.pump(lambda: done, timeout=5))
        self.assertTrue(self.app._busy)


class R4PreviewInBackgroundTest(_GuiBase):
    def setUp(self):
        super(R4PreviewInBackgroundTest, self).setUp()
        self.sheet = contract_sheet(OLD30, NEW30)
        self.app._selected_sheets = lambda: [self.sheet]
        self.app.pairs = list(PAIRS)
        self.app.autoopen_var.set(False)
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.app.outdir_var.set(self.tmp.name)
        self.preview_threads = []
        orig_preview = X.preview_pairs

        def spy(*a, **k):
            self.preview_threads.append(threading.current_thread() is threading.main_thread())
            return orig_preview(*a, **k)
        X.preview_pairs = spy
        self.addCleanup(setattr, X, "preview_pairs", orig_preview)

    def stub_confirm(self, result=None, exc=None):
        seen = {}

        def fake(selected, pairs, opts, preview=None):
            seen["preview"] = preview
            seen["busy"] = self.app._busy
            seen["btn"] = str(self.app.compare_btn.cget("state"))
            if exc is not None:
                raise exc
            return (result, dict(opts, pinned_rows={}))
        self.app._confirm_pairs = fake
        return seen

    def test_preview_runs_in_background_then_compare(self):
        seen = self.stub_confirm(True)
        self.app._compare()
        self.assertTrue(self.app._busy)
        self.assertEqual(str(self.app.compare_btn.cget("state")), "disabled")
        self.assertEqual(self.app.status_var.get(), X.MSG_PREPARING_PREVIEW)
        self.assertTrue(self.pump(lambda: self.app.last_report and not self.app._busy))
        self.assertEqual(self.preview_threads, [False], "preview_pairs ต้องไม่รันบน main thread")
        self.assertIsInstance(seen["preview"], list)
        self.assertEqual(len(seen["preview"]), 1)
        self.assertTrue(seen["busy"])
        self.assertEqual(seen["btn"], "disabled")
        self.assertTrue(os.path.exists(self.app.last_report))
        self.assertEqual(str(self.app.compare_btn.cget("state")), "normal")
        self.assertEqual(self.errors, [])

    def test_cancel_reenables(self):
        seen = self.stub_confirm(False)
        self.app._compare()
        self.assertTrue(self.pump(lambda: "preview" in seen and not self.app._busy))
        self.assertEqual(self.app.status_var.get(), "ยกเลิกการเทียบ")
        self.assertEqual(str(self.app.compare_btn.cget("state")), "normal")
        self.assertIsNone(self.app.last_report)

    def test_confirm_dialog_error_reenables(self):
        self.stub_confirm(exc=RuntimeError("dialog broke"))
        self.app._compare()
        self.assertTrue(self.pump(lambda: self.errors and not self.app._busy))
        self.assertEqual(str(self.app.compare_btn.cget("state")), "normal")
        self.assertIn("dialog broke", self.errors[0][1])

    def test_preview_failure_reenables(self):
        def boom(*a, **k):
            raise RuntimeError("preview broke")
        X.preview_pairs = boom
        self.stub_confirm(True)
        self.app._compare()
        self.assertTrue(self.pump(lambda: self.errors and not self.app._busy))
        self.assertEqual(str(self.app.compare_btn.cget("state")), "normal")
        self.assertIn("preview broke", self.errors[0][1])

    def test_double_click_ignored_while_preparing(self):
        self.stub_confirm(False)
        self.app._compare()
        self.app._compare()
        self.assertTrue(self.pump(lambda: not self.app._busy))
        self.assertEqual(len(self.preview_threads), 1)

    def test_real_confirm_dialog_uses_given_preview(self):
        # _confirm_pairs ตัวจริง + preview ที่ส่งมา -> ไม่เรียก preview_pairs ซ้ำ
        orig_wait = self.tk.Misc.wait_window
        self.tk.Misc.wait_window = lambda self_, window=None: None
        self.addCleanup(setattr, self.tk.Misc, "wait_window", orig_wait)
        opts = self.app.current_options()
        preview = X.preview_pairs([self.sheet], PAIRS, opts)
        n = len(self.preview_threads)
        ok, o = self.app._confirm_pairs([self.sheet], PAIRS, opts, preview)
        self.assertFalse(ok)
        self.assertEqual(len(self.preview_threads), n)
        self.assertEqual(o["pinned_rows"], {})


if __name__ == "__main__":
    unittest.main()
