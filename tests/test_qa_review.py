"""QA: ตรวจรอบแก้ตาม review (R1-R5 ใน docs/tasks.md) แยกจาก test ของ developer

R1: กฎขอบซ้ายของเลขลูกค้า (MIN_LEAD_ZEROS = 2, AC-1.4b, AC-1.7)
R2: กลุ่มที่ไม่มีคอลัมน์ร่วมไม่นับคู่ว่าจับคู่แล้ว
R3: _poll ทำงานต่อแม้ callback โยน exception, ปุ่ม COMPARE / _busy กลับคืน
R4: preview_pairs รันนอก main thread, หน้าตรวจคู่เปิดบน main thread (ไม่ซ้อนใน _poll)
R5: .gitignore (ไฟล์ Excel / .venv / __pycache__ ไม่ขึ้นใน git status)

รัน:  python -m unittest discover -s tests -p "test_*.py"
"""
import inspect
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
sys.path.insert(0, ROOT)
import excel_compare_new as X  # noqa: E402

CUST = [("96054409", "96054673")]
OLD30 = "001600000000000000000096054409"
NEW30 = "001600000000000000000096054673"
ACC_OLD, ACC_NEW = "63470056369", "63470056356"
PAIRS = [(ACC_OLD, ACC_NEW)]
HDR = ("V_XX_BASE_ACCOUNT_NUMBER", "V_CUST_REF_CODE", "N_EOP_BAL")


def make_sd(name, hdr, rows, path="book.xlsx"):
    data = [(1, tuple(hdr))] + [(i, tuple(r)) for i, r in enumerate(rows, start=2)]
    return X.SheetData(path, name, data)


def cust_sheet(old_val, new_val, name="LOAN_D"):
    return make_sd(name, HDR, [(ACC_OLD, old_val, "100"), (ACC_NEW, new_val, "100")])


def diff_cols(res):
    return [c["column"] for s in res["sheets"] for p in s["pairs"] for c in p["changes"]]


# ====================================================================== R1
class QAR1CustomerBoundaryTest(unittest.TestCase):
    def setUp(self):
        self.sw = X.CustomerSwap(CUST)

    def eq(self, a, b, sw=None):
        return X.values_equal(a, b, account_swap=sw or self.sw)

    def test_min_lead_zeros_constant_is_two(self):
        self.assertEqual(X.CustomerSwap.MIN_LEAD_ZEROS, 2)

    def test_ac_1_4b_single_zero_after_nonzero_not_swapped(self):
        for prefix in ("2", "1", "9"):
            old = prefix + "0" + "96054409"
            new = prefix + "0" + "96054673"
            self.assertEqual(self.sw.apply(old), old, old)
            self.assertFalse(self.eq(old, new), old)

    def test_single_zero_inside_text_not_swapped(self):
        for old, new in (("REF 9096054409 X", "REF 9096054673 X"),
                         ("CIF-1096054409", "CIF-1096054673"),
                         ("AB7096054409", "AB7096054673"),
                         ("19564096054409", "19564096054673")):
            self.assertEqual(self.sw.apply(old), old, old)
            self.assertFalse(self.eq(old, new), old)

    def test_two_or_more_zeros_after_nonzero_swapped(self):
        cases = {
            "10096054409": "10096054673",
            "70096054409": "70096054673",
            "400096054409": "400096054673",
            "7000096054409": "7000096054673",
            "REF 1600096054409": "REF 1600096054673",
        }
        for old, exp in cases.items():
            self.assertEqual(self.sw.apply(old), exp, old)
            self.assertTrue(self.eq(old, exp), old)

    def test_start_of_digit_run_swapped(self):
        cases = {
            "96054409": "96054673",
            "CIF96054409": "CIF96054673",
            "X-96054409": "X-96054673",
            "96054409/ABC": "96054673/ABC",
            "096054409": "096054673",       # มีแต่ 0 ถึงต้นกลุ่ม
            "0096054409": "0096054673",
            "00096054409": "00096054673",
            "A-096054409": "A-096054673",
        }
        for old, exp in cases.items():
            self.assertEqual(self.sw.apply(old), exp, old)

    def test_mixed_occurrences_in_one_cell(self):
        self.assertEqual(self.sw.apply("9096054409|0096054409|96054409|1096054409"),
                         "9096054409|0096054673|96054673|1096054409")

    def test_ac_1_4_right_and_left_boundary_still_hold(self):
        for v in ("960544091", "196054409", "9605440900", "796054409"):
            self.assertEqual(self.sw.apply(v), v, v)

    def test_w3_30_digit_value_swapped_and_equal(self):
        self.assertEqual(self.sw.apply(OLD30), NEW30)
        self.assertEqual(len(self.sw.apply(OLD30)), 30)
        self.assertTrue(self.eq(OLD30, NEW30))
        # ร่วมกับ AccountSwap ใน ChainSwap (เส้นทางที่ analyze ใช้จริง)
        chain = X._make_value_swap(PAIRS, X.normalize_options({"customer_pairs": CUST}))
        self.assertTrue(X.values_equal(OLD30, NEW30, account_swap=chain))
        self.assertFalse(X.values_equal("1096054409", "1096054673", account_swap=chain))

    def test_ac_1_7_length_preserved_shorter_and_longer_new(self):
        shorter = X.CustomerSwap([("96054409", "7054673")])
        out = shorter.apply(OLD30)
        self.assertEqual(len(out), 30)
        self.assertEqual(out, "0016" + "0" * 19 + "7054673")
        self.assertEqual(shorter.apply("10096054409"), "10007054673")
        longer = X.CustomerSwap([("96054409", "196054673")])
        out = longer.apply(OLD30)
        self.assertEqual(len(out), 30)
        self.assertEqual(out, "0016" + "0" * 17 + "196054673")
        self.assertEqual(longer.apply("100096054409"), "100196054673")
        # single zero -> ไม่แทน แม้ NEW จะยาวกว่า
        self.assertEqual(longer.apply("1096054409"), "1096054409")

    def test_new_longer_than_room_grows_text(self):
        sw = X.CustomerSwap([("96054409", "77796054673")])
        self.assertEqual(sw.apply("0096054409"), "77796054673")
        self.assertEqual(sw.apply("96054409"), "77796054673")

    def test_empty_and_none_like_values(self):
        self.assertEqual(self.sw.apply(""), "")
        self.assertEqual(self.sw.apply("ABC"), "ABC")
        self.assertEqual(X.CustomerSwap([]).apply("9096054409"), "9096054409")

    def test_analyze_single_zero_reported_two_zeros_equal(self):
        res = X.analyze([cust_sheet("1096054409", "1096054673")], PAIRS,
                        {"customer_pairs": CUST})
        self.assertEqual(diff_cols(res), ["V_CUST_REF_CODE"])
        res = X.analyze([cust_sheet("70096054409", "70096054673")], PAIRS,
                        {"customer_pairs": CUST})
        self.assertEqual(diff_cols(res), [])
        res = X.analyze([cust_sheet(OLD30, NEW30)], PAIRS, {"customer_pairs": CUST})
        self.assertEqual(res["total_differences"], 0)
        self.assertEqual(res["total_pairs"], 1)


# ====================================================================== R2
NOCOMMON_A = ("V_ACCOUNT_NUMBER", "N_A")
NOCOMMON_B = ("ACCT_NO", "N_B")
PAIR2 = ("68070064226", "68070064250")


class QAR2NoCommonColumnsTest(unittest.TestCase):
    def skipped(self):
        a = make_sd("A", NOCOMMON_A, [(ACC_OLD, "1")])
        b = make_sd("B", NOCOMMON_B, [(ACC_NEW, "2")])
        return X.analyze([a, b], PAIRS, {"pool_all_sheets": True})

    def test_no_matched_pairs_and_totals_zero(self):
        res = self.skipped()
        self.assertEqual(len(res["sheets"]), 1)
        s = res["sheets"][0]
        self.assertTrue(s["skipped"])
        self.assertEqual(s["pairs"], [])
        self.assertEqual(s["difference_pairs"], 0)
        self.assertEqual(s["compared_columns"], [])
        self.assertEqual(res["total_pairs"], 0)
        self.assertEqual(res["total_differences"], 0)
        st = res["pair_stats"][0]
        self.assertEqual(st["matched"], 0)
        self.assertTrue(st["old_found"])
        self.assertTrue(st["new_found"])
        self.assertEqual((st["old_rows"], st["new_rows"]), (1, 1))

    def test_pair_stats_keys_unchanged_and_flag_removed(self):
        res = self.skipped()
        keys = set(res["pair_stats"][0])
        self.assertNotIn(X.NO_COMMON_FLAG, keys)
        self.assertEqual(keys - {"reason"}, {"old", "new", "old_found", "new_found",
                                             "old_rows", "new_rows", "matched"})

    def test_pairs_not_found_reason(self):
        res = self.skipped()
        self.assertEqual(len(res["pairs_not_found"]), 1)
        p = res["pairs_not_found"][0]
        self.assertEqual((p["old"], p["new"]), PAIRS[0])
        self.assertEqual(p["reason"], X.REASON_NO_COMMON)

    def test_format_summary_consistent(self):
        res = self.skipped()
        text = X.format_summary(res)
        lines = text.splitlines()
        total = [x for x in lines if x.startswith("รวม")]
        self.assertEqual(len(total), 1)
        self.assertEqual(total[0].split()[1:], ["0", "0", "0"])
        self.assertTrue(any("ข้าม -" in x for x in lines))
        self.assertIn("[!] คู่ที่ไม่ได้จับคู่เลย 1 คู่:", text)
        self.assertIn("{} -> {}   ({})".format(ACC_OLD, ACC_NEW, X.REASON_NO_COMMON), text)

    def test_report_footer_and_summary_sheet_consistent(self):
        import openpyxl
        res = self.skipped()
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "out.xlsx")
            X.ReportWriter.write(res, path)
            wb = openpyxl.load_workbook(path)
            col_a = [r[0] for r in wb["Account Comparison Report"].iter_rows(values_only=True)]
            sm = list(wb["Summary"].iter_rows(values_only=True))
            wb.close()
        self.assertIn("Total matched account pairs: 0", col_a)
        self.assertIn("Total pairs with differences: 0", col_a)
        never = [v for v in col_a if isinstance(v, str) and v.startswith("Pairs never matched")]
        self.assertEqual(len(never), 1)
        self.assertIn(ACC_OLD, never[0])
        self.assertIn(X.REASON_NO_COMMON, never[0])
        head = list(sm[0])
        row = sm[1]
        self.assertEqual(row[head.index("Matched pairs")], 0)
        self.assertTrue(str(row[head.index("Status")]).startswith("ข้าม"))

    def test_only_one_side_in_no_common_group_keeps_old_reason(self):
        a = make_sd("A", NOCOMMON_A, [(ACC_OLD, "1")])
        b = make_sd("B", NOCOMMON_B, [("77777777777", "2")])
        res = X.analyze([a, b], PAIRS, {"pool_all_sheets": True})
        self.assertEqual(res["pairs_not_found"][0]["reason"], "ไม่พบเลขบัญชีฝั่ง NEW")

    def test_mixed_pairs_only_unmatched_one_reported(self):
        # คู่ 1 อยู่ในกลุ่มไม่มีคอลัมน์ร่วม (f1) คู่ 2 อยู่ในกลุ่มปกติ (f2)
        a = make_sd("A", NOCOMMON_A, [(ACC_OLD, "1")], path="f1.xlsx")
        b = make_sd("B", NOCOMMON_B, [(ACC_NEW, "1")], path="f1.xlsx")
        c = make_sd("C", ("ACCOUNT_NO", "AMT"), [(PAIR2[0], "5"), (PAIR2[1], "6")],
                    path="f2.xlsx")
        res = X.analyze([a, b, c], PAIRS + [PAIR2], {"pool_all_sheets": True})
        self.assertEqual(res["total_pairs"], 1)
        self.assertEqual(res["total_differences"], 1)
        nf = res["pairs_not_found"]
        self.assertEqual([(p["old"], p["new"]) for p in nf], [PAIRS[0]])
        self.assertEqual(nf[0]["reason"], X.REASON_NO_COMMON)
        self.assertEqual(res["pair_stats"][1]["matched"], 1)
        self.assertNotIn("reason", res["pair_stats"][1])

    def test_pair_matched_in_other_file_not_reported_either_order(self):
        for order in ("first", "last"):
            a = make_sd("A", NOCOMMON_A, [(ACC_OLD, "1")], path="f_nc.xlsx")
            b = make_sd("B", NOCOMMON_B, [(ACC_NEW, "1")], path="f_nc.xlsx")
            c = make_sd("C", ("V_ACCOUNT_NUMBER", "N_A"), [(ACC_OLD, "1"), (ACC_NEW, "2")],
                        path="f_ok.xlsx")
            sheets = [a, b, c] if order == "first" else [c, a, b]
            res = X.analyze(sheets, PAIRS, {"pool_all_sheets": True})
            self.assertEqual(res["total_pairs"], 1, order)
            self.assertEqual(res["pair_stats"][0]["matched"], 1, order)
            self.assertEqual(res["pairs_not_found"], [], order)
            self.assertNotIn(X.NO_COMMON_FLAG, res["pair_stats"][0])
            self.assertIn("รวม", X.format_summary(res))

    def test_normal_groups_unchanged(self):
        sd1 = make_sd("S1", ("ACCOUNT_NO", "AMT", "TXT"),
                      [(ACC_OLD, "1", "a"), (ACC_NEW, "1", "b"),
                       (PAIR2[0], "3", "x"), (PAIR2[1], "3", "x")])
        res = X.analyze([sd1], PAIRS + [PAIR2])
        self.assertEqual(res["total_pairs"], 2)
        self.assertEqual(res["total_differences"], 1)
        self.assertEqual(res["pairs_not_found"], [])
        self.assertIsNone(res["sheets"][0]["skipped"])
        self.assertEqual(diff_cols(res), ["TXT"])
        # pool mode กับชีตที่มีคอลัมน์ร่วม
        sd2 = make_sd("S2", ("ACCOUNT_NO", "AMT", "TXT"), [(ACC_OLD, "1", "a")])
        sd3 = make_sd("S3", ("ACCOUNT_NO", "AMT", "TXT"), [(ACC_NEW, "2", "a")])
        res = X.analyze([sd2, sd3], PAIRS, {"pool_all_sheets": True})
        self.assertEqual(res["total_pairs"], 1)
        self.assertEqual(diff_cols(res), ["AMT"])


# ====================================================================== GUI base
class _Sink(object):
    def __init__(self):
        self.text = []

    def write(self, s):
        self.text.append(s)

    def flush(self):
        pass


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
        orig = messagebox.showerror
        messagebox.showerror = lambda *a, **k: self.errors.append(a)
        self.addCleanup(setattr, messagebox, "showerror", orig)
        orig_stderr = sys.stderr
        sys.stderr = _Sink()
        self.addCleanup(setattr, sys, "stderr", orig_stderr)

    def tearDown(self):
        try:
            for job in self.root.tk.splitlist(self.root.tk.call("after", "info")):
                self.root.after_cancel(job)
            self.root.destroy()
        except Exception:
            pass

    def after_jobs(self):
        return set(self.root.tk.splitlist(self.root.tk.call("after", "info")))

    def cancel_all_after(self):
        for job in self.after_jobs():
            self.root.after_cancel(job)

    def pump(self, cond, timeout=30.0):
        end = time.time() + timeout
        while time.time() < end:
            self.root.update()
            if cond():
                return True
            time.sleep(0.01)
        return cond()

    def btn_state(self):
        return str(self.app.compare_btn.cget("state"))


# ====================================================================== R3
class QAR3PollTest(_GuiBase):
    def test_poll_survives_done_and_error_callback_exceptions(self):
        calls = []

        def bad_done(_):
            raise RuntimeError("done boom")

        def bad_err(_):
            raise KeyError("err boom")

        self.cancel_all_after()
        q = self.app._queue
        q.put(("done", bad_done, 1))
        q.put(("progress", 0.5, "half"))
        q.put(("error", bad_err, Exception("x"), "fake traceback\n"))
        q.put(("done", calls.append, "after"))
        self.app._poll()
        self.assertEqual(calls, ["after"])
        self.assertEqual(self.app.progress_var.get(), 50)
        self.assertEqual(len(self.errors), 2)
        self.assertTrue(q.empty())
        self.assertIn(self.app._poll_job, self.after_jobs(), "_poll ต้องตั้งเวลารอบถัดไป")
        err = "".join(sys.stderr.text)
        self.assertIn("done boom", err)
        self.assertIn("err boom", err)

    def test_poll_keeps_rescheduling_over_several_rounds(self):
        calls = []

        def bad(_):
            raise RuntimeError("again")

        for n in range(3):
            self.app._queue.put(("done", bad, n))
            self.app._queue.put(("done", calls.append, n))
            self.assertTrue(self.pump(lambda: len(calls) == n + 1, timeout=10), n)
        self.assertEqual(calls, [0, 1, 2])
        self.assertEqual(len(self.errors), 3)

    def test_poll_reschedules_even_if_error_reporter_fails(self):
        from tkinter import messagebox

        def explode(*a, **k):
            raise RuntimeError("messagebox broken")
        messagebox.showerror = explode

        def bad(_):
            raise RuntimeError("cb")
        self.cancel_all_after()
        self.app._queue.put(("done", bad, 1))
        try:
            self.app._poll()
        except RuntimeError:
            pass   # Tk จะรายงานเองผ่าน report_callback_exception
        self.assertIn(self.app._poll_job, self.after_jobs())

    def test_compare_done_failure_resets_busy_and_button(self):
        orig = X.format_summary

        def boom(*a, **k):
            raise RuntimeError("summary broke")
        X.format_summary = boom
        self.addCleanup(setattr, X, "format_summary", orig)
        self.app._busy = True
        self.app.compare_btn.configure(state=self.tk.DISABLED)
        res = {"report_path": os.path.join(tempfile.gettempdir(), "x.xlsx"),
               "total_pairs": 0, "total_differences": 0}
        self.app.autoopen_var.set(False)
        self.app._run_bg(lambda report: res, self.app._compare_done, self.app._compare_failed,
                         owns_busy=True)
        self.assertTrue(self.pump(lambda: not self.app._busy and self.errors, timeout=10))
        self.assertEqual(self.btn_state(), "normal")
        self.assertEqual(self.app.progress_var.get(), 0)
        self.assertIn("summary broke", self.app.status_var.get())

    def test_compare_failed_handler_failure_resets_busy(self):
        self.app._busy = True
        self.app.compare_btn.configure(state=self.tk.DISABLED)
        done = []

        def failing_failed(exc):
            done.append(exc)
            raise RuntimeError("handler broke")

        def work(report):
            raise ValueError("analyze broke")
        self.app._run_bg(work, self.app._compare_done, failing_failed, owns_busy=True)
        self.assertTrue(self.pump(lambda: done and not self.app._busy, timeout=10))
        self.assertEqual(self.btn_state(), "normal")
        self.assertIsInstance(done[0], ValueError)
        self.assertIn("handler broke", self.app.status_var.get())

    def test_analyze_failure_via_start_analyze_reenables(self):
        orig = X.analyze

        def boom(*a, **k):
            raise ValueError("analyze exploded")
        X.analyze = boom
        self.addCleanup(setattr, X, "analyze", orig)
        self.app._busy = True
        self.app.compare_btn.configure(state=self.tk.DISABLED)
        job = {"selected": [], "pairs": PAIRS, "opts": {}, "out_dir": None, "paths": []}
        self.app._start_analyze(job, {})
        self.assertTrue(self.pump(lambda: not self.app._busy, timeout=10))
        self.assertEqual(self.btn_state(), "normal")
        self.assertIn("analyze exploded", self.errors[0][1])


# ====================================================================== R4
class QAR4PreviewTest(_GuiBase):
    def setUp(self):
        super(QAR4PreviewTest, self).setUp()
        self.sheet = cust_sheet(OLD30, NEW30)
        self.app._selected_sheets = lambda: [self.sheet]
        self.app.pairs = list(PAIRS)
        self.app.autoopen_var.set(False)
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.app.outdir_var.set(self.tmp.name)
        self.preview_calls = []
        self.gate = None
        orig = X.preview_pairs

        def spy(*a, **k):
            self.preview_calls.append(threading.current_thread() is threading.main_thread())
            if self.gate is not None:
                self.gate.wait(30)
            return orig(*a, **k)
        X.preview_pairs = spy
        self.addCleanup(setattr, X, "preview_pairs", orig)

    def stub_confirm(self, ok=True, exc=None, during=None):
        seen = {}

        def fake(selected, pairs, opts, preview=None):
            seen["main"] = threading.current_thread() is threading.main_thread()
            seen["in_poll"] = any(f.function == "_poll" for f in inspect.stack())
            seen["preview"] = preview
            seen["busy"] = self.app._busy
            seen["btn"] = self.btn_state()
            if during:
                during()
            if exc is not None:
                raise exc
            return ok, dict(opts, pinned_rows={})
        self.app._confirm_pairs = fake
        return seen

    def test_preview_off_main_thread_and_dialog_on_main_thread(self):
        seen = self.stub_confirm(True)
        self.app._compare()
        self.assertTrue(self.pump(lambda: self.app.last_report and not self.app._busy))
        self.assertEqual(self.preview_calls, [False])
        self.assertTrue(seen["main"])
        self.assertFalse(seen["in_poll"], "หน้าตรวจคู่ต้องเปิดผ่าน root.after ไม่ใช่ภายใน _poll")
        self.assertTrue(seen["busy"])
        self.assertEqual(seen["btn"], "disabled")
        self.assertEqual(len(seen["preview"]), 1)
        self.assertTrue(seen["preview"][0]["old_hits"])
        self.assertTrue(os.path.exists(self.app.last_report))
        self.assertEqual(self.btn_state(), "normal")
        self.assertEqual(self.errors, [])

    def test_ui_responsive_status_shown_and_no_double_start_while_preparing(self):
        self.gate = threading.Event()
        self.stub_confirm(False)
        self.app._compare()
        self.assertEqual(self.app.status_var.get(), X.MSG_PREPARING_PREVIEW)
        self.assertTrue(self.app._busy)
        self.assertEqual(self.btn_state(), "disabled")
        # main loop หมุนได้ระหว่าง preview ค้างอยู่ในเธรดอื่น
        t0 = time.time()
        ticks = []
        self.root.after(10, lambda: ticks.append(1))
        self.assertTrue(self.pump(lambda: ticks and self.preview_calls, timeout=10))
        self.assertLess(time.time() - t0, 10)
        self.assertEqual(self.app.status_var.get(), X.MSG_PREPARING_PREVIEW)
        for _ in range(3):
            self.app._compare()
        self.assertEqual(self.btn_state(), "disabled")
        self.gate.set()
        self.assertTrue(self.pump(lambda: not self.app._busy))
        self.assertEqual(len(self.preview_calls), 1)
        self.assertEqual(self.btn_state(), "normal")

    def test_no_double_start_while_dialog_open(self):
        seen = self.stub_confirm(False, during=self.app._compare)
        self.app._compare()
        self.assertTrue(self.pump(lambda: "preview" in seen and not self.app._busy))
        self.assertEqual(len(self.preview_calls), 1)

    def test_no_reenables(self):
        self.stub_confirm(False)
        self.app._compare()
        self.assertTrue(self.pump(lambda: not self.app._busy))
        self.assertEqual(self.btn_state(), "normal")
        self.assertEqual(self.app.status_var.get(), "ยกเลิกการเทียบ")
        self.assertIsNone(self.app.last_report)
        # เริ่มใหม่ได้
        self.app._compare()
        self.assertTrue(self.app._busy)
        self.assertTrue(self.pump(lambda: not self.app._busy))
        self.assertEqual(len(self.preview_calls), 2)

    def test_dialog_error_reenables(self):
        self.stub_confirm(exc=RuntimeError("dialog failed"))
        self.app._compare()
        self.assertTrue(self.pump(lambda: self.errors and not self.app._busy))
        self.assertEqual(self.btn_state(), "normal")
        self.assertIn("dialog failed", self.errors[0][1])

    def test_preview_error_reenables(self):
        def boom(*a, **k):
            raise RuntimeError("preview failed")
        X.preview_pairs = boom
        self.stub_confirm(True)
        self.app._compare()
        self.assertTrue(self.pump(lambda: self.errors and not self.app._busy))
        self.assertEqual(self.btn_state(), "normal")
        self.assertIn("preview failed", self.errors[0][1])
        self.assertIsNone(self.app.last_report)

    def test_validation_errors_do_not_lock(self):
        self.app._selected_sheets = lambda: []
        self.app._compare()
        self.assertFalse(self.app._busy)
        self.assertEqual(self.btn_state(), "normal")
        self.app._selected_sheets = lambda: [self.sheet]
        self.app.pairs = []
        self.app._compare()
        self.assertFalse(self.app._busy)
        self.assertEqual(self.preview_calls, [])
        self.assertEqual(len(self.errors), 2)

    # ---- หน้าตรวจคู่ตัวจริง: กด No / ปิดหน้าต่าง / Yes
    def _real_dialog(self, action):
        tk = self.tk
        info = {}

        def fake_wait(win, window=None):
            info["main"] = threading.current_thread() is threading.main_thread()
            info["in_poll"] = any(f.function == "_poll" for f in inspect.stack())
            win.update_idletasks()
            if action == "close":
                win.tk.call(win.protocol("WM_DELETE_WINDOW"))
                return
            want = "No" if action == "no" else "Yes - เริ่มเทียบ"
            stack = [win]
            while stack:
                w = stack.pop()
                try:
                    if w.winfo_class() in ("TButton", "Button") and w.cget("text") == want:
                        w.invoke()
                        return
                except tk.TclError:
                    pass
                stack.extend(w.winfo_children())
            raise AssertionError("button not found: " + want)
        orig = tk.Misc.wait_window
        tk.Misc.wait_window = fake_wait
        self.addCleanup(setattr, tk.Misc, "wait_window", orig)
        return info

    def test_real_dialog_no_button(self):
        info = self._real_dialog("no")
        self.app._compare()
        self.assertTrue(self.pump(lambda: info and not self.app._busy))
        self.assertTrue(info["main"])
        self.assertFalse(info["in_poll"])
        self.assertEqual(self.btn_state(), "normal")
        self.assertIsNone(self.app.last_report)
        self.assertEqual(self.preview_calls, [False], "ใช้ preview จากเธรดเบื้องหลัง ไม่คิดซ้ำ")

    def test_real_dialog_close_window(self):
        info = self._real_dialog("close")
        self.app._compare()
        self.assertTrue(self.pump(lambda: info and not self.app._busy))
        self.assertEqual(self.btn_state(), "normal")
        self.assertIsNone(self.app.last_report)

    def test_real_dialog_yes_runs_compare(self):
        info = self._real_dialog("yes")
        self.app._compare()
        self.assertTrue(self.pump(lambda: self.app.last_report and not self.app._busy))
        self.assertTrue(info["main"])
        self.assertEqual(self.btn_state(), "normal")
        self.assertTrue(os.path.exists(self.app.last_report))
        self.assertEqual(self.preview_calls, [False])
        self.assertEqual(self.errors, [])

    def test_confirm_pairs_without_preview_still_computes(self):
        info = self._real_dialog("no")
        opts = self.app.current_options()
        ok, o = self.app._confirm_pairs([self.sheet], PAIRS, opts)
        self.assertFalse(ok)
        self.assertEqual(len(self.preview_calls), 1)
        self.assertTrue(info)


# ====================================================================== R5
def _git():
    return shutil.which("git")


@unittest.skipUnless(_git(), "git not installed")
class QAR5GitignoreTest(unittest.TestCase):
    def git(self, *args):
        return subprocess.run(["git", "-C", ROOT] + list(args), capture_output=True,
                              text=True, encoding="utf-8")

    def setUp(self):
        if self.git("rev-parse", "--is-inside-work-tree").returncode != 0:
            self.skipTest("not a git work tree")

    def test_gitignore_rules_present(self):
        with open(os.path.join(ROOT, ".gitignore"), encoding="utf-8") as f:
            lines = {x.strip() for x in f}
        for rule in ("*.xlsx", "*.xlsm", "*.xls", ".venv/", "__pycache__/"):
            self.assertIn(rule, lines)

    def test_patterns_ignored_ico_and_source_not(self):
        for p in ("W3_sample.xlsx", "x.xlsm", "y.xls", ".venv/lib/a.py",
                  "__pycache__/a.pyc", "tests/__pycache__/b.pyc", "sub/report.xlsx"):
            self.assertEqual(self.git("check-ignore", "-q", p).returncode, 0, p)
        for p in ("cbs_comparator.ico", "excel_compare_new.py", "tests/test_qa_review.py",
                  "docs/spec.md", ".gitignore"):
            self.assertEqual(self.git("check-ignore", "-q", p).returncode, 1, p)

    def test_status_has_no_data_files(self):
        r = self.git("-c", "core.quotepath=off", "status", "--porcelain",
                     "--untracked-files=all", "--", ".")
        self.assertEqual(r.returncode, 0, r.stderr)
        paths = [ln[3:].strip().strip('"') for ln in r.stdout.splitlines()]
        bad = [p for p in paths if p.lower().endswith((".xlsx", ".xlsm", ".xls"))
               or "/.venv/" in "/" + p or "__pycache__" in p]
        self.assertEqual(bad, [])


if __name__ == "__main__":
    unittest.main()
