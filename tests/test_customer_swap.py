"""เทสต์กฎเลขลูกค้า OLD -> NEW (F1: T1-T4)

รัน:  python -m unittest discover -s tests -v
"""
import json
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import excel_compare_new as X  # noqa: E402

HDR = ("V_XX_BASE_ACCOUNT_NUMBER", "V_CONTRACT_CODE", "D_START_DATE", "N_EOP_BAL", "V_PROD_CODE")
CUST = [("96054409", "96054673")]
ACCT = [("63470056369", "63470056356")]
OLD30 = "001600000000000000000096054409"
NEW30 = "001600000000000000000096054673"


def make_sheet(rows, name="BILLS", path="book.xlsx"):
    data = [(1, HDR)] + [(i, tuple(r)) for i, r in enumerate(rows, start=2)]
    return X.SheetData(path, name, data)


def matched_rows(result):
    sheet = result["sheets"][0]
    return sorted((p["old_row"], p["new_row"]) for p in sheet["pairs"]), sheet


def contract_sheet(old_code, new_code):
    return make_sheet([
        ("63470056369", old_code, "2026-01-01", "1", "A"),
        ("63470056356", new_code, "2026-01-01", "1", "A"),
    ])


def changes_of(res):
    return [c for p in res["sheets"][0]["pairs"] for c in p["changes"]]


# ---------------------------------------------------------------- T1
class CustomerSwapValuesTest(unittest.TestCase):
    def setUp(self):
        self.swap = X.CustomerSwap(CUST)

    def eq(self, a, b, swap=None):
        return X.values_equal(a, b, account_swap=swap or self.swap)

    def test_ac_1_1_embedded_customer_number(self):
        self.assertTrue(self.eq(OLD30, NEW30))

    def test_ac_1_2_standalone_text_and_int(self):
        self.assertTrue(self.eq("96054409", "96054673"))
        self.assertTrue(self.eq(96054409, 96054673))
        self.assertTrue(self.eq(96054409, "96054673"))

    def test_ac_1_3_other_number_differs(self):
        self.assertFalse(self.eq(OLD30, "001600000000000000000077777777"))

    def test_ac_1_4_boundaries(self):
        self.assertFalse(self.eq("960544091", "960546731"))
        self.assertFalse(self.eq("196054409", "196054673"))
        self.assertEqual(self.swap.apply("960544091"), "960544091")
        self.assertEqual(self.swap.apply("196054409"), "196054409")

    def test_boundary_non_digit_neighbours(self):
        self.assertEqual(self.swap.apply("C96054409-X"), "C96054673-X")
        self.assertEqual(self.swap.apply("a|0096054409|b"), "a|0096054673|b")

    def test_leading_zeros_in_input_pair_are_ignored(self):
        s = X.CustomerSwap([("0096054409", "0096054673")])
        self.assertEqual(s.mapping, {"96054409": "96054673"})
        self.assertTrue(X.values_equal("96054409", "96054673", account_swap=s))

    def test_ac_1_7_length_kept_when_new_is_longer(self):
        s = X.CustomerSwap([("96054409", "196054673")])
        self.assertEqual(s.apply(OLD30), "001600000000000000000196054673")
        self.assertTrue(X.values_equal(OLD30, "001600000000000000000196054673", account_swap=s))
        # ต้องเท่ากับค่าที่แทนแล้วเท่านั้น
        self.assertFalse(X.values_equal(OLD30, "0016000000000000000000196054673", account_swap=s))

    def test_new_shorter_pads_zeros(self):
        s = X.CustomerSwap([("196054409", "96054673")])
        self.assertEqual(s.apply("0016000196054409"), "0016000096054673")

    def test_ac_1_8_chain_account_and_customer(self):
        chain = X.ChainSwap([X.AccountSwap(ACCT), X.CustomerSwap(CUST)])
        self.assertTrue(X.values_equal("63470056369|0096054409", "63470056356|0096054673",
                                       account_swap=chain))
        self.assertFalse(X.values_equal("63470056369|0096054409", "63470056356|0096054444",
                                        account_swap=chain))

    def test_no_pairs_returns_text_unchanged(self):
        s = X.CustomerSwap([])
        self.assertEqual(s.mapping, {})
        self.assertEqual(s.apply(OLD30), OLD30)
        self.assertEqual(s.apply(""), "")


class CustomerSwapPairsTest(unittest.TestCase):
    def test_ac_1_11_invalid_pairs_skipped_with_warning(self):
        s = X.CustomerSwap([("12345", "67890"), ("96054409", "96054409"), ("abc", "96054673")])
        self.assertEqual(s.mapping, {})
        self.assertEqual(s.used, [])
        self.assertEqual(len(s.warnings), 3)
        self.assertIn("12345", s.warnings[0])
        self.assertIn("6", s.warnings[0])
        self.assertIn("OLD = NEW", s.warnings[1])
        self.assertIn("abc", s.warnings[2])
        for w in s.warnings:
            self.assertTrue(w.startswith("ข้ามคู่เลขลูกค้า"))

    def test_ac_1_12_duplicate_old_first_wins(self):
        s = X.CustomerSwap([("96054409", "96054673"), ("96054409", "11111111"),
                            ("0096054409", "96054673")])
        self.assertEqual(s.mapping, {"96054409": "96054673"})
        self.assertEqual(s.used, [("96054409", "96054673")])
        self.assertEqual(len(s.warnings), 1)   # คู่ซ้ำที่ NEW เท่าเดิม ข้ามเงียบ ๆ
        self.assertIn("11111111", s.warnings[0])
        self.assertIn("96054673", s.warnings[0])

    def test_many_pairs_do_not_slow_down(self):
        import time
        pairs = [(str(10000000 + i), str(90000000 + i)) for i in range(5000)]
        s = X.CustomerSwap(pairs)
        t = time.process_time()   # CPU time: ไม่ไวต่อโหลดของเครื่อง (QA R-round)
        for _ in range(20000):
            s.apply("0016000000000000000010001956")
        self.assertLess(time.process_time() - t, 5)
        self.assertEqual(s.apply("0016000000000000000010001956"), "0016000000000000000090001956")


class MakeValueSwapTest(unittest.TestCase):
    def test_account_only_when_no_customer_pairs(self):
        sw = X._make_value_swap([], {"account_equiv": True, "customer_equiv": True,
                                     "customer_pairs": []})
        self.assertIsInstance(sw, X.AccountSwap)

    def test_none_when_both_off(self):
        self.assertIsNone(X._make_value_swap(ACCT, {"account_equiv": False,
                                                    "customer_equiv": False,
                                                    "customer_pairs": CUST}))

    def test_customer_only(self):
        sw = X._make_value_swap(ACCT, {"account_equiv": False, "customer_equiv": True,
                                       "customer_pairs": CUST})
        self.assertIsInstance(sw, X.CustomerSwap)

    def test_chain_when_both(self):
        sw = X._make_value_swap(ACCT, {"account_equiv": True, "customer_equiv": True,
                                       "customer_pairs": CUST})
        self.assertIsInstance(sw, X.ChainSwap)
        self.assertEqual(sw.apply("63470056369-96054409"), "63470056356-96054673")

    def test_invalid_customer_pairs_fall_back_to_account_swap(self):
        sw = X._make_value_swap(ACCT, {"account_equiv": True, "customer_equiv": True,
                                       "customer_pairs": [("123", "456")]})
        self.assertIsInstance(sw, X.AccountSwap)

    def test_customer_off_ignores_pairs(self):
        sw = X._make_value_swap(ACCT, {"account_equiv": True, "customer_equiv": False,
                                       "customer_pairs": CUST})
        self.assertIsInstance(sw, X.AccountSwap)


# ---------------------------------------------------------------- T2
class CustomerOptionsConfigTest(unittest.TestCase):
    def test_defaults(self):
        o = X.normalize_options({})
        self.assertIs(o["customer_equiv"], True)
        self.assertEqual(o["customer_pairs"], [])

    def test_list_pairs_normalized_to_tuples(self):
        o = X.normalize_options({"customer_pairs": [["1", "2"]], "customer_equiv": 0})
        self.assertEqual(o["customer_pairs"], [("1", "2")])
        self.assertIs(o["customer_equiv"], False)

    def test_text_pairs_parsed(self):
        o = X.normalize_options({"customer_pairs": "96054409\t96054673\n11111111,99999999\n"})
        self.assertEqual(o["customer_pairs"], [("96054409", "96054673"),
                                               ("11111111", "99999999")])

    def test_none_is_empty(self):
        self.assertEqual(X.normalize_options({"customer_pairs": None})["customer_pairs"], [])

    def test_malformed_item_raises(self):
        with self.assertRaises(ValueError):
            X.normalize_options({"customer_pairs": [["1", "2", "3"]]})
        with self.assertRaises(ValueError):
            X.normalize_options({"customer_pairs": ["19564283"]})

    def test_ac_1_14_save_and_load(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "cfg.json")
            X.save_config(path, {"customer_pairs": [("96054409", "96054673"),
                                                    ("11111111", "99999999")],
                                 "customer_equiv": False}, ACCT)
            with open(path, encoding="utf-8") as fh:
                raw = json.load(fh)
            self.assertEqual(raw["customer_pairs"], [["96054409", "96054673"],
                                                     ["11111111", "99999999"]])
            opts, pairs = X.load_config(path)
        self.assertEqual(opts["customer_pairs"], [("96054409", "96054673"),
                                                  ("11111111", "99999999")])
        self.assertIs(opts["customer_equiv"], False)
        self.assertEqual(pairs, ACCT)

    def test_ac_1_14_old_config_loads(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "old.json")
            with open(path, "w", encoding="utf-8") as fh:
                json.dump({"version": 3, "digits": 6, "account_equiv": True,
                           "pairs": [["63470056369", "63470056356"]]}, fh)
            opts, pairs = X.load_config(path)
        self.assertNotIn("customer_pairs", opts)
        self.assertNotIn("customer_equiv", opts)
        self.assertEqual(pairs, ACCT)


# ---------------------------------------------------------------- T3
class CustomerAnalyzeTest(unittest.TestCase):
    def test_ac_1_1_no_change_with_customer_pairs(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT, {"customer_pairs": CUST})
        self.assertEqual(changes_of(res), [])
        self.assertEqual(res["customer_pairs"], CUST)
        self.assertEqual(res["customer_pair_warnings"], [])

    def test_ac_1_5_option_off_reports_change(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT,
                        {"customer_pairs": CUST, "customer_equiv": False})
        self.assertEqual([c["column"] for c in changes_of(res)], ["V_CONTRACT_CODE"])
        self.assertEqual(res["customer_pairs"], [])
        self.assertEqual(res["customer_pair_warnings"], [])

    def test_ac_1_3_change_keeps_raw_values(self):
        other = "001600000000000000000077777777"
        res = X.analyze([contract_sheet(OLD30, other)], ACCT, {"customer_pairs": CUST})
        self.assertEqual(changes_of(res), [{"column": "V_CONTRACT_CODE", "old": OLD30,
                                            "new": other}])

    def test_ac_1_8_account_and_customer_in_one_cell(self):
        res = X.analyze([contract_sheet("63470056369|0096054409", "63470056356|0096054673")],
                        ACCT, {"customer_pairs": CUST})
        self.assertEqual(changes_of(res), [])

    def test_ac_1_9_customer_pairs_not_used_for_row_matching(self):
        rows = [
            ("63470056369", "a", "2026-01-01", "1", "A"),
            ("63470056356", "a", "2026-01-01", "1", "A"),
            ("68070064226", "a", "2026-01-01", "1", "A"),
            ("68070064250", "a", "2026-01-01", "1", "A"),
        ]
        base = X.analyze([make_sheet(rows)], ACCT)
        with_cust = X.analyze([make_sheet(rows)], ACCT,
                              {"customer_pairs": [("68070064226", "68070064250")]})
        self.assertEqual(with_cust["pairs"], base["pairs"])
        self.assertEqual(with_cust["pair_stats"], base["pair_stats"])
        self.assertEqual(matched_rows(with_cust)[0], matched_rows(base)[0])
        self.assertEqual(matched_rows(base)[0], [(2, 3)])

    def test_ac_1_10_customer_pairs_cannot_replace_account_pairs(self):
        with self.assertRaises(ValueError) as cm:
            X.analyze([contract_sheet(OLD30, NEW30)], [], {"customer_pairs": CUST})
        self.assertEqual(str(cm.exception), X.MSG_NO_PAIRS)

    def test_ac_1_11_1_12_warnings_in_summary(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT,
                        {"customer_pairs": [("12345", "67890"), ("96054409", "96054673"),
                                            ("96054409", "11111111")]})
        self.assertEqual(res["customer_pairs"], CUST)
        self.assertEqual(len(res["customer_pair_warnings"]), 2)
        text = X.format_summary(res)
        warn_lines = [ln for ln in text.splitlines() if ln.startswith("[!] ข้ามคู่เลขลูกค้า")]
        self.assertEqual(len(warn_lines), 2)
        self.assertIn("12345", warn_lines[0])
        self.assertIn("11111111", warn_lines[1])
        self.assertEqual(changes_of(res), [])

    def test_ac_1_13_similarity_uses_customer_rule(self):
        rows = [
            ("63470056369", "96054409", "2026-01-01", "5", "A"),
            ("63470056369", "33333333", "2026-01-01", "5", "A"),
            ("63470056356", "77777777", "2026-01-01", "5", "A"),
            ("63470056356", "96054673", "2026-01-01", "5", "A"),
        ]
        base = X.analyze([make_sheet(rows)], ACCT)
        self.assertEqual(matched_rows(base)[0], [(2, 4), (3, 5)])
        res = X.analyze([make_sheet(rows)], ACCT, {"customer_pairs": CUST})
        self.assertEqual(matched_rows(res)[0], [(2, 5), (3, 4)])

    def test_preview_uses_customer_rule_too(self):
        rows = [
            ("63470056369", "96054409", "2026-01-01", "5", "A"),
            ("63470056369", "33333333", "2026-01-01", "5", "A"),
            ("63470056356", "77777777", "2026-01-01", "5", "A"),
            ("63470056356", "96054673", "2026-01-01", "5", "A"),
        ]
        prev = X.preview_pairs([make_sheet(rows)], ACCT, {"customer_pairs": CUST})
        p = prev[0]
        self.assertEqual([(o["row"], n["row"]) for o, n in zip(p["old_hits"], p["new_hits"])],
                         [(2, 5), (3, 4)])

    def test_ac_1_6_no_customer_pairs_summary_unchanged(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT)
        self.assertEqual(res["customer_pairs"], [])
        self.assertEqual(res["customer_pair_warnings"], [])
        legacy = {k: v for k, v in res.items()
                  if k not in ("customer_pairs", "customer_pair_warnings")}
        self.assertEqual(X.format_summary(res), X.format_summary(legacy))
        self.assertEqual([c["column"] for c in changes_of(res)], ["V_CONTRACT_CODE"])

    def test_ac_1_6_no_pairs_gives_plain_account_swap(self):
        sw = X._make_value_swap(ACCT, X.normalize_options({}))
        self.assertIsInstance(sw, X.AccountSwap)


# ---------------------------------------------------------------- T4
class CustomerCliTest(unittest.TestCase):
    def opts_of(self, argv):
        args = X.build_arg_parser().parse_args(argv)
        return X.cli_options(args)

    def test_cust_pair_repeated(self):
        opts, pairs = self.opts_of(["--pair", "63470056369,63470056356",
                                    "--cust-pair", "96054409,96054673",
                                    "--cust-pair", "11111111,99999999"])
        self.assertEqual(opts["customer_pairs"], [("96054409", "96054673"),
                                                  ("11111111", "99999999")])
        self.assertIs(opts["customer_equiv"], True)
        self.assertEqual(pairs, ACCT)

    def test_cust_pairs_file_then_cust_pair(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "cust.txt")
            with open(path, "w", encoding="utf-8") as fh:
                fh.write("OLD,NEW\n55555555\t66666666\n44444444,22222222\n")
            opts, _ = self.opts_of(["--cust-pairs-file", path,
                                    "--cust-pair", "96054409,96054673"])
        self.assertEqual(opts["customer_pairs"], [("55555555", "66666666"),
                                                  ("44444444", "22222222"),
                                                  ("96054409", "96054673")])

    def test_strict_customers(self):
        opts, _ = self.opts_of(["--strict-customers"])
        self.assertIs(opts["customer_equiv"], False)
        self.assertEqual(opts["customer_pairs"], [])

    def test_config_then_cli(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "cfg.json")
            X.save_config(path, {"customer_pairs": [("11111111", "99999999")]}, ACCT)
            opts, pairs = self.opts_of(["--config", path, "--cust-pair", "96054409,96054673",
                                        "--pair", "68070064226,68070064250"])
        self.assertEqual(opts["customer_pairs"], [("11111111", "99999999"),
                                                  ("96054409", "96054673")])
        self.assertEqual(pairs, ACCT + [("68070064226", "68070064250")])

    def test_config_only_keeps_config_pairs(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "cfg.json")
            X.save_config(path, {"customer_pairs": [("11111111", "99999999")],
                                 "customer_equiv": False}, ACCT)
            opts, _ = self.opts_of(["--config", path])
        self.assertEqual(opts["customer_pairs"], [("11111111", "99999999")])
        self.assertIs(opts["customer_equiv"], False)

    def test_malformed_cust_pair_raises(self):
        with self.assertRaises(ValueError) as cm:
            self.opts_of(["--cust-pair", "abc"])
        self.assertIn("--cust-pair", str(cm.exception))

    def test_existing_cli_options_unchanged(self):
        opts, pairs = self.opts_of(["--pair", "63470056369,63470056356", "--digits", "0",
                                    "--strict-accounts", "--ignore", "a,b", "--pool-all"])
        self.assertEqual(pairs, ACCT)
        self.assertIsNone(opts["digits"])
        self.assertIs(opts["account_equiv"], False)
        self.assertEqual(opts["ignore"], ["a", "b"])
        self.assertIs(opts["pool_all_sheets"], True)
        with self.assertRaises(ValueError):
            self.opts_of(["--pair", "abc"])

    def test_run_cli_with_cust_pair(self):
        import io
        import openpyxl
        with tempfile.TemporaryDirectory() as d:
            src = os.path.join(d, "in.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "BILLS"
            ws.append(HDR)
            ws.append(("63470056369", OLD30, "2026-01-01", "1", "A"))
            ws.append(("63470056356", NEW30, "2026-01-01", "1", "A"))
            wb.save(src)
            args = X.build_arg_parser().parse_args(
                [src, "--pair", "63470056369,63470056356", "--cust-pair", "96054409,96054673",
                 "--out-dir", d])
            out = io.StringIO()
            self.assertEqual(X.run_cli(args, out), 0)
            self.assertIn("Field ที่ต่างกัน: ไม่มี", out.getvalue())


class CustomerPairFloatTest(unittest.TestCase):
    """ค่าคู่ที่เป็น float จำนวนเต็ม (เช่นอ่านจาก Excel/JSON) ต้องไม่กลายเป็น '...0' หรือ '.0'"""

    def test_customer_swap_float_pair(self):
        s = X.CustomerSwap([(96054409.0, 96054673.0)])
        self.assertEqual(s.mapping, {"96054409": "96054673"})
        self.assertEqual(s.used, [("96054409", "96054673")])
        self.assertTrue(X.values_equal(OLD30, NEW30, account_swap=s))

    def test_normalize_options_float_pair(self):
        o = X.normalize_options({"customer_pairs": [[96054409.0, 96054673.0]]})
        self.assertEqual(o["customer_pairs"], [("96054409", "96054673")])

    def test_int_and_non_integral_float_unchanged(self):
        o = X.normalize_options({"customer_pairs": [[96054409, " 96054673 "], [1.5, "x"]]})
        self.assertEqual(o["customer_pairs"], [("96054409", "96054673"), ("1.5", "x")])


class CustomerGuiOptionsTest(unittest.TestCase):
    """T5: ช่องคู่เลขลูกค้า + checkbox ใน GUI ไป-กลับกับ current_options()/apply_options()"""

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

    def test_defaults(self):
        o = self.app.current_options()
        self.assertTrue(o["customer_equiv"])
        self.assertEqual(o["customer_pairs"], [])

    def test_text_and_checkbox_to_options(self):
        import tkinter as tk
        self.assertIsInstance(self.app.cust_text, tk.Text)   # ได้ Ctrl+V/C/X/A แบบคีย์บอร์ดไทย
        self.app.cust_text.insert("1.0", "OLD\tNEW\n96054409\t96054673\n11111111, 99999999\nabc\n")
        self.app.custeq_var.set(False)
        o = self.app.current_options()
        self.assertFalse(o["customer_equiv"])
        self.assertEqual(o["customer_pairs"], [("96054409", "96054673"), ("11111111", "99999999")])
        self.app._update_cust_info()
        self.assertEqual(self.app.cust_info_var.get(), "2 คู่")

    def test_apply_options_round_trip(self):
        self.app.apply_options({"customer_pairs": [("96054409", "96054673")],
                                "customer_equiv": False})
        o = self.app.current_options()
        self.assertEqual(o["customer_pairs"], [("96054409", "96054673")])
        self.assertFalse(o["customer_equiv"])
        self.assertEqual(self.app.cust_info_var.get(), "1 คู่")

    def test_apply_options_without_keys_keeps_current(self):
        self.app.cust_text.insert("1.0", "96054409\t96054673")
        self.app.apply_options({"digits": 6})
        o = self.app.current_options()
        self.assertEqual(o["customer_pairs"], [("96054409", "96054673")])
        self.assertTrue(o["customer_equiv"])

    def test_save_load_config_round_trip(self):
        self.app.apply_options({"customer_pairs": [("96054409", "96054673")],
                                "customer_equiv": False})
        path = os.path.join(tempfile.mkdtemp(), "cfg.json")
        X.save_config(path, self.app.current_options(), ACCT)
        self.app.apply_options({"customer_pairs": [], "customer_equiv": True})
        self.assertEqual(self.app.current_options()["customer_pairs"], [])
        opts, _pairs = X.load_config(path)[:2]
        self.app.apply_options(opts)
        o = self.app.current_options()
        self.assertEqual(o["customer_pairs"], [("96054409", "96054673")])
        self.assertFalse(o["customer_equiv"])

    def test_confirm_pairs_uses_customer_swap(self):
        import tkinter as tk
        captured = {}
        orig_swap, orig_wait = X._make_value_swap, tk.Misc.wait_window

        def spy(pairs, opts):
            captured["swap"] = orig_swap(pairs, opts)
            return captured["swap"]

        X._make_value_swap = spy
        tk.Misc.wait_window = lambda self, window=None: None
        try:
            self.app.apply_options({"customer_pairs": CUST})
            opts = self.app.current_options()
            self.app._confirm_pairs([contract_sheet(OLD30, NEW30)], ACCT, opts)
        finally:
            X._make_value_swap = orig_swap
            tk.Misc.wait_window = orig_wait
        self.assertIsInstance(captured["swap"], X.ChainSwap)


if __name__ == "__main__":
    unittest.main()
