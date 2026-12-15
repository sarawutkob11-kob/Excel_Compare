"""QA: กฎเลขลูกค้า OLD -> NEW (F1: T1-T4) เขียนแยกจาก test ของ developer

รัน:  python -m unittest discover -s tests -p "test_*.py"
"""
import contextlib
import io
import json
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import excel_compare_new as X  # noqa: E402

HDR = ("V_XX_BASE_ACCOUNT_NUMBER", "V_CONTRACT_CODE", "D_START_DATE", "N_EOP_BAL", "V_PROD_CODE")
ACCT = [("63470056369", "63470056356")]
ACCT2 = [("63470056369", "63470056356"), ("68070064226", "68070064250")]
CUST = [("96054409", "96054673")]
PREFIX = "0016" + "0" * 18           # 22 หลัก + เลขลูกค้า 8 หลัก = 30
OLD30 = PREFIX + "96054409"
NEW30 = PREFIX + "96054673"


def make_sheet(rows, name="BILLS", path="book.xlsx", hdr=HDR):
    data = [(1, hdr)] + [(i, tuple(r)) for i, r in enumerate(rows, start=2)]
    return X.SheetData(path, name, data)


def contract_sheet(old_code, new_code):
    return make_sheet([
        ("63470056369", old_code, "2026-01-01", "1", "A"),
        ("63470056356", new_code, "2026-01-01", "1", "A"),
    ])


def changes_of(res):
    return [c for s in res["sheets"] for p in s["pairs"] for c in p["changes"]]


def matched_rows(res):
    return sorted((p["old_row"], p["new_row"]) for s in res["sheets"] for p in s["pairs"])


def comparable(res):
    """ผลลัพธ์ที่ตัดเวลาที่สร้าง และ options ออก (ไว้เทียบว่าผลเหมือนกันทุกประการ)"""
    return {k: v for k, v in res.items() if k not in ("generated", "options")}


# ====================================================================== T1
class QACustomerSwapApplyTest(unittest.TestCase):
    """ระดับคลาส: ผลของ apply() ตรงตัวอักษร (ไม่ใช่แค่ values_equal)"""

    def setUp(self):
        self.sw = X.CustomerSwap(CUST)

    def test_ac_1_1_exact_output_and_length(self):
        out = self.sw.apply(OLD30)
        self.assertEqual(out, NEW30)
        self.assertEqual(len(out), 30)

    def test_ac_1_7_new_longer_keeps_total_length(self):
        sw = X.CustomerSwap([("96054409", "196054673")])
        out = sw.apply(OLD30)
        self.assertEqual(out, "0016" + "0" * 17 + "196054673")
        self.assertEqual(len(out), 30)
        self.assertTrue(X.values_equal(OLD30, out, account_swap=sw))
        # ต้องเท่ากับค่าที่แทนแล้วเท่านั้น: NEW ที่ยาวเกิน (ไม่ลด 0) ต้องถือว่าต่าง
        self.assertFalse(X.values_equal(OLD30, PREFIX + "196054673", account_swap=sw))

    def test_new_shorter_pads_zeros_keeps_length(self):
        sw = X.CustomerSwap([("96054409", "6054673")])
        out = sw.apply(OLD30)
        self.assertEqual(out, PREFIX + "06054673")
        self.assertEqual(len(out), 30)
        self.assertFalse(X.values_equal(OLD30, "0016" + "0" * 18 + "6054673", account_swap=sw))

    def test_new_longer_than_room_grows_text(self):
        sw = X.CustomerSwap([("96054409", "196054673")])
        self.assertEqual(sw.apply("96054409"), "196054673")
        self.assertEqual(sw.apply("X96054409"), "X196054673")

    def test_pair_with_leading_zeros_both_sides(self):
        sw = X.CustomerSwap([("0096054409", "00096054673")])
        self.assertEqual(sw.mapping, {"96054409": "96054673"})
        self.assertEqual(sw.used, [("0096054409", "00096054673")])  # เก็บค่าดิบ
        self.assertEqual(sw.apply(OLD30), NEW30)
        self.assertEqual(sw.apply("96054409"), "96054673")

    def test_int_pair_entries(self):
        sw = X.CustomerSwap([(96054409, 96054673)])
        self.assertEqual(sw.apply(OLD30), NEW30)
        self.assertTrue(X.values_equal(96054409, 96054673, account_swap=sw))
        self.assertTrue(X.values_equal(96054409, "96054673", account_swap=sw))
        self.assertTrue(X.values_equal("96054409", 96054673, account_swap=sw))

    def test_float_cell_values(self):
        # Excel มักเก็บตัวเลขเป็น float
        self.assertTrue(X.values_equal(96054409.0, 96054673.0, account_swap=self.sw))
        self.assertFalse(X.values_equal(96054409.0, 96054677.0, account_swap=self.sw))

    def test_ac_1_4_preceded_by_nonzero_or_followed_by_digit(self):
        for text in ("196054409", "960544091", "7796054409", "96054409" + "0",
                     "1" + "0" * 0 + "96054409", "4496054409000"):
            self.assertEqual(self.sw.apply(text), text, text)
        self.assertFalse(X.values_equal("960544091", "960546731", account_swap=self.sw))
        self.assertFalse(X.values_equal("196054409", "196054673", account_swap=self.sw))

    def test_preceded_by_zero_inside_bigger_number_is_replaced_per_spec(self):
        # spec (แก้ตาม review R1): 0 ตัวเดียวที่ต่อจากเลขอื่นไม่นับเป็นขอบ ต้องมี 0 >= 2 ตัว
        self.assertEqual(self.sw.apply("7096054409"), "7096054409")
        self.assertEqual(self.sw.apply("70096054409"), "70096054673")
        self.assertEqual(self.sw.apply("1600096054409"), "1600096054673")

    def test_non_digit_boundaries(self):
        cases = {
            "CUST-96054409-X": "CUST-96054673-X",
            "A96054409B": "A96054673B",
            "96054409": "96054673",
            " 0096054409 ": " 0096054673 ",
            "96054409.75": "96054673.75",
            "x|0096054409|y": "x|0096054673|y",
        }
        for src, want in cases.items():
            self.assertEqual(self.sw.apply(src), want, src)

    def test_multiple_occurrences_and_multiple_customers(self):
        sw = X.CustomerSwap([("96054409", "96054673"), ("11111111", "99999999")])
        self.assertEqual(sw.apply("96054409|0011111111|96054409"),
                         "96054673|0099999999|96054673")

    def test_single_pass_no_chained_replacement(self):
        sw = X.CustomerSwap([("11111111", "99999999"), ("99999999", "55555555")])
        self.assertEqual(sw.apply("11111111"), "99999999")
        self.assertEqual(sw.apply("99999999|11111111"), "55555555|99999999")
        self.assertFalse(X.values_equal("11111111", "55555555", account_swap=sw))

    def test_longest_customer_number_wins(self):
        sw = X.CustomerSwap([("96054409", "96054673"), ("196054409", "888888888")])
        # 0 นำหน้า แล้ว 196054409 -> เลขที่ยาวที่สุดที่เริ่มหลัง 0 ถูกเลือก
        self.assertEqual(sw.apply("00196054409"), "00888888888")
        # 96054409 ที่ตามหลังเลข 1 ไม่ถูกแทนด้วยคู่สั้น
        self.assertEqual(sw.apply("196054409"), "888888888")

    def test_direction_old_to_new_only(self):
        self.assertFalse(X.values_equal("96054673", "96054409", account_swap=self.sw))
        self.assertFalse(X.values_equal(NEW30, OLD30, account_swap=self.sw))

    def test_identical_values_still_equal(self):
        self.assertTrue(X.values_equal(OLD30, OLD30, account_swap=self.sw))
        self.assertTrue(X.values_equal("96054409", "96054409", account_swap=self.sw))

    def test_empty_and_none(self):
        self.assertEqual(self.sw.apply(""), "")
        self.assertTrue(X.values_equal(None, None, account_swap=self.sw))
        self.assertTrue(X.values_equal(None, "", account_swap=self.sw))
        self.assertFalse(X.values_equal(None, "96054673", account_swap=self.sw))
        self.assertEqual(X.CustomerSwap([]).apply(OLD30), OLD30)

    def test_ac_1_3_other_number_differs(self):
        self.assertFalse(X.values_equal(OLD30, PREFIX + "77777777", account_swap=self.sw))


class QACustomerSwapMappingTest(unittest.TestCase):
    def test_min_len_six_after_stripping_zeros(self):
        sw = X.CustomerSwap([("123456", "654321"), ("12345", "54321"),
                             ("0012345", "0054321"), ("00956428", "765432")])
        self.assertEqual(sw.mapping, {"123456": "654321", "956428": "765432"})
        self.assertEqual(len(sw.warnings), 2)
        self.assertTrue(all(w.startswith("ข้ามคู่เลขลูกค้า") for w in sw.warnings))
        self.assertIn("12345", sw.warnings[0])
        self.assertIn("0012345", sw.warnings[1])
        # 6 หลักพอดีใช้ได้
        self.assertEqual(sw.apply("A123456"), "A654321")
        self.assertEqual(sw.apply("12345"), "12345")

    def test_invalid_pairs_reasons(self):
        sw = X.CustomerSwap([("12345", "67890"), ("96054409", "0096054409"),
                             ("abc", "96054673"), ("96054409", "-"), ("", "")])
        self.assertEqual(sw.mapping, {})
        self.assertEqual(sw.used, [])
        self.assertEqual(len(sw.warnings), 5)
        self.assertIn("12345 -> 67890", sw.warnings[0])
        self.assertIn("96054409 -> 0096054409", sw.warnings[1])
        self.assertIn("abc", sw.warnings[2])

    def test_duplicate_old_first_wins_and_identical_dup_silent(self):
        sw = X.CustomerSwap([("96054409", "96054673"), ("0096054409", "96054673"),
                             ("96054409", "11111111"), ("96054409", "0096054673")])
        self.assertEqual(sw.mapping, {"96054409": "96054673"})
        self.assertEqual(sw.used, [("96054409", "96054673")])
        self.assertEqual(len(sw.warnings), 1)
        self.assertIn("11111111", sw.warnings[0])
        self.assertIn("96054409 -> 96054673", sw.warnings[0])  # บอกคู่แรกที่ใช้
        self.assertEqual(sw.apply(OLD30), NEW30)


class QAChainAndMakeSwapTest(unittest.TestCase):
    def test_ac_1_8_account_and_customer_same_value(self):
        chain = X.ChainSwap([X.AccountSwap(ACCT), X.CustomerSwap(CUST)])
        old = "63470056369|" + OLD30
        new = "63470056356|" + NEW30
        self.assertEqual(chain.apply(old), new)
        self.assertTrue(X.values_equal(old, new, account_swap=chain))
        # แทนแค่อย่างใดอย่างหนึ่ง -> ต่าง
        self.assertFalse(X.values_equal(old, "63470056369|" + NEW30, account_swap=chain))
        self.assertFalse(X.values_equal(old, "63470056356|" + OLD30, account_swap=chain))

    def test_account_with_trailing_000_and_customer(self):
        chain = X.ChainSwap([X.AccountSwap(ACCT), X.CustomerSwap(CUST)])
        old = "1682663409996|63470056369000PRI01|0096054409"
        new = "1682663409996|63470056356000PRI01|0096054673"
        self.assertTrue(X.values_equal(old, new, account_swap=chain))

    def test_customer_tail_of_account_number_not_replaced(self):
        # เลขบัญชีลงท้ายด้วยเลขลูกค้า แต่ข้างหน้าเป็นเลขที่ไม่ใช่ 0 -> กฎลูกค้าไม่แตะ
        acct = X.AccountSwap([("1196054409", "1196054677")])
        cust = X.CustomerSwap(CUST)
        chain = X.ChainSwap([acct, cust])
        self.assertEqual(chain.apply("1196054409"), "1196054677")
        self.assertTrue(X.values_equal("1196054409", "1196054677", account_swap=chain))
        self.assertFalse(X.values_equal("1196054409", "1196054673", account_swap=chain))
        self.assertEqual(cust.apply("1196054409"), "1196054409")

    def test_chain_order_account_first(self):
        acct = X.AccountSwap([("11111111", "96054409")])
        cust = X.CustomerSwap(CUST)
        # บัญชีแทนก่อน แล้วลูกค้าแทนผลลัพธ์ต่อ (ตามลำดับที่ design กำหนด)
        self.assertEqual(X.ChainSwap([acct, cust]).apply("11111111"), "96054673")
        self.assertEqual(X.ChainSwap([]).apply("abc"), "abc")

    def test_make_value_swap_variants(self):
        n = X.normalize_options
        self.assertIsInstance(X._make_value_swap(ACCT, n({})), X.AccountSwap)
        self.assertIsInstance(X._make_value_swap(ACCT, n({"customer_pairs": []})), X.AccountSwap)
        self.assertIsInstance(
            X._make_value_swap([], {"account_equiv": True, "customer_equiv": True,
                                    "customer_pairs": []}), X.AccountSwap)
        self.assertIsNone(X._make_value_swap(ACCT, n({"account_equiv": False,
                                                      "customer_equiv": False,
                                                      "customer_pairs": CUST})))
        self.assertIsNone(X._make_value_swap(ACCT, n({"account_equiv": False})))
        c = X._make_value_swap(ACCT, n({"account_equiv": False, "customer_pairs": CUST}))
        self.assertIsInstance(c, X.CustomerSwap)
        ch = X._make_value_swap(ACCT, n({"customer_pairs": CUST}))
        self.assertIsInstance(ch, X.ChainSwap)
        self.assertIsInstance(ch.swaps[0], X.AccountSwap)
        self.assertIsInstance(ch.swaps[1], X.CustomerSwap)
        # คู่ลูกค้าใช้ไม่ได้ทั้งหมด -> กลับเป็น AccountSwap เดิม
        self.assertIsInstance(
            X._make_value_swap(ACCT, n({"customer_pairs": [("12345", "54321")]})),
            X.AccountSwap)
        self.assertIsNone(
            X._make_value_swap(ACCT, n({"account_equiv": False,
                                        "customer_pairs": [("12345", "54321")]})))


# ====================================================================== T2
class QACustomerOptionsTest(unittest.TestCase):
    def test_defaults(self):
        o = X.normalize_options({})
        self.assertIs(o["customer_equiv"], True)
        self.assertEqual(o["customer_pairs"], [])
        self.assertEqual(X.normalize_options(None)["customer_pairs"], [])
        self.assertEqual(X.DEFAULT_OPTIONS["customer_pairs"], [])

    def test_default_list_not_shared(self):
        o = X.normalize_options({})
        o["customer_pairs"].append(("1", "2"))
        self.assertEqual(X.DEFAULT_OPTIONS["customer_pairs"], [])
        self.assertEqual(X.normalize_options({})["customer_pairs"], [])

    def test_tuple_and_list_input_and_strip(self):
        o = X.normalize_options({"customer_pairs": (["1", "2"], (" 96054409 ", 96054673))})
        self.assertEqual(o["customer_pairs"], [("1", "2"), ("96054409", "96054673")])
        for a, b in o["customer_pairs"]:
            self.assertIsInstance(a, str)
            self.assertIsInstance(b, str)

    def test_input_not_mutated(self):
        src = {"customer_pairs": [["96054409", "96054673"]]}
        X.normalize_options(src)
        self.assertEqual(src, {"customer_pairs": [["96054409", "96054673"]]})

    def test_text_input(self):
        o = X.normalize_options({"customer_pairs": "OLD\tNEW\n96054409\t96054673\n"
                                                   "11111111,99999999\n# note\n"})
        self.assertEqual(o["customer_pairs"], [("96054409", "96054673"),
                                               ("11111111", "99999999")])

    def test_malformed_items_raise(self):
        for bad in ([["1", "2", "3"]], [["1"]], ["12"], [None], [{"old": "1", "new": "2"}]):
            with self.assertRaises(ValueError, msg=repr(bad)):
                X.normalize_options({"customer_pairs": bad})

    def test_customer_equiv_bool(self):
        self.assertIs(X.normalize_options({"customer_equiv": 0})["customer_equiv"], False)
        self.assertIs(X.normalize_options({"customer_equiv": 1})["customer_equiv"], True)

    def test_config_keys(self):
        self.assertIn("customer_equiv", X.CONFIG_OPTION_KEYS)
        self.assertIn("customer_pairs", X.CONFIG_OPTION_KEYS)


class QACustomerConfigTest(unittest.TestCase):
    def test_ac_1_14_round_trip_and_json_shape(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "cfg.json")
            X.save_config(path, {"customer_pairs": [("0096054409", "96054673"),
                                                    ("11111111", "99999999")],
                                 "customer_equiv": False}, ACCT)
            with open(path, encoding="utf-8") as fh:
                data = json.load(fh)
            opts, pairs = X.load_config(path)
        self.assertEqual(data["customer_pairs"], [["0096054409", "96054673"],
                                                  ["11111111", "99999999"]])
        self.assertIs(data["customer_equiv"], False)
        self.assertEqual(opts["customer_pairs"], [("0096054409", "96054673"),
                                                  ("11111111", "99999999")])
        self.assertIsInstance(opts["customer_pairs"][0], tuple)
        self.assertIs(opts["customer_equiv"], False)
        self.assertEqual(pairs, ACCT)

    def test_default_save_has_keys(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "cfg.json")
            X.save_config(path, {}, ACCT)
            with open(path, encoding="utf-8") as fh:
                data = json.load(fh)
            opts, _ = X.load_config(path)
        self.assertEqual(data["customer_pairs"], [])
        self.assertIs(data["customer_equiv"], True)
        self.assertEqual(opts["customer_pairs"], [])
        self.assertIs(opts["customer_equiv"], True)

    def test_old_config_without_keys(self):
        old = {"version": 2, "digits": 6, "account_equiv": False,
               "pairs": [["63470056369", "63470056356"], {"old": "1", "new": "2"}]}
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "old.json")
            with open(path, "w", encoding="utf-8") as fh:
                json.dump(old, fh)
            opts, pairs = X.load_config(path)
        self.assertNotIn("customer_pairs", opts)
        self.assertNotIn("customer_equiv", opts)
        self.assertIs(opts["account_equiv"], False)
        self.assertEqual(pairs, ACCT + [("1", "2")])
        # ใช้ต่อกับ analyze ได้และได้ค่าเริ่มต้น
        res = X.analyze([contract_sheet(OLD30, NEW30)], pairs, opts)
        self.assertEqual(res["customer_pairs"], [])
        self.assertIs(res["options"]["customer_equiv"], True)

    def test_config_with_null_customer_pairs(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "c.json")
            with open(path, "w", encoding="utf-8") as fh:
                json.dump({"customer_pairs": None, "pairs": []}, fh)
            opts, _ = X.load_config(path)
        self.assertEqual(opts["customer_pairs"], [])

    def test_config_with_numeric_customer_pairs(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "c.json")
            with open(path, "w", encoding="utf-8") as fh:
                json.dump({"customer_pairs": [[96054409, 96054673]], "pairs": []}, fh)
            opts, _ = X.load_config(path)
        self.assertEqual(opts["customer_pairs"], [("96054409", "96054673")])

    def test_config_with_malformed_customer_pairs_raises_value_error(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "c.json")
            with open(path, "w", encoding="utf-8") as fh:
                json.dump({"customer_pairs": [["1", "2", "3"]], "pairs": []}, fh)
            with self.assertRaises(ValueError):
                X.load_config(path)


# ====================================================================== T3
class QACustomerAnalyzeTest(unittest.TestCase):
    def test_ac_1_1_embedded_long_string(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT, {"customer_pairs": CUST})
        self.assertEqual(changes_of(res), [])
        self.assertEqual(res["total_differences"], 0)
        self.assertEqual(res["customer_pairs"], CUST)

    def test_ac_1_2_int_cells(self):
        res = X.analyze([contract_sheet(96054409, 96054673)], ACCT, {"customer_pairs": CUST})
        self.assertEqual(changes_of(res), [])

    def test_ac_1_3_raw_values_kept_int(self):
        res = X.analyze([contract_sheet(96054409, 96054677)], ACCT, {"customer_pairs": CUST})
        self.assertEqual(changes_of(res), [{"column": "V_CONTRACT_CODE", "old": 96054409,
                                            "new": 96054677}])

    def test_ac_1_4_in_analyze(self):
        res = X.analyze([contract_sheet("196054409", "196054673")], ACCT,
                        {"customer_pairs": CUST})
        self.assertEqual([c["column"] for c in changes_of(res)], ["V_CONTRACT_CODE"])

    def test_ac_1_5_option_off(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT,
                        {"customer_pairs": CUST, "customer_equiv": False})
        self.assertEqual(changes_of(res), [{"column": "V_CONTRACT_CODE", "old": OLD30,
                                            "new": NEW30}])

    def test_ac_1_7_in_analyze(self):
        new = "0016" + "0" * 17 + "196054673"
        res = X.analyze([contract_sheet(OLD30, new)], ACCT,
                        {"customer_pairs": [("96054409", "196054673")]})
        self.assertEqual(changes_of(res), [])

    def test_ac_1_8_with_account_equiv_off(self):
        old, new = "63470056369|" + OLD30, "63470056356|" + NEW30
        res = X.analyze([contract_sheet(old, new)], ACCT, {"customer_pairs": CUST})
        self.assertEqual(changes_of(res), [])
        def code_changes(r):
            return [c for c in changes_of(r) if c["column"] == "V_CONTRACT_CODE"]
        res = X.analyze([contract_sheet(old, new)], ACCT,
                        {"customer_pairs": CUST, "account_equiv": False})
        self.assertEqual(len(code_changes(res)), 1)
        # ปิดเลขบัญชี แต่ค่าต่างแค่เลขลูกค้า -> ยังเท่ากัน
        res = X.analyze([contract_sheet("63470056369|" + OLD30, "63470056369|" + NEW30)],
                        ACCT, {"customer_pairs": CUST, "account_equiv": False})
        self.assertEqual(code_changes(res), [])

    def test_ac_1_6_identical_results_without_customer_pairs(self):
        rows = [
            ("63470056369", OLD30, "2026-01-01", "1", "A"),
            ("63470056369", "4444444444", "2026-02-01", "2", "B"),
            ("63470056356", NEW30, "2026-01-01", "1", "A"),
            ("63470056356", "8888888888", "2026-02-01", "3", "B"),
            ("68070064226", "x", "2026-01-01", "9", "C"),
            ("68070064250", "y", "2026-01-01", "9", "C"),
        ]
        variants = [{}, {"customer_pairs": []}, {"customer_equiv": False},
                    {"customer_equiv": False, "customer_pairs": CUST},
                    {"customer_pairs": None}]
        results = [X.analyze([make_sheet(rows)], ACCT2 + [("4444444444", "8888888888")], v)
                   for v in variants]
        base = comparable(results[0])
        self.assertEqual(base["customer_pairs"], [])
        self.assertEqual(base["customer_pair_warnings"], [])
        for v, r in zip(variants[1:], results[1:]):
            self.assertEqual(comparable(r), base, v)
        texts = [X.format_summary(r) for r in results]
        for t in texts[1:]:
            self.assertEqual(t, texts[0])
        # ไม่มีบรรทัดคำเตือนเลขลูกค้า
        self.assertNotIn("เลขลูกค้า", texts[0])
        # ผลต่างของเลขลูกค้ายังถูกนับเป็น change ตามเดิม
        self.assertIn("V_CONTRACT_CODE", [c["column"] for c in changes_of(results[0])])

    def test_ac_1_6_same_compare_as_no_feature_on_legacy_like_data(self):
        # คู่ลูกค้าที่ไม่ปรากฏในข้อมูลเลย -> ผลการเทียบเหมือนไม่มีคู่
        rows = [
            ("63470056369", "abc", "2026-01-01", "1", "A"),
            ("63470056356", "abd", "2026-01-01", "2", "A"),
        ]
        a = X.analyze([make_sheet(rows)], ACCT)
        b = X.analyze([make_sheet(rows)], ACCT, {"customer_pairs": [("77777777", "33333333")]})
        self.assertEqual(a["sheets"], b["sheets"])
        self.assertEqual(a["pair_stats"], b["pair_stats"])

    def test_ac_1_9_customer_pair_equal_to_other_account_numbers(self):
        rows = [
            ("63470056369", "a", "2026-01-01", "1", "A"),
            ("63470056356", "a", "2026-01-01", "1", "A"),
            ("68070064226", "b", "2026-01-01", "1", "A"),
            ("68070064250", "b", "2026-01-01", "1", "A"),
        ]
        cust_variants = [
            [("63470056369", "68070064250")],   # OLD ลูกค้า = บัญชี OLD, NEW = บัญชีของอีกคู่
            [("68070064226", "63470056356")],
            [("63470056369", "63470056356")],   # เท่ากับคู่บัญชีเป๊ะ
        ]
        base = X.analyze([make_sheet(rows)], ACCT)
        for cp in cust_variants:
            res = X.analyze([make_sheet(rows)], ACCT, {"customer_pairs": cp})
            self.assertEqual(res["pairs"], base["pairs"], cp)
            self.assertEqual(res["pair_stats"], base["pair_stats"], cp)
            self.assertEqual(matched_rows(res), matched_rows(base), cp)
        self.assertEqual(matched_rows(base), [(2, 3)])
        # คู่ลูกค้าไม่ได้ทำให้บัญชี 68070064226 ถูกจับคู่
        self.assertEqual(len(base["pairs"]), 1)

    def test_ac_1_9_two_account_pairs(self):
        rows = [
            ("63470056369", "a", "2026-01-01", "1", "A"),
            ("63470056356", "a", "2026-01-01", "1", "A"),
            ("68070064226", "b", "2026-01-01", "1", "A"),
            ("68070064250", "b", "2026-01-01", "1", "A"),
        ]
        base = X.analyze([make_sheet(rows)], ACCT2)
        res = X.analyze([make_sheet(rows)], ACCT2,
                        {"customer_pairs": [("63470056369", "68070064250"),
                                            ("68070064226", "63470056356")]})
        self.assertEqual(res["pairs"], base["pairs"])
        self.assertEqual(res["pair_stats"], base["pair_stats"])
        self.assertEqual(matched_rows(res), matched_rows(base))
        self.assertEqual(matched_rows(base), [(2, 3), (4, 5)])

    def test_ac_1_10_customer_pairs_alone(self):
        for pairs in ([], None, [("", "")]):
            with self.assertRaises(ValueError) as cm:
                X.analyze([contract_sheet(OLD30, NEW30)], pairs, {"customer_pairs": CUST})
            self.assertEqual(str(cm.exception), X.MSG_NO_PAIRS)

    def test_ac_1_11_each_invalid_kind_in_summary(self):
        cp = [("12345", "67890"), ("96054409", "0096054409"), ("abc", "96054673"),
              ("55555555", "66666666")]
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT, {"customer_pairs": cp})
        self.assertEqual(res["customer_pairs"], [("55555555", "66666666")])
        warn = [ln for ln in X.format_summary(res).splitlines() if ln.startswith("[!]")]
        self.assertEqual(len(warn), 3)
        self.assertTrue(any("12345" in w and "67890" in w for w in warn))
        self.assertTrue(any("0096054409" in w for w in warn))
        self.assertTrue(any("abc" in w for w in warn))
        # คู่ 96054409 ถูกข้าม -> ค่าต่างนับเป็น change
        self.assertEqual(len(changes_of(res)), 1)

    def test_ac_1_11_all_invalid_still_reports_and_compares_like_no_pairs(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT,
                        {"customer_pairs": [("12345", "67890")]})
        base = X.analyze([contract_sheet(OLD30, NEW30)], ACCT)
        self.assertEqual(res["sheets"], base["sheets"])
        self.assertEqual(res["customer_pairs"], [])
        self.assertEqual(len(res["customer_pair_warnings"]), 1)
        self.assertIn("12345", X.format_summary(res))

    def test_ac_1_12_duplicate_old_in_summary(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT,
                        {"customer_pairs": [("96054409", "96054673"),
                                            ("96054409", "77777777")]})
        self.assertEqual(changes_of(res), [])
        warn = [ln for ln in X.format_summary(res).splitlines() if ln.startswith("[!]")]
        self.assertEqual(len(warn), 1)
        self.assertIn("77777777", warn[0])

    def test_warnings_hidden_when_rule_off(self):
        res = X.analyze([contract_sheet(OLD30, NEW30)], ACCT,
                        {"customer_pairs": [("12345", "67890")], "customer_equiv": False})
        self.assertEqual(res["customer_pair_warnings"], [])
        self.assertNotIn("12345", X.format_summary(res))

    def test_ac_1_13_ranking_long_embedded_values(self):
        other_old = PREFIX + "11111111"
        rows = [
            ("63470056369", OLD30, "2026-01-01", "5", "A"),
            ("63470056369", other_old, "2026-01-01", "5", "A"),
            ("63470056356", other_old, "2026-01-01", "5", "A"),
            ("63470056356", NEW30, "2026-01-01", "5", "A"),
        ]
        res = X.analyze([make_sheet(rows)], ACCT, {"customer_pairs": CUST})
        self.assertEqual(matched_rows(res), [(2, 5), (3, 4)])
        self.assertEqual(changes_of(res), [])
        off = X.analyze([make_sheet(rows)], ACCT,
                        {"customer_pairs": CUST, "customer_equiv": False})
        self.assertEqual(matched_rows(off), [(2, 5), (3, 4)])  # ค่าตรงกันจริงยังจับถูก

    def test_ac_1_13_like_existing_similarity_test(self):
        # แบบ test_similarity_counts_cells_equal_without_swap แต่ต่างกันที่เลขลูกค้า
        rows = [
            ("63470056369", "0096054409", "2026-01-01", "1", "A"),
            ("63470056369", "0011111111", "2026-01-01", "1", "A"),
            ("63470056356", "0099999999", "2026-01-01", "1", "A"),
            ("63470056356", "0096054673", "2026-01-01", "1", "A"),
        ]
        res = X.analyze([make_sheet(rows)], ACCT,
                        {"customer_pairs": CUST + [("11111111", "99999999")]})
        self.assertEqual(matched_rows(res), [(2, 5), (3, 4)])
        self.assertEqual(changes_of(res), [])

    def test_pooled_sheets_and_customer_pairs(self):
        a = make_sheet([("63470056369", OLD30, "2026-01-01", "1", "A")], name="S1")
        b = make_sheet([("63470056356", NEW30, "2026-01-01", "1", "A")], name="S2")
        res = X.analyze([a, b], ACCT, {"customer_pairs": CUST, "pool_all_sheets": True})
        self.assertEqual(len(matched_rows(res)), 1)
        self.assertEqual(changes_of(res), [])
        off = X.analyze([a, b], ACCT, {"customer_pairs": CUST, "pool_all_sheets": True,
                                       "customer_equiv": False})
        self.assertEqual(len(changes_of(off)), 1)


# ====================================================================== T4
class QACustomerCliTest(unittest.TestCase):
    def opts_of(self, argv):
        return X.cli_options(X.build_arg_parser().parse_args(argv))

    def test_defaults_without_flags(self):
        opts, pairs = self.opts_of(["--pair", "63470056369,63470056356"])
        self.assertEqual(opts["customer_pairs"], [])
        self.assertIs(opts["customer_equiv"], True)
        self.assertEqual(pairs, ACCT)

    def test_cust_pair_order_and_separators(self):
        opts, _ = self.opts_of(["--cust-pair", "96054409,96054673",
                                "--cust-pair", "11111111 99999999",
                                "--cust-pair", "0055555555->66666666"])
        self.assertEqual(opts["customer_pairs"], [("96054409", "96054673"),
                                                  ("11111111", "99999999"),
                                                  ("0055555555", "66666666")])

    def test_malformed_cust_pair_variants(self):
        for bad in ("abc", "96054409", "1,2,3", "96054409,abc"):
            with self.assertRaises(ValueError, msg=bad) as cm:
                self.opts_of(["--cust-pair", bad])
            self.assertIn("--cust-pair", str(cm.exception))

    def test_cust_pairs_file_bad_line_warns_and_continues(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "c.txt")
            with open(path, "w", encoding="utf-8") as fh:
                fh.write("# comment\nOLD,NEW\n96054409,96054673\n1,2,3\n\n"
                         "11111111\t99999999\n")
            err = io.StringIO()
            with contextlib.redirect_stderr(err):
                opts, _ = self.opts_of(["--cust-pairs-file", path])
        self.assertEqual(opts["customer_pairs"], [("96054409", "96054673"),
                                                  ("11111111", "99999999")])
        self.assertIn("[WARN]", err.getvalue())

    def test_cust_pairs_file_missing_raises(self):
        with tempfile.TemporaryDirectory() as d:
            with self.assertRaises(OSError):
                self.opts_of(["--cust-pairs-file", os.path.join(d, "none.txt")])

    def test_config_order_file_then_flag(self):
        with tempfile.TemporaryDirectory() as d:
            cfg = os.path.join(d, "cfg.json")
            X.save_config(cfg, {"customer_pairs": [("44444444", "22222222")]}, ACCT)
            f = os.path.join(d, "c.txt")
            with open(f, "w", encoding="utf-8") as fh:
                fh.write("55555555,66666666\n")
            opts, pairs = self.opts_of(["--config", cfg, "--cust-pairs-file", f,
                                        "--cust-pair", "96054409,96054673"])
        self.assertEqual(opts["customer_pairs"], [("44444444", "22222222"),
                                                  ("55555555", "66666666"),
                                                  ("96054409", "96054673")])
        self.assertEqual(pairs, ACCT)

    def test_strict_customers_overrides_config_true(self):
        with tempfile.TemporaryDirectory() as d:
            cfg = os.path.join(d, "cfg.json")
            X.save_config(cfg, {"customer_pairs": CUST, "customer_equiv": True}, ACCT)
            opts, _ = self.opts_of(["--config", cfg, "--strict-customers"])
            self.assertIs(opts["customer_equiv"], False)
            self.assertEqual(opts["customer_pairs"], CUST)
            opts, _ = self.opts_of(["--config", cfg])
            self.assertIs(opts["customer_equiv"], True)

    def test_cli_does_not_mix_customer_into_account_pairs(self):
        opts, pairs = self.opts_of(["--pair", "63470056369,63470056356",
                                    "--cust-pair", "96054409,96054673"])
        self.assertEqual(pairs, ACCT)
        self.assertEqual(opts["customer_pairs"], CUST)

    def _workbook(self, d):
        import openpyxl
        src = os.path.join(d, "in.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "BILLS"
        ws.append(HDR)
        ws.append(("63470056369", OLD30, "2026-01-01", "1", "A"))
        ws.append(("63470056356", NEW30, "2026-01-01", "1", "A"))
        wb.save(src)
        return src

    def _main(self, argv):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            rc = X.main(argv)
        return rc, out.getvalue(), err.getvalue()

    def test_main_end_to_end_flags(self):
        with tempfile.TemporaryDirectory() as d:
            src = self._workbook(d)
            base = [src, "--pair", "63470056369,63470056356", "--out-dir", d]
            rc, out, _ = self._main(base + ["--cust-pair", "96054409,96054673"])
            self.assertEqual(rc, 0)
            self.assertIn("Field ที่ต่างกัน: ไม่มี", out)
            rc, out, _ = self._main(base + ["--cust-pair", "96054409,96054673",
                                            "--strict-customers"])
            self.assertEqual(rc, 0)
            self.assertIn("V_CONTRACT_CODE", out)
            rc, out, _ = self._main(base + ["--cust-pair", "12345,67890"])
            self.assertEqual(rc, 0)
            self.assertIn("[!] ข้ามคู่เลขลูกค้า 12345 -> 67890", out)

    def test_main_cust_pair_without_account_pair_errors(self):
        with tempfile.TemporaryDirectory() as d:
            src = self._workbook(d)
            rc, _, err = self._main([src, "--cli", "--cust-pair", "96054409,96054673",
                                     "--out-dir", d])
        self.assertEqual(rc, 2)
        self.assertIn(X.MSG_NO_PAIRS, err)

    def test_main_malformed_cust_pair_errors(self):
        with tempfile.TemporaryDirectory() as d:
            src = self._workbook(d)
            rc, _, err = self._main([src, "--pair", "63470056369,63470056356",
                                     "--cust-pair", "abc", "--out-dir", d])
        self.assertEqual(rc, 2)
        self.assertIn("--cust-pair", err)


if __name__ == "__main__":
    unittest.main()
