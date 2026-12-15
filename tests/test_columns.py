"""เทสต์ F3: ชื่อคอลัมน์ไม่สนตัวพิมพ์/ช่องว่าง + คำเตือนคอลัมน์ (T7-T10)

รัน:  python -m unittest discover -s tests -v
"""
import hashlib
import json
import os
import random
import sys
import tempfile
import unittest

import openpyxl

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import excel_compare_new as X  # noqa: E402


# --------------------------------------------------------------------------- regression data
REG_HDR = ("V_ACCOUNT_NUMBER", "D_VALUE_DATE", "V_REF_CODE", "N_EOP_BAL", "V_CUST_NAME",
           "N_RATE", "V_CCY")
DATES = ["2026-01-%02d" % d for d in range(1, 29)]


def regression_case():
    """ข้อมูลหลายไฟล์/หลายชีตที่หัวคอลัมน์ตรงกันเป๊ะ (สุ่มแบบกำหนด seed)
    มีบัญชีหลายแถว (วันที่ตรง/ไม่ตรง, suffix PRI01/POT01), เลขบัญชีฝังในค่า, ค่าต่างกันบางช่อง,
    บัญชีที่ไม่พบบางฝั่ง และชีตหนึ่งมีหัวซ้ำแบบตรงตัว (V_CCY 2 ครั้ง)
    -> (sheets, pairs)"""
    rng = random.Random(20261214)
    sheets, pairs = [], []
    counter = 0
    layout = (("book.xlsx", ("BILLS", "LOANS", "CASA")), ("other.xlsx", ("BILLS", "LOANS")))
    for path, names in layout:
        for sname in names:
            extra = path == "other.xlsx" and sname == "LOANS"
            hdr = REG_HDR + (("V_CCY",) if sname == "CASA" else ()) + \
                (("V_EXTRA",) if extra else ())
            rows = []
            for _ in range(7):
                counter += 1
                old = "63470%06d" % (counter * 2)
                new = "63470%06d" % (counter * 2 + 1)
                pairs.append((old, new))
                n_old = rng.choice([0, 1, 1, 1, 2, 2, 3])
                n_new = n_old if rng.random() < 0.7 else max(0, n_old + rng.choice([-1, 1]))
                base_dates = rng.sample(DATES, 4)
                for side, acct, n in (("O", old, n_old), ("N", new, n_new)):
                    for i in range(n):
                        date = base_dates[i]
                        if side == "N" and rng.random() < 0.2:
                            date = rng.choice(DATES)
                        sfx = ("PRI01", "POT01", "PRI02")[i] if sname == "LOANS" else ""
                        ref = "001400%s%s" % (acct, sfx) if sfx or rng.random() < 0.5 else \
                            "REF-%d-%d" % (counter, i)
                        bal = 1000 * (counter + i)
                        if side == "N" and rng.random() < 0.3:
                            bal += rng.choice([1, 10, 100])
                        bal_txt = "%d.00" % bal if rng.random() < 0.5 else str(bal)
                        name = "Cust %d" % counter
                        if side == "N" and rng.random() < 0.15:
                            name = name.upper()
                        rate = "%.2f" % (1 + i / 10.0 + (0.5 if rng.random() < 0.1 else 0))
                        row = [acct, date, ref, bal_txt, name, rate, "THB"]
                        if sname == "CASA":
                            row.append("USD" if rng.random() < 0.5 else "THB")
                        if extra:
                            row.append("X%d" % i)
                        rows.append(tuple(row))
            rng.shuffle(rows)
            data = [(1, hdr)] + [(i, r) for i, r in enumerate(rows, start=2)]
            sheets.append(X.SheetData(path, sname, data))
    return sheets, pairs


def result_fingerprint(res):
    out = []
    for s in res["sheets"]:
        out.append([
            s["sheet_name"], s["skipped"], s["compared_columns"], s["excluded_columns"],
            s["ignored_columns"], s["date_column"], s.get("suffix_column"),
            s["not_common_columns"], s["dup_headers"], s["headerless"], s["total_rows"],
            s["account_column"],
            [[p["pair_index"], p["old_file"], p["old_row"], p["new_file"], p["new_row"],
              p["match_by"], p["date_column"], p.get("old_date"), p.get("new_date"),
              [[c["column"], str(c["old"]), str(c["new"])] for c in p["changes"]]]
             for p in s["pairs"]],
            [[u["side"], u["account"], u["file"], u["row"]] for u in s["unpaired"]],
        ])
    out.append([[p["old"], p["new"], p["matched"], p["old_rows"], p["new_rows"],
                 p.get("reason")] for p in res["pair_stats"]])
    out.append([res["total_pairs"], res["total_differences"]])
    return out


def preview_fingerprint(prev):
    return [[p["old"], p["new"],
             [[h["file"], h["sheet"], h["row"], h["account_col"], list(h["values"])]
              for h in p["old_hits"]],
             [[h["file"], h["sheet"], h["row"], h["account_col"], list(h["values"])]
              for h in p["new_hits"]]] for p in prev]


def digest(obj):
    return hashlib.sha256(json.dumps(obj, ensure_ascii=False, sort_keys=True)
                          .encode("utf-8")).hexdigest()


REG_RUNS = (
    ("default", {}),
    ("pool", {"pool_all_sheets": True}),
    ("ignore_date", {"ignore": ["rate"], "date_column": "D_VALUE_DATE"}),
    ("forced_suffix", {"suffix_column": "V_REF_CODE", "date_column": "N_RATE"}),
    ("strict_pool", {"pool_all_sheets": True, "numeric_equiv": False, "account_equiv": False,
                     "customer_pairs": [("63470000006", "63470000004")]}),
)

# ผลก่อนแก้ F3 (คำนวณจากโค้ดก่อน T7 ด้วย regression_case() เดียวกัน)
#   name -> (digest ของ result_fingerprint, total_pairs, total_differences, digest ของ preview)
REG_EXPECTED = {
    "default": ("3f29b2fe3fc516a75c7c1b61b8acddfe6b205d927b016d38de882006f02e2d9d", 38, 35,
                "ce78b04c6775ba8565bccf9233cf816825cf365aba90f66fc80d2dea618bf91f"),
    "pool": ("e81cc089cfcebb171ab663f7c4c3a08e63be0e4bf174949980a1d40c45c873b0", 38, 35,
             "4eb9bedeee4c10f871e445097c27468efd0a68c8be11ffb16a5c939901de4b8e"),
    "ignore_date": ("66ee307d07bd65cebd5fb7b391c404f3393b89d8077e46528bda29994940a233", 38, 34,
                    "70de25e65b513736d19fce443a532862c06db523adc4055da0b7b073ce5723c2"),
    "forced_suffix": ("249fde6854c1afa242b56b9288b1bb16e47b955207d1502c406a7a23c7d0ff58", 38, 35,
                      "a2c8f33582bb4ca9495a4ff1c6feaa832d329f6e7d3eb4360d05c698d32cd525"),
    "strict_pool": ("16a6590cf64da3996a65f43baff1e94133ad26349c24a1391f36964f969c83d2", 38, 38,
                    "4eb9bedeee4c10f871e445097c27468efd0a68c8be11ffb16a5c939901de4b8e"),
}


class ExactHeaderRegressionTest(unittest.TestCase):
    """AC-3.9: หัวตรงกันเป๊ะ -> pairs / changes / match_by / unpaired / preview เหมือนก่อนแก้"""

    @classmethod
    def setUpClass(cls):
        cls.sheets, cls.pairs = regression_case()

    def test_analyze_and_preview_unchanged(self):
        for name, opts in REG_RUNS:
            with self.subTest(run=name):
                res = X.analyze(self.sheets, self.pairs, opts)
                fp, total, diffs, prev_fp = REG_EXPECTED[name]
                self.assertEqual((res["total_pairs"], res["total_differences"]), (total, diffs))
                self.assertEqual(digest(result_fingerprint(res)), fp)
                prev = X.preview_pairs(self.sheets, self.pairs, opts)
                self.assertEqual(digest(preview_fingerprint(prev)), prev_fp)
                for s in res["sheets"]:
                    self.assertEqual(s["dup_header_details"] != [], bool(s["dup_headers"]))

    def test_match_kinds_covered(self):
        """ข้อมูล regression ครอบคลุมการจับแถวทุกแบบ (date/similar/suffix/order)"""
        res = X.analyze(self.sheets, self.pairs, {})
        kinds = {p["match_by"] for s in res["sheets"] for p in s["pairs"]}
        self.assertEqual(kinds, {"date", "similar", "suffix", "order"})


# --------------------------------------------------------------------------- helpers
OLD_ACC, NEW_ACC = "63470056369", "63470056356"
PAIRS = [(OLD_ACC, NEW_ACC)]


def sheet(name, hdr, rows, path="book.xlsx"):
    data = [(1, tuple(hdr))] + [(i, tuple(r)) for i, r in enumerate(rows, start=2)]
    return X.SheetData(path, name, data)


def pool(sheets, pairs=None, **opts):
    opts.setdefault("pool_all_sheets", True)
    return X.analyze(sheets, pairs or PAIRS, opts)


def mismatch_case():
    """1 ไฟล์ 2 ชีต (pool): ชีต A = แถว OLD, ชีต B = แถว NEW หัวต่างตัวพิมพ์/ช่องว่าง/ชื่อจริง"""
    a = sheet("A", ("V_ACCOUNT_NUMBER", "N_EOP_BAL", "CUST  NAME", "ACCT_NO"),
              [(OLD_ACC, "100", "Somchai", "1")])
    b = sheet("B", ("V_ACCOUNT_NUMBER", " n_eop_bal ", "Cust Name", "ACCT NO"),
              [(NEW_ACC, "200", "Somsak", "1")])
    return [a, b]


def dup_case(old_d="100", new_d="100", old_g="1", new_g="2"):
    """ชีตเดียว หัว N_EOP_BAL ที่คอลัมน์ D และ n_eop_bal ที่คอลัมน์ G"""
    hdr = ("V_ACCOUNT_NUMBER", "B_COL", "C_COL", "N_EOP_BAL", "E_COL", "F_COL", "n_eop_bal")
    return [sheet("S", hdr, [(OLD_ACC, "b", "c", old_d, "e", "f", old_g),
                             (NEW_ACC, "b", "c", new_d, "e", "f", new_g)])]


def changes_of(res):
    return {c["column"]: (c["old"], c["new"])
            for s in res["sheets"] for p in s["pairs"] for c in p["changes"]}


# --------------------------------------------------------------------------- T7
class HeaderKeyTest(unittest.TestCase):

    def test_header_key(self):
        self.assertEqual(X.header_key("  CUST  NAME "), X.header_key("Cust Name"))
        self.assertEqual(X.header_key("  CUST  NAME "), "cust name")
        self.assertNotEqual(X.header_key("ACCT_NO"), X.header_key("ACCT NO"))
        self.assertEqual(X.header_key("A\tB"), "a b")

    def test_headers_from_row_dup_by_key(self):
        headers, dups, skipped = X.headers_from_row(("A", "N_EOP_BAL", "B", "n_eop_bal"))
        self.assertEqual(headers["N_EOP_BAL"], 1)
        self.assertNotIn("n_eop_bal", headers)
        self.assertEqual(dups, ["N_EOP_BAL"])
        self.assertEqual(dict(skipped), {"N_EOP_BAL": [3]})

    def test_headers_from_row_exact_dup_and_blank(self):
        headers, dups, skipped = X.headers_from_row(("A", None, "", " ", "A", "B", " a "))
        self.assertEqual(list(headers.items()), [("A", 0), ("B", 5)])
        self.assertEqual(dups, ["A"])
        self.assertEqual(dict(skipped), {"A": [4, 6]})

    def test_unit_col(self):
        u = X.Unit(dup_case()[0])
        self.assertEqual(u.col("N_EOP_BAL"), 3)
        self.assertEqual(u.col("n_eop_bal"), 3)
        self.assertEqual(u.col(" N_eop_BAL "), 3)
        self.assertEqual(u.col("  n_EOP_bal"), 3)  # จาก cache
        self.assertIsNone(u.col("NOT_THERE"))
        self.assertIsNone(u.col(None))
        self.assertEqual(u.dup_headers, ["N_EOP_BAL"])
        self.assertEqual(dict(u.dup_skipped), {"N_EOP_BAL": [6]})
        self.assertEqual(u.header_keys["n_eop_bal"], "N_EOP_BAL")

    def test_account_override_case_insensitive(self):
        sd = sheet("BILLS", ("V_XX_BASE_ACCOUNT_NUMBER", "V_OTHER_REF", "N_EOP_BAL"),
                   [(OLD_ACC, "77777777777", "1"), (NEW_ACC, "33333333333", "1")])
        u = X.prepare_units([sd], {"account_columns": {"BILLS": "v_other_ref"}})[0]
        self.assertEqual((u.account_name, u.account_idx), ("V_OTHER_REF", 1))
        self.assertIsNone(u.note)
        u = X.prepare_units([sd], {"account_columns": {"BILLS": "v_xx_base_account_number"}})[0]
        self.assertEqual((u.account_name, u.account_idx), ("V_XX_BASE_ACCOUNT_NUMBER", 0))
        self.assertIsNone(u.note)
        u = X.prepare_units([sd], {"account_columns": {"BILLS": "NOPE"}})[0]
        self.assertIsNotNone(u.note)


# --------------------------------------------------------------------------- T8
class CommonColumnsByKeyTest(unittest.TestCase):

    def test_case_and_space_insensitive_columns_compared(self):
        res = pool(mismatch_case())
        s = res["sheets"][0]
        self.assertEqual(s["compared_columns"], ["V_ACCOUNT_NUMBER", "N_EOP_BAL", "CUST  NAME"])
        self.assertEqual(changes_of(res), {"N_EOP_BAL": ("100", "200"),
                                           "CUST  NAME": ("Somchai", "Somsak")})

    def test_real_mismatch_listed(self):
        s = pool(mismatch_case())["sheets"][0]
        self.assertEqual(s["column_mismatches"], [
            {"column": "ACCT_NO", "present_in": ["book.xlsx | A"], "missing_in": ["book.xlsx | B"]},
            {"column": "ACCT NO", "present_in": ["book.xlsx | B"], "missing_in": ["book.xlsx | A"]},
        ])
        self.assertEqual(s["not_common_columns"], len(s["column_mismatches"]))
        self.assertEqual(s["dup_header_details"], [])

    def test_dup_header_uses_first_column(self):
        res = X.analyze(dup_case(), PAIRS, {})
        s = res["sheets"][0]
        self.assertIn("N_EOP_BAL", s["compared_columns"])
        self.assertNotIn("n_eop_bal", s["compared_columns"])
        self.assertEqual(changes_of(res), {})  # G ต่างกันแต่ไม่ได้ใช้
        self.assertEqual(s["dup_headers"], ["N_EOP_BAL"])
        self.assertEqual(s["dup_header_details"], [
            {"column": "N_EOP_BAL", "file": "book.xlsx", "sheet": "S", "skipped_letters": ["G"]}])
        res = X.analyze(dup_case(old_d="100", new_d="300", old_g="1", new_g="1"), PAIRS, {})
        self.assertEqual(changes_of(res), {"N_EOP_BAL": ("100", "300")})

    def test_date_column_option_case_insensitive(self):
        hdr = ("V_ACCOUNT_NUMBER", "D_START_DATE", "N_EOP_BAL")
        rows = [(OLD_ACC, "2026-01-01", "1"), (OLD_ACC, "2026-02-01", "2"),
                (NEW_ACC, "2026-02-01", "9"), (NEW_ACC, "2026-01-01", "1")]
        for name in ("D_START_DATE", "d_start_date", " D_Start_Date "):
            res = X.analyze([sheet("S", hdr, rows)], PAIRS, {"date_column": name})
            s = res["sheets"][0]
            self.assertEqual(s["date_column"], "D_START_DATE", name)
            got = sorted((p["old_row"], p["new_row"], p["match_by"]) for p in s["pairs"])
            self.assertEqual(got, [(2, 5, "date"), (3, 4, "date")], name)

    def test_date_column_differs_by_case_between_units(self):
        a = sheet("A", ("V_ACCOUNT_NUMBER", "D_START_DATE", "N_EOP_BAL"),
                  [(OLD_ACC, "2026-01-01", "1"), (OLD_ACC, "2026-02-01", "2")])
        b = sheet("B", ("V_ACCOUNT_NUMBER", "d_start_date", "N_EOP_BAL"),
                  [(NEW_ACC, "2026-02-01", "9"), (NEW_ACC, "2026-01-01", "1")])
        s = pool([a, b], date_column="d_start_date")["sheets"][0]
        self.assertEqual(s["date_column"], "D_START_DATE")
        for p in s["pairs"]:
            self.assertEqual(p["match_by"], "date")
            self.assertEqual(p["old_date"], p["new_date"])
        s = pool([a, b])["sheets"][0]  # เลือกคอลัมน์วันที่อัตโนมัติ
        self.assertEqual(s["date_column"], "D_START_DATE")
        self.assertEqual({p["match_by"] for p in s["pairs"]}, {"date"})

    def test_suffix_column_option_case_insensitive(self):
        hdr = ("V_ACCOUNT_NUMBER", "V_REF", "N_EOP_BAL")
        rows = [(OLD_ACC, "1682668009996807PRI01", "1"), (OLD_ACC, "1682668009996807POT01", "2"),
                (NEW_ACC, "1682668009996807POT01", "2"), (NEW_ACC, "1682668009996807PRI01", "1")]
        s = X.analyze([sheet("S", hdr, rows)], PAIRS, {"suffix_column": "v_ref"})["sheets"][0]
        self.assertEqual(s["suffix_column"], "V_REF")
        self.assertEqual(sorted((p["old_row"], p["new_row"], p["match_by"]) for p in s["pairs"]),
                         [(2, 5, "suffix"), (3, 4, "suffix")])

    def test_ignore_still_case_insensitive(self):
        s = pool(mismatch_case(), ignore=["n_eop"])["sheets"][0]
        self.assertNotIn("N_EOP_BAL", s["compared_columns"])
        self.assertIn("N_EOP_BAL", s["ignored_columns"])

    def test_excluded_columns_by_key(self):
        excluded = sorted(X.EXCLUDED_COLUMNS)[0]
        a = sheet("A", ("V_ACCOUNT_NUMBER", excluded, "N_EOP_BAL"), [(OLD_ACC, "x", "1")])
        b = sheet("B", ("V_ACCOUNT_NUMBER", excluded.lower(), "N_EOP_BAL"), [(NEW_ACC, "y", "1")])
        s = pool([a, b])["sheets"][0]
        self.assertEqual(s["excluded_columns"], [excluded])
        self.assertEqual(s["compared_columns"], ["V_ACCOUNT_NUMBER", "N_EOP_BAL"])
        self.assertEqual(s["column_mismatches"], [])

    def test_align_group_col_idx(self):
        units = X.prepare_units(mismatch_case(), {"pool_all_sheets": True})
        opts = X.normalize_options({"pool_all_sheets": True})
        keyed = [(X.AccountNormalizer.key(a, opts["digits"]),
                  X.AccountNormalizer.key(b, opts["digits"])) for a, b in PAIRS]
        g = X._align_group(units, keyed, PAIRS, opts)
        self.assertEqual(g["compare_cols"], ["V_ACCOUNT_NUMBER", "N_EOP_BAL", "CUST  NAME"])
        self.assertEqual(g["col_idx"], [[0, 1, 2], [0, 1, 2]])
        self.assertEqual(list(g["union"].values()), ["V_ACCOUNT_NUMBER", "N_EOP_BAL",
                                                     "CUST  NAME", "ACCT_NO", "ACCT NO"])

    def test_different_column_order_between_units(self):
        a = sheet("A", ("V_ACCOUNT_NUMBER", "N_EOP_BAL", "V_NAME"), [(OLD_ACC, "1", "x")])
        b = sheet("B", ("v_name", "V_ACCOUNT_NUMBER", "n_eop_bal"), [("y", NEW_ACC, "1")])
        res = pool([a, b])
        self.assertEqual(res["sheets"][0]["compared_columns"],
                         ["V_ACCOUNT_NUMBER", "N_EOP_BAL", "V_NAME"])
        self.assertEqual(changes_of(res), {"V_NAME": ("x", "y")})

    def test_preview_pairs_pool_mismatch(self):
        prev = X.preview_pairs(mismatch_case(), PAIRS, {"pool_all_sheets": True})
        self.assertEqual([h["sheet"] for h in prev[0]["old_hits"]], ["A"])
        self.assertEqual([h["sheet"] for h in prev[0]["new_hits"]], ["B"])
        self.assertIn("n_eop_bal", prev[0]["new_hits"][0]["values"])

    def test_skipped_sheet_has_new_keys(self):
        bad = sheet("EMPTY", ("FOO", "BAR"), [("x", "y")])
        res = X.analyze(dup_case() + [bad], PAIRS, {})
        skipped = [s for s in res["sheets"] if s["skipped"]]
        self.assertTrue(skipped)
        for s in skipped:
            self.assertEqual(s["column_mismatches"], [])
            self.assertEqual(s["dup_header_details"], [])


# --------------------------------------------------------------------------- T9
def write_report(res):
    fd, path = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    try:
        X.ReportWriter.write(res, path)
        wb = openpyxl.load_workbook(path)
        rep = [list(row) for row in
               wb["Account Comparison Report"].iter_rows(values_only=True)]
        summ = [list(row) for row in wb["Summary"].iter_rows(values_only=True)]
        wb.close()
        return rep, summ
    finally:
        os.remove(path)


WARN_HEAD = ["Table", "ประเภท", "Column", "มีใน", "ไม่มีใน / คอลัมน์ที่ข้าม"]


def warning_table(summ):
    for i, row in enumerate(summ):
        if list(row[:5]) == WARN_HEAD:
            return [list(r[:5]) for r in summ[i + 1:] if r[0] is not None]
    return None


class ReportColumnWarningTest(unittest.TestCase):

    def test_report_warning_lines(self):
        res = pool(mismatch_case() + [dup_case()[0]])
        rep, summ = write_report(res)
        col_a = [r[0] for r in rep if isinstance(r[0], str)]
        warns = [t for t in col_a if t.startswith("WARNING:")]
        self.assertTrue(any("ACCT_NO" in t and "book.xlsx | A" in t and "book.xlsx | B" in t
                            for t in warns), warns)
        self.assertTrue(any("ACCT NO" in t for t in warns), warns)
        self.assertTrue(any("Duplicate" in t and "N_EOP_BAL" in t and "G" in t
                            and "book.xlsx | S" in t for t in warns), warns)
        self.assertFalse(any(t.startswith("Columns not in every file") for t in col_a))
        self.assertFalse(any(t.startswith("Duplicate column names") for t in col_a))

    def test_summary_warning_table(self):
        res = pool(mismatch_case() + [dup_case()[0]])
        s = res["sheets"][0]
        rep, summ = write_report(res)
        table = warning_table(summ)
        self.assertIsNotNone(table)
        n_items = len(s["column_mismatches"]) + len(s["dup_header_details"])
        self.assertEqual(len(table), n_items)
        kinds = [r[1] for r in table]
        self.assertEqual(kinds.count("ไม่มีครบทุกไฟล์/ชีต"), len(s["column_mismatches"]))
        self.assertEqual(kinds.count("ชื่อหัวซ้ำ (ข้าม)"), 1)
        dup = [r for r in table if r[1] == "ชื่อหัวซ้ำ (ข้าม)"][0]
        self.assertEqual(dup, [s["sheet_name"], "ชื่อหัวซ้ำ (ข้าม)", "N_EOP_BAL",
                               "book.xlsx | S", "G"])
        acct = [r for r in table if r[2] == "ACCT_NO"][0]
        self.assertEqual(acct[3], "book.xlsx | A")
        self.assertIn("book.xlsx | B", acct[4])

    def test_no_warnings_when_headers_match(self):
        hdr = ("V_ACCOUNT_NUMBER", "N_EOP_BAL")
        res = X.analyze([sheet("S", hdr, [(OLD_ACC, "1"), (NEW_ACC, "2")])], PAIRS, {})
        rep, summ = write_report(res)
        self.assertIsNone(warning_table(summ))
        self.assertFalse(any(isinstance(r[0], str) and r[0].startswith("WARNING:") for r in rep))


# --------------------------------------------------------------------------- T10
class FormatSummaryColumnWarningTest(unittest.TestCase):

    def test_lines_for_mismatch_and_dup(self):
        res = pool(mismatch_case() + [dup_case()[0]])
        name = res["sheets"][0]["sheet_name"]
        lines = [x for x in X.format_summary(res).splitlines() if x.startswith("[!]")]
        self.assertTrue(any(name in x and "'ACCT_NO'" in x for x in lines), lines)
        self.assertTrue(any(name in x and "'ACCT NO'" in x for x in lines), lines)
        self.assertTrue(any("'N_EOP_BAL'" in x and "book.xlsx | S" in x and "G" in x
                            for x in lines), lines)

    def test_max_20_per_sheet(self):
        extra = tuple("X_COL_%02d" % i for i in range(25))
        a = sheet("A", ("V_ACCOUNT_NUMBER", "N_EOP_BAL") + extra,
                  [(OLD_ACC, "1") + ("v",) * 25])
        b = sheet("B", ("V_ACCOUNT_NUMBER", "N_EOP_BAL"), [(NEW_ACC, "1")])
        res = pool([a, b])
        name = res["sheets"][0]["sheet_name"]
        self.assertEqual(len(res["sheets"][0]["column_mismatches"]), 25)
        lines = [x for x in X.format_summary(res).splitlines()
                 if x.startswith("[!] {}:".format(name))]
        self.assertEqual(len(lines), 21)
        self.assertIn("... อีก 5 รายการ", lines[-1])
        self.assertIn("X_COL_00", lines[0])

    def test_no_lines_without_items(self):
        hdr = ("V_ACCOUNT_NUMBER", "N_EOP_BAL")
        res = X.analyze([sheet("S", hdr, [(OLD_ACC, "1"), (NEW_ACC, "2")])], PAIRS, {})
        text = X.format_summary(res)
        self.assertNotIn("[!]", text)
        legacy = dict(res, sheets=[{k: v for k, v in s.items()
                                    if k not in ("column_mismatches", "dup_header_details")}
                                   for s in res["sheets"]])
        self.assertEqual(X.format_summary(legacy), text)


if __name__ == "__main__":
    unittest.main()
