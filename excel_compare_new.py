import argparse
import datetime
import json
import operator
import os
import queue
import re
import sys
import threading
import traceback
from collections import OrderedDict, defaultdict
from decimal import Decimal, InvalidOperation
from typing import Any, Dict, Iterable, List, Mapping, Optional, Sequence, Tuple

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    import tkinter.font as tkfont
except Exception:  # pragma: no cover - ขึ้นกับเครื่อง
    tk = filedialog = messagebox = ttk = tkfont = None

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_ISO8601, from_excel
from openpyxl.worksheet.hyperlink import Hyperlink

APP_TITLE = "CBS Account Comparator"
VERSION = "2.0"
DEFAULT_DIGITS = 6
SUPPORTED_EXT = (".xlsx", ".xlsm")

MSG_NO_PAIRS = "กรุณากรอกคู่บัญชีอย่างน้อย 1 คู่"
MSG_PREPARING_PREVIEW = "กำลังเตรียมหน้าตรวจคู่..."


EXCLUDED_COLUMNS = frozenset(["GRP", "GROUP", "CORE", "SYSTEM",
                              "CASE", "CASENO", "CASE_NO", "TESTCASE"])

DEFAULT_OPTIONS = OrderedDict([
    ("digits", DEFAULT_DIGITS),
    ("header_row", None),
    ("ignore", []),
    ("highlight", []),
    ("old_label", "OLD"),
    ("new_label", "NEW"),
    ("numeric_equiv", True),
    ("null_as_empty", False),
    ("date_equiv", True),
    ("account_equiv", True),
    ("customer_equiv", True),
    ("customer_pairs", []),
    ("date_column", None),
    ("suffix_column", None),
    ("skip_duplicate_sheets", True),
    ("pool_all_sheets", False),
    ("account_columns", {}),
    ("pinned_rows", {}),
    ("sheets", None),
])


_NUM_RE = re.compile(r"^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$")
_MIDNIGHT_RE = re.compile(r"^(\d{4}-\d{2}-\d{2}) 00:00:00(?:\.0+)?$")


def cell_text(value):
    """แปลงค่าเซลล์เป็นข้อความมาตรฐานสำหรับเทียบ (กัน false positive จากชนิดข้อมูล)"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "True" if value else "False"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return str(value)
        if value == int(value) and abs(value) < 1e15:
            return str(int(value))
        return "%.15g" % value  # Excel เก็บ 15 หลัก (12 หลักปัดทศนิยมของยอดหลักหมื่นล้านทิ้ง)
    if isinstance(value, datetime.datetime):
        if value.time() == datetime.time(0, 0):
            return value.date().isoformat()
        return value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, datetime.date):
        return value.isoformat()
    text = str(value).strip()
    m = _MIDNIGHT_RE.match(text)
    if m:
        return m.group(1)
    return text


def cell_display(value):
    """ข้อความที่แสดงในรายงาน"""
    if value is None:
        return ""
    if isinstance(value, float):
        return cell_text(value)
    return str(value)


def numeric_value(text):
    """ข้อความที่หน้าตาเป็นตัวเลข -> Decimal ; อย่างอื่น -> None
    ข้อความที่ขึ้นต้นด้วย 0 (เช่น 00000000995014, 0222) ถือเป็นรหัส ไม่ใช่ตัวเลข"""
    if not text or not _NUM_RE.match(text):
        return None
    plain = text.replace(",", "")
    int_part = plain.lstrip("+-").split(".")[0]
    if len(int_part) > 1 and int_part.startswith("0"):
        return None
    try:
        return Decimal(plain)
    except InvalidOperation:
        return None


_MONTHS = {m: i for i, m in enumerate(
    "JAN FEB MAR APR MAY JUN JUL AUG SEP OCT NOV DEC".split(), start=1)}
_TIME = r"(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?)?"
_DATE_YMD = re.compile(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})" + _TIME + "$")
_DATE_DMON = re.compile(r"^(\d{1,2})-([A-Za-z]{3})-(\d{4}|\d{2})" + _TIME + "$")
_DATE_DMY = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})" + _TIME + "$")


def diff_text(old, new):
    """ผลต่าง NEW - OLD สำหรับค่าตัวเลข ; ไม่ใช่ตัวเลข -> ''"""
    a, b = numeric_value(cell_text(old)), numeric_value(cell_text(new))
    if a is None or b is None:
        return ""
    d = b - a
    places = max(0, -a.as_tuple().exponent, -b.as_tuple().exponent)
    text = "{:,.{p}f}".format(d, p=places).replace(",", "")
    return ("+" + text) if d > 0 else text


def parse_date_text(value):
    """วันที่ในรูปแบบที่พบบ่อย -> 'YYYY-MM-DD' (หรือ 'YYYY-MM-DD HH:MM:SS' ถ้ามีเวลาที่ไม่ใช่เที่ยงคืน)
    รองรับ 2025-06-25 | 2025-06-25 00:00:00 | 25-JUN-25 | 25-JUN-2025 | 25/06/2025 (วัน/เดือน/ปี)
    ไม่ใช่วันที่ -> None"""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (datetime.datetime, datetime.date)):
        text = cell_text(value)
    else:
        text = str(value).strip()
    m = _DATE_YMD.match(text)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        rest = m.groups()[3:]
    else:
        m = _DATE_DMON.match(text)
        if m:
            d, mon, y = int(m.group(1)), _MONTHS.get(m.group(2).upper()), int(m.group(3))
            if mon is None:
                return None
            mo = mon
            if len(m.group(3)) == 2:
                y += 2000 if y < 69 else 1900
            rest = m.groups()[3:]
        else:
            m = _DATE_DMY.match(text)
            if not m:
                return None
            d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            rest = m.groups()[3:]
    if not 1900 <= y <= 2200:
        return None
    try:
        day = datetime.date(y, mo, d)
    except ValueError:
        return None
    hh, mm, ss = (int(x) if x else 0 for x in rest)
    if hh > 23 or mm > 59 or ss > 59:
        return None
    if hh or mm or ss:
        return "{} {:02d}:{:02d}:{:02d}".format(day.isoformat(), hh, mm, ss)
    return day.isoformat()


class AccountSwap(object):
    """แทนเลขบัญชี OLD ด้วยเลข NEW ตามคู่ที่ผู้ใช้กรอก (ใช้ถือว่า 'ต่างกันแค่เลขบัญชี' = เหมือนกัน)
    ใช้เฉพาะเลขบัญชีที่ยาว >= MIN_LEN หลัก กันเลขสั้นไปตรงกับตัวเลขอื่นโดยบังเอิญ"""
    MIN_LEN = 8

    def __init__(self, pairs):
        self.mapping = {}
        for a, b in pairs:
            da, db = AccountNormalizer.key(a, 0), AccountNormalizer.key(b, 0)
            if len(da) >= self.MIN_LEN and db and da != db:
                self.mapping.setdefault(da, db)
        alts = "|".join(sorted(self.mapping, key=len, reverse=True))
        # แทนเฉพาะเลขบัญชีที่อยู่เดี่ยว ๆ หรือฝังในเลขแบบยาวที่ตามด้วย 000 ท้ายเลข
        # (เช่น 1682663409996|3470056369|000PRI01) ไม่แทนกลางตัวเลขอื่น เช่น 1|10000000
        self._rx = (re.compile(r"(?<!\d)({0})(?!\d)|({0})(?=000(?!\d))".format(alts))
                    if alts else None)

    def apply(self, text):
        if not self._rx or not text:
            return text
        return self._rx.sub(lambda m: self.mapping[m.group(1) or m.group(2)], text)


_DIGIT_RUN_RE = re.compile(r"[0-9]+")


def _pair_item_text(value: Any) -> str:
    """ค่าในคู่ OLD/NEW -> ข้อความ (float ที่เป็นจำนวนเต็ม เช่น 96054409.0 -> '96054409'
    แบบเดียวกับ AccountNormalizer.digits_only)"""
    if isinstance(value, float) and value == value and abs(value) < 1e18 \
            and value == int(value):
        value = int(value)
    return str(value).strip()


class CustomerSwap(object):
    """แทนเลขลูกค้า OLD ด้วย NEW ตามคู่ที่กรอก (ทิศ OLD->NEW เท่านั้น ใช้ได้กับทุกคอลัมน์)
    แทนเฉพาะเลขที่ข้างหลังไม่ใช่ตัวเลข และข้างหน้าเป็นต้นกลุ่มตัวเลข หรือมีเลข 0 ติดกัน
    อย่างน้อย 2 ตัว หรือมีแต่เลข 0 ถึงต้นกลุ่มตัวเลข (0 ตัวเดียวที่ต่อจากเลขอื่นไม่นับ)
    ความยาวกลุ่มตัวเลขคงเดิม (ปรับจำนวน 0 ที่อยู่ติดหน้าเลขลูกค้า)
    ไล่กลุ่มตัวเลขแล้วค้นด้วย dict จึงไม่ช้าลงตามจำนวนคู่"""
    MIN_LEN = 6
    MIN_LEAD_ZEROS = 2   # 0 ที่ต้องอยู่ติดหน้าเลขลูกค้า เมื่อก่อนหน้านั้นเป็นเลขอื่น (review R1)

    def __init__(self, pairs: Iterable[Tuple[Any, Any]]) -> None:
        self.mapping: Dict[str, str] = {}       # old (ตัด 0 นำหน้า) -> new (ตัด 0 นำหน้า)
        self.used: List[Tuple[str, str]] = []   # คู่ดิบที่ใช้จริง (ตามลำดับที่กรอก)
        self.warnings: List[str] = []           # ข้อความเตือนคู่ที่ถูกข้าม
        first: Dict[str, Tuple[str, str]] = {}
        for a, b in pairs:
            a, b = _pair_item_text(a), _pair_item_text(b)
            da = AccountNormalizer.digits_only(a).lstrip("0")
            db = AccountNormalizer.digits_only(b).lstrip("0")
            reason = self._invalid_reason(da, db)
            if reason is None and da in self.mapping:
                if self.mapping[da] == db:
                    continue
                reason = "OLD ซ้ำ ใช้คู่แรก {} -> {}".format(*first[da])
            if reason is not None:
                self.warnings.append("ข้ามคู่เลขลูกค้า {} -> {} ({})".format(a, b, reason))
                continue
            self.mapping[da] = db
            first[da] = (a, b)
            self.used.append((a, b))

    def _invalid_reason(self, da: str, db: str) -> Optional[str]:
        if not da or not db:
            return "ไม่มีตัวเลข"
        if len(da) < self.MIN_LEN:
            return "สั้นกว่า {} หลัก".format(self.MIN_LEN)
        if da == db:
            return "OLD = NEW"
        return None

    def _left_boundary_ok(self, run: str, p: int) -> bool:
        """ข้างหน้าตำแหน่ง p ใน run เป็นต้นกลุ่ม, 0 ติดกัน >= MIN_LEAD_ZEROS ตัว
        หรือมีแต่ 0 ถึงต้นกลุ่ม ('9096054409' -> ไม่ผ่าน เพราะมี 0 ตัวเดียวต่อจากเลข 2)"""
        need = self.MIN_LEAD_ZEROS
        z = p
        while z and run[z - 1] == "0" and p - z < need:
            z -= 1
        if z == p:
            return p == 0
        return z == 0 or p - z >= need

    def _replace_run(self, m: "re.Match") -> str:
        run = m.group(0)
        n = len(run)
        if n < self.MIN_LEN:
            return run
        mapping = self.mapping
        for p in range(n - self.MIN_LEN + 1):
            if run[p] == "0" or not self._left_boundary_ok(run, p):
                continue
            new = mapping.get(run[p:])
            if new is not None:
                z = p
                while z and run[z - 1] == "0":
                    z -= 1
                return run[:z] + new.rjust(n - z, "0")
        return run

    def apply(self, text: str) -> str:
        if not self.mapping or not text:
            return text
        return _DIGIT_RUN_RE.sub(self._replace_run, text)


class ChainSwap(object):
    """ใช้หลาย swap ต่อกันตามลำดับ (เลขบัญชีก่อน แล้วเลขลูกค้า)"""

    def __init__(self, swaps: Sequence[Any]) -> None:
        self.swaps = list(swaps)

    def apply(self, text: str) -> str:
        for s in self.swaps:
            text = s.apply(text)
        return text


def _make_value_swap(account_pairs: Sequence[Tuple[str, str]],
                     opts: Mapping[str, Any]) -> Optional[Any]:
    """สร้างตัวแทนเลขสำหรับ values_equal / similar()
    AccountSwap ถ้า account_equiv ; CustomerSwap ถ้า customer_equiv และมีคู่ที่ใช้ได้
    มีทั้งคู่ -> ChainSwap([บัญชี, ลูกค้า]) ; ไม่มีเลย -> None"""
    acct = AccountSwap(account_pairs) if opts.get("account_equiv", True) else None
    cust = None
    cust_pairs = opts.get("customer_pairs") or []
    if opts.get("customer_equiv", True) and cust_pairs:
        cust = CustomerSwap(cust_pairs)
        if not cust.mapping:
            cust = None
    if cust is None:
        return acct
    if acct is None:
        return cust
    return ChainSwap([acct, cust])


def values_equal(a, b, numeric_equiv=True, null_as_empty=False, date_equiv=False,
                 account_swap=None):
    if account_swap is not None:
        if values_equal(a, b, numeric_equiv, null_as_empty, date_equiv):
            return True
        ta = cell_text(a)
        swapped = account_swap.apply(ta)
        return swapped != ta and values_equal(swapped, b, numeric_equiv, null_as_empty,
                                              date_equiv)
    ta, tb = cell_text(a), cell_text(b)
    if null_as_empty:
        if ta.upper() == "[NULL]":
            ta = ""
        if tb.upper() == "[NULL]":
            tb = ""
    if ta == tb:
        return True
    if numeric_equiv:
        na, nb = numeric_value(ta), numeric_value(tb)
        if na is not None and nb is not None:
            return na == nb
    if date_equiv:
        da, db = parse_date_text(ta), parse_date_text(tb)
        if da and db:
            return da == db
    return False


def _canonical_cell(value, opts, account_swap=None):
    """รูปมาตรฐานของค่าเซลล์ ใช้จัดอันดับความเหมือนของแถว (ค่าที่ values_equal ถือว่าเท่ากันได้ค่าเดียวกัน)"""
    text = cell_text(value)
    if account_swap is not None:
        text = account_swap.apply(text)
    if opts["null_as_empty"] and text.upper() == "[NULL]":
        return ""
    if opts["numeric_equiv"]:
        num = numeric_value(text)
        if num is not None:
            return "N:" + str(num.normalize())
    if opts["date_equiv"]:
        day = parse_date_text(text)
        if day:
            return "D:" + day
    return text


def _get(vals, idx):
    if idx is None or idx < 0 or idx >= len(vals):
        return None
    return vals[idx]


_NON_ASCII_DIGIT_RE = re.compile(r"[^0-9]+")
_LONG_ACCOUNT_RE = re.compile(r"^\s*([\d\s\-]+)[A-Za-z_]")


class AccountNormalizer(object):
    @staticmethod
    def digits_only(value):
        if value is None or isinstance(value, bool):
            return ""
        if isinstance(value, float) and value == value and abs(value) < 1e18 \
                and value == int(value):
            value = int(value)
        text = str(value)
        if text.isascii():  # ทางลัด (ASCII: isdigit = 0-9 เท่านั้น) เร็วกว่าไล่ทีละตัวมาก
            return text if text.isdigit() else _NON_ASCII_DIGIT_RE.sub("", text)
        return "".join(ch for ch in text if ch.isdigit())

    @classmethod
    def key(cls, value, digits=DEFAULT_DIGITS):
        return cls.key_from_digits(value, cls.digits_only(value), digits)

    @staticmethod
    def key_from_digits(value, d, digits=DEFAULT_DIGITS):
        """เหมือน key() แต่รับ d = digits_only(value) ที่คำนวณไว้แล้ว (ไม่ต้องคำนวณซ้ำ)"""
        if not d:
            return ""
        # เลขในไฟล์แบบยาว เช่น 16826680099968070064250000PRI01
        # -> ตัดส่วนต่อท้ายที่เป็นตัวอักษร (PRI01) และ 000 ท้ายออก ให้เหลือเลขบัญชีจริง
        if len(d) > 12:
            if isinstance(value, str):
                m = _LONG_ACCOUNT_RE.match(value)
                if m:
                    d = AccountNormalizer.digits_only(m.group(1)) or d
            # ตัด 000 ท้ายเหมือนกันไม่ว่าเซลล์เป็นข้อความหรือตัวเลข (ไม่งั้น key ไม่ตรงกัน)
            if len(d) > 12 and d.endswith("000"):
                d = d[:-3]
        if not digits:
            return d
        return d[-digits:] if len(d) > digits else d


class SheetData(object):
    """ข้อมูลดิบของ 1 ชีตใน 1 ไฟล์ (อ่านเข้าหน่วยความจำครั้งเดียว)
    rows = [(เลขแถวใน Excel, tuple ของค่าเซลล์)]  ตัดแถวว่างทั้งแถวออกแล้ว"""

    def __init__(self, path, sheet, rows):
        self.path = path
        self.file = os.path.basename(path)
        self.sheet = sheet
        self.rows = rows
        self.ncols = max([len(v) for _, v in rows] or [0])

    @property
    def ident(self):
        return (self.path, self.sheet)

    def __repr__(self):
        return "<SheetData {}!{} rows={}>".format(self.file, self.sheet, len(self.rows))


def read_workbook(path):
    """อ่านทุกชีตของไฟล์ -> [SheetData]"""
    ext = os.path.splitext(path)[1].lower()
    if ext not in SUPPORTED_EXT:
        raise ValueError("รองรับเฉพาะไฟล์ .xlsx / .xlsm  (ไฟล์นี้คือ '{}')  "
                         "ถ้าเป็น .xls ให้ Save As เป็น .xlsx ก่อน".format(ext or "?"))
    if not os.path.isfile(path):
        raise ValueError("ไม่พบไฟล์: {}".format(path))
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception as exc:
        raise ValueError("เปิดไฟล์ '{}' ไม่ได้: {}".format(os.path.basename(path), exc))
    try:
        out = []
        for ws in wb.worksheets:
            rows = _fast_sheet_rows(wb, ws)
            if rows is None:  # โครงสร้างที่ตัวอ่านเร็วไม่รองรับ -> ใช้ openpyxl ตามเดิม
                try:
                    ws.reset_dimensions()
                except Exception:
                    pass
                rows = []
                for i, vals in enumerate(ws.iter_rows(values_only=True), start=1):
                    if vals and any(v not in (None, "") for v in vals):
                        rows.append((i, tuple(vals)))
            out.append(SheetData(path, ws.title, rows))
        return out
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# ตัวอ่านชีตแบบเร็ว: อ่าน XML ของชีตตรง ๆ ด้วย regex (เร็วกว่า openpyxl ~4 เท่าในชีตใหญ่)
# ให้ค่าเหมือน openpyxl (read_only, data_only, values_only) ทุกประการ
# เจออะไรที่ไม่รองรับ -> คืน None แล้ว read_workbook ใช้ openpyxl อ่านชีตนั้นแทน

class _FastReadUnsupported(Exception):
    pass


_FX_ROW_RE = re.compile(r'<row\b([^>]*?)(?:/>|>(.*?)</row>)', re.S)
_FX_ROW_NUM_RE = re.compile(r'\br="(\d+)"')
_FX_CELL_RE = re.compile(r'<c\b([^>]*?)(?:/>|>(.*?)</c>)', re.S)
_FX_ATTR_RE = re.compile(r'\b([rst])="([^"]*)"')
_FX_V_RE = re.compile(r'<v(?:\s[^>]*?)?(?<!/)>(.*?)</v>|<v\b[^>]*/>', re.S)
_FX_T_RE = re.compile(r'<t(?:\s[^>]*?)?(?<!/)>(.*?)</t>|<t\b[^>]*/>', re.S)
_FX_ODD_ATTR_RE = re.compile(r"'|\s=|=\s")
_FX_REF_RE = re.compile(r'^([A-Z]{1,3})(\d+)$')
_FX_ENT_RE = re.compile(r'&(#x[0-9A-Fa-f]+|#\d+|amp|lt|gt|quot|apos);')
_FX_ENT = {"amp": "&", "lt": "<", "gt": ">", "quot": '"', "apos": "'"}


def _fx_entity(m):
    e = m.group(1)
    if e[0] == "#":
        return chr(int(e[2:], 16) if e[1] in "xX" else int(e[1:]))
    return _FX_ENT[e]


def _fx_text(raw):
    if "\r" in raw:  # XML parser แปลง CRLF/CR เป็น LF
        raw = raw.replace("\r\n", "\n").replace("\r", "\n")
    if "&" in raw:
        raw = _FX_ENT_RE.sub(_fx_entity, raw)
    return raw


def _fx_number(text):
    if "." in text or "E" in text or "e" in text:
        return float(text)
    return int(text)


def _fx_col(letters, cache={}):
    n = cache.get(letters)
    if n is None:
        n = 0
        for ch in letters:
            n = n * 26 + ord(ch) - 64
        cache[letters] = n
    return n


_FX_SIMPLE_CELL_RE = re.compile(
    r'<c r="([A-Z]{1,3})(\d+)"(?: s="\d+")? t="inlineStr"><is><t>([^<&\r]*)</t></is></c>')


def _fx_simple_row(body, rown):
    """ทางลัด: ทุกเซลล์ในแถวเป็นข้อความ inline แบบธรรมดา (ไฟล์ที่ export จาก DB มักเป็นแบบนี้)
    -> tuple ; ไม่ใช่ -> None"""
    cells = _FX_SIMPLE_CELL_RE.findall(body)
    if not cells or len(cells) != body.count("<c"):
        return None
    rstr = str(rown)
    vals = []
    for letters, num, text in cells:
        col = _fx_col(letters)
        if num != rstr or col <= len(vals):
            return None
        if col > len(vals) + 1:
            vals.extend([None] * (col - len(vals) - 1))
        vals.append(text)
    return tuple(vals)


def _fx_row_values(body, rown, shared, epoch, date_fmts, td_fmts):
    simple = _fx_simple_row(body, rown)
    if simple is not None:
        return simple
    vals = []
    for cm in _FX_CELL_RE.finditer(body):
        if _FX_ODD_ATTR_RE.search(cm.group(1)):
            raise _FastReadUnsupported("unusual attribute syntax")
        attrs = dict(_FX_ATTR_RE.findall(cm.group(1)))
        ref = _FX_REF_RE.match(attrs.get("r", ""))
        if not ref or int(ref.group(2)) != rown:
            raise _FastReadUnsupported("cell ref")
        col = _fx_col(ref.group(1))
        inner = cm.group(2) or ""
        if "<![CDATA[" in inner:
            raise _FastReadUnsupported("CDATA")
        kind = attrs.get("t", "n")
        value = None
        if kind == "inlineStr":
            if "<rPh" in inner:
                raise _FastReadUnsupported("phonetic text")
            if "<is" in inner:
                parts = _FX_T_RE.findall(inner)
                if any("<" in x for x in parts):
                    raise _FastReadUnsupported("markup inside text")
                value = "".join(_fx_text(x) for x in parts)
        else:
            vm = _FX_V_RE.search(inner)
            raw = _fx_text(vm.group(1)) if vm and vm.group(1) else None
            if raw:
                if kind == "n":
                    value = _fx_number(raw)
                    style = int(attrs.get("s") or 0)
                    if style in date_fmts:
                        try:
                            value = from_excel(value, epoch, timedelta=style in td_fmts)
                        except (OverflowError, ValueError):
                            value = "#VALUE!"
                elif kind == "s":
                    value = shared[int(raw)]
                elif kind == "b":
                    value = bool(int(raw))
                elif kind in ("str", "e"):
                    value = raw
                elif kind == "d":
                    value = from_ISO8601(raw)
                else:
                    raise _FastReadUnsupported("cell type " + kind)
        if col > len(vals):
            vals.extend([None] * (col - len(vals)))
        elif vals[col - 1] is not None:
            raise _FastReadUnsupported("duplicate cell")
        vals[col - 1] = value
    return tuple(vals)


def _fx_iter_rows(src, shared, epoch, date_fmts, td_fmts, chunk=1 << 22):
    """yield (เลขแถว, tuple ค่า) จาก XML ของชีต อ่านทีละก้อนไม่ต้องโหลดทั้งไฟล์"""
    import codecs
    decoder = codecs.getincrementaldecoder("utf-8")()
    buf, started, done = "", False, False
    while not done:
        data = src.read(chunk)
        done = not data
        buf += decoder.decode(data or b"", final=done)
        if not started:
            i = buf.find("<sheetData")
            j = buf.find(">", i) if i >= 0 else -1
            if j < 0:
                if done:  # ไม่เจอ <sheetData (เช่น XML แบบมี prefix <x:sheetData>) -> ให้ openpyxl อ่าน
                    raise _FastReadUnsupported("sheetData not found")
                continue
            if buf[j - 1] == "/":
                return
            buf, started = buf[j + 1:], True
        end = buf.find("</sheetData>")
        if end >= 0:
            work, buf, done = buf[:end], "", True
        else:
            cut = buf.rfind("</row>")
            if cut < 0:
                if done:
                    raise _FastReadUnsupported("unterminated sheetData")
                continue
            cut += len("</row>")
            work, buf = buf[:cut], buf[cut:]
        pos = 0
        for m in _FX_ROW_RE.finditer(work):
            if work[pos:m.start()].strip():
                raise _FastReadUnsupported("unexpected content")
            pos = m.end()
            num = _FX_ROW_NUM_RE.search(m.group(1))
            if not num:
                raise _FastReadUnsupported("row without r")
            rown = int(num.group(1))
            body = m.group(2)
            yield rown, (_fx_row_values(body, rown, shared, epoch, date_fmts, td_fmts)
                         if body else ())
        if work[pos:].strip():
            raise _FastReadUnsupported("trailing content")


def _fast_sheet_rows(wb, ws):
    """-> [(เลขแถว, tuple)] เฉพาะแถวที่มีข้อมูล (เหมือน read_workbook เดิม) ; ไม่รองรับ -> None"""
    try:
        if not wb.data_only:
            return None
        rows = []
        with wb._archive.open(ws._worksheet_path) as src:
            for rown, vals in _fx_iter_rows(src, ws._shared_strings, wb.epoch,
                                             wb._date_formats, wb._timedelta_formats):
                if vals and any(v not in (None, "") for v in vals):
                    rows.append((rown, vals))
        return rows
    except Exception:
        return None


_PLAIN_NUMBER_RE = re.compile(r"^[\d.,\-+\s]+$")


def _text_cells(vals):
    return sum(1 for v in vals if isinstance(v, str) and v.strip()
               and not _PLAIN_NUMBER_RE.match(v))


def detect_header_row(rows, max_scan=10):
    """หาแถวหัวตาราง = แถวแรก (ใน 10 แถวบน) ที่มีช่องข้อความอย่างน้อย 80% ของแถวที่มีช่องข้อความมากที่สุด
    (นับเฉพาะช่องข้อความ เพราะแถวข้อมูลมักเป็นตัวเลข  และหัวตารางบางช่องอาจว่างได้)
    ถ้าตรวจผิด ให้ระบุ Header row เองในตั้งค่า"""
    cand = [(r, vals) for r, vals in rows if r <= max_scan]
    if not cand:
        return 1
    for measure in (_text_cells,
                    lambda v: sum(1 for x in v if x not in (None, ""))):
        counts = [(r, measure(vals)) for r, vals in cand]
        best = max(n for _, n in counts)
        if best < 2:
            continue
        for r, n in counts:
            if n >= 0.8 * best and n >= 2:
                return r
    return cand[0][0]


def header_key(name: Any) -> str:
    """key ของชื่อคอลัมน์: strip + ยุบช่องว่างติดกันเหลือตัวเดียว + casefold
    ('  CUST  NAME ' -> 'cust name')"""
    return " ".join(str(name).split()).casefold()


def headers_from_row(vals: Sequence[Any]) -> Tuple["OrderedDict[str, int]", List[str],
                                                   "OrderedDict[str, List[int]]"]:
    """-> (OrderedDict {ชื่อคอลัมน์: index เริ่มจาก 0}, [ชื่อตัวแรกที่มีตัวซ้ำ],
           OrderedDict {ชื่อตัวแรก: [index ที่ถูกข้าม]})
    ซ้ำ = header_key เท่ากัน (ไม่สนตัวพิมพ์/ช่องว่าง) ใช้ตัวแรก ; ช่องหัวว่างข้ามไป"""
    headers = OrderedDict()
    first_of = {}  # header_key -> ชื่อตัวแรก
    skipped = OrderedDict()
    for idx, v in enumerate(vals):
        if v in (None, ""):
            continue
        name = str(v).strip()
        if not name:
            continue
        key = header_key(name)
        if key in first_of:
            skipped.setdefault(first_of[key], []).append(idx)
            continue
        first_of[key] = name
        headers[name] = idx
    return headers, list(skipped), skipped


ACCOUNT_PREFERENCE = (
    ("BASE_ACCOUNT_NUMBER", -1),
    ("ACCOUNT_NUMBER", 0),
    ("_ACCT", 1),
    ("ACCT_NO", 1),
    ("ACCTNUM", 1),
    ("ACCOUNT", 2),
    ("ACCT", 3),
    ("_NO", 4),
    ("NO", 5),
)


def find_account_column(headers):
    """เดาคอลัมน์เลขบัญชี -> (ชื่อ, index) หรือ (None, None)"""
    best = None
    for name, idx in headers.items():
        upper = name.upper()
        for token, rank in ACCOUNT_PREFERENCE:
            if token in upper:
                if best is None or rank < best[0]:
                    best = (rank, name, idx)
                break
    if best is None:
        return None, None
    return best[1], best[2]


class Unit(object):
    """1 ชีตใน 1 ไฟล์ที่เตรียมพร้อมเทียบ (หัวตาราง + คอลัมน์บัญชี + สถานะข้าม)"""

    def __init__(self, sd, header_row=None, account_override=None):
        self.sd = sd
        self.header_row = int(header_row) if header_row else detect_header_row(sd.rows)
        head_vals, start = (), len(sd.rows)
        for i, (r, vals) in enumerate(sd.rows):
            if r == self.header_row:
                head_vals = vals
            if r > self.header_row:
                start = i
                break
        self.headers, self.dup_headers, self.dup_skipped = headers_from_row(head_vals)
        self.header_keys = {header_key(name): name for name in self.headers}
        self._col_cache = {}
        self.data = sd.rows[start:]
        if len(self.headers) >= 2:
            # แถวที่มีข้อมูลช่องเดียว (เช่น ข้อความ SQL query ที่แปะไว้ใต้หัวตาราง) ไม่ใช่ข้อมูลจริง
            self.data = [(r, v) for r, v in self.data
                         if sum(1 for x in v if x not in (None, "")) >= 2]
        self.skip = None
        self.dup_of = None
        self.note = None
        self.account_auto, _ = find_account_column(self.headers)
        self.account_name, self.account_idx = self.account_auto, \
            self.headers.get(self.account_auto) if self.account_auto else None
        if account_override:
            if self.col(account_override) is not None:
                self.account_name = self.col_name(account_override)
                self.account_idx = self.col(account_override)
            else:
                self.note = "ไม่พบคอลัมน์ '{}' ในชีตนี้ จึงใช้ค่าอัตโนมัติแทน".format(
                    account_override)
        used = set(self.headers.values())
        self.headerless = [get_column_letter(i + 1) for i in range(sd.ncols)
                           if i not in used
                           and any(_get(v, i) not in (None, "") for _, v in self.data)]
        self.n_accounts = 0
        if self.account_idx is not None:
            self.n_accounts = sum(1 for d in self.account_digits() if d)
        # ไม่มีคอลัมน์ที่ชื่อเหมือนเลขบัญชี (หรือมีแต่ว่างเปล่า) -> หาจากเนื้อหา:
        # เลือกคอลัมน์ที่มีค่าหน้าตาเป็นเลขบัญชี (ตัวเลข >= 10 หลัก) มากที่สุด
        if self.headers and (self.account_idx is None or self.n_accounts == 0) \
                and not account_override:
            best = None
            for name, idx in self.headers.items():
                cnt = sum(1 for _, v in self.data
                          if len(AccountNormalizer.digits_only(_get(v, idx))) >= 10)
                if cnt and (best is None or cnt > best[0]):
                    best = (cnt, name, idx)
            if best:
                self.account_name, self.account_idx = best[1], best[2]
                self._digits = None
                self.n_accounts = best[0]
                self.note = "ไม่พบคอลัมน์เลขบัญชีตามชื่อ จึงใช้คอลัมน์ '{}' (เดาจากเนื้อหา)".format(
                    best[1])
        if not self.headers:
            self.skip = "ไม่พบหัวตาราง"
        elif not self.data:
            self.skip = "ไม่มีข้อมูล (มีแต่หัวตาราง/ข้อความอื่น)"
        elif self.account_idx is None:
            self.skip = "ไม่พบคอลัมน์เลขบัญชี"
        elif self.n_accounts == 0:
            self.skip = "ไม่มีเลขบัญชีในคอลัมน์ {}".format(self.account_name)

    def col_name(self, name: Optional[str]) -> Optional[str]:
        """ชื่อคอลัมน์ในชีตนี้ที่ตรงกับ name (ตรงตัวก่อน แล้วค่อยเทียบด้วย header_key) หรือ None"""
        if name is None:
            return None
        if name in self.headers:
            return name
        return self.header_keys.get(header_key(name))

    def col(self, name: Optional[str]) -> Optional[int]:
        """index ของคอลัมน์ name ในชีตนี้ (ตรงตัวก่อน แล้วค่อยเทียบด้วย header_key) หรือ None"""
        idx = self.headers.get(name)
        if idx is not None or name is None:
            return idx
        if name not in self._col_cache:
            real = self.header_keys.get(header_key(name))
            self._col_cache[name] = self.headers[real] if real is not None else None
        return self._col_cache[name]

    def account_digits(self):
        """digits_only ของคอลัมน์บัญชีทุกแถวใน data (คำนวณครั้งเดียวแล้วเก็บไว้)"""
        if getattr(self, "_digits", None) is None or self._digits[0] != self.account_idx:
            idx = self.account_idx
            self._digits = (idx, [AccountNormalizer.digits_only(_get(v, idx)) if idx is not None
                                  else "" for _, v in self.data])
        return self._digits[1]

    @property
    def file(self):
        return self.sd.file

    @property
    def sheet(self):
        return self.sd.sheet

    def signature(self):
        return tuple(sorted(d for d in self.account_digits() if d))


def mark_duplicate_units(units, threshold=0.9):
    """ข้ามชีต "ตัวอย่าง" ที่มีข้อมูลซ้ำกับชีตอื่น *ในไฟล์เดียวกัน*
    ซ้ำ = ชุดเลขบัญชีเหมือนกันเป๊ะ  และ  ชื่อคอลัมน์ซ้อนทับกัน >= 90% (ของชีตที่คอลัมน์น้อยกว่า)
    เก็บชีตที่มีคอลัมน์น้อยกว่าไว้ (ชีตตัวอย่างมักมีคอลัมน์เพิ่ม GRP/Case)"""
    clusters = defaultdict(list)
    for u in units:
        if u.skip:
            continue
        sig = u.signature()
        if sig:
            clusters[(u.sd.path, sig)].append(u)
    for cluster in clusters.values():
        if len(cluster) < 2:
            continue
        remaining = sorted(cluster, key=lambda x: (len(x.headers), x.sd.ncols, x.sheet))
        while remaining:
            keeper = remaining.pop(0)
            rest = []
            for u in remaining:
                small = min(len(keeper.headers), len(u.headers)) or 1
                overlap = len(set(keeper.headers) & set(u.headers)) / float(small)
                if overlap >= threshold:
                    u.skip = "ชีตตัวอย่างมีข้อมูลซ้ำกับ {}".format(keeper.sheet)
                    u.dup_of = keeper
                else:
                    rest.append(u)
            remaining = rest


def _split_list(value):
    if value is None:
        return []
    if isinstance(value, str):
        value = value.replace("\n", ",").split(",")
    return [str(x).strip() for x in value if str(x).strip()]


def _normalize_customer_pairs(value: Any) -> List[Tuple[str, str]]:
    """customer_pairs -> [(old, new), ...]  รับ list ของคู่ [OLD, NEW] หรือข้อความหลายบรรทัด"""
    if value is None:
        return []
    if isinstance(value, str):
        return parse_pairs_text(value)[0]
    out = []
    for item in value:
        if not isinstance(item, (list, tuple)) or len(item) != 2:
            raise ValueError("customer_pairs ต้องเป็น [OLD, NEW] ทีละคู่ (เจอ {!r})".format(item))
        out.append((_pair_item_text(item[0]), _pair_item_text(item[1])))
    return out


def normalize_options(options=None):
    """รวมค่า default + ตรวจชนิดข้อมูล -> dict ใหม่ (ไม่แก้ของเดิม)"""
    src = dict(options or {})
    o = OrderedDict((k, (list(v) if isinstance(v, list) else
                         dict(v) if isinstance(v, dict) else v))
                    for k, v in DEFAULT_OPTIONS.items())
    for k in o:
        if k in src:
            o[k] = src[k]

    def as_int(name, val, minimum):
        if val in (None, ""):
            return None
        try:
            n = int(str(val).strip())
        except (TypeError, ValueError):
            raise ValueError("{} ต้องเป็นจำนวนเต็ม (ได้รับ '{}')".format(name, val))
        return n if n >= minimum else None

    o["digits"] = as_int("digits", o["digits"], 1)
    o["header_row"] = as_int("header_row", o["header_row"], 1)
    o["ignore"] = _split_list(o["ignore"])
    o["highlight"] = _split_list(o["highlight"])
    o["old_label"] = str(o["old_label"] or "OLD").strip() or "OLD"
    o["new_label"] = str(o["new_label"] or "NEW").strip() or "NEW"
    for b in ("numeric_equiv", "null_as_empty", "date_equiv", "account_equiv",
              "customer_equiv", "skip_duplicate_sheets",
              "pool_all_sheets"):
        o[b] = bool(o[b])
    o["customer_pairs"] = _normalize_customer_pairs(o["customer_pairs"])
    o["date_column"] = str(o["date_column"] or "").strip() or None
    o["account_columns"] = {str(k): str(v) for k, v in dict(o["account_columns"] or {}).items()
                            if str(v).strip()}
    sheets = _split_list(o["sheets"]) if o["sheets"] else []
    o["sheets"] = sheets or None
    return o


_PAIR_SPLIT_TOKENS = re.compile(r"\s*(?:->|=>|→|,|;|\|)\s*")


def parse_pairs_text(text):
    """แปลงข้อความหลายบรรทัด (วางจาก Excel / ไฟล์ csv) -> (pairs, errors)
    1 บรรทัด = 1 คู่ 'OLD NEW' คั่นด้วย TAB , ; | -> หรือเว้นวรรค
    บรรทัดที่ไม่มีตัวเลขเลย (เช่น หัวตาราง OLD,NEW) ข้ามให้เอง"""
    pairs, errors = [], []
    for lineno, line in enumerate((text or "").replace("﻿", "").splitlines(), start=1):
        raw = line.strip()
        if not raw or raw.startswith("#"):
            continue
        if "\t" in raw:
            tokens = [t.strip() for t in raw.split("\t")]
        elif _PAIR_SPLIT_TOKENS.search(raw):
            tokens = [t.strip() for t in _PAIR_SPLIT_TOKENS.split(raw)]
        else:
            tokens = raw.split()
        tokens = [t.strip().strip("\"'") for t in tokens]
        tokens = [t for t in tokens if t]
        if not any(AccountNormalizer.digits_only(t) for t in tokens):
            continue
        if len(tokens) != 2:
            errors.append("บรรทัด {}: ต้องมี 2 ช่อง (OLD, NEW) แต่เจอ {} ช่อง -> {}".format(
                lineno, len(tokens), raw[:60]))
            continue
        if not all(AccountNormalizer.digits_only(t) for t in tokens):
            errors.append("บรรทัด {}: ช่องใดช่องหนึ่งไม่มีตัวเลขบัญชี -> {}".format(
                lineno, raw[:60]))
            continue
        pairs.append((tokens[0], tokens[1]))
    return pairs, errors


_ACCOUNT_LIST_SPLIT = re.compile(r"[\r\n\t,;]+")


def parse_account_list(text):
    """ข้อความที่ copy จาก Excel (1 คอลัมน์ = 1 บรรทัด ต่อ 1 เลขบัญชี) -> list ของเลขบัญชีตามลำดับ
    ข้ามบรรทัดว่าง และบรรทัดที่ไม่มีตัวเลขเลย (เช่น หัวคอลัมน์) ; ตัดเครื่องหมายคำพูดรอบเลขออก"""
    out = []
    for tok in _ACCOUNT_LIST_SPLIT.split((text or "").replace("\ufeff", "")):
        tok = tok.strip().strip("\"'").strip()
        if tok and AccountNormalizer.digits_only(tok):
            out.append(tok)
    return out


def read_text_file(path):
    with open(path, "rb") as fh:
        data = fh.read()
    for enc in ("utf-8-sig", "cp874", "latin-1"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", "replace")


def load_pairs_file(path):
    return parse_pairs_text(read_text_file(path))


def save_pairs_file(path, pairs):
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("# OLD,NEW\n")
        for a, b in pairs:
            fh.write("{},{}\n".format(a, b))


def dedupe_pairs(pairs, digits=DEFAULT_DIGITS):
    """ตัดคู่ซ้ำ (เทียบจาก key หลัง normalize) และคู่ที่กรอกไม่ครบ
    -> (unique_pairs, จำนวนแถวที่ใช้ได้, จำนวนแถวที่ถูกข้ามเพราะกรอกไม่ครบ)"""
    seen, out = set(), []
    valid_rows = ignored = 0
    for a, b in pairs:
        ka, kb = AccountNormalizer.key(a, digits), AccountNormalizer.key(b, digits)
        if not ka or not kb:
            if str(a or "").strip() or str(b or "").strip():
                ignored += 1
            continue
        valid_rows += 1
        # ซ้ำ = เลขเต็มเหมือนกันทั้งสองฝั่ง (N หลักท้ายตรงกันแต่คนละบัญชี ไม่ถือว่าซ้ำ)
        full = (AccountNormalizer.key(a, 0), AccountNormalizer.key(b, 0))
        if full in seen:
            continue
        seen.add(full)
        out.append((str(a).strip(), str(b).strip()))
    return out, valid_rows, ignored


# ค่าตั้งที่ config จำ (ไม่รวม "sheets" และ "account_columns")
CONFIG_OPTION_KEYS = ("digits", "header_row", "ignore", "highlight", "old_label",
                      "new_label", "numeric_equiv", "null_as_empty", "date_equiv",
                      "account_equiv", "date_column", "skip_duplicate_sheets", "pool_all_sheets",
                      "customer_equiv", "customer_pairs")


def save_config(path, options, pairs):
    """บันทึกคู่บัญชี + ค่าตั้งในหน้าจอ (CONFIG_OPTION_KEYS) เป็น JSON
    ไม่เก็บชีตที่เลือก / คอลัมน์บัญชีรายชีต / path ของไฟล์"""
    o = normalize_options(options)
    data = OrderedDict([("version", 3)])
    for k in CONFIG_OPTION_KEYS:
        data[k] = o[k]
    data["digits"] = o["digits"] or 0
    data["customer_pairs"] = [[a, b] for a, b in o["customer_pairs"]]
    data["pairs"] = [[str(a), str(b)] for a, b in pairs]
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
        fh.write("\n")


def load_config(path):
    """-> (options dict, pairs list)  อ่านเฉพาะคู่บัญชี + CONFIG_OPTION_KEYS
    ถ้า config ไม่มีค่าไหนจะไม่ใส่ key นั้น (หน้าจอคงค่าเดิม) ; sheets/account_columns ถูกเมิน"""
    try:
        with open(path, "r", encoding="utf-8-sig") as fh:
            data = json.load(fh)
    except (OSError, ValueError) as exc:
        raise ValueError("อ่านไฟล์ config ไม่ได้: {}".format(exc))
    if not isinstance(data, dict):
        raise ValueError("ไฟล์ config ต้องเป็น JSON object")
    opts = {k: data[k] for k in CONFIG_OPTION_KEYS if k in data}
    norm = normalize_options(opts)  # ตรวจชนิดข้อมูล
    if "customer_pairs" in opts:
        opts["customer_pairs"] = norm["customer_pairs"]
    pairs = []
    for item in data.get("pairs", []) or []:
        if isinstance(item, (list, tuple)) and len(item) == 2:
            pairs.append((str(item[0]), str(item[1])))
        elif isinstance(item, dict) and "old" in item and "new" in item:
            pairs.append((str(item["old"]), str(item["new"])))
        else:
            raise ValueError("pairs ใน config ต้องเป็น [OLD, NEW] ทีละคู่ (เจอ {!r})".format(item))
    return opts, pairs


def build_pairs(olds, news):
    """จับคู่ตามลำดับ: OLD ตัวที่ i กับ NEW ตัวที่ i  (ฝั่งที่เหลือเกินจะได้คู่ว่าง และถูกข้ามตอนเทียบ)"""
    n = max(len(olds), len(news))
    return [[olds[i] if i < len(olds) else "", news[i] if i < len(news) else ""]
            for i in range(n)]


def swap_pairs(pairs, indices=None):
    rows = range(len(pairs)) if not indices else indices
    for i in rows:
        pairs[i][0], pairs[i][1] = pairs[i][1], pairs[i][0]
    return pairs


def prepare_units(sheets, options=None):
    """SheetData -> Unit (หัวตาราง, คอลัมน์บัญชี, ข้ามชีตซ้ำ/ไม่มีบัญชี)"""
    opts = normalize_options(options)
    units = []
    for sd in sheets:
        if opts["sheets"] and sd.sheet not in opts["sheets"]:
            continue
        units.append(Unit(sd, opts["header_row"], opts["account_columns"].get(sd.sheet)))
    if opts["skip_duplicate_sheets"]:
        mark_duplicate_units(units)
    return units


def _same_full(a, b):
    """เลขเต็มสองตัวเป็นบัญชีเดียวกันไหม (เท่ากัน หรือตัวหนึ่งลงท้ายด้วยอีกตัว เช่น แบบยาว/แบบสั้น)"""
    return a.endswith(b) or b.endswith(a)


def scan_accounts(units, digits=DEFAULT_DIGITS):
    """ไล่หาเลขบัญชีทั้งหมดในหน่วยที่ใช้งานได้ (รวมเลขที่เขียนต่างรูปแบบให้เป็นตัวเดียวกัน)
    บัญชีที่ N หลักท้ายตรงกันแต่เลขเต็มต่างกัน แยกเป็นคนละรายการ
    -> [{'key','display','full','fulls','lens','rows','sheets'}]  เรียงตามลำดับที่พบ
       key = N หลักท้าย (หรือเลขเต็ม ถ้ามีหลายบัญชีที่ N หลักท้ายซ้ำกัน) ไม่ซ้ำกันในรายการ"""
    out = []
    by_short = {}
    by_full = {}  # เลขเต็ม -> รายการ (หาเจอทันทีโดยไม่ต้องไล่ทั้งกลุ่ม)
    keys = {}  # raw -> (key N หลัก, เลขเต็ม) ไม่ต้องคำนวณใหม่ทุกแถว
    key_of = AccountNormalizer.key_from_digits
    for u in units:
        if u.skip:
            continue
        idx, sheet = u.account_idx, u.sheet
        for (_, vals), d in zip(u.data, u.account_digits()):
            if not d:
                continue
            raw = vals[idx] if idx < len(vals) else None
            full = keys.get(raw)
            if full is None:
                full = keys[raw] = key_of(raw, d, 0)
            a = by_full.get(full)
            if a is None:
                k = full[-digits:] if digits else full  # = key_from_digits(raw, d, digits)
                group = by_short.get(k)
                if group is None:
                    group = by_short[k] = []
                else:
                    for e in group:
                        if any(_same_full(full, f) for f in e["fulls"]):
                            a = by_full[full] = e
                            break
            if a is None:
                a = {"key": k, "display": cell_text(raw), "full": full, "fulls": set(),
                     "lens": set(), "rows": 0, "sheets": {}}
                group.append(a)
                out.append(a)
                by_full[full] = a
            a["fulls"].add(full)
            a["lens"].add(len(d))
            a["rows"] += 1
            sh = a["sheets"]
            sh[sheet] = sh.get(sheet, 0) + 1
    for group in by_short.values():
        if len(group) > 1:
            for a in group:
                a["key"] = a["full"]
    return out


class AccountLookup(object):
    """หาบัญชีในรายการของ scan_accounts จากเลขที่ผู้ใช้พิมพ์ (เทียบเลขเต็ม ไม่ใช่แค่ N หลักท้าย)"""

    def __init__(self, accounts, digits=DEFAULT_DIGITS):
        self.digits = digits
        self.by_short = defaultdict(list)
        for a in accounts:
            full = a.get("full") or a["key"]
            self.by_short[full[-digits:] if digits else full].append(a)

    def find(self, text):
        full = AccountNormalizer.key(text, 0)
        if not full:
            return None
        short = full[-self.digits:] if self.digits else full
        for a in self.by_short.get(short, ()):
            if any(_same_full(full, f) for f in a.get("fulls") or (a["key"],)):
                return a
        return None


def suggest_split_by_file(units, digits=DEFAULT_DIGITS):
    """ถ้ามีหลายไฟล์ และเลขบัญชีของไฟล์แรกไม่ซ้ำกับไฟล์อื่นเลย -> เสนอ OLD = ไฟล์แรก, NEW = ไฟล์ที่เหลือ
    คืน (olds, news) เป็นรายการ key ตามลำดับที่พบ หรือ None ถ้าแยกไม่ได้ชัดเจน"""
    per_file = OrderedDict()
    for u in units:
        if u.skip:
            continue
        keys = per_file.setdefault(u.sd.path, OrderedDict())
        for _, vals in u.data:
            raw = _get(vals, u.account_idx)
            if AccountNormalizer.digits_only(raw):
                keys[AccountNormalizer.key(raw, digits)] = True
    if len(per_file) < 2:
        return None
    groups = list(per_file.values())
    olds = list(groups[0])
    news = []
    for g in groups[1:]:
        for k in g:
            if k not in news:
                news.append(k)
    if not olds or not news or set(olds) & set(news):
        return None
    return olds, news


def _row_date(units, ref, column):
    ui, ri = ref
    u = units[ui]
    return parse_date_text(_get(u.data[ri][1], u.col(column)))


def _resolve_column(name: Optional[str], common: Sequence[str]) -> Optional[str]:
    """ชื่อใน common ที่ตรงกับ name (ตรงตัวก่อน แล้วค่อยเทียบด้วย header_key) หรือ None"""
    if not name:
        return None
    if name in common:
        return name
    key = header_key(name)
    return next((c for c in common if header_key(c) == key), None)


def _pick_date_column(units, common, row_lists, forced=None):
    """เลือกคอลัมน์วันที่ที่ใช้แยกแถวของบัญชีเดียวกัน (เมื่อบัญชีหนึ่งมีหลายแถว)
    ต้องเป็นวันที่ในเกือบทุกแถว, ไม่ซ้ำกันภายในบัญชีเดียวกัน, และมีวันที่ตรงกันระหว่าง OLD/NEW มากที่สุด"""
    if forced:
        return _resolve_column(forced, common)
    if not any(len(left) > 1 or len(right) > 1 for left, right in row_lists):
        return None
    best, best_rank = None, None
    for idx, col in enumerate(common):
        if col.strip().upper() in EXCLUDED_COLUMNS:
            continue
        overlap, total, filled, distinct = 0, 0, 0, True
        for left, right in row_lists:
            sides = []
            for refs in (left, right):
                dates = [_row_date(units, ref, col) for ref in refs]
                total += len(dates)
                found = [d for d in dates if d]
                filled += len(found)
                if len(found) != len(set(found)):
                    distinct = False
                sides.append(set(found))
            overlap += len(sides[0] & sides[1])
        if not distinct or not total or filled < 0.9 * total or not overlap:
            continue
        rank = (overlap, bool(re.search(r"DT|DATE|TIME", col.upper())), -idx)
        if best_rank is None or rank > best_rank:
            best, best_rank = col, rank
    return best


_MAX_SIMILAR_CELLS = 250000  # กลุ่มที่ใหญ่กว่านี้ (แถว OLD x แถว NEW) จับตามลำดับแทน กันช้า


def _pair_by_order_or_similarity(left, right, similar=None):
    """จับคู่แถวที่ไม่มีวันที่/suffix ช่วย
    ถ้ามีฝั่งไหนเกิน 1 แถว และมี similar(old_ref, new_ref) -> คะแนน : จับคู่ที่ค่าตรงกันมากที่สุดก่อน
    (เสมอกันเลือกคู่ที่ลำดับใกล้กัน) ; ไม่งั้นจับตามลำดับแถวเหมือนเดิม"""
    n = min(len(left), len(right))
    if (similar is None or n == 0 or (len(left) < 2 and len(right) < 2)
            or len(left) * len(right) > _MAX_SIMILAR_CELLS):
        return ([(left[i], right[i], "order") for i in range(n)], left[n:], right[n:])
    cand = sorted(((-similar(left[i], right[j]), abs(i - j), i, j)
                   for i in range(len(left)) for j in range(len(right))))
    used_l, used_r, out = set(), set(), []
    for _neg, _dist, i, j in cand:
        if i in used_l or j in used_r:
            continue
        used_l.add(i)
        used_r.add(j)
        out.append((i, j))
        if len(out) == n:
            break
    out.sort()
    return ([(left[i], right[j], "similar") for i, j in out],
            [left[i] for i in range(len(left)) if i not in used_l],
            [right[j] for j in range(len(right)) if j not in used_r])


def _align_rows(units, left, right, column, similar=None):
    """จับแถวฝั่ง OLD กับ NEW ด้วยวันที่ของ column ก่อน ; แถวที่เหลือจับตามความเหมือนของข้อมูล
    (หรือตามลำดับ ถ้าไม่มี similar)
    คืน ([(old_ref, new_ref, 'date'|'similar'|'order')], old_ref ที่ไม่มีคู่, new_ref ที่ไม่มีคู่)"""
    if not column:
        return _pair_by_order_or_similarity(left, right, similar)
    dl = [_row_date(units, ref, column) for ref in left]
    used, by_date, rest_r = set(), [], []
    for j, ref in enumerate(right):
        d = _row_date(units, ref, column)
        hit = next((i for i, x in enumerate(dl) if d and x == d and i not in used), None)
        if hit is None:
            rest_r.append(j)
        else:
            used.add(hit)
            by_date.append((hit, j))
    by_date.sort()
    rest_l = [i for i in range(len(left)) if i not in used]
    out = [(left[i], right[j], "date") for i, j in by_date]
    more, lo, ro = _pair_by_order_or_similarity([left[i] for i in rest_l],
                                                [right[j] for j in rest_r], similar)
    return out + more, lo, ro


_SUFFIX_RE = re.compile(r"^\s*\d{12,}\s*([A-Za-z][A-Za-z0-9_]*)\s*$")


def _row_suffix(units, ref, column):
    """ส่วนต่อท้ายที่เป็นตัวอักษรของเลขยาว เช่น 16826680099968070064273000PRI01 -> PRI01"""
    ui, ri = ref
    v = _get(units[ui].data[ri][1], units[ui].col(column))
    m = _SUFFIX_RE.match(v) if isinstance(v, str) else None
    return m.group(1).upper() if m else None


def _pick_suffix_column(units, common, row_lists, forced=None):
    """เลือกคอลัมน์ที่มี suffix (PRI01/POT01) ใช้แยกแถวของบัญชีเดียวกัน
    ต้องมี suffix เกือบทุกแถว, ไม่ซ้ำกันภายในบัญชี/ฝั่งเดียวกัน, และตรงกันระหว่าง OLD/NEW"""
    if forced:
        return _resolve_column(forced, common)
    if not any(len(left) > 1 or len(right) > 1 for left, right in row_lists):
        return None
    best, best_rank = None, None
    for idx, col in enumerate(common):
        if col.strip().upper() in EXCLUDED_COLUMNS:
            continue
        overlap, total, filled, distinct = 0, 0, 0, True
        for left, right in row_lists:
            if len(left) < 2 and len(right) < 2:
                continue
            sides = []
            for refs in (left, right):
                sfx = [_row_suffix(units, ref, col) for ref in refs]
                total += len(sfx)
                found = [s for s in sfx if s]
                filled += len(found)
                if len(found) != len(set(found)):
                    distinct = False
                sides.append(set(found))
            overlap += len(sides[0] & sides[1])
        if not distinct or not total or filled < 0.9 * total or not overlap:
            continue
        rank = (overlap, -idx)
        if best_rank is None or rank > best_rank:
            best, best_rank = col, rank
    return best


def _align_by_suffix(units, left, right, suffix_col, date_col, similar=None):
    """จับแถวที่ suffix ตรงกันก่อน (PRI01<->PRI01) ที่เหลือใช้วันที่/ความเหมือน/ลำดับ"""
    if not suffix_col or (len(left) < 2 and len(right) < 2):
        return _align_rows(units, left, right, date_col, similar)
    rs = [_row_suffix(units, ref, suffix_col) for ref in right]
    used, out = set(), []
    for lref in left:
        s = _row_suffix(units, lref, suffix_col)
        hit = next((j for j, x in enumerate(rs) if s and x == s and j not in used), None)
        if hit is not None:
            used.add(hit)
            out.append((lref, right[hit], "suffix"))
    matched_l = {m[0] for m in out}
    rest_l = [r for r in left if r not in matched_l]
    rest_r = [r for j, r in enumerate(right) if j not in used]
    more, lo, ro = _align_rows(units, rest_l, rest_r, date_col, similar)
    return out + more, lo, ro


def _same_account_pair(acc_old, acc_new):
    """คู่นี้เป็นบัญชีเดียวกันทั้งสองฝั่งไหม (เลขเต็มเหมือนกัน -> แยก OLD/NEW ตามไฟล์/ชีต)"""
    return AccountNormalizer.key(acc_old, 0) == AccountNormalizer.key(acc_new, 0)


def _align_group(units, keyed, uniq, opts):
    """จับแถว OLD/NEW ของทุกคู่บัญชีในกลุ่มชีตเดียวกัน (ใช้ร่วมกันทั้งตอนเทียบจริงและหน้าตรวจคู่)
    -> dict: common, union, excluded, ignored, compare_cols, col_idx, swap, date_col, suffix_col,
             row_lists [(left, right)], aligned [(matched, left_over, right_over)]  ต่อคู่
    คอลัมน์ร่วม = ชื่อที่ header_key ตรงกันในทุก unit (ชื่อที่ใช้ = ชื่อใน unit แรก)
    col_idx[ui][j] = index ของ compare_cols[j] ใน unit ui (คิดครั้งเดียว ไม่ต้องหาชื่อทุกเซลล์)"""
    digits = opts["digits"]

    common = [c for c in units[0].headers
              if all(header_key(c) in u.header_keys for u in units)]
    union = _header_union(units)
    ignore = [p.lower() for p in opts["ignore"]]
    excluded = [c for c in common if c.strip().upper() in EXCLUDED_COLUMNS]
    ignored = [c for c in common if c not in excluded and any(p in c.lower() for p in ignore)]
    compare_cols = [c for c in common if c not in excluded and c not in ignored]
    col_idx = [[u.col(c) for c in compare_cols] for u in units]

    index = defaultdict(list)
    row_digits = {}
    for ui, u in enumerate(units):
        for ri, ((_, vals), d) in enumerate(zip(u.data, u.account_digits())):
            if not d:
                continue
            raw = _get(vals, u.account_idx)
            k = AccountNormalizer.key_from_digits(raw, d, digits)
            if k:
                index[k].append((ui, ri))
                row_digits[(ui, ri)] = AccountNormalizer.key_from_digits(raw, d, 0)

    def same_account(refs, account):
        """ตัดแถวที่ N หลักท้ายบังเอิญตรงแต่เป็นคนละบัญชี (เทียบเลขเต็มแบบลงท้ายด้วยกัน)"""
        want = AccountNormalizer.key(account, 0)
        if not want:
            return refs
        return [r for r in refs
                if row_digits[r].endswith(want) or want.endswith(row_digits[r])]

    swap = _make_value_swap(uniq, opts)
    canon_cache = {}

    def canon_row(ref, is_old):
        """ค่าทุกคอลัมน์ที่เทียบ แปลงเป็นรูปมาตรฐาน (ตัวเลข/วันที่/เลขบัญชี) ไว้ใช้จัดอันดับความเหมือน"""
        row = canon_cache.get((ref, is_old))
        if row is None:
            ui, ri = ref
            vals = units[ui].data[ri][1]
            sw = swap if is_old else None
            row = canon_cache[(ref, is_old)] = tuple(
                _canonical_cell(_get(vals, i), opts, sw) for i in col_idx[ui])
        return row

    def similar(ref_old, ref_new):
        new = canon_row(ref_new, False)
        same = map(operator.eq, canon_row(ref_old, False), new)
        if swap is None:
            return sum(same)
        # values_equal ถือว่าเท่ากันถ้าตรงกันแบบไม่แทนเลขบัญชี หรือหลังแทนเลขบัญชี
        return sum(map(operator.or_, same, map(operator.eq, canon_row(ref_old, True), new)))

    pinned = opts.get("pinned_rows") or {}
    rowmap = {}
    if pinned:
        for ui, u in enumerate(units):
            for ri, (xr, _) in enumerate(u.data):
                rowmap[(u.sd.path, u.sheet, xr)] = (ui, ri)

    manual = {}
    row_lists = []
    for pi, (ka, kb) in enumerate(keyed):
        if pi in pinned:  # ผู้ใช้จับคู่แถวเองจากหน้าตรวจคู่บัญชี: [(old_rowid|None, new_rowid|None)]
            left, right, matched_m, lo_m, ro_m = [], [], [], [], []
            for o, n in pinned[pi]:
                a = rowmap.get(tuple(o)) if o else None
                b = rowmap.get(tuple(n)) if n else None
                if a:
                    left.append(a)
                if b:
                    right.append(b)
                if a and b:
                    matched_m.append((a, b, "manual"))
                elif a and not n:
                    lo_m.append(a)
                elif b and not o:
                    ro_m.append(b)
            manual[pi] = (matched_m, lo_m, ro_m)
            row_lists.append((left, right))
            continue
        acc_old, acc_new = uniq[pi]
        if _same_account_pair(acc_old, acc_new):
            # เลขบัญชีเดียวกันทั้งสองฝั่ง -> ไฟล์/ชีตแรกที่พบ = OLD, ที่เหลือ = NEW
            both = same_account(index.get(ka, []), acc_old)
            order = []
            for ui, _ in both:
                if ui not in order:
                    order.append(ui)
            if len(order) < 2:
                left, right = [], []
            else:
                left = [x for x in both if x[0] == order[0]]
                right = [x for x in both if x[0] != order[0]]
        else:
            left = same_account(index.get(ka, []), acc_old)
            right = same_account(index.get(kb, []), acc_new)
        row_lists.append((left, right))

    date_col = _pick_date_column(units, common, row_lists, opts.get("date_column"))
    suffix_col = _pick_suffix_column(units, common, row_lists, opts.get("suffix_column"))
    aligned = []
    for pi, (left, right) in enumerate(row_lists):
        if pi in manual:
            aligned.append(manual[pi])
        else:
            aligned.append(_align_by_suffix(units, left, right, suffix_col, date_col, similar))
    return {"common": common, "union": union, "excluded": excluded, "ignored": ignored,
            "compare_cols": compare_cols, "col_idx": col_idx, "swap": swap, "date_col": date_col,
            "suffix_col": suffix_col, "row_lists": row_lists, "aligned": aligned}


def _unit_label(u: "Unit") -> str:
    return "{} | {}".format(u.file, u.sheet)


def _header_union(units: Sequence["Unit"]) -> "OrderedDict[str, str]":
    """header_key -> ชื่อแสดง (ชื่อตัวแรกที่พบ เรียงตาม unit แรกก่อน) ของทุกคอลัมน์ในกลุ่ม"""
    union = OrderedDict()
    for u in units:
        for c in u.headers:
            union.setdefault(header_key(c), c)
    return union


def _column_mismatches(units: Sequence["Unit"],
                       union: Optional[Mapping[str, str]] = None) -> List[Dict[str, Any]]:
    """คอลัมน์ที่ไม่มีครบทุก unit ในกลุ่ม (จึงไม่ได้เทียบ)
    -> [{"column", "present_in": ["<file> | <sheet>"], "missing_in": [...]}] ตามลำดับใน union"""
    if union is None:
        union = _header_union(units)
    out = []
    for key, name in union.items():
        present = [u for u in units if key in u.header_keys]
        if len(present) == len(units):
            continue
        out.append({"column": name,
                    "present_in": [_unit_label(u) for u in present],
                    "missing_in": [_unit_label(u) for u in units if key not in u.header_keys]})
    return out


def _dup_header_details(units: Sequence["Unit"]) -> List[Dict[str, Any]]:
    """หัวคอลัมน์ซ้ำ (header_key เท่ากัน) ที่ถูกข้าม
    -> [{"column": ชื่อตัวแรก, "file", "sheet", "skipped_letters": ["G", ...]}]"""
    return [{"column": name, "file": u.file, "sheet": u.sheet,
             "skipped_letters": [get_column_letter(i + 1) for i in idxs]}
            for u in units for name, idxs in u.dup_skipped.items()]


NO_COMMON_FLAG = "_no_common_columns"   # key ชั่วคราวใน stats (analyze เอาออกก่อนคืนผล)
REASON_NO_COMMON = "พบทั้งสองฝั่งแต่ชีตไม่มีคอลัมน์ร่วมที่เทียบได้"


def _compare_group(name, units, keyed, uniq, opts, stats):
    g = _align_group(units, keyed, uniq, opts)
    union, excluded, ignored = g["union"], g["excluded"], g["ignored"]
    compare_cols, col_idx, swap = g["compare_cols"], g["col_idx"], g["swap"]
    date_col, suffix_col, row_lists = g["date_col"], g["suffix_col"], g["row_lists"]
    pairs_out, unpaired = [], []
    for pi, ((left, right), (acc_old, acc_new)) in enumerate(zip(row_lists, uniq)):
        if left:
            stats[pi]["old_found"] = True
            stats[pi]["old_rows"] += len(left)
        if right:
            stats[pi]["new_found"] = True
            stats[pi]["new_rows"] += len(right)
        matched, left_over, right_over = g["aligned"][pi]
        if matched and not compare_cols:
            # ไม่มีคอลัมน์ร่วม: ไม่ได้เทียบจริง จึงไม่นับว่าจับคู่แล้ว (analyze ใส่เหตุผลให้)
            stats[pi][NO_COMMON_FLAG] = True
            matched = []
        for (uo, ro), (un, rn), how in matched:
            u_old, u_new = units[uo], units[un]
            xr_old, v_old = u_old.data[ro]
            xr_new, v_new = u_new.data[rn]
            changes = []
            for cname, io, inew in zip(compare_cols, col_idx[uo], col_idx[un]):
                vo = _get(v_old, io)
                vn = _get(v_new, inew)
                if not values_equal(vo, vn, opts["numeric_equiv"], opts["null_as_empty"],
                                    opts["date_equiv"], swap):
                    changes.append({"column": cname, "old": vo, "new": vn})
            item = {
                "pair_index": pi, "old_account": acc_old, "new_account": acc_new,
                "old_row": xr_old, "new_row": xr_new,
                "old_file": u_old.file, "new_file": u_new.file,
                "changes": changes, "date_column": date_col, "match_by": how,
            }
            if date_col:
                item["old_date"] = _get(v_old, u_old.col(date_col))
                item["new_date"] = _get(v_new, u_new.col(date_col))
            pairs_out.append(item)
            stats[pi]["matched"] += 1

        for side, rows, acc in (("OLD", left_over, acc_old), ("NEW", right_over, acc_new)):
            for ui, ri in rows:
                unpaired.append({"side": side, "account": acc,
                                 "file": units[ui].file, "row": units[ui].data[ri][0]})

    diff_pairs = sum(1 for p in pairs_out if p["changes"])
    mismatches = _column_mismatches(units, union)
    acct_cols = OrderedDict()
    for u in units:
        acct_cols.setdefault(u.account_name, []).append(u.file)
    res = {
        "sheet_name": name,
        "files": [u.file for u in units],
        "account_column": (list(acct_cols)[0] if len(acct_cols) == 1 else
                           "; ".join("{}: {}".format(", ".join(fs), c)
                                     for c, fs in acct_cols.items())),
        "header_rows": {u.file: u.header_row for u in units},
        "total_rows": sum(u.n_accounts for u in units),
        "compared_columns": compare_cols,
        "excluded_columns": excluded,
        "ignored_columns": ignored,
        "not_common_columns": len(mismatches),
        "column_mismatches": mismatches,
        "dup_headers": sorted({c for u in units for c in u.dup_headers}),
        "dup_header_details": _dup_header_details(units),
        "headerless": sorted({c for u in units for c in u.headerless},
                             key=lambda x: (len(x), x)),
        "notes": [u.note for u in units if u.note],
        "pairs": pairs_out,
        "unpaired": unpaired,
        "date_column": date_col,
        "suffix_column": suffix_col,
        "difference_pairs": diff_pairs,
        "skipped": None,
    }
    if not compare_cols:
        res["skipped"] = "ไม่มีคอลัมน์ร่วมที่เทียบได้ (ชื่อคอลัมน์ไม่ตรงกันเลย)"
    return res


def _group_entries(units, opts):
    """แบ่งหน่วยเป็นกลุ่มที่เทียบกัน (แยกทีละไฟล์ แล้วตามชื่อชีต หรือรวมทุกชีตถ้า pool_all_sheets)
    -> [("group", ชื่อกลุ่ม, [Unit]) | ("skip", Unit)]"""
    multi_file = len({u.sd.path for u in units}) > 1
    by_file = OrderedDict()
    for u in units:
        by_file.setdefault(u.sd.path, []).append(u)
    entries = []
    for fpath, fus in by_file.items():
        fname = os.path.basename(fpath)
        if opts["pool_all_sheets"]:
            active = [u for u in fus if not u.skip]
            if active:
                label = "(ทุกชีตที่เลือก)"
                entries.append(("group", "{} | {}".format(fname, label) if multi_file else label,
                                active))
            entries.extend(("skip", u) for u in fus if u.skip)
        else:
            by_name = OrderedDict()
            for u in fus:
                by_name.setdefault(u.sheet, []).append(u)
            for name, us in by_name.items():
                active = [u for u in us if not u.skip]
                if active:
                    entries.append(("group", "{} | {}".format(fname, name) if multi_file else name,
                                    active))
                entries.extend(("skip", u) for u in us if u.skip)
    return entries


def analyze(sheets, pairs, options=None, progress=None):
    """เทียบทั้งหมด
    sheets  : [SheetData] ที่ผู้ใช้เลือกมา (จากไฟล์เดียวหรือหลายไฟล์)
    pairs   : [(เลขบัญชี OLD, เลขบัญชี NEW), ...]  ผู้ใช้กรอกเอง
    options : ดู DEFAULT_OPTIONS
    คืน dict ผลลัพธ์ (ใช้กับ ReportWriter.write / format_summary)"""
    opts = normalize_options(options)
    digits = opts["digits"]
    uniq, valid_rows, ignored = dedupe_pairs(pairs or [], digits)
    if not uniq:
        raise ValueError(MSG_NO_PAIRS)
    cust = (CustomerSwap(opts["customer_pairs"])
            if opts["customer_equiv"] and opts["customer_pairs"] else None)
    units = prepare_units(sheets, opts)
    if not units:
        raise ValueError("ไม่มีชีตให้เทียบ - กรุณาแนบไฟล์ Excel และเลือกชีตอย่างน้อย 1 ชีต")
    keyed = [(AccountNormalizer.key(a, digits), AccountNormalizer.key(b, digits))
             for a, b in uniq]
    stats = [{"old_found": False, "new_found": False, "old_rows": 0, "new_rows": 0,
              "matched": 0} for _ in uniq]

    multi_file = len({u.sd.path for u in units}) > 1

    entries = _group_entries(units, opts)
    sheet_results = []
    for n, entry in enumerate(entries):
        if progress:
            progress(0.1 + 0.8 * n / max(1, len(entries)),
                     "กำลังเทียบ {}".format(entry[1] if entry[0] == "group" else entry[1].sheet))
        if entry[0] == "skip":
            u = entry[1]
            sheet_results.append({
                "sheet_name": u.sheet, "files": [u.file], "account_column": u.account_name,
                "total_rows": 0, "compared_columns": [], "excluded_columns": [],
                "ignored_columns": [], "not_common_columns": 0, "dup_headers": [],
                "column_mismatches": [], "dup_header_details": [],
                "headerless": [], "notes": [], "pairs": [], "unpaired": [], "difference_pairs": 0,
                "date_column": None,
                "skipped": ("[{}] {}".format(u.file, u.skip) if multi_file else u.skip),
            })
        else:
            sheet_results.append(_compare_group(entry[1], entry[2], keyed, uniq, opts, stats))

    pair_stats = []
    for (a, b), st in zip(uniq, stats):
        no_common = st.pop(NO_COMMON_FLAG, False)
        item = {"old": a, "new": b}
        item.update(st)
        if st["matched"] == 0:
            if no_common:
                item["reason"] = REASON_NO_COMMON
            elif not st["old_found"] and not st["new_found"]:
                item["reason"] = "ไม่พบเลขบัญชีทั้งสองฝั่งในชีตที่เลือก"
            elif not st["old_found"]:
                item["reason"] = "ไม่พบเลขบัญชีฝั่ง OLD"
            elif not st["new_found"]:
                item["reason"] = "ไม่พบเลขบัญชีฝั่ง NEW"
            else:
                item["reason"] = "พบทั้งสองฝั่งแต่อยู่คนละชีต (จับคู่เฉพาะชีตชื่อเดียวกัน)"
        pair_stats.append(item)

    paths = []
    for sd in sheets:
        if sd.path not in paths:
            paths.append(sd.path)
    result = {
        "files": paths,
        "options": opts,
        "digits": digits,
        "pairs": uniq,
        "pair_rows": valid_rows,
        "ignored_pairs": ignored,
        "customer_pairs": cust.used if cust else [],
        "customer_pair_warnings": cust.warnings if cust else [],
        "pair_stats": pair_stats,
        "pairs_not_found": [p for p in pair_stats if p["matched"] == 0],
        "sheets": sheet_results,
        "total_pairs": sum(len(s["pairs"]) for s in sheet_results),
        "total_differences": sum(s["difference_pairs"] for s in sheet_results),
        "generated": datetime.datetime.now(),
    }
    if progress:
        progress(0.9, "เทียบเสร็จ")
    return result


def preview_pairs(sheets, pairs, options=None):
    """หาแถวที่เจอของแต่ละคู่บัญชี เพื่อให้ผู้ใช้ตรวจก่อนเทียบจริง
    -> [{'old','new','old_hits','new_hits'}]  hit = {file, sheet, row, values{หัวคอลัมน์: ค่า}}"""
    opts = normalize_options(options)
    digits = opts["digits"]
    uniq, _, _ = dedupe_pairs(pairs or [], digits)
    if not uniq:
        raise ValueError(MSG_NO_PAIRS)
    keyed = [(AccountNormalizer.key(a, digits), AccountNormalizer.key(b, digits))
             for a, b in uniq]
    opts = dict(opts, pinned_rows={})
    out = [{"old": a, "new": b, "old_hits": [], "new_hits": []} for a, b in uniq]

    def hit(units, ref):
        u = units[ref[0]]
        xr, vals = u.data[ref[1]]
        return {"file": u.file, "sheet": u.sheet, "row": xr, "path": u.sd.path,
                "account_col": u.account_name,
                "values": OrderedDict((c, _get(vals, i)) for c, i in u.headers.items())}

    for entry in _group_entries(prepare_units(sheets, opts), opts):
        if entry[0] != "group":
            continue
        units = entry[2]
        g = _align_group(units, keyed, uniq, opts)
        for pi, (matched, left_over, right_over) in enumerate(g["aligned"]):
            # เรียงให้แถวที่จับคู่กันอยู่ลำดับเดียวกัน (หน้าตรวจคู่จับแถว k <-> k)
            # แถวที่ไม่มีคู่มีได้ฝั่งเดียว จึงต่อท้ายได้เลย
            out[pi]["old_hits"].extend(hit(units, m[0]) for m in matched)
            out[pi]["new_hits"].extend(hit(units, m[1]) for m in matched)
            out[pi]["old_hits"].extend(hit(units, r) for r in left_over)
            out[pi]["new_hits"].extend(hit(units, r) for r in right_over)
    return out


def diff_field_counts(result):
    """รวม Field ที่ต่างกัน -> [(ชื่อ field, จำนวนคู่บัญชีที่ต่าง), ...] เรียงมาก->น้อย
    (ถ้า field เดียวกันต่างหลายคู่ จะนับรวมเป็นจำนวนที่ซ้ำกัน)"""
    counts = OrderedDict()
    sheets_of = OrderedDict()
    for s in result["sheets"]:
        for p in s.get("pairs", []):
            for ch in p["changes"]:
                c = ch["column"]
                counts[c] = counts.get(c, 0) + 1
                lst = sheets_of.setdefault(c, [])
                if s["sheet_name"] not in lst:
                    lst.append(s["sheet_name"])
    return [(c, n, sheets_of[c]) for c, n in
            sorted(counts.items(), key=lambda kv: -kv[1])]


def diff_field_details(result):
    """Field ที่ต่างกัน -> [(ชื่อ field, [(ชื่อชีต, pair), ...]), ...] เรียงตามจำนวนคู่ มาก->น้อย"""
    occ = OrderedDict()
    for s in result["sheets"]:
        for p in s.get("pairs", []):
            for ch in p["changes"]:
                occ.setdefault(ch["column"], []).append((s["sheet_name"], p))
    return sorted(occ.items(), key=lambda kv: -len(kv[1]))


COLUMN_MISMATCH_KIND = "ไม่มีครบทุกไฟล์/ชีต"
DUP_HEADER_KIND = "ชื่อหัวซ้ำ (ข้าม)"
MAX_COLUMN_WARNINGS = 20  # format_summary แสดงคำเตือนคอลัมน์ไม่เกินเท่านี้ต่อชีต


def column_warning_lines(sheet: Mapping[str, Any]) -> List[str]:
    """บรรทัด WARNING: ของคอลัมน์ที่ไม่ได้เทียบ / หัวซ้ำที่ถูกข้าม
    (ส่วนหัวของชีตในรายงานรายละเอียด)"""
    out = ["WARNING: Column not compared (not in every file/sheet): {}  | present in: {}"
           "  | missing in: {}".format(m["column"], ", ".join(m["present_in"]),
                                       ", ".join(m["missing_in"]))
           for m in sheet.get("column_mismatches") or []]
    out += ["WARNING: Duplicate column name (only first used): {} in {} | {}"
            "  | skipped column(s): {}".format(d["column"], d["file"], d["sheet"],
                                               ", ".join(d["skipped_letters"]))
            for d in sheet.get("dup_header_details") or []]
    return out


def column_warning_rows(result: Mapping[str, Any]) -> List[List[str]]:
    """แถวของตาราง "คำเตือนคอลัมน์" ในชีต Summary:
    [Table, ประเภท, Column, มีใน, ไม่มีใน / คอลัมน์ที่ข้าม]  (ต่อชีต: mismatch ก่อน แล้วหัวซ้ำ)"""
    rows = []
    for s in result["sheets"]:
        for m in s.get("column_mismatches") or []:
            rows.append([s["sheet_name"], COLUMN_MISMATCH_KIND, m["column"],
                         ", ".join(m["present_in"]), ", ".join(m["missing_in"])])
        for d in s.get("dup_header_details") or []:
            rows.append([s["sheet_name"], DUP_HEADER_KIND, d["column"],
                         "{} | {}".format(d["file"], d["sheet"]),
                         ", ".join(d["skipped_letters"])])
    return rows


def _column_warning_texts(result: Mapping[str, Any]) -> List[str]:
    """บรรทัด [!] คำเตือนคอลัมน์สำหรับ format_summary (ไม่เกิน MAX_COLUMN_WARNINGS ต่อชีต)"""
    out = []
    for s in result["sheets"]:
        sn = s["sheet_name"]
        items = ["[!] {}: คอลัมน์ '{}' ไม่ได้เทียบ (ไม่มีใน: {})".format(
            sn, m["column"], ", ".join(m["missing_in"]))
            for m in s.get("column_mismatches") or []]
        items += ["[!] {}: หัวคอลัมน์ '{}' ซ้ำใน {} | {} ข้ามคอลัมน์ {}".format(
            sn, d["column"], d["file"], d["sheet"], ", ".join(d["skipped_letters"]))
            for d in s.get("dup_header_details") or []]
        out += items[:MAX_COLUMN_WARNINGS]
        if len(items) > MAX_COLUMN_WARNINGS:
            out.append("[!] {}: ... อีก {} รายการ".format(sn, len(items) - MAX_COLUMN_WARNINGS))
    return out


def format_summary(result, report_path=None):
    """ข้อความสรุปผล (ใช้ทั้งใน CLI และ GUI)"""
    o = result["options"]
    rule = "{} หลักท้าย".format(result["digits"]) if result["digits"] else "เลขเต็ม"
    L = []
    L.append("ไฟล์        : {}".format(", ".join(os.path.basename(f) for f in result["files"])))
    L.append("คู่บัญชี     : {} คู่ (จาก {} แถวที่กรอก)   key = {}".format(
        len(result["pairs"]), result["pair_rows"], rule))
    L.append("เทียบ        : {}  vs  {}".format(o["old_label"], o["new_label"]))
    L.append("")
    L.append("{:<30}{:>6}{:>7}{:>7}{:>9}".format("ชีต", "แถว", "คู่", "ต่าง", "คอลัมน์"))
    L.append("-" * 59)
    for s in result["sheets"]:
        if s["skipped"]:
            L.append("{:<30}  ข้าม - {}".format(s["sheet_name"][:30], s["skipped"]))
        else:
            L.append("{:<30}{:>6}{:>7}{:>7}{:>9}".format(
                s["sheet_name"][:30], s["total_rows"], len(s["pairs"]),
                s["difference_pairs"], len(s["compared_columns"])))
    L.append("-" * 59)
    L.append("{:<30}{:>6}{:>7}{:>7}".format(
        "รวม", sum(s["total_rows"] for s in result["sheets"] if not s["skipped"]),
        result["total_pairs"], result["total_differences"]))
    fields = diff_field_counts(result)
    L.append("")
    if fields:
        L.append("Field ที่ต่างกัน ({} field):".format(len(fields)))
        for name, cnt, shs in fields:
            L.append("    {}  ({} {})  ชีต: {}".format(
                name, cnt, "คู่ (ซ้ำ)" if cnt > 1 else "คู่", ", ".join(shs)))
    else:
        L.append("Field ที่ต่างกัน: ไม่มี")
    col_warnings = _column_warning_texts(result)
    if col_warnings:
        L.append("")
        L.extend(col_warnings)
    if result["ignored_pairs"]:
        L.append("")
        L.append("[!] ข้าม {} แถวที่กรอกไม่ครบ".format(result["ignored_pairs"]))
    cust_warnings = result.get("customer_pair_warnings") or []
    if cust_warnings:
        L.append("")
        L.extend("[!] {}".format(w) for w in cust_warnings)
    if result["pairs_not_found"]:
        L.append("")
        L.append("[!] คู่ที่ไม่ได้จับคู่เลย {} คู่:".format(len(result["pairs_not_found"])))
        for p in result["pairs_not_found"][:20]:
            L.append("    {} -> {}   ({})".format(p["old"], p["new"], p["reason"]))
        if len(result["pairs_not_found"]) > 20:
            L.append("    ... อีก {} คู่".format(len(result["pairs_not_found"]) - 20))
    if report_path:
        L.append("")
        L.append("รายงาน : {}".format(report_path))
    return "\n".join(L)


class ReportWriter(object):
    HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    KEY_FILL = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    ROW_FILL = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    DIFF_FILL = PatternFill(start_color="FFE6E6", end_color="FFE6E6", fill_type="solid")
    HL_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    HEADER_FONT = Font(color="FFFFFF", bold=True)
    BOLD = Font(bold=True)
    HL_FONT = Font(bold=True, color="E67E22")

    CENTER = Alignment(horizontal="center", vertical="center")
    BORDER = Border(left=Side(style="thin"), right=Side(style="thin"),
                    top=Side(style="thin"), bottom=Side(style="thin"))

    @classmethod
    def build_path(cls, files, out_dir=None):
        files = [files] if isinstance(files, str) else list(files)
        first = files[0] if files else "report"
        base = os.path.splitext(os.path.basename(first))[0]
        if len(files) > 1:
            base = "{}_+{}files".format(base, len(files) - 1)
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        folder = out_dir or os.path.dirname(os.path.abspath(first))
        os.makedirs(folder, exist_ok=True)
        return os.path.join(folder, "{}_account_compare_report_{}.xlsx".format(base, stamp))

    @staticmethod
    def side_title(role, label):
        return role if label.strip().upper() == role else "{} ({})".format(role, label)

    @classmethod
    def write(cls, result, out_path, highlight=None):
        o = result["options"]
        highlight = [p.strip().lower() for p in (highlight if highlight is not None
                                                 else o["highlight"]) if p.strip()]
        old_side = cls.side_title("OLD", o["old_label"])
        new_side = cls.side_title("NEW", o["new_label"])
        rule = "last {} digits".format(result["digits"]) if result["digits"] else "full value"
        file_names = [os.path.basename(f) for f in result["files"]]

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Account Comparison Report"

        field_rows = {}  # (id(pair), field) -> แถวในชีตรายงาน ใช้ทำลิงก์จากชีต Summary
        r = 1
        ws.merge_cells("A{}:E{}".format(r, r))
        c = ws.cell(r, 1, "Account Comparison Report: {}".format(", ".join(file_names)))
        c.font = cls.BOLD
        c.alignment = cls.CENTER
        r += 2

        for sheet in result["sheets"]:
            if sheet["skipped"]:
                ws.merge_cells("A{}:E{}".format(r, r))
                ws.cell(r, 1, "Sheet: {}  (ข้าม - {})".format(
                    sheet["sheet_name"], sheet["skipped"])).font = cls.BOLD
                r += 2
                warnings = column_warning_lines(sheet)
                for line in warnings:
                    ws.cell(r, 1, line)
                    r += 1
                if warnings:
                    r += 1
                continue

            cols = sheet["compared_columns"]
            ws.merge_cells("A{}:E{}".format(r, r))
            ws.cell(r, 1, "Sheet: {}".format(sheet["sheet_name"])).font = cls.BOLD
            r += 2

            mode = "Mode: All columns compared ({} columns)".format(len(cols))
            if sheet["excluded_columns"]:
                mode += "  [excluded: {}]".format(", ".join(sheet["excluded_columns"]))
            if sheet["ignored_columns"]:
                mode += "  [ignored: {}]".format(", ".join(sheet["ignored_columns"]))
            info = []
            if len(set(sheet["files"])) > 1:
                info.append("Files: {}".format(", ".join(sheet["files"])))
            info += [
                "Account Column: {}".format(sheet["account_column"]),
                "Account Pairs: {} pairs from {} rows , key = {}".format(
                    len(result["pairs"]), result["pair_rows"], rule),
                "Comparing: {} vs {}".format(o["old_label"], o["new_label"]),
                mode,
                "Rows in sheet: {}  |  Matched account pairs: {}  |  "
                "Pairs with differences: {}  |  Unpaired rows: {}".format(
                    sheet["total_rows"], len(sheet["pairs"]), sheet["difference_pairs"],
                    len(sheet["unpaired"])),
            ]
            info += column_warning_lines(sheet)
            if sheet["headerless"]:
                info.append("Columns without a header (not compared): {}".format(
                    ", ".join(sheet["headerless"][:12])
                    + (" ..." if len(sheet["headerless"]) > 12 else "")))
            if sheet.get("suffix_column"):
                info.append("Rows of the same account are matched by suffix (PRI01/POT01) "
                            "in column: {}".format(sheet["suffix_column"]))
            if sheet["date_column"]:
                info.append("Rows of the same account are matched by date column: {}".format(
                    sheet["date_column"]))
            for note in sheet["notes"]:
                info.append("Note: {}".format(note))
            if sheet["unpaired"]:
                info.append("Unpaired rows: {}".format("; ".join(
                    "{} {} (row {}{})".format(
                        u["side"], u["account"], u["row"],
                        ", " + u["file"] if len(result["files"]) > 1 else "")
                    for u in sheet["unpaired"][:30])))
            for line in info:
                ws.cell(r, 1, line)
                r += 1
            if sheet["pairs"] and not sheet["difference_pairs"]:
                ws.cell(r, 1, "No differences found in the matched pairs.")
                r += 1
            r += 1

            multi_file = len(result["files"]) > 1
            heads = ["Field", "Diff (NEW - OLD)", old_side, new_side]
            for pair in sheet["pairs"]:
                if not pair["changes"]:
                    continue
                for i, h in enumerate(heads, 1):
                    cell = ws.cell(r, i, h)
                    cell.fill = cls.HEADER_FILL
                    cell.font = cls.HEADER_FONT
                    cell.alignment = cls.CENTER
                    cell.border = cls.BORDER
                r += 1

                ws.cell(r, 1, "Account Pair")
                ws.cell(r, 2, "{}  ->  {}".format(pair["old_account"], pair["new_account"]))
                for i in range(1, len(heads) + 1):
                    cell = ws.cell(r, i)
                    cell.fill = cls.KEY_FILL
                    cell.font = cls.BOLD
                    cell.border = cls.BORDER
                    cell.alignment = cls.CENTER
                r += 1

                if pair["date_column"]:
                    label = pair["date_column"]
                    if pair["match_by"] == "order":
                        label += " (matched by order, dates differ)"
                    elif pair["match_by"] == "similar":
                        label += " (matched by most similar row, dates differ)"
                    ws.cell(r, 1, "Date Column")
                    ws.cell(r, 2, label)
                    ws.cell(r, 3, cell_display(pair["old_date"]))
                    ws.cell(r, 4, cell_display(pair["new_date"]))
                    for i in range(1, len(heads) + 1):
                        cell = ws.cell(r, i)
                        cell.fill = cls.ROW_FILL
                        cell.border = cls.BORDER
                        cell.alignment = cls.CENTER
                    r += 1

                for ch in pair["changes"]:
                    name = ch["column"]
                    field_rows.setdefault((id(pair), name), r)
                    is_hl = any(p in name.lower() for p in highlight)
                    ws.cell(r, 1, name)
                    ws.cell(r, 2, diff_text(ch["old"], ch["new"]))
                    ws.cell(r, 3, cell_display(ch["old"]))
                    ws.cell(r, 4, cell_display(ch["new"]))
                    for i in range(1, len(heads) + 1):
                        cell = ws.cell(r, i)
                        cell.border = cls.BORDER
                        cell.alignment = cls.CENTER
                        if is_hl:
                            cell.fill = cls.HL_FILL
                            cell.font = cls.HL_FONT
                        elif i > 2:
                            cell.fill = cls.DIFF_FILL
                    r += 1
                r += 2

        r += 1
        ws.cell(r, 1, "Summary:").font = cls.BOLD
        r += 1
        lines = [
            "Total matched account pairs: {}".format(result["total_pairs"]),
            "Total pairs with differences: {}".format(result["total_differences"]),
            "Sheets processed: {}".format(len([s for s in result["sheets"] if not s["skipped"]])),
            "Account pairs entered: {} pairs from {} rows".format(
                len(result["pairs"]), result["pair_rows"]),
            "Labels used: '{}' | '{}'".format(o["old_label"], o["new_label"]),
        ]
        if result["pairs_not_found"]:
            lines.append("Pairs never matched: {}".format("; ".join(
                "{} -> {} ({})".format(p["old"], p["new"], p["reason"])
                for p in result["pairs_not_found"][:30])))
        if highlight:
            lines.append("Highlighted field pattern(s): {}".format(", ".join(highlight)))
        lines.append("Generated: {}".format(
            result["generated"].strftime("%Y-%m-%d %H:%M:%S")))
        for line in lines:
            ws.cell(r, 1, line)
            r += 1

        cls._autowidth(ws, skip_rows=set())

        sm = wb.create_sheet("Summary")
        heads = ["Sheet", "Files", "Account column", "Rows", "Matched pairs",
                 "Pairs with differences", "Columns compared", "Date column", "Status"]
        for i, h in enumerate(heads, 1):
            cell = sm.cell(1, i, h)
            cell.fill = cls.HEADER_FILL
            cell.font = cls.HEADER_FONT
            cell.alignment = cls.CENTER
            cell.border = cls.BORDER
        for n, s in enumerate(result["sheets"], start=2):
            vals = [s["sheet_name"], ", ".join(sorted(set(s["files"]))),
                    s["account_column"] or "",
                    s["total_rows"], len(s["pairs"]), s["difference_pairs"],
                    len(s["compared_columns"]), s["date_column"] or "",
                    ("ข้าม - " + s["skipped"]) if s["skipped"] else "OK"]
            for i, v in enumerate(vals, 1):
                cell = sm.cell(n, i, v)
                cell.border = cls.BORDER
        r2 = len(result["sheets"]) + 3
        multi = len(result["files"]) > 1
        field_heads = ["Field ที่ต่างกัน", "จำนวนที่ซ้ำกัน (คู่บัญชี)",
                       "Account Pair", "Table", "OLD", "NEW", "Line", "OLD Row", "NEW Row"]
        if multi:
            field_heads += ["OLD File", "NEW File"]
        ncols = len(field_heads)
        for i, h in enumerate(field_heads, 1):
            cell = sm.cell(r2, i, h)
            cell.fill = cls.HEADER_FILL
            cell.font = cls.HEADER_FONT
            cell.alignment = cls.CENTER
            cell.border = cls.BORDER
        fields = diff_field_details(result)
        if not fields:
            sm.cell(r2 + 1, 1, "ไม่มี field ที่ต่างกัน").border = cls.BORDER
        top = Alignment(horizontal="left", vertical="top")
        report_ref = "'{}'".format(ws.title.replace("'", "''"))
        side = Side(style="thin")
        inner = Border(left=side, right=side)            # ช่อง A/B ของแถวย่อย (ไม่มีเส้นคั่นแนวนอน)
        last_inner = Border(left=side, right=side, bottom=side)
        # ปุ่ม +/- ของแต่ละ field อยู่ที่แถวชื่อ field (แถวบน) แทนที่จะอยู่ใต้กลุ่ม
        sm.sheet_properties.outlinePr.summaryBelow = False
        k = r2 + 1
        for fname, occ in fields:
            first = k
            for sheet_name, pair in occ:
                for i in range(1, ncols + 1):
                    sm.cell(k, i).border = cls.BORDER
                if k > first:
                    # แถวย่อยของ field: จัดกลุ่ม (outline) และพับเก็บไว้ก่อน กด + เพื่อเปิด
                    last = k == first + len(occ) - 1
                    sm.cell(k, 1).border = last_inner if last else inner
                    sm.cell(k, 2).border = last_inner if last else inner
                    sm.row_dimensions[k].outlineLevel = 1
                    sm.row_dimensions[k].hidden = True
                c = sm.cell(k, 3, "{}  ->  {}".format(pair["old_account"], pair["new_account"]))
                row = field_rows.get((id(pair), fname))
                if row:
                    c.hyperlink = Hyperlink(ref=c.coordinate,
                                            location="{}!A{}".format(report_ref, row))
                    c.style = "Hyperlink"
                    c.border = cls.BORDER
                sm.cell(k, 4, sheet_name)
                # ค่า OLD / NEW ของ field นี้ในคู่นี้ + แถวในชีตรายงาน (คลิกไปดูได้)
                ch = next((x for x in pair["changes"] if x["column"] == fname), None)
                if ch is not None:
                    for col, val in ((5, ch["old"]), (6, ch["new"])):
                        c = sm.cell(k, col, cell_display(val))
                        c.fill = cls.DIFF_FILL
                if row:
                    c = sm.cell(k, 7, row)
                    c.hyperlink = Hyperlink(ref=c.coordinate,
                                            location="{}!A{}".format(report_ref, row))
                    c.style = "Hyperlink"
                    c.border = cls.BORDER
                    c.alignment = Alignment(horizontal="right")
                # แถวในไฟล์ต้นฉบับ (+ ชื่อไฟล์เมื่อมีหลายไฟล์)
                for col, val in ((8, pair["old_row"]), (9, pair["new_row"])):
                    sm.cell(k, col, None if val is None else int(val)).alignment = Alignment(horizontal="right")
                if multi:
                    sm.cell(k, 10, pair["old_file"])
                    sm.cell(k, 11, pair["new_file"])
                k += 1
            sm.cell(first, 1, fname).alignment = top
            c = sm.cell(first, 2, len(occ))
            c.alignment = Alignment(horizontal="center", vertical="top")
            if k - 1 > first:
                sm.row_dimensions[first].collapsed = True
                sm.cell(first, 1).border = Border(left=side, right=side, top=side)
                sm.cell(first, 2).border = Border(left=side, right=side, top=side)
        warn_rows = column_warning_rows(result)
        if warn_rows:  # ตาราง "คำเตือนคอลัมน์" (ไม่มีรายการ -> ไม่เขียน)
            w0 = max(k, r2 + 2) + 1
            for i, h in enumerate(["Table", "ประเภท", "Column", "มีใน",
                                   "ไม่มีใน / คอลัมน์ที่ข้าม"], 1):
                cell = sm.cell(w0, i, h)
                cell.fill = cls.HEADER_FILL
                cell.font = cls.HEADER_FONT
                cell.alignment = cls.CENTER
                cell.border = cls.BORDER
            for n, vals in enumerate(warn_rows, start=w0 + 1):
                for i, v in enumerate(vals, 1):
                    sm.cell(n, i, v).border = cls.BORDER
        cls._autowidth(sm)
        sm.freeze_panes = "A2"

        for sheet in wb.worksheets:  # ค่าที่ขึ้นต้นด้วย "=" ต้องเป็นข้อความ ไม่ใช่สูตร
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.data_type == "f":
                        cell.data_type = "s"
        wb.save(out_path)
        return out_path

    @staticmethod
    def _autowidth(ws, skip_rows=None):
        for column in ws.columns:
            width = 0
            for cell in column:
                if cell.value is not None:
                    width = max(width, len(str(cell.value)))
            ws.column_dimensions[get_column_letter(column[0].column)].width = min(width + 2, 50)


class SearchBox(ttk.Frame):
    MAX_ROWS = 10

    def __init__(self, master, on_pick, width=26, textvariable=None, clear_on_pick=True):
        ttk.Frame.__init__(self, master)
        self.on_pick = on_pick
        self.clear_on_pick = clear_on_pick
        self.choices = []
        self.exclude = lambda: set()
        self.popup = None
        self.listbox = None
        self.entry = ttk.Entry(self, width=width, textvariable=textvariable)
        self.entry.pack(side=tk.LEFT)
        self.arrow = ttk.Button(self, text="\u25be", width=2, command=self._toggle)
        self.arrow.pack(side=tk.LEFT)
        self.entry.bind("<KeyRelease>", self._typed)
        self.entry.bind("<Down>", lambda e: self._move(1))
        self.entry.bind("<Up>", lambda e: self._move(-1))
        self.entry.bind("<Return>", self._enter)
        self.entry.bind("<Escape>", lambda e: self.close())
        self.entry.bind("<Tab>", lambda e: self.close())
        self.bind("<Destroy>", self._destroyed)
        self._outside_id = None

    def set_choices(self, names):
        self.choices = list(names)

    def matches(self, text=""):
        text = (text or "").strip().lower()
        taken = set(x.lower() for x in self.exclude())
        return [c for c in self.choices
                if c.lower() not in taken and (not text or text in c.lower())]

    def get(self):
        return self.entry.get()

    def pick(self, name):
        self.close()
        if self.clear_on_pick:
            self.entry.delete(0, tk.END)
        self.on_pick(name)

    def _typed(self, event):
        if event.keysym in ("Return", "Escape", "Up", "Down", "Tab", "Shift_L", "Shift_R",
                            "Control_L", "Control_R", "Left", "Right"):
            return
        self.open(self.entry.get())

    def _toggle(self):
        if self.popup is not None:
            self.close()
        else:
            self.open("")
            self.entry.focus_set()

    def _enter(self, _event=None):
        if self.listbox is not None and self.listbox.curselection():
            self.pick(self.listbox.get(self.listbox.curselection()[0]))
        else:
            text = self.entry.get().strip()
            if text:
                self.pick(text)
        return "break"

    def _move(self, step):
        if self.popup is None:
            self.open(self.entry.get() if self.clear_on_pick else "")
        lb = self.listbox
        if lb is None or not lb.size():
            return "break"
        cur = lb.curselection()
        idx = (cur[0] + step) if cur else (0 if step > 0 else lb.size() - 1)
        idx = max(0, min(lb.size() - 1, idx))
        lb.selection_clear(0, tk.END)
        lb.selection_set(idx)
        lb.see(idx)
        return "break"

    def open(self, text=""):
        items = self.matches(text)
        if not items:
            self.close()
            return
        if self.popup is None:
            top = tk.Toplevel(self)
            top.wm_overrideredirect(True)
            frame = tk.Frame(top, borderwidth=1, relief="solid")
            frame.pack(fill=tk.BOTH, expand=True)
            sb = ttk.Scrollbar(frame, orient=tk.VERTICAL)
            lb = tk.Listbox(frame, exportselection=False, activestyle="none",
                            yscrollcommand=sb.set, borderwidth=0, highlightthickness=0)
            sb.config(command=lb.yview)
            sb.pack(side=tk.RIGHT, fill=tk.Y)
            lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            lb.bind("<ButtonRelease-1>", self._clicked)
            lb.bind("<Motion>", self._hover)
            self.popup, self.listbox = top, lb
            self._outside_id = self.winfo_toplevel().bind("<Button-1>", self._outside, add="+")
        lb = self.listbox
        lb.delete(0, tk.END)
        for it in items:
            lb.insert(tk.END, it)
        lb.selection_set(0)
        rows = min(self.MAX_ROWS, len(items))
        lb.configure(height=rows)
        self.update_idletasks()
        width = max(self.entry.winfo_width() + self.arrow.winfo_width(), 300)
        x = self.entry.winfo_rootx()
        y = self.entry.winfo_rooty() + self.entry.winfo_height()
        self.popup.wm_geometry("{}x{}+{}+{}".format(width, rows * 18 + 4, x, y))
        self.popup.lift()

    def _hover(self, event):
        lb = self.listbox
        if lb is None or not lb.size():
            return
        idx = lb.nearest(event.y)
        lb.selection_clear(0, tk.END)
        lb.selection_set(idx)

    def _clicked(self, event):
        lb = self.listbox
        if lb is None or not lb.size():
            return
        self.pick(lb.get(lb.nearest(event.y)))

    def _outside(self, event):
        w = event.widget
        if w is self.arrow or w is self.entry:
            return
        try:
            if str(w).startswith(str(self.popup)):
                return
        except Exception:
            pass
        self.close()

    def close(self):
        if self._outside_id is not None:
            try:
                self.winfo_toplevel().unbind("<Button-1>", self._outside_id)
            except Exception:
                pass
            self._outside_id = None
        if self.popup is not None:
            try:
                self.popup.destroy()
            except Exception:
                pass
        self.popup = self.listbox = None

    def _destroyed(self, event=None):
        if event is not None and event.widget is not self:
            return
        self.close()


class ColumnPicker(ttk.Frame):
    CHIP_BG = "#DEEAF6"
    PAD = 4

    def __init__(self, master, var, title, viewport=None):
        ttk.Frame.__init__(self, master)
        self.var = var
        self.viewport = viewport
        self._last_width = 0
        ttk.Label(self, text=title, width=16).grid(row=0, column=0, sticky="nw", pady=2)
        self.search = SearchBox(self, self.add)
        self.search.exclude = lambda: self.items()
        self.search.grid(row=0, column=1, sticky="nw", padx=(0, 6))
        self.box = tk.Frame(self, background="white", borderwidth=1, relief="solid", height=26)
        self.box.grid(row=0, column=2, sticky="nw")
        self.box.bind("<Configure>", self._on_resize)
        self.clear_btn = ttk.Button(self, text="\u0e25\u0e49\u0e32\u0e07", width=5, command=self.clear)
        self.clear_btn.grid(row=0, column=3, sticky="nw", padx=(6, 0))
        if viewport is not None:
            viewport.bind("<Configure>", self._on_resize, add="+")
        self._chips = []
        var.trace_add("write", lambda *a: self._render())
        self._render()

    def items(self):
        return _split_list(self.var.get())

    def set_items(self, items):
        self.var.set(", ".join(items))

    def add(self, name):
        name = (name or "").strip()
        items = self.items()
        if name and name.lower() not in [i.lower() for i in items]:
            self.set_items(items + [name])

    def remove(self, name):
        self.set_items([i for i in self.items() if i != name])

    def clear(self):
        self.set_items([])

    def set_choices(self, names):
        self.search.set_choices(names)

    def _avail(self):
        vp = self.viewport
        if vp is None or vp.winfo_width() <= 1:
            return 400
        left = self.box.winfo_rootx() - vp.winfo_rootx() + int(vp.canvasx(0))
        room = vp.winfo_width() - left - self.clear_btn.winfo_reqwidth() - 40
        return max(220, room)

    def _on_resize(self, _event=None):
        if abs(self._avail() - self._last_width) > 1:
            self._layout()

    def _render(self):
        for w in self._chips:
            w.destroy()
        self._chips = []
        items = self.items()
        if not items:
            hint = tk.Label(self.box, text="\u0e22\u0e31\u0e07\u0e44\u0e21\u0e48\u0e44\u0e14\u0e49\u0e40\u0e25\u0e37\u0e2d\u0e01",
                            background="white", foreground="#888888")
            self._chips.append(hint)
        for name in items:
            chip = tk.Label(self.box, text=name + "  \u00d7", background=self.CHIP_BG,
                            cursor="hand2", padx=5, pady=1)
            chip.bind("<Button-1>", lambda e, n=name: self.remove(n))
            self._chips.append(chip)
        self._layout()

    def _layout(self):
        width = self._avail()
        self._last_width = width
        x = y = self.PAD
        row_h = 0
        for chip in self._chips:
            w, h = chip.winfo_reqwidth(), chip.winfo_reqheight()
            if x > self.PAD and x + w > width - self.PAD:
                x = self.PAD
                y += row_h + 3
                row_h = 0
            chip.place(x=x, y=y)
            row_h = max(row_h, h)
            x += w + self.PAD
        self.box.configure(width=width, height=max(26, y + row_h + self.PAD))


class CBSAccountCompareApp(object):
    CHECK_ON, CHECK_OFF = "☑", "☐"
    MAX_ACCOUNT_ROWS = 5000

    # keycode ของปุ่ม (Windows virtual-key) -> (keysym ภาษาอังกฤษ, virtual event)
    _CTRL_KEYCODES = {86: ("v", "<<Paste>>"), 67: ("c", "<<Copy>>"),
                      88: ("x", "<<Cut>>"), 65: ("a", "<<SelectAll>>")}

    @classmethod
    def _install_layout_independent_shortcuts(cls, root):
        """ให้ Ctrl+V/C/X/A ใช้ได้ในช่องกรอกข้อความแม้เปิดคีย์บอร์ดภาษาไทย

        Tk จับคู่ <Control-v> จาก keysym ซึ่งเปลี่ยนไปตามภาษาคีย์บอร์ด
        จึงดักด้วย keycode (ตำแหน่งปุ่ม) แทน เฉพาะกรณีที่ keysym ไม่ใช่ตัวอังกฤษ
        (ถ้าเป็นภาษาอังกฤษ binding เดิมของ Tk ทำงานอยู่แล้ว จะได้ไม่วางซ้ำ)"""
        def on_ctrl_key(e):
            hit = cls._CTRL_KEYCODES.get(e.keycode)
            if not hit or e.keysym.lower() == hit[0]:
                return None
            e.widget.event_generate(hit[1])
            return "break"

        for wclass in ("Entry", "TEntry", "TCombobox", "Spinbox", "TSpinbox", "Text"):
            root.bind_class(wclass, "<Control-KeyPress>", on_ctrl_key, add="+")

    def __init__(self, root, files=None):
        self.root = root
        self._install_layout_independent_shortcuts(root)
        root.title("{}  v{}".format(APP_TITLE, VERSION))
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        w, h = min(1180, int(sw * 0.92)), min(860, int(sh * 0.92))
        root.geometry("{}x{}+{}+{}".format(w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 3)))
        root.minsize(900, 640)

        self.sheets = []
        self.sheet_use = {}
        self.account_overrides = {}
        self.sheet_name_filter = None
        self.units = []
        self.accounts = []
        self.account_index = {}
        self.account_lookup = AccountLookup([])
        self._recompute_gen = 0
        self._recompute_then = []
        self._status_before_scan = ""
        self.visible = []
        self.sel_old, self.sel_new = set(), set()
        self.pairs = []
        self.last_report = None
        self._queue = queue.Queue()
        self._busy = False
        self._recompute_job = None
        self._poll_job = None
        self._editor = None
        self._iid_to_ident = {}
        self._advanced_open = False

        self.digits_var = tk.StringVar(value=str(DEFAULT_DIGITS))
        self.header_var = tk.StringVar()
        self.old_label_var = tk.StringVar(value="OLD")
        self.new_label_var = tk.StringVar(value="NEW")
        self.ignore_var = tk.StringVar()
        self.highlight_var = tk.StringVar()
        self.numeric_var = tk.BooleanVar(value=True)
        self.null_var = tk.BooleanVar(value=False)
        self.dateeq_var = tk.BooleanVar(value=True)
        self.accteq_var = tk.BooleanVar(value=True)
        self.custeq_var = tk.BooleanVar(value=True)
        self.cust_info_var = tk.StringVar(value="0 คู่")
        self.datecol_var = tk.StringVar()
        self.skipdup_var = tk.BooleanVar(value=True)
        self.pool_var = tk.BooleanVar(value=False)
        self.autoopen_var = tk.BooleanVar(value=True)
        self.outdir_var = tk.StringVar()
        self.filter_var = tk.StringVar()
        self.files_var = tk.StringVar(value="ยังไม่ได้เลือกไฟล์")
        self.status_var = tk.StringVar(value="เริ่มจากกด \"เลือกไฟล์ Excel\"")
        self.progress_var = tk.DoubleVar(value=0)
        self.pairs_info_var = tk.StringVar(value="0 คู่")
        self.old_count_var = tk.StringVar(value="0 บัญชี")
        self.new_count_var = tk.StringVar(value="0 บัญชี")
        self.sel_info_var = tk.StringVar(value="")

        self._boxes_job = None
        self._typing = False
        self._build_ui()
        for var in (self.digits_var, self.header_var, self.skipdup_var):
            var.trace_add("write", lambda *a: self._schedule_recompute())
        self.filter_var.trace_add("write", lambda *a: self._render_accounts())
        self._poll_job = root.after(100, self._poll)
        root.protocol("WM_DELETE_WINDOW", self._on_close)
        if files:
            self.add_files(files)

    def _make_scroll_area(self):
        holder = ttk.Frame(self.root, style="App.TFrame")
        holder.pack(fill=tk.BOTH, expand=True)
        holder.rowconfigure(0, weight=1)
        holder.columnconfigure(0, weight=1)
        bg = ttk.Style().lookup("App.TFrame", "background") or self.root.cget("background")
        canvas = tk.Canvas(holder, highlightthickness=0, borderwidth=0, background=bg)
        vs = ttk.Scrollbar(holder, orient=tk.VERTICAL, command=canvas.yview)
        hs = ttk.Scrollbar(holder, orient=tk.HORIZONTAL, command=canvas.xview)
        canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        inner = ttk.Frame(canvas, padding=(20, 16), style="App.TFrame")
        win = canvas.create_window(0, 0, window=inner, anchor="nw")

        def fit(_event=None):
            cw, ch = canvas.winfo_width(), canvas.winfo_height()
            w, h = max(cw, inner.winfo_reqwidth()), max(ch, inner.winfo_reqheight())
            canvas.itemconfigure(win, width=w, height=h)
            canvas.configure(scrollregion=(0, 0, w, h))
        canvas.bind("<Configure>", fit)
        inner.bind("<Configure>", fit)
        self._fit_scroll = fit
        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.root.bind_all(seq, self._wheel, add="+")
        self.canvas = canvas
        return inner

    _SELF_SCROLLING = ("Listbox", "Treeview", "Text", "TCombobox", "TSpinbox")

    def _wheel(self, event):
        try:
            if event.widget.winfo_class() in self._SELF_SCROLLING:
                return
        except Exception:
            return
        num = getattr(event, "num", None)
        delta = getattr(event, "delta", 0)
        if num == 4 or delta > 0:
            step = -1 if abs(delta) < 120 else -int(delta / 120)
        elif num == 5 or delta < 0:
            step = 1 if abs(delta) < 120 else -int(delta / 120)
        else:
            return
        self.canvas.yview_scroll(step, "units")

    # ---------- หน้าตา (สี / ฟอนต์ / สไตล์) ----------
    C_BG, C_CARD, C_LINE, C_TEXT, C_MUTED = "#F4F5F7", "#FFFFFF", "#E3E5E8", "#1B1F24", "#5B6470"
    C_PRIMARY, C_OLD, C_NEW, C_BAD = "#0F62C9", "#0B4A99", "#8A3A05", "#912018"

    def _setup_style(self):
        st = ttk.Style(self.root)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        fams = set(tkfont.families(self.root))
        fam = next((f for f in ("IBM Plex Sans Thai", "Leelawadee UI", "Leelawadee", "Tahoma")
                    if f in fams), None)
        if fam:
            for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
                try:
                    tkfont.nametofont(name).configure(family=fam)
                except tk.TclError:
                    pass
        base = tkfont.nametofont("TkDefaultFont")
        fam, size = base.actual("family"), abs(base.actual("size")) or 9
        self.f_title = tkfont.Font(family=fam, size=size + 3, weight="bold")
        self.f_step = tkfont.Font(family=fam, size=size + 2, weight="bold")
        self.f_bold = tkfont.Font(family=fam, size=size, weight="bold")
        self.f_small = tkfont.Font(family=fam, size=max(8, size - 1))

        C = self
        self.root.configure(background=C.C_BG)
        st.configure(".", background=C.C_CARD, foreground=C.C_TEXT, bordercolor="#CDD2D8",
                     lightcolor=C.C_CARD, darkcolor=C.C_CARD, focuscolor=C.C_PRIMARY)
        st.configure("App.TFrame", background=C.C_BG)
        st.configure("Muted.TLabel", foreground=C.C_MUTED, font=self.f_small)
        st.configure("Info.TLabel", foreground=C.C_PRIMARY)
        st.configure("Title.TLabel", font=self.f_title)
        st.configure("Step.TLabel", font=self.f_step)
        st.configure("Bold.TLabel", font=self.f_bold)
        st.configure("Badge.TLabel", background=C.C_PRIMARY, foreground="white", font=self.f_bold,
                     padding=(8, 1))
        st.configure("StepNo.TLabel", background=C.C_PRIMARY, foreground="white", font=self.f_step,
                     padding=(10, 3))
        st.configure("FileInfo.TLabel", background="#F4F8FE", padding=(10, 7))
        st.configure("TButton", background=C.C_CARD, padding=(10, 4), borderwidth=1)
        st.map("TButton", background=[("disabled", "#F1F3F5"), ("pressed", "#E6E9ED"),
                                      ("active", "#F1F3F5")],
               foreground=[("disabled", "#9AA1AB")])
        st.configure("Primary.TButton", background=C.C_PRIMARY, foreground="white",
                     bordercolor=C.C_PRIMARY, font=self.f_bold, padding=(16, 6))
        st.map("Primary.TButton", background=[("disabled", "#9DBCE6"), ("pressed", "#0B4A99"),
                                              ("active", "#0D56B3")],
               foreground=[("disabled", "white")])
        st.configure("Old.TButton", background="#EEF5FF", foreground=C.C_OLD, bordercolor="#8DB4EA")
        st.map("Old.TButton", background=[("pressed", "#CFE3FF"), ("active", "#DCEBFF")])
        st.configure("New.TButton", background="#FFF4EA", foreground=C.C_NEW, bordercolor="#F2B58A")
        st.map("New.TButton", background=[("pressed", "#FFD9B8"), ("active", "#FFE6CF")])
        st.configure("On.TButton", background="#EEF5FF", foreground=C.C_OLD, bordercolor="#8DB4EA")
        st.map("On.TButton", background=[("active", "#DCEBFF")])
        st.configure("Treeview", background="white", fieldbackground="white", rowheight=26,
                     bordercolor=C.C_LINE)
        st.map("Treeview", background=[("selected", "#CFE3FF")],
               foreground=[("selected", C.C_TEXT)])
        st.configure("Treeview.Heading", background="#F4F5F7", foreground="#3F4752",
                     font=self.f_bold, relief="flat", padding=(6, 5))
        st.map("Treeview.Heading", background=[("active", "#E9ECEF")])
        st.configure("Horizontal.TProgressbar", troughcolor=C.C_LINE, background=C.C_PRIMARY,
                     bordercolor=C.C_LINE, lightcolor=C.C_PRIMARY, darkcolor=C.C_PRIMARY,
                     thickness=6)
        st.configure("TEntry", fieldbackground="white", padding=4)
        st.configure("TCombobox", fieldbackground="white", padding=4)
        st.configure("TSpinbox", fieldbackground="white", padding=3)

    def _card(self, parent, pack=None, border=None, padding=(16, 12)):
        """การ์ดพื้นขาว มีเส้นขอบ  -> (กรอบนอก, กรอบใน)"""
        line = border or self.C_LINE
        outer = tk.Frame(parent, background=self.C_CARD, highlightbackground=line,
                         highlightcolor=line, highlightthickness=1, borderwidth=0)
        if pack is not None:
            outer.pack(**pack)
        inner = ttk.Frame(outer, padding=padding)
        inner.pack(fill=tk.BOTH, expand=True)
        return outer, inner

    def _step_head(self, parent, no, title, sub=None):
        head = ttk.Frame(parent)
        ttk.Label(head, text=str(no), style="StepNo.TLabel").pack(side=tk.LEFT, anchor=tk.N,
                                                                  padx=(0, 10))
        txt = ttk.Frame(head)
        txt.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(txt, text=title, style="Step.TLabel").pack(anchor=tk.W)
        if sub:
            ttk.Label(txt, text=sub, style="Muted.TLabel").pack(anchor=tk.W)
        return head

    def _build_ui(self):
        self._setup_style()
        outer = self._make_scroll_area()

        # ---- แถบหัวโปรแกรม ----
        _hb, hdr = self._card(outer, pack=dict(fill=tk.X, pady=(0, 12)), padding=(16, 10))
        ttk.Label(hdr, text=APP_TITLE, style="Title.TLabel").pack(side=tk.LEFT)
        ttk.Label(hdr, text="v" + VERSION, style="Muted.TLabel").pack(side=tk.LEFT, padx=8)
        self.adv_btn = ttk.Button(hdr, text="ตั้งค่า / ไฟล์ config ▸", command=self._toggle_advanced)
        self.adv_btn.pack(side=tk.RIGHT)

        # ---- ขั้นตอน 1: เลือกไฟล์ ----
        top_b, top = self._card(outer, pack=dict(fill=tk.X, pady=(0, 12)))
        self._top_frame = top_b
        self._step_head(top, 1, "เลือกไฟล์ Excel", ".xlsx / .xlsm  เลือกได้หลายไฟล์").pack(
            side=tk.LEFT, padx=(0, 16))
        self.browse_btn = ttk.Button(top, text="เลือกไฟล์ Excel...", style="Primary.TButton",
                                     command=self._browse)
        self.browse_btn.pack(side=tk.LEFT)
        ttk.Button(top, text="ล้างไฟล์", command=self._clear_files).pack(side=tk.RIGHT)
        ttk.Label(top, textvariable=self.files_var, style="FileInfo.TLabel").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=12)

        # ---- ขั้นตอน 2: กำหนดคู่บัญชี ----
        _mb, mid = self._card(outer, pack=dict(fill=tk.BOTH, expand=True, pady=(0, 12)))
        self._step_head(mid, 2, "กำหนดคู่บัญชี OLD → NEW", (
            "เลือกจากรายการซ้าย หรือคัดลอกเลขบัญชีจาก Excel (ทีละคอลัมน์) มาวางในช่อง OLD / NEW (Ctrl+V)"
            "  -  บรรทัดที่ 1 คู่กับบรรทัดที่ 1 ...")).pack(fill=tk.X)
        body = ttk.Frame(mid)
        body.pack(fill=tk.BOTH, expand=True, pady=(12, 0))
        body.columnconfigure(0, weight=0, minsize=380)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        # ซ้าย: เลขบัญชีที่พบในไฟล์
        box, binner = self._card(body, padding=0)
        box.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        self.picker_frame = box
        lhead = ttk.Frame(binner, padding=(10, 8, 10, 4))
        lhead.pack(fill=tk.X)
        ttk.Label(lhead, text="เลขบัญชีที่พบในไฟล์", style="Bold.TLabel").pack(side=tk.LEFT)
        for text, tint in (("NEW", self.TINT_NEW), ("OLD", self.TINT_OLD)):
            tk.Label(lhead, text=" " + text + " ", background=tint, font=self.f_small).pack(
                side=tk.RIGHT, padx=(4, 0))
        ttk.Label(binner, text="เรียงตามลำดับในไฟล์ · เลขหน้าแถว = ลำดับคู่", style="Muted.TLabel",
                  padding=(10, 0)).pack(anchor=tk.W)
        frow = ttk.Frame(binner, padding=(10, 6))
        frow.pack(fill=tk.X)
        ttk.Label(frow, text="ค้นหาบัญชี:").pack(side=tk.LEFT)
        ttk.Entry(frow, textvariable=self.filter_var).pack(side=tk.LEFT, fill=tk.X, expand=True,
                                                          padx=(6, 0))
        ttk.Separator(binner).pack(fill=tk.X)
        wrap = ttk.Frame(binner)
        wrap.pack(fill=tk.BOTH, expand=True)
        self.lb = tk.Listbox(wrap, selectmode=tk.EXTENDED, exportselection=False,
                             activestyle="none", font=self._list_font(), height=12,
                             borderwidth=0, highlightthickness=0, background="white",
                             selectbackground="#B9D3F5", selectforeground=self.C_TEXT)
        sy = ttk.Scrollbar(wrap, orient=tk.VERTICAL, command=self.lb.yview)
        self.lb.configure(yscrollcommand=sy.set)
        self.lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(4, 0))
        sy.pack(side=tk.RIGHT, fill=tk.Y)
        self.lb.bind("<Control-a>", lambda e: (self.lb.selection_set(0, tk.END), "break")[1])
        ttk.Separator(binner).pack(fill=tk.X)
        custom = ttk.Frame(binner, padding=(10, 8))
        custom.pack(fill=tk.X)
        ttk.Label(custom, text="ลากคลุม / Shift+คลิก แถวในรายการ แล้วกด:", style="Muted.TLabel").pack(
            anchor=tk.W)
        brow = ttk.Frame(custom)
        brow.pack(fill=tk.X, pady=(4, 6))
        ttk.Button(brow, text="→ เป็น OLD", style="Old.TButton",
                   command=lambda: self._assign(0)).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(brow, text="→ เป็น NEW", style="New.TButton",
                   command=lambda: self._assign(1)).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(brow, text="เอาออก", command=self._unassign).pack(side=tk.LEFT)
        ttk.Button(brow, text="ล้างทั้งหมด", command=self._clear_selection).pack(side=tk.RIGHT)
        ttk.Label(custom, textvariable=self.sel_info_var, style="Info.TLabel").pack(anchor=tk.W)

        # ขวา: ช่อง OLD / NEW + ตารางคู่
        right = ttk.Frame(body)
        right.grid(row=0, column=1, sticky="nsew")
        boxes = ttk.Frame(right)
        boxes.pack(fill=tk.BOTH, expand=True)
        boxes.columnconfigure(0, weight=1)
        boxes.columnconfigure(1, weight=1)
        boxes.rowconfigure(0, weight=1)
        self.txt_old = self._make_box(boxes, 0, "OLD  (ฝั่งเก่า)", self.old_count_var)
        self.txt_new = self._make_box(boxes, 1, "NEW  (ฝั่งใหม่)", self.new_count_var)

        _pb, pbox = self._card(right, pack=dict(fill=tk.X, pady=(12, 0)), padding=0)
        ptitle = ttk.Frame(pbox, padding=(10, 8, 10, 4))
        ptitle.pack(fill=tk.X)
        ttk.Label(ptitle, text="คู่ที่จะเทียบ", style="Bold.TLabel").pack(side=tk.LEFT)
        ttk.Label(ptitle, textvariable=self.pairs_info_var, style="Badge.TLabel").pack(
            side=tk.LEFT, padx=8)
        pbar = ttk.Frame(pbox, padding=(10, 0, 10, 8))
        pbar.pack(fill=tk.X)
        for text, cmd in (("⇄ สลับ OLD / NEW", self._swap_selected),
                          ("ลบแถวที่เลือก", self._delete_pairs),
                          ("วางหลายคู่...", self._paste_dialog),
                          ("เปิดไฟล์คู่...", self._load_pairs), ("บันทึกคู่...", self._save_pairs)):
            ttk.Button(pbar, text=text, command=cmd).pack(side=tk.LEFT, padx=(0, 4))
        pwrap = ttk.Frame(pbox)
        pwrap.pack(fill=tk.X)
        self.pair_tree = ttk.Treeview(
            pwrap, columns=("n", "old", "new", "status"), show="headings",
            selectmode="extended", height=5)
        for col, text, width, anchor in (
                ("n", "#", 36, "center"), ("old", "OLD (เก่า)", 170, "w"),
                ("new", "NEW (ใหม่)", 170, "w"), ("status", "ตรวจเบื้องต้น", 240, "w")):
            self.pair_tree.heading(col, text=text)
            self.pair_tree.column(col, width=width, anchor=anchor, stretch=(col == "status"))
        self.pair_tree.tag_configure("bad", background="#FDECEC", foreground=self.C_BAD)
        psy = ttk.Scrollbar(pwrap, orient=tk.VERTICAL, command=self.pair_tree.yview)
        self.pair_tree.configure(yscrollcommand=psy.set)
        self.pair_tree.pack(side=tk.LEFT, fill=tk.X, expand=True)
        psy.pack(side=tk.RIGHT, fill=tk.Y)
        self.pair_tree.bind("<Double-1>", self._pair_double)
        self.pair_tree.bind("<Delete>", lambda e: self._delete_pairs())
        ttk.Label(pbox, text="ดับเบิลคลิกช่อง OLD / NEW เพื่อแก้ · Delete เพื่อลบแถว",
                  style="Muted.TLabel", padding=(10, 5)).pack(anchor=tk.W)

        # หน้าต่างแคบจนวางซ้าย-ขวาไม่พอ -> ย้ายฝั่งขวาลงไปไว้ใต้รายการบัญชี (ไม่ต้องเลื่อนซ้าย-ขวา)
        # 74 = padding หน้าหลัก 20*2 + padding การ์ด 16*2 + เส้นขอบ 1*2
        stacked = [None]

        def relayout(_event=None):
            need = box.winfo_reqwidth() + 14 + right.winfo_reqwidth() + 74
            stack = self.canvas.winfo_width() < need
            if stack == stacked[0]:
                return
            stacked[0] = stack
            if stack:
                body.columnconfigure(0, weight=1, minsize=0)
                box.grid_configure(row=0, column=0, padx=0, pady=(0, 12))
                right.grid_configure(row=1, column=0)
            else:
                body.columnconfigure(0, weight=0, minsize=380)
                box.grid_configure(row=0, column=0, padx=(0, 14), pady=0)
                right.grid_configure(row=0, column=1)
        self.canvas.bind("<Configure>", relayout, add="+")

        # ---- ขั้นตอน 3: เทียบ + รายงาน ----
        _cb, bot = self._card(outer, pack=dict(fill=tk.X))
        crow = ttk.Frame(bot)
        crow.pack(fill=tk.X)
        self._step_head(crow, 3, "เทียบ และสร้างรายงาน",
                        "จะมีหน้าต่างให้ตรวจคู่บัญชีอีกครั้งก่อนเริ่ม").pack(side=tk.LEFT)
        self.compare_btn = ttk.Button(crow, text="COMPARE  →  สร้าง REPORT", style="Primary.TButton",
                                      command=self._compare, padding=(28, 10))
        self.compare_btn.pack(side=tk.RIGHT)
        sbar = ttk.Frame(bot)
        sbar.pack(fill=tk.X, pady=(10, 0))
        self.open_btn = ttk.Button(sbar, text="เปิดรายงานล่าสุด", command=self._open_last,
                                   state=tk.DISABLED)
        self.open_btn.pack(side=tk.RIGHT)
        ttk.Progressbar(sbar, variable=self.progress_var, maximum=100, length=200).pack(
            side=tk.RIGHT, padx=10)
        ttk.Label(sbar, textvariable=self.status_var, style="Info.TLabel").pack(side=tk.LEFT)
        rwrap = ttk.Frame(bot)
        rwrap.pack(fill=tk.X, pady=(8, 0))
        self.result_text = tk.Text(rwrap, height=7, font="TkFixedFont", state=tk.DISABLED,
                                   wrap=tk.NONE, background="#F8F9FA", relief=tk.FLAT,
                                   highlightthickness=1, highlightbackground=self.C_LINE,
                                   highlightcolor=self.C_LINE, padx=10, pady=8)
        rsy = ttk.Scrollbar(rwrap, orient=tk.VERTICAL, command=self.result_text.yview)
        self.result_text.configure(yscrollcommand=rsy.set)
        self.result_text.pack(side=tk.LEFT, fill=tk.X, expand=True)
        rsy.pack(side=tk.RIGHT, fill=tk.Y)

        # ---- แผงตั้งค่าเพิ่มเติม (ซ่อนไว้ กดปุ่มที่หัวโปรแกรมเพื่อเปิด) ----
        # ขอบขวาแคบกว่าการ์ดอื่น: ColumnPicker เผื่อที่ขวาไว้แค่ 40px (ถ้าเกิน แผงจะล้นจอแนวนอน)
        self.adv_frame, adv = self._card(outer, border="#8DB4EA", padding=(16, 12, 10, 12))
        self._build_advanced(adv)

    def _list_font(self):
        if getattr(self, "_lfont", None) is None:
            base = tkfont.nametofont("TkFixedFont")
            self._lfont = tkfont.Font(family=base.actual("family"), size=max(11, abs(base.actual("size"))))
        return self._lfont

    def _make_box(self, parent, col, title, count_var):
        side = col
        line, tint, fg = (("#8DB4EA", "#EEF5FF", self.C_OLD) if col == 0 else
                          ("#F2B58A", "#FFF4EA", self.C_NEW))
        box, inner = self._card(parent, border=line, padding=0)
        box.grid(row=0, column=col, sticky="nsew", padx=(0, 6) if col == 0 else (6, 0))
        head = tk.Frame(inner, background=tint)
        head.pack(fill=tk.X)
        tk.Label(head, text=title, background=tint, foreground=fg, font=self.f_bold).pack(
            side=tk.LEFT, padx=10, pady=5)
        tk.Label(head, textvariable=count_var, background=tint, foreground=fg).pack(
            side=tk.RIGHT, padx=10)
        wrap = ttk.Frame(inner)
        wrap.pack(fill=tk.BOTH, expand=True)
        txt = tk.Text(wrap, width=30, height=7, wrap=tk.NONE, undo=True,
                      font=self._list_font(), relief=tk.FLAT, borderwidth=0,
                      highlightthickness=0, padx=8, pady=6)
        sy = ttk.Scrollbar(wrap, orient=tk.VERTICAL, command=txt.yview)
        txt.configure(yscrollcommand=sy.set)
        txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sy.pack(side=tk.RIGHT, fill=tk.Y)
        ttk.Separator(inner).pack(fill=tk.X)
        brow = ttk.Frame(inner, padding=(8, 5))
        brow.pack(fill=tk.X)
        ttk.Button(brow, text="ล้าง", width=6,
                   command=lambda s=side: self._clear_box(s)).pack(side=tk.RIGHT)
        for seq in ("<KeyRelease>", "<<Paste>>", "<<Cut>>", "<ButtonRelease-2>"):
            txt.bind(seq, self._schedule_boxes, add="+")
        return txt

    def _schedule_boxes(self, _event=None):
        if self._boxes_job is not None:
            try:
                self.root.after_cancel(self._boxes_job)
            except Exception:
                pass
        self._boxes_job = self.root.after(200, self._boxes_changed)

    def _boxes_changed(self):
        if self._boxes_job is not None:
            try:
                self.root.after_cancel(self._boxes_job)
            except Exception:
                pass
            self._boxes_job = None
        olds = parse_account_list(self.txt_old.get("1.0", tk.END))
        news = parse_account_list(self.txt_new.get("1.0", tk.END))
        self.pairs = build_pairs(olds, news)
        self._typing = True
        try:
            self._render_pairs()
        finally:
            self._typing = False

    def _sync_boxes(self):
        for side, txt in ((0, self.txt_old), (1, self.txt_new)):
            want = [p[side] for p in self.pairs if p[side].strip()]
            if parse_account_list(txt.get("1.0", tk.END)) != want:
                txt.configure(undo=False)  # ไม่เก็บ undo ตอนเติมข้อความก้อนใหญ่ (ช้ามาก)
                txt.delete("1.0", tk.END)
                txt.insert("1.0", "\n".join(want))
                txt.edit_reset()
                txt.configure(undo=True)

    def _clear_box(self, side):
        (self.txt_old if side == 0 else self.txt_new).delete("1.0", tk.END)
        self._boxes_changed()

    def _build_advanced(self, f):
        bar = ttk.Frame(f)
        bar.pack(fill=tk.X)
        ttk.Label(bar, text="ตั้งค่าเพิ่มเติม", style="Step.TLabel").pack(side=tk.LEFT)
        ttk.Label(bar, text="ไม่ต้องแตะก็ใช้ได้", style="Muted.TLabel").pack(side=tk.LEFT, padx=8)
        ttk.Button(bar, text="โหลดค่า (config)...", command=self._load_config).pack(side=tk.RIGHT)
        ttk.Button(bar, text="บันทึกค่า (config)...", command=self._save_config).pack(
            side=tk.RIGHT, padx=6)
        ttk.Separator(f).pack(fill=tk.X, pady=10)

        # ชีตที่ใช้เทียบ
        ttk.Label(f, text="ชีตที่ใช้เทียบ  —  คลิกช่อง ☑ เพื่อเลือก/ไม่เลือก", style="Bold.TLabel").pack(
            anchor=tk.W)
        wrap = ttk.Frame(f)
        wrap.pack(fill=tk.X, pady=(6, 0))
        cols = ("use", "file", "sheet", "rows", "acct", "status")
        self.sheet_tree = ttk.Treeview(wrap, columns=cols, show="headings", height=4,
                                       selectmode="extended")
        for col, text, width, anchor in (
                ("use", "ใช้", 40, "center"), ("file", "ไฟล์", 200, "w"),
                ("sheet", "ชีต", 200, "w"), ("rows", "แถว", 60, "e"),
                ("acct", "คอลัมน์บัญชี", 190, "w"), ("status", "สถานะ", 300, "w")):
            self.sheet_tree.heading(col, text=text)
            self.sheet_tree.column(col, width=width, anchor=anchor, stretch=(col == "status"))
        sy = ttk.Scrollbar(wrap, orient=tk.VERTICAL, command=self.sheet_tree.yview)
        self.sheet_tree.configure(yscrollcommand=sy.set)
        self.sheet_tree.pack(side=tk.LEFT, fill=tk.X, expand=True)
        sy.pack(side=tk.RIGHT, fill=tk.Y)
        self.sheet_tree.bind("<Button-1>", self._sheet_click)
        self.sheet_tree.bind("<<TreeviewSelect>>", self._sheet_selected)
        arow = ttk.Frame(f)
        arow.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(arow, text="คอลัมน์เลขบัญชีของชีตที่เลือกในตาราง:").pack(side=tk.LEFT)
        self.acct_combo = ttk.Combobox(arow, width=28, state="normal")
        self.acct_combo.pack(side=tk.LEFT, padx=6)
        ttk.Button(arow, text="ใช้คอลัมน์นี้", command=self._apply_account_col).pack(side=tk.LEFT)
        ttk.Button(arow, text="อัตโนมัติ", command=self._clear_account_col).pack(
            side=tk.LEFT, padx=4)

        # 3 กลุ่ม: การจับคู่ | กฎการเทียบ | รายงาน
        grid = ttk.Frame(f)
        grid.pack(fill=tk.X, pady=(16, 0))
        for i in range(3):
            grid.columnconfigure(i, weight=1, uniform="adv")

        g1 = ttk.Frame(grid)
        g1.grid(row=0, column=0, sticky="nsew", padx=(0, 16))
        ttk.Label(g1, text="การจับคู่", style="Bold.TLabel").grid(row=0, column=0, columnspan=3,
                                                                  sticky="w", pady=(0, 6))
        g1.columnconfigure(1, weight=1)
        rows = (("จับคู่ด้วย N หลักท้าย:", ttk.Spinbox(g1, from_=0, to=30, width=5,
                                                     textvariable=self.digits_var), "0 = เลขเต็ม"),
                ("Header row:", ttk.Entry(g1, textvariable=self.header_var, width=6),
                 "ว่าง = อัตโนมัติ"),
                ("ป้ายฝั่ง OLD:", ttk.Entry(g1, textvariable=self.old_label_var, width=12), ""),
                ("ป้ายฝั่ง NEW:", ttk.Entry(g1, textvariable=self.new_label_var, width=12), ""))
        for r, (text, widget, hint) in enumerate(rows, start=1):
            ttk.Label(g1, text=text).grid(row=r, column=0, sticky="w", pady=2)
            widget.grid(row=r, column=1, sticky="w", padx=6, pady=2)
            if hint:
                ttk.Label(g1, text=hint, style="Muted.TLabel").grid(row=r, column=2, sticky="w")
        ttk.Label(g1, text="คอลัมน์วันที่ที่ใช้จับแถวของบัญชีเดียวกัน (ว่าง = เลือกให้อัตโนมัติ):").grid(
            row=5, column=0, columnspan=3, sticky="w", pady=(8, 2))
        self.datecol_search = SearchBox(g1, self.datecol_var.set, width=22,
                                        textvariable=self.datecol_var, clear_on_pick=False)
        self.datecol_search.grid(row=6, column=0, columnspan=3, sticky="w")

        g2 = ttk.Frame(grid)
        g2.grid(row=0, column=1, sticky="nsew", padx=(0, 16))
        ttk.Label(g2, text="กฎการเทียบ", style="Bold.TLabel").pack(anchor=tk.W, pady=(0, 6))
        for text, var in (("ตัวเลขเท่ากันถือว่าเหมือน (2,000,000 = 2000000)", self.numeric_var),
                          ("[NULL] = ค่าว่าง", self.null_var),
                          ("วันที่เท่ากันถือว่าเหมือน (25-JUN-25 = 2025-06-25)", self.dateeq_var),
                          ("ต่างกันแค่เลขบัญชี OLD -> NEW ตามคู่ที่กรอก ถือว่าเหมือน",
                           self.accteq_var),
                          ("ต่างกันแค่เลขลูกค้าตามคู่ที่กรอก = เหมือนกัน", self.custeq_var),
                          ("ข้ามชีต \"ตัวอย่าง\" ที่ข้อมูลซ้ำกัน", self.skipdup_var),
                          ("รวมทุกชีตเป็นกลุ่มเดียว", self.pool_var)):
            ttk.Checkbutton(g2, text=text, variable=var).pack(anchor=tk.W, pady=2)

        g3 = ttk.Frame(grid)
        g3.grid(row=0, column=2, sticky="nsew")
        ttk.Label(g3, text="รายงาน", style="Bold.TLabel").pack(anchor=tk.W, pady=(0, 6))
        ttk.Checkbutton(g3, text="เปิดรายงานเองเมื่อเสร็จ", variable=self.autoopen_var).pack(
            anchor=tk.W, pady=2)
        ttk.Label(g3, text="บันทึกรายงานที่:").pack(anchor=tk.W, pady=(8, 2))
        orow = ttk.Frame(g3)
        orow.pack(fill=tk.X)
        ttk.Button(orow, text="เลือกโฟลเดอร์...", command=self._browse_outdir).pack(side=tk.RIGHT)
        ttk.Entry(orow, textvariable=self.outdir_var).pack(side=tk.LEFT, fill=tk.X, expand=True,
                                                           padx=(0, 6))

        # คอลัมน์ที่ไม่เทียบ / ไฮไลต์
        ttk.Separator(f).pack(fill=tk.X, pady=12)
        ttk.Label(f, text="คอลัมน์", style="Bold.TLabel").pack(anchor=tk.W, pady=(0, 6))
        r2 = ttk.Frame(f)
        r2.pack(fill=tk.X)
        self.ignore_picker = ColumnPicker(r2, self.ignore_var, "ไม่เทียบคอลัมน์:", self.canvas)
        self.ignore_picker.pack(fill=tk.X)
        self.highlight_picker = ColumnPicker(r2, self.highlight_var, "ไฮไลต์คอลัมน์:", self.canvas)
        self.highlight_picker.pack(fill=tk.X, pady=(4, 0))
        ttk.Label(r2, text="เลือกจากรายการ หรือพิมพ์ชื่อ (พิมพ์บางส่วนของชื่อก็ได้) แล้วกด Enter  /  กดที่ป้ายเพื่อเอาออก",
                  style="Muted.TLabel").pack(anchor="w", pady=(4, 0))

        self._build_customer_pairs(f)

    def _build_customer_pairs(self, f):
        """ส่วนกรอกคู่เลขลูกค้า OLD -> NEW (แยกจากคู่บัญชี) ใช้กับกฎ customer_equiv"""
        ttk.Separator(f).pack(fill=tk.X, pady=12)
        chead = ttk.Frame(f)
        chead.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(chead, text="คู่เลขลูกค้า OLD → NEW", style="Bold.TLabel").pack(side=tk.LEFT)
        ttk.Label(chead, textvariable=self.cust_info_var, style="Badge.TLabel").pack(
            side=tk.LEFT, padx=8)
        ttk.Label(f, text="1 บรรทัด = 1 คู่ (OLD NEW)  /  copy 2 คอลัมน์จาก Excel มาวางได้  /  "
                          "คั่นด้วย TAB , ; | -> หรือเว้นวรรค แบบเดียวกับคู่บัญชี",
                  style="Muted.TLabel").pack(anchor=tk.W, pady=(0, 4))
        cwrap = ttk.Frame(f)
        cwrap.pack(fill=tk.X)
        self.cust_text = tk.Text(cwrap, height=5, wrap=tk.NONE, undo=True,
                                 font=self._list_font(), relief=tk.FLAT,
                                 highlightthickness=1, highlightbackground=self.C_LINE,
                                 highlightcolor=self.C_LINE, padx=8, pady=6)
        csy = ttk.Scrollbar(cwrap, orient=tk.VERTICAL, command=self.cust_text.yview)
        self.cust_text.configure(yscrollcommand=csy.set)
        self.cust_text.pack(side=tk.LEFT, fill=tk.X, expand=True)
        csy.pack(side=tk.RIGHT, fill=tk.Y)
        for seq in ("<KeyRelease>", "<<Paste>>", "<<Cut>>", "<ButtonRelease-2>"):
            self.cust_text.bind(seq, lambda e: self.root.after_idle(self._update_cust_info),
                                add="+")

    def _customer_pairs_text(self) -> Tuple[List[Tuple[str, str]], List[str]]:
        return parse_pairs_text(self.cust_text.get("1.0", tk.END))

    def _update_cust_info(self) -> None:
        pairs, errors = self._customer_pairs_text()
        text = "{:,} คู่".format(len(pairs))
        if errors:
            text += ", ข้าม {:,} บรรทัด".format(len(errors))
        self.cust_info_var.set(text)

    def _set_customer_pairs(self, pairs: Sequence[Tuple[str, str]]) -> None:
        """เขียนคู่เลขลูกค้าลงช่องกรอก (บรรทัดละ OLD<TAB>NEW) เฉพาะเมื่อค่าต่างจากที่มีอยู่"""
        want = [tuple(p) for p in pairs]
        if self._customer_pairs_text()[0] != want:
            self.cust_text.delete("1.0", tk.END)
            self.cust_text.insert("1.0", "\n".join("{}\t{}".format(a, b) for a, b in want))
            self.cust_text.edit_reset()
        self._update_cust_info()

    def _toggle_advanced(self):
        self._advanced_open = not self._advanced_open
        if self._advanced_open:
            self.adv_btn.configure(text="ตั้งค่า / ไฟล์ config ▾", style="On.TButton")
            self.adv_frame.pack(fill=tk.X, pady=(0, 12), after=self._top_frame)
            self.root.update_idletasks()
            self._fit_scroll()
            self.root.update_idletasks()
            self.canvas.yview_moveto(0.0)
        else:
            self.adv_btn.configure(text="ตั้งค่า / ไฟล์ config ▸", style="TButton")
            self.adv_frame.pack_forget()
            self.root.update_idletasks()
            self._fit_scroll()

    def _run_bg(self, fn, on_done, on_error, owns_busy=False):
        """รัน fn(report) ในเธรดเบื้องหลัง แล้วเรียก on_done/on_error บน main thread ผ่าน _poll
        owns_busy=True: ถ้า callback โยน exception ให้คืนสถานะปุ่ม COMPARE / _busy"""
        if owns_busy:
            on_done, on_error = self._busy_guard(on_done), self._busy_guard(on_error)

        def target():
            def report(frac, msg):
                self._queue.put(("progress", frac, msg))
            try:
                self._queue.put(("done", on_done, fn(report)))
            except Exception as exc:
                self._queue.put(("error", on_error, exc, traceback.format_exc()))
        threading.Thread(target=target, daemon=True).start()

    def _busy_guard(self, callback):
        def guarded(*args):
            try:
                return callback(*args)
            except Exception:
                self._release_busy()
                raise
        return guarded

    def _release_busy(self):
        """คืนสถานะพร้อมเทียบ (ใช้เมื่อยกเลิก/ผิดพลาดระหว่างขั้นตอน COMPARE)"""
        self._busy = False
        try:
            self.compare_btn.configure(state=tk.NORMAL)
            self.progress_var.set(0)
        except tk.TclError:
            pass

    def _dispatch(self, item):
        if item[0] == "progress":
            self.progress_var.set(item[1] * 100)
            self.status_var.set(item[2])
        elif item[0] == "done":
            item[1](item[2])
        else:
            sys.stderr.write(item[3])
            item[1](item[2])

    def _callback_failed(self, exc):
        """callback บน main thread โยน exception: บันทึก traceback แล้วแจ้งผู้ใช้ (poll ยังทำงานต่อ)"""
        sys.stderr.write(traceback.format_exc())
        try:
            self.status_var.set("ผิดพลาด: {}".format(exc))
            messagebox.showerror("ผิดพลาด", "เกิดข้อผิดพลาดภายในโปรแกรม:\n{}".format(exc))
        except tk.TclError:
            pass

    def _poll(self):
        try:
            while True:
                try:
                    item = self._queue.get_nowait()
                except queue.Empty:
                    break
                try:
                    self._dispatch(item)
                except Exception as exc:
                    self._callback_failed(exc)
        finally:
            try:
                self._poll_job = self.root.after(100, self._poll)
            except tk.TclError:
                pass

    def _on_close(self):
        if getattr(self, "_boxes_job", None) is not None:
            try:
                self.root.after_cancel(self._boxes_job)
            except Exception:
                pass
            self._boxes_job = None
        for job in (self._poll_job, self._recompute_job):
            if job is not None:
                try:
                    self.root.after_cancel(job)
                except Exception:
                    pass
        self._poll_job = self._recompute_job = None
        self.root.destroy()

    def _browse(self):
        paths = filedialog.askopenfilenames(
            title="เลือกไฟล์ Excel (เลือกได้หลายไฟล์ - กด Ctrl ค้างไว้)",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if paths:
            self.add_files(list(paths))

    def add_files(self, paths):
        paths = [os.path.abspath(p) for p in paths]
        self.status_var.set("กำลังอ่านไฟล์...")
        self.progress_var.set(5)

        def work(report):
            loaded, errors = [], []
            for i, p in enumerate(paths):
                try:
                    loaded.append((p, read_workbook(p)))
                except Exception as exc:
                    errors.append("{}: {}".format(os.path.basename(p), exc))
                report(0.1 + 0.8 * (i + 1) / len(paths), "อ่าน {}".format(os.path.basename(p)))
            return loaded, errors

        self._run_bg(work, self._files_loaded,
                     lambda exc: messagebox.showerror("ผิดพลาด", str(exc)))

    def _files_loaded(self, payload):
        loaded, errors = payload
        for path, sds in loaded:
            self.sheets = [s for s in self.sheets if s.path != path]
            # ถ้า config กรองชื่อชีตแล้วไม่ตรงกับชีตไหนในไฟล์นี้เลย ให้ใช้ทุกชีต (ไม่งั้นไฟล์จะดูเหมือนไม่เข้า)
            filt = self.sheet_name_filter
            if filt is not None and not any(sd.sheet in filt for sd in sds):
                filt = None
            for sd in sds:
                self.sheets.append(sd)
                if sd.ident not in self.sheet_use:
                    self.sheet_use[sd.ident] = filt is None or sd.sheet in filt
        if loaded and not self.outdir_var.get().strip():
            self.outdir_var.set(os.path.dirname(loaded[0][0]))
        self.progress_var.set(100 if loaded else 0)
        if errors:
            messagebox.showerror("อ่านบางไฟล์ไม่สำเร็จ", "\n".join(errors))
        self._recompute(then=lambda: self._after_files_loaded(loaded))

    def _after_files_loaded(self, loaded):
        auto = None
        has_pairs = any(a or b for a, b in self.pairs)  # คู่จาก config ต้องไม่ถูกเขียนทับ
        # แต่ละไฟล์เทียบกันเองอยู่แล้ว (OLD/NEW อยู่ไฟล์เดียวกัน) จึงไม่แยก OLD/NEW ตามไฟล์อัตโนมัติ
        if False and loaded and self.accounts and not (self.sel_old or self.sel_new) and not has_pairs:
            auto = suggest_split_by_file(self.units, self.current_digits())
            if auto:
                self.sel_old, self.sel_new = set(auto[0]), set(auto[1])
                self._rebuild_pairs_from_selection()  # วาดรายการบัญชีให้เองใน _render_pairs (ไม่ต้องวาดซ้ำ)
        if auto:
            self.status_var.set("แยกให้อัตโนมัติ: OLD = ไฟล์แรก ({} บัญชี), NEW = ไฟล์ที่เหลือ ({} บัญชี) - ตรวจตารางคู่แล้วกด COMPARE"
                                .format(len(auto[0]), len(auto[1])))
        elif loaded:
            self.status_var.set("พบ {} เลขบัญชี - วางเลขบัญชีฝั่ง OLD / NEW ในช่อง (หรือเลือกจากรายการ) แล้วกด COMPARE"
                                .format(len(self.accounts)) if self.accounts
                                else "อ่านไฟล์แล้ว แต่ไม่พบเลขบัญชี - ดู \"ตั้งค่า\" เพื่อระบุคอลัมน์บัญชี")
        else:
            self.status_var.set("อ่านไฟล์ไม่สำเร็จ")

    def _selected_file_paths(self):
        paths = []
        for iid in self.sheet_tree.selection():
            path = self._iid_to_ident.get(iid, (None,))[0]
            if path and path not in paths:
                paths.append(path)
        return paths

    def _remove_selected_files(self):
        paths = self._selected_file_paths()
        if not paths:
            return
        self.sheets = [s for s in self.sheets if s.path not in paths]
        for k in [k for k in self.sheet_use if k[0] in paths]:
            del self.sheet_use[k]
        self._recompute()

    def _clear_files(self):
        self.sheets, self.sheet_use = [], {}
        self._recompute()

    def _selected_sheets(self):
        return [sd for sd in self.sheets if self.sheet_use.get(sd.ident, True)]

    def _sheet_click(self, event):
        if self.sheet_tree.identify("region", event.x, event.y) != "cell":
            return
        if self.sheet_tree.identify_column(event.x) != "#1":
            return
        iid = self.sheet_tree.identify_row(event.y)
        ident = self._iid_to_ident.get(iid)
        if ident:
            self.sheet_use[ident] = not self.sheet_use.get(ident, True)
            self._recompute()
            return "break"

    def _sheet_selected(self, _event=None):
        names = []
        for iid in self.sheet_tree.selection():
            ident = self._iid_to_ident.get(iid)
            for u in self.units:
                if u.sd.ident == ident:
                    for h in u.headers:
                        if h not in names:
                            names.append(h)
        self.acct_combo["values"] = names

    def _selected_sheet_names(self):
        out = []
        for iid in self.sheet_tree.selection():
            ident = self._iid_to_ident.get(iid)
            if ident and ident[1] not in out:
                out.append(ident[1])
        return out

    def _apply_account_col(self):
        col = self.acct_combo.get().strip()
        names = self._selected_sheet_names()
        if not names or not col:
            messagebox.showinfo("คอลัมน์บัญชี",
                                "เลือกชีตในตาราง แล้วเลือก/พิมพ์ชื่อคอลัมน์เลขบัญชี")
            return
        for n in names:
            self.account_overrides[n] = col
        self._recompute()

    def _clear_account_col(self):
        for n in self._selected_sheet_names():
            self.account_overrides.pop(n, None)
        self._recompute()

    def current_options(self):
        return normalize_options({
            "digits": self.digits_var.get().strip() or 0,
            "header_row": self.header_var.get().strip() or None,
            "ignore": self.ignore_var.get(),
            "highlight": self.highlight_var.get(),
            "old_label": self.old_label_var.get(),
            "new_label": self.new_label_var.get(),
            "numeric_equiv": self.numeric_var.get(),
            "null_as_empty": self.null_var.get(),
            "date_equiv": self.dateeq_var.get(),
            "account_equiv": self.accteq_var.get(),
            "customer_equiv": self.custeq_var.get(),
            "customer_pairs": self._customer_pairs_text()[0],
            "date_column": self.datecol_var.get(),
            "skip_duplicate_sheets": self.skipdup_var.get(),
            "pool_all_sheets": self.pool_var.get(),
            "account_columns": dict(self.account_overrides),
            "sheets": [sd.sheet for sd in self._selected_sheets()] or None,
        })

    def apply_options(self, o):
        """ใส่ค่าตั้งจาก config ลงหน้าจอ เฉพาะ key ที่มีใน config
        ไม่แตะชีตที่เลือก / คอลัมน์บัญชีรายชีต"""
        o = normalize_options(dict(self.current_options(), **o))
        self.digits_var.set(str(o["digits"] or 0))
        self.header_var.set("" if o["header_row"] is None else str(o["header_row"]))
        self.ignore_var.set(", ".join(o["ignore"]))
        self.highlight_var.set(", ".join(o["highlight"]))
        self.old_label_var.set(o["old_label"])
        self.new_label_var.set(o["new_label"])
        self.numeric_var.set(o["numeric_equiv"])
        self.null_var.set(o["null_as_empty"])
        self.dateeq_var.set(o["date_equiv"])
        self.accteq_var.set(o["account_equiv"])
        self.custeq_var.set(o["customer_equiv"])
        self._set_customer_pairs(o["customer_pairs"])
        self.datecol_var.set(o["date_column"] or "")
        self.skipdup_var.set(o["skip_duplicate_sheets"])
        self.pool_var.set(o["pool_all_sheets"])

    def current_digits(self):
        try:
            return normalize_options({"digits": self.digits_var.get().strip() or 0})["digits"]
        except ValueError:
            return DEFAULT_DIGITS

    def _schedule_recompute(self):
        if self._recompute_job is not None:
            try:
                self.root.after_cancel(self._recompute_job)
            except Exception:
                pass
        self._recompute_job = self.root.after(300, self._recompute)

    def _recompute(self, then=None):
        if self._recompute_job is not None:
            try:
                self.root.after_cancel(self._recompute_job)
            except Exception:
                pass
            self._recompute_job = None
        try:
            opts = self.current_options()
        except ValueError as exc:
            self.status_var.set("ค่าตั้งไม่ถูกต้อง: {}".format(exc))
            return
        opts["sheets"] = None
        selected = self._selected_sheets()
        self._recompute_gen += 1
        gen = self._recompute_gen
        if then is not None:  # เก็บไว้ทำเมื่อรอบล่าสุดเสร็จ (ถ้ารอบนี้ถูกแทนที่ ก็ยังไม่หาย)
            self._recompute_then.append(then)

        def work(_report=None):
            units = prepare_units(selected, opts)
            accounts = scan_accounts(units, opts["digits"])
            # ทำดัชนีในเธรดเบื้องหลังด้วย (บัญชีหลายแสนรายการ ถ้าทำบนหน้าจอจะค้าง)
            return (units, accounts, {a["key"]: a for a in accounts},
                    AccountLookup(accounts, opts["digits"]))

        def done(result):
            if gen != self._recompute_gen:  # มีการคำนวณรอบใหม่กว่าแล้ว ทิ้งผลเก่า
                return
            if self.status_var.get() == self.MSG_SCANNING:
                self.status_var.set(self._status_before_scan)
            self.units, self.accounts, self.account_index, self.account_lookup = result
            self._apply_recompute()
            pending, self._recompute_then = self._recompute_then, []
            for fn in pending:
                fn()

        def failed(exc):
            if gen != self._recompute_gen:
                return
            self._recompute_then = []
            self.status_var.set("ค่าตั้งไม่ถูกต้อง: {}".format(exc) if isinstance(exc, ValueError)
                                else "หาเลขบัญชีไม่สำเร็จ: {}".format(exc))

        if sum(len(sd.rows) for sd in selected) < self.BG_RECOMPUTE_ROWS:
            try:
                result = work()
            except ValueError as exc:
                failed(exc)
                return
            done(result)
            return
        # ข้อมูลเยอะ: คำนวณเบื้องหลัง หน้าจอจะไม่ค้าง
        if self.status_var.get() != self.MSG_SCANNING:
            self._status_before_scan = self.status_var.get()
        self.status_var.set(self.MSG_SCANNING)
        self._run_bg(work, done, failed)

    MSG_SCANNING = "กำลังหาเลขบัญชีในไฟล์... (ใช้หน้าจอต่อได้)"
    BG_RECOMPUTE_ROWS = 20000  # แถวรวมเกินนี้ -> หาเลขบัญชีเบื้องหลัง

    def _apply_recompute(self):
        """เอาผล prepare_units/scan_accounts (self.units/self.accounts) ไปแสดงบนหน้าจอ"""
        names = sorted({sd.file for sd in self._selected_sheets()})
        self.files_var.set(
            "ยังไม่ได้เลือกไฟล์" if not self.sheets else
            "{} ไฟล์ ({}) / {} ชีต / พบ {} เลขบัญชี".format(
                len(names), ", ".join(names) if len(names) <= 2 else "{} ...".format(names[0]),
                len(self._selected_sheets()), len(self.accounts)))
        names = []
        for u in self.units:
            for h in u.headers:
                if h not in names:
                    names.append(h)
        self.ignore_picker.set_choices(names)
        self.highlight_picker.set_choices(names)
        self.datecol_search.set_choices(names)
        self._render_sheets()
        self._render_pairs()
        self._sheet_selected()

    def _render_sheets(self):
        tree = self.sheet_tree
        keep = set(self._iid_to_ident[i] for i in tree.selection() if i in self._iid_to_ident)
        tree.delete(*tree.get_children())
        self._iid_to_ident = {}
        by_ident = {u.sd.ident: u for u in self.units}
        for n, sd in enumerate(self.sheets):
            iid = "s{}".format(n)
            self._iid_to_ident[iid] = sd.ident
            used = self.sheet_use.get(sd.ident, True)
            u = by_ident.get(sd.ident)
            if not used:
                status, acct = "ไม่ได้เลือก", ""
            elif u is None:
                status, acct = "", ""
            elif u.skip:
                status, acct = "ข้าม: " + u.skip, u.account_name or ""
            else:
                status = "OK - พบ {} เลขบัญชี (หัวตารางแถว {})".format(u.n_accounts, u.header_row)
                if u.note:
                    status += "  [{}]".format(u.note)
                acct = u.account_name or ""
            if sd.sheet in self.account_overrides and used and u is not None \
                    and u.account_name == self.account_overrides[sd.sheet]:
                acct += "  (กำหนดเอง)"
            tree.insert("", tk.END, iid=iid, values=(
                self.CHECK_ON if used else self.CHECK_OFF, sd.file, sd.sheet,
                len(sd.rows), acct, status))
            if sd.ident in keep:
                tree.selection_add(iid)

    TINT_OLD, TINT_NEW = "#cfe8ff", "#ffe0b8"

    def _render_accounts(self):
        needle = self.filter_var.get().strip().lower()
        self.visible = []
        for a in self.accounts:
            if needle and needle not in a["display"].lower() and needle not in a["key"]:
                continue
            self.visible.append(a)
            if len(self.visible) >= self.MAX_ACCOUNT_ROWS:
                break
        digits = self.current_digits()
        old_no, new_no = {}, {}
        for i, (po, pn) in enumerate(self.pairs):
            for text, table in ((po, old_no), (pn, new_no)):
                k = AccountNormalizer.key(text, digits) if text.strip() else ""
                if k and k not in table:
                    table[k] = i + 1
        lb = self.lb
        lb.delete(0, tk.END)
        lines, tints = [], []
        for i, a in enumerate(self.visible):
            k = a["key"]
            if k in old_no:
                tag = "OLD {:<3}".format(old_no[k])
                tints.append((i, self.TINT_OLD))
            elif k in new_no:
                tag = "NEW {:<3}".format(new_no[k])
                tints.append((i, self.TINT_NEW))
            else:
                tag = "        "
            lines.append("{}  {}   x{}".format(tag, a["display"], a["rows"]))
        if lines:
            lb.insert(tk.END, *lines)  # เพิ่มทีเดียว เร็วกว่าเพิ่มทีละแถวมาก
        for i, tint in tints:
            lb.itemconfigure(i, background=tint)
        self._update_sel_info()

    def _highlighted_keys(self):
        return [self.visible[i]["key"] for i in self.lb.curselection() if i < len(self.visible)]

    def _assign(self, side):
        keys = self._highlighted_keys()
        if not keys:
            self.status_var.set("ยังไม่ได้ไฮไลต์แถวในรายการ - ลากคลุมหรือ Shift+คลิกก่อน")
            return
        mine, other = (self.sel_old, self.sel_new) if side == 0 else (self.sel_new, self.sel_old)
        for k in keys:
            mine.add(k)
            other.discard(k)
        self._rebuild_pairs_from_selection()

    def _unassign(self):
        keys = self._highlighted_keys()
        for k in keys:
            self.sel_old.discard(k)
            self.sel_new.discard(k)
        self._rebuild_pairs_from_selection()

    def _clear_selection(self):
        self.sel_old.clear()
        self.sel_new.clear()
        self.pairs = []
        self._render_pairs()

    def _update_sel_info(self):
        rest = len(self.accounts) - len(self.sel_old | self.sel_new)
        self.sel_info_var.set("OLD {}  |  NEW {}  |  ยังไม่ได้ใช้ {}".format(
            len(self.sel_old), len(self.sel_new), max(rest, 0)))

    def _rebuild_pairs_from_selection(self):
        olds = [a["display"] for a in self.accounts if a["key"] in self.sel_old]
        news = [a["display"] for a in self.accounts if a["key"] in self.sel_new]
        self.pairs = build_pairs(olds, news)
        self._update_sel_info()
        self._render_pairs()

    def _pair_status(self, old, new, digits=None):
        if not old.strip() or not new.strip():
            return "ยังไม่มีคู่ (ฝั่งตรงข้ามว่าง) - จะถูกข้าม"
        if digits is None:
            digits = self.current_digits()
        ko, kn = AccountNormalizer.key(old, digits), AccountNormalizer.key(new, digits)
        if not ko or not kn:
            return "เลขบัญชีไม่ถูกต้อง"
        if not self.sheets:
            return ""
        a, b = self.account_lookup.find(old), self.account_lookup.find(new)
        if a is None and b is None:
            return "ไม่พบทั้งสองฝั่งในไฟล์"
        if a is None:
            return "ไม่พบฝั่ง OLD ในไฟล์"
        if b is None:
            return "ไม่พบฝั่ง NEW ในไฟล์"
        return "พบ OLD {} แถว / NEW {} แถว".format(a["rows"], b["rows"])

    def _render_pairs(self):
        self._close_editor(commit=False)
        tree = self.pair_tree
        keep = set(tree.selection())
        tree.delete(*tree.get_children())
        digits = self.current_digits()
        for i, (old, new) in enumerate(self.pairs):
            status = self._pair_status(old, new, digits)
            bad = status.startswith(("ยังไม่มีคู่", "เลขบัญชีไม่ถูกต้อง", "ไม่พบ"))
            tree.insert("", tk.END, iid=str(i), tags=("bad",) if bad else (),
                        values=(i + 1, old, new, status))
        keep_ids = [i for i in keep if tree.exists(i)]
        if keep_ids:
            tree.selection_set(keep_ids)
        uniq, valid, ignored = dedupe_pairs(self.pairs, digits)
        text = "{} คู่".format(len(uniq))
        if valid != len(uniq):
            text += " (ซ้ำ {} แถว)".format(valid - len(uniq))
        if ignored:
            text += "   [!] {} แถวไม่ครบคู่ - จำนวนสองฝั่งไม่เท่ากัน".format(ignored)
        self.pairs_info_var.set(text)
        digits = self.current_digits()
        find = self.account_lookup.find
        self.sel_old = {a["key"] for a in (find(p[0]) for p in self.pairs if p[0].strip()) if a}
        self.sel_new = {a["key"] for a in (find(p[1]) for p in self.pairs if p[1].strip()) if a}
        if not self._typing:
            self._sync_boxes()
        self.old_count_var.set("{} บัญชี".format(sum(1 for p in self.pairs if p[0].strip())))
        self.new_count_var.set("{} บัญชี".format(sum(1 for p in self.pairs if p[1].strip())))
        self._render_accounts()

    def _selected_pair_indices(self):
        return sorted(int(i) for i in self.pair_tree.selection())

    def _delete_pairs(self):
        idx = set(self._selected_pair_indices())
        if idx:
            self.pairs = [p for i, p in enumerate(self.pairs) if i not in idx]
            self._render_pairs()

    def _swap_selected(self):
        swap_pairs(self.pairs, self._selected_pair_indices() or None)
        self._render_pairs()

    def _pair_double(self, event):
        tree = self.pair_tree
        row, col = tree.identify_row(event.y), tree.identify_column(event.x)
        if not row or col not in ("#2", "#3"):
            return
        self._close_editor(commit=True)
        bbox = tree.bbox(row, col)
        if not bbox:
            return
        x, y, w, h = bbox
        side = 0 if col == "#2" else 1
        entry = ttk.Entry(tree)
        entry.insert(0, self.pairs[int(row)][side])
        entry.place(x=x, y=y, width=w, height=h)
        entry.focus_set()
        entry.select_range(0, tk.END)
        self._editor = (entry, int(row), side)
        entry.bind("<Return>", lambda e: self._close_editor(commit=True))
        entry.bind("<Escape>", lambda e: self._close_editor(commit=False))
        entry.bind("<FocusOut>", lambda e: self._close_editor(commit=True))

    def _close_editor(self, commit):
        if not self._editor:
            return
        entry, row, side = self._editor
        self._editor = None
        text = entry.get().strip()
        entry.destroy()
        if commit and 0 <= row < len(self.pairs) and self.pairs[row][side] != text:
            self.pairs[row][side] = text
            self._render_pairs()

    def _paste_dialog(self):
        win = tk.Toplevel(self.root)
        win.title("วางหลายคู่")
        win.transient(self.root)
        win.configure(background=self.C_CARD)
        ttk.Label(win, text="วางหลายคู่", style="Step.TLabel", padding=(16, 14, 16, 0)).pack(
            anchor=tk.W)
        ttk.Label(win, padding=(16, 4, 16, 10), justify=tk.LEFT, style="Muted.TLabel", text=(
            "วางคู่บัญชี 1 บรรทัดต่อ 1 คู่  (OLD แล้วตามด้วย NEW)\n"
            "คั่นด้วย Tab / , / ; / -> / เว้นวรรค - copy 2 คอลัมน์จาก Excel มาวางได้เลย")
        ).pack(anchor=tk.W)
        bar = ttk.Frame(win, padding=(16, 10))
        bar.pack(side=tk.BOTTOM, fill=tk.X)
        msg = tk.StringVar()
        ttk.Label(win, textvariable=msg, foreground=self.C_BAD, padding=(16, 4)).pack(
            side=tk.BOTTOM, anchor=tk.W)
        text = tk.Text(win, width=60, height=14, font=self._list_font(), relief=tk.FLAT,
                       highlightthickness=1, highlightbackground="#8DB4EA",
                       highlightcolor=self.C_PRIMARY, padx=10, pady=8)
        text.pack(fill=tk.BOTH, expand=True, padx=16)

        def add():
            pairs, errors = parse_pairs_text(text.get("1.0", tk.END))
            for a, b in pairs:
                self.pairs.append([a, b])
            self._render_pairs()
            if errors:
                msg.set("เพิ่ม {} คู่  แต่มี {} บรรทัดที่ข้าม:\n{}".format(
                    len(pairs), len(errors), "\n".join(errors[:5])))
            elif not pairs:
                msg.set("ไม่พบคู่บัญชีในข้อความที่วาง")
            else:
                win.destroy()
        ttk.Button(bar, text="เพิ่มคู่เหล่านี้", style="Primary.TButton", command=add).pack(
            side=tk.RIGHT)
        ttk.Button(bar, text="ปิด", command=win.destroy).pack(side=tk.RIGHT, padx=6)
        text.focus_set()

    def _load_pairs(self):
        path = filedialog.askopenfilename(
            title="เปิดไฟล์คู่บัญชี", filetypes=[("Text/CSV", "*.txt *.csv"), ("All files", "*.*")])
        if not path:
            return
        pairs, errors = load_pairs_file(path)
        for a, b in pairs:
            self.pairs.append([a, b])
        self._render_pairs()
        if errors:
            messagebox.showwarning("บางบรรทัดข้าม", "\n".join(errors[:10]))

    def _save_pairs(self):
        path = filedialog.asksaveasfilename(
            title="บันทึกคู่บัญชี", defaultextension=".txt",
            filetypes=[("Text", "*.txt"), ("CSV", "*.csv")])
        if path:
            save_pairs_file(path, [tuple(p) for p in self.pairs])

    def _save_config(self):
        path = filedialog.asksaveasfilename(
            title="บันทึกค่า (config)", defaultextension=".json",
            filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            save_config(path, self.current_options(), [tuple(p) for p in self.pairs])
            self.status_var.set("บันทึก config แล้ว: {}".format(path))
        except Exception as exc:
            messagebox.showerror("ผิดพลาด", str(exc))

    def _load_config(self):
        path = filedialog.askopenfilename(
            title="โหลดค่า (config)", filetypes=[("JSON", "*.json"), ("All files", "*.*")])
        if path:
            self.load_config_file(path)

    def load_config_file(self, path):
        try:
            opts, pairs = load_config(path)
        except ValueError as exc:
            messagebox.showerror("ผิดพลาด", str(exc))
            return
        self.apply_options(opts)  # ค่าตั้งในหน้าจอ (ไม่รวมชีต)
        self.sel_old.clear()
        self.sel_new.clear()
        self.pairs = [list(p) for p in pairs]
        self.status_var.set("โหลด config แล้ว ({} คู่)".format(len(pairs)))
        self._recompute()

    def _browse_outdir(self):
        path = filedialog.askdirectory(title="เลือกโฟลเดอร์เก็บรายงาน")
        if path:
            self.outdir_var.set(path)

    def _set_result(self, text):
        self.result_text.configure(state=tk.NORMAL)
        self.result_text.delete("1.0", tk.END)
        self.result_text.insert("1.0", text)
        self.result_text.configure(state=tk.DISABLED)

    def _compare(self):
        if self._busy:
            return
        self._close_editor(commit=True)
        selected = self._selected_sheets()
        if not selected:
            messagebox.showerror("ผิดพลาด", "กรุณาเลือกไฟล์ Excel ก่อน (ปุ่มซ้ายบน)")
            return
        try:
            opts = self.current_options()
        except ValueError as exc:
            messagebox.showerror("ค่าตั้งไม่ถูกต้อง", str(exc))
            return
        opts["sheets"] = None
        uniq, valid, ignored = dedupe_pairs(self.pairs, opts["digits"])
        if not uniq:
            messagebox.showerror("ผิดพลาด", MSG_NO_PAIRS)
            return
        out_dir = self.outdir_var.get().strip() or None
        pairs = [tuple(p) for p in self.pairs]
        paths = []
        for sd in selected:
            if sd.path not in paths:
                paths.append(sd.path)

        job = {"selected": selected, "pairs": pairs, "opts": opts,
               "out_dir": out_dir, "paths": paths}
        self._busy = True
        self.compare_btn.configure(state=tk.DISABLED)
        self.status_var.set(MSG_PREPARING_PREVIEW)
        self.progress_var.set(2)

        def work(report):
            report(0.02, MSG_PREPARING_PREVIEW)
            return preview_pairs(selected, pairs, opts)

        self._run_bg(work, lambda preview: self._preview_ready(job, preview),
                     self._preview_failed, owns_busy=True)

    def _preview_ready(self, job, preview):
        """preview_pairs เสร็จ (main thread): เปิดหน้าตรวจคู่ผ่าน after เพื่อไม่ให้ wait_window
        ค้างอยู่ใน _poll (poll ต้องทำงานต่อระหว่างที่หน้าต่างเปิด)"""
        self.status_var.set("ตรวจคู่บัญชีก่อนเทียบ")
        self.progress_var.set(0)
        self.root.after(1, lambda: self._show_confirm(job, preview))

    def _preview_failed(self, exc):
        self._release_busy()
        self.status_var.set("ผิดพลาด")
        messagebox.showerror("ผิดพลาด", "แสดงตัวอย่างคู่บัญชีไม่ได้:\n{}".format(exc))

    def _show_confirm(self, job, preview):
        try:
            ok, opts = self._confirm_pairs(job["selected"], job["pairs"], job["opts"], preview)
        except Exception as exc:
            sys.stderr.write(traceback.format_exc())
            self._preview_failed(exc)
            return
        if not ok:
            self._release_busy()
            self.status_var.set("ยกเลิกการเทียบ")
            return
        try:
            self._start_analyze(job, opts)
        except Exception as exc:
            sys.stderr.write(traceback.format_exc())
            self._compare_failed(exc)

    def _start_analyze(self, job, opts):
        selected, pairs = job["selected"], job["pairs"]
        paths, out_dir = job["paths"], job["out_dir"]
        self.status_var.set("กำลังเทียบ...")
        self.progress_var.set(5)

        def work(report):
            report(0.05, "กำลังเทียบ...")
            res = analyze(selected, pairs, opts, progress=report)
            report(0.92, "กำลังเขียนรายงาน...")
            out = ReportWriter.build_path(paths, out_dir)
            ReportWriter.write(res, out)
            res["report_path"] = out
            return res

        self._run_bg(work, self._compare_done, self._compare_failed, owns_busy=True)

    def _confirm_pairs(self, selected, pairs, opts, preview=None):
        """หน้าต่างตรวจคู่บัญชีก่อนเทียบ (อ้างอิงคู่จาก config/ที่กรอก)
        แต่ละคู่บัญชีแตกเป็นแถวตาม table (ชีต) ที่พบ  คอลัมน์สุดท้าย = ชื่อ table
        ถ้าใน table เดียวมีหลายแถว (หลายค่า) จะแตกเป็นหลายบรรทัด และเลือกสลับคู่ OLD/NEW ได้
        4 ช่องที่คลิกแก้ได้: OLD field | OLD value | NEW field | NEW value
        -> (ok, opts)  opts["pinned_rows"][pair_index] = [(old_rowid|None, new_rowid|None), ...]
        preview: ผลของ preview_pairs ที่คิดไว้แล้ว (จากเธรดเบื้องหลัง) ถ้า None จะคิดที่นี่"""
        NONE = "(ว่าง)"
        if preview is None:
            preview = preview_pairs(selected, pairs, opts)
        acct_swap = _make_value_swap(pairs, opts)
        pool = opts["pool_all_sheets"]
        state = {"ok": False}

        def disp(hit, field):
            return cell_display(hit["values"].get(field, "")).strip()

        # ---- สร้าง group = (คู่บัญชี, table) ----
        groups = []
        for i, p in enumerate(preview):
            order = OrderedDict()
            for side in ("old", "new"):
                for h in p[side + "_hits"]:
                    key = h["path"] if pool else (h["path"], h["sheet"])
                    order.setdefault(key, {"old": [], "new": []})[side].append(h)
            if not order:
                groups.append({"pair": i, "old": [], "new": [], "rows": [
                    {"old": None, "new": None, "old_field": "", "new_field": ""}]})
                continue
            for g in order.values():
                n = max(len(g["old"]), len(g["new"]))
                rows = []
                for k in range(n):
                    rows.append({
                        "old": k if k < len(g["old"]) else None,
                        "new": k if k < len(g["new"]) else None,
                        "old_field": g["old"][0]["account_col"] if g["old"] else "",
                        "new_field": g["new"][0]["account_col"] if g["new"] else ""})
                groups.append({"pair": i, "old": g["old"], "new": g["new"], "rows": rows})

        # รายการที่ไม่พบทั้งคู่ / ไม่มี NEW / ไม่มี OLD ให้ไปอยู่ล่างสุดของตาราง
        def _bad_group(g):
            return any(r["old"] is None or r["new"] is None for r in g["rows"])

        for g in groups:  # จำค่าเริ่มต้นไว้ จะส่งเฉพาะคู่ที่ผู้ใช้แก้จริงไปเป็น pinned_rows
            g["initial"] = [(r["old"], r["new"]) for r in g["rows"]]
        bad_pairs = set(g["pair"] for g in groups if _bad_group(g))
        groups.sort(key=lambda g: (g["pair"] in bad_pairs, g["pair"], _bad_group(g)))

        def hit_of(g, row, side):
            idx = row[side]
            return None if idx is None else g[side][idx]

        def label(g, row, side):
            h = hit_of(g, row, side)
            if h is None:
                return "-"
            v = disp(h, row[side + "_field"]) or "(ค่าว่าง)"
            return v if len(g[side]) < 2 else "{}  [แถว {}]".format(v, h["row"])

        def table_text(g, row):
            p = preview[g["pair"]]
            oh, nh = hit_of(g, row, "old"), hit_of(g, row, "new")
            if not p["old_hits"] or not p["new_hits"]:
                return ("ไม่พบ OLD" if p["new_hits"] else "ไม่พบ NEW") if \
                    (p["old_hits"] or p["new_hits"]) else "ไม่พบทั้งคู่"
            if oh and nh:
                return oh["sheet"] if oh["sheet"] == nh["sheet"] else \
                    "{} <-> {}".format(oh["sheet"], nh["sheet"])
            h = oh or nh
            return "{}  (ไม่มี {})".format(h["sheet"], "NEW" if oh else "OLD")

        win = tk.Toplevel(self.root)
        win.title("ตรวจคู่บัญชีก่อนเทียบ")
        win.transient(self.root)
        win.geometry("1450x{}".format(max(400, min(700, win.winfo_screenheight() - 120))))
        win.grab_set()
        win.configure(background=self.C_CARD)

        n_bad = sum(1 for p in preview if not p["old_hits"] or not p["new_hits"])
        head = "ตรวจสอบคู่บัญชี {} คู่  ({} รายการตาม table)".format(
            len(preview), sum(len(g["rows"]) for g in groups))
        if n_bad:
            head += "   [!] {} คู่ไม่พบเลขบัญชีบางฝั่ง (สีแดง)".format(n_bad)
        ttk.Label(win, text=head, style="Step.TLabel", padding=(16, 12, 16, 2),
                  foreground=self.C_BAD if n_bad else self.C_TEXT).pack(anchor=tk.W)
        ttk.Label(win, padding=(16, 0, 16, 8), style="Muted.TLabel", text=(
            "เลือก table ด้านซ้ายเพื่อดูเฉพาะคู่บัญชีใน table นั้น  คลิกช่อง Field / Value เพื่อเปลี่ยน  "
            "ถ้า table นั้นมีหลายค่า เลือก Value ของ OLD/NEW เพื่อสลับคู่กันได้")).pack(anchor=tk.W)

        bar = ttk.Frame(win, padding=(16, 10))
        bar.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Separator(win).pack(side=tk.BOTTOM, fill=tk.X)
        paned = ttk.PanedWindow(win, orient=tk.VERTICAL)
        paned.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=16, pady=(0, 10))

        # ---- ส่วนบน: ซ้าย = รายชื่อ table (กลุ่มหลัก) · ขวา = คู่บัญชีใน table ที่เลือก ----
        hpaned = ttk.PanedWindow(paned, orient=tk.HORIZONTAL)
        side_fr = ttk.Frame(hpaned)
        ttk.Label(side_fr, text="Table", style="Step.TLabel",
                  padding=(2, 0, 0, 4)).pack(side=tk.TOP, anchor=tk.W)
        tbl = ttk.Treeview(side_fr, columns=("name", "n", "bad"), show="headings",
                           selectmode="browse")
        for c, t, w, a in (("name", "ชื่อ table", 230, tk.W), ("n", "คู่", 50, tk.E),
                           ("bad", "ไม่ครบ", 60, tk.E)):
            tbl.heading(c, text=t, anchor=a)
            tbl.column(c, width=w, anchor=a, stretch=(c == "name"))
        tsb = ttk.Scrollbar(side_fr, orient=tk.VERTICAL, command=tbl.yview)
        tbl.configure(yscrollcommand=tsb.set)
        tbl.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tsb.pack(side=tk.RIGHT, fill=tk.Y)
        tbl.tag_configure("all", font=("", 9, "bold"))
        tbl.tag_configure("bad", foreground=self.C_BAD)
        hpaned.add(side_fr, weight=0)

        top = ttk.Frame(hpaned)
        title_var = tk.StringVar()
        ttk.Label(top, textvariable=title_var, style="Step.TLabel",
                  padding=(2, 0, 0, 4)).pack(side=tk.TOP, anchor=tk.W)
        cols = ("no", "old_field", "old_value", "new_field", "new_value", "table")
        tree = ttk.Treeview(top, columns=cols, show="headings", selectmode="browse")
        for c, t, w in (("no", "#", 40),
                        ("old_field", "OLD field", 200), ("old_value", "OLD value", 220),
                        ("new_field", "NEW field", 200), ("new_value", "NEW value", 220),
                        ("table", "Table", 220)):
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=tk.W, stretch=(c != "no"))
        sb = ttk.Scrollbar(top, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        tree.tag_configure("bad", background="#FDECEC", foreground=self.C_BAD)
        tree.tag_configure("first", background="#F2F7FC")
        hpaned.add(top, weight=1)
        paned.add(hpaned, weight=1)

        bottom = ttk.Frame(paned)
        detail = ttk.Treeview(bottom, columns=("field", "old", "new"), show="headings",
                              selectmode="extended")

        def _copy_text(text):
            win.clipboard_clear()
            win.clipboard_append(text)

        # ---- เลือกข้อมูลแบบช่อง (แบบ Excel) ----
        # คลิก = เลือกช่องเดียว · ลากเมาส์ = คลุมหลายช่อง · Shift+คลิก = ขยายช่วง
        # ดับเบิลคลิก = เลือกทั้งแถว · Ctrl+C = copy ช่วงที่คลุม
        DCOLS = ("field", "old", "new")
        csel = {"a": None, "b": None, "drag": False, "dir": 0, "auto": None, "job": None}
        cell_pool = []
        cell_font = ttk.Style().lookup("Treeview", "font") or "TkDefaultFont"

        def _local(e):
            # ใช้พิกัดจอ เพื่อให้ใช้ได้ทั้ง event จาก Treeview และจากป้ายไฮไลต์ที่วางทับ
            return e.x_root - detail.winfo_rootx(), e.y_root - detail.winfo_rooty()

        def col_at(x):
            c = detail.identify_column(x)
            if c[1:].isdigit() and int(c[1:]) >= 1:
                return min(int(c[1:]) - 1, len(DCOLS) - 1)
            return 0 if x < detail.winfo_width() / 2 else len(DCOLS) - 1

        def sel_box():
            if csel["a"] is None:
                return None
            (r1, c1), (r2, c2) = csel["a"], csel["b"]
            return min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)

        def render_cells():
            csel["job"] = None
            used = 0
            box = sel_box()
            rows = detail.get_children()
            if box and rows:
                r1, r2, c1, c2 = box
                for r in range(r1, min(r2, len(rows) - 1) + 1):
                    vals = detail.item(rows[r], "values")
                    bold = "title" in detail.item(rows[r], "tags")
                    for c in range(c1, c2 + 1):
                        bb = detail.bbox(rows[r], "#{}".format(c + 1))
                        if not bb:
                            continue
                        if used == len(cell_pool):
                            lb = tk.Label(detail, anchor=tk.W, bg="#CCE4F7", fg="black",
                                          padx=3, bd=0, highlightthickness=0)
                            lb.bind("<Button-1>", on_press)
                            lb.bind("<B1-Motion>", on_motion)
                            lb.bind("<ButtonRelease-1>", on_release)
                            lb.bind("<Double-1>", on_double_click)
                            lb.bind("<Button-3>", detail_menu)
                            lb.bind("<MouseWheel>", lambda e: detail.yview_scroll(
                                int(-e.delta / 120), "units"))
                            cell_pool.append(lb)
                        lb = cell_pool[used]
                        used += 1
                        lb.configure(text=str(vals[c]) if c < len(vals) else "",
                                     font=("", 9, "bold") if bold else cell_font)
                        lb.place(x=bb[0], y=bb[1], width=bb[2], height=bb[3])
            for lb in cell_pool[used:]:
                lb.place_forget()

        def schedule_render(*_a):
            if csel["job"] is None:
                csel["job"] = detail.after_idle(render_cells)

        def set_cells(a, b):
            csel["a"], csel["b"] = a, b
            render_cells()

        def select_all_cells():
            n = len(detail.get_children())
            set_cells((0, 0), (n - 1, len(DCOLS) - 1)) if n else set_cells(None, None)

        def auto_scroll():
            csel["auto"] = None
            if not csel["drag"] or not csel["dir"]:
                return
            rows = detail.get_children()
            r = min(max(csel["b"][0] + csel["dir"], 0), len(rows) - 1)
            csel["b"] = (r, csel["b"][1])
            detail.see(rows[r])
            render_cells()
            csel["auto"] = detail.after(60, auto_scroll)

        def on_press(e):
            x, y = _local(e)
            if detail.identify_region(x, y) not in ("cell", "tree"):
                return None              # หัวคอลัมน์ / เส้นแบ่ง: ปล่อยให้ปรับความกว้างได้ตามปกติ
            row = detail.identify_row(y)
            detail.focus_set()
            if not row:
                return "break"
            cell = (detail.index(row), col_at(x))
            if e.state & 0x0001 and csel["a"] is not None:     # Shift+คลิก
                set_cells(csel["a"], cell)
            else:
                set_cells(cell, cell)
            csel["drag"] = True
            return "break"

        def on_motion(e):
            if not csel["drag"]:
                schedule_render()        # กำลังลากเส้นแบ่งคอลัมน์
                return None
            x, y = _local(e)
            c = col_at(x)
            row = detail.identify_row(y) if 0 <= y < detail.winfo_height() else ""
            if row and detail.identify_region(x, y) in ("cell", "tree"):
                csel["dir"] = 0
                set_cells(csel["a"], (detail.index(row), c))
            else:
                # ลากเลยขอบบน/ล่าง: เลื่อนตารางอัตโนมัติ
                csel["dir"] = -1 if y < detail.winfo_height() / 2 else 1
                set_cells(csel["a"], (csel["b"][0], c))
                if csel["auto"] is None:
                    csel["auto"] = detail.after(60, auto_scroll)
            return "break"

        def on_release(_e=None):
            csel["drag"] = False
            csel["dir"] = 0
            schedule_render()
            return None

        def on_double_click(e):
            x, y = _local(e)
            row = detail.identify_row(y)
            if not row or detail.identify_region(x, y) not in ("cell", "tree"):
                return None
            r = detail.index(row)
            csel["drag"] = False
            set_cells((r, 0), (r, len(DCOLS) - 1))
            return "break"

        def copy_rows(_e=None):
            rows = detail.get_children()
            box = sel_box()
            if box:
                r1, r2, c1, c2 = box
                rows = rows[r1:r2 + 1]
                cols = list(range(c1, c2 + 1))
            else:
                cols = list(range(len(DCOLS)))
            if not rows:
                return "break"
            _copy_text("\n".join(
                "\t".join(str(detail.item(i, "values")[j]) for j in cols) for i in rows))
            return "break"

        def copy_full_rows():
            box = sel_box()
            if box:
                set_cells((box[0], 0), (box[1], len(DCOLS) - 1))
            copy_rows()

        def detail_menu(e):
            x, y = _local(e)
            row = detail.identify_row(y)
            if row:
                r, c = detail.index(row), col_at(x)
                box = sel_box()
                if not box or not (box[0] <= r <= box[1] and box[2] <= c <= box[3]):
                    set_cells((r, c), (r, c))
            m = tk.Menu(detail, tearoff=0)
            m.add_command(label="Copy ช่องที่คลุม (Ctrl+C)", command=copy_rows)
            m.add_command(label="Copy ทั้งแถว", command=copy_full_rows)
            m.add_command(label="Copy ทั้งตาราง",
                          command=lambda: (select_all_cells(), copy_rows()))
            m.tk_popup(e.x_root, e.y_root)
            return "break"

        def on_ctrl_key(e):
            # ใช้ keycode (ตำแหน่งปุ่ม) เพื่อให้ใช้ได้แม้เปิดคีย์บอร์ดภาษาไทย
            if e.keycode == 67:      # C
                return copy_rows()
            if e.keycode == 65:      # A
                select_all_cells()
                return "break"

        detail.bind("<Control-KeyPress>", on_ctrl_key)
        detail.bind("<Button-1>", on_press)
        detail.bind("<B1-Motion>", on_motion)
        detail.bind("<ButtonRelease-1>", on_release)
        detail.bind("<Double-1>", on_double_click)
        detail.bind("<Button-3>", detail_menu)
        detail.bind("<Escape>", lambda _e: set_cells(None, None))
        detail.bind("<Configure>", schedule_render)
        for c, t, w in (("field", "Field", 230), ("old", "OLD", 340), ("new", "NEW", 340)):
            detail.heading(c, text=t)
            detail.column(c, width=w, anchor=tk.W)
        ttk.Label(bottom, style="Muted.TLabel", padding=(0, 4, 0, 0), text=(
            "คลิก = เลือกช่อง · ลากเมาส์ = คลุมหลายช่อง · ดับเบิลคลิก = เลือกทั้งแถว · "
            "Ctrl+C = copy · คลิกขวา = เมนู Copy · Ctrl+A เลือกทั้งหมด")).pack(
            side=tk.BOTTOM, anchor=tk.W)
        dsb = ttk.Scrollbar(bottom, orient=tk.VERTICAL, command=detail.yview)
        detail.configure(yscrollcommand=lambda *a: (dsb.set(*a), schedule_render()))
        detail.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        dsb.pack(side=tk.RIGHT, fill=tk.Y)
        detail.tag_configure("diff", background="#FFF2CC")
        detail.tag_configure("title", background="#DDEBF7", font=("", 9, "bold"))
        paned.add(bottom, weight=2)

        def row_values(gi, k):
            g = groups[gi]
            row = g["rows"][k]
            first = k == 0 and (gi == 0 or groups[gi - 1]["pair"] != g["pair"])
            return (g["pair"] + 1 if first else "",
                    row["old_field"] or "-", label(g, row, "old") if g["old"] else
                    preview[g["pair"]]["old"],
                    row["new_field"] or "-", label(g, row, "new") if g["new"] else
                    preview[g["pair"]]["new"],
                    table_text(g, row))

        def row_tags(gi, k):
            g = groups[gi]
            row = g["rows"][k]
            return ("bad",) if row["old"] is None or row["new"] is None else ()

        NOT_FOUND = "(ไม่พบเลขบัญชี)"

        def table_key(g, row):
            if row["old"] is None or row["new"] is None:
                return NOT_FOUND                   # ฝั่งใดฝั่งหนึ่งว่าง -> ไปกลุ่มไม่พบเลขบัญชี
            oh, nh = hit_of(g, row, "old"), hit_of(g, row, "new")
            if oh and nh and oh["sheet"] != nh["sheet"]:
                return "{} <-> {}".format(oh["sheet"], nh["sheet"])
            h = oh or nh
            if h is None:
                h = (g["old"] or g["new"] or [None])[0]
            return h["sheet"] if h else NOT_FOUND

        ALL = "__all__"
        view = {"table": None, "init": True}      # table None = ทั้งหมด

        def fill_tables():
            """เติมรายชื่อ table ด้านซ้าย พร้อมจำนวนคู่ / จำนวนที่ไม่ครบ"""
            buckets = OrderedDict()
            for gi, g in enumerate(groups):
                for k, row in enumerate(g["rows"]):
                    buckets.setdefault(table_key(g, row), []).append((gi, k))
            keep = tbl.selection()[0] if tbl.selection() else None
            for iid in tbl.get_children():
                tbl.delete(iid)
            n_bad_all = len(set(g["pair"] for gi, g in enumerate(groups)
                                for k in range(len(g["rows"])) if row_tags(gi, k)))
            tbl.insert("", tk.END, iid=ALL, tags=("all",),
                       values=("ทั้งหมด", len(preview), n_bad_all or ""))
            for name in sorted(buckets, key=lambda n: (n == NOT_FOUND, n)):
                items = buckets[name]
                n_pair = len(set(groups[gi]["pair"] for gi, _k in items))
                n_bad = len(set(groups[gi]["pair"] for gi, k in items if row_tags(gi, k)))
                tbl.insert("", tk.END, iid="t:" + name, tags=("bad",) if n_bad else (),
                           values=(name, n_pair, n_bad or ""))
            if view.pop("init", False) and len(tbl.get_children()) > 1:
                keep = tbl.get_children()[1]          # เปิดมาเลือก table แรกเป็นค่าหลัก
                view["table"] = keep[2:]
            sel = keep if keep and tbl.exists(keep) else (
                "t:" + view["table"] if view["table"] and tbl.exists("t:" + view["table"])
                else ALL)
            tbl.selection_set(sel)

        def rebuild(keep=None):
            """แสดงคู่บัญชีเฉพาะ table ที่เลือกด้านซ้าย (หรือทั้งหมด)"""
            close_editor()
            for iid in tree.get_children():
                tree.delete(iid)
            name = view["table"]
            tree.configure(displaycolumns=cols if name is None else cols[:-1])
            last_pair = None
            for gi, g in enumerate(groups):
                for k, row in enumerate(g["rows"]):
                    if name is not None and table_key(g, row) != name:
                        continue
                    v = list(row_values(gi, k))
                    v[0] = g["pair"] + 1 if g["pair"] != last_pair else ""
                    last_pair = g["pair"]
                    tree.insert("", tk.END, iid="{}:{}".format(gi, k),
                                tags=row_tags(gi, k), values=v)
            n = len(tree.get_children())
            title_var.set("ทุก table  ·  {} รายการ".format(n) if name is None else
                          "{}  ·  {} รายการ".format(name, n))
            if keep and tree.exists(keep):
                target = keep
            else:
                kids = tree.get_children()
                target = kids[0] if kids else None
            if target:
                tree.selection_set(target)
                tree.see(target)
            else:
                show_detail()

        def on_table_pick(_e=None):
            sel = tbl.selection()
            if not sel:
                return
            name = None if sel[0] == ALL else sel[0][2:]
            if name == view["table"] and tree.get_children():
                return
            view["table"] = name
            rebuild()

        def refresh_group(gi):
            keep = tree.selection()[0] if tree.selection() else None
            fill_tables()
            rebuild(keep=keep)

        tbl.bind("<<TreeviewSelect>>", on_table_pick)

        def show_detail(_event=None):
            set_cells(None, None)
            for iid in detail.get_children():
                detail.delete(iid)
            sel = tree.selection()
            if not sel or ":" not in sel[0]:
                return
            gi, k = (int(x) for x in sel[0].split(":"))
            g = groups[gi]
            row = g["rows"][k]
            o, w = hit_of(g, row, "old"), hit_of(g, row, "new")
            detail.insert("", tk.END, tags=("title",), values=(
                "{} -> {}".format(preview[g["pair"]]["old"], preview[g["pair"]]["new"]),
                "{} | {} | แถว {}".format(o["file"], o["sheet"], o["row"]) if o else "-",
                "{} | {} | แถว {}".format(w["file"], w["sheet"], w["row"]) if w else "-"))
            # รวมคอลัมน์ OLD/NEW ด้วย header_key (N_EOP_BAL กับ n_eop_bal = แถวเดียวกัน)
            o_vals = o["values"] if o else {}
            w_vals = w["values"] if w else {}
            w_by_key = {header_key(c): c for c in w_vals}
            rows_kv = []
            for c in o_vals:
                nc = w_by_key.pop(header_key(c), None)
                rows_kv.append((c, o_vals[c], w_vals[nc] if nc is not None else ""))
            rows_kv += [(c, "", w_vals[c]) for c in w_vals if header_key(c) in w_by_key]
            for c, ov, nv in rows_kv:
                same = values_equal(ov, nv, opts["numeric_equiv"], opts["null_as_empty"],
                                    opts["date_equiv"], acct_swap)
                detail.insert("", tk.END, tags=() if same else ("diff",),
                              values=(c, cell_display(ov), cell_display(nv)))

        editor = {"w": None}

        def close_editor(_e=None):
            if editor["w"] is not None:
                editor["w"].destroy()
                editor["w"] = None

        def on_click(event):
            close_editor()
            if tree.identify_region(event.x, event.y) != "cell":
                return
            iid = tree.identify_row(event.y)
            col = cols[int(tree.identify_column(event.x)[1:]) - 1]
            if not iid or ":" not in iid or \
                    col not in ("old_field", "old_value", "new_field", "new_value"):
                return
            gi, k = (int(x) for x in iid.split(":"))
            g = groups[gi]
            row = g["rows"][k]
            side, kind = col.split("_")
            hits = g[side]
            if not hits:
                return
            if kind == "field":
                h = hit_of(g, row, side) or hits[0]
                options, current = list(h["values"]), row[side + "_field"]
                index_of = None
            else:
                if len(hits) < 2 and row[side] is not None:
                    return  # มีค่าเดียว -> แสดงอย่างเดียว
                tmp = dict(row)
                options = []
                for j in range(len(hits)):
                    tmp[side] = j
                    options.append(label(g, tmp, side))
                options.append(NONE)
                current = label(g, row, side) if row[side] is not None else NONE
                index_of = options
            x, y, w, h_ = tree.bbox(iid, col)
            cb = ttk.Combobox(tree, values=options, state="readonly")
            cb.set(current)
            cb.place(x=x, y=y, width=max(w, 220), height=h_)
            editor["w"] = cb
            cb.focus_set()

            def pick(_e=None):
                v = cb.get()
                close_editor()
                if kind == "field":
                    row[side + "_field"] = v
                else:
                    j = index_of.index(v)
                    j = None if j >= len(hits) else j
                    if j is not None:  # ถ้าค่านี้ถูกใช้ในบรรทัดอื่นของ table เดียวกัน -> สลับกัน
                        for other in g["rows"]:
                            if other is not row and other[side] == j:
                                other[side] = row[side]
                                break
                    row[side] = j
                refresh_group(gi)
                if tree.exists(iid):
                    tree.selection_set(iid)
                show_detail()
            cb.bind("<<ComboboxSelected>>", pick)
            cb.bind("<Escape>", close_editor)

            # เปิด popup เอง และปิด editor ทิ้งเมื่อ popup ถูกปิด (เลือก/คลิกที่อื่น)
            # เพื่อให้คลิกช่องเดิมซ้ำแล้วเด้ง dropdown ใหม่ได้ทุกครั้ง
            def post():
                if editor["w"] is not cb:
                    return
                try:
                    pop = str(cb.tk.call("ttk::combobox::PopdownWindow", str(cb)))
                    cb.tk.call("ttk::combobox::Post", str(cb))
                except tk.TclError:
                    return

                def watch():
                    if editor["w"] is not cb:
                        return
                    try:
                        mapped = int(cb.tk.call("winfo", "ismapped", pop))
                    except tk.TclError:
                        return
                    if not mapped:
                        close_editor()
                    else:
                        cb.after(80, watch)
                cb.after(150, watch)
            cb.after(30, post)

        tree.bind("<<TreeviewSelect>>", show_detail)
        tree.bind("<Button-1>", on_click, add="+")
        tree.bind("<MouseWheel>", close_editor)

        def yes():
            state["ok"] = True
            win.destroy()
        ttk.Button(bar, text="No", command=win.destroy).pack(side=tk.RIGHT)
        ttk.Button(bar, text="Yes - เริ่มเทียบ", style="Primary.TButton", command=yes).pack(
            side=tk.RIGHT, padx=6)
        win.protocol("WM_DELETE_WINDOW", win.destroy)
        fill_tables()
        rebuild()
        win.wait_window()

        def rowid(h):
            return None if h is None else (h["path"], h["sheet"], h["row"])
        # คู่ที่ผู้ใช้ไม่ได้แก้ ปล่อยให้การเทียบจริงจับแถวเอง (วันที่/suffix/ความเหมือน)
        edited = {g["pair"] for g in groups
                  if [(r["old"], r["new"]) for r in g["rows"]] != g.get("initial")}
        pinned = {i: [] for i in edited}
        for g in groups:
            if g["pair"] not in edited:
                continue
            for row in g["rows"]:
                a, b = rowid(hit_of(g, row, "old")), rowid(hit_of(g, row, "new"))
                if a or b:
                    pinned[g["pair"]].append((a, b))
        o = dict(opts)
        o["pinned_rows"] = pinned
        return state["ok"], o

    def _compare_done(self, res):
        self._busy = False
        self.compare_btn.configure(state=tk.NORMAL)
        self.progress_var.set(100)
        self.last_report = res["report_path"]
        self.open_btn.configure(state=tk.NORMAL)
        self.status_var.set("เสร็จแล้ว: {} คู่ / ต่างกัน {} คู่  ->  {}".format(
            res["total_pairs"], res["total_differences"], os.path.basename(self.last_report)))
        self._set_result(format_summary(res, res["report_path"]))
        if self.autoopen_var.get():
            self._open_file(self.last_report)

    def _compare_failed(self, exc):
        self._busy = False
        self.compare_btn.configure(state=tk.NORMAL)
        self.progress_var.set(0)
        self.status_var.set("ผิดพลาด")
        messagebox.showerror("ผิดพลาด", "เทียบไม่สำเร็จ:\n{}".format(exc))

    def _open_last(self):
        if self.last_report:
            self._open_file(self.last_report)

    @staticmethod
    def _open_file(path):
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)  # noqa
            elif sys.platform == "darwin":
                import subprocess
                subprocess.Popen(["open", path])
            else:
                import subprocess
                subprocess.Popen(["xdg-open", path])
        except Exception:
            pass


def launch_gui(files=None, config=None):
    if tk is None:
        sys.stderr.write("ไม่พบ tkinter ในเครื่องนี้ - เปิดหน้าต่างไม่ได้ "
                         "(ใช้โหมด CLI แทนได้: python cbs_account_compare.py --help)\n")
        return 2
    root = tk.Tk()
    app = CBSAccountCompareApp(root, files)
    if config:
        app.load_config_file(config)
    root.mainloop()
    return 0


def build_arg_parser():
    p = argparse.ArgumentParser(
        prog="cbs_account_compare.py",
        description="เทียบข้อมูลชุดบัญชี OLD vs NEW จากไฟล์ Excel  "
                    "(ไม่ใส่ --pair/--pairs-file/--config/--list-accounts = เปิดหน้าต่าง GUI)")
    p.add_argument("files", nargs="*", help="ไฟล์ .xlsx/.xlsm (หลายไฟล์ได้)")
    p.add_argument("--pair", action="append", default=[], metavar="OLD,NEW",
                   help="คู่บัญชี (ใส่ซ้ำได้หลายครั้ง)  เช่น --pair 6590999655,6590995014")
    p.add_argument("--pairs-file", metavar="FILE", help="ไฟล์ข้อความคู่บัญชี บรรทัดละคู่")
    p.add_argument("--config", metavar="JSON", help="ไฟล์ config (ค่าตั้ง + คู่บัญชี)")
    p.add_argument("--out-dir", metavar="DIR", help="โฟลเดอร์เก็บรายงาน (ปกติ = โฟลเดอร์ไฟล์แรก)")
    p.add_argument("--digits", type=int, help="จับคู่ด้วย N หลักท้าย (0 = เลขเต็ม, ปกติ 6)")
    p.add_argument("--header-row", type=int, help="แถวหัวตาราง (ปกติตรวจจับเอง)")
    p.add_argument("--sheets", help="เฉพาะชีตเหล่านี้ (คั่น ,)")
    p.add_argument("--ignore", help="ไม่เทียบคอลัมน์ที่ชื่อมีข้อความเหล่านี้ (คั่น ,)")
    p.add_argument("--highlight", help="ไฮไลต์คอลัมน์ที่ชื่อมีข้อความเหล่านี้ (คั่น ,)")
    p.add_argument("--account-col", action="append", default=[], metavar="SHEET=COLUMN",
                   help="ระบุคอลัมน์เลขบัญชีของชีต (ใส่ซ้ำได้)")
    p.add_argument("--old-label", help="ป้ายฝั่ง OLD ในรายงาน เช่น FIS")
    p.add_argument("--new-label", help="ป้ายฝั่ง NEW ในรายงาน เช่น SunCBS")
    p.add_argument("--strict-text", action="store_true",
                   help="เทียบเป็นข้อความเป๊ะ (ไม่ถือว่า 2,000,000 = 2000000)")
    p.add_argument("--null-as-empty", action="store_true", help="ถือว่า [NULL] = ค่าว่าง")
    p.add_argument("--strict-dates", action="store_true",
                   help="เทียบวันที่เป็นข้อความเป๊ะ (ไม่ถือว่า 25-JUN-25 = 2025-06-25)")
    p.add_argument("--strict-accounts", action="store_true",
                   help="ค่าที่ต่างกันแค่เลขบัญชี OLD -> NEW ให้นับว่าต่าง (ปกติถือว่าเหมือน)")
    p.add_argument("--cust-pair", action="append", default=[], metavar="OLD,NEW",
                   help="คู่เลขลูกค้า (ใส่ซ้ำได้หลายครั้ง)  เช่น --cust-pair 96054409,96054673")
    p.add_argument("--cust-pairs-file", metavar="FILE",
                   help="ไฟล์ข้อความคู่เลขลูกค้า บรรทัดละคู่")
    p.add_argument("--strict-customers", action="store_true",
                   help="ค่าที่ต่างกันแค่เลขลูกค้า OLD -> NEW ให้นับว่าต่าง (ปกติถือว่าเหมือน)")
    p.add_argument("--date-col", metavar="COLUMN",
                   help="คอลัมน์วันที่ที่ใช้จับแถวของบัญชีเดียวกัน (ปกติเลือกให้อัตโนมัติ)")
    p.add_argument("--no-skip-dup", action="store_true", help="ไม่ข้ามชีตตัวอย่างที่ซ้ำกัน")
    p.add_argument("--pool-all", action="store_true", help="รวมทุกชีตเป็นกลุ่มเดียว")
    p.add_argument("--list-accounts", action="store_true",
                   help="แสดงเลขบัญชีทั้งหมดที่พบในไฟล์ แล้วจบ")
    p.add_argument("--cli", action="store_true", help="บังคับโหมด CLI (ไม่เปิดหน้าต่าง)")
    p.add_argument("-q", "--quiet", action="store_true", help="ไม่พิมพ์สรุป")
    return p


def _cli_pairs(file_path: Optional[str], items: Sequence[str],
               flag: str) -> List[Tuple[str, str]]:
    """คู่จากไฟล์ (บรรทัดผิดเขียน [WARN] ลง stderr) + จาก argument ทีละตัว (ผิดรูป -> ValueError)"""
    pairs = []
    if file_path:
        extra, errors = load_pairs_file(file_path)
        for e in errors:
            sys.stderr.write("[WARN] {}\n".format(e))
        pairs += extra
    for item in items:
        extra, errors = parse_pairs_text(item)
        if errors or len(extra) != 1:
            raise ValueError("{} ต้องเป็นรูปแบบ OLD,NEW (ได้รับ '{}')".format(flag, item))
        pairs += extra
    return pairs


def cli_options(args: argparse.Namespace) -> Tuple["OrderedDict[str, Any]", List[Tuple[str, str]]]:
    """args -> (normalize_options(...), คู่บัญชี)  (ไม่อ่านไฟล์ Excel)
    คู่บัญชี/คู่เลขลูกค้า = ของ config + จากไฟล์ + จาก argument ตามลำดับ"""
    opts, pairs = {}, []
    if args.config:
        opts, pairs = load_config(args.config)
        opts = dict(opts)
    pairs += _cli_pairs(args.pairs_file, args.pair, "--pair")
    cust = _cli_pairs(args.cust_pairs_file, args.cust_pair, "--cust-pair")
    if cust:
        opts["customer_pairs"] = list(opts.get("customer_pairs") or []) + cust
    if args.strict_customers:
        opts["customer_equiv"] = False
    if args.digits is not None:
        opts["digits"] = args.digits
    if args.header_row is not None:
        opts["header_row"] = args.header_row
    if args.sheets:
        opts["sheets"] = _split_list(args.sheets)
    if args.ignore is not None:
        opts["ignore"] = _split_list(args.ignore)
    if args.highlight is not None:
        opts["highlight"] = _split_list(args.highlight)
    if args.old_label:
        opts["old_label"] = args.old_label
    if args.new_label:
        opts["new_label"] = args.new_label
    if args.strict_text:
        opts["numeric_equiv"] = False
    if args.null_as_empty:
        opts["null_as_empty"] = True
    if args.strict_dates:
        opts["date_equiv"] = False
    if args.strict_accounts:
        opts["account_equiv"] = False
    if args.date_col:
        opts["date_column"] = args.date_col
    if args.no_skip_dup:
        opts["skip_duplicate_sheets"] = False
    if args.pool_all:
        opts["pool_all_sheets"] = True
    if args.account_col:
        cols = dict(opts.get("account_columns") or {})
        for item in args.account_col:
            if "=" not in item:
                raise ValueError("--account-col ต้องเป็นรูปแบบ ชีต=คอลัมน์ (ได้รับ '{}')".format(item))
            sheet, col = item.split("=", 1)
            cols[sheet.strip()] = col.strip()
        opts["account_columns"] = cols
    return normalize_options(opts), pairs


def run_cli(args, out=None):
    out = out or sys.stdout

    def say(text=""):
        out.write(text + "\n")

    opts, pairs = cli_options(args)

    if not args.files:
        raise ValueError("กรุณาระบุไฟล์ Excel อย่างน้อย 1 ไฟล์")
    sheets = []
    for f in args.files:
        sheets.extend(read_workbook(f))

    if args.list_accounts:
        units = prepare_units(sheets, opts)
        say("{:<34}{:<10}{:>5}  {:<8}{}".format("account", "key", "rows", "digits", "sheets"))
        for a in scan_accounts(units, opts["digits"]):
            say("{:<34}{:<10}{:>5}  {:<8}{}".format(
                a["display"], a["key"], a["rows"],
                "/".join(str(x) for x in sorted(a["lens"], reverse=True)),
                ", ".join(a["sheets"])))
        for u in units:
            if u.skip:
                say("[skip] {} / {} : {}".format(u.file, u.sheet, u.skip))
        return 0

    result = analyze(sheets, pairs, opts)
    report = ReportWriter.build_path([os.path.abspath(f) for f in args.files], args.out_dir)
    ReportWriter.write(result, report)
    if not args.quiet:
        say("=" * 62)
        say(format_summary(result, report))
        say("=" * 62)
    return 0


def main(argv=None):
    args = build_arg_parser().parse_args(argv)
    cli_mode = args.cli or args.pair or args.pairs_file or args.list_accounts
    cfg_has_pairs = False
    if args.config and not cli_mode:
        try:
            cfg_has_pairs = bool(load_config(args.config)[1]) and bool(args.files)
        except ValueError:
            cfg_has_pairs = False
    if not (cli_mode or cfg_has_pairs):
        return launch_gui(args.files or None, args.config)
    try:
        return run_cli(args)
    except ValueError as exc:
        sys.stderr.write("[ERROR] {}\n".format(exc))
        return 2


if __name__ == "__main__":
    sys.exit(main())