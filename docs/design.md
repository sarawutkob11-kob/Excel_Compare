# Design: เลขลูกค้า OLD→NEW, แถวต้นฉบับใน Summary, เตือนชื่อคอลัมน์ไม่ตรงกัน

อ้างอิง: `docs/spec.md` (ผู้ใช้อนุมัติแล้ว)  ไฟล์ที่แก้: `excel_compare_new.py` เท่านั้น (คงเป็นไฟล์เดียว ไม่เพิ่ม dependency)
Test: `python -m unittest discover -s tests -p "test_*.py"`

---

## 0. การตัดสินใจของผู้ใช้ (คำตอบ Q1–Q6) และการปรับ AC

| ข้อ | ผลการตัดสินใจ | ผลต่อ design/AC |
|---|---|---|
| Q1 | กฎเลขลูกค้าใช้กับ **ทุกคอลัมน์** ที่เทียบ (เหมือนกฎเลขบัญชี) | ไม่มี option เลือกคอลัมน์ |
| Q2 | เลขลูกค้า OLD/NEW ยาวไม่เท่ากัน ให้ **คงความยาวรวมเดิม** โดยปรับจำนวน 0 ที่อยู่ติดหน้าเลขลูกค้า | AC-1.7 ใช้ตามที่เขียน (ดูกฎแทนเลขใน 2.1) |
| Q3 | เลขลูกค้าขั้นต่ำ **6 หลัก** นับหลังตัด 0 นำหน้า | `CustomerSwap.MIN_LEN = 6` (AC-1.11) |
| Q4 | **ไม่รองรับ** เลขลูกค้าที่มี `000`/รหัสต่อท้าย รอบนี้ | แทนเฉพาะเลขที่ข้างหลังไม่ใช่ตัวเลข |
| Q5 | **ไม่เพิ่ม** ชื่อชีตจริงของแถว OLD/NEW ในโหมด `pool_all_sheets` | ไม่มีคอลัมน์ชื่อชีตเพิ่ม |
| Q6 | `OLD File`/`NEW File` แสดง **เฉพาะเมื่อมีหลายไฟล์** (`len(res["files"]) > 1`) | AC-2.5/2.6 ตามที่เขียน |

ชื่อที่ spec เสนอใช้ตามเดิมทั้งหมด: `customer_pairs`, `customer_equiv`, `column_mismatches`, `dup_header_details`
ชื่อ key ใหม่ใน result ที่เพิ่ม: `result["customer_pairs"]`, `result["customer_pair_warnings"]` (ดู 2.3)

### การปรับ/ตีความ AC (ข้อเท็จจริงจากโค้ดปัจจุบัน)
1. **`_group_entries` แบ่งกลุ่มตามไฟล์ก่อนเสมอ** (`by_file` แล้วค่อยตามชื่อชีต / pool) จึง**ไม่มีการเทียบข้ามไฟล์** แถว OLD กับ NEW ของคู่หนึ่งต้องอยู่ไฟล์เดียวกัน และในโหมดปกติ 1 กลุ่ม = 1 ชีต (มี Unit เดียว)
   - **AC-2.6** ตามตัวอักษร (OLD อยู่ `a.xlsx`, NEW อยู่ `b.xlsx`) จะไม่เกิดคู่เลย จึงทดสอบแบบนี้แทน: 2 ไฟล์ แต่ละไฟล์มีทั้งแถว OLD และ NEW ของคู่เดียวกัน → หัวคอลัมน์ 10–11 = `OLD File`, `NEW File` และแต่ละแถวข้อมูลมีค่าเท่ากับ `pair["old_file"]` / `pair["new_file"]` ของคู่นั้น (`a.xlsx`/`a.xlsx` และ `b.xlsx`/`b.xlsx`) การเปลี่ยนให้เทียบข้ามไฟล์อยู่นอก scope
   - **AC-3.1–3.4** กรณี "2 ไฟล์ ชีตชื่อเดียวกัน" จะไม่อยู่กลุ่มเดียวกัน คอลัมน์ไม่ตรงกันเกิดได้จริงเฉพาะโหมด `pool_all_sheets=True` (หลายชีตในไฟล์เดียวรวมเป็นกลุ่มเดียว) test ของ AC-3.1–3.4 จึงใช้ **1 ไฟล์ 2 ชีต + `pool_all_sheets=True`** (แถว OLD อยู่ชีตหนึ่ง แถว NEW อยู่อีกชีต) รูปแบบ `"<file> | <sheet>"` ใช้ตามเดิม
2. **AC-1.9** เป็นเรื่องการเลือกแถวผู้สมัครด้วยเลขบัญชี (index จากคอลัมน์บัญชีเท่านั้น) ข้อมูล test ควรมี 1 แถวต่อบัญชีต่อฝั่ง ส่วนการจัดอันดับความเหมือนที่เปลี่ยนตามเลขลูกค้าเป็นพฤติกรรมที่ AC-1.13 ต้องการโดยตั้งใจ
3. **AC-1.6** "เหมือนเดิมทุกประการ" หมายถึง `pairs`, `pair_stats`, แถวที่จับคู่, `changes`, ชีตรายงาน และข้อความ `format_summary` ส่วน result dict จะมี key ใหม่เพิ่ม (`customer_pairs=[]`, `customer_pair_warnings=[]`, `column_mismatches`, `dup_header_details`) ได้
4. คำเตือนคู่เลขลูกค้า (AC-1.11/1.12) สร้างเมื่อ `customer_equiv=True` และ `customer_pairs` ไม่ว่าง ถ้าปิดกฎ จะไม่ตรวจและไม่เตือน

---

## 1. ภาพรวมแนวทาง

- **F1** เพิ่มคลาส `CustomerSwap` ที่มี interface เดียวกับ `AccountSwap` (`apply(text) -> text`) และ `ChainSwap` ที่ต่อหลาย swap เรียงกัน (บัญชีก่อน แล้วลูกค้า) ฟังก์ชัน `_make_value_swap()` เป็นจุดเดียวที่สร้าง swap ให้ทั้ง `_align_group` และ `_confirm_pairs` ทำให้ `values_equal`, `_canonical_cell` และ `similar()` **ไม่ต้องแก้เลย** (ยังรับพารามิเตอร์ `account_swap` ตัวเดิม) กติกา "เท่ากันถ้าตรงกันแบบดิบ หรือหลังแทนแล้ว" จึงใช้ได้ทันทีกับทั้งสองกฎ (AC-1.8, AC-1.13)
  - เหตุผล: เปลี่ยนน้อยที่สุด, ไม่มีงานเพิ่มเมื่อไม่มีคู่ลูกค้า (`_make_value_swap` คืน `AccountSwap` ตัวเดิม หรือ `None` แบบเดิมทุกประการ, AC-1.6) และไม่แตะการจับคู่แถวด้วยเลขบัญชี (AC-1.9)
  - `CustomerSwap.apply` **ไม่ใช้ regex แบบ alternation ของทุกคู่** (ช้าเมื่อคู่เยอะ: ต้องลองทุกทางเลือกทุกตำแหน่ง) แต่ไล่กลุ่มตัวเลข (`[0-9]+`) แล้วค้นด้วย dict ความเร็วจึงไม่ขึ้นกับจำนวนคู่
- **F2** แก้เฉพาะส่วนเขียนตาราง "Field ที่ต่างกัน" ใน `ReportWriter.write` ให้มีจำนวนคอลัมน์แปรตามจำนวนไฟล์ (9 หรือ 11)
- **F3** เพิ่ม `header_key()` และให้ `Unit` มี index ตาม key (`header_keys`, `col()`) แล้ว `_align_group` หาคอลัมน์ร่วมด้วย key และคำนวณ index คอลัมน์ของแต่ละ unit ไว้ล่วงหน้า (`col_idx`) จุดที่เคยใช้ `u.headers[name]` เปลี่ยนเป็น `col_idx`/`u.col(name)` ชื่อที่แสดงคือชื่อของ unit แรก ส่วน mismatch และหัวซ้ำเก็บเป็นรายละเอียดใน sheet result แล้วแสดงในรายงาน/summary
  - fast path: `Unit.col(name)` ลอง `self.headers.get(name)` (ตรงตัว) ก่อน แล้วค่อยใช้ key ผลจึงเหมือนเดิมเมื่อหัวตรงกันเป๊ะ (AC-3.9) และไม่มีงานต่อเซลล์เพิ่มขึ้น

---

## 2. รายละเอียดตามฟีเจอร์

### 2.1 F1 — `CustomerSwap`, `ChainSwap`, `_make_value_swap` (วางต่อจาก `AccountSwap`)

```python
class CustomerSwap(object):
    """แทนเลขลูกค้า OLD ด้วย NEW ตามคู่ที่กรอก (ทิศ OLD->NEW เท่านั้น)"""
    MIN_LEN = 6

    def __init__(self, pairs: Iterable[Tuple[str, str]]) -> None:
        self.mapping: Dict[str, str] = {}               # old (ตัด 0 นำหน้า) -> new (ตัด 0 นำหน้า)
        self.used: List[Tuple[str, str]] = []           # คู่ดิบที่ใช้จริง (ตามลำดับที่กรอก)
        self.warnings: List[str] = []                   # ข้อความไทย สำหรับ format_summary
    def apply(self, text: str) -> str: ...
```

**การสร้าง mapping** (ต่อคู่ `(a, b)` ตามลำดับ):
- `da = AccountNormalizer.digits_only(a).lstrip("0")`, `db = ... (b)` เหมือนกัน
- ข้ามพร้อมเตือน (AC-1.11): `not da or not db` → "ไม่มีตัวเลข", `len(da) < MIN_LEN` → "สั้นกว่า 6 หลัก", `da == db` → "OLD = NEW"
- `da` ซ้ำ: ถ้า `db` เท่าของเดิม → ข้ามเงียบ ๆ, ถ้าต่าง → ใช้คู่แรก + เตือน (AC-1.12)
- รูปแบบคำเตือน (ขึ้นต้นด้วย `ข้ามคู่เลขลูกค้า` และมี OLD/NEW ดิบ) เช่น
  `ข้ามคู่เลขลูกค้า 12345 -> 67890 (สั้นกว่า 6 หลัก)`
  `ข้ามคู่เลขลูกค้า 96054409 -> 11111111 (OLD ซ้ำ ใช้คู่แรก 96054409 -> 96054673)`

**กฎแทนเลข `apply(text)`** (เทียบเท่า regex `(?:(?<![0-9])0*|(?<=[0-9])0{2,})(CUST)(?![0-9])`; แก้ตามการตัดสินใจของผู้ใช้หลัง review — task R1):
- ถ้า `not self.mapping or not text` → คืน `text` เดิม
- ไล่ทุกกลุ่มตัวเลขต่อเนื่อง `run` (`_DIGIT_RUN_RE = re.compile(r"[0-9]+")`) ภายในกลุ่มหาตำแหน่ง `p` ที่ `run[p] != "0"` และ `_left_boundary_ok(run, p)` โดยไล่จาก `p` น้อยไปมาก ตัวแรกที่ `run[p:]` อยู่ใน `mapping` (และ `len(run) - p >= MIN_LEN`) คือเลขลูกค้า (ได้ตัวที่ยาวที่สุด)
  - ข้างหลังไม่ใช่ตัวเลขได้เอง เพราะเป็นท้ายกลุ่มตัวเลข
  - `_left_boundary_ok`: ผ่านเมื่อ `p == 0` (ต้นกลุ่มตัวเลข), หรือมี 0 ติดกันก่อน `p` อย่างน้อย `MIN_LEAD_ZEROS = 2` ตัว, หรือมีแต่ 0 ไปจนถึงต้นกลุ่ม (`096054409`) ไม่ผ่านเมื่อมี 0 น้อยกว่า 2 ตัวคั่นระหว่างเลขอื่นกับเลขลูกค้า (`9096054409`, `1096054409`) นับ 0 ย้อนหลังไม่เกิน `MIN_LEAD_ZEROS` ตัว จึงยังเป็น O(1) ต่อตำแหน่ง
  - เดิม (ก่อน R1) ข้างหน้าเป็นเลข 0 ตัวเดียวก็ผ่าน ทำให้ตัวเลขอื่นที่บังเอิญมี `0` + เลขลูกค้าอยู่ท้าย ถูกนับว่าเท่ากันแบบเงียบ ๆ (review 🟡-1)
- ให้ `z` = ตำแหน่งเริ่มของ 0 ที่อยู่ติดกันก่อน `p` ภายใน `run` แล้วแทน `run[z:]` ด้วย `new.rjust(len(run) - z, "0")` (Q2: ความยาวรวมคงเดิม ถ้า NEW ยาวเกินจำนวนหลักที่มี ข้อความจะยาวขึ้นแทน)
- ตัวอย่าง: `0014` + 0×18 + `96054409` กับคู่ `("96054409","196054673")` → `0014` + 0×17 + `196054673` (AC-1.7); `960544091`, `196054409` → ไม่แทน (AC-1.4); `9096054409`, `7096054409` → ไม่แทน แต่ `70096054409` → `70096054673` (AC-1.4b)

```python
class ChainSwap(object):
    def __init__(self, swaps: Sequence[Any]) -> None: ...
    def apply(self, text: str) -> str:          # ใช้ทุก swap ตามลำดับ

def _make_value_swap(account_pairs: Sequence[Tuple[str, str]],
                     opts: Mapping[str, Any]) -> Optional[Any]:
    """AccountSwap(account_pairs) ถ้า account_equiv ; CustomerSwap(opts['customer_pairs'])
    ถ้า customer_equiv และ mapping ไม่ว่าง ; มีทั้งคู่ -> ChainSwap([acct, cust]) ; ไม่มีเลย -> None"""
```
- ต้องคืน `AccountSwap` แบบเดิม (แม้ mapping ว่าง) เมื่อไม่มีคู่ลูกค้า เพื่อให้ `similar()` ทำงานเหมือนเดิมทุกประการ
- ใช้ `is not None` ในการตรวจ (ห้ามอาศัย truthiness ของ object)

### 2.2 F1 — options / config / CLI / GUI

- `DEFAULT_OPTIONS`: เพิ่ม `("customer_equiv", True)`, `("customer_pairs", [])` (ต่อจาก `account_equiv`)
- `normalize_options`: `customer_equiv` → `bool`; `customer_pairs` → `List[Tuple[str, str]]` รับ list ของ list/tuple 2 ช่อง (ค่าเป็น `str(x).strip()`) หรือ `str` (แปลงด้วย `parse_pairs_text` เอาเฉพาะ pairs) item ผิดรูป → `ValueError("customer_pairs ต้องเป็น [OLD, NEW] ทีละคู่ ...")`, `None` → `[]`
- `CONFIG_OPTION_KEYS`: เพิ่ม `"customer_equiv"`, `"customer_pairs"`
- `save_config`: เขียน `customer_pairs` เป็น `[[old, new], ...]` (version คงเป็น 3: key ใหม่เป็น optional)
- `load_config`: ถ้ามี `customer_pairs` แปลงเป็น `List[Tuple[str, str]]` (ใช้ normalize แล้วเอาค่าที่แปลงแล้ว) config เก่าที่ไม่มี key โหลดได้ตามเดิม (AC-1.14)
- **CLI** (`build_arg_parser`): `--cust-pair OLD,NEW` (`action="append"`), `--cust-pairs-file FILE`, `--strict-customers`
- แยกส่วนแปลง args → options ออกจาก `run_cli` เป็นฟังก์ชันที่ test ได้:
  ```python
  def cli_options(args: argparse.Namespace) -> Tuple["OrderedDict[str, Any]", List[Tuple[str, str]]]:
      """args -> (normalize_options(...), account pairs)  (ไม่อ่านไฟล์ Excel)"""
  ```
  ลำดับเหมือน `--pair`: `customer_pairs` = ของ config + จาก `--cust-pairs-file` (บรรทัดผิดเขียน `[WARN]` ลง stderr) + จาก `--cust-pair` แต่ละตัว (ผิดรูป → `ValueError("--cust-pair ต้องเป็นรูปแบบ OLD,NEW ...")`); `--strict-customers` → `customer_equiv=False` `run_cli` เรียก `cli_options` แล้วทำงานต่อเหมือนเดิม (AC-1.15) `main()` ไม่ต้องแก้ (`--cust-pair` อย่างเดียวไม่ทำให้เข้าโหมด CLI เพราะยังต้องมีคู่บัญชี)
- **GUI**
  - `__init__`: `self.custeq_var = tk.BooleanVar(value=True)`
  - กลุ่ม "กฎการเทียบ" (`_build_advanced`, g2): เพิ่ม checkbox ข้อความ `ต่างกันแค่เลขลูกค้าตามคู่ที่กรอก = เหมือนกัน` ต่อจากบรรทัดเลขบัญชี
  - ส่วนใหม่ใน `_build_advanced` (ต่อจากส่วน "คอลัมน์"): หัวข้อ `คู่เลขลูกค้า OLD → NEW`, คำอธิบาย (1 บรรทัด = 1 คู่, copy 2 คอลัมน์จาก Excel มาวางได้, คั่นแบบเดียวกับคู่บัญชี), `self.cust_text = tk.Text(height=5)` และ label `self.cust_info_var` แสดง "N คู่" / "N คู่, ข้าม M บรรทัด" (อัปเดตเมื่อพิมพ์ ผ่าน `parse_pairs_text`)
  - `current_options()`: `"customer_equiv": self.custeq_var.get()`, `"customer_pairs": parse_pairs_text(text)[0]`
  - `apply_options()`: ตั้ง `custeq_var` และเขียน `cust_text` ใหม่เป็นบรรทัด `OLD\tNEW`
  - `_confirm_pairs`: เปลี่ยน `acct_swap = AccountSwap(pairs) if ...` เป็น `acct_swap = _make_value_swap(pairs, opts)`

### 2.3 F1 — wiring ใน analyze

- `_align_group`: `swap = _make_value_swap(uniq, opts)` แทนบรรทัด `AccountSwap(uniq) if ...` (ส่วนที่เหลือ เช่น `canon_row`, `similar`, `values_equal` ใช้ `swap` ตัวเดิม)
- `analyze`: หลัง `normalize_options` สร้าง `cust = CustomerSwap(opts["customer_pairs"]) if opts["customer_equiv"] and opts["customer_pairs"] else None` แล้วใส่ใน result
  - `result["customer_pairs"] = cust.used if cust else []`
  - `result["customer_pair_warnings"] = cust.warnings if cust else []`
  - ตรวจ `MSG_NO_PAIRS` ก่อนเหมือนเดิม (คู่ลูกค้าแทนคู่บัญชีไม่ได้, AC-1.10)
- `format_summary`: ถ้ามี `customer_pair_warnings` เพิ่มบล็อก (หลังบล็อก `ignored_pairs`) บรรทัดละคำเตือน รูปแบบ `[!] <ข้อความเตือน>` ถ้าไม่มี ไม่เพิ่มอะไร (ข้อความเหมือนเดิม, AC-1.6) ใช้ `result.get(...)` เพื่อให้ result เก่า/ที่สร้างเองยังใช้ได้

### 2.4 F2 — `ReportWriter.write` ตาราง "Field ที่ต่างกัน"

- `multi = len(result["files"]) > 1`
- หัว = `["Field ที่ต่างกัน", "จำนวนที่ซ้ำกัน (คู่บัญชี)", "Account Pair", "Table", "OLD", "NEW", "Line", "OLD Row", "NEW Row"] + (["OLD File", "NEW File"] if multi else [])`, `ncols = len(heads)`
- ลูปเส้นขอบ `range(1, 8)` → `range(1, ncols + 1)`
- ทุกแถว (รวมแถวย่อยที่พับ) เขียน `sm.cell(k, 8, pair["old_row"])`, `sm.cell(k, 9, pair["new_row"])` เป็น int (จัดชิดขวา) และถ้า `multi` เขียน `pair["old_file"]`, `pair["new_file"]` ที่คอลัมน์ 10, 11
- คอลัมน์ 1–7 และ hyperlink ของ `Line` ไม่เปลี่ยน (AC-2.3)

### 2.5 F3 — ชื่อคอลัมน์ไม่สนตัวพิมพ์/ช่องว่าง

```python
def header_key(name: Any) -> str:
    """strip + ยุบช่องว่างติดกันเป็นตัวเดียว + casefold  ('  CUST  NAME ' -> 'cust name')"""
    # " ".join(str(name).split()).casefold()

def headers_from_row(vals: Sequence[Any]) -> Tuple["OrderedDict[str, int]", List[str],
                                                   "OrderedDict[str, List[int]]"]:
    """-> (headers {ชื่อ(strip): index}, dups [ชื่อตัวแรกที่มีตัวซ้ำ], skipped {ชื่อตัวแรก: [index ที่ถูกข้าม]})
    ซ้ำ = header_key เท่ากัน ; ใช้ตัวแรก"""
```
- ผู้เรียกมีที่เดียวคือ `Unit.__init__` (เปลี่ยนเป็นรับ 3 ค่า)
- `Unit` เพิ่ม:
  - `self.header_keys: Dict[str, str]` (key → ชื่อของ unit นี้)
  - `self.dup_skipped: OrderedDict[str, List[int]]`
  - `def col(self, name: Optional[str]) -> Optional[int]`: `headers.get(name)` ก่อน ไม่เจอค่อยใช้ `header_keys.get(header_key(name))` (cache ผลใน `self._col_cache`) `None` เมื่อไม่มี
  - `account_override`: ใช้ `self.col(...)` และตั้ง `account_name` เป็นชื่อในชีตนี้ (AC-3.10)
  - `headerless` คงสูตรเดิม (ไม่เปลี่ยนพฤติกรรม)
- `_resolve_column(name: Optional[str], common: Sequence[str]) -> Optional[str]`: คืนชื่อใน `common` ที่ตรงตัว หรือ key ตรงกัน ใช้ใน `_pick_date_column` / `_pick_suffix_column` กรณี `forced` (AC-3.10 `date_column`)
- `_row_date` / `_row_suffix`: ใช้ `units[ui].col(column)` แทน `units[ui].headers[column]`
- `_align_group`:
  - `common = [c for c in units[0].headers if all(header_key(c) in u.header_keys for u in units)]`
  - `union`: `OrderedDict` key → ชื่อแสดง (ตัวแรกที่พบ) ใช้คิด mismatch
  - เพิ่ม `col_idx: List[List[Optional[int]]]` = `[[u.col(c) for c in compare_cols] for u in units]` และใช้ใน `canon_row` (`_get(vals, idx)` ตาม `col_idx[ui]`) คืนใน dict ด้วย key `"col_idx"`
- `_compare_group`: ลูปเทียบใช้ `g["col_idx"][uo][j]` / `[un][j]` แทน `u.headers[cname]`; `old_date/new_date` ใช้ `u.col(date_col)`; เพิ่มใน sheet result:
  - `"column_mismatches"`: `List[Dict]` จาก `_column_mismatches(units)` → `{"column": ชื่อแสดง, "present_in": ["<file> | <sheet>", ...], "missing_in": [...]}` เรียงตามลำดับที่พบใน union
  - `"not_common_columns": len(column_mismatches)`
  - `"dup_headers"`: `sorted` ชื่อตัวแรกจากทุก unit (เหมือนเดิมเมื่อซ้ำตรงตัว)
  - `"dup_header_details"`: จาก `_dup_header_details(units)` → `{"column", "file", "sheet", "skipped_letters": [get_column_letter(i + 1), ...]}`
- `analyze` (รายการชีตที่ข้าม): เพิ่ม `"column_mismatches": [], "dup_header_details": []`
- `preview_pairs.hit` ไม่ต้องแก้ แต่ `_confirm_pairs.show_detail` รวมชื่อคอลัมน์ฝั่ง OLD/NEW ด้วย `header_key` (ไม่ใช่ชื่อตรงตัว) เพื่อไม่ให้ `N_EOP_BAL` กับ `n_eop_bal` ขึ้นเป็น 2 แถวที่ต่างกัน (ผลต่อเนื่องจาก F3 ในหน้าตรวจคู่ ตรวจด้วยมือ)

### 2.6 F3 — แสดงคำเตือน

- **ชีตรายงานรายละเอียด** (`ReportWriter.write` ส่วน `info`): ลบบรรทัด `Columns not in every file (not compared): N` และ `Duplicate column names (only first used): ...` แล้วใส่แทน (AC-3.6)
  - ต่อ mismatch: `WARNING: Column not compared (not in every file/sheet): {column}  | present in: {a, b}  | missing in: {c}`
  - ต่อหัวซ้ำ: `WARNING: Duplicate column name (only first used): {column} in {file} | {sheet}  | skipped column(s): {G, ...}`
- **ชีต Summary**: หลังตาราง "Field ที่ต่างกัน" เว้น 1 แถว (`w0 = max(k, r2 + 2) + 1`) ถ้ามีรายการอย่างน้อย 1 ให้เขียนตาราง (AC-3.7)
  - หัว `["Table", "ประเภท", "Column", "มีใน", "ไม่มีใน / คอลัมน์ที่ข้าม"]` (สไตล์หัวเดียวกับตารางอื่น)
  - mismatch: `[sheet_name, "ไม่มีครบทุกไฟล์/ชีต", column, ", ".join(present_in), ", ".join(missing_in)]`
  - หัวซ้ำ: `[sheet_name, "ชื่อหัวซ้ำ (ข้าม)", column, "<file> | <sheet>", ", ".join(skipped_letters)]`
  - ไม่มีรายการ → ไม่เขียนอะไรเลย
- **`format_summary`** (AC-3.8): หลังบล็อก "Field ที่ต่างกัน" สำหรับแต่ละชีตที่มีรายการ (mismatch ก่อน แล้วหัวซ้ำ) แสดงไม่เกิน 20 รายการต่อชีต
  - `[!] {sheet}: คอลัมน์ '{column}' ไม่ได้เทียบ (ไม่มีใน: {missing})`
  - `[!] {sheet}: หัวคอลัมน์ '{column}' ซ้ำใน {file} | {sheet} ข้ามคอลัมน์ {letters}`
  - เกิน 20: `[!] {sheet}: ... อีก N รายการ`
  - ไม่มีรายการเลย → ไม่มีบรรทัดเหล่านี้ ใช้ `s.get(...)` กับ result ที่ไม่มี key

---

## 3. Data model ที่เปลี่ยน (สรุป)

| ที่ | เพิ่ม/เปลี่ยน |
|---|---|
| `DEFAULT_OPTIONS` / config | `customer_equiv: bool = True`, `customer_pairs: List[Tuple[str,str]] = []` |
| `result` | `customer_pairs`, `customer_pair_warnings` |
| `result["sheets"][i]` | `column_mismatches`, `dup_header_details`; `not_common_columns` = len(column_mismatches); `dup_headers` นับซ้ำตาม key |
| `Unit` | `header_keys`, `dup_skipped`, `col()` |
| `headers_from_row` | คืน 3 ค่า |
| `_align_group` dict | เพิ่ม `col_idx`; `swap` อาจเป็น `AccountSwap` / `CustomerSwap` / `ChainSwap` / `None` |
| Summary sheet | ตาราง Field: +`OLD Row`, `NEW Row` (+`OLD File`, `NEW File` เมื่อหลายไฟล์); ตารางใหม่ "คำเตือนคอลัมน์" |

---

## 4. ความเสี่ยงและผลกระทบ

1. **ประสิทธิภาพ (W3 375k แถว)**: ไม่มีคู่ลูกค้า → `_make_value_swap` คืนของเดิม ไม่มีงานต่อเซลล์เพิ่ม ส่วน `col_idx` ทำให้ลูปเทียบเร็วขึ้นเล็กน้อย เมื่อมีคู่ลูกค้า `CustomerSwap.apply` ทำงานต่อเซลล์ฝั่ง OLD (เหมือน `AccountSwap`) ต้องมีทางลัด `if not text` และไม่ใช้ regex alternation ที่โตตามจำนวนคู่ `canon_row` เก็บ cache อยู่แล้ว
2. **กฎเลขลูกค้าอาจแทนตัวเลขอื่นโดยบังเอิญ** (ทุกคอลัมน์, ขั้นต่ำ 6 หลัก) เช่น ยอดเงินที่บังเอิญเท่ากับเลขลูกค้า ป้องกันด้วยเงื่อนไขขอบเขต + ต้องเท่ากับ NEW ที่แทนแล้วเท่านั้น และปิดได้ด้วย `customer_equiv`/`--strict-customers`
3. **ลำดับ swap**: ใช้บัญชีก่อนแล้วลูกค้าใน `ChainSwap` และเทียบ "ดิบ หรือ แทนครบทั้งสองกฎ" ไม่ลองแบบแทนกฎเดียว กรณี NEW ที่เปลี่ยนแค่เลขลูกค้าแต่คงเลขบัญชี OLD ไว้ในเซลล์เดียวกันจะยังถือว่าต่าง (ยอมรับได้ ไม่อยู่ใน AC)
4. **F3 เปลี่ยนผลในโหมด pool**: คอลัมน์ที่เคยหลุดเพราะตัวพิมพ์ต่างจะถูกเทียบ อาจมีผลต่างเพิ่มขึ้นและการจัดอันดับความเหมือนเปลี่ยน (ตั้งใจ) ในโหมดปกติแทบไม่มีผล เพราะ 1 กลุ่ม = 1 ชีต
5. **หัวซ้ำตาม key** (`Amount` กับ `AMOUNT` ในชีตเดียว) จากเดิมเป็น 2 คอลัมน์ที่เทียบได้ทั้งคู่ กลายเป็นใช้ตัวแรกเท่านั้น + เตือน (ตาม spec)
6. **`mark_duplicate_units`** ยังเทียบชื่อคอลัมน์แบบตรงตัว (ไม่อยู่ใน spec จึงไม่แก้)
7. **ไม่มีการเทียบข้ามไฟล์** (ดูข้อ 0) ถ้าผู้ใช้คาดว่า OLD กับ NEW อยู่คนละไฟล์ได้ ต้องเปิดเป็นงานแยก
8. `headers_from_row` เปลี่ยนจำนวนค่าที่คืน มีผู้เรียกที่เดียว (`Unit.__init__`) และไม่มี test เดิมเรียกตรง ๆ
9. GUI ทดสอบอัตโนมัติไม่ได้ (AC-1.16) ส่วนการแปลงค่าตรวจผ่าน `normalize_options`/config test

## 5. รอบแก้ตาม review (R1–R5, 2026-12-14)

- **R1** กฎขอบซ้ายของเลขลูกค้า: ดู §2.1 (`CustomerSwap.MIN_LEAD_ZEROS = 2`, `_left_boundary_ok`) และ spec AC-1.4b
- **R2** `_compare_group`: ถ้ากลุ่มไม่มี `compare_cols` จะไม่สร้าง `pairs_out` และไม่เพิ่ม `stats[pi]["matched"]` (ยังนับ `old_found`/`new_found`/`*_rows` และ `unpaired`) โดยตั้ง flag ชั่วคราว `stats[pi][NO_COMMON_FLAG]` ซึ่ง `analyze` `pop` ออกก่อนสร้าง `pair_stats` (key ของ `pair_stats` จึงเหมือนเดิม) ถ้า `matched == 0` และมี flag → `reason = REASON_NO_COMMON` ("พบทั้งสองฝั่งแต่ชีตไม่มีคอลัมน์ร่วมที่เทียบได้") คู่จึงอยู่ใน `pairs_not_found`; `total_pairs`, บรรทัด "รวม" ของ `format_summary` และ "Total matched account pairs" ในรายงานใช้ `len(s["pairs"])` จึงตรงกันโดยอัตโนมัติ
- **R3** `_poll`: แยก `_dispatch(item)` แต่ละรายการถูกครอบ `try/except Exception` → `_callback_failed(exc)` (traceback ลง stderr, `status_var` = "ผิดพลาด: ...", `messagebox.showerror`) และตั้งเวลา poll รอบถัดไปใน `finally` เสมอ; `_run_bg(..., owns_busy=True)` ห่อ callback ด้วย `_busy_guard` ถ้า callback พังจะเรียก `_release_busy()` (`_busy=False`, ปุ่ม COMPARE กลับเป็น NORMAL, progress 0) ก่อนส่ง exception ต่อให้ `_poll`
- **R4** `_compare`: หลังตรวจค่าแล้ว ตั้ง `_busy=True`, ปิดปุ่ม, สถานะ `MSG_PREPARING_PREVIEW` แล้วรัน `preview_pairs` ผ่าน `_run_bg(owns_busy=True)` → `_preview_ready` (main thread) เรียก `root.after(1, _show_confirm)` เพื่อไม่ให้ `wait_window` ของหน้าตรวจคู่ไปค้างอยู่ใน `_poll` → `_show_confirm` เรียก `_confirm_pairs(..., preview)` (พารามิเตอร์ใหม่ `preview=None`; ถ้า None คิดเองแบบเดิม จึงเข้ากับผู้เรียกเดิม) กด No/ปิด/ผิดพลาด → `_release_busy()`; กด Yes → `_start_analyze` (โค้ดเทียบ+เขียนรายงานเดิม) ไม่ได้ส่งผล align กลับไปใช้ซ้ำใน `analyze` (optional ใน review; มีความเสี่ยงกับ `pinned_rows`)
- **R5** `.gitignore` ในโฟลเดอร์โปรเจกต์: `*.xlsx`, `*.xlsm`, `*.xls`, `~$*`, `.venv/`, `__pycache__/`, `*.pyc`, `.claude/settings.local.json`
