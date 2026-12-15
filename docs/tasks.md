# Tasks: เลขลูกค้า OLD→NEW / แถวต้นฉบับใน Summary / เตือนชื่อคอลัมน์

อ้างอิง: `docs/spec.md`, `docs/design.md` (หัวข้อในวงเล็บ เช่น §2.1)  ไฟล์ที่แก้: `excel_compare_new.py` เท่านั้น
คำสั่ง test: `python -m unittest discover -s tests -p "test_*.py"` (test เดิม 27 ข้อต้องผ่านทุก task)
สถานะ: `[ ]` ยังไม่เริ่ม, `[~]` กำลังทำ, `[x]` เสร็จและ test ผ่าน, `[!]` ติดปัญหา
ไฟล์ test ใหม่ที่แนะนำ: `tests/test_customer.py` (F1), `tests/test_summary_rows.py` (F2), `tests/test_columns.py` (F3)

---

## F1 — เลขลูกค้า OLD→NEW

- [x] T1: คลาส `CustomerSwap`, `ChainSwap` และ `_make_value_swap` (logic ล้วน)
  - ไฟล์: `excel_compare_new.py` (ต่อจาก `AccountSwap`) (§2.1)
  - ทำอะไร: สร้าง mapping (ตัด 0 นำหน้า, MIN_LEN 6, ข้ามคู่ OLD=NEW/ไม่มีตัวเลข, OLD ซ้ำใช้คู่แรก) เก็บ `used`/`warnings`; `apply()` ไล่กลุ่มตัวเลข + dict lookup + คงความยาวรวม; `ChainSwap.apply` ใช้ทุก swap ตามลำดับ; `_make_value_swap(account_pairs, opts)` คืน `AccountSwap`/`CustomerSwap`/`ChainSwap`/`None` (ยังไม่ต่อเข้ากับ analyze)
  - AC ที่ครอบคลุม: AC-1.1, AC-1.2, AC-1.3, AC-1.4, AC-1.7, AC-1.8 (ระดับ `values_equal`), AC-1.11, AC-1.12 (ระดับคลาส)
  - วิธีทดสอบ (qa): เรียก `X.values_equal(old, new, account_swap=X.CustomerSwap([...]))` ตามค่าใน AC-1.1–1.4, 1.7 (รวม OLD/NEW เป็น int ใน AC-1.2); `ChainSwap([AccountSwap(...), CustomerSwap(...)])` กับค่าที่มีทั้งสองเลข (AC-1.8); ตรวจ `mapping`/`warnings` ของคู่ `("12345","67890")`, `("96054409","96054409")`, `("abc","96054673")`, คู่ OLD ซ้ำ NEW ต่าง (คู่แรกชนะ + มีคำเตือน); `_make_value_swap([], {"account_equiv": True, "customer_equiv": True, "customer_pairs": []})` ต้องเป็น `AccountSwap`, ปิดทั้งคู่ต้องเป็น `None`

- [x] T2: options และ config ของเลขลูกค้า
  - ไฟล์: `DEFAULT_OPTIONS`, `normalize_options`, `CONFIG_OPTION_KEYS`, `save_config`, `load_config` (§2.2)
  - ทำอะไร: เพิ่ม `customer_equiv` (True) / `customer_pairs` ([]); normalize เป็น `bool` / `List[Tuple[str,str]]` (รับ list ของคู่ หรือ str ที่แปลงด้วย `parse_pairs_text`, item ผิดรูป → `ValueError`); บันทึก/โหลด config
  - AC ที่ครอบคลุม: AC-1.14 (และค่าเริ่มต้นของ AC-1.5/1.6)
  - วิธีทดสอบ (qa): `normalize_options({})` มีค่าเริ่มต้นถูก; `normalize_options({"customer_pairs": [["1","2"]]})` → `[("1","2")]`; item 3 ช่อง → `ValueError`; `save_config` ลง temp แล้ว `load_config` ได้ `customer_pairs` (tuple) และ `customer_equiv=False` ตรงกับที่บันทึก; โหลด JSON config เก่าที่ไม่มี 2 key นี้ได้ไม่ error และไม่มี key เหล่านี้ใน opts

- [x] T3: ต่อกฎเลขลูกค้าเข้ากับ analyze / preview + คำเตือนใน format_summary
  - ไฟล์: `_align_group` (ใช้ `_make_value_swap`), `analyze` (`result["customer_pairs"]`, `result["customer_pair_warnings"]`), `format_summary` (§2.3)
  - ทำอะไร: แทนที่การสร้าง `AccountSwap` ใน `_align_group` ด้วย `_make_value_swap(uniq, opts)` (ใช้ทั้ง `similar()` และการเทียบใน `_compare_group`); สร้าง `CustomerSwap` ใน analyze เพื่อเก็บคู่ที่ใช้/คำเตือน; `format_summary` เพิ่มบรรทัด `[!] ...` ต่อคำเตือนเมื่อมี
  - AC ที่ครอบคลุม: AC-1.1, AC-1.3, AC-1.5 (option), AC-1.6, AC-1.8, AC-1.9, AC-1.10, AC-1.11, AC-1.12, AC-1.13
  - วิธีทดสอบ (qa): ใช้ `make_sheet` แบบ test เดิม ใส่ค่า `V_CONTRACT_CODE` เป็นเลขที่ฝังเลขลูกค้า แล้ว `analyze(..., {"customer_pairs": [...]})` ไม่มี change ของคอลัมน์นั้น / `customer_equiv=False` มี change; AC-1.3 change เก็บค่าดิบ; AC-1.9 เทียบ `res["pairs"]`, `pair_stats`, `(old_row,new_row)` ระหว่างมี/ไม่มี `customer_pairs` (1 แถวต่อบัญชีต่อฝั่ง และเลขลูกค้าบังเอิญตรงกับเลขในคอลัมน์บัญชีของอีกแถว); AC-1.10 `pairs=[]` → `ValueError(X.MSG_NO_PAIRS)`; AC-1.11/1.12 `format_summary(res)` มีบรรทัดที่มีเลขของคู่ที่ถูกข้าม; AC-1.13 ข้อมูลแบบ `test_similarity_counts_cells_equal_without_swap` แต่ต่างกันที่เลขลูกค้า แถวจับคู่ถูก; AC-1.6 รัน test เดิมทั้งหมด และ `format_summary` ของ res ที่ไม่มีคู่ลูกค้าไม่มีบรรทัดใหม่

- [x] T4: CLI `--cust-pair`, `--cust-pairs-file`, `--strict-customers`
  - ไฟล์: `build_arg_parser`, ฟังก์ชันใหม่ `cli_options(args)` แยกจาก `run_cli`, `run_cli` (§2.2)
  - ทำอะไร: เพิ่ม argument 3 ตัว; ย้ายโค้ดแปลง args → (opts, pairs) จาก `run_cli` ไปไว้ใน `cli_options` (พฤติกรรมเดิมคงเดิม) และรวม `customer_pairs` = config + ไฟล์ + `--cust-pair`; `--cust-pair` ผิดรูป → `ValueError`
  - AC ที่ครอบคลุม: AC-1.15, AC-1.5 (CLI)
  - วิธีทดสอบ (qa): `args = X.build_arg_parser().parse_args([...])` แล้ว `opts, pairs = X.cli_options(args)`: `--cust-pair 96054409,96054673 --cust-pair 11111111,99999999` → 2 คู่ตามลำดับ; `--cust-pairs-file` (temp file หลายบรรทัด) ต่อท้าย; `--strict-customers` → `customer_equiv` False; `--config` ที่มี `customer_pairs` + `--cust-pair` → รวมกัน (config ก่อน); `--cust-pair abc` → `ValueError`; test CLI เดิม (ถ้ามี) ยังผ่าน

- [x] T5: GUI ช่องคู่เลขลูกค้า + checkbox + หน้าตรวจคู่
  - ไฟล์: `CBSAccountCompareApp.__init__` (`custeq_var`), `_build_advanced` (checkbox ใน "กฎการเทียบ" + ส่วน `คู่เลขลูกค้า OLD → NEW` ที่มี `cust_text`, `cust_info_var`), `current_options`, `apply_options`, `_confirm_pairs` (`acct_swap = _make_value_swap(pairs, opts)`) (§2.2)
  - AC ที่ครอบคลุม: AC-1.16
  - วิธีทดสอบ (qa): ตรวจด้วยมือ: เปิด GUI → ตั้งค่า → มี checkbox ข้อความ `ต่างกันแค่เลขลูกค้าตามคู่ที่กรอก = เหมือนกัน`, วาง 2 คอลัมน์จาก Excel ในช่องคู่ลูกค้าแล้ว label บอกจำนวนคู่, บันทึก config แล้วเปิดไฟล์ JSON เห็น `customer_pairs`/`customer_equiv`, โหลดกลับมาแล้วค่าขึ้นตรง; หน้าตรวจคู่ไม่ไฮไลต์ช่องที่ต่างแค่เลขลูกค้า อัตโนมัติ: `test_gui_confirm_without_edits_does_not_pin_rows` ยังผ่าน และ (ถ้ามี display) `app.apply_options({"customer_pairs": [("96054409","96054673")], "customer_equiv": False})` แล้ว `app.current_options()` คืนค่าเดิม
  - **dev (รอ QA):** ทำแล้ว: `custeq_var`, `cust_info_var` ใน `__init__`; checkbox ใน "กฎการเทียบ" ต่อจากบรรทัดเลขบัญชี; ส่วนใหม่ `_build_customer_pairs` (เรียกท้าย `_build_advanced` ต่อจากส่วน "คอลัมน์") มี `cust_text` (`tk.Text` จึงได้ Ctrl+V/C/X/A แบบคีย์บอร์ดไทย) + badge จำนวนคู่; `_customer_pairs_text`, `_update_cust_info`, `_set_customer_pairs`; `current_options`/`apply_options` มี `customer_equiv`/`customer_pairs` (apply เขียนช่องใหม่เป็น `OLD<TAB>NEW` เฉพาะเมื่อคู่ต่างจากที่มี เพื่อไม่ลบบรรทัดที่ผู้ใช้พิมพ์ไว้เมื่อโหลด config ที่ไม่มี key นี้); `_confirm_pairs` ใช้ `_make_value_swap(pairs, opts)` test อัตโนมัติ: `tests/test_customer_swap.py` `CustomerGuiOptionsTest` (6 ข้อ, skip ถ้าไม่มี display)
  - **ขั้นตอนตรวจด้วยมือ (AC-1.16):**
    1. `python excel_compare_new.py` กดปุ่ม "ตั้งค่า / ไฟล์ config" ที่หัวโปรแกรม
    2. กลุ่ม "กฎการเทียบ" ต้องมี checkbox `ต่างกันแค่เลขลูกค้าตามคู่ที่กรอก = เหมือนกัน` (ติ๊กไว้เป็นค่าเริ่มต้น) อยู่ใต้บรรทัดเลขบัญชี
    3. เลื่อนลงล่างสุดของแผงตั้งค่า ต้องมีหัวข้อ `คู่เลขลูกค้า OLD → NEW` + badge `0 คู่` + คำอธิบาย + ช่องกรอก 5 บรรทัด แยกจากช่องคู่บัญชี OLD/NEW ของขั้นตอน 2
    4. ใน Excel เลือก 2 คอลัมน์ (มีหัว `OLD`/`NEW` + 2 แถว เช่น `96054409`/`96054673`, `11111111`/`99999999`) Ctrl+C แล้ววางในช่องด้วย Ctrl+V **ขณะเปิดคีย์บอร์ดภาษาไทย** ต้องวางได้ และ badge เป็น `2 คู่` (หัวตารางถูกข้ามเอง) พิมพ์บรรทัด `123 456 789` เพิ่ม → badge `2 คู่, ข้าม 1 บรรทัด`
    5. เอาติ๊ก checkbox ออก กด "บันทึกค่า (config)..." เปิดไฟล์ JSON ต้องเห็น `"customer_pairs": [["96054409","96054673"],["11111111","99999999"]]` และ `"customer_equiv": false`
    6. ล้างช่องคู่ลูกค้า + ติ๊ก checkbox กลับ แล้ว "โหลดค่า (config)..." ไฟล์เดิม → ช่องแสดง 2 บรรทัด `OLD<TAB>NEW`, badge `2 คู่`, checkbox ไม่ติ๊ก
    7. โหลด config เก่าที่ไม่มี 2 key นี้ → ช่องคู่ลูกค้าและ checkbox คงค่าเดิม ไม่ error
    8. ติ๊ก checkbox กลับ, ใส่ไฟล์ที่ค่า `V_CUST_REF_CODE` OLD `001600000000000000000096054409` / NEW `001600000000000000000096054673` และคู่บัญชีของแถวนั้น กด COMPARE → หน้าตรวจคู่ต้องไม่ไฮไลต์ช่องนั้นว่าต่าง และรายงานไม่มีผลต่างของคอลัมน์นั้น; เอาติ๊กออกแล้วเทียบใหม่ → มีผลต่าง
  - **qa:** ผ่าน (อัตโนมัติ) `tests/test_qa_gui_summary.py` (GUI headless 26 ข้อ + ตรวจขั้นตอนมือใน tasks.md 1 ข้อ + float fix 4 ข้อ, ไม่มี skip) ชุดเต็ม 197 ข้อ OK  **AC-1.16 ตรวจด้วยมือ (ขั้นตอน 1-8 ด้านบน) ยังรอผู้ใช้**

## F2 — แถวในไฟล์ต้นฉบับ

- [x] T6: คอลัมน์ `OLD Row` / `NEW Row` (+ `OLD File` / `NEW File` เมื่อหลายไฟล์) ในตาราง "Field ที่ต่างกัน"
  - ไฟล์: `ReportWriter.write` ส่วนชีต Summary (§2.4)
  - ทำอะไร: หัวตาราง 9 หรือ 11 คอลัมน์ตาม `len(result["files"]) > 1`; เขียนเลขแถว (int) และชื่อไฟล์ทุกแถวรวมแถวย่อย; เส้นขอบครบ `ncols`; คอลัมน์ 1–7 และ hyperlink ไม่เปลี่ยน
  - AC ที่ครอบคลุม: AC-2.1, AC-2.2, AC-2.3, AC-2.4, AC-2.5, AC-2.6 (ตามที่ปรับใน design §0)
  - วิธีทดสอบ (qa): ใช้ข้อมูลแบบ `SummaryFieldValuesTest` → หัวคอลัมน์ 1–9 ตรงตาม AC-2.1, แถวแรกคอลัมน์ 8/9 = 2/3 (int), คอลัมน์ 10 ของหัวว่าง; field ที่ต่างในหลายคู่ (2 คู่บัญชี) → ทุกแถวย่อยมีเลขแถวของคู่ตัวเอง; 2 ไฟล์ (`a.xlsx`, `b.xlsx` แต่ละไฟล์มีทั้งแถว OLD และ NEW) → หัว 10–11 = `OLD File`/`NEW File` และค่าตรง `pair["old_file"]`/`pair["new_file"]`; `SummaryFieldValuesTest` เดิมผ่าน
  - **dev (รอ QA):** `ReportWriter.write` ตาราง Field: `field_heads` 9/11 คอลัมน์ตาม `multi = len(result["files"]) > 1`, เส้นขอบ `range(1, ncols + 1)`, ทุกแถว (รวมแถวย่อย) เขียน `int(old_row)`/`int(new_row)` ชิดขวาที่คอลัมน์ 8/9 และ `old_file`/`new_file` (basename) ที่ 10/11 เมื่อหลายไฟล์ test: `tests/test_summary_rows.py` (7 ข้อ)
  - **dev: แก้เพิ่มจาก QA (minor):** `_pair_item_text()` ใหม่ ใช้ใน `CustomerSwap.__init__` และ `_normalize_customer_pairs` ให้ float จำนวนเต็ม (`96054409.0`) เป็น `'96054409'` แบบ `digits_only` test: `CustomerPairFloatTest` (3 ข้อ)
  - **qa:** ผ่าน `tests/test_qa_gui_summary.py` (Summary 9 ข้อ: 9/11 คอลัมน์, OLD/NEW Row int ทุกแถวรวมแถวย่อย, Line hyperlink, ชื่อไฟล์ basename) + `SummaryFieldValuesTest` เดิมผ่าน ชุดเต็ม 197 ข้อ OK

## F3 — ชื่อคอลัมน์ไม่ตรงกัน

- [x] T7: `header_key`, `headers_from_row` แบบ key และ `Unit.col()`
  - ไฟล์: ฟังก์ชันใหม่ `header_key`, `headers_from_row` (คืน 3 ค่า), `Unit.__init__` (`header_keys`, `dup_skipped`, account override ผ่าน `col`), `Unit.col` (§2.5)
  - ทำอะไร: เทียบหัวซ้ำด้วย key (ตัวแรกชนะ บันทึก index ที่ข้าม); `col(name)` ตรงตัวก่อนแล้วค่อยใช้ key (มี cache); `account_columns` หาคอลัมน์แบบไม่สนตัวพิมพ์
  - AC ที่ครอบคลุม: AC-3.5 (ระดับ Unit), AC-3.10 (`account_columns`)
  - วิธีทดสอบ (qa): `X.header_key("  CUST  NAME ") == X.header_key("Cust Name")`, `header_key("ACCT_NO") != header_key("ACCT NO")`; `X.headers_from_row(("A","N_EOP_BAL","B","n_eop_bal"))` → ใช้ index 1, dups `["N_EOP_BAL"]`, skipped `{"N_EOP_BAL": [3]}`; `Unit(sd).col("n_eop_bal")` ได้ index ของ `N_EOP_BAL`; `prepare_units([...], {"account_columns": {"BILLS": "v_xx_base_account_number"}})` ได้คอลัมน์บัญชีถูกและไม่มี `note`
  - **dev (รอ QA):** `header_key()`; `headers_from_row` คืน `(headers, dups, skipped)` ซ้ำตาม key ตัวแรกชนะ; `Unit` มี `header_keys`, `dup_skipped`, `_col_cache`, `col(name)` (ตรงตัวก่อน แล้ว key + cache) และ `col_name(name)` (ชื่อจริงในชีต ใช้ตั้ง `account_name` ตอน override); `headerless` คงสูตรเดิม test: `tests/test_columns.py` `HeaderKeyTest`
  - **qa:** ผ่าน `tests/test_qa_columns.py` `QAHeaderKeyTest` (4 ข้อ: casefold/whitespace/ตัวเลข, หัวซ้ำหลายตัว, `col`/`col_name`, `account_columns` ต่างตัวพิมพ์/ช่องว่าง)

- [x] T8: คอลัมน์ร่วมตาม key + `column_mismatches` / `dup_header_details` ใน result
  - ไฟล์: `_align_group` (`common`/`union` ตาม key, `col_idx`, `canon_row`), `_resolve_column`, `_pick_date_column`, `_pick_suffix_column`, `_row_date`, `_row_suffix`, `_compare_group` (ลูปเทียบใช้ `col_idx`, `old_date/new_date`, key ใหม่ใน sheet result), `_column_mismatches`, `_dup_header_details`, `analyze` (รายการชีตที่ข้ามมี key ใหม่ค่าว่าง), `_confirm_pairs.show_detail` (รวมชื่อคอลัมน์ด้วย `header_key`) (§2.5)
  - AC ที่ครอบคลุม: AC-3.1, AC-3.2, AC-3.3, AC-3.4, AC-3.5, AC-3.9, AC-3.10 (`date_column`, ignore/EXCLUDED)
  - วิธีทดสอบ (qa): **1 ไฟล์ 2 ชีต + `pool_all_sheets=True`** (ดู design §0): ชีต A หัว `N_EOP_BAL` แถว OLD, ชีต B หัว ` n_eop_bal ` แถว NEW ค่าต่างกัน → `"N_EOP_BAL" in compared_columns` และมี change; `CUST  NAME` กับ `Cust Name` เทียบกันได้; `ACCT_NO` กับ `ACCT NO` → ทั้งสองอยู่ใน `column_mismatches` (`present_in`/`missing_in` เป็น `"<file> | <sheet>"`) และ `not_common_columns == len(column_mismatches)`; ชีตที่มี `N_EOP_BAL` (D) และ `n_eop_bal` (G) → ใช้ค่าคอลัมน์ D, `dup_headers` มีชื่อ, `dup_header_details` มี `skipped_letters == ["G"]`; `date_column="d_start_date"` ใช้ได้เหมือน `D_START_DATE`; `ignore=["n_eop"]` ยังตัดคอลัมน์ออก; test เดิมทั้งหมดผ่าน (AC-3.9) และ `SimilarityCostTest` ยังเร็วกว่า 15 วินาที
  - **dev (รอ QA):** `_align_group`: `common` ตาม key, `union` = `_header_union()` (key → ชื่อแสดง), `col_idx` คิดครั้งเดียวต่อ unit และ `canon_row` ใช้ `col_idx`; คืน `"col_idx"` ใน dict; `_resolve_column` ใช้ใน `_pick_date_column`/`_pick_suffix_column` (forced); `_row_date`/`_row_suffix` ใช้ `u.col()`; `_compare_group` ลูปเทียบใช้ `zip(compare_cols, col_idx[uo], col_idx[un])`, `old_date/new_date` ใช้ `u.col(date_col)`, sheet result มี `column_mismatches`, `dup_header_details` (`_column_mismatches`, `_dup_header_details`, `_unit_label`), `not_common_columns = len(column_mismatches)`; ชีตที่ข้ามใน `analyze` มี 2 key ใหม่ค่าว่าง; `_confirm_pairs.show_detail` รวมคอลัมน์ OLD/NEW ด้วย `header_key` test: `CommonColumnsByKeyTest` + `ExactHeaderRegressionTest` (ข้อมูลสุ่มแบบ seed 2 ไฟล์ 5 ชีต หัวตรงเป๊ะ รวมหัวซ้ำตรงตัวและคอลัมน์ที่มีไม่ครบ, 5 ชุด option ปกติ/pool/ignore+date/forced suffix/strict+customer เทียบ digest ของ pairs/changes/match_by/unpaired/pair_stats และ preview_pairs กับค่าที่คำนวณจากโค้ดก่อนแก้ → ตรงกันทุกชุด)
  - **qa:** ผ่าน `QACommonColumnsTest` (11 ข้อ, pool 1 ไฟล์ 2-3 ชีต: หัวต่างตัวพิมพ์/ช่องว่างถูกเทียบ, ชื่อแสดงจาก unit แรก, present/missing 3 unit, หัวซ้ำใช้ตัวแรก, `date_column`/`suffix_column`/ignore/EXCLUDED ต่างตัวพิมพ์, หัวตรงเป๊ะไม่มีคำเตือน) + `QAConfirmDialogMergeTest` (หน้าตรวจคู่รวม `N_EOP_BAL`/` n_eop_bal ` เป็นแถวเดียว ค่าถูก, headless Tk)

- [x] T9: คำเตือนคอลัมน์ในรายงาน Excel
  - ไฟล์: `ReportWriter.write` (บรรทัด `WARNING:` ใน `info` ของชีตรายงานแทนบรรทัดนับจำนวน/หัวซ้ำเดิม และตาราง "คำเตือนคอลัมน์" ในชีต Summary ต่อจากตาราง Field) (§2.6)
  - AC ที่ครอบคลุม: AC-3.6, AC-3.7
  - วิธีทดสอบ (qa): ใช้ข้อมูลของ T8 เขียนรายงานลง temp: ชีต `Account Comparison Report` มีเซลล์คอลัมน์ A ขึ้นต้น `WARNING:` ที่มีชื่อคอลัมน์ mismatch และ unit, และบรรทัดหัวซ้ำที่มีชื่อ + `G`; ไม่มีบรรทัด `Columns not in every file (not compared):` อีกแล้ว; ชีต `Summary` มีแถวหัว `["Table","ประเภท","Column","มีใน","ไม่มีใน / คอลัมน์ที่ข้าม"]` จำนวนแถวข้อมูล = จำนวนรายการ และ "ประเภท" ถูกต้อง; ข้อมูลที่หัวตรงกันเป๊ะ → ไม่มีแถวหัวนี้ และไม่มีเซลล์ `WARNING:`
  - **dev (รอ QA):** `column_warning_lines(sheet)` แทน 2 บรรทัดเดิมใน `info`; `column_warning_rows(result)` + ตารางใน Summary ที่ `w0 = max(k, r2 + 2) + 1` (ต่อชีต: mismatch ก่อน แล้วหัวซ้ำ) ไม่มีรายการ → ไม่เขียน test: `ReportColumnWarningTest`
  - **qa: ไม่ผ่าน 1 ข้อ (minor)** กรณีปกติผ่านทั้งหมด (3 ที่ครบ, ตาราง Summary ไม่ทับตาราง Field รวมแถวย่อยที่พับเก็บ, ไม่มีรายการ -> ไม่มีตาราง/บรรทัด) แต่
    ### บั๊ก: กลุ่มที่ถูกข้ามเพราะไม่มีคอลัมน์ร่วม ไม่มีบรรทัด WARNING: ในชีตรายงาน
    - Test: tests/test_qa_columns.py::QAReportWarningTest::test_skipped_group_no_common_columns_warns_everywhere
    - คาดหวัง: ชีต "Account Comparison Report" มีบรรทัด `WARNING: Column not compared ...` 4 บรรทัด (เหมือนที่ Summary และ format_summary มี 4 รายการ)
    - ได้จริง: 0 บรรทัด เพราะ `ReportWriter.write` เขียนแค่ `Sheet: ... (ข้าม - ...)` แล้ว `continue` สำหรับ sheet ที่ `skipped` โดยไม่เรียก `column_warning_lines(sheet)` แต่ `_compare_group` ตั้ง `skipped` = "ไม่มีคอลัมน์ร่วมที่เทียบได้" พร้อม `column_mismatches` ที่ไม่ว่าง
    - ขั้นตอนทำซ้ำ: pool_all_sheets=True, ชีต A หัว (V_ACCOUNT_NUMBER, N_A) แถว OLD, ชีต B หัว (ACCT_NO, N_B) แถว NEW -> analyze -> ReportWriter.write
    - AC ที่เกี่ยวข้อง: AC-3.6 (ทั้ง 3 ที่ควรตรงกัน)
  - **dev: แก้แล้ว รอ QA** ใน `ReportWriter.write` สาขา sheet ที่ `skipped` เขียน `column_warning_lines(sheet)` ต่อจากบรรทัด `Sheet: ... (ข้าม - ...)` (มีรายการ -> เว้น 1 แถวหลังบรรทัดสุดท้าย; entry ที่ไม่มี key ได้ list ว่าง -> ไม่เขียนอะไรเพิ่ม)
  - **qa (re-test): ผ่าน** test เดิม `test_skipped_group_no_common_columns_warns_everywhere` ผ่านแล้ว + เพิ่ม 4 ข้อใน `QAReportWarningTest`: `test_skipped_group_warning_block_layout` (หัวเรื่อง, ว่าง 1, WARNING 4 แถวติดกัน, ว่าง 1, ชีตถัดไป), `test_skipped_without_mismatch_keeps_old_layout` (หัวเรื่อง + ว่าง 1 เหมือนเดิม ไม่มี WARNING), `test_skipped_without_keys_no_extra_rows` (entry เก่าไม่มี key), `test_skipped_group_then_normal_group_not_overwritten` (pool 2 ไฟล์: กลุ่มที่ถูกข้ามตามด้วยกลุ่มปกติ หัวเรื่อง/ข้อมูล/ตารางไม่ถูกทับ) ทั้งชุด 253 test OK

- [x] T10: คำเตือนคอลัมน์ใน `format_summary`
  - ไฟล์: `format_summary` (§2.6)
  - AC ที่ครอบคลุม: AC-3.8
  - วิธีทดสอบ (qa): result ที่มี mismatch/หัวซ้ำ → มีบรรทัดขึ้นต้น `[!]` ที่มีชื่อคอลัมน์และชื่อชีต; ชีตที่มี 25 รายการ (สร้าง pool 2 ชีตที่หัวต่างกัน 25 คอลัมน์) → แสดง 20 บรรทัด + บรรทัด `... อีก 5 รายการ`; result ที่ไม่มีรายการ → ข้อความเหมือนเดิม (ไม่มีบรรทัดเตือนคอลัมน์)
  - **dev (รอ QA):** `_column_warning_texts(result)` (สูงสุด `MAX_COLUMN_WARNINGS = 20` ต่อชีต + `[!] {sheet}: ... อีก N รายการ`) ต่อจากบล็อก "Field ที่ต่างกัน" ใช้ `s.get()` จึงรับ result เก่าที่ไม่มี key ได้ test: `FormatSummaryColumnWarningTest`
  - **qa:** ผ่าน `QAFormatSummaryLimitTest` (5 ข้อ: 20 พอดีไม่มีบรรทัด "อีก", 21 -> "อีก 1", mismatch 18 + หัวซ้ำ 5 -> 20 บรรทัด + "อีก 3" และ Summary ในไฟล์ไม่จำกัด 23 แถว, จำกัดแยกต่อชีต, ตำแหน่งหลังบล็อก Field)

## ปิดงาน

- [x] T11: Regression + ประสิทธิภาพ
  - ไฟล์: ไม่แก้ source (qa เท่านั้น)
  - AC ที่ครอบคลุม: AC-1.6, AC-3.9 (ยืนยันรวม)
  - วิธีทดสอบ (qa): รัน test ทั้งหมด; จับเวลา `analyze` ข้อมูลแบบ `SimilarityCostTest` เทียบระหว่าง `customer_pairs=[]` กับมี 1,000 คู่ (ต้องยังต่ำกว่า 15 วินาที และเวลาไม่ควรโตตามจำนวนคู่อย่างชัดเจน); ถ้ามีไฟล์ W3 จริงในเครื่อง ให้ลองรัน CLI ด้วยมือและบันทึกเวลาเทียบกับก่อนแก้
  - **qa:** ชุดเต็ม 249 ข้อ: ผ่าน 248, fail 1 (บั๊ก T9 ด้านบน ไม่เกี่ยวกับ regression) | W3 จริง 230 คู่ (default): 9 ชีตตรง baseline ทุกค่า, pairs_not_found 0, ไม่มี column_mismatches/หัวซ้ำในไฟล์จริง (F3 ไม่เปลี่ยนผล) | customer_pairs 96054409->96054673: V_CUST_REF_CODE ต่าง 984 -> 0 (BILLS_D 7, LOAN_D 235, LOAN_TXN_W 500, LNDET_TXN_W 242) แถวที่จับคู่และคอลัมน์อื่นไม่เปลี่ยน | เวลา read_workbook 10.7s, analyze default 7.2/6.0s, มีคู่ลูกค้า 6.9/6.4s | SimilarityCostTest-data: 0 คู่ลูกค้า 5.9-6.0s vs 1,000 คู่ 4.5-5.8s (ไม่โตตามจำนวนคู่)

## รอบแก้ตาม review

อ้างอิง `docs/review.md` 🟡-1 ถึง 🟡-5 (ผู้ใช้ตัดสินใจแก้ทั้ง 5 ข้อก่อน commit) test ใหม่: `tests/test_review_fixes.py`

- [x] R1: กฎขอบซ้ายของเลขลูกค้า (🟡-1, เปลี่ยน spec ตามการตัดสินใจของผู้ใช้)
  - ไฟล์: `CustomerSwap` (`MIN_LEAD_ZEROS = 2`, `_left_boundary_ok`, `_replace_run`), `docs/spec.md` (กฎการแทนเลข + AC-1.4b), `docs/design.md` §2.1, §5
  - ทำอะไร: แทนเมื่อเลขลูกค้าอยู่ต้นกลุ่มตัวเลข, มี 0 ติดกันข้างหน้าอย่างน้อย 2 ตัว หรือมีแต่ 0 ถึงต้นกลุ่ม; 0 ตัวเดียวที่ต่อจากเลขอื่นไม่แทน (`9096054409`, `1096054409`, `7096054409`); คงกฎรักษาความยาว (AC-1.7)
  - **dev (รอ QA):** แก้ test เดิม 1 ข้อ `tests/test_qa_customer.py::QACustomerSwapApplyTest::test_preceded_by_zero_inside_bigger_number_is_replaced_per_spec` (`7096054409` ต้องไม่แทนแล้ว + เพิ่ม `70096054409` → `70096054673`) test ใหม่: `R1CustomerLeftBoundaryTest` (10 ข้อ)
  - **หมายเหตุ:** `400096054409` (`5` + `000` + `96054409`) มี 0 สามตัว จึงยังแทนตามกฎ >= 2 ตัว (review ยกเป็นตัวอย่างกรณีไม่ควรแทน รอผู้ใช้ยืนยัน ถ้าต้องการให้ไม่แทนให้ปรับ `MIN_LEAD_ZEROS`)
  - วิธีทดสอบ (qa): ค่าที่มี 0 ตัวเดียวคั่น → ไม่แทน/ต่าง; OLD30 และ `0096054409`, `096054409`, `X-96054409` → แทน; คู่ยาวไม่เท่ากันยังคงความยาว; analyze จริงกับ `9096054409`/`9096054673` → มี change
  - **qa:** ผ่าน `tests/test_qa_review.py::QAR1CustomerBoundaryTest` (12 ข้อ: `9096054409`/`1096054409`/`7096054409` และในข้อความไม่แทน+ต่าง, 0 >= 2 ตัว/ต้นกลุ่ม/มีแต่ 0 แทน, หลายค่าในเซลล์เดียว, AC-1.4, OLD30 + ChainSwap, AC-1.7 NEW สั้น/ยาว, analyze) mutation `MIN_LEAD_ZEROS=1` ทำให้ fail 7 ข้อ | W3 จริง: ไม่มีเซลล์ใดที่กฎใหม่ต่างจากกฎเดิม ผลตรง baseline ทุกค่า

- [x] R2: กลุ่มที่ไม่มีคอลัมน์ร่วมไม่นับคู่ว่าจับคู่แล้ว (🟡-2)
  - ไฟล์: `_compare_group`, `analyze` (`NO_COMMON_FLAG`, `REASON_NO_COMMON`)
  - ทำอะไร: ไม่สร้าง `pairs_out` / ไม่เพิ่ม `matched` เมื่อไม่มี `compare_cols`; คู่ที่ไม่ได้จับที่อื่นขึ้นใน `pairs_not_found` พร้อมเหตุผล "พบทั้งสองฝั่งแต่ชีตไม่มีคอลัมน์ร่วมที่เทียบได้"; key ของ `pair_stats` เหมือนเดิม (flag ชั่วคราวถูก pop ออก)
  - **dev (รอ QA):** test ใหม่: `R2NoCommonColumnsTest` (5 ข้อ: matched=0/total_pairs=0, reason, บรรทัด "รวม" ของ `format_summary` = 0 และ "Total matched account pairs: 0" + "Pairs never matched" ในรายงาน, คู่ที่จับได้ในอีกไฟล์ไม่ถูกรายงาน, กลุ่มปกติไม่เปลี่ยน)
  - วิธีทดสอบ (qa): pool 1 ไฟล์ ชีต A `(V_ACCOUNT_NUMBER, N_A)` / B `(ACCT_NO, N_B)` → ตรวจ result, `format_summary` และรายงาน Excel ให้ตรงกัน; test คำเตือนคอลัมน์ของ T9 เดิมยังผ่าน
  - **qa:** ผ่าน `QAR2NoCommonColumnsTest` (9 ข้อ: totals 0, key ของ pair_stats, reason, format_summary บรรทัด "รวม" = 0 0 0 + ข้าม, รายงาน footer + ชีต Summary (Matched pairs 0, Status ข้าม), พบฝั่งเดียวยังใช้เหตุผลเดิม, คู่ผสม, จับได้ในอีกไฟล์ทั้งสองลำดับ, กลุ่มปกติไม่เปลี่ยน)

- [x] R3: `_poll` ทำงานต่อแม้ callback โยน exception (🟡-3)
  - ไฟล์: `CBSAccountCompareApp._poll`, `_dispatch`, `_callback_failed`, `_run_bg(owns_busy=...)`, `_busy_guard`, `_release_busy`
  - ทำอะไร: ครอบ callback แต่ละตัว (traceback ลง stderr + status + messagebox) และ reschedule ใน `finally`; งาน COMPARE ใช้ `owns_busy=True` ถ้า callback พัง `_busy` กลับเป็น False และปุ่ม COMPARE เปิดใหม่
  - **dev (รอ QA):** test ใหม่: `R3PollTest` (4 ข้อ, headless Tk)
  - วิธีทดสอบ (qa): ใส่ callback ที่ raise ลงคิว → callback ถัดไปยังถูกเรียกและงานที่เข้าคิวทีหลังยังถูก poll; `_compare_done` ได้ผลผิดรูป → ปุ่มกลับเป็น normal; งานที่ไม่ใช่ COMPARE พัง → ไม่แตะ `_busy`
  - **qa:** ผ่าน `QAR3PollTest` (6 ข้อ: done/error/progress ในคิวเดียวกัน, reschedule หลายรอบ, reschedule แม้ messagebox พัง, `_compare_done` พัง/`_compare_failed` พัง/analyze พัง → `_busy=False` ปุ่ม normal)

- [x] R4: `preview_pairs` ไม่ทำให้ UI ค้าง (🟡-4)
  - ไฟล์: `_compare`, `_preview_ready`, `_preview_failed`, `_show_confirm`, `_start_analyze`, `_confirm_pairs(..., preview=None)`, `MSG_PREPARING_PREVIEW`
  - ทำอะไร: รัน `preview_pairs` ผ่าน `_run_bg` (สถานะ "กำลังเตรียมหน้าตรวจคู่...", ปุ่ม COMPARE ปิดและ `_busy=True` ตั้งแต่เริ่ม) แล้วเปิดหน้าตรวจคู่บน main thread ผ่าน `root.after`; No/ปิด/ผิดพลาด → เปิดปุ่มคืน; ไม่ได้ใช้ผล align ซ้ำใน `analyze` (optional)
  - **dev (รอ QA):** test ใหม่: `R4PreviewInBackgroundTest` (6 ข้อ, headless Tk: preview ไม่รันบน main thread และได้รายงานจริง, ยกเลิก, dialog พัง, preview พัง, กดซ้ำระหว่างเตรียม, `_confirm_pairs` ตัวจริงใช้ preview ที่ส่งมา)
  - วิธีทดสอบ (qa): ด้วยมือกับไฟล์ W3 กด COMPARE → หน้าต่างหลักต้องขยับ/แสดงสถานะ "กำลังเตรียมหน้าตรวจคู่..." ระหว่างรอ ไม่ขึ้น Not responding; กด No → ปุ่มกลับมาใช้ได้
  - **qa:** ผ่าน `QAR4PreviewTest` (11 ข้อ: preview นอก main thread, dialog บน main thread และไม่อยู่ใน stack ของ `_poll`, Tk หมุนได้ + สถานะ "กำลังเตรียมหน้าตรวจคู่..." ระหว่าง preview ค้าง, กดซ้ำระหว่างเตรียม/ระหว่าง dialog เปิดไม่เริ่มซ้ำ, No/ปิดหน้าต่าง/Yes ของหน้าต่างจริง, dialog พัง, preview พัง, validation ไม่ล็อก, `_confirm_pairs` แบบไม่ส่ง preview ยังคิดเอง) ไม่ได้ทดสอบด้วยมือกับ GUI จริง

- [x] R5: `.gitignore` ของโปรเจกต์ (🟡-5)
  - ไฟล์: `.gitignore` (ใหม่)
  - ทำอะไร: ignore `*.xlsx`, `*.xlsm`, `*.xls`, `~$*` (ไฟล์ lock ของ Excel), `.venv/`, `__pycache__/`, `*.pyc`, `.claude/settings.local.json`; `cbs_comparator.ico` ยัง track ได้; ไม่ ignore `excel_compare_new_backup_before_ui.py` (รอผู้ใช้ตัดสินใจ)
  - **dev (รอ QA):** ตรวจด้วย `git status --untracked-files=all` แล้ว ไฟล์ Excel, `.venv/`, `__pycache__/` ไม่ขึ้นแล้ว; โค้ดและ test ไม่ต้องใช้ไฟล์ Excel ใดในโฟลเดอร์ (test สร้างไฟล์ใน temp)
  - วิธีทดสอบ (qa): `git status --porcelain --untracked-files=all .` ต้องไม่มี `*.xlsx`, `.venv`, `__pycache__` แต่มี `cbs_comparator.ico`, `excel_compare_new.py`, `tests/`, `docs/`
  - **qa:** ผ่าน `QAR5GitignoreTest` (3 ข้อ) + `git status --porcelain --untracked-files=all -- .` ไม่มี xlsx/xlsm/xls/.venv/__pycache__; `cbs_comparator.ico` ไม่ถูก ignore (check-ignore rc=1) | ข้อสังเกต: `.claude/ai-office/**` (สำเนา template) ยังขึ้นเป็น untracked
- **qa (test ที่ไวต่อโหลด):** `tests/test_matching.py::SimilarityCostTest::test_many_rows_many_columns_is_fast` fail ได้เมื่อเครื่องโหลดหนัก (จำลอง 24 process บน 12 core: 49.5s > 15s) แก้ใน test ให้จับเวลาด้วย `time.process_time()` (CPU time) แทน `time.time()` คงขอบเดิม 15s; `tests/test_customer_swap.py::CustomerSwapPairsTest::test_many_pairs_do_not_slow_down` (ใช้จริง ~0.1s จากขอบ 5s) เปลี่ยนเป็น `process_time()` เช่นกัน ขอบเดิม 5s
