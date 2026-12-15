# Code Review — 2026-12-14

ขอบเขต: `excel_compare_new.py` (untracked ไม่มี diff) ตรวจทุกส่วนที่เปลี่ยนวันนี้ ทั้งงานช่วงเช้า (Thai shortcuts, row alignment, AccountSwap, fast XLSX reader, scan_accounts/AccountLookup, background recompute, preview/confirm, report formula-safety, Summary) และ F1–F3 ของ ai-office
Test: `python -m unittest discover -s tests -p "test_*.py"` → **253 tests OK** (26 วินาที)
หลักฐานที่รันเอง (scratchpad): `probe1.py` (customer boundary + กลุ่มที่ถูกข้าม), `probe2.py` (formula-safety), `probe3.py` (fast reader เทียบกับ openpyxl: ตรงกันทุกแถว), `probe4.py` (headerless), `probe5.py` (ความเร็ว AccountSwap)

## สรุป
**ผ่าน (มีข้อควรแก้)** — 🔴 0, 🟡 5, 🟢 12

ไม่พบปัญหาที่ทำให้ผลผิดโดยไม่มี spec รองรับ ข้อมูลเสียหาย หรือช่องโหว่ความปลอดภัยในโค้ด
- regex ของ `AccountSwap` สร้างจาก key ที่มีแต่ตัวเลข จึง inject ไม่ได้ ส่วน `CustomerSwap` ไม่ได้สร้าง regex จาก input
- กันสูตรในรายงานได้ผล (`=1+1` ถูกเก็บเป็นชนิด `s`)
- Tk ถูกเรียกเฉพาะบน main thread ผ่าน `_queue`/`_poll`
- fast reader ให้ค่าเหมือน openpyxl ในกรณีที่ทดสอบ (rich text, entity, bool, date/time/timedelta, สูตร, ข้อความไทย)

ข้อ 🟡-1 ทำงานตรงตาม spec แต่ทำให้ได้ผล "เท่ากัน" ผิด ๆ แบบเงียบได้ ควรให้ผู้ใช้ตัดสินใจ

## 🔴 Critical (ต้องแก้ก่อน merge)
- ไม่มี

## 🟡 Warning (ควรแก้)

- **🟡-1 [excel_compare_new.py:252-267 `CustomerSwap._replace_run`, บรรทัด 259] กฎ "ข้างหน้าเป็นเลข 0" กว้างเกินไป ทำให้ตัวเลขอื่นถูกนับว่าเท่ากันแบบเงียบ ๆ**
  - สถานการณ์: กรอกคู่ `96054409 -> 96054673` แล้วเซลล์ OLD/NEW เป็น `9096054409`/`9096054673`, `1096054409`/`1096054673` หรือ `400096054409`/`400096054673` ผลคือ `values_equal(...) == True` ทั้งหมด (ยืนยันใน `probe1.py`) เพราะมีเลข `0` ตัวเดียวคั่นก่อนเลขลูกค้าก็ผ่านเงื่อนไขแล้ว
  - ผลกระทบ: ค่าเหล่านี้อาจเป็นยอดเงิน เลขอ้างอิง หรือเลขบัญชีอื่น และกฎนี้ใช้กับทุกคอลัมน์ (Q1) ผลต่างจริงจึงหายจากรายงานโดยไม่มีอะไรบอก กรณีเลขลูกค้าอยู่เดี่ยว ๆ ในคอลัมน์ยอดเงิน design §4 ข้อ 2 ยอมรับความเสี่ยงไว้แล้ว แต่กรณี "มีเลขอื่นนำหน้าแล้วตามด้วย 0" ไม่มีใน AC และไม่มีที่ไหนอธิบายไว้
  - แนวทางแก้ (ต้องถามผู้ใช้ก่อน เพราะเปลี่ยนกฎใน spec): (ก) ยอมให้แทนเฉพาะเมื่อ 0 ที่อยู่หน้าเลขลูกค้ายาวอย่างน้อย N ตัว (เช่น ≥ 2) หรือเมื่อเลขลูกค้าอยู่ต้นกลุ่มตัวเลข (`z == 0`), (ข) ให้เลือกคอลัมน์ที่ใช้กฎได้ หรือ (ค) อย่างน้อยให้นับ/แสดงจำนวนเซลล์ที่ "เท่ากันเพราะแทนเลขลูกค้า" ต่อคอลัมน์ในรายงาน ผู้ใช้จะได้เห็นว่ากฎทำงานตรงไหนบ้าง

- **🟡-2 [excel_compare_new.py:1514-1543, 1580-1581 `_compare_group`; 1689 `analyze`] กลุ่มที่ถูกข้ามเพราะ "ไม่มีคอลัมน์ร่วม" ยังนับคู่ว่าจับคู่แล้ว**
  - สถานการณ์: ใช้ `pool_all_sheets=True` โดยชีต A มีหัว `(V_ACCOUNT_NUMBER, N_A)` และชีต B มีหัว `(ACCT_NO, N_B)` ผลคือ sheet `skipped` ไม่ว่าง แต่ `len(pairs)=1`, `total_pairs=1`, `pair_stats[0]["matched"]=1` และ `pairs_not_found=[]` (ยืนยันใน `probe1.py`) บรรทัด "รวม" ของ `format_summary` และ "Total matched account pairs" ในรายงานจึงนับคู่นี้ด้วย
  - ผลกระทบ: คู่บัญชีนี้ไม่ถูกเทียบเลยสักคอลัมน์ แต่ไม่ขึ้นใน "คู่ที่ไม่ได้จับคู่เลย" ผู้ใช้อาจคิดว่าเทียบแล้วไม่มีผลต่าง พฤติกรรมนี้มีมาก่อน แต่ F3 ทำให้มีกลุ่มแบบนี้พร้อมคำเตือนคอลัมน์ให้เห็นบ่อยขึ้น
  - แนวทางแก้: ใน `_compare_group` ถ้า `not compare_cols` ให้ return ก่อนสร้าง `pairs_out` และไม่เพิ่ม `stats[pi]["matched"]` (ยังนับ `old_found`/`new_found` ได้) ส่วน reason ใน pair_stats ให้เป็นเช่น "พบทั้งสองฝั่งแต่ไม่มีคอลัมน์ร่วมที่เทียบได้"

- **🟡-3 [excel_compare_new.py:3097-3114 `_poll`] ถ้า callback โยน exception การ poll จะหยุดถาวร**
  - สถานการณ์: callback `done`/`error` (เช่น `_apply_recompute`, ฟังก์ชันใน `_recompute_then`, `_compare_done` → `format_summary`) โยน exception ทำให้หลุดออกจาก `_poll` ก่อนถึง `self.root.after(100, self._poll)` ที่บรรทัด 3112
  - ผลกระทบ: งานเบื้องหลังรอบต่อ ๆ ไปจะไม่ถูกนำผลมาแสดง ถ้าเกิดระหว่าง COMPARE ปุ่มจะ disabled ค้างและ `_busy` เป็น True ตลอด ผู้ใช้ต้องปิดโปรแกรม (ตอนนี้ `_recompute` ทั้งหมดใช้เส้นทางนี้แล้ว)
  - แนวทางแก้: ครอบการเรียก `item[1](...)` แต่ละครั้งด้วย `try/except Exception` แล้วเขียน traceback ลง stderr หรือย้ายการ reschedule ไปไว้ใน `finally`

- **🟡-4 [excel_compare_new.py:3730 → 3761 `_confirm_pairs` → `preview_pairs`] `preview_pairs` ทำงานบน main thread กับข้อมูลใหญ่**
  - สถานการณ์: ไฟล์ W3 (375k แถว) ต้องรัน `prepare_units` และ `_align_group` ครบทุกกลุ่ม (รวมการจัดอันดับความเหมือน) บน Tk thread ก่อนหน้าต่างตรวจคู่จะเปิด QA จับเวลา analyze ได้ราว 6–7 วินาที หน้าต่างจึงค้าง ("Not responding") ประมาณนั้นโดยไม่มีสถานะบอก หลังกด Yes ยังต้องรัน `prepare_units`/`_align_group` ใหม่หมดใน `analyze` อีกรอบ
  - แนวทางแก้: รัน `preview_pairs` ผ่าน `_run_bg` (แสดงสถานะ "กำลังเตรียมหน้าตรวจคู่...") แล้วค่อยเปิด dialog ใน callback และถ้าทำได้ให้ส่ง units/align ที่คิดแล้วกลับไปใช้ซ้ำใน `analyze` (ระวังกรณี `pinned_rows`)

- **🟡-5 [โฟลเดอร์โปรเจกต์ ไม่มี `.gitignore`; `../.gitignore` ถูกลบใน working tree] ข้อมูลจริงเสี่ยงหลุดเข้า git**
  - สถานการณ์: ทั้งโฟลเดอร์เป็น untracked (`?? ./`) และในโฟลเดอร์มี `W3_20261117_092308.xlsx` (10 MB), `Issues logs_Loan  R3.xlsx`, รายงาน `*_account_compare_report_*.xlsx` 3 ไฟล์, `compare_excel_newcore.xlsx`, `.venv/`, `__pycache__/` ถ้ารัน `git add .` ตอน commit (จุดอนุมัติที่ 2) ข้อมูลบัญชี/ลูกค้าจริงของการ migrate จะเข้า repo
  - แนวทางแก้: ก่อน commit ให้เพิ่ม `.gitignore` (`*.xlsx`, `*.xlsm`, `.venv/`, `__pycache__/`) หรือ add เฉพาะ `excel_compare_new.py`, `tests/`, `docs/` แล้วพิจารณาด้วยว่าเลขลูกค้าจริงใน test/spec (เช่น `96054409`) ควรเปลี่ยนเป็นเลขสมมติหรือไม่

## 🟢 Suggestion (ทางเลือก)

- [excel_compare_new.py:759-762 `Unit.headerless`] คอลัมน์ที่ถูกข้ามเพราะหัวซ้ำ (เช่น `n_eop_bal` ที่คอลัมน์ C) ไปโผล่ใน "Columns without a header (not compared): C" ด้วย ทั้งที่มีหัว (ยืนยันใน `probe4.py`) จึงรายงานซ้ำและข้อความชวนเข้าใจผิด แนะนำให้รวม index ใน `dup_skipped` เข้าไปใน `used` ก่อนคำนวณ `headerless`
- [excel_compare_new.py:1363-1365 `_align_group`] การจับ `ignore` ใช้ `p in c.lower()` กับชื่อของ unit แรก ถ้าผู้ใช้ใส่ `eop bal` แต่หัวจริงเป็น `EOP  BAL` (2 ช่องว่าง) จะจับไม่ได้ ถ้าเทียบด้วย `header_key(p) in header_key(c)` จะสอดคล้องกับ F3
- [excel_compare_new.py:3180-3187 `_after_files_loaded`] `if False and ...` เป็น dead code (`has_pairs`, `auto` และสาขา `if auto:` ไม่ถูกใช้) ทำให้ `suggest_split_by_file` (1159) ไม่มีที่เรียกจริง ถ้าตัดสินใจเลิกใช้แล้วให้ลบออก
- [excel_compare_new.py:3344, 3352] `self.account_index` ถูกสร้างในเธรดเบื้องหลัง (dict ของบัญชีหลายแสนรายการ) แต่ไม่มีที่อ่านเลย ลบออกได้ ประหยัดเวลาและหน่วยความจำ
- [excel_compare_new.py:3446-3461 `_render_accounts`] บัญชีที่ `scan_accounts` แยกเป็นเลขเต็ม (6 หลักท้ายซ้ำกัน) มี `a["key"]` เป็นเลขเต็ม แต่ `old_no`/`new_no` ใช้ key 6 หลัก บัญชีพวกนี้จึงไม่ขึ้นป้าย/สี OLD n / NEW n ในรายการ (กระทบแค่การแสดงผล) ใช้ `self.account_lookup.find(po)` แทนได้
- [excel_compare_new.py:3424-3425 `_render_sheets`] ป้าย "(กำหนดเอง)" เทียบ `u.account_name == self.account_overrides[...]` แบบตรงตัว ตอนนี้ `account_name` เป็นชื่อในชีต (`col_name`) ถ้าผู้ใช้พิมพ์ต่างตัวพิมพ์ป้ายจะหาย ให้เทียบด้วย `header_key`
- [excel_compare_new.py:2175-2179 `ReportWriter.write`] `sheet.iter_rows()` ในโหมดเขียนสร้าง cell ว่างครบทั้งสี่เหลี่ยม max_row × max_col (ทดสอบ: จาก 3 เป็น 150,000 cells) ขนาดไฟล์ไม่โต แต่เปลืองหน่วยความจำ/เวลากับรายงานใหญ่ วน `sheet._cells.values()` หรือแปลงตอนเขียนค่าแทนได้
- [excel_compare_new.py:77-79 `cell_text`] float ที่ ≥ 1e15 ออกมาเป็น exponent (`1.95642837019562e+15`) ทำให้ `1956428370195642.0` เท่ากับ `1956428370195648.0` และไม่ผ่าน `numeric_value` ปัญหานี้มีมาก่อน (เดิม `%.12g` แย่กว่า) และเกิดได้น้อยเพราะ Excel เก็บ 15 หลัก ถ้า `value == int(value)` ใช้ `str(int(value))` ได้ทุกขนาด
- [excel_compare_new.py:206-212 กับ 367-369] `_pair_item_text` ซ้ำ logic แปลง float จำนวนเต็มกับ `AccountNormalizer.digits_only` แยกเป็น helper เดียว (`_int_if_whole(value)`) ได้
- [excel_compare_new.py:194 `AccountSwap`] ทางเลือกที่สอง `({0})(?=000(?!\d))` ไม่มีขอบซ้าย จึงแทนเลขบัญชีที่อยู่กลางตัวเลขใดก็ได้ที่ลงท้าย `000` (เช่น ยอด `119564283000` กับบัญชี `19564283`) ถ้าจะให้แคบลงอาจบังคับว่ากลุ่มตัวเลขต้องยาว > 12 หลัก (แบบเลขยาวจริง) อนึ่ง `probe5.py` ยืนยันว่าความเร็วไม่โตตามจำนวนคู่ (230 คู่ 0.04 วินาที, 5,000 คู่ 0.07 วินาที ต่อ 20k เซลล์)
- [excel_compare_new.py:2445-2463 `_install_layout_independent_shortcuts`] keycode 86/67/88/65 เป็นของ Windows เท่านั้น บน X11 keycode 65 คือ Space ทำให้ Ctrl+Space กลายเป็น SelectAll ควรครอบด้วย `if sys.platform == "win32"` และ handler ถูก bind_class ซ้ำ (`add="+"`) ทุกครั้งที่สร้าง app บน root เดิม
- [รูปแบบ/ความทนทาน] `_fx_col(letters, cache={})` (491) ใช้ mutable default เป็น cache ควรใช้ dict ระดับโมดูลให้ชัด; `import codecs` อยู่ในฟังก์ชัน (581); บรรทัด 2147 ยาวเกิน PEP 8; `cli_options` (4454) ส่ง `OSError` ต่อเมื่อไม่พบไฟล์ `--cust-pairs-file`/`--pairs-file` แต่ `main` (4568) จับแค่ `ValueError` ผู้ใช้จึงเห็น traceback แทน `[ERROR] ...`
