# Checkbase — Context.md

> 📅 Last Updated: 2026-02-14 (Session 3 - Refined)
> 🎯 จุด Save สำหรับทำงานต่อครั้งหน้า
> 🌐 Deploy: https://checkbase.vercel.app

---

## 📁 โครงสร้างโปรเจกต์

```
Checkbase/
├── index.html       ← หน้า UI หลัก (2 pages: ตรวจ Table + CheckBase100%)
├── app.js           ← Logic ทั้งหมด (parse, validate, render, export, autocomplete)
├── styles.css       ← Styling (dark theme, glassmorphism, config toolbar)
├── Context.md       ← ไฟล์นี้ (อัพเดทล่าสุดตาม Code จริง)
└── libs/
    └── xlsx.full.min.js  ← SheetJS สำหรับอ่าน/เขียน Excel
```

---

## 🎯 จุดประสงค์

เครื่องมือตรวจสอบคุณภาพข้อมูล **Crosstab จาก Excel** แบบอัตโนมัติ
- ทำงานบน **Browser** ไม่ต้อง install
- รองรับไฟล์ **N%** (Count + %) และ **% only**
- ตรวจ **6 กฎ** แล้วแสดงผลเป็นตาราง Matrix

---

## 📊 โครงสร้างไฟล์ Excel ที่รองรับ

```
Row 1: Conte Info / Previous / Next
Row 2: Not-Filtered
Row 3: Stub *(Question)    Sig Used: AB,CDE,FG,HIJKL
Row 4: Column numbers (0, 1, 2, 3...)
Row 5: Sig letters (A, B, C, D...)
Row 6: Profile | TOTAL | Male | Female | Gen Z | Gen X | Gen Y | GBKK | UPC | ...
Row 7: 1st row: Count / 2nd row: Column %
Row 8+: Data items
```

**สำคัญ:**
- Column A = row number / code
- Column B = item name
- Column C onwards = data values
- Row 6 Column C บางไฟล์เขียน "Profile" → ระบบเปลี่ยนเป็น "TOTAL" อัตโนมัติ

---

## 🔍 6 กฎตรวจสอบ (Rule Definitions)

อ้างอิงจาก `app.js` (`RULE_DEFS`):

| # | ชื่อ | ไอคอน | ฟังก์ชัน | รายละเอียด |
|---|------|-------|----------|------------|
| **R1** | ตรวจ Base Total | 🎯 | `rule4_demographicSubgroup` | ตรวจว่า Sub-items รวม = TOTAL ทุกคอลัมน์ (แนวตั้ง N + แนวนอน Banner) |
| **R2** | ตรวจ Base ข้ามข้อ | 📑 | `validateAll` (main loop) | เทียบ Base ข้าม sheet กับ sheet แรก + รองรับ Filter Conditions + Rawdata |
| **R3** | เช็ค Net+SubGroup | ➕ | `rule2_subgroupAdditivity` | ตรวจ Net → Subnet hierarchy: ลูกรวม ≥ แม่ (น้อยกว่า = Error) |
| **R4** | เช็ค Mean | 📈 | `rule4_checkMean` | ถ้ามี TB/BB keywords ต้องมีแถว Mean ด้วย |
| **R5** | เช็ค Frequency TB | 📊 | `rule5_checkFrequencyTB` | ค่า TB/BB ตรงกับ Scale items + รองรับ hidden codes (0 responses) |
| **R6** | เช็ค Missing Data | 🔍 | `rule6_missingData` | ตรวจ cell ว่าง/null ใน Count/Pct/Base |

---

## 🖥️ UI Architecture

### Pages (แยกอิสระ)
| Page | หน้าที่ | Upload |
|------|---------|--------|
| **ตรวจ Table** | ตรวจ 6 กฎ + ตาราง Matrix | อัพ Crosstab + Rawdata (สำหรับ R2) |
| **CheckBase 100%** | หา column ที่ Base=100% | อัพ Crosstab ของตัวเอง (อิสระ) |

### Upload Flow (ตรวจ Table)
1. **หน้าแรก**: Drop Zone สำหรับ **Crosstab** (ไฟล์หลัก) และ **Rawdata** (Optional สำหรับ R2)
2. เมื่อโหลด Crosstab เสร็จ → ปุ่ม "ถัดไป" จะปรากฏ
3. **หน้า Config Toolbar**: Toggle กฎ R1-R6, ช่องกรอก R2 Filter, ปุ่ม "ตรวจสอบ"

### ตาราง Matrix Results
- **R2 Inline Filter**: กรณี R2 Fail/Warning จะมีช่อง Input ให้พิมพ์ Filter ได้ทันที พร้อม Autocomplete จาก Rawdata

---

## 📐 Data Structure (Parsed Sheet)

```javascript
{
  sheetName: 'S1Z1',
  fileType: 'N%',          // or '%'
  headers: [{ name: 'TOTAL', colIdx: 2 }, ...],
  items: [
    { name: 'TOTAL', isTotal: true, count: [563, ...], pct: [100, ...] },
    { name: 'Net : GBKK', isNet: true, level: 1, ... }
  ],
  groups: [{ parent: {…}, children: [{…}] }],  // สำหรับ R3
  colSubgroups: [{ parentName: 'TOTAL', childNames: ['Male','Female'] }], // สำหรับ R1
  totalItem: { ... }
}
```

---

## ⚠️ Known Issues / Notes

1. **R2 Filter Syntax**: รองรับ `Sheet: Condition` เช่น `S1: S2=1` และ Logic `&` (AND), `|` (OR), `()`
2. **R5 Hidden Codes**: รองรับกรณี crosstab ซ่อน code ที่ 0 responses ออก — ใช้ fallback sum ตรวจสอบ
3. **Export**: รายงาน Excel 2 sheets (Summary + Details) + R7 Settings Export/Import

---

## SAVE POINT - 2026-02-16

### What changed today
- Restored `app.js` after accidental corruption, then re-applied active fixes.
- Validation scope changed to `TOTAL` column only for rule logic:
  - `R1` (`rule4_demographicSubgroup`) now checks TOTAL only.
  - `R2` (cross-sheet base in `validateAll`) now compares TOTAL base only.
  - `R3` (`rule2_subgroupAdditivity`) now evaluates TOTAL only.
  - `R5` (`rule5_checkFrequencyTB`) now evaluates TOTAL only.
  - `R6` (`rule6_missingData`) now checks missing only on TOTAL.
- Added constants in `app.js` for TOTAL-only behavior:
  - `TOTAL_COL_IDX = 0`
  - `TOTAL_COL_NAME = 'TOTAL'`
  - helper `getTotalColName(sheet)`
- Matrix sticky behavior hardened with floating header fallback (`setupFloatingMatrixHeader`) to avoid header disappearing while scrolling.
- Matrix header visual polish:
  - Increased contrast for readability.
  - Rounded top-left / top-right corners for both normal and floating header.
- Fixed severe mojibake issue in `index.html` by rewriting UI strings to clean UTF-8 text (currently English labels to avoid encoding regressions).

### Current UI/Behavior notes
- Main UI text is currently English (temporary stable mode after encoding issue).
- Report matrix and on-screen checks now reflect TOTAL-only rule checking.
- Floating header is active and follows horizontal scroll.

### Files touched in this session
- `app.js`
- `styles.css`
- `index.html`
- `Context.md`

### Recommended next step
- If Thai UI text is required again, restore Thai labels from a known UTF-8-safe source and re-encode carefully to avoid mojibake.

---

## SAVE POINT - 2026-02-16 (Update 2)

### Rule/Logic updates
- `R1` refined for mixed Net scenarios:
  - If `Grandnet >= 2` rows: check `Grandnet + None-like` against `TOTAL`.
  - Else if `Net >= 2` rows: check `Net + None-like` against `TOTAL`.
  - Else (general/hybrid):
    - if Net exists partially, count top-level Net + leaf rows outside Net blocks (avoid double count),
    - if no Net, count normal inner codes.
  - Excludes `NA/N/A` from R1 counting.
  - Includes `None-like` rows in R1 counting (e.g. `None`, `Don't know`, `Can't answer`, `No answer`, `Unknown`, `Refuse/Refused`).
  - Flexible rescue in Net-mode: when `Net + None-like < TOTAL`, include outside-Net leaf rows that are clearly `None-like`.
- `R3` enhanced hierarchy checks:
  - Existing check kept: sum(children) must not be lower than parent.
  - New check added: any child value must not exceed its direct parent (Grandnet->Net->Subnet->... all levels).
  - Error detail now identifies exact parent/child names and numeric difference in Thai-friendly wording.

### Error text consistency updates
- Unified readable Thai detail text via `formatDetailThai(...)` across:
  - matrix tooltip,
  - fail-details section below matrix,
  - Excel `Details` export.
- `R5` detail formatting fixed for object-style fail records (`box/expected/actual`) so they render correctly in UI + export.
- Export behavior aligned with on-screen status:
  - do not export warning-only details when the rule cell is `PASS`.

### Files touched in this update
- `app.js`
- `Context.md`

---

## SAVE POINT - 2026-02-17 (Home UX Update)

### Home page updates
- Added dedicated `Home` page as first-class sidebar menu entry.
- Moved landing content out of `Check Table` page into `Home` page.
- Added Thai product messaging to explain program value clearly for DP workflow.
- Added Home CTA navigation buttons:
  - `เริ่มตรวจ Check Table`
  - `ไปที่ CheckBase 100%`

### Rule visibility on Home
- Added a new Home section: `กฎการตรวจสอบทั้งหมด (R1-R6)`.
- Added 6 readable rule cards (Thai) explaining each rule's purpose:
  - R1 Base Total
  - R2 Cross-sheet Base
  - R3 Net/Subgroup hierarchy
  - R4 Mean presence
  - R5 TB/BB frequency consistency
  - R6 Missing data

### Motion and visual polish
- Added staged/staggered reveal animations to Home hero and cards.
- Added soft ambient glow drift animations for hero background.
- Added hover elevation/lighting interactions for metric cards, feature cards, and rule cards.
- Kept responsive layout for desktop/mobile with single-column fallback under smaller widths.

### Files touched in this update
- `index.html`
- `styles.css`
- `Context.md`

---

## SAVE POINT - 2026-02-17 (Clear File + Confirm Modal Update)

### Base100 updates
- Removed Base100 export button from UI (no file save flow in Base100 page).
- Added `เคลียร์ไฟล์` button on Base100 page.
- Added confirmation modal before clearing Base100 file/session data.
- Base100 clear action now resets:
  - parsed Base100 sheets
  - stored workbook reference
  - file input value
  - rendered result container
  - page state back to upload section

### Check Table updates
- Replaced top-right `✕` button with `🗑️ เคลียร์ไฟล์` button in Check Table header card.
- Added same confirmation modal flow (consistent with Base100) before clearing Check Table file.
- Check Table clear action still resets all relevant state:
  - Crosstab parsed sheets
  - Rawdata state + rawdata upload status UI
  - work area + results section visibility
  - upload section and drop zone content
  - R2 filter/tolerance UI

### Confirm modal visual polish
- Upgraded confirm message content to include a dedicated trash icon block.
- Kept shared modal component and added clearer action wording:
  - `ยืนยัน`
  - `ยกเลิก`

### Files touched in this update
- `index.html`
- `app.js`
- `styles.css`
- `Context.md`

---

## SAVE POINT - 2026-02-17 (Home Contact Simplify + Deploy)

### Home contact section
- Simplified `ติดต่อผู้พัฒนา Team DP` to show only one contact channel:
  - `Microsoft Teams: Team DP`
- Removed email chip from Home contact block to keep the contact UI concise.

### Files touched in this update
- `index.html`
- `Context.md`
