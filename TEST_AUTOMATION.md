# Test Automation Guide

เอกสารนี้สรุปชุดทดสอบอัตโนมัติของโปรเจกต์ Checkbase

## ชุดทดสอบที่มี

1. Unit Tests (`Vitest`)
- ไฟล์: `tests/validation-core.test.cjs`
- ไฟล์: `tests/rules-edge.test.cjs`
- ครอบคลุม utility และ logic หลักของ R1/R3/R5/R6

2. Integration Tests (`Vitest` + fixture `.xlsx`)
- ไฟล์: `tests/integration.test.cjs`
- ใช้ไฟล์ fixture จริงจาก `tests/fixtures/*.xlsx`
- ทดสอบ flow: `parseWorkbook -> validateAll`

3. E2E Tests (`Playwright`)
- ไฟล์: `tests/e2e/app-flow.spec.cjs`
- ทดสอบหน้าเว็บจริง:
  - อัปโหลดไฟล์ -> Validate -> ดูผล Matrix
  - ตรวจ R6 จากเคส Label Missing
  - ปุ่ม Clear + Modal ยืนยัน
  - หน้า Base100 อัปโหลดและแสดงผล

## Fixtures

สร้างอัตโนมัติด้วย:

```bash
npm run prepare:fixtures
```

สคริปต์: `tests/fixtures/generate-fixtures.cjs`

ไฟล์ที่สร้าง:
- `tests/fixtures/valid_basic.xlsx`
- `tests/fixtures/label_missing.xlsx`
- `tests/fixtures/r3_none_case.xlsx`

## คำสั่งใช้งาน

1. ติดตั้ง dependencies:

```bash
npm install
```

2. รัน Unit + Integration:

```bash
npm test
```

3. รันเฉพาะ Unit:

```bash
npm run test:unit
```

4. รันเฉพาะ Integration:

```bash
npm run test:integration
```

5. รัน E2E:

```bash
npm run test:e2e
```

6. ครั้งแรกของ E2E (ถ้ายังไม่มี browser):

```bash
npx playwright install chromium
```

## หมายเหตุ

- Playwright report จะอยู่ในโฟลเดอร์ `playwright-report`
- โฟลเดอร์ `node_modules`, `playwright-report`, `test-results` ถูกเพิ่มใน `.gitignore` แล้ว
