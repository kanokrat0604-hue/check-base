const path = require('path');
const { test, expect } = require('@playwright/test');

const fixtureDir = path.resolve(process.cwd(), 'tests', 'fixtures');
const validFixture = path.join(fixtureDir, 'valid_basic.xlsx');
const labelMissingFixture = path.join(fixtureDir, 'label_missing.xlsx');
const r3HierarchyPassFixture = path.join(fixtureDir, 'r3_hierarchy_pass.xlsx');
const r3HierarchyFailFixture = path.join(fixtureDir, 'r3_hierarchy_fail.xlsx');

async function openApp(page) {
  await test.step('เปิดหน้าเว็บและรอระบบพร้อมใช้งาน', async () => {
    await page.goto('/index.html');
    await expect(page.locator('#app-shell')).toBeVisible();
  });
}

async function goToCheckTable(page) {
  await test.step('ไปที่เมนู "ตรวจ Table"', async () => {
    await page.locator('.nav-item[data-page="check-table"]').click();
    await expect(page.locator('#page-check-table')).toHaveClass(/active/);
  });
}

async function uploadAndValidate(page, fixturePath) {
  await test.step('อัปโหลดไฟล์ Crosstab', async () => {
    await page.locator('#file-input').setInputFiles(fixturePath);
    await expect(page.locator('#btn-proceed')).toBeVisible();
  });

  await test.step('เข้าสู่หน้าตั้งค่าการตรวจสอบ', async () => {
    await page.locator('#btn-proceed').click();
    await expect(page.locator('#work-area')).toBeVisible();
  });

  await test.step('กดตรวจสอบและรอผลลัพธ์', async () => {
    await page.locator('#btn-validate').click();
    await expect(page.locator('#results-section')).toBeVisible();
  });
}

async function expectRuleStatusFirstRow(page, ruleIndex, expectedClass) {
  await test.step(`ตรวจสถานะคอลัมน์ R${ruleIndex} ให้เป็น ${expectedClass}`, async () => {
    // columns: Sheet, Type, Base, R1, R2, R3, R4, R5, R6
    const firstRow = page.locator('#results-container .matrix-table tbody tr').first();
    const cell = firstRow.locator('td').nth(2 + ruleIndex); // R1 => nth(3), ..., R6 => nth(8)
    await expect(cell).toHaveClass(new RegExp(expectedClass));
  });
}

test.describe('ชุดทดสอบ E2E ตามกฎ R1-R6', () => {
  test('R1: ตรวจ Base Total ต้องแสดงผ่านในไฟล์ตัวอย่างที่ถูกต้อง', async ({ page }) => {
    await openApp(page);
    await goToCheckTable(page);
    await uploadAndValidate(page, validFixture);
    await expectRuleStatusFirstRow(page, 1, 'cell-pass');
  });

  test('R2: ตรวจ Base ข้ามข้อ ต้องแสดงสถานะตามเงื่อนไขข้อมูล', async ({ page }) => {
    await openApp(page);
    await goToCheckTable(page);
    await uploadAndValidate(page, validFixture);
    await expectRuleStatusFirstRow(page, 2, 'cell-skip');
  });

  test('R3: เช็ค Net+SubGroup ต้องแสดงผลได้ในตารางสถานะ', async ({ page }) => {
    await openApp(page);
    await goToCheckTable(page);
    await uploadAndValidate(page, validFixture);
    await expectRuleStatusFirstRow(page, 3, 'cell-pass');
  });

  test('R4: เช็ค Mean ต้องแสดงสถานะตามเงื่อนไขข้อมูล', async ({ page }) => {
    await openApp(page);
    await goToCheckTable(page);
    await uploadAndValidate(page, validFixture);
    await expectRuleStatusFirstRow(page, 4, 'cell-fail');
  });

  test('R5: เช็ค Frequency TB ต้องแสดงผลได้ในตารางสถานะ', async ({ page }) => {
    await openApp(page);
    await goToCheckTable(page);
    await uploadAndValidate(page, validFixture);
    await expectRuleStatusFirstRow(page, 5, 'cell-pass');
  });

  test('R6: เคส Label Missing ต้องแสดงผลไม่ผ่านที่ R6', async ({ page }) => {
    await openApp(page);
    await goToCheckTable(page);
    await uploadAndValidate(page, labelMissingFixture);
    await expectRuleStatusFirstRow(page, 6, 'cell-fail');
  });
});

test.describe('ชุดทดสอบ E2E เพิ่มเติม: R3 แบบหลายลำดับชั้น', () => {
  test('R3 Multi-level: ต้องผ่านเมื่อ Grandnet > Net > Subnet > ... ถูกต้อง', async ({ page }) => {
    await openApp(page);
    await goToCheckTable(page);
    await uploadAndValidate(page, r3HierarchyPassFixture);
    await expectRuleStatusFirstRow(page, 3, 'cell-pass');
  });

  test('R3 Multi-level: ต้องไม่ผ่านและมีเหตุผลเมื่อชั้นลูกมากกว่าชั้นแม่', async ({ page }) => {
    await openApp(page);
    await goToCheckTable(page);
    await uploadAndValidate(page, r3HierarchyFailFixture);
    await expectRuleStatusFirstRow(page, 3, 'cell-fail');

    const firstRow = page.locator('#results-container .matrix-table tbody tr').first();
    const r3Cell = firstRow.locator('td').nth(5);
    await expect(r3Cell).toHaveAttribute('title', /มากกว่า|ต่าง/);
  });
});

test.describe('ชุดทดสอบ E2E ฟังก์ชันเสริม', () => {
  test('กดเคลียร์ไฟล์ในหน้าตรวจ Table แล้วต้องกลับสู่หน้าพร้อมอัปโหลด', async ({ page }) => {
    await openApp(page);
    await goToCheckTable(page);

    await test.step('อัปโหลดไฟล์เพื่อเตรียมทดสอบปุ่มเคลียร์', async () => {
      await page.locator('#file-input').setInputFiles(validFixture);
      await page.locator('#btn-proceed').click();
      await expect(page.locator('#work-area')).toBeVisible();
    });

    await test.step('กดเคลียร์ไฟล์และยืนยันในกล่องข้อความ', async () => {
      await page.locator('#btn-checktable-clear').click();
      await expect(page.locator('#modal-overlay')).toBeVisible();
      await page.locator('#modal-ok').click();
    });

    await test.step('ตรวจว่าหน้าถูกรีเซ็ตกลับเป็นโหมดอัปโหลด', async () => {
      await expect(page.locator('#upload-section')).toBeVisible();
      await expect(page.locator('#work-area')).toHaveClass(/hidden/);
    });
  });

  test('หน้าเช็ค Base100 ต้องอ่านไฟล์และแสดงผลสรุปหลังอัปโหลด', async ({ page }) => {
    await openApp(page);
    await test.step('ไปหน้าเช็ค Base100', async () => {
      await page.locator('.nav-item[data-page="base100"]').click();
      await expect(page.locator('#page-base100')).toHaveClass(/active/);
    });

    await test.step('อัปโหลดไฟล์และตรวจการแสดงผล', async () => {
      await page.locator('#base100-file-input').setInputFiles(validFixture);
      await expect(page.locator('#base100-results')).toBeVisible();
      await expect(page.locator('#base100-container .base100-sheet')).toHaveCount(1);
    });
  });
});

