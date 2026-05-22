const path = require('path');
const XLSX = require('xlsx');
const { loadAppContext } = require('./load-app-context.cjs');

let ctx;

beforeAll(() => {
  ctx = loadAppContext({ useRealXlsx: true });
});

function readFixture(name) {
  const file = path.resolve(process.cwd(), 'tests', 'fixtures', name);
  return XLSX.readFile(file, {
    cellStyles: true,
    cellNF: true,
    cellHTML: true,
    cellFormula: true
  });
}

describe('Integration: parseWorkbook + validateAll with real .xlsx fixtures', () => {
  it('parses valid_basic.xlsx and returns one parsed sheet', () => {
    const wb = readFixture('valid_basic.xlsx');
    const sheets = ctx.parseWorkbook(wb);
    expect(sheets.length).toBe(1);
    expect(sheets[0].sheetName).toBe('Q_VALID');
    expect(sheets[0].totalItem).toBeTruthy();
    expect((sheets[0].totalItem.count || [])[0]).toBe(100);
  });

  it('label_missing.xlsx should pass R1 and fail R6', () => {
    const wb = readFixture('label_missing.xlsx');
    const sheets = ctx.parseWorkbook(wb);
    const results = ctx.validateAll(sheets, { tolerance: 1, rules: [1, 6] }, new Map());
    expect(results.length).toBe(1);
    const r1 = results[0].rules.find((r) => r.ruleId === 1);
    const r6 = results[0].rules.find((r) => r.ruleId === 6);
    expect(r1.status).toBe('pass');
    expect(r6.status).toBe('fail');
  });

  it('r3_none_case.xlsx should not fail R3 because (R132) None is excluded from hierarchy', () => {
    const wb = readFixture('r3_none_case.xlsx');
    const sheets = ctx.parseWorkbook(wb);
    const results = ctx.validateAll(sheets, { tolerance: 1, rules: [3] }, new Map());
    expect(results.length).toBe(1);
    const r3 = results[0].rules.find((r) => r.ruleId === 3);
    expect(r3.status).toBe('pass');
  });

  it('r1_fail_case.xlsx should fail R1', () => {
    const wb = readFixture('r1_fail_case.xlsx');
    const sheets = ctx.parseWorkbook(wb);
    const results = ctx.validateAll(sheets, { tolerance: 1, rules: [1] }, new Map());
    const r1 = results[0].rules.find((r) => r.ruleId === 1);
    expect(r1.status).toBe('fail');
  });

  it('r3_fail_case.xlsx should fail R3', () => {
    const wb = readFixture('r3_fail_case.xlsx');
    const sheets = ctx.parseWorkbook(wb);
    const results = ctx.validateAll(sheets, { tolerance: 1, rules: [3] }, new Map());
    const r3 = results[0].rules.find((r) => r.ruleId === 3);
    expect(r3.status).toBe('fail');
  });

  it('r4_fail_case.xlsx should fail R4 (TB exists but Mean is missing)', () => {
    const wb = readFixture('r4_fail_case.xlsx');
    const sheets = ctx.parseWorkbook(wb);
    const results = ctx.validateAll(sheets, { tolerance: 1, rules: [4] }, new Map());
    const r4 = results[0].rules.find((r) => r.ruleId === 4);
    expect(r4.status).toBe('fail');
  });

  it('r5_fail_case.xlsx should fail R5', () => {
    const wb = readFixture('r5_fail_case.xlsx');
    const sheets = ctx.parseWorkbook(wb);
    const results = ctx.validateAll(sheets, { tolerance: 1, rules: [5] }, new Map());
    const r5 = results[0].rules.find((r) => r.ruleId === 5);
    expect(r5.status).toBe('fail');
  });

  it('r2_suite.xlsx should support R2 pass/fail/warning in one workbook', () => {
    const wb = readFixture('r2_suite.xlsx');
    const sheets = ctx.parseWorkbook(wb);
    const results = ctx.validateAll(
      sheets,
      { tolerance: 1, rules: [2] },
      new Map([['Q_R2_WARN', 'Q_REF=1 & Q_REF=2']]) // AND on Crosstab => non-calculable => warning
    );

    const bySheet = new Map(results.map(r => [r.sheetName, r]));
    expect(bySheet.get('Q_REF').rules.find(r => r.ruleId === 2).status).toBe('pass');
    expect(bySheet.get('Q_R2_PASS').rules.find(r => r.ruleId === 2).status).toBe('pass');
    expect(bySheet.get('Q_R2_FAIL').rules.find(r => r.ruleId === 2).status).toBe('fail');
    expect(bySheet.get('Q_R2_WARN').rules.find(r => r.ruleId === 2).status).toBe('warning');
  });
});
