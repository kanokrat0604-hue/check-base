const { loadAppContext } = require('./load-app-context.cjs');

let ctx;

beforeAll(() => {
  ctx = loadAppContext();
});

describe('Core parsing utilities', () => {
  it('toNum parses number and numeric text', () => {
    expect(ctx.toNum(42)).toBe(42);
    expect(ctx.toNum('score=123.5')).toBe(123.5);
    expect(ctx.toNum('N/A')).toBe(null);
  });

  it('detectFileType returns N% when header contains count', () => {
    const data = [
      ['meta', 'Count'],
      [],
      [],
      [],
      [],
      ['', 'TOTAL', 100, 100]
    ];
    expect(ctx.detectFileType(data)).toBe('N%');
  });

  it('tokenize and parseExpr build OR AST', () => {
    const tokens = ctx.tokenize('(S9=5 | S8!=4)');
    const ast = ctx.parseExpr(tokens);
    expect(ast.type).toBe('or');
    expect(ast.left.type).toBe('cond');
    expect(ast.right.type).toBe('cond');
    expect(ast.left.sheet).toBe('S9');
    expect(ast.right.op).toBe('!=');
  });

  it('isNoneRow detects coded None labels like (R132) None', () => {
    expect(ctx.isNoneRow('(R132) None')).toBe(true);
    expect(ctx.isNoneRow('499) None')).toBe(true);
  });
});

describe('Rule behavior smoke tests', () => {
  it('R6 fails when label missing has TOTAL frequency', () => {
    const sheet = {
      sheetName: 'Q_TEST',
      headers: [{ name: 'TOTAL', colIdx: 2 }],
      items: [
        { name: 'TOTAL', isTotal: true, count: [100] },
        { name: '(ไม่มี Label)', isTotal: false, isLabelMissing: true, count: [3], rowNum: 22 }
      ],
      totalItem: { count: [100] },
      groups: []
    };

    const r6 = ctx.rule6_missingData(sheet);
    expect(r6.status).toBe('fail');
    expect(r6.details.length).toBe(1);
    expect(String(r6.details[0].issue)).toContain('ไม่มี Label');
  });

  it('validateAll runs selected rules only', () => {
    const sheet = {
      sheetName: 'Q_TEST',
      fileType: 'N%',
      headers: [{ name: 'TOTAL', colIdx: 2 }],
      items: [
        { name: 'TOTAL', isTotal: true, isNet: false, isNone: false, count: [10] },
        { name: '(ไม่มี Label)', isTotal: false, isNet: false, isNone: false, isLabelMissing: true, count: [10], rowNum: 30 }
      ],
      totalItem: { count: [10] },
      groups: []
    };

    const results = ctx.validateAll([sheet], { tolerance: 1, rules: [1, 6] }, new Map());
    expect(results.length).toBe(1);
    const r1 = results[0].rules.find((r) => r.ruleId === 1);
    const r6 = results[0].rules.find((r) => r.ruleId === 6);
    expect(r1).toBeTruthy();
    expect(r6).toBeTruthy();
    expect(r6.status).toBe('fail');
  });
});
