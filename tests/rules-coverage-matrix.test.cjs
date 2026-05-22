const { loadAppContext } = require('./load-app-context.cjs');

let ctx;

beforeAll(() => {
  ctx = loadAppContext();
});

function makeSheet({ sheetName = 'S_TEST', items, total = 100, fileType = 'N%', groups = [] }) {
  return {
    sheetName,
    fileType,
    headers: [{ name: 'TOTAL', colIdx: 2 }],
    totalItem: { name: 'TOTAL', isTotal: true, count: [total] },
    items: [{ name: 'TOTAL', isTotal: true, count: [total] }, ...items],
    groups
  };
}

describe('Coverage Matrix: R1-R6 status paths', () => {
  it('R1: pass / fail / skip', () => {
    const r1PassSheet = makeSheet({
      items: [
        { name: 'A', isTotal: false, isNet: false, isNone: false, count: [60] },
        { name: 'B', isTotal: false, isNet: false, isNone: false, count: [40] }
      ]
    });
    expect(ctx.rule4_demographicSubgroup(r1PassSheet, 1).status).toBe('pass');

    const r1FailSheet = makeSheet({
      items: [
        { name: 'A', isTotal: false, isNet: false, isNone: false, count: [60] },
        { name: 'B', isTotal: false, isNet: false, isNone: false, count: [36] }
      ]
    });
    expect(ctx.rule4_demographicSubgroup(r1FailSheet, 1).status).toBe('fail');

    const r1SkipSheet = {
      sheetName: 'S_SKIP',
      fileType: 'N%',
      headers: [{ name: 'TOTAL', colIdx: 2 }],
      totalItem: null,
      items: [],
      groups: []
    };
    expect(ctx.rule4_demographicSubgroup(r1SkipSheet, 1).status).toBe('skip');
  });

  it('R2 via validateAll: pass / fail / warning', () => {
    const ref = makeSheet({
      sheetName: 'S_REF',
      total: 100,
      items: [
        { name: 'Code 1', code: 1, isTotal: false, isNet: false, isNone: false, count: [60] },
        { name: 'Code 2', code: 2, isTotal: false, isNet: false, isNone: false, count: [40] }
      ]
    });
    const pass = makeSheet({
      sheetName: 'S_PASS',
      total: 100,
      items: [{ name: 'Any', code: 1, isTotal: false, isNet: false, isNone: false, count: [100] }]
    });
    const fail = makeSheet({
      sheetName: 'S_FAIL',
      total: 80,
      items: [{ name: 'Any', code: 1, isTotal: false, isNet: false, isNone: false, count: [80] }]
    });
    const warn = makeSheet({
      sheetName: 'S_WARN',
      total: 80,
      items: [{ name: 'Any', code: 1, isTotal: false, isNet: false, isNone: false, count: [80] }]
    });

    const results = ctx.validateAll(
      [ref, pass, fail, warn],
      { tolerance: 1, rules: [2] },
      new Map([['S_WARN', 'S_REF=1 & S_REF=2']])
    );

    const bySheet = new Map(results.map(r => [r.sheetName, r]));
    expect(bySheet.get('S_REF').rules.find(r => r.ruleId === 2).status).toBe('pass');
    expect(bySheet.get('S_PASS').rules.find(r => r.ruleId === 2).status).toBe('pass');
    expect(bySheet.get('S_FAIL').rules.find(r => r.ruleId === 2).status).toBe('fail');
    expect(bySheet.get('S_WARN').rules.find(r => r.ruleId === 2).status).toBe('warning');
  });

  it('R3: pass / fail (child greater than parent)', () => {
    const parent = { name: 'Net : Product', count: [100] };

    const passSheet = makeSheet({
      groups: [{ parent, children: [{ name: 'Subnet : A', count: [60] }, { name: 'Subnet : B', count: [40] }] }],
      items: []
    });
    expect(ctx.rule2_subgroupAdditivity(passSheet, 1).status).toBe('pass');

    const failSheet = makeSheet({
      groups: [{ parent, children: [{ name: 'Subnet : A', count: [120] }, { name: 'Subnet : B', count: [10] }] }],
      items: []
    });
    expect(ctx.rule2_subgroupAdditivity(failSheet, 1).status).toBe('fail');
  });

  it('R4: pass (no trigger), pass (has mean), fail (trigger no mean)', () => {
    const noTrigger = makeSheet({
      items: [{ name: 'Option A', isTotal: false, isNet: false, isNone: false, count: [100] }]
    });
    expect(ctx.rule4_checkMean(noTrigger).status).toBe('pass');

    const hasMean = makeSheet({
      items: [
        { name: 'TB', isTotal: false, isNet: false, isNone: false, count: [60] },
        { name: 'Mean', isTotal: false, isNet: false, isNone: false, count: [3.9] }
      ]
    });
    expect(ctx.rule4_checkMean(hasMean).status).toBe('pass');

    const missingMean = makeSheet({
      items: [{ name: 'TB', isTotal: false, isNet: false, isNone: false, count: [60] }]
    });
    expect(ctx.rule4_checkMean(missingMean).status).toBe('fail');
  });

  it('R5: pass / fail / pass(with warning detail when TB is mid scale)', () => {
    const passSheet = makeSheet({
      items: [
        { name: 'TB', isTotal: false, isNet: false, isNone: false, count: [10] },
        { name: 'T2B', isTotal: false, isNet: false, isNone: false, count: [30] },
        { name: 'BB', isTotal: false, isNet: false, isNone: false, count: [50] },
        { name: 'B2B', isTotal: false, isNet: false, isNone: false, count: [90] },
        { name: 'Scale 1', isTotal: false, isNet: false, isNone: false, count: [10] },
        { name: 'Scale 2', isTotal: false, isNet: false, isNone: false, count: [20] },
        { name: 'Scale 3', isTotal: false, isNet: false, isNone: false, count: [30] },
        { name: 'Scale 4', isTotal: false, isNet: false, isNone: false, count: [40] },
        { name: 'Scale 5', isTotal: false, isNet: false, isNone: false, count: [50] }
      ]
    });
    expect(ctx.rule5_checkFrequencyTB(passSheet, 1).status).toBe('pass');

    const failSheet = makeSheet({
      items: [
        { name: 'TB', isTotal: false, isNet: false, isNone: false, count: [10] },
        { name: 'T2B', isTotal: false, isNet: false, isNone: false, count: [30] },
        { name: 'BB', isTotal: false, isNet: false, isNone: false, count: [50] },
        { name: 'B2B', isTotal: false, isNet: false, isNone: false, count: [70] },
        { name: 'Scale 1', isTotal: false, isNet: false, isNone: false, count: [10] },
        { name: 'Scale 2', isTotal: false, isNet: false, isNone: false, count: [20] },
        { name: 'Scale 3', isTotal: false, isNet: false, isNone: false, count: [30] },
        { name: 'Scale 4', isTotal: false, isNet: false, isNone: false, count: [40] },
        { name: 'Scale 5', isTotal: false, isNet: false, isNone: false, count: [50] }
      ]
    });
    expect(ctx.rule5_checkFrequencyTB(failSheet, 1).status).toBe('fail');

    const warningStyleSheet = makeSheet({
      items: [
        { name: 'TB', isTotal: false, isNet: false, isNone: false, count: [20] }, // matches Scale 2 (middle)
        { name: 'T2B', isTotal: false, isNet: false, isNone: false, count: [40] },
        { name: 'BB', isTotal: false, isNet: false, isNone: false, count: [60] },
        { name: 'Scale 1', isTotal: false, isNet: false, isNone: false, count: [10] },
        { name: 'Scale 2', isTotal: false, isNet: false, isNone: false, count: [20] },
        { name: 'Scale 3', isTotal: false, isNet: false, isNone: false, count: [30] }
      ]
    });
    const r5Warn = ctx.rule5_checkFrequencyTB(warningStyleSheet, 1);
    expect(r5Warn.status).toBe('pass');
    expect(r5Warn.details.some(d => d.status === 'warning')).toBe(true);
  });

  it('R6: pass / fail', () => {
    const r6Pass = makeSheet({
      items: [{ name: 'Option A', isTotal: false, isNet: false, isNone: false, isLabelMissing: false, count: [100] }]
    });
    expect(ctx.rule6_missingData(r6Pass).status).toBe('pass');

    const r6Fail = makeSheet({
      items: [{ name: '(ไม่มี Label)', isTotal: false, isNet: false, isNone: false, isLabelMissing: true, count: [3], rowNum: 18 }]
    });
    expect(ctx.rule6_missingData(r6Fail).status).toBe('fail');
  });
});

describe('R3 Hierarchy Coverage: Grandnet -> Net -> Subnet -> Subsubnet -> Subsubsubnet -> Subsubsubsubnet', () => {
  function makeR3HierarchyItems(overrides = {}) {
    const base = {
      grandnet: 20,
      net: 20,
      subnet: 20,
      subsubnet: 20,
      subsubsubnet: 20,
      subsubsubsubnet: 20,
      leaf: 20
    };
    const v = { ...base, ...overrides };
    return [
      { name: 'Grandnet : Overall', isTotal: false, isNet: true, isNone: false, count: [v.grandnet] },
      { name: 'Net : Product', isTotal: false, isNet: true, isNone: false, count: [v.net] },
      { name: 'Subnet : Segment', isTotal: false, isNet: true, isNone: false, count: [v.subnet] },
      { name: 'Subsubnet : Group', isTotal: false, isNet: true, isNone: false, count: [v.subsubnet] },
      { name: 'Subsubsubnet : Cluster', isTotal: false, isNet: true, isNone: false, count: [v.subsubsubnet] },
      { name: 'Subsubsubsubnet : Detail', isTotal: false, isNet: true, isNone: false, count: [v.subsubsubsubnet] },
      { name: 'Leaf Item 01', isTotal: false, isNet: false, isNone: false, count: [v.leaf] }
    ];
  }

  it('ผ่านเมื่อทุกชั้นเรียงถูกต้องและค่าไม่เกินชั้นแม่', () => {
    const items = makeR3HierarchyItems();
    const sheet = makeSheet({
      items,
      groups: ctx.buildGroups([{ name: 'TOTAL', isTotal: true, isNone: false }, ...items]),
      total: 120
    });
    const r3 = ctx.rule2_subgroupAdditivity(sheet, 1);
    expect(r3.status).toBe('pass');
  });

  it('ไม่ผ่านเมื่อค่า child มากกว่า parent ในแต่ละคู่ระดับ', () => {
    const cases = [
      { name: 'Grandnet -> Net', overrides: { grandnet: 100, net: 101 }, expectInIssue: 'Net' },
      { name: 'Net -> Subnet', overrides: { net: 80, subnet: 81 }, expectInIssue: 'Subnet' },
      { name: 'Subnet -> Subsubnet', overrides: { subnet: 70, subsubnet: 71 }, expectInIssue: 'Subsubnet' },
      { name: 'Subsubnet -> Subsubsubnet', overrides: { subsubnet: 50, subsubsubnet: 51 }, expectInIssue: 'Subsubsubnet' },
      { name: 'Subsubsubnet -> Subsubsubsubnet', overrides: { subsubsubnet: 30, subsubsubsubnet: 31 }, expectInIssue: 'Subsubsubsubnet' },
      { name: 'Subsubsubsubnet -> Leaf', overrides: { subsubsubsubnet: 10, leaf: 11 }, expectInIssue: 'Leaf Item 01' }
    ];

    for (const c of cases) {
      const items = makeR3HierarchyItems(c.overrides);
      const sheet = makeSheet({
        sheetName: `S_R3_${c.name.replace(/\W+/g, '_')}`,
        items,
        groups: ctx.buildGroups([{ name: 'TOTAL', isTotal: true, isNone: false }, ...items]),
        total: 120
      });
      const r3 = ctx.rule2_subgroupAdditivity(sheet, 1);
      expect(r3.status, c.name).toBe('fail');
      expect(r3.details.some(d => String(d.issue || '').includes(c.expectInIssue)), c.name).toBe(true);
    }
  });
});
