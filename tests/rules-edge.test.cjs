const { loadAppContext } = require('./load-app-context.cjs');

let ctx;

beforeAll(() => {
  ctx = loadAppContext();
});

function makeSheet({ items, total = 100, fileType = 'N%', groups = [] }) {
  return {
    sheetName: 'S_TEST',
    fileType,
    headers: [{ name: 'TOTAL', colIdx: 2 }],
    totalItem: { name: 'TOTAL', isTotal: true, count: [total] },
    items: [{ name: 'TOTAL', isTotal: true, count: [total] }, ...items],
    groups
  };
}

describe('R1: ตรวจ Base Total', () => {
  it('passes when inner sum equals TOTAL (and excludes TB/BB rows)', () => {
    const sheet = makeSheet({
      total: 100,
      items: [
        { name: 'A', isTotal: false, isNet: false, isNone: false, count: [60] },
        { name: 'B', isTotal: false, isNet: false, isNone: false, count: [40] },
        { name: 'TB', isTotal: false, isNet: false, isNone: false, count: [100] },
        { name: 'B2B', isTotal: false, isNet: false, isNone: false, count: [40] }
      ]
    });

    const r1 = ctx.rule4_demographicSubgroup(sheet, 1);
    expect(r1.status).toBe('pass');
  });

  it('fails when inner sum is less than TOTAL', () => {
    const sheet = makeSheet({
      total: 100,
      items: [
        { name: 'A', isTotal: false, isNet: false, isNone: false, count: [60] },
        { name: 'B', isTotal: false, isNet: false, isNone: false, count: [36] }
      ]
    });

    const r1 = ctx.rule4_demographicSubgroup(sheet, 1);
    expect(r1.status).toBe('fail');
    expect(r1.details.length).toBeGreaterThan(0);
  });

  it('does not fail R1 when shortfall is only from missing label row (should be R6)', () => {
    const sheet = makeSheet({
      total: 100,
      items: [
        { name: 'A', isTotal: false, isNet: false, isNone: false, count: [97] },
        { name: '(ไม่มี Label)', isTotal: false, isNet: false, isNone: false, isLabelMissing: true, count: [3], rowNum: 25 }
      ]
    });

    const r1 = ctx.rule4_demographicSubgroup(sheet, 1);
    const r6 = ctx.rule6_missingData(sheet);
    expect(r1.status).toBe('pass');
    expect(r6.status).toBe('fail');
  });
});

describe('R3: เช็ค Net+SubGroup', () => {
  it('fails when child value is greater than parent', () => {
    const parent = { name: 'Net : Product', count: [100] };
    const childA = { name: 'Subnet : A', count: [120] };
    const childB = { name: 'Subnet : B', count: [10] };
    const sheet = makeSheet({
      total: 100,
      groups: [{ parent, children: [childA, childB] }],
      items: []
    });

    const r3 = ctx.rule2_subgroupAdditivity(sheet, 1);
    expect(r3.status).toBe('fail');
    expect(r3.details.some((d) => String(d.issue).includes('มากกว่า'))).toBe(true);
  });

  it('passes when children are consistent with parent hierarchy rules', () => {
    const parent = { name: 'Net : Product', count: [100] };
    const childA = { name: 'Subnet : A', count: [60] };
    const childB = { name: 'Subnet : B', count: [40] };
    const sheet = makeSheet({
      total: 100,
      groups: [{ parent, children: [childA, childB] }],
      items: []
    });

    const r3 = ctx.rule2_subgroupAdditivity(sheet, 1);
    expect(r3.status).toBe('pass');
  });

  it('does not include coded None rows in Net/Subnet hierarchy sum', () => {
    const items = [
      { name: 'Net : Brand', isTotal: false, isNone: false, count: [1] },
      { name: 'Subnet : Certainty (any)', isTotal: false, isNone: false, count: [1] },
      { name: '(R132) None', isTotal: false, isNone: ctx.isNoneRow('(R132) None'), count: [2] }
    ];
    const groups = ctx.buildGroups(items);
    const sheet = makeSheet({ total: 1, items: [], groups });
    const r3 = ctx.rule2_subgroupAdditivity(sheet, 1);
    expect(r3.status).toBe('pass');
  });
});

describe('R5: เช็ค Frequency TB', () => {
  it('passes for descending scale with valid TB/T2B/T3B and BB/B2B/B3B', () => {
    const sheet = makeSheet({
      total: 100,
      items: [
        { name: 'TB', isTotal: false, isNet: false, isNone: false, count: [10] },
        { name: 'T2B', isTotal: false, isNet: false, isNone: false, count: [30] },
        { name: 'T3B', isTotal: false, isNet: false, isNone: false, count: [60] },
        { name: 'BB', isTotal: false, isNet: false, isNone: false, count: [50] },
        { name: 'B2B', isTotal: false, isNet: false, isNone: false, count: [90] },
        { name: 'B3B', isTotal: false, isNet: false, isNone: false, count: [120] },
        { name: 'Scale 1', isTotal: false, isNet: false, isNone: false, count: [10] },
        { name: 'Scale 2', isTotal: false, isNet: false, isNone: false, count: [20] },
        { name: 'Scale 3', isTotal: false, isNet: false, isNone: false, count: [30] },
        { name: 'Scale 4', isTotal: false, isNet: false, isNone: false, count: [40] },
        { name: 'Scale 5', isTotal: false, isNet: false, isNone: false, count: [50] }
      ]
    });

    const r5 = ctx.rule5_checkFrequencyTB(sheet, 1);
    expect(r5.status).toBe('pass');
  });

  it('fails when B2B does not match expected additivity', () => {
    const sheet = makeSheet({
      total: 100,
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

    const r5 = ctx.rule5_checkFrequencyTB(sheet, 1);
    expect(r5.status).toBe('fail');
    expect(r5.details.some((d) => d.box === 'B2B')).toBe(true);
  });
});
