const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const outDir = path.resolve(process.cwd(), 'tests', 'fixtures');

function ensureDir() {
  if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
}

function writeWorkbook(fileName, aoa, sheetName = 'Q_TEST') {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  XLSX.writeFile(wb, path.join(outDir, fileName));
}

function baseHeader(stub = 'Stub:Automated fixture') {
  return [
    ['Cont Info'],
    ['Not-Filtered'],
    [stub],
    ['', '', 0, 1, 2],
    ['', '', 'Banner'],
    ['', '', 'TOTAL', 'Male', 'Female'],
  ];
}

function buildValidBasic() {
  const aoa = [
    ...baseHeader('Stub:Valid Basic (N%)'),
    [0, 'TOTAL', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'Option A', 60, 30, 30],
    ['', '', 60.0, 60.0, 60.0],
    [2, 'Option B', 40, 20, 20],
    ['', '', 40.0, 40.0, 40.0],
    [3, 'TB', 60, 30, 30],
    ['', '', 60.0, 60.0, 60.0],
    [4, 'T2B', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [5, 'BB', 40, 20, 20],
    ['', '', 40.0, 40.0, 40.0],
    [6, 'B2B', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [7, 'Scale 1', 60, 30, 30],
    ['', '', 60.0, 60.0, 60.0],
    [8, 'Scale 2', 40, 20, 20],
    ['', '', 40.0, 40.0, 40.0],
  ];
  writeWorkbook('valid_basic.xlsx', aoa, 'Q_VALID');
}

function buildLabelMissing() {
  const aoa = [
    ...baseHeader('Stub:Label Missing (R6 expected fail)'),
    [0, 'TOTAL', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'Option A', 97, 48, 49],
    ['', '', 97.0, 96.0, 98.0],
    [2, '', 3, 2, 1],
    ['', '', 3.0, 4.0, 2.0],
  ];
  writeWorkbook('label_missing.xlsx', aoa, 'Q_LABEL_MISS');
}

function buildR3NoneCase() {
  const aoa = [
    ...baseHeader('Stub:R3 None should be excluded'),
    [0, 'TOTAL', 197, 98, 99],
    ['', '', 100.0, 100.0, 100.0],
    [140, 'Subnet : Certainty (any)', 1, 1, 0],
    ['', '', 0.5, 1.0, 0.0],
    [141, '(R561) Certainty Bedsheet', 1, 1, 0],
    ['', '', 0.5, 1.0, 0.0],
    [142, '(R132) None', 2, 1, 1],
    ['', '', 1.0, 1.0, 1.0],
  ];
  writeWorkbook('r3_none_case.xlsx', aoa, 'Q_R3_NONE');
}

function buildR1FailCase() {
  const aoa = [
    ...baseHeader('Stub:R1 fail (inner sum < total)'),
    [0, 'TOTAL', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'Option A', 60, 30, 30],
    ['', '', 60.0, 60.0, 60.0],
    [2, 'Option B', 36, 18, 18],
    ['', '', 36.0, 36.0, 36.0],
  ];
  writeWorkbook('r1_fail_case.xlsx', aoa, 'Q_R1_FAIL');
}

function buildR3FailCase() {
  const aoa = [
    ...baseHeader('Stub:R3 fail (child > parent)'),
    [0, 'TOTAL', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [10, 'Net : Product', 60, 30, 30],
    ['', '', 60.0, 60.0, 60.0],
    [11, 'Subnet : A', 70, 35, 35],
    ['', '', 70.0, 70.0, 70.0],
    [12, 'Subnet : B', 10, 5, 5],
    ['', '', 10.0, 10.0, 10.0],
  ];
  writeWorkbook('r3_fail_case.xlsx', aoa, 'Q_R3_FAIL');
}

function buildR4FailCase() {
  const aoa = [
    ...baseHeader('Stub:R4 fail (has TB but no Mean)'),
    [0, 'TOTAL', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'TB', 60, 30, 30],
    ['', '', 60.0, 60.0, 60.0],
    [2, 'T2B', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [3, 'Scale 1', 60, 30, 30],
    ['', '', 60.0, 60.0, 60.0],
    [4, 'Scale 2', 40, 20, 20],
    ['', '', 40.0, 40.0, 40.0],
  ];
  writeWorkbook('r4_fail_case.xlsx', aoa, 'Q_R4_FAIL');
}

function buildR5FailCase() {
  const aoa = [
    ...baseHeader('Stub:R5 fail (B2B mismatch)'),
    [0, 'TOTAL', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'TB', 10, 5, 5],
    ['', '', 10.0, 10.0, 10.0],
    [2, 'T2B', 30, 15, 15],
    ['', '', 30.0, 30.0, 30.0],
    [3, 'BB', 50, 25, 25],
    ['', '', 50.0, 50.0, 50.0],
    [4, 'B2B', 70, 35, 35], // expected 90 on TOTAL
    ['', '', 70.0, 70.0, 70.0],
    [5, 'Scale 1', 10, 5, 5],
    ['', '', 10.0, 10.0, 10.0],
    [6, 'Scale 2', 20, 10, 10],
    ['', '', 20.0, 20.0, 20.0],
    [7, 'Scale 3', 30, 15, 15],
    ['', '', 30.0, 30.0, 30.0],
    [8, 'Scale 4', 40, 20, 20],
    ['', '', 40.0, 40.0, 40.0],
    [9, 'Scale 5', 50, 25, 25],
    ['', '', 50.0, 50.0, 50.0],
  ];
  writeWorkbook('r5_fail_case.xlsx', aoa, 'Q_R5_FAIL');
}

function buildR2SuiteWorkbook() {
  const wb = XLSX.utils.book_new();
  const sharedHeader = baseHeader('Stub:R2 cross-sheet suite');

  const qRef = [
    ...sharedHeader,
    [0, 'TOTAL', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'Code 1', 60, 30, 30],
    ['', '', 60.0, 60.0, 60.0],
    [2, 'Code 2', 40, 20, 20],
    ['', '', 40.0, 40.0, 40.0],
  ];

  const qPass = [
    ...sharedHeader,
    [0, 'TOTAL', 100, 50, 50],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'Any A', 55, 28, 27],
    ['', '', 55.0, 56.0, 54.0],
    [2, 'Any B', 45, 22, 23],
    ['', '', 45.0, 44.0, 46.0],
  ];

  const qFail = [
    ...sharedHeader,
    [0, 'TOTAL', 80, 40, 40],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'Any A', 50, 25, 25],
    ['', '', 62.5, 62.5, 62.5],
    [2, 'Any B', 30, 15, 15],
    ['', '', 37.5, 37.5, 37.5],
  ];

  const qWarn = [
    ...sharedHeader,
    [0, 'TOTAL', 80, 40, 40],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'Any A', 50, 25, 25],
    ['', '', 62.5, 62.5, 62.5],
    [2, 'Any B', 30, 15, 15],
    ['', '', 37.5, 37.5, 37.5],
  ];

  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(qRef), 'Q_REF');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(qPass), 'Q_R2_PASS');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(qFail), 'Q_R2_FAIL');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(qWarn), 'Q_R2_WARN');
  XLSX.writeFile(wb, path.join(outDir, 'r2_suite.xlsx'));
}

function buildR3HierarchyPassCase() {
  const aoa = [
    ...baseHeader('Stub:R3 hierarchy pass (all levels in order)'),
    [0, 'TOTAL', 120, 60, 60],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'Grandnet : Overall', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [2, 'Net : Product', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [3, 'Subnet : Segment', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [4, 'Subsubnet : Group', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [5, 'Subsubsubnet : Cluster', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [6, 'Subsubsubsubnet : Detail', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [7, 'Leaf Item 01', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
  ];
  writeWorkbook('r3_hierarchy_pass.xlsx', aoa, 'Q_R3_H_PASS');
}

function buildR3HierarchyFailCase() {
  const aoa = [
    ...baseHeader('Stub:R3 hierarchy fail (Net > Grandnet)'),
    [0, 'TOTAL', 120, 60, 60],
    ['', '', 100.0, 100.0, 100.0],
    [1, 'Grandnet : Overall', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [2, 'Net : Product', 21, 11, 10],
    ['', '', 17.5, 18.3, 16.7],
    [3, 'Subnet : Segment', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [4, 'Subsubnet : Group', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [5, 'Subsubsubnet : Cluster', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [6, 'Subsubsubsubnet : Detail', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
    [7, 'Leaf Item 01', 20, 10, 10],
    ['', '', 16.7, 16.7, 16.7],
  ];
  writeWorkbook('r3_hierarchy_fail.xlsx', aoa, 'Q_R3_H_FAIL');
}

function main() {
  ensureDir();
  buildValidBasic();
  buildLabelMissing();
  buildR3NoneCase();
  buildR1FailCase();
  buildR3FailCase();
  buildR4FailCase();
  buildR5FailCase();
  buildR2SuiteWorkbook();
  buildR3HierarchyPassCase();
  buildR3HierarchyFailCase();
  console.log('Fixtures generated in tests/fixtures');
}

main();
