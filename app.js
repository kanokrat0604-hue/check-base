﻿'use strict';


function formatDetailThai(ruleId, detail) {
  // R3 detail object => Thai readable text with exact parent/child names
  if (ruleId === 3 && detail && typeof detail === 'object' && detail.parent && detail.childBreakdown) {
    const col = detail.col || 'TOTAL';
    const expected = detail.expected != null ? detail.expected : '-';
    const actual = detail.actual != null ? detail.actual : '-';
    const diff = detail.diff != null ? detail.diff : '-';
    return `R3: ${detail.parent} ในคอลัมน์ ${col} = ${expected} แต่ผลรวมใส้ใน = ${actual} (ต่าง ${diff}) | ใส้ในที่นำมารวม: ${detail.childBreakdown}`;
  }

  // R5 detail object => Thai readable text
  if (detail && typeof detail === 'object' && detail.box && detail.expected != null && detail.actual != null) {
    const col = detail.col || 'TOTAL';
    const diff = detail.diff != null ? detail.diff : Math.abs((detail.actual || 0) - (detail.expected || 0));
    return `R5: ${detail.box} ในคอลัมน์ ${col} ไม่ตรงกับ Scale (คาด ${detail.expected}, ได้ ${detail.actual}, ต่าง ${diff})`;
  }

  // R6 label missing detail object
  if (ruleId === 6 && detail && typeof detail === 'object' && detail.type === 'Label Missing') {
    const col = detail.col || 'TOTAL';
    const rowTxt = detail.rowNum ? ` (row ${detail.rowNum})` : '';
    const actual = detail.actual || detail.issue || 'พบข้อมูลโดยไม่มี Label';
    return `R6: ${actual} ที่คอลัมน์ ${col}${rowTxt}`;
  }

  const raw = typeof detail === 'string'
    ? detail
    : (detail && detail.issue ? String(detail.issue) : '');
  if (!raw) return '';

  let msg = raw;

  // Prefix cleanup
  msg = msg.replace(/^type:inner sum col:TOTAL issue:/i, 'R1: ');
  msg = msg.replace(/^type:Grandnet sum col:TOTAL issue:/i, 'R1: ');
  msg = msg.replace(/^type:Net sum col:TOTAL issue:/i, 'R1: ');

  // Common labels
  msg = msg.replace(/\bexpected:/gi, 'คาดหวัง: ');
  msg = msg.replace(/\bactual:/gi, 'จริง: ');
  msg = msg.replace(/\bsampleItems?:/gi, 'รายการที่นำมารวม: ');

  // R1 wording
  msg = msg.replace(/ใส้ในรวม/gi, 'ผลรวมใส้ใน');
  msg = msg.replace(/Grandnet \+ None รวม/gi, 'ผลรวม Grandnet + None');
  msg = msg.replace(/Net \+ None รวม/gi, 'ผลรวม Net + None');
  msg = msg.replace(/\s<\sTOTAL\s\(/gi, ' น้อยกว่า TOTAL (');
  msg = msg.replace(/\s>=\sTOTAL\s\(/gi, ' มากกว่าหรือเท่ากับ TOTAL (');

  // Readability
  msg = msg.replace(/\s+/g, ' ').trim();

  return msg;
}
/* ═══════════════════════════════════════════════
   Checkbase — Excel Data Validation Engine
   ═══════════════════════════════════════════════ */

// ─── Constants ───
const META_ROWS = 7; // Rows 1-7 are metadata (0-indexed: 0-6)
const TOTAL_COL_IDX = 0;
const TOTAL_COL_NAME = 'TOTAL';
const RULE_DEFS = [
  {
    id: 1, name: 'ตรวจ Base Total', desc: 'ผลรวมใส้ในต้องไม่ต่ำกว่า TOTAL', icon: '🎯',
    fullDesc: 'เช็คที่คอลัมน์ TOTAL เท่านั้น: ถ้ามี Grandnet จะนับ Grandnet + None, ถ้ามี Net (แต่ไม่มี Grandnet) จะนับ Net + None, กรณีทั่วไปจะนับเฉพาะใส้ใน (ไม่รวม TB/T2B/T3B/BB/B2B/B3B/Mean/NA) แล้วผลรวมต้อง >= TOTAL โดยเคสแถวไม่มี Label จะรายงานที่ R6'
  },
  {
    id: 2, name: 'ตรวจ Base ข้ามข้อ', desc: 'เทียบ Base TOTAL ข้ามชีท', icon: '📑',
    fullDesc: 'เทียบค่า Base ของคอลัมน์ TOTAL ระหว่างชีทแรกกับชีทอื่น ถ้าไม่เท่ากันต้องใส่ Filter เพื่ออธิบาย (เช่น S6B: S6A!=3)'
  },
  {
    id: 3, name: 'เช็ค Net+SubGroup', desc: 'ลูกของ Net ต้องรวมไม่น้อยกว่าแม่', icon: '➕',
    fullDesc: 'เช็คลำดับชั้น Grandnet/Net/Subnet/... ที่คอลัมน์ TOTAL โดยผลรวมของชั้นลูกต้อง >= ชั้นแม่ ถ้าต่ำกว่าจะเป็น Error'
  },
  {
    id: 4, name: 'เช็ค Mean', desc: 'มี TB/BB แล้วต้องมี Mean', icon: '📈',
    fullDesc: 'ถ้าตารางมี TB/T2B/T3B/BB/B2B/B3B หรือ Justright ต้องมีแถว Mean ด้วย ถ้าไม่มีจะเป็น Error'
  },
  {
    id: 5, name: 'เช็ค Frequency TB', desc: 'TB/BB ต้องตรงกับ Scale', icon: '📊',
    fullDesc: 'เช็คที่คอลัมน์ TOTAL ว่า TB/BB/B2B/B3B ตรงกับฝั่งหัว-ท้ายของ Scale ตามทิศทางจริง และรองรับกรณี hidden code (0 response)'
  },
  {
    id: 6, name: 'เช็ค Label Missing', desc: 'ห้ามมีค่าที่ TOTAL โดยไม่มี Label', icon: '🏷️',
    fullDesc: 'ตรวจเฉพาะคอลัมน์ TOTAL: ถ้าเจอแถวที่ Label ว่าง แต่มีค่า Frequency (>0) จะเป็น Error (Label Missing)'
  },
];

// ─── Utilities ───
function toNum(v) {
  if (typeof v === 'number' && isFinite(v)) return v;
  if (typeof v === 'string') {
    const m = v.match(/-?[\d.]+/);
    if (m) return parseFloat(m[0]);
  }
  return null;
}

// Hierarchy levels: Grandnet > Net > Subnet > Subsubnet > Subsubsubnet > Subsubsubsubnet
const NET_HIERARCHY = [
  { regex: /^grandnet\s*:/i, level: 0, label: 'Grandnet' },
  { regex: /^subsubsubsubnet\s*:/i, level: 5, label: 'Subsubsubsubnet' },
  { regex: /^subsubsubnet\s*:/i, level: 4, label: 'Subsubsubnet' },
  { regex: /^subsubnet\s*:/i, level: 3, label: 'Subsubnet' },
  { regex: /^subnet\s*:/i, level: 2, label: 'Subnet' },
  { regex: /^net\s*:/i, level: 1, label: 'Net' },
];

function getNetLevel(name) {
  if (!name) return -1;
  const n = String(name).trim();
  for (const h of NET_HIERARCHY) {
    if (h.regex.test(n)) return h.level;
  }
  return -1; // leaf item
}

function getNetLabel(level) {
  const h = NET_HIERARCHY.find(x => x.level === level);
  return h ? h.label : 'Item';
}

function isNetRow(name) {
  return getNetLevel(name) >= 0;
}

function isNoneRow(name) {
  if (!name) return false;
  const n = String(name).trim();
  // Match flexible None labels:
  // "none", "999) none", "(R132) none", "R132) none", "499) none", etc.
  return /^(?:\(?\s*[a-z]?\d+\s*\)?\s*)?none$/i.test(n)
    || /^(?:\(?\s*[a-z]?\d+\s*\)?\s*)?none\b/i.test(n);
}

// R1 helper: rows that should behave like "None/Other response"
// e.g. Don't know / Can't answer / No answer / Refuse
function isR1NoneLikeRow(name) {
  if (!name) return false;
  const n = String(name).trim();
  return /^(\d+\)\s*)?none$/i.test(n)
    || /\b(don'?t\s*know|do\s*not\s*know|can't\s*answer|cannot\s*answer|no\s*answer|unknown|refuse|refused)\b/i.test(n);
}

function round1(v) { return Math.round(v * 10) / 10; }

function getTotalColName(sheet) {
  return (sheet && sheet.headers && sheet.headers[TOTAL_COL_IDX] && sheet.headers[TOTAL_COL_IDX].name)
    ? sheet.headers[TOTAL_COL_IDX].name
    : TOTAL_COL_NAME;
}

// ─── Debounce utility (must be at top level) ───
function debounce(fn, delay) {
  let timeout;
  return (...args) => {
    clearTimeout(timeout);
    timeout = setTimeout(() => fn.apply(this, args), delay);
  };
}

// ─── Utilities: HTML Escape & Toast Notifications ───
function escapeHtml(text) {
  if (text == null) return '';
  const div = document.createElement('div');
  div.textContent = String(text);
  return div.innerHTML;
}

function showToast(message, type = 'error', duration = 5000) {
  let container = document.getElementById('toast-container');
  if (!container) {
    container = document.createElement('div');
    container.id = 'toast-container';
    container.className = 'toast-container';
    document.body.appendChild(container);
  }

  const toast = document.createElement('div');
  toast.className = `toast ${type}`;
  const icon = type === 'success' ? '✅' : type === 'warning' ? '⚠️' : '❌';
  toast.innerHTML = `<span>${icon}</span><span>${escapeHtml(message)}</span>`;

  container.appendChild(toast);

  setTimeout(() => {
    toast.classList.add('out');
    setTimeout(() => toast.remove(), 300);
  }, duration);
}

/* ═══════════════════════════════════════════════
   Filter Condition Parser & Calculator (for R7)
   
   Syntax: SheetName: expression
   Operators: = != > >= < <=
   Boolean: & (AND), | (OR), () grouping
   Example: S6B: S9=5
            NP4(2): (S9=5 | S8=4)
   ═══════════════════════════════════════════════ */

/**
 * Parse textarea input → Map<sheetName, expressionString>
 */
function parseFilterConditions(text) {
  const map = new Map();
  if (!text || !text.trim()) return map;
  text.split('\n').forEach(line => {
    line = line.trim();
    if (!line || line.startsWith('#')) return;
    const colonIdx = line.indexOf(':');
    if (colonIdx < 1) return;
    const sheetName = line.substring(0, colonIdx).trim();
    const expr = line.substring(colonIdx + 1).trim();
    if (sheetName && expr) map.set(sheetName, expr);
  });
  return map;
}

/**
 * Tokenize expression string
 * "S9=5" → ['S9', '=', '5']
 * "(S9=5 | S8!=4)" → ['(', 'S9', '=', '5', '|', 'S8', '!=', '4', ')']
 */
function tokenize(expr) {
  const tokens = [];
  let i = 0;
  while (i < expr.length) {
    const ch = expr[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '\'' || ch === '"') {
      const quote = ch;
      let value = '';
      i++;
      while (i < expr.length && expr[i] !== quote) {
        value += expr[i];
        i++;
      }
      if (i < expr.length && expr[i] === quote) i++;
      tokens.push(value);
      continue;
    }
    if (ch === '(' || ch === ')') { tokens.push(ch); i++; continue; }
    if (ch === ',') { tokens.push(ch); i++; continue; }
    if (ch === '&' || ch === '|') { tokens.push(ch); i++; continue; }
    if (ch === '^' && expr[i + 1] === '=') { tokens.push('^='); i += 2; continue; }
    if (ch === '!' && expr[i + 1] === '=') { tokens.push('!='); i += 2; continue; }
    if (ch === '>' && expr[i + 1] === '=') { tokens.push('>='); i += 2; continue; }
    if (ch === '<' && expr[i + 1] === '=') { tokens.push('<='); i += 2; continue; }
    if (ch === '=' || ch === '>' || ch === '<') { tokens.push(ch); i++; continue; }
    // Read identifier or number: letters, digits, (), _, -
    let word = '';
    while (i < expr.length && /[A-Za-z0-9_\-.]/.test(expr[i])) {
      // Allow parentheses inside identifiers like NP4(2) — but only if followed by more chars
      word += expr[i]; i++;
    }
    // Keep loop/array variable names together, e.g. S23(1).
    // Do not absorb MFT(...), because MFT(1-6) is an operator payload.
    if (i < expr.length && expr[i] === '(' && word.length > 0 && !/^MFT$/i.test(word)) {
      const rest = expr.substring(i);
      const m = rest.match(/^\([A-Za-z0-9_-]+\)/);
      if (m) { word += m[0]; i += m[0].length; }
    }
    if (word) tokens.push(word);
    else i++;
  }
  return tokens;
}

/**
 * Parse tokens → AST
 * AST node types:
 *   { type: 'cond', sheet: 'S9', op: '=', value: 5 }
 *   { type: 'and', left: node, right: node }
 *   { type: 'or', left: node, right: node }
 */
function parseExpr(tokens) {
  let pos = 0;

  function parseOr() {
    let left = parseAnd();
    while (pos < tokens.length && tokens[pos] === '|') {
      pos++;
      const right = parseAnd();
      left = { type: 'or', left, right };
    }
    return left;
  }

  function parseAnd() {
    let left = parsePrimary();
    while (pos < tokens.length && tokens[pos] === '&') {
      pos++;
      const right = parsePrimary();
      left = { type: 'and', left, right };
    }
    return left;
  }

  function parsePrimary() {
    if (tokens[pos] === '(') {
      pos++;
      const node = parseOr();
      if (tokens[pos] === ')') pos++;
      return node;
    }
    // Expect: SheetRef op Value
    const sheet = tokens[pos++];
    const op = tokens[pos++];
    const rawValue = tokens[pos++];
    if ((op === '=' || op === '==' || op === '^=' || op === '!=') && tokens[pos] === ',') {
      const valueTokens = [rawValue];
      while (tokens[pos] === ',') {
        pos++;
        if (pos < tokens.length && !['&', '|', ')'].includes(tokens[pos])) {
          valueTokens.push(tokens[pos++]);
        }
      }
      const values = expandMftValues(valueTokens.join(','));
      if (values.length > 0) {
        return { type: 'cond', sheet, op: (op === '^=' || op === '!=') ? 'notin' : 'in', value: valueTokens.join(','), values };
      }
    }
    if (/^MFT$/i.test(String(rawValue || '')) && tokens[pos] === '(') {
      pos++;
      const valueTokens = [];
      while (pos < tokens.length && tokens[pos] !== ')') {
        if (tokens[pos] !== ',') valueTokens.push(tokens[pos]);
        pos++;
      }
      if (tokens[pos] === ')') pos++;
      const values = expandMftValues(valueTokens.join(','));
      return { type: 'cond', sheet, op: 'mft', value: `MFT(${valueTokens.join(',')})`, values };
    }
    const numericValue = parseFloat(rawValue);
    if (op === '^=') {
      const numericNotValue = parseFloat(rawValue);
      const value = rawValue !== '' && !Number.isNaN(numericNotValue) && String(rawValue).match(/^-?\d+(?:\.\d+)?$/)
        ? numericNotValue
        : String(rawValue || '').trim();
      return { type: 'cond', sheet, op: '!=', value };
    }
    const rangeMatch = String(rawValue || '').match(/^(-?\d+)\s*-\s*(-?\d+)$/);
    if ((op === '=' || op === '==') && rangeMatch) {
      const start = Number(rangeMatch[1]);
      const end = Number(rangeMatch[2]);
      const min = Math.min(start, end);
      const max = Math.max(start, end);
      return { type: 'cond', sheet, op: 'range', value: `${min}-${max}`, min, max, values: expandRangeValues(min, max) };
    }
    const value = rawValue !== '' && !Number.isNaN(numericValue) && String(rawValue).match(/^-?\d+(?:\.\d+)?$/)
      ? numericValue
      : String(rawValue || '').trim();
    return { type: 'cond', sheet, op, value };
  }

  return parseOr();
}

function expandMftValues(text) {
  const values = [];
  String(text || '').split(',').forEach(part => {
    const p = part.trim();
    if (!p) return;
    const range = p.match(/^(-?\d+)\s*-\s*(-?\d+)$/);
    if (range) {
      const start = Number(range[1]);
      const end = Number(range[2]);
      const step = start <= end ? 1 : -1;
      for (let n = start; step > 0 ? n <= end : n >= end; n += step) values.push(n);
      return;
    }
    const n = Number(p);
    if (!Number.isNaN(n)) values.push(n);
  });
  return [...new Set(values)];
}

function expandRangeValues(min, max) {
  const values = [];
  const start = Number(min);
  const end = Number(max);
  if (!Number.isFinite(start) || !Number.isFinite(end)) return values;
  for (let n = start; n <= end; n++) values.push(n);
  return values;
}

/**
 * Extract row number from item name
 * "5) BKK" → 5, "15) Upcountry" → 15, "Net : xxx" → null
 */
function extractRowNumber(name) {
  if (!name) return null;
  const m = String(name).match(/^(\d+)\)/);
  return m ? parseInt(m[1], 10) : null;
}

/**
 * Calculate expected base from AST and all parsed sheets
 * Returns { base: number|null, calculable: boolean, desc: string }
 */
function calcExpectedBase(ast, allSheets) {
  if (ast.type === 'cond') {
    const { sheet: sheetRef, op, value } = ast;
    if (op === 'mft') {
      return { base: null, calculable: false, desc: `${sheetRef}=MFT(${(ast.values || []).join(',')}) ต้องใช้ Rawdata` };
    }
    // Find the sheet
    const sh = allSheets.find(s =>
      s.sheetName.toLowerCase() === sheetRef.toLowerCase()
    );
    if (!sh) return { base: null, calculable: false, desc: `Sheet "${sheetRef}" ไม่พบ` };

    const totalColIdx = 0; // First data column = TOTAL
    const totalItem = sh.items.find(it => it.isTotal);
    const totalBase = totalItem ? (totalItem.count || totalItem.base || [])[totalColIdx] || 0 : 0;
    const items = sh.items.filter(it => !it.isTotal && !it.isNet && !it.isNone);

    // Sum counts of items whose code matches the condition
    let matchSum = 0;
    items.forEach(it => {
      // Use code from Column A, fallback to extractRowNumber from name
      const code = it.code != null ? it.code : extractRowNumber(it.name);
      if (code === null) return;
      let match = false;
      // For != we find items that ARE equal, then subtract from TOTAL
      switch (op) {
        case '=': match = code === value; break;
        case '!=': match = code === value; break; // inverted below
        case '>': match = code > value; break;
        case '>=': match = code >= value; break;
        case '<': match = code < value; break;
        case '<=': match = code <= value; break;
      }
      if (match) {
        const cnt = (it.count || it.base || [])[totalColIdx] || 0;
        matchSum += cnt;
      }
    });

    // For != : expected = TOTAL - matchSum
    const expectedBase = op === '!=' ? totalBase - matchSum : matchSum;

    return { base: expectedBase, calculable: true, desc: `${sheetRef}${op}${value} → ${expectedBase}` };
  }

  if (ast.type === 'or') {
    const left = calcExpectedBase(ast.left, allSheets);
    const right = calcExpectedBase(ast.right, allSheets);
    if (!left.calculable || !right.calculable) {
      return { base: null, calculable: false, desc: `${left.desc} | ${right.desc}` };
    }
    // OR: sum (upper bound — may overcount if overlapping)
    return {
      base: left.base + right.base,
      calculable: true,
      desc: `(${left.desc} | ${right.desc}) → ≤${left.base + right.base}`
    };
  }

  if (ast.type === 'and') {
    const left = calcExpectedBase(ast.left, allSheets);
    const right = calcExpectedBase(ast.right, allSheets);
    // AND: cannot determine from crosstab
    return {
      base: null,
      calculable: false,
      desc: `(${left.desc} & ${right.desc}) → ไม่สามารถคำนวณ`
    };
  }

  return { base: null, calculable: false, desc: 'Unknown' };
}

/* ═══════════════════════════════════════════════
   Rawdata Parser & Calculator
   ═══════════════════════════════════════════════ */

/**
 * Parse Rawdata workbook → { headers: string[], rows: object[] }
 * Reads the "data" sheet. Row 1 = headers, Row 2+ = data.
 * @param {object} wb - XLSX workbook
 * @returns {{ headers: string[], rows: object[] }}
 */
function parseRawdata(wb) {
  // Find "data" sheet (case-insensitive)
  const sheetName = wb.SheetNames.find(n => n.toLowerCase() === 'data');
  if (!sheetName) throw new Error('ไม่พบ sheet "data" ใน Rawdata file');

  const ws = wb.Sheets[sheetName];
  const raw = XLSX.utils.sheet_to_json(ws, { defval: null });
  if (raw.length === 0) throw new Error('sheet "data" ว่างเปล่า');

  const headers = Object.keys(raw[0]).map(h => String(h).trim());
  const rows = raw.map(row => {
    const clean = {};
    Object.keys(row).forEach(key => {
      const cleanKey = String(key).trim();
      let value = row[key];
      if (typeof value === 'string') value = value.trim();
      clean[cleanKey] = value;
    });
    return clean;
  });
  return { headers, rows };
}

/**
 * Calculate expected base from AST using actual Rawdata rows.
 * Evaluates each row against the AST condition, returns count of matching rows.
 * Supports AND/OR/nested conditions accurately.
 * @param {object} ast - Parsed AST from parseExpr
 * @param {{ headers: string[], rows: object[] }} rawdata - Parsed rawdata
 * @returns {{ base: number, calculable: boolean, desc: string }}
 */
function calcExpectedBaseFromRawdata(ast, rawdata) {
  if (!rawdata || !rawdata.rows || rawdata.rows.length === 0) {
    return { base: null, calculable: false, desc: 'ไม่มี Rawdata' };
  }

  const headerLookup = new Map((rawdata.headers || []).map(h => [String(h).toLowerCase(), h]));
  const normalizeHeader = (name) => String(name || '').replace(/[^a-z0-9]/gi, '').toLowerCase();
  const rawHeaders = rawdata.headers || [];
  const normalizedHeaderLookup = new Map(rawHeaders.map(h => [normalizeHeader(h), h]));
  const resolveColumnName = (name) => {
    const exact = headerLookup.get(String(name || '').toLowerCase());
    if (exact) return exact;
    const normalized = normalizedHeaderLookup.get(normalizeHeader(name));
    return normalized || name;
  };

  function getMftColumns(varName, values) {
    const baseKey = normalizeHeader(varName);
    const valueSet = new Set((values || []).map(v => String(v)));
    return rawHeaders.filter(header => {
      const key = normalizeHeader(header);
      if (!key.startsWith(baseKey)) return false;
      const suffix = key.slice(baseKey.length);
      return valueSet.has(suffix);
    });
  }

  function cellHasMftValue(value, values) {
    if (value == null || value === '') return false;
    const valueSet = new Set((values || []).map(v => String(v)));
    if (typeof value === 'number') return valueSet.has(String(value));
    const parts = String(value).match(/-?\d+/g) || [];
    return parts.some(p => valueSet.has(String(Number(p))));
  }

  function cellCodes(value) {
    if (value == null || value === '') return [];
    if (typeof value === 'number') return [value];
    return (String(value).trim().match(/-?\d+/g) || []).map(v => Number(v)).filter(v => !Number.isNaN(v));
  }

  function rowMatchesMft(row, varName, values) {
    const directCol = resolveColumnName(varName);
    if (Object.prototype.hasOwnProperty.call(row, directCol) && cellHasMftValue(row[directCol], values)) {
      return true;
    }

    const mftColumns = getMftColumns(varName, values);
    return mftColumns.some(col => {
      const rawVal = row[col];
      if (rawVal == null || rawVal === '' || rawVal === 0 || rawVal === '0') return false;
      if (typeof rawVal === 'string' && /^(false|no|n)$/i.test(rawVal.trim())) return false;
      return true;
    });
  }

  function rowMatchesRange(row, varName, min, max, values) {
    const directCol = resolveColumnName(varName);
    if (Object.prototype.hasOwnProperty.call(row, directCol)) {
      const rawVal = row[directCol];
      const numVal = rawVal != null && rawVal !== '' ? Number(rawVal) : NaN;
      if (!Number.isNaN(numVal)) return numVal >= min && numVal <= max;

      // If the exact rawdata column exists, treat the condition as applying to
      // that column only. This avoids accidentally broadening Q26F_2=1-26 into
      // sibling MA columns and over-counting.
      const hasExactColumn = String(directCol) !== String(varName)
        || headerLookup.has(String(varName).toLowerCase())
        || normalizedHeaderLookup.has(normalizeHeader(varName));
      if (hasExactColumn) return cellHasMftValue(rawVal, values);
    }

    const mftColumns = getMftColumns(varName, values);
    return mftColumns.some(col => {
      const rawVal = row[col];
      if (rawVal == null || rawVal === '' || rawVal === 0 || rawVal === '0') return false;
      if (typeof rawVal === 'string' && /^(false|no|n)$/i.test(rawVal.trim())) return false;
      return true;
    });
  }

  /**
   * Evaluate a single row against the AST.
   * @param {object} row - A single rawdata row (key=column name, value=cell value)
   * @param {object} node - AST node
   * @returns {boolean}
   */
  function evalRow(row, node) {
    if (node.type === 'cond') {
      if (node.op === 'mft') {
        return rowMatchesMft(row, node.sheet, node.values || []);
      }
      if (node.op === 'in') {
        return cellHasMftValue(row[resolveColumnName(node.sheet)], node.values || []);
      }
      if (node.op === 'notin') {
        return !cellHasMftValue(row[resolveColumnName(node.sheet)], node.values || []);
      }
      if (node.op === 'range') {
        return rowMatchesRange(row, node.sheet, node.min, node.max, node.values || []);
      }

      const colName = resolveColumnName(node.sheet); // e.g. "S6A"
      const rawVal = row[colName];
      // Convert to number for comparison if possible. Rawdata may contain
      // coded labels like "1 Yes", so use the same numeric extraction helper.
      const numVal = rawVal != null ? toNum(rawVal) : null;
      const condVal = node.value; // Already a number from parser

      // If cell is null/undefined/empty, condition does not match
      if (rawVal == null || rawVal === '') {
        // For != : null != value → true (row without data counts as "not equal")
        return node.op === '!=';
      }

      // If not a valid number, try string comparison for = and !=
      if (numVal === null || Number.isNaN(numVal)) {
        const strVal = String(rawVal).trim();
        const strCond = String(condVal).trim();
        switch (node.op) {
          case '=': return strVal.toLowerCase() === strCond.toLowerCase();
          case '!=': return strVal.toLowerCase() !== strCond.toLowerCase();
          default: return false; // >, >=, <, <= not meaningful for strings
        }
      }

      if (typeof condVal === 'string' && Number.isNaN(Number(condVal))) {
        const strVal = String(rawVal).trim();
        const strCond = condVal.trim();
        switch (node.op) {
          case '=': return strVal.toLowerCase() === strCond.toLowerCase();
          case '!=': return strVal.toLowerCase() !== strCond.toLowerCase();
          default: return false;
        }
      }

      switch (node.op) {
        case '=': {
          const codes = cellCodes(rawVal);
          if (codes.length > 0 && typeof condVal === 'number') return codes.includes(condVal);
          return numVal === condVal;
        }
        case '!=': {
          const codes = cellCodes(rawVal);
          if (codes.length > 0 && typeof condVal === 'number') return !codes.includes(condVal);
          return numVal !== condVal;
        }
        case '>': return numVal > condVal;
        case '>=': return numVal >= condVal;
        case '<': return numVal < condVal;
        case '<=': return numVal <= condVal;
        default: return false;
      }
    }

    if (node.type === 'and') {
      return evalRow(row, node.left) && evalRow(row, node.right);
    }

    if (node.type === 'or') {
      return evalRow(row, node.left) || evalRow(row, node.right);
    }

    return false;
  }

  // Validate that referenced columns exist in rawdata
  function getColumns(node) {
    if (node.type === 'cond') return [node.sheet];
    if (node.type === 'and' || node.type === 'or') {
      return [...getColumns(node.left), ...getColumns(node.right)];
    }
    return [];
  }

  const referencedCols = getColumns(ast);
  function hasColumnForNode(node) {
    if (node.type === 'cond') {
      if (node.op === 'mft' || node.op === 'range' || node.op === 'in' || node.op === 'notin') {
        return headerLookup.has(String(node.sheet).toLowerCase())
          || normalizedHeaderLookup.has(normalizeHeader(node.sheet))
          || getMftColumns(node.sheet, node.values || []).length > 0;
      }
      return headerLookup.has(String(node.sheet).toLowerCase()) || normalizedHeaderLookup.has(normalizeHeader(node.sheet));
    }
    if (node.type === 'and' || node.type === 'or') return hasColumnForNode(node.left) && hasColumnForNode(node.right);
    return true;
  }

  if (!hasColumnForNode(ast)) {
    return {
      base: null,
      calculable: false,
      desc: `Column ไม่พบใน Rawdata หรือไม่พบคอลัมน์ MA ที่เกี่ยวข้อง`
    };
  }
  // Count matching rows
  let matchCount = 0;
  for (const row of rawdata.rows) {
    if (evalRow(row, ast)) matchCount++;
  }

  // Build description
  function describeAst(node) {
    if (node.type === 'cond') {
      if (node.op === 'mft') return `${node.sheet}=MFT(${(node.values || []).join(',')})`;
      if (node.op === 'in') return `${node.sheet}=${node.value}`;
      if (node.op === 'notin') return `${node.sheet}^=${node.value}`;
      if (node.op === 'range') return `${node.sheet}=${node.min}-${node.max}`;
      return `${node.sheet}${node.op}${node.value}`;
    }
    if (node.type === 'and') return `(${describeAst(node.left)} & ${describeAst(node.right)})`;
    if (node.type === 'or') return `(${describeAst(node.left)} | ${describeAst(node.right)})`;
    return '?';
  }

  return {
    base: matchCount,
    calculable: true,
    desc: `${describeAst(ast)} → ${matchCount} (from Rawdata ${rawdata.rows.length} rows)`
  };
}

/**
 * Detect file type (N% or %) using multiple strategies.
 * Strategy 1: Search first 10 rows for the word "count"
 * Strategy 2: Check if the row after TOTAL has all 100.0 values (= % row)
 * Strategy 3: Check if every named item is followed by a numeric-only row (count+% pattern)
 */
function detectFileType(data) {
  // Strategy 1: Search header/meta rows for "count" keyword
  for (let r = 0; r < Math.min(10, data.length); r++) {
    const row = data[r] || [];
    for (let c = 0; c < Math.min(5, row.length); c++) {
      const cellText = String(row[c] || '').toLowerCase();
      if (cellText.includes('count')) {
        return 'N%';
      }
    }
  }

  // Strategy 2: Find TOTAL row and check if next row has 100.0 values
  for (let r = 5; r < Math.min(15, data.length); r++) {
    const row = data[r] || [];
    const name = String(row[1] || '').trim();
    if (name === 'TOTAL') {
      // Check the next non-empty row
      for (let nr = r + 1; nr < Math.min(r + 3, data.length); nr++) {
        const nextRow = data[nr] || [];
        const nextName = String(nextRow[1] || '').trim();
        if (!nextName) {
          // Get numeric values from data columns (index 2+)
          const vals = nextRow.slice(2).filter(v => typeof v === 'number');
          if (vals.length >= 3 && vals.every(v => v === 100 || v === 100.0)) {
            return 'N%';
          }
          if (vals.length >= 3) {
            // Has numbers but not all 100 → could be % file's next item
            break;
          }
        }
      }
      break;
    }
  }

  // Strategy 3: Check pattern — in N% files, each named row is followed by
  // an unnamed row with numbers (the % row). In % files, there's no such pair.
  let namedCount = 0;
  let followedByNumeric = 0;
  for (let r = 7; r < Math.min(30, data.length); r++) {
    const row = data[r] || [];
    const name = String(row[1] || '').trim();
    if (name && name !== 'TOTAL') {
      namedCount++;
      if (r + 1 < data.length) {
        const nextRow = data[r + 1] || [];
        const nextName = String(nextRow[1] || '').trim();
        if (!nextName) {
          const vals = nextRow.slice(2).filter(v => typeof v === 'number');
          if (vals.length >= 3) followedByNumeric++;
        }
      }
      if (namedCount >= 3) break;
    }
  }
  if (namedCount >= 2 && followedByNumeric === namedCount) {
    return 'N%';
  }

  return '%';
}

/* ═══════════════════════════════════════════════
   Excel Parser
   ═══════════════════════════════════════════════ */
function parseWorkbook(wb) {
  const sheets = [];
  for (const name of wb.SheetNames) {
    // Skip utility sheets
    if (/^(contents|info)$/i.test(name.trim())) continue;
    const ws = wb.Sheets[name];
    const parsed = parseSheet(ws, name);
    if (parsed) sheets.push(parsed);
  }
  return sheets;
}

function parseSheet(ws, sheetName) {
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (data.length < META_ROWS + 1) return null;

  // 1. Detect file type — multi-strategy approach
  const fileType = detectFileType(data);

  // 2. Extract column headers from row 6 (index 5)
  const headerRow = data[5] || [];
  const headers = [];
  const dataStartCol = 2; // Column C
  for (let c = dataStartCol; c < headerRow.length; c++) {
    const h = String(headerRow[c] || '').trim();
    if (h) headers.push({ name: h, colIdx: c });
  }
  if (headers.length === 0) return null;
  // First data column is always TOTAL; row 6 sometimes labels it "Profile"
  if (headers[0] && /^profile$/i.test(headers[0].name)) {
    headers[0].name = 'TOTAL';
  }

  // 3. Extract sig group info from row 3 (index 2)
  const row3Text = (data[2] || []).map(c => String(c || '')).join(' ');
  let sigGroups = '';
  const sigMatch = row3Text.match(/Sig\s*Used[:\s]*([A-Z,\s]+)/i);
  if (sigMatch) sigGroups = sigMatch[1].trim();

  // 4. Extract sig letters from row 5 (index 4)
  const sigRow = data[4] || [];
  const sigLetters = headers.map(h => String(sigRow[h.colIdx] || '').trim());

  // 5. Parse data items — find actual data start (TOTAL row may be before META_ROWS)
  const items = [];
  // Dynamically find data start: scan from a few rows before META_ROWS to find TOTAL
  let dataStart = META_ROWS;
  for (let scan = Math.max(5, META_ROWS - 2); scan <= META_ROWS; scan++) {
    const scanRow = data[scan] || [];
    const scanName = String(scanRow[1] || '').trim();
    if (scanName === 'TOTAL') {
      dataStart = scan;
      break;
    }
  }
  let i = dataStart;

  while (i < data.length) {
    const row = data[i];
    const name = String(row[1] || '').trim();

    if (name) {
      const currentRowNum = i + 1;
      // This is an item (has a name in column B)
      const values = headers.map(h => toNum(row[h.colIdx]));

      if (fileType === 'N%') {
        // Current row = Count values
        let pctValues = null;
        // Look for % row next (row with no name but has numbers)
        if (i + 1 < data.length) {
          const nextRow = data[i + 1];
          const nextName = String(nextRow[1] || '').trim();
          if (!nextName) {
            const nextVals = headers.map(h => toNum(nextRow[h.colIdx]));
            if (nextVals.some(v => v !== null)) {
              pctValues = nextVals;
              i++; // consume % row
            }
          }
        }
        items.push({
          name, isNet: isNetRow(name), isNone: isNoneRow(name), isTotal: name === 'TOTAL',
          code: toNum(row[0]), count: values, pct: pctValues, rowNum: currentRowNum
        });
      } else {
        // % file
        if (name === 'TOTAL') {
          // TOTAL row has base counts even in % files
          items.push({
            name, isNet: false, isNone: false, isTotal: true,
            code: null, base: values, pct: values.map(() => 100), rowNum: currentRowNum
          });
        } else {
          items.push({
            name, isNet: isNetRow(name), isNone: isNoneRow(name), isTotal: false,
            code: toNum(row[0]), pct: values, rowNum: currentRowNum
          });
        }
      }
    } else {
      // Orphan row with numeric TOTAL but no label -> treat as data row with missing label.
      const currentRowNum = i + 1;
      const values = headers.map(h => toNum(row[h.colIdx]));
      const totalVal = values[TOTAL_COL_IDX];
      const hasTotalFreq = totalVal != null && Number(totalVal) > 0;

      if (hasTotalFreq) {
        if (fileType === 'N%') {
          let pctValues = null;
          if (i + 1 < data.length) {
            const nextRow = data[i + 1];
            const nextName = String(nextRow[1] || '').trim();
            if (!nextName) {
              const nextVals = headers.map(h => toNum(nextRow[h.colIdx]));
              if (nextVals.some(v => v !== null)) {
                pctValues = nextVals;
                i++; // consume paired % row
              }
            }
          }
          items.push({
            name: '(ไม่มี Label)',
            isNet: false,
            isNone: false,
            isTotal: false,
            isLabelMissing: true,
            code: toNum(row[0]),
            count: values,
            pct: pctValues,
            rowNum: currentRowNum
          });
        } else {
          items.push({
            name: '(ไม่มี Label)',
            isNet: false,
            isNone: false,
            isTotal: false,
            isLabelMissing: true,
            code: toNum(row[0]),
            pct: values,
            rowNum: currentRowNum
          });
        }
      }
    }
    i++;
  }

  if (items.length === 0) return null;

  // 6. Build parent-child hierarchy for Net rows
  const groups = buildGroups(items);

  // 7. Detect column subgroups from TOTAL base values
  const totalItem = items.find(it => it.isTotal);
  const baseValues = totalItem
    ? (totalItem.count || totalItem.base || [])
    : [];
  const colSubgroups = detectColumnSubgroups(baseValues, headers);

  return {
    sheetName, fileType, headers, sigGroups, sigLetters,
    items, groups, colSubgroups, totalItem
  };
}

/**
 * Build hierarchical Net → children groups.
 * Hierarchy: Grandnet(0) > Net(1) > Subnet(2) > Subsubnet(3) > Subsubsubnet(4) > Subsubsubsubnet(5)
 * For each parent at level N, children are:
 *   - items at level N+1 under it, OR
 *   - leaf items (level -1) if no level N+1 items exist under it
 */
function buildGroups(items) {
  const groups = [];

  // Annotate items with their hierarchy level
  const annotated = items.map(item => ({
    item,
    level: item.isTotal ? -2 : (item.isNone ? -2 : getNetLevel(item.name))
  }));

  for (let i = 0; i < annotated.length; i++) {
    const { item: parent, level: parentLevel } = annotated[i];
    if (parentLevel < 0) continue; // Skip TOTAL, None, leaf items

    const childLevel = parentLevel + 1;
    const netChildren = [];
    const orphanLeaves = []; // Leaf items NOT inside any child-level net

    // Scan items after this parent until we hit an item at same or higher level
    let insideChildNet = false;
    for (let j = i + 1; j < annotated.length; j++) {
      const { item: child, level: childLvl } = annotated[j];
      if (child.isTotal || child.isNone) break;
      // Hit same or higher level net → stop (belongs to a different parent)
      if (childLvl >= 0 && childLvl <= parentLevel) break;
      if (childLvl === childLevel) {
        netChildren.push(child);
        insideChildNet = true; // Subsequent leaves belong to this child net
      } else if (childLvl === -1 && !insideChildNet) {
        orphanLeaves.push(child); // Leaf before any child net → direct child of parent
      }
    }

    // Combine: net children + orphan leaves (if any)
    // e.g. Net has [68)Red, 86)Pink, Subnet:Happiness] → all three are children
    const children = netChildren.length > 0
      ? [...netChildren, ...orphanLeaves]
      : orphanLeaves;
    if (children.length > 0) {
      groups.push({ parent, children });
    }
  }

  return groups;
}

/**
 * Auto-detect column subgroups by finding consecutive columns whose values sum
 * to (or exceed) a target column. Supports multi-coded data where sum >= target.
 */
function detectColumnSubgroups(baseValues, headers) {
  if (baseValues.length === 0 || headers.length < 3) return [];
  const subgroups = [];
  const usedAsChild = new Set();
  const tolerance = 1;

  for (let t = 0; t < headers.length; t++) {
    const target = baseValues[t];
    if (target === null || target === 0) continue;

    // Try consecutive ranges starting after t
    for (let start = t + 1; start < headers.length; start++) {
      if (usedAsChild.has(start)) continue;
      let sum = 0;
      const group = [];

      for (let j = start; j < headers.length; j++) {
        if (usedAsChild.has(j)) break;
        const v = baseValues[j];
        if (v === null) break;
        sum += v;
        group.push(j);

        // Match: sum is close to target (within tolerance) and at least 2 children
        if (group.length >= 2 && Math.abs(sum - target) <= tolerance) {
          subgroups.push({
            parentName: headers[t].name, parentIdx: t,
            childNames: group.map(idx => headers[idx].name),
            childIndices: [...group]
          });
          group.forEach(idx => usedAsChild.add(idx));
          break;
        }
        // Also allow sum >= target for multi-coded (only if close enough — within 20%)
        if (group.length >= 2 && sum >= target && sum <= target * 1.2) {
          subgroups.push({
            parentName: headers[t].name, parentIdx: t,
            childNames: group.map(idx => headers[idx].name),
            childIndices: [...group]
          });
          group.forEach(idx => usedAsChild.add(idx));
          break;
        }
        // Stop if way over target
        if (sum > target * 1.3) break;
      }
    }
  }
  return subgroups;
}

/* ═══════════════════════════════════════════════
   Validation Engine
   ═══════════════════════════════════════════════ */
function validateAll(sheets, config, filterConditions) {
  filterConditions = filterConditions || new Map();
  const allResults = [];

  for (const sheet of sheets) {
    const baseTotal = sheet.totalItem ? (sheet.totalItem.count || sheet.totalItem.base || [])[0] : null;
    const sr = { sheetName: sheet.sheetName, fileType: sheet.fileType, baseTotal, rules: [] };

    // R1: ตรวจ Base Total — sub-items sum = TOTAL per column (was R4)
    if (config.rules.includes(1)) sr.rules.push(rule4_demographicSubgroup(sheet, config.tolerance));
    // R3: เช็ค Net+SubGroup — hierarchy check (was R2)
    if (config.rules.includes(3)) sr.rules.push(rule2_subgroupAdditivity(sheet, config.tolerance));
    // R4: เช็ค Mean
    if (config.rules.includes(4)) sr.rules.push(rule4_checkMean(sheet));
    // R5: เช็ค Frequency TB
    if (config.rules.includes(5)) sr.rules.push(rule5_checkFrequencyTB(sheet, config.tolerance));
    // R6: เช็ค Missing Data
    if (config.rules.includes(6)) sr.rules.push(rule6_missingData(sheet));

    allResults.push(sr);
  }

  // R2: ตรวจ Base ข้ามข้อ — cross-sheet (was R7)
  if (config.rules.includes(2) && sheets.length > 1) {
    const refSheet = sheets[0];
    const refBase = refSheet.totalItem ? (refSheet.totalItem.count || refSheet.totalItem.base || []) : [];
    const refTotalBase = refBase[TOTAL_COL_IDX] || 0;

    for (let idx = 0; idx < allResults.length; idx++) {
      const sr = allResults[idx];
      const sh = sheets[idx];
      const base = sh.totalItem ? (sh.totalItem.count || sh.totalItem.base || []) : [];

      if (idx === 0) {
        // Reference sheet — always pass
        sr.rules.push({
          ruleId: 2, ruleName: 'ตรวจ Base ข้ามข้อ',
          status: 'pass',
          summary: `Base อ้างอิง TOTAL (${refTotalBase || '?'})`,
          details: []
        });
      } else {
        const actualBase = base[TOTAL_COL_IDX] || 0;
        const baseMatch = actualBase === refTotalBase;

        // Check if this sheet has a filter condition
        const filterExpr = filterConditions.get(sh.sheetName);

        if (baseMatch) {
          // Base matches reference — always pass
          sr.rules.push({
            ruleId: 2, ruleName: 'ตรวจ Base ข้ามข้อ',
            status: 'pass',
            summary: `Base TOTAL ตรงกับ ${refSheet.sheetName} (${refTotalBase || '?'})`,
            details: []
          });
        } else if (filterExpr) {
          // Has filter condition — calculate expected base
          try {
            const tokens = tokenize(filterExpr);
            const ast = parseExpr(tokens);
            // Use Rawdata if available, otherwise fallback to Crosstab
            const rawdata = window._rawdata || null;
            const result = rawdata
              ? calcExpectedBaseFromRawdata(ast, rawdata)
              : calcExpectedBase(ast, sheets);
            const actualBase = base[0] || 0;

            if (!result.calculable) {
              sr.rules.push({
                ruleId: 2, ruleName: 'ตรวจ Base ข้ามข้อ',
                status: 'warning',
                summary: `Filter: ${filterExpr} — ${result.desc}`,
                details: [{ issue: result.desc, status: 'warning' }]
              });
            } else if (Number(result.base) === Number(actualBase)) {
              sr.rules.push({
                ruleId: 2, ruleName: 'ตรวจ Base ข้ามข้อ',
                status: 'pass',
                summary: `Filter: ${filterExpr} → Base ${result.base} ✓`,
                details: []
              });
            } else {
              const diff = Math.abs(Number(result.base) - Number(actualBase));
              sr.rules.push({
                ruleId: 2, ruleName: 'ตรวจ Base ข้ามข้อ',
                status: 'fail',
                summary: `Filter: ${filterExpr} → คาด ${result.base} แต่ได้ ${actualBase}`,
                details: [{
                  issue: `Expected Base=${result.base} (${result.desc}) แต่ Actual=${actualBase} (ต่าง ${diff})`,
                  status: 'fail'
                }]
              });
            }
          } catch (e) {
            sr.rules.push({
              ruleId: 2, ruleName: 'ตรวจ Base ข้ามข้อ',
              status: 'warning',
              summary: `Filter syntax error: ${filterExpr}`,
              details: [{ issue: e.message, status: 'warning' }]
            });
          }
        } else {
          // No filter, base doesn't match — fail
          sr.rules.push({
            ruleId: 2, ruleName: 'ตรวจ Base ข้ามข้อ',
            status: 'fail',
            summary: `Base TOTAL ไม่ตรงกับ ${refSheet.sheetName}`,
            details: [{
              issue: `Base TOTAL ไม่ตรงกับ ${refSheet.sheetName}`,
              ref: refTotalBase,
              actual: actualBase,
              status: 'fail'
            }]
          });
        }
      }
    }
  }

  return allResults;
}

// Rule 1: Base Check


// Rule 2: Hierarchical Subgroup Additivity
// Grandnet > Net > Subnet > Subsubnet > Subsubsubnet > Subsubsubsubnet
// Children sum must be >= parent value (less than parent = Error)
function rule2_subgroupAdditivity(sheet, tol) {
  const details = [];
  let allPass = true;
  const colIdx = TOTAL_COL_IDX;
  const colName = getTotalColName(sheet);

  for (const group of sheet.groups) {
    const parent = group.parent;
    const children = group.children;
    if (children.length === 0) continue;

    const parentLevel = getNetLevel(parent.name);
    const parentLabel = getNetLabel(parentLevel);
    const childLabel = children.some(c => getNetLevel(c.name) >= 0)
      ? getNetLabel(getNetLevel(children[0].name))
      : 'Items';

    // Choose which values to check: prefer count (N) for N% files
    const useCount = sheet.fileType === 'N%' && parent.count;
    const parentVals = useCount ? parent.count : parent.pct;
    if (!parentVals) continue;

    const pVal = parentVals[colIdx];
    if (pVal === null || pVal === 0) continue;
    const parentName = String(parent.name || '').trim();

    // New check: each child in hierarchy must not be greater than its parent
    for (const c of children) {
      const cVal = useCount ? (c.count || [])[colIdx] : (c.pct || [])[colIdx];
      if (cVal == null) continue;
      const over = Math.round((cVal - pVal) * 100) / 100;
      if (over > 0 && over >= tol) {
        const childName = String(c.name || '').trim();
        details.push({
          type: `${parentLabel} → ${childLabel}`,
          parent: parentName,
          col: colName,
          issue: `${childLabel} "${childName}" = ${round1(cVal)} มากกว่า ${parentLabel} "${parentName}" = ${round1(pVal)} (ต่าง ${round1(over)})`,
          childBreakdown: `${childName}(${round1(cVal)})`,
          expected: round1(pVal),
          actual: round1(cVal),
          diff: round1(over),
          status: 'fail'
        });
        allPass = false;
      }
    }

    const childSum = children.reduce((s, c) => {
      const cv = useCount ? (c.count || [])[colIdx] : (c.pct || [])[colIdx];
      return s + (cv || 0);
    }, 0);

    // Round to avoid floating point issues
    const diff = Math.round((pVal - childSum) * 100) / 100;
    if (diff > 0 && diff >= tol) {
      const childNames = children.map(c => {
        const v = useCount ? (c.count || [])[colIdx] : (c.pct || [])[colIdx];
        return `${String(c.name || '').trim()}(${round1(v || 0)})`;
      }).join(' + ');
      details.push({
        type: `${parentLabel} → ${childLabel}`,
        parent: parentName, col: colName,
        issue: `${parentLabel} "${parentName}" = ${round1(pVal)} แต่ผลรวมใส้ใน = ${round1(childSum)} (ต่าง ${round1(diff)})`,
        childBreakdown: childNames,
        expected: round1(pVal), actual: round1(childSum), diff: round1(diff),
        status: 'fail'
      });
      allPass = false;
    }
  }

  return {
    ruleId: 3, ruleName: 'เช็ค Net+SubGroup',
    status: allPass ? 'pass' : 'fail',
    summary: allPass
      ? 'ลำดับชั้น Net ถูกต้องทั้งหมด'
      : (() => {
          const first = details[0];
          const reason = first && first.issue ? first.issue : 'พบจุดที่ผลรวมชั้นลูกน้อยกว่าชั้นแม่';
          return `${reason} (รวม ${details.length} จุด)`;
        })(),
    details
  };
}



// Rule 4: ตรวจกลุ่มประชากร (Banner Column Checks)
// Part A: Horizontal — Male+Female=TOTAL, GenZ+GenX+GenY=TOTAL, etc.
// Part B: Vertical — each column's N values sum ≥ TOTAL, % values sum correctly
function rule4_demographicSubgroup(sheet, tol) {
  const details = [];
  let allPass = true;
  const colIdx = TOTAL_COL_IDX;
  const colName = getTotalColName(sheet);

  const totalItem = sheet.totalItem;
  if (!totalItem) {
    return { ruleId: 1, ruleName: 'ตรวจ Base Total', status: 'skip', summary: 'ไม่พบแถว TOTAL', details: [] };
  }

  const getTotalColValue = (it) => {
    const vals = it.count || it.base || it.pct || [];
    return Number(vals[colIdx]) || 0;
  };

  const totalValRaw = (totalItem.count || totalItem.base || [])[colIdx];
  const totalVal = totalValRaw == null ? null : Number(totalValRaw);
  if (totalVal != null && isFinite(totalVal)) {
    const grandnetRows = sheet.items.filter(it => getNetLevel(it.name) === 0);
    const netRows = sheet.items.filter(it => getNetLevel(it.name) === 1);
    const noneLikeRows = sheet.items.filter(it => !it.isTotal && (it.isNone || isR1NoneLikeRow(it.name)));
    const excludedNameRe = /\b(TB|T2B|T3B|BB|B2B|B3B|MEAN|NA|N\/A)\b/i;

    // Mark descendants under each top-level Net (level 1) to detect rows outside Net blocks.
    const coveredByTopNet = new Set();
    for (let i = 0; i < sheet.items.length; i++) {
      const p = sheet.items[i];
      if (getNetLevel(p.name) !== 1) continue;
      for (let j = i + 1; j < sheet.items.length; j++) {
        const ch = sheet.items[j];
        if (ch.isTotal || ch.isNone) break;
        const cLevel = getNetLevel(ch.name);
        if (cLevel >= 0 && cLevel <= 1) break;
        coveredByTopNet.add(j);
      }
    }
    // Use Net/Grandnet aggregation only when they are likely the primary structure.
    // A single Net/Grandnet row is often just a subtotal line inside a normal list.
    const useGrandnetMode = grandnetRows.length >= 2;
    const useNetMode = !useGrandnetMode && netRows.length >= 2;

    // Case A: Has Grandnet -> sum Grandnet + None
    if (useGrandnetMode) {
      const countableItems = [...grandnetRows, ...noneLikeRows];
      const sumVal = countableItems.reduce((s, it) => s + getTotalColValue(it), 0);
      const diff = Math.round((totalVal - sumVal) * 100) / 100;
      if (diff > 0 && diff >= tol) {
        const sample = countableItems.map(it => `${it.name}(${round1(getTotalColValue(it))})`).join(' + ');
        details.push({
          type: 'Grandnet+None sum', col: colName,
          issue: `Grandnet + None รวม (${round1(sumVal)}) < TOTAL (${round1(totalVal)})`,
          expected: round1(totalVal), actual: round1(sumVal),
          sampleItems: sample,
          status: 'fail'
        });
        allPass = false;
      }
    }
    // Case B: Has Net (no Grandnet) -> sum Net + None, must equal TOTAL
    else if (useNetMode) {
      let countableItems = [...netRows, ...noneLikeRows];
      let sumVal = countableItems.reduce((s, it) => s + getTotalColValue(it), 0);
      let diff = Math.round((totalVal - sumVal) * 100) / 100;

      // Flexible rescue: if Net+None-like is still short, include confident
      // outside-Net leaf rows that look like None-like (e.g. Don't know / Can't answer).
      if (diff > 0 && diff >= tol) {
        const existing = new Set(countableItems);
        const outsideNoneLike = sheet.items.filter((it, idx) => {
          const name = String(it.name || '').trim();
          if (!name) return false;
          if (it.isTotal || it.isNet) return false;
          if (excludedNameRe.test(name)) return false;
          if (getNetLevel(name) !== -1) return false;
          if (coveredByTopNet.has(idx)) return false;
          if (!isR1NoneLikeRow(name)) return false;
          return !existing.has(it);
        });
        if (outsideNoneLike.length > 0) {
          countableItems = [...countableItems, ...outsideNoneLike];
          sumVal = countableItems.reduce((s, it) => s + getTotalColValue(it), 0);
          diff = Math.round((totalVal - sumVal) * 100) / 100;
        }
      }

      if (diff > 0 && diff >= tol) {
        const sample = countableItems.map(it => `${it.name}(${round1(getTotalColValue(it))})`).join(' + ');
        details.push({
          type: 'Net+None sum', col: colName,
          issue: `Net + None รวม (${round1(sumVal)}) < TOTAL (${round1(totalVal)})`,
          expected: round1(totalVal), actual: round1(sumVal),
          sampleItems: sample,
          status: 'fail'
        });
        allPass = false;
      }
    }
    // Case C: Other questions -> inner rows must be at least TOTAL
    // Hybrid behavior:
    // - If a sheet has Net rows but not enough to be "Net mode", include top-level Net (level 1)
    //   and include only leaf rows that are NOT inside those Net blocks.
    // - This prevents double counting Net + its children.
    else {
      const isHybridNetMode = !useGrandnetMode && !useNetMode && netRows.length > 0;

      const countableItems = sheet.items.filter((it, idx) => {
        const name = String(it.name || '').trim();
        if (!name) return false;
        if (it.isTotal) return false;
        if (excludedNameRe.test(name)) return false;

        // Keep None-like as countable in this mode (same spirit as Net/Grandnet modes).
        if (it.isNone || isR1NoneLikeRow(name)) return true;

        const level = getNetLevel(name);

        if (!isHybridNetMode) {
          if (it.isNet) return false;
          return true;
        }

        // Hybrid mode:
        // - Count only top-level Net rows (level 1)
        // - Count leaf rows that are not inside any top-level Net block
        if (level === 1) return true;
        if (level >= 2) return false;
        if (level === -1) return !coveredByTopNet.has(idx);
        return false;
      });

      const innerSum = countableItems.reduce((s, it) => s + getTotalColValue(it), 0);
      const diff = Math.round((totalVal - innerSum) * 100) / 100;
      if (countableItems.length > 0 && diff > 0 && diff >= tol) {
        const sample = countableItems.slice(0, 12).map(it => `${it.name}(${round1(getTotalColValue(it))})`).join(' + ');
        details.push({
          type: 'TOTAL inner sum', col: colName,
          issue: `ใส้ในรวม (${round1(innerSum)}) < TOTAL (${round1(totalVal)})`,
          expected: round1(totalVal), actual: round1(innerSum),
          sampleItems: sample,
          status: 'fail'
        });
        allPass = false;
      }
    }
  }

  return {
    ruleId: 1, ruleName: 'ตรวจ Base Total',
    status: allPass ? 'pass' : 'fail',
    summary: allPass
      ? 'TOTAL ถูกต้อง'
      : `พบ ${details.length} จุดไม่ตรง`,
    details
  };
}



// Rule 6: Label Missing
function rule6_missingData(sheet) {
  const details = [];
  let allPass = true;
  const colIdx = TOTAL_COL_IDX;
  const colName = getTotalColName(sheet);

  for (const item of sheet.items) {
    const totalVal = Number((item.count || item.base || item.pct || [])[colIdx]);
    if (item.isLabelMissing && isFinite(totalVal) && totalVal > 0) {
      details.push({
        item: item.name || '(ไม่มี Label)',
        col: colName,
        type: 'Label Missing',
        expected: 'มี Label',
        actual: `Label ว่าง แต่ TOTAL=${round1(totalVal)}`,
        issue: `พบแถวไม่มี Label แต่มีค่า TOTAL = ${round1(totalVal)}`,
        rowNum: item.rowNum,
        status: 'fail'
      });
      allPass = false;
    }
  }

  return {
    ruleId: 6, ruleName: 'Label Missing',
    status: allPass ? 'pass' : 'fail',
    summary: allPass ? 'ไม่พบ Label Missing ใน TOTAL' : `พบ Label Missing ${details.length} จุด`,
    details
  };
}



/* ═══════════════════════════════════════════════
   UI Renderer
   ═══════════════════════════════════════════════ */
function renderFileInfo(wb, sheets) {
  const nameEl = document.getElementById('file-name');
  const metaEl = document.getElementById('file-meta');
  const badgeEl = document.getElementById('file-type-badge');

  nameEl.textContent = window._fileName || 'Uploaded file';
  const types = [...new Set(sheets.map(s => s.fileType))];
  metaEl.textContent = `${sheets.length} sheets parsed`;
  badgeEl.textContent = types.join(' / ');

  // Populate sheet selector
  const sel = document.getElementById('cfg-sheets');
  sel.innerHTML = '';
  sheets.forEach(s => {
    const opt = document.createElement('option');
    opt.value = s.sheetName;
    opt.textContent = `${s.sheetName} (${s.fileType})`;
    opt.selected = true;
    sel.appendChild(opt);
  });

  // Show two-column work area
  document.getElementById('work-area').classList.remove('hidden');

  // Show rawdata variable chips if rawdata is loaded
  if (typeof window._renderRawdataVarChips === 'function') window._renderRawdataVarChips();
}

function renderRuleToggles() {
  const container = document.getElementById('rule-toggles');
  container.innerHTML = '';
  RULE_DEFS.forEach(r => {
    const label = document.createElement('label');
    label.className = 'rule-toggle active';
    label.innerHTML = `<input type="checkbox" data-rule="${r.id}" checked>
      <span class="rule-toggle-icon">${r.icon}</span>
      <span class="rule-toggle-label">R${r.id}</span>
      <span class="rule-toggle-name">${r.name}</span>`;
    label.title = r.fullDesc;
    label.addEventListener('click', () => setTimeout(() => {
      const cb = label.querySelector('input');
      label.classList.toggle('active', cb.checked);
    }, 0));
    container.appendChild(label);
  });
}

// Rule 4: Check Mean
// If sheet has TB/T2B/BB... it must have Mean row
function rule4_checkMean(sheet) {
  const keywords = ['TB', 'T2B', 'T3B', 'BB', 'B2B', 'B3B', 'Justright'];
  const hasTrigger = sheet.items.some(it => {
    const name = it.name.trim();
    // Check word boundary or case-insensitive match
    return keywords.some(k => new RegExp(`\\b${k}\\b`, 'i').test(name) || name.toUpperCase() === k.toUpperCase());
  });

  if (!hasTrigger) {
    return { ruleId: 4, ruleName: 'เช็ค Mean', status: 'pass', summary: 'ไม่มี TB/BB/Justright', details: [] };
  }

  const hasMean = sheet.items.some(it => /\bMean\b/i.test(it.name));

  if (hasMean) {
    return { ruleId: 4, ruleName: 'เช็ค Mean', status: 'pass', summary: 'มี Mean ครบถ้วน', details: [] };
  } else {
    return {
      ruleId: 4, ruleName: 'เช็ค Mean', status: 'fail',
      summary: 'พบ TB/BB แต่ไม่มี Mean',
      details: [{ issue: 'พบ TB/T2B/T3B/BB/B2B/B3B/Justright แต่ไม่พบแถว Mean', status: 'fail' }]
    };
  }
}

// Rule 5: Check Frequency TB/BB Consistency
function rule5_checkFrequencyTB(sheet, tol) {
  const details = [];
  let allPass = true;
  const colIdx = TOTAL_COL_IDX;
  const colName = getTotalColName(sheet);

  // 1. Identify Box Rows
  const boxKeywords = ['TB', 'T2B', 'T3B', 'BB', 'B2B', 'B3B'];
  const boxRows = sheet.items.filter(it => {
    return boxKeywords.some(k => new RegExp(`^${k}$`, 'i').test(it.name.trim()) || new RegExp(`\\b${k}\\b`, 'i').test(it.name.trim()));
  });

  if (boxRows.length === 0) {
    return { ruleId: 5, ruleName: 'เช็ค Frequency TB', status: 'pass', summary: 'ไม่พบ TB/BB', details: [] };
  }

  // 2. Identify Scale Rows (Exclude Box, Mean, Base, Net, Total, None)
  const scaleRows = sheet.items.filter(it => {
    const name = it.name.trim();
    if (it.isTotal || it.isNet || it.isNone) return false;
    if (boxKeywords.some(k => new RegExp(`\\b${k}\\b`, 'i').test(name))) return false;
    if (/Mean|Standard Deviation|S\.D\.|Base/i.test(name)) return false;
    if (/Justright/i.test(name)) return false;
    // Exclude non-scale answer buckets that often appear at the end
    // and can break BB/B2B detection (e.g. NA row with zeros).
    if (/\b(NA|N\/A|DK|D\/K|NO\s*ANSWER|DON'?T\s*KNOW|REFUSED|NONE\s*OF\s*THE\s*ABOVE)\b/i.test(name)) return false;
    // Must have values (support both N% and % files)
    const vals = it.count || it.pct || [];
    return vals.some(v => v !== null);
  });

  if (scaleRows.length < 2) {
    return { ruleId: 5, ruleName: 'เช็ค Frequency TB', status: 'pass', summary: 'ไม่พบ Scale Items เพียงพอ', details: [] };
  }

  // 3. Find TB (Top Box) or BB (Bottom Box) to determine direction
  // Prefer TB logic as described by user
  const tbRow = boxRows.find(it => /\bTB\b/i.test(it.name));

  if (!tbRow) {
    return { ruleId: 5, ruleName: 'เช็ค Frequency TB', status: 'pass', summary: 'ไม่พบแถว TB', details: [] };
  }

  // Helper: prefer count if available, else pct
  const getVals = (it) => (it.count && it.count.some(v => v != null)) ? it.count : (it.pct || []);

  const tbVals = getVals(tbRow);

  // Find Scale Row that matches TB values
  let matchIdx = -1;

  for (let i = 0; i < scaleRows.length; i++) {
    const sVals = getVals(scaleRows[i]);
    const v1 = tbVals[colIdx];
    const v2 = sVals[colIdx];
    const isMatch = (v1 === null || v2 === null) ? true : Math.abs(v1 - v2) <= tol;

    if (isMatch) {
      matchIdx = i;
      break;
    }
  }

  if (matchIdx === -1) {
    details.push({ issue: 'ไม่พบ Scale Item ที่ตรงกับ TB', status: 'fail' });
    allPass = false;
  } else {
    // 4. Determine Direction
    const isLast = matchIdx === scaleRows.length - 1;
    const isFirst = matchIdx === 0;

    let direction = 'unknown';
    if (isLast) direction = 'ascending'; // 1..5, 5=TB
    else if (isFirst) direction = 'descending'; // 5..1, 1=TB

    if (direction === 'ascending') {
      // TB = Scale[Last]
      checkAdditivity(sheet, boxRows, scaleRows, 'T2B', [scaleRows.length - 1, scaleRows.length - 2], details, tol);
      checkAdditivity(sheet, boxRows, scaleRows, 'T3B', [scaleRows.length - 1, scaleRows.length - 2, scaleRows.length - 3], details, tol);

      checkAdditivity(sheet, boxRows, scaleRows, 'BB', [0], details, tol);
      checkAdditivity(sheet, boxRows, scaleRows, 'B2B', [0, 1], details, tol);
      checkAdditivity(sheet, boxRows, scaleRows, 'B3B', [0, 1, 2], details, tol);

    } else if (direction === 'descending') {
      // TB = Scale[0]
      checkAdditivity(sheet, boxRows, scaleRows, 'T2B', [0, 1], details, tol);
      checkAdditivity(sheet, boxRows, scaleRows, 'T3B', [0, 1, 2], details, tol);

      checkAdditivity(sheet, boxRows, scaleRows, 'BB', [scaleRows.length - 1], details, tol);
      checkAdditivity(sheet, boxRows, scaleRows, 'B2B', [scaleRows.length - 1, scaleRows.length - 2], details, tol);
      checkAdditivity(sheet, boxRows, scaleRows, 'B3B', [scaleRows.length - 1, scaleRows.length - 2, scaleRows.length - 3], details, tol);
    } else {
      details.push({ issue: `TB ตรงกับ Scale ตัวที่ ${matchIdx + 1} (ไม่ใช่ตัวแรกหรือตัวสุดท้าย) — ไม่สามารถตรวจสอบ T2B/BB ได้`, status: 'warning' });
    }
  }

  // Update allPass based on details collected by checkAdditivity
  if (details.some(d => d.status === 'fail')) allPass = false;

  return {
    ruleId: 5, ruleName: 'เช็ค Frequency TB',
    status: allPass ? 'pass' : 'fail',
    summary: allPass
      ? 'TB/BB ถูกต้อง'
      : (() => {
          const failItems = details.filter(d => d.status === 'fail');
          const first = failItems[0] || details[0] || {};
          const reason = first.issue
            ? String(first.issue)
            : (first.box
                ? `${first.box} คลาดเคลื่อน (คาด ${first.expected}, ได้ ${first.actual}, ต่าง ${first.diff})`
                : 'พบความคลาดเคลื่อนในเงื่อนไข TB/BB');
          return `${reason} (รวม ${failItems.length} จุด)`;
        })(),
    details
  };

  function checkAdditivity(sheet, boxRows, scaleRows, boxName, scaleIndices, details, tol) {
    // Find the box row
    const boxRow = boxRows.find(it => new RegExp(`\\b${boxName}\\b`, 'i').test(it.name));
    if (!boxRow) return;

    // Filter to valid indices only
    const validIndices = scaleIndices.filter(i => i >= 0 && i < scaleRows.length);
    if (validIndices.length === 0) return;

    const getVals = (it) => (it.count && it.count.some(v => v != null)) ? it.count : (it.pct || []);
    const targetVals = getVals(boxRow);

    // Build candidate index sets to account for hidden (0-count) scale codes.
    // When crosstab hides codes with 0 responses, the actual sum includes
    // hidden items (contributing 0). So B2B might really be hidden(0)+scale[0]
    // instead of scale[0]+scale[1].
    // Strategy: try the full set first, then progressively trim inner items.
    const sorted = [...validIndices].sort((a, b) => a - b);
    const isEdgeBottom = sorted[0] === 0;

    const candidateSets = [sorted];
    for (let trim = 1; trim < sorted.length; trim++) {
      let alt;
      if (isEdgeBottom) {
        // Bottom-end box: hidden codes below visible, trim inner (higher) indices
        alt = sorted.slice(0, sorted.length - trim);
      } else {
        // Top-end box: hidden codes above visible, trim inner (lower) indices
        alt = sorted.slice(trim);
      }
      if (alt.length > 0) candidateSets.push(alt);
    }

    const tVal = targetVals[colIdx];
    if (tVal === null || tVal === undefined) return;

    // Try each candidate set - accept if any matches within tolerance
    let matched = false;
    for (const indices of candidateSets) {
      let sum = 0;
      indices.forEach(scaleIdx => {
        const sVal = getVals(scaleRows[scaleIdx])[colIdx] || 0;
        sum += sVal;
      });
      if (Math.abs(tVal - sum) < tol) {
        matched = true;
        break;
      }
    }

    if (!matched) {
      // Report error using the primary (full) set for expected value
      let sum = 0;
      sorted.forEach(scaleIdx => {
        const sVal = getVals(scaleRows[scaleIdx])[colIdx] || 0;
        sum += sVal;
      });
      details.push({
        box: boxName, col: colName,
        expected: round1(sum), actual: round1(tVal), diff: round1(Math.abs(tVal - sum)),
        status: 'fail'
      });
    }
  }



}

function getMatrixRowStatus(row) {
  const cells = [...row.querySelectorAll('td.col-rule, td.r7-cell')];
  if (cells.some(td => td.classList.contains('cell-fail'))) return 'fail';
  if (cells.some(td => td.classList.contains('cell-warning'))) return 'warning';
  if (cells.some(td => td.classList.contains('cell-pass'))) return 'pass';
  return 'skip';
}

function syncMatrixRowStatus(row) {
  const status = getMatrixRowStatus(row);
  row.dataset.status = status;
  row.classList.toggle('matrix-row-fail', status === 'fail');
  return status;
}

function renderSummaryCards(summaryEl, counts, activeFilter = 'all') {
  if (!summaryEl) return;
  const isActive = (filter) => activeFilter === filter ? ' active' : '';
  const pressed = (filter) => activeFilter === filter ? 'true' : 'false';

  summaryEl.innerHTML = `
    <button type="button" class="summary-card total fade-in${isActive('all')}" data-status-filter="all" aria-pressed="${pressed('all')}" title="แสดงทั้งหมด">
      <div class="card-icon">📊</div>
      <div class="big-num">${counts.totalSheets}</div>
      <div class="label">จำนวนข้อ</div>
    </button>
    <button type="button" class="summary-card pass fade-in${isActive('pass')}" data-status-filter="pass" aria-pressed="${pressed('pass')}" title="คลิกเพื่อดูเฉพาะข้อที่ผ่าน">
      <div class="card-icon">✅</div>
      <div class="big-num">${counts.passed}</div>
      <div class="label">ผ่านทั้งหมด</div>
    </button>
    <button type="button" class="summary-card fail fade-in${isActive('fail')}" data-status-filter="fail" aria-pressed="${pressed('fail')}" title="คลิกเพื่อดูเฉพาะข้อที่ไม่ผ่าน">
      <div class="card-icon">❌</div>
      <div class="big-num">${counts.failed}</div>
      <div class="label">ไม่ผ่าน</div>
    </button>
    <button type="button" class="summary-card warn fade-in${isActive('warning')}" data-status-filter="warning" aria-pressed="${pressed('warning')}" title="คลิกเพื่อดูเฉพาะข้อที่เตือน">
      <div class="card-icon">⚠️</div>
      <div class="big-num">${counts.warned}</div>
      <div class="label">เตือน/ข้าม</div>
    </button>
  `;
}

function setSummaryFilterActive(summaryEl, activeFilter) {
  if (!summaryEl) return;
  summaryEl.querySelectorAll('[data-status-filter]').forEach(card => {
    const isActive = card.dataset.statusFilter === activeFilter;
    card.classList.toggle('active', isActive);
    card.setAttribute('aria-pressed', isActive ? 'true' : 'false');
  });
}

function applyMatrixStatusFilter(table, activeFilter = 'all') {
  if (!table) return;
  const rows = getMatrixRows(table);
  rows.forEach(row => {
    const rowStatus = syncMatrixRowStatus(row);
    const ruleFilter = window._matrixRuleFilter || null;
    const ruleCell = ruleFilter ? row.querySelector(`td[data-rule-id="${ruleFilter}"]`) : null;
    const matchesStatus = activeFilter === 'all' || rowStatus === activeFilter;
    const matchesRule = !ruleFilter || (ruleCell && ruleCell.classList.contains('cell-fail'));
    const shouldHide = !matchesStatus || !matchesRule;
    row.classList.toggle('matrix-row-hidden', shouldHide);
  });
  syncRuleHeaderFilter(table);
}

function focusFirstVisibleR2Filter(table) {
  if (!table) return;
  const root = table.matches && table.matches('.matrix-table') ? table : table.querySelector('.matrix-table');
  const firstInput = root ? [...root.querySelectorAll('tbody tr:not(.matrix-row-hidden) .r7-filter-input')][0] : null;
  if (!firstInput) return;
  firstInput.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
  firstInput.focus();
  firstInput.select();
}

function scrollMatrixIntoView(table) {
  if (!table) return;
  const root = table.matches && table.matches('.matrix-table') ? table : table.querySelector('.matrix-table');
  const firstVisibleRow = root ? root.querySelector('tbody tr:not(.matrix-row-hidden)') : null;
  const target = firstVisibleRow || root || table;
  target.scrollIntoView({ behavior: 'smooth', block: 'start', inline: 'nearest' });
}

function focusFirstVisibleRuleFilter(table, ruleId) {
  if (!table || Number(ruleId) !== 2) return false;
  const root = table.matches && table.matches('.matrix-table') ? table : table.querySelector('.matrix-table');
  const firstInput = root ? [...root.querySelectorAll('tbody tr:not(.matrix-row-hidden) td[data-rule-id="2"] .r7-filter-input')][0] : null;
  if (!firstInput) return false;
  firstInput.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
  firstInput.focus();
  firstInput.select();
  return true;
}

function syncRuleHeaderFilter(table) {
  if (!table) return;
  const root = table.matches && table.matches('.matrix-table') ? table : table.querySelector('.matrix-table');
  if (!root) return;
  const activeRule = window._matrixRuleFilter || null;
  root.querySelectorAll('th[data-rule-filter]').forEach(th => {
    const isActive = String(th.dataset.ruleFilter) === String(activeRule);
    th.classList.toggle('rule-filter-active', isActive);
    th.setAttribute('aria-pressed', isActive ? 'true' : 'false');
  });
}

function bindRuleHeaderFilters(table) {
  if (!table) return;
  const root = table.matches && table.matches('.matrix-table') ? table : table.querySelector('.matrix-table');
  if (!root) return;
  root.querySelectorAll('th[data-rule-filter]').forEach(th => {
    th.addEventListener('click', () => {
      const ruleId = th.dataset.ruleFilter;
      const currentRule = window._matrixRuleFilter || null;
      window._matrixRuleFilter = String(currentRule) === String(ruleId) ? null : String(ruleId);
      if (window._matrixRuleFilter) window._matrixStatusFilter = 'fail';
      applyMatrixStatusFilter(table, window._matrixStatusFilter || 'all');
      setSummaryFilterActive(document.getElementById('summary-cards'), window._matrixStatusFilter || 'all');
      scrollMatrixIntoView(table);
      setTimeout(() => focusFirstVisibleRuleFilter(table, window._matrixRuleFilter), 250);
    });
  });
  syncRuleHeaderFilter(table);
}

function getMatrixRows(table) {
  if (!table) return [];
  if (table.matches && table.matches('.matrix-table')) {
    return [...table.querySelectorAll('tbody tr')];
  }
  return [...table.querySelectorAll('.matrix-table tbody tr')];
}

function bindSummaryFilters(summaryEl, table) {
  if (!summaryEl || !table) return;
  summaryEl.querySelectorAll('[data-status-filter]').forEach(card => {
    card.addEventListener('click', () => {
      const requestedFilter = card.dataset.statusFilter || 'all';
      const currentFilter = window._matrixStatusFilter || 'all';
      const nextFilter = requestedFilter === 'all'
        ? 'all'
        : (currentFilter === requestedFilter ? 'all' : requestedFilter);

      window._matrixStatusFilter = nextFilter;
      if (nextFilter !== 'fail') window._matrixRuleFilter = null;
      applyMatrixStatusFilter(table, nextFilter);
      setSummaryFilterActive(summaryEl, nextFilter);
      scrollMatrixIntoView(table);

      if (nextFilter === 'fail') {
        setTimeout(() => focusFirstVisibleR2Filter(table), 250);
      }
    });
  });
}

function getSummaryCountsFromRows(rows) {
  let totalSheets = 0, passed = 0, failed = 0, warned = 0;

  rows.forEach(row => {
    if (!row.querySelector('td.col-rule, td.r7-cell')) return;
    totalSheets++;
    const status = syncMatrixRowStatus(row);
    if (status === 'fail') failed++;
    else if (status === 'warning') warned++;
    else if (status === 'pass') passed++;
  });

  return { totalSheets, passed, failed, warned };
}

function escapeAttr(text) {
  return escapeHtml(text).replace(/"/g, '&quot;');
}

function setupMatrixTooltips(table) {
  if (!table) return;
  let tooltip = document.getElementById('matrix-tooltip');
  if (!tooltip) {
    tooltip = document.createElement('div');
    tooltip.id = 'matrix-tooltip';
    tooltip.className = 'matrix-tooltip';
    document.body.appendChild(tooltip);
  }

  const positionTooltip = (event) => {
    const pad = 14;
    const maxWidth = Math.min(460, window.innerWidth - 28);
    tooltip.style.maxWidth = `${maxWidth}px`;
    let left = event.clientX + pad;
    let top = event.clientY + pad;
    const rect = tooltip.getBoundingClientRect();
    if (left + rect.width > window.innerWidth - 10) left = event.clientX - rect.width - pad;
    if (top + rect.height > window.innerHeight - 10) top = event.clientY - rect.height - pad;
    tooltip.style.left = `${Math.max(10, left)}px`;
    tooltip.style.top = `${Math.max(10, top)}px`;
  };

  table.querySelectorAll('[data-tip]').forEach(cell => {
    cell.addEventListener('mouseenter', (event) => {
      const text = cell.dataset.tip || '';
      if (!text.trim()) return;
      tooltip.innerHTML = text
        .split('\n')
        .filter(Boolean)
        .map(line => `<div>${escapeHtml(line)}</div>`)
        .join('');
      tooltip.classList.add('visible');
      positionTooltip(event);
    });
    cell.addEventListener('mousemove', positionTooltip);
    cell.addEventListener('mouseleave', () => tooltip.classList.remove('visible'));
  });
}

function renderResults(allResults) {
  window._lastResults = allResults;

  // Count sheets instead of individual rule checks
  const totalSheets = allResults.length;
  let passed = 0, failed = 0, warned = 0;

  allResults.forEach(sr => {
    const hasFail = sr.rules.some(r => r.status === 'fail');
    const hasWarning = sr.rules.some(r => r.status === 'warning');
    const hasPass = sr.rules.some(r => r.status === 'pass');

    if (hasFail) {
      failed++;
    } else if (hasWarning) {
      warned++;
    } else if (hasPass) {
      passed++;
    }
  });

  const summaryEl = document.getElementById('summary-cards');
  const activeFilter = window._matrixStatusFilter || 'all';
  renderSummaryCards(summaryEl, { totalSheets, passed, failed, warned }, activeFilter);

  // Build matrix data: rows=sheets, columns=rules
  const matrix = buildMatrix(allResults);

  // Render Rule Guide panel + matrix table
  const container = document.getElementById('results-container');
  container.innerHTML = '';

  // Rule Guide — collapsible panel explaining all 7 rules
  const guideEl = document.createElement('div');
  guideEl.className = 'rule-guide fade-in';
  guideEl.innerHTML = `
    <div class="rule-guide-header" id="rule-guide-toggle">
      <span class="rule-guide-title">📖 คำอธิบายกฎการตรวจสอบ</span>
      <span class="rule-guide-arrow">▶</span>
    </div>
    <div class="rule-guide-body collapsed" id="rule-guide-body">
      <div class="rule-guide-grid">
        ${RULE_DEFS.map(rd => `
          <div class="rule-guide-item">
            <div class="rule-guide-badge">
              <span class="rule-guide-icon">${rd.icon}</span>
              <span class="rule-guide-id">R${rd.id}</span>
            </div>
            <div class="rule-guide-info">
              <div class="rule-guide-name">${rd.name}</div>
              <div class="rule-guide-desc">${rd.fullDesc}</div>
            </div>
          </div>
        `).join('')}
      </div>
      <div class="rule-guide-legend">
        <span class="legend-item"><span class="legend-icon">✅</span> ผ่าน</span>
        <span class="legend-item"><span class="legend-icon">❌</span> ไม่ผ่าน</span>
        <span class="legend-item"><span class="legend-icon">⚠️</span> เตือน</span>
        <span class="legend-item"><span class="legend-icon">⏭️</span> ข้าม</span>
        <span class="legend-item"><span class="legend-icon">—</span> ไม่ตรวจ</span>
      </div>
    </div>
  `;
  const guideAnchor = document.getElementById('rule-guide-top-anchor') || document.getElementById('rule-guide-anchor');
  if (guideAnchor) {
    guideAnchor.innerHTML = '';
    guideAnchor.classList.remove('hidden');
    guideAnchor.appendChild(guideEl);
  } else {
    container.appendChild(guideEl);
  }

  const exportBtn = document.getElementById('btn-export');
  if (exportBtn) exportBtn.classList.remove('hidden');

  // Toggle rule guide
  document.getElementById('rule-guide-toggle').addEventListener('click', () => {
    const body = document.getElementById('rule-guide-body');
    const arrow = guideEl.querySelector('.rule-guide-arrow');
    body.classList.toggle('collapsed');
    arrow.textContent = body.classList.contains('collapsed') ? '▶' : '▼';
  });

  const table = document.createElement('div');
  table.className = 'matrix-wrap';

  // Header row with descriptive tooltips
  const ruleErrorTotals = new Map();
  RULE_DEFS.forEach((rd, idx) => {
    const totalErr = matrix.reduce((sum, row) => {
      const cell = row.cells[idx];
      if (!cell || cell.status !== 'fail') return sum;
      return sum + (cell.failCount > 0 ? cell.failCount : 1);
    }, 0);
    ruleErrorTotals.set(rd.id, totalErr);
  });

  let headerHtml = '<table class="matrix-table"><thead><tr><th class="col-sheet">Sheet</th><th class="col-type">Type</th><th class="col-base">Base</th>';
  RULE_DEFS.forEach(rd => {
    const errCount = ruleErrorTotals.get(rd.id) || 0;
    const freqCls = errCount > 0 ? 'rule-head-freq has-error' : 'rule-head-freq';
    headerHtml += `<th class="col-rule rule-filter-head" data-rule-filter="${rd.id}" role="button" aria-pressed="false" title="คลิกเพื่อดูเฉพาะข้อที่ไม่ผ่าน R${rd.id}: ${rd.name}">${rd.icon} R${rd.id}<span class="${freqCls}">${errCount}</span></th>`;
  });
  headerHtml += '</tr></thead><tbody>';

  // Data rows — one per sheet
  const refBaseTotal = matrix.length > 0 ? matrix[0].baseTotal : null;
  matrix.forEach(row => {
    const rowStatus = row.cells.some(c => c.status === 'fail')
      ? 'fail'
      : row.cells.some(c => c.status === 'warning')
        ? 'warning'
        : row.cells.some(c => c.status === 'pass')
          ? 'pass'
          : 'skip';
    const rowClass = rowStatus === 'fail' ? 'matrix-row-fail' : '';
    headerHtml += `<tr class="${rowClass}" data-status="${rowStatus}">`;
    headerHtml += `<td class="col-sheet"><span class="sheet-name-cell">${row.sheetName}</span></td>`;
    const typeClass = row.fileType === 'N%' ? 'type-npct' : 'type-pct';
    headerHtml += `<td class="col-type"><span class="badge badge-sm ${typeClass}">${row.fileType}</span></td>`;
    const isBaseAll = row.baseTotal != null && refBaseTotal != null && row.baseTotal === refBaseTotal;
    const baseColor = row.baseTotal == null ? '' : isBaseAll ? 'base-match' : 'base-diff';
    headerHtml += `<td class="col-base ${baseColor}">${row.baseTotal != null ? row.baseTotal : '-'}</td>`;

    row.cells.forEach((cell, cellIdx) => {
      const ruleId = RULE_DEFS[cellIdx] ? RULE_DEFS[cellIdx].id : 0;
      const icon = cell.status === 'pass' ? '✅' : cell.status === 'fail' ? '❌' : cell.status === 'warning' ? '⚠️' : cell.status === 'na' ? '-' : '⏭️';
      const failCount = cell.failCount || 0;
      let cellContent = icon;
      if (cell.status === 'fail' && failCount > 0) {
        cellContent += ` <span class="fail-count">${failCount}</span>`;
      }

      // Tooltip with details
      const tipLines = (cell.details || [])
        .filter(d => d.status === 'fail' || d.status === 'warning')
        .slice(0, 5)
        .map(d => formatDetailThai(ruleId, d))
        .join('\n');
      const tip = tipLines || cell.summary || '';

      // R3 (was R7) with non-matching base: show inline filter input
      if (ruleId === 2 && (cell.status === 'fail' || cell.status === 'warning')) {
        const existingFilter = cell.summary && cell.summary.startsWith('Filter:') ? cell.summary.replace(/^Filter:\s*/, '').replace(/\s*→.*$/, '').replace(/\s*—.*$/, '') : '';
        let r7ResultHtml = '';
        const failMatch = String(cell.summary || '').match(/คาด\s*([0-9.-]+)\s*แต่ได้\s*([0-9.-]+)/);
        if (cell.status === 'fail' && failMatch) {
          r7ResultHtml = `<span class="r7-fail">คาด ${failMatch[1]} ≠ ${failMatch[2]}</span>`;
        } else if (cell.status === 'warning' && cell.summary) {
          const warnText = String(cell.summary).replace(/^Filter:\s*/, '').replace(/^.*?—\s*/, '').trim();
          if (warnText) r7ResultHtml = `<span class="r7-warn">⚠️ ${escapeHtml(warnText)}</span>`;
        }
        headerHtml += `<td class="col-rule cell-${cell.status} r7-cell" data-rule-id="${ruleId}" data-sheet="${row.sheetName}">`;
        headerHtml += `<div class="r7-status">${cellContent}</div>`;
        headerHtml += `<div class="r7-ac-wrapper">`;
        headerHtml += `<input type="text" class="r7-filter-input" data-sheet="${row.sheetName}" placeholder="เช่น S9=5" value="${existingFilter}" title="ใส่เงื่อนไข filter แล้วกด Enter">`;
        headerHtml += `<div class="r7-ac-dropdown hidden"></div>`;
        headerHtml += `</div>`;
        headerHtml += `<div class="r7-result" id="r7-result-${row.sheetName}">${r7ResultHtml}</div>`;
        headerHtml += `</td>`;
      } else {
        const tipAttr = tip ? ` data-tip="${escapeAttr(tip)}"` : '';
        headerHtml += `<td class="col-rule cell-${cell.status}" data-rule-id="${ruleId}"${tipAttr}>${cellContent}</td>`;
      }
    });
    headerHtml += '</tr>';
  });
  headerHtml += '</tbody></table>';
  table.innerHTML = headerHtml;
  container.appendChild(table);
  setupFloatingMatrixHeader(table);
  bindSummaryFilters(summaryEl, table);
  bindRuleHeaderFilters(table);
  applyMatrixStatusFilter(table, activeFilter);
  setupMatrixTooltips(table);

  // R7 inline filter input handlers
  table.querySelectorAll('.r7-filter-input').forEach(input => {
    const handleFilter = () => {
      const sheetName = input.dataset.sheet;
      const expr = input.value.trim();
      const cellTd = input.closest('.r7-cell');
      const resultEl = cellTd.querySelector('.r7-result');
      const statusEl = cellTd.querySelector('.r7-status');
      const cell = cellTd;

      if (!expr) {
        resultEl.textContent = '';
        statusEl.innerHTML = '❌';
        cell.className = cell.className.replace(/cell-\w+/, 'cell-fail');
        updateSummaryCounts();
        return;
      }

      try {
        const tokens = tokenize(expr);
        const ast = parseExpr(tokens);
        console.log('R7 Filter:', sheetName, '→ tokens:', tokens, 'ast:', ast);
        // Use Rawdata if available, otherwise fallback to Crosstab
        const rawdata = window._rawdata || null;
        const result = rawdata
          ? calcExpectedBaseFromRawdata(ast, rawdata)
          : calcExpectedBase(ast, window._parsedSheets || []);
        console.log('R7 Result:', result);
        const sh = (window._parsedSheets || []).find(s => s.sheetName === sheetName);
        const actualBase = sh && sh.totalItem ? (sh.totalItem.count || sh.totalItem.base || [])[0] : 0;
        const tolerance = parseFloat(document.getElementById('cfg-tolerance').value) || 1;

        if (!result.calculable) {
          resultEl.innerHTML = `<span class="r7-warn">⚠️ ${result.desc}</span>`;
          statusEl.innerHTML = '⚠️';
          cell.className = cell.className.replace(/cell-\w+/, 'cell-warning');
        } else if (Number(result.base) === Number(actualBase)) {
          const diff = Math.abs(Number(result.base) - Number(actualBase));
          resultEl.innerHTML = `<span class="r7-pass">✅ Base=${result.base}${diff ? ` (ต่าง ${diff})` : ''}</span>`;
          statusEl.innerHTML = '✅';
          cell.className = cell.className.replace(/cell-\w+/, 'cell-pass');
        } else {
          resultEl.innerHTML = `<span class="r7-fail">คาด ${result.base} ≠ ${actualBase}</span>`;
          statusEl.innerHTML = '❌';
          cell.className = cell.className.replace(/cell-\w+/, 'cell-fail');
        }

        // Sync to config textarea
        const cfgEl = document.getElementById('cfg-filters');
        const lines = cfgEl.value.split('\n').filter(l => !l.trim().startsWith(sheetName + ':'));
        lines.push(`${sheetName}: ${expr}`);
        cfgEl.value = lines.filter(l => l.trim()).join('\n');
      } catch (e) {
        console.error('R7 Filter Error:', e);
        resultEl.innerHTML = `<span class="r7-fail">${e.message || 'Error'}</span>`;
        statusEl.innerHTML = '⚠️';
      }

      // Recalculate summary counts after filter change
      updateSummaryCounts();
    };
    input.addEventListener('keydown', e => {
      // If autocomplete is open, handle navigation first
      const dd = input.parentElement.querySelector('.r7-ac-dropdown');
      if (dd && !dd.classList.contains('hidden')) {
        const items = dd.querySelectorAll('.autocomplete-item');
        let idx = [...items].findIndex(it => it.classList.contains('active'));
        if (e.key === 'ArrowDown') {
          e.preventDefault();
          idx = Math.min(idx + 1, items.length - 1);
          items.forEach((it, i) => it.classList.toggle('active', i === idx));
          return;
        } else if (e.key === 'ArrowUp') {
          e.preventDefault();
          idx = Math.max(idx - 1, 0);
          items.forEach((it, i) => it.classList.toggle('active', i === idx));
          return;
        } else if (e.key === 'Enter' && idx >= 0) {
          e.preventDefault();
          insertR7Autocomplete(input, items[idx].dataset.value);
          dd.classList.add('hidden');
          return;
        } else if (e.key === 'Escape') {
          dd.classList.add('hidden');
          return;
        }
      }
      if (e.key === 'Enter') { e.preventDefault(); handleFilter(); }
    });
    input.addEventListener('blur', () => {
      const dd = input.parentElement.querySelector('.r7-ac-dropdown');
      if (dd) setTimeout(() => dd.classList.add('hidden'), 150);
      // Note: Not auto-running filter on blur anymore - user must press Enter
    });

    // Inline R7 autocomplete on input (debounced)
    const debouncedInlineAutocomplete = debounce(() => {
      const dd = input.parentElement.querySelector('.r7-ac-dropdown');
      if (!dd) return;
      const candidates = (window._rawdata && window._rawdata.headers) ? window._rawdata.headers : [];
      if (candidates.length === 0) { dd.classList.add('hidden'); return; }

      const val = input.value;
      const pos = input.selectionStart;
      const before = val.substring(0, pos);
      const tokenMatch = before.match(/([A-Za-z_][A-Za-z0-9_]*)$/);
      if (!tokenMatch || tokenMatch[1].length < 1) { dd.classList.add('hidden'); return; }

      const query = tokenMatch[1].toLowerCase();
      const matches = candidates.filter(c => c.toLowerCase().includes(query));
      if (matches.length === 0) { dd.classList.add('hidden'); return; }

      dd.innerHTML = matches.slice(0, 10).map((m, i) =>
        `<div class="autocomplete-item" data-value="${m}">${m}</div>`
      ).join('');
      dd.classList.remove('hidden');

      dd.querySelectorAll('.autocomplete-item').forEach(item => {
        item.addEventListener('mousedown', (ev) => {
          ev.preventDefault();
          insertR7Autocomplete(input, item.dataset.value);
          dd.classList.add('hidden');
        });
      });
    }, 150);

    input.addEventListener('input', debouncedInlineAutocomplete);
  });

  table.querySelectorAll('.r7-cell').forEach(cell => {
    cell.addEventListener('click', (e) => {
      if (e.target && e.target.classList && e.target.classList.contains('autocomplete-item')) return;
      if (e.target && e.target.closest && e.target.closest('.r7-filter-input')) return;
      const input = cell.querySelector('.r7-filter-input');
      if (!input) return;
      input.focus();
      input.select();
    });
  });

  function insertR7Autocomplete(input, value) {
    const val = input.value;
    const pos = input.selectionStart;
    const before = val.substring(0, pos);
    const tokenMatch = before.match(/([A-Za-z_][A-Za-z0-9_]*)$/);
    if (!tokenMatch) return;
    const start = pos - tokenMatch[1].length;
    input.value = val.substring(0, start) + value + val.substring(pos);
    const newPos = start + value.length;
    input.setSelectionRange(newPos, newPos);
    input.focus();
  }

  // Helper: recalculate summary cards from current sheet statuses in the DOM
  function updateSummaryCounts() {
    const allRows = getMatrixRows(table);
    const counts = getSummaryCountsFromRows(allRows);
    const activeFilter = window._matrixStatusFilter || 'all';
    const summaryEl = document.getElementById('summary-cards');
    renderSummaryCards(summaryEl, counts, activeFilter);
    bindSummaryFilters(summaryEl, table);
    applyMatrixStatusFilter(table, activeFilter);
  }

  // Fail detail section below the table
  const detailSection = document.createElement('div');
  detailSection.className = 'fail-details-section fade-in';
  let hasAnyFails = false;

  RULE_DEFS.forEach(rd => {
    // Skip R3 from on-screen fail details (still shows in Excel export)
    if (rd.id === 2) return;

    const failEntries = [];
    matrix.forEach(row => {
      const cell = row.cells.find(c => c.ruleId === rd.id);
      if (cell && (cell.status === 'fail' || cell.status === 'warning')) {
        const fails = (cell.details || []).filter(d => d.status === 'fail' || d.status === 'warning');
        if (fails.length > 0) failEntries.push({ sheetName: row.sheetName, fails });
      }
    });

    if (failEntries.length === 0) return;
    hasAnyFails = true;

    let html = `<div class="fail-block"><h4>${rd.icon} R${rd.id}: ${rd.name}</h4>`;
    failEntries.forEach(({ sheetName, fails }) => {
      html += `<div class="fail-sheet-name">📄 ${sheetName}</div><ul class="fail-list">`;
      fails.slice(0, 30).forEach(d => {
        const cls = d.status === 'warning' ? 'fail-item warn-item' : 'fail-item';
        const msg = formatDetailThai(rd.id, d) || (d && d.issue ? String(d.issue) : '');
        html += `<li class="${cls}">${escapeHtml(msg)}</li>`;
      });
      if (fails.length > 30) html += `<li class="fail-item" style="opacity:0.5">...อีก ${fails.length - 30} รายการ</li>`;
      html += '</ul></div>';
    });
    html += '</div>';
    detailSection.innerHTML += html;
  });

  if (hasAnyFails) {
    detailSection.insertAdjacentHTML('afterbegin', '<h3 class="detail-heading">📋 รายละเอียดที่ไม่ผ่าน</h3>');
    container.appendChild(detailSection);
  }

  document.getElementById('results-section').classList.remove('hidden');
}

// Sticky header fallback for browsers/layouts where native table sticky is unreliable.
// Clones matrix header and pins it while the matrix is in view.
function setupFloatingMatrixHeader(matrixWrapEl) {
  if (!matrixWrapEl) return;
  const tableEl = matrixWrapEl.querySelector('.matrix-table');
  const theadEl = tableEl ? tableEl.querySelector('thead') : null;
  if (!tableEl || !theadEl) return;

  if (window._cleanupFloatingMatrixHeader) {
    window._cleanupFloatingMatrixHeader();
    window._cleanupFloatingMatrixHeader = null;
  }

  const host = document.createElement('div');
  host.className = 'matrix-floating-header';
  host.innerHTML = '<table class="matrix-table matrix-table-floating"></table>';
  const floatingTable = host.querySelector('table');
  floatingTable.appendChild(theadEl.cloneNode(true));
  document.body.appendChild(host);

  function getFloatingTop() {
    const dashboard = document.getElementById('results-dashboard');
    if (!dashboard) return 4;
    const rect = dashboard.getBoundingClientRect();
    if (rect.top <= 10 && rect.bottom > 0) return Math.max(4, rect.bottom + 2);
    return 4;
  }

  const syncLayout = () => {
    const rect = matrixWrapEl.getBoundingClientRect();
    const srcTh = tableEl.querySelectorAll('thead th');
    const dstTh = floatingTable.querySelectorAll('thead th');
    const top = getFloatingTop();

    host.style.left = `${Math.max(rect.left, 0)}px`;
    host.style.width = `${Math.max(rect.width, 0)}px`;
    host.style.top = `${top}px`;
    floatingTable.style.width = `${tableEl.getBoundingClientRect().width}px`;
    floatingTable.style.transform = `translateX(${-matrixWrapEl.scrollLeft}px)`;

    const count = Math.min(srcTh.length, dstTh.length);
    for (let i = 0; i < count; i++) {
      const w = srcTh[i].getBoundingClientRect().width;
      dstTh[i].style.width = `${w}px`;
      dstTh[i].style.minWidth = `${w}px`;
      dstTh[i].style.maxWidth = `${w}px`;
    }
  };

  const syncVisibility = () => {
    const wrapRect = matrixWrapEl.getBoundingClientRect();
    const headRect = theadEl.getBoundingClientRect();
    const top = getFloatingTop();
    const show = headRect.top <= top && wrapRect.bottom > top + headRect.height;
    host.classList.toggle('visible', show);
  };

  const onScroll = () => {
    syncLayout();
    syncVisibility();
  };
  const onResize = () => {
    syncLayout();
    syncVisibility();
  };

  window.addEventListener('scroll', onScroll, { passive: true });
  window.addEventListener('resize', onResize);
  matrixWrapEl.addEventListener('scroll', onScroll, { passive: true });

  syncLayout();
  syncVisibility();

  window._cleanupFloatingMatrixHeader = () => {
    window.removeEventListener('scroll', onScroll);
    window.removeEventListener('resize', onResize);
    matrixWrapEl.removeEventListener('scroll', onScroll);
    host.remove();
  };
}

/**
 * Build matrix: rows = sheets, cells = one per rule
 */
function buildMatrix(allResults) {
  const rows = [];
  allResults.forEach(sr => {
    const cells = RULE_DEFS.map(rd => {
      const rule = sr.rules.find(r => r.ruleId === rd.id);
      if (!rule) return { ruleId: rd.id, status: 'skip', summary: '-', details: [], failCount: 0 };
      const failCount = (rule.details || []).filter(d => d.status === 'fail').length;
      return { ruleId: rd.id, status: rule.status, summary: rule.summary, details: rule.details || [], failCount };
    });
    rows.push({ sheetName: sr.sheetName, fileType: sr.fileType || '', baseTotal: sr.baseTotal, cells });
  });
  return rows;
}

/* ═══════════════════════════════════════════════
   Export Report to Excel
   ═══════════════════════════════════════════════ */
function exportReport(allResults) {
  const fileName = window._fileName || 'unknown';
  const matrix = buildMatrix(allResults);
  const wb = XLSX.utils.book_new();

  // ─── Sheet 1: Summary Matrix ───
  const summaryData = [];
  // Header row
  const headerRow = ['Sheet', 'Type'];
  RULE_DEFS.forEach(rd => headerRow.push(`R${rd.id}: ${rd.name}`));
  summaryData.push(headerRow);

  // Data rows
  matrix.forEach(row => {
    const dataRow = [row.sheetName, row.fileType];
    row.cells.forEach(cell => {
      if (cell.status === 'pass') dataRow.push('✅ PASS');
      else if (cell.status === 'fail') dataRow.push(`❌ FAIL (${cell.failCount})`);
      else if (cell.status === 'warning') dataRow.push('⚠️ WARN');
      else dataRow.push('⏭️ SKIP');
    });
    summaryData.push(dataRow);
  });

  const ws1 = XLSX.utils.aoa_to_sheet(summaryData);
  // Set column widths
  ws1['!cols'] = [{ wch: 20 }, { wch: 6 }];
  RULE_DEFS.forEach(() => ws1['!cols'].push({ wch: 22 }));

  // Colorize status cells to mirror on-screen matrix feel.
  const borderAll = {
    top: { style: 'thin', color: { rgb: 'D5DCE6' } },
    bottom: { style: 'thin', color: { rgb: 'D5DCE6' } },
    left: { style: 'thin', color: { rgb: 'D5DCE6' } },
    right: { style: 'thin', color: { rgb: 'D5DCE6' } }
  };
  const headerStyle = {
    font: { bold: true, color: { rgb: '1F2937' } },
    fill: { patternType: 'solid', fgColor: { rgb: 'D9EAF7' } },
    border: borderAll
  };
  const passStyle = {
    font: { color: { rgb: '0B7A2B' }, bold: true },
    fill: { patternType: 'solid', fgColor: { rgb: 'E7F8EC' } },
    border: borderAll
  };
  const failStyle = {
    font: { color: { rgb: 'CC2B2B' }, bold: true },
    fill: { patternType: 'solid', fgColor: { rgb: 'FDECEC' } },
    border: borderAll
  };
  const warnStyle = {
    font: { color: { rgb: 'B55A00' }, bold: true },
    fill: { patternType: 'solid', fgColor: { rgb: 'FFF4E5' } },
    border: borderAll
  };
  const skipStyle = {
    font: { color: { rgb: '6B7280' } },
    fill: { patternType: 'solid', fgColor: { rgb: 'F4F5F7' } },
    border: borderAll
  };
  const plainCellStyle = { border: borderAll };

  // Header style
  for (let c = 0; c < headerRow.length; c++) {
    const addr = XLSX.utils.encode_cell({ r: 0, c });
    if (ws1[addr]) ws1[addr].s = headerStyle;
  }

  // Sheet / Type columns border
  for (let r = 1; r <= matrix.length; r++) {
    const addrA = XLSX.utils.encode_cell({ r, c: 0 });
    const addrB = XLSX.utils.encode_cell({ r, c: 1 });
    if (ws1[addrA]) ws1[addrA].s = plainCellStyle;
    if (ws1[addrB]) ws1[addrB].s = plainCellStyle;
  }

  for (let r = 0; r < matrix.length; r++) {
    const row = matrix[r];
    row.cells.forEach((cell, cIdx) => {
      const addr = XLSX.utils.encode_cell({ r: r + 1, c: cIdx + 2 }); // +1 skip header, +2 skip Sheet/Type
      if (!ws1[addr]) return;
      if (cell.status === 'pass') ws1[addr].s = passStyle;
      else if (cell.status === 'fail') ws1[addr].s = failStyle;
      else if (cell.status === 'warning') ws1[addr].s = warnStyle;
      else ws1[addr].s = skipStyle;
    });
  }
  XLSX.utils.book_append_sheet(wb, ws1, 'Summary');

  // ─── Sheet 2: Fail Details ───
  const detailData = [['Rule', 'Sheet', 'Status', 'Detail']];

  RULE_DEFS.forEach(rd => {
    matrix.forEach(row => {
      const cell = row.cells.find(c => c.ruleId === rd.id);
      if (!cell) return;
      // Keep export behavior consistent with on-screen matrix:
      // if a rule cell is PASS, do not export warning-only detail rows.
      if (cell.status !== 'fail' && cell.status !== 'warning') return;
      const fails = (cell.details || []).filter(d => d.status === 'fail' || d.status === 'warning');
      if (fails.length === 0 && cell.status !== 'fail') return;

      if (fails.length === 0) {
        detailData.push([`R${rd.id}: ${rd.name}`, row.sheetName, cell.status.toUpperCase(), String(cell.summary || '')]);
      } else {
        fails.forEach(d => {
          const msg = formatDetailThai(rd.id, d) || (d && d.issue ? String(d.issue) : '');
          detailData.push([`R${rd.id}: ${rd.name}`, row.sheetName, d.status.toUpperCase(), msg]);
        });
      }
    });
  });

  const ws2 = XLSX.utils.aoa_to_sheet(detailData);
  ws2['!cols'] = [{ wch: 28 }, { wch: 16 }, { wch: 8 }, { wch: 80 }];
  XLSX.utils.book_append_sheet(wb, ws2, 'Details');

  // Download
  const outName = `Checkbase_Report_${fileName.replace(/\.[^/.]+$/, '')}.xlsx`;
  XLSX.writeFile(wb, outName, { cellStyles: true });
}

/* ═══════════════════════════════════════════════
   R7 Settings Export/Import
   ═══════════════════════════════════════════════ */
function exportR7Settings() {
  const tolerance = document.getElementById('cfg-tolerance').value;

  // Get current filter conditions
  const filterText = document.getElementById('cfg-filters').value.trim();
  const existingConditions = new Map();

  if (filterText) {
    filterText.split('\n').forEach(line => {
      const colonIdx = line.indexOf(':');
      if (colonIdx > 0) {
        const sheet = line.substring(0, colonIdx).trim();
        const condition = line.substring(colonIdx + 1).trim();
        existingConditions.set(sheet, condition);
      }
    });
  }

  // Find all sheets with R7 failures from last results
  const sheetsWithR7Issues = [];
  if (window._lastResults && window._lastResults.length > 0) {
    window._lastResults.forEach(sr => {
      const r7Rule = sr.rules.find(r => r.ruleId === 2);
      if (r7Rule && (r7Rule.status === 'fail' || r7Rule.status === 'warning')) {
        sheetsWithR7Issues.push({
          sheetName: sr.sheetName,
          baseTotal: sr.baseTotal,
          hasCondition: existingConditions.has(sr.sheetName),
          condition: existingConditions.get(sr.sheetName) || ''
        });
      }
    });
  }

  if (sheetsWithR7Issues.length === 0 && existingConditions.size === 0) {
    showToast('ไม่พบข้อมูล R7 ให้บันทึก', 'warning');
    return;
  }

  // Add any sheets with conditions that might not be in results (edge case)
  existingConditions.forEach((condition, sheet) => {
    if (!sheetsWithR7Issues.find(s => s.sheetName === sheet)) {
      sheetsWithR7Issues.push({
        sheetName: sheet,
        baseTotal: '-',
        hasCondition: true,
        condition: condition
      });
    }
  });

  // Sort: sheets without conditions first, then with conditions (maintain original order within each group)
  sheetsWithR7Issues.sort((a, b) => {
    if (a.hasCondition !== b.hasCondition) return a.hasCondition ? 1 : -1;
    // Maintain original sheet order (from _lastResults index)
    const idxA = window._lastResults ? window._lastResults.findIndex(r => r.sheetName === a.sheetName) : -1;
    const idxB = window._lastResults ? window._lastResults.findIndex(r => r.sheetName === b.sheetName) : -1;
    if (idxA !== -1 && idxB !== -1) return idxA - idxB;
    return a.sheetName.localeCompare(b.sheetName);
  });

  const wb = XLSX.utils.book_new();

  // Build data: Sheet, Current Base, Needs Filter, Condition, Tolerance
  const data = [['Sheet', 'Current Base', 'Status', 'Condition (ใส่เงื่อนไขที่นี่)', 'Tolerance']];

  sheetsWithR7Issues.forEach(item => {
    const status = item.hasCondition ? '✅ มีเงื่อนไขแล้ว' : '❌ ต้องใส่เงื่อนไข';
    data.push([
      item.sheetName,
      item.baseTotal,
      status,
      item.condition,
      tolerance
    ]);
  });

  const ws = XLSX.utils.aoa_to_sheet(data);
  ws['!cols'] = [
    { wch: 15 },  // Sheet
    { wch: 12 },  // Current Base
    { wch: 18 },  // Status
    { wch: 35 },  // Condition
    { wch: 10 }   // Tolerance
  ];
  XLSX.utils.book_append_sheet(wb, ws, 'R7_Settings');

  // Add Rawdata Variables sheet if available
  if (window._rawdata && window._rawdata.headers && window._rawdata.headers.length > 0) {
    const varData = [['Column Name', 'Example Value']];
    const sampleRow = window._rawdata.rows[0] || {};

    window._rawdata.headers.forEach(col => {
      const example = sampleRow[col] !== undefined ? String(sampleRow[col]) : '';
      varData.push([col, example]);
    });

    const varWs = XLSX.utils.aoa_to_sheet(varData);
    varWs['!cols'] = [{ wch: 20 }, { wch: 30 }];
    XLSX.utils.book_append_sheet(wb, varWs, 'Rawdata_Columns');
  }

  const timestamp = new Date().toISOString().slice(0, 19).replace(/:/g, '-');
  XLSX.writeFile(wb, `R7_Settings_${timestamp}.xlsx`);
  showToast(`บันทึกเงื่อนไข R7: ${sheetsWithR7Issues.length} sheets`, 'success');
}

function normalizeSheetKey(name) {
  return String(name || '').trim().replace(/[^a-z0-9]/gi, '').toLowerCase();
}

function normalizeSheetIdKey(name) {
  return String(name || '').trim().replace(/\s+/g, '').toLowerCase();
}

function sheetNameAliases(name) {
  const raw = String(name || '').trim();
  const aliases = new Set([normalizeSheetIdKey(raw)]);
  if (/^n/i.test(raw)) aliases.add(normalizeSheetIdKey(raw.replace(/^n/i, '')));
  aliases.add(normalizeSheetIdKey(`N${raw}`));
  return aliases;
}

function findParsedSheetName(targetName) {
  const targetAliases = sheetNameAliases(targetName);
  const sheets = window._parsedSheets || [];
  const exact = sheets.find(s => {
    const aliases = sheetNameAliases(s.sheetName);
    return [...targetAliases].some(a => aliases.has(a));
  });
  if (exact) return exact.sheetName;
  return String(targetName || '').trim().toUpperCase();
}

function normalizeSyntaxCondition(condition, targetName = '') {
  const targetKey = normalizeSheetKey(targetName);
  const normalized = String(condition || '')
    .replace(/\bAND\b/gi, '&')
    .replace(/\bOR\b/gi, '|')
    .replace(/\s+/g, ' ')
    .trim();

  if (!targetKey || !normalized.includes('&')) return normalized;

  // In Quantum-style syntax, ELIST(..., s14c) often carries a self-route
  // marker like "s14c=ROFF". For Base checking, the usable entry condition
  // is the remaining gate, e.g. "S14>=8 & S14<=9".
  const parts = normalized.split('&').map(p => p.trim()).filter(Boolean);
  const kept = parts.filter(part => {
    const m = part.match(/^([A-Za-z][A-Za-z0-9_]*)\s*=\s*['"]?ROFF['"]?$/i);
    return !(m && normalizeSheetKey(m[1]) === targetKey);
  });

  return kept.length > 0 ? kept.join(' & ') : normalized;
}

function normalizeSimpleSyntaxCondition(condition) {
  return String(condition || '')
    .replace(/\bAND\b/gi, '&')
    .replace(/\bOR\b/gi, '|')
    .replace(/\s+/g, ' ')
    .trim();
}

function splitElistArgs(argsText) {
  const args = [];
  let cur = '';
  let quote = null;
  for (let i = 0; i < argsText.length; i++) {
    const ch = argsText[i];
    if ((ch === '\'' || ch === '"') && argsText[i - 1] !== '\\') {
      quote = quote === ch ? null : (quote || ch);
      cur += ch;
      continue;
    }
    if (ch === ',' && !quote) {
      args.push(cur.trim());
      cur = '';
      continue;
    }
    cur += ch;
  }
  if (cur.trim()) args.push(cur.trim());
  return args;
}

function extractFiltersFromSyntaxText(text) {
  const filters = [];
  const src = String(text || '').replace(/\r?\n/g, ' ');
  const re = /\bIF\s+(.+?)\s+THEN\s+ELIST\s*\((.+?)\)\s*FI\b/gi;
  let m;
  while ((m = re.exec(src))) {
    const args = splitElistArgs(m[2]).map(a => a.replace(/^['"]|['"]$/g, '').trim()).filter(Boolean);
    const target = args.length ? args[args.length - 1] : '';
    const condition = normalizeSyntaxCondition(m[1], target);
    if (!target || !condition) continue;
    filters.push({
      sheet: findParsedSheetName(target),
      condition,
      source: m[0]
    });
  }
  return filters;
}

function extractFiltersFromSimpleSyntaxSheet(rows) {
  if (!rows || rows.length < 2) return [];
  let headerRowIdx = -1;
  let itemIdx = -1;
  let syntaxIdx = -1;

  for (let r = 0; r < Math.min(rows.length, 20); r++) {
    const header = (rows[r] || []).map(h => String(h || '').trim().toLowerCase());
    itemIdx = header.findIndex(h => /^(item\s*id|sheet|question|qid|ข้อ)$/i.test(h));
    syntaxIdx = header.findIndex(h => /^(syntax|condition|filter|เงื่อนไข)$/i.test(h));
    if (itemIdx >= 0 && syntaxIdx >= 0) {
      headerRowIdx = r;
      break;
    }
  }

  if (headerRowIdx < 0) return [];

  const filters = [];
  const seen = new Set();
  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const row = rows[i] || [];
    const target = String(row[itemIdx] || '').trim();
    const condition = normalizeSimpleSyntaxCondition(row[syntaxIdx]);
    if (!target || !condition) continue;
    seen.add(`${normalizeSheetKey(target)}|${condition.toLowerCase()}`);
    filters.push({
      sheet: findParsedSheetName(target),
      condition,
      source: condition
    });
  }

  // Fallback: some Syntax workbooks have filters outside the detected table,
  // or rows copied without a clean header. Read first two columns when they
  // look like "Item ID | Syntax".
  for (let i = 0; i < rows.length; i++) {
    if (i === headerRowIdx) continue;
    const row = rows[i] || [];
    const target = String(row[0] || '').trim();
    const condition = normalizeSimpleSyntaxCondition(row[1]);
    if (!target || !condition) continue;
    if (!/^[A-Za-z][A-Za-z0-9_]*(?:\([^)]+\)|Z\d+)?$/i.test(target)) continue;
    if (!/[=<>^]|MFT\s*\(/i.test(condition)) continue;
    const key = `${normalizeSheetKey(target)}|${condition.toLowerCase()}`;
    if (seen.has(key)) continue;
    seen.add(key);
    filters.push({
      sheet: findParsedSheetName(target),
      condition,
      source: condition
    });
  }
  return filters;
}

function importSyntaxWorkbookFilters(wb) {
  const found = [];
  wb.SheetNames.forEach(sheetName => {
    const ws = wb.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    found.push(...extractFiltersFromSimpleSyntaxSheet(rows));
    rows.forEach(row => {
      row.forEach(cell => {
        const text = String(cell || '');
        if (!/\bIF\b/i.test(text) || !/\bELIST\b/i.test(text)) return;
        found.push(...extractFiltersFromSyntaxText(text));
      });
    });
  });

  if (found.length === 0) {
    showToast('ไม่พบ Syntax รูปแบบ IF ... THEN ELIST(...) FI ในไฟล์', 'warning');
    return false;
  }

  const filterMap = new Map();
  found.forEach(item => {
    if (!item.sheet || !item.condition) return;
    if (filterMap.has(item.sheet)) {
      filterMap.set(item.sheet, `(${filterMap.get(item.sheet)}) | (${item.condition})`);
    } else {
      filterMap.set(item.sheet, item.condition);
    }
  });

  const filters = [...filterMap.entries()].map(([sheet, condition]) => `${sheet}: ${condition}`);
  document.getElementById('cfg-filters').value = filters.join('\n');
  showToast(`โหลด Syntax สำเร็จ ${filters.length} เงื่อนไข`, 'success');
  if (!window._rawdata || !window._rawdata.rows) {
    showToast('แนะนำให้โหลด Rawdata ด้วย เพื่อคำนวณ Base จาก Syntax ได้แม่นยำ', 'warning', 7000);
  }

  if (typeof runValidation === 'function') {
    runValidation();
  } else if (window.runValidation) {
    window.runValidation();
  }

  return true;
}

function importR7Settings(file) {
  if (!file) return;

  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const wb = XLSX.read(e.target.result, { type: 'array' });
      const ws = wb.Sheets['R7_Settings'];

      if (!ws) {
        if (importSyntaxWorkbookFilters(wb)) return;
        showToast('ไม่พบ sheet R7_Settings ในไฟล์', 'error');
        return;
      }

      const data = XLSX.utils.sheet_to_json(ws, { header: 1 });
      if (data.length < 2) {
        showToast('ไฟล์ว่างเปล่าหรือไม่มีข้อมูล', 'warning');
        return;
      }

      // Build filter text from data
      const filters = [];
      let tolerance = '1';
      const validationResults = [];

      for (let i = 1; i < data.length; i++) {
        const row = data[i];
        // Column structure: A=Sheet, B=Current Base, C=Status, D=Condition, E=Tolerance
        if (row.length >= 4) {
          const sheet = row[0];
          const condition = row[3]; // Column D - Condition
          if (sheet && condition && String(condition).trim()) {
            const condStr = String(condition).trim();
            filters.push(`${sheet}: ${condStr}`);

            // Validate condition if rawdata available
            if (window._rawdata && window._rawdata.headers) {
              try {
                const tokens = tokenize(condStr);
                const ast = parseExpr(tokens);
                const result = calcExpectedBaseFromRawdata(ast, window._rawdata);

                if (result.calculable) {
                  validationResults.push({
                    sheet: sheet,
                    condition: condStr,
                    status: 'success',
                    frequency: result.base,
                    message: `Frequency: ${result.base} (จาก ${window._rawdata.rows.length} แถว)`
                  });
                } else {
                  validationResults.push({
                    sheet: sheet,
                    condition: condStr,
                    status: 'warning',
                    message: result.desc || 'ไม่สามารถคำนวณได้'
                  });
                }
              } catch (err) {
                validationResults.push({
                  sheet: sheet,
                  condition: condStr,
                  status: 'error',
                  message: `Syntax error: ${err.message}`
                });
              }
            }
          }
          if (row[4] && i === 1) {
            tolerance = String(row[4]); // Column E - Tolerance
          }
        }
      }

      // Show validation results in modal
      showR7ImportModal(validationResults, filters.length);

      // Always update R7 cells when loading settings (no need to wait for validation)
      console.log('Import R7: Always updating R7 cells, filters count', filters.length);
      console.log('Import R7: validationResults count', validationResults.length);

      // First update from validation results (with frequency)
      validationResults.forEach(result => {
        console.log('Import R7: updating from validation result', result.sheet, result.condition, result.frequency);
        if (result.status === 'success' && result.frequency !== undefined) {
          updateR7CellFrequency(result.sheet, result.condition, result.frequency);
        }
      });

      // Then update any remaining cells from filters (without rawdata validation) - just input values
      filters.forEach(filterLine => {
        console.log('Import R7: processing filter line', filterLine);
        const colonIdx = filterLine.indexOf(':');
        if (colonIdx > 0) {
          const sheet = filterLine.substring(0, colonIdx).trim();
          const condition = filterLine.substring(colonIdx + 1).trim();
          console.log('Import R7: sheet', sheet, 'condition', condition);

          // Only update if not already updated from validation results
          if (!validationResults.find(r => r.sheet === sheet)) {
            console.log('Import R7: calling updateR7CellFrequency for', sheet);
            updateR7CellFrequency(sheet, condition, null); // null = input only
          }
        }
      });

      // Apply to UI
      document.getElementById('cfg-filters').value = filters.join('\n');
      document.getElementById('cfg-tolerance').value = tolerance;

      // Always re-run validation to update the matrix display
      console.log('Import R7: Re-running validation to update matrix');

      // Store filters for use after validation
      window._pendingR7Filters = filters;

      if (typeof runValidation === 'function') {
        runValidation();
      } else if (window.runValidation) {
        window.runValidation();
      }

      // After validation completes, update R7 cells with calculated frequencies
      setTimeout(() => {
        console.log('Import R7: Applying frequencies after validation (delayed)');
        console.log('Import R7: parsedSheets available?', !!window._parsedSheets, 'count:', window._parsedSheets?.length);
        console.log('Import R7: rawdata available?', !!window._rawdata);

        const pendingFilters = window._pendingR7Filters || [];
        console.log('Import R7: pending filters count', pendingFilters.length);

        pendingFilters.forEach(filterLine => {
          const colonIdx = filterLine.indexOf(':');
          if (colonIdx > 0) {
            const sheet = filterLine.substring(0, colonIdx).trim();
            const condition = filterLine.substring(colonIdx + 1).trim();

            console.log('Import R7: Calculating frequency for', sheet, 'condition:', condition);

            // Calculate frequency for this condition
            try {
              const tokens = tokenize(condition);
              const ast = parseExpr(tokens);
              const rawdata = window._rawdata || null;

              console.log('Import R7: tokens:', tokens, 'ast:', ast);

              const result = rawdata
                ? calcExpectedBaseFromRawdata(ast, rawdata)
                : calcExpectedBase(ast, window._parsedSheets || []);

              console.log('Import R7: calculation result:', result);

              if (result.calculable) {
                console.log('Import R7: SUCCESS - Applying frequency', sheet, result.base);
                updateR7CellFrequency(sheet, condition, result.base);
              } else {
                console.log('Import R7: NOT calculable for', sheet, result.desc);
              }
            } catch (e) {
              console.log('Import R7: ERROR calculating frequency for', sheet, e.message);
            }
          }
        });

        window._pendingR7Filters = null;
      }, 1000);
    } catch (err) {
      console.error('Import R7 settings error:', err);
      showToast('Error อ่านไฟล์: ' + err.message, 'error');
    }
  };
  reader.readAsArrayBuffer(file);
}

/* ═══════════════════════════════════════════════
   Modal Dialog Functions
   ═══════════════════════════════════════════════ */
function showModal(title, htmlContent) {
  const modal = document.getElementById('modal-overlay');
  const modalTitle = document.getElementById('modal-title');
  const modalBody = document.getElementById('modal-body');
  const btnOk = document.getElementById('modal-ok');
  const btnCancel = document.getElementById('modal-cancel');

  modalTitle.textContent = title;
  modalBody.innerHTML = htmlContent;
  btnOk.textContent = 'ตกลง';
  btnCancel.classList.add('hidden');
  modal.classList.remove('hidden');

  // Close handlers
  const closeModal = () => modal.classList.add('hidden');
  document.getElementById('modal-close').onclick = closeModal;
  btnOk.onclick = closeModal;
  btnCancel.onclick = closeModal;
  modal.onclick = (e) => { if (e.target === modal) closeModal(); };
}

function showConfirmModal(title, message, onConfirm) {
  const modal = document.getElementById('modal-overlay');
  const modalTitle = document.getElementById('modal-title');
  const modalBody = document.getElementById('modal-body');
  const btnOk = document.getElementById('modal-ok');
  const btnCancel = document.getElementById('modal-cancel');
  const btnClose = document.getElementById('modal-close');

  modalTitle.textContent = title;
  modalBody.innerHTML = `
    <div class="confirm-message-wrap">
      <div class="confirm-icon" aria-hidden="true">🗑️</div>
      <p class="confirm-message">${escapeHtml(message)}</p>
    </div>
  `;
  btnOk.textContent = 'ยืนยัน';
  btnCancel.textContent = 'ยกเลิก';
  btnCancel.classList.remove('hidden');
  modal.classList.remove('hidden');

  const closeModal = () => {
    modal.classList.add('hidden');
    btnOk.onclick = null;
    btnCancel.onclick = null;
    btnClose.onclick = null;
    modal.onclick = null;
  };

  btnOk.onclick = () => {
    closeModal();
    if (typeof onConfirm === 'function') onConfirm();
  };
  btnCancel.onclick = closeModal;
  btnClose.onclick = closeModal;
  modal.onclick = (e) => { if (e.target === modal) closeModal(); };
}

function showR7ImportModal(results, totalCount) {
  const errors = results.filter(r => r.status === 'error');
  const successes = results.filter(r => r.status === 'success');
  const warnings = results.filter(r => r.status === 'warning');

  let html = `<div class="modal-summary">
    <strong>โหลดเงื่อนไข R7: ${totalCount} รายการ</strong><br>
    <span style="color: var(--success)">✅ สำเร็จ: ${successes.length}</span> | 
    <span style="color: var(--error)">❌ ผิดพลาด: ${errors.length}</span> | 
    <span style="color: var(--warning)">⚠️ เตือน: ${warnings.length}</span>
  </div>`;

  // Error items
  errors.forEach(err => {
    html += `<div class="modal-result-item error">
      <span class="modal-result-icon">❌</span>
      <div class="modal-result-content">
        <div class="modal-result-sheet">${err.sheet}</div>
        <div>${err.message}</div>
      </div>
    </div>`;
  });

  // Warning items
  warnings.forEach(w => {
    html += `<div class="modal-result-item warning">
      <span class="modal-result-icon">⚠️</span>
      <div class="modal-result-content">
        <div class="modal-result-sheet">${w.sheet}</div>
        <div>${w.message}</div>
      </div>
    </div>`;
  });

  // Success items with frequency
  successes.forEach(s => {
    html += `<div class="modal-result-item success">
      <span class="modal-result-icon">✅</span>
      <div class="modal-result-content">
        <div class="modal-result-sheet">${s.sheet} <span class="modal-result-freq">(Frequency: ${s.frequency})</span></div>
        <div>${s.condition}</div>
      </div>
    </div>`;
  });

  showModal('ผลการโหลดเงื่อนไข R7', html);
}

function updateR7CellFrequency(sheetName, condition, frequency) {
  // Find the R7 cell for this sheet
  const cell = document.querySelector(`.r7-cell[data-sheet="${sheetName}"]`);
  console.log('updateR7CellFrequency called for', sheetName, 'cell found?', !!cell, 'condition', condition, 'frequency', frequency);
  if (!cell) {
    console.log('R7 cell not found for sheet:', sheetName);
    return;
  }

  const resultEl = cell.querySelector('.r7-result');
  const statusEl = cell.querySelector('.r7-status');
  const inputEl = cell.querySelector('.r7-filter-input');
  console.log('updateR7CellFrequency: resultEl?', !!resultEl, 'statusEl?', !!statusEl, 'inputEl?', !!inputEl);

  // Update input value
  if (inputEl && condition) {
    inputEl.value = condition;
    console.log('updateR7CellFrequency: input value set to', condition);
  }

  // If no frequency provided, just update input and exit
  if (frequency === null || frequency === undefined) {
    console.log('updateR7CellFrequency: no frequency, exiting after input update');
    return;
  }

  // Get actual base from parsed sheets
  const sh = (window._parsedSheets || []).find(s => s.sheetName === sheetName);
  const actualBase = sh && sh.totalItem ? (sh.totalItem.count || sh.totalItem.base || [])[0] : 0;
  const isMatch = Number(frequency) === Number(actualBase);
  const diff = Math.abs(Number(frequency) - Number(actualBase));

  // Show frequency comparison (expected vs actual)
  if (resultEl) {
    if (isMatch) {
      resultEl.innerHTML = `<span class="r7-pass">✅ Base=${frequency}${diff ? ` (ต่าง ${diff})` : ''}</span>`;
    } else {
      resultEl.innerHTML = `<span class="r7-fail">คาด ${frequency} ≠ ${actualBase}</span>`;
    }
    console.log('updateR7CellFrequency: result HTML updated');
  }
  if (statusEl) {
    statusEl.innerHTML = isMatch ? '✅' : '❌';
  }

  // Update cell class based on match
  cell.classList.remove('cell-fail', 'cell-warning', 'cell-pass');
  if (isMatch) {
    cell.classList.add('cell-pass');
  } else {
    cell.classList.add('cell-fail');
  }

  // Update summary counts
  const table = cell.closest('.matrix-wrap') || cell.closest('.matrix-table');
  if (table) {
    updateSummaryCountsFromTable(table);
  }
}

// Helper function to update summary counts from a specific table
function updateSummaryCountsFromTable(table) {
  const allRows = getMatrixRows(table);
  const counts = getSummaryCountsFromRows(allRows);
  const activeFilter = window._matrixStatusFilter || 'all';
  const summaryEl = document.getElementById('summary-cards');
  renderSummaryCards(summaryEl, counts, activeFilter);
  bindSummaryFilters(summaryEl, table);
  applyMatrixStatusFilter(table, activeFilter);
}

/* ═══════════════════════════════════════════════
   CheckBase 100% — Find columns where Base = 100
   ═══════════════════════════════════════════════ */
function checkBase100(sheets) {
  const results = [];
  const isClose = (a, b) => {
    const x = Number(a);
    const y = Number(b);
    if (!isFinite(x) || !isFinite(y)) return false;
    return Math.abs(x - y) < 0.000001;
  };

  for (const sheet of sheets) {
    const baseRow = sheet.totalItem;
    if (!baseRow) {
      results.push({ sheetName: sheet.sheetName, columns: [], headers: sheet.headers, rows: [], hitCells: new Set(), baseValues: [] });
      continue;
    }
    const baseValues = baseRow.count || baseRow.base || [];
    const rows = [];
    const hitCells = new Set();
    const highlighted = new Set();

    // Build display rows from parsed data (Count + % rows)
    const totalCountRowIdx = rows.length;
    if (baseRow.count) rows.push({ label: 'TOTAL', type: 'count', values: baseRow.count, isTotal: true });
    const totalPctRowIdx = rows.length;
    if (baseRow.pct) rows.push({ label: 'TOTAL (%)', type: 'pct', values: baseRow.pct, isTotal: true });

    for (const it of sheet.items) {
      if (it.isTotal) continue;
      if (it.count) rows.push({ label: it.name, type: 'count', values: it.count, isTotal: false });
      if (it.pct) rows.push({ label: '↳ %', type: 'pct', values: it.pct, isTotal: false });
    }

    // Detect columns/cells to highlight (item rows only, exclude TOTAL rows):
    // - Count equals Base of the same column
    // - Percent equals 100
    for (let hIdx = 0; hIdx < sheet.headers.length; hIdx++) {
      // Skip TOTAL column in Base100 counting/highlight summary
      if (hIdx === 0) continue;

      const baseVal = baseValues[hIdx];
      if (baseVal == null) continue;
      let colHit = false;

      for (let rIdx = 0; rIdx < rows.length; rIdx++) {
        const row = rows[rIdx];
        if (row.isTotal) continue;
        const val = row.values ? row.values[hIdx] : null;
        if (val == null) continue;

        if (row.type === 'count' && isClose(val, baseVal)) {
          hitCells.add(`${rIdx}:${hIdx}`);
          colHit = true;
        } else if (row.type === 'pct' && isClose(val, 100)) {
          hitCells.add(`${rIdx}:${hIdx}`);
          colHit = true;
        }
      }

      if (colHit) {
        highlighted.add(hIdx);
        // Highlight banner cells (TOTAL count / TOTAL %) for matched columns.
        if (baseRow.count && rows[totalCountRowIdx]) hitCells.add(`${totalCountRowIdx}:${hIdx}`);
        if (baseRow.pct && rows[totalPctRowIdx]) hitCells.add(`${totalPctRowIdx}:${hIdx}`);
      }
    }

    results.push({
      sheetName: sheet.sheetName,
      headers: sheet.headers,
      columns: [...highlighted],
      baseValues,
      rows,
      hitCells
    });
  }
  return results;
}

function renderBase100Results(results, container) {
  container.innerHTML = '';

  // Summary cards
  const totalSheets = results.length;
  const sheetsWithBase100 = results.filter(r => r.columns.length > 0).length;
  const totalCols = results.reduce((s, r) => s + r.columns.length, 0);

  let summaryHtml = `<div class="base100-summary">
    <div class="base100-summary-card total"><div class="big-num">${totalSheets}</div><div class="label">Sheets ทั้งหมด</div></div>
    <div class="base100-summary-card"><div class="big-num">${sheetsWithBase100}</div><div class="label">Sheets ที่มี Base 100%</div></div>
    <div class="base100-summary-card"><div class="big-num">${totalCols}</div><div class="label">Columns ที่เป็น 100%</div></div>
  </div>`;
  container.innerHTML += summaryHtml;

  // Per-sheet results
  for (const res of results) {
    const hasCols = res.columns.length > 0;
    const badgeCls = hasCols ? 'base100-badge-found' : 'base100-badge-none';
    const badgeText = hasCols ? `${res.columns.length} คอลัมน์เข้าเงื่อนไข` : 'ไม่พบคอลัมน์เข้าเงื่อนไข';
    const safeSheetName = escapeHtml(res.sheetName);

    let html = `<div class="base100-sheet fade-in">
      <div class="base100-sheet-header">
        <div class="base100-sheet-name">📄 ${safeSheetName}</div>
        <span class="base100-badge ${badgeCls}">${badgeText}</span>
      </div>`;

    if (res.headers.length > 0) {
      html += `<div class="matrix-wrap"><table class="base100-table"><thead><tr><th style="width:320px">รายการ</th>`;
      for (let i = 0; i < res.headers.length; i++) {
        const clsArr = [];
        if (i === 0) clsArr.push('total-col');
        if (res.columns.includes(i)) clsArr.push('col-highlight');
        const cls = clsArr.length ? ` class="${clsArr.join(' ')}"` : '';
        html += `<th${cls}>${res.headers[i].name || res.headers[i]}</th>`;
      }
      html += '</tr></thead><tbody>';

      (res.rows || []).forEach((row, rIdx) => {
        const rowLabel = escapeHtml(row.label || '—');
        const rowClasses = [];
        if (row.type === 'pct') rowClasses.push('row-pct');
        if (/^TOTAL/i.test(row.label || '')) rowClasses.push('row-total');
        if (row.type === 'count' && !/^TOTAL/i.test(row.label || '')) rowClasses.push('row-item');
        const rowCls = rowClasses.length ? ` class="${rowClasses.join(' ')}"` : '';
        html += `<tr${rowCls}><td style="font-weight:${row.type === 'count' ? 600 : 500}">${rowLabel}</td>`;
        for (let i = 0; i < res.headers.length; i++) {
          const val = row.values && row.values[i] != null ? row.values[i] : '—';
          const clsArr = [];
          if (i === 0) clsArr.push('total-col');
          if (res.hitCells && res.hitCells.has(`${rIdx}:${i}`)) clsArr.push('cell-highlight');
          const cls = clsArr.length ? ` class="${clsArr.join(' ')}"` : '';
          html += `<td${cls}>${val}</td>`;
        }
        html += '</tr>';
      });

      html += '</tbody></table></div>';
    } else {
      html += `<div class="text-muted">ไม่พบหัวตารางในชีทนี้</div>`;
    }

    if (!hasCols) {
      html += `<div class="text-muted" style="margin-top:8px">หมายเหตุ: ระบบจะนับคอลัมน์ที่มีอย่างน้อยหนึ่งเซลล์เข้าเงื่อนไข (N=Base หรือ %=100)</div>`;
    }

    html += '</div>';
    container.innerHTML += html;
  }
}

/* helper retained for backward compatibility in this section */
function _legacyBase100Noop() {
  // no-op
}

function exportBase100HighlightedWorkbook() {
  const wb = window._base100Workbook;
  const sheets = window._base100Sheets || [];
  const fileName = window._base100FileName || 'Crosstab';
  if (!wb || sheets.length === 0) {
    showToast('ยังไม่มีไฟล์สำหรับส่งออก', 'warning');
    return;
  }

  const highlightFill = { patternType: 'solid', fgColor: { rgb: 'D9E8FB' } };
  const highlightCols = new Set();
  const isClose = (a, b) => Math.abs(Number(a) - Number(b)) < 0.000001;

  sheets.forEach(sheet => {
    const ws = wb.Sheets[sheet.sheetName];
    if (!ws) return;
    const headers = sheet.headers || [];
    const totalItem = sheet.totalItem;
    if (!totalItem || headers.length === 0) return;

    const baseValues = totalItem.count || totalItem.base || [];
    const sheetHitCols = new Set();

    const markCell = (rowNum, colIdx0) => {
      if (!rowNum || colIdx0 == null || colIdx0 < 0) return;
      const addr = XLSX.utils.encode_cell({ r: rowNum - 1, c: colIdx0 });
      if (!ws[addr]) return;
      ws[addr].s = ws[addr].s || {};
      ws[addr].s.fill = highlightFill;
    };

    // Highlight rows by condition (item rows only, exclude TOTAL rows):
    // 1) Count value == Base value of that column
    // 2) Percent value == 100
    headers.forEach((h, hIdx) => {
      if (hIdx === 0) return; // TOTAL column handled separately in UI
      const baseVal = baseValues[hIdx];
      const colIdx0 = h.colIdx;
      if (baseVal == null) return;

      for (const it of sheet.items) {
        if (it.isTotal) continue;
        const countRowNum = it.count && it.pct ? (it.rowNum - 1) : it.rowNum;
        const pctRowNum = it.pct ? it.rowNum : it.rowNum;
        const cVal = it.count ? it.count[hIdx] : null;
        const pVal = it.pct ? it.pct[hIdx] : null;

        const countMatch = cVal != null && baseVal != null && isClose(cVal, baseVal);
        const pctMatch = pVal != null && isClose(pVal, 100);
        if (countMatch) {
          markCell(countRowNum, colIdx0);
          sheetHitCols.add(hIdx);
        }
        if (pctMatch) {
          markCell(pctRowNum, colIdx0);
          sheetHitCols.add(hIdx);
        }
      }
    });

    // Banner highlight for matched columns:
    // - Header labels row (6)
    // - TOTAL count row (7)
    // - TOTAL percent row (8)
    for (const hIdx of sheetHitCols) {
      const h = headers[hIdx];
      if (!h) continue;
      markCell(6, h.colIdx);
      markCell(7, h.colIdx);
      markCell(8, h.colIdx);
      highlightCols.add(`${sheet.sheetName}:${h.colIdx}`);
    }
  });

  const outName = fileName;
  XLSX.writeFile(wb, outName, { cellStyles: true });
  showToast(`ส่งออกไฟล์พร้อมไฮไลต์แล้ว (${outName})`, 'success');
}

/* ═══════════════════════════════════════════════
   Application Init
   ═══════════════════════════════════════════════ */
document.addEventListener('DOMContentLoaded', () => {
  /* ─── DP Splash Animation ─── */
  const splash = document.getElementById('splash');
  const appShell = document.getElementById('app-shell');

  setTimeout(() => {
    splash.classList.add('out');
    setTimeout(() => {
      splash.style.display = 'none';
      appShell.classList.remove('hidden');
    }, 600);
  }, 1500);

  /* ─── Sidebar Toggle ─── */
  const sidebar = document.getElementById('sidebar');
  document.getElementById('btn-toggle-sidebar').addEventListener('click', () => {
    sidebar.classList.toggle('collapsed');
  });

  // Click outside sidebar to collapse
  document.querySelector('.main-content').addEventListener('click', () => {
    if (!sidebar.classList.contains('collapsed')) {
      sidebar.classList.add('collapsed');
    }
  });

  /* ─── Sidebar Navigation ─── */
  const navItems = document.querySelectorAll('.nav-item');
  const goToPage = (pageId) => {
    navItems.forEach(n => n.classList.remove('active'));
    const targetNav = document.querySelector(`[data-page="${pageId}"]`);
    if (targetNav) targetNav.classList.add('active');
    document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
    const targetPage = document.getElementById('page-' + pageId);
    if (targetPage) targetPage.classList.add('active');
    if (pageId === 'base100') refreshBase100Page();
  };

  navItems.forEach(item => {
    item.addEventListener('click', (e) => {
      e.preventDefault();
      goToPage(item.dataset.page);
    });
  });

  // Home landing CTA buttons
  document.querySelectorAll('.js-go-page').forEach(btn => {
    btn.addEventListener('click', (e) => {
      e.preventDefault();
      const pageId = btn.dataset.goPage;
      if (pageId) goToPage(pageId);
    });
  });

  // "Go to ตรวจ Table" button on Base100% prompt
  const goUploadBtn = document.querySelector('.btn-go-upload');
  if (goUploadBtn) {
    goUploadBtn.addEventListener('click', (e) => {
      e.preventDefault();
      goToPage('check-table');
    });
  }

  /* ─── Check Table Page (existing logic) ─── */
  const dropZone = document.getElementById('drop-zone');
  const fileInput = document.getElementById('file-input');
  let parsedSheets = [];
  window._parsedSheets = parsedSheets;
  window._rawdata = null;

  // ─── Front-page Rawdata Upload ───
  const rawdataDropMain = document.getElementById('rawdata-drop-main');
  const rawdataInputMain = document.getElementById('rawdata-input-main');

  rawdataDropMain.addEventListener('click', () => rawdataInputMain.click());
  rawdataDropMain.addEventListener('dragover', e => { e.preventDefault(); rawdataDropMain.classList.add('drag-over'); });
  rawdataDropMain.addEventListener('dragleave', () => rawdataDropMain.classList.remove('drag-over'));
  rawdataDropMain.addEventListener('drop', e => {
    e.preventDefault();
    rawdataDropMain.classList.remove('drag-over');
    if (e.dataTransfer.files.length) handleRawdataFile(e.dataTransfer.files[0]);
  });
  rawdataInputMain.addEventListener('change', () => { if (rawdataInputMain.files.length) handleRawdataFile(rawdataInputMain.files[0]); });

  function handleRawdataFile(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: 'array' });
        const rawdata = parseRawdata(wb);
        window._rawdata = rawdata;

        // Show status inside the rawdata drop zone
        const statusEl = document.getElementById('rawdata-main-status');
        document.getElementById('rawdata-main-name').textContent = file.name;
        document.getElementById('rawdata-main-meta').textContent = `${rawdata.rows.length} rows · ${rawdata.headers.length} columns`;
        statusEl.classList.remove('hidden');
        // Update variable chips if work-area is visible
        renderRawdataVarChips();
      } catch (err) {
        console.error('Rawdata parse error:', err);
        showToast('Error reading Rawdata: ' + err.message, 'error');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  // Render rule toggles with null check
  const ruleTogglesEl = document.getElementById('rule-toggles');
  if (ruleTogglesEl) renderRuleToggles();

  // File handling (Crosstab)
  dropZone.addEventListener('click', () => fileInput.click());
  dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('drag-over'); });
  dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
  dropZone.addEventListener('drop', e => {
    e.preventDefault();
    dropZone.classList.remove('drag-over');
    if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
  });
  fileInput.addEventListener('change', () => { if (fileInput.files.length) handleFile(fileInput.files[0]); });

  const clearCheckTableFile = () => {
    parsedSheets = [];
    window._parsedSheets = parsedSheets;
    window._rawdata = null;
    document.getElementById('work-area').classList.add('hidden');
    document.getElementById('results-section').classList.add('hidden');
    // Reset front-page rawdata UI
    document.getElementById('rawdata-main-status').classList.add('hidden');
    rawdataInputMain.value = '';
    document.getElementById('upload-section').classList.remove('hidden');
    fileInput.value = '';
    // Restore original drop-zone content
    dropZone.querySelector('.drop-zone-content').innerHTML = _origDropContent;
    dropZone.classList.remove('drop-zone-loaded');
    document.getElementById('btn-proceed').classList.add('hidden');
    // Reset rawdata vars (elements may not exist if removed from UI)
    const rawdataVarsEl = document.getElementById('rawdata-vars');
    const rawdataChipsEl = document.getElementById('rawdata-var-chips');
    if (rawdataVarsEl) rawdataVarsEl.classList.add('hidden');
    if (rawdataChipsEl) rawdataChipsEl.innerHTML = '';
    const exportBtn = document.getElementById('btn-export');
    if (exportBtn) exportBtn.classList.add('hidden');
    const guideTop = document.getElementById('rule-guide-top-anchor');
    if (guideTop) {
      guideTop.classList.add('hidden');
      guideTop.innerHTML = '';
    }
    // Clear R7 settings (filters and tolerance)
    document.getElementById('cfg-filters').value = '';
    document.getElementById('cfg-tolerance').value = '1';
    showToast('ล้างไฟล์ตรวจ Table เรียบร้อยแล้ว', 'success');
  };

  // Change/Clear file button (check-table header)
  document.getElementById('btn-checktable-clear').addEventListener('click', () => {
    showConfirmModal('ยืนยันการเคลียร์ไฟล์', 'ระบบจะล้างไฟล์ Crosstab ปัจจุบันและรีเซ็ตหน้าเพื่อตรวจใหม่', () => {
      clearCheckTableFile();
    });
  });

  // Validate button
  document.getElementById('btn-validate').addEventListener('click', () => runValidation());
  document.getElementById('btn-export').addEventListener('click', () => {
    if (window._lastResults) exportReport(window._lastResults);
  });

  // Save/Load R7 Settings
  document.getElementById('btn-save-r7').addEventListener('click', () => exportR7Settings());
  const openR7SettingsPicker = () => {
    const input = document.getElementById('r7-settings-input');
    input.value = '';
    input.click();
  };
  document.getElementById('btn-load-r7').addEventListener('click', () => {
    openR7SettingsPicker();
  });
  const btnLoadSyntaxResults = document.getElementById('btn-load-syntax-results');
  if (btnLoadSyntaxResults) {
    btnLoadSyntaxResults.addEventListener('click', () => {
      openR7SettingsPicker();
    });
  }
  document.getElementById('r7-settings-input').addEventListener('change', (e) => {
    if (e.target.files.length) {
      importR7Settings(e.target.files[0]);
      e.target.value = '';
    }
  });

  // Proceed button — move from upload to config (two-col layout)
  document.getElementById('btn-proceed').addEventListener('click', () => {
    document.getElementById('upload-section').classList.add('hidden');
    renderFileInfo(window._wb, parsedSheets);
  });

  // Save original drop-zone content for reset
  const _origDropContent = dropZone.querySelector('.drop-zone-content').innerHTML;

  function handleFile(file) {
    if (!file) return;
    window._fileName = file.name;
    showLoading(true);

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: 'array' });
        parsedSheets = parseWorkbook(wb);
        window._parsedSheets = parsedSheets;
        window._wb = wb;

        if (parsedSheets.length === 0) {
          showToast('ไม่พบ sheet ที่มีข้อมูล crosstab', 'warning');
          showLoading(false);
          return;
        }

        // Replace drop-zone content in-place (no layout shift)
        const types = [...new Set(parsedSheets.map(s => s.fileType))];
        const safeFileName = escapeHtml(file.name);
        dropZone.querySelector('.drop-zone-content').innerHTML = `
          <div class="loaded-icon">
            <svg width="44" height="44" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">
              <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
              <polyline points="14 2 14 8 20 8"/>
              <polyline points="9 15 12 12 15 15"/>
            </svg>
          </div>
          <h2 class="loaded-filename">${safeFileName}</h2>
          <p class="loaded-meta">${parsedSheets.length} sheets parsed</p>
          <span class="badge loaded-badge">${types.join(' / ')}</span>
        `;
        dropZone.classList.add('drop-zone-loaded');
        document.getElementById('btn-proceed').classList.remove('hidden');
        showLoading(false);
      } catch (err) {
        console.error(err);
        showToast('Error reading file: ' + err.message, 'error');
        showLoading(false);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function runValidation() {
    showLoading(true);

    // Read config
    const tolerance = parseFloat(document.getElementById('cfg-tolerance').value) || 1;
    const selSheets = [...document.getElementById('cfg-sheets').selectedOptions].map(o => o.value);
    const activeRules = [...document.querySelectorAll('#rule-toggles input:checked')].map(cb => parseInt(cb.dataset.rule));

    const sheetsToValidate = parsedSheets.filter(s => selSheets.includes(s.sheetName));
    const config = { tolerance, rules: activeRules };
    const filterText = document.getElementById('cfg-filters').value;
    const filterConditions = parseFilterConditions(filterText);

    setTimeout(() => {
      const results = validateAll(sheetsToValidate, config, filterConditions);
      renderResults(results);
      showLoading(false);
      document.getElementById('results-section').scrollIntoView({ behavior: 'smooth' });
    }, 300);
  }
  window.runValidation = runValidation;

  /* ─── CheckBase 100% Page (auto from shared data) ─── */
  function refreshBase100Page() {
    const sheets = window._base100Sheets;
    if (!sheets || sheets.length === 0) {
      document.getElementById('base100-upload').classList.remove('hidden');
      document.getElementById('base100-results').classList.add('hidden');
      return;
    }
    document.getElementById('base100-file-name').textContent = window._base100FileName || 'Crosstab';
    document.getElementById('base100-file-meta').textContent = `${sheets.length} sheets`;
    const results = checkBase100(sheets);
    const container = document.getElementById('base100-container');
    renderBase100Results(results, container);
    document.getElementById('base100-upload').classList.add('hidden');
    document.getElementById('base100-results').classList.remove('hidden');
  }

  // ─── CheckBase100% Independent Upload ───
  const base100DropZone = document.getElementById('base100-drop-zone');
  const base100FileInput = document.getElementById('base100-file-input');
  const btnBase100Clear = document.getElementById('btn-base100-clear');

  base100DropZone.addEventListener('click', () => base100FileInput.click());
  base100DropZone.addEventListener('dragover', e => { e.preventDefault(); base100DropZone.classList.add('drag-over'); });
  base100DropZone.addEventListener('dragleave', () => base100DropZone.classList.remove('drag-over'));
  base100DropZone.addEventListener('drop', e => {
    e.preventDefault();
    base100DropZone.classList.remove('drag-over');
    if (e.dataTransfer.files.length) handleBase100File(e.dataTransfer.files[0]);
  });
  base100FileInput.addEventListener('change', () => {
    if (base100FileInput.files.length) handleBase100File(base100FileInput.files[0]);
  });
  if (btnBase100Clear) {
    btnBase100Clear.addEventListener('click', () => {
      showConfirmModal('ยืนยันการเคลียร์ไฟล์', 'ระบบจะล้างไฟล์ที่โหลดอยู่และรีเซ็ตหน้าเพื่อเริ่มใหม่', () => {
        window._base100Sheets = [];
        window._base100FileName = '';
        window._base100Workbook = null;
        base100FileInput.value = '';
        const container = document.getElementById('base100-container');
        if (container) container.innerHTML = '';
        refreshBase100Page();
        showToast('ล้างไฟล์เรียบร้อยแล้ว', 'success');
      });
    });
  }

  function handleBase100File(file) {
    if (!file) return;
    showLoading(true);
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        // Keep as much original workbook formatting as possible for highlight export.
        const wb = XLSX.read(e.target.result, {
          type: 'array',
          cellStyles: true,
          cellNF: true,
          cellHTML: true,
          cellFormula: true
        });
        const sheets = parseWorkbook(wb);
        window._base100Sheets = sheets;
        window._base100FileName = file.name;
        window._base100Workbook = wb;
        refreshBase100Page();
        showLoading(false);
      } catch (err) {
        console.error(err);
        showToast('Error reading file: ' + err.message, 'error');
        showLoading(false);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  // ─── R7 Autocomplete from Rawdata Variables ───
  const filterTextarea = document.getElementById('cfg-filters');
  const autocompleteDropdown = document.getElementById('autocomplete-dropdown');
  let acIndex = -1;

  function getAutocompleteCandidates() {
    if (!window._rawdata || !window._rawdata.headers) return [];
    return window._rawdata.headers;
  }

  function getCurrentToken(text, cursorPos) {
    // Find the token being typed at cursor position
    const before = text.substring(0, cursorPos);
    const match = before.match(/([A-Za-z_][A-Za-z0-9_]*)$/);
    return match ? { token: match[1], start: cursorPos - match[1].length } : null;
  }

  // Debounced autocomplete handler
  const debouncedAutocomplete = debounce(() => {
    const candidates = getAutocompleteCandidates();
    if (candidates.length === 0) { autocompleteDropdown.classList.add('hidden'); return; }

    const cursorPos = filterTextarea.selectionStart;
    const tokenInfo = getCurrentToken(filterTextarea.value, cursorPos);
    if (!tokenInfo || tokenInfo.token.length < 1) { autocompleteDropdown.classList.add('hidden'); return; }

    const query = tokenInfo.token.toLowerCase();
    const matches = candidates.filter(c => c.toLowerCase().includes(query));
    if (matches.length === 0) { autocompleteDropdown.classList.add('hidden'); return; }

    acIndex = -1;
    autocompleteDropdown.innerHTML = matches.slice(0, 15).map((m, i) =>
      `<div class="autocomplete-item" data-value="${m}" data-idx="${i}">${m}</div>`
    ).join('');
    autocompleteDropdown.classList.remove('hidden');

    // Click to insert
    autocompleteDropdown.querySelectorAll('.autocomplete-item').forEach(item => {
      item.addEventListener('mousedown', (e) => {
        e.preventDefault();
        insertAutocomplete(item.dataset.value, tokenInfo);
      });
    });
  }, 150);

  filterTextarea.addEventListener('input', debouncedAutocomplete);

  filterTextarea.addEventListener('keydown', (e) => {
    if (autocompleteDropdown.classList.contains('hidden')) return;
    const items = autocompleteDropdown.querySelectorAll('.autocomplete-item');
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      acIndex = Math.min(acIndex + 1, items.length - 1);
      items.forEach((it, i) => it.classList.toggle('active', i === acIndex));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      acIndex = Math.max(acIndex - 1, 0);
      items.forEach((it, i) => it.classList.toggle('active', i === acIndex));
    } else if (e.key === 'Enter' && acIndex >= 0) {
      e.preventDefault();
      const cursorPos = filterTextarea.selectionStart;
      const tokenInfo = getCurrentToken(filterTextarea.value, cursorPos);
      if (tokenInfo) insertAutocomplete(items[acIndex].dataset.value, tokenInfo);
    } else if (e.key === 'Escape') {
      autocompleteDropdown.classList.add('hidden');
    }
  });

  filterTextarea.addEventListener('blur', () => {
    setTimeout(() => autocompleteDropdown.classList.add('hidden'), 150);
  });

  function insertAutocomplete(value, tokenInfo) {
    const text = filterTextarea.value;
    filterTextarea.value = text.substring(0, tokenInfo.start) + value + text.substring(filterTextarea.selectionStart);
    const newPos = tokenInfo.start + value.length;
    filterTextarea.setSelectionRange(newPos, newPos);
    filterTextarea.focus();
    autocompleteDropdown.classList.add('hidden');
  }

  // ─── Render Rawdata Variable Chips ───
  function renderRawdataVarChips() {
    const container = document.getElementById('rawdata-var-chips');
    const wrapper = document.getElementById('rawdata-vars');
    if (!container || !wrapper) return;
    if (!window._rawdata || !window._rawdata.headers || window._rawdata.headers.length === 0) {
      wrapper.classList.add('hidden');
      return;
    }
    container.innerHTML = window._rawdata.headers.map(h =>
      `<span class="var-chip" data-var="${h}">${h}</span>`
    ).join('');
    wrapper.classList.remove('hidden');

    // Click chip to insert into filter textarea
    container.querySelectorAll('.var-chip').forEach(chip => {
      chip.addEventListener('click', () => {
        const pos = filterTextarea.selectionStart;
        const text = filterTextarea.value;
        filterTextarea.value = text.substring(0, pos) + chip.dataset.var + text.substring(pos);
        const newPos = pos + chip.dataset.var.length;
        filterTextarea.setSelectionRange(newPos, newPos);
        filterTextarea.focus();
      });
    });
  }
  window._renderRawdataVarChips = renderRawdataVarChips;

  function showLoading(show) {
    const loadingEl = document.getElementById('loading');
    if (loadingEl) loadingEl.classList.toggle('hidden', !show);
  }
});




