import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { XMLParser, XMLBuilder } from 'fast-xml-parser';
import { writeFileAtomic, makeRevision, canonicalizePath, studioError } from './live-hub.mjs';

// Univer BooleanNumber: FALSE = 0, TRUE = 1
const BN_FALSE = 0;
const BN_TRUE = 1;
const MAX_EXCEL_ROWS = 1_048_576;
const MAX_EXCEL_COLUMNS = 16_384;
const THEME_KEYS = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
const OFFICE_COLORS = ['FFFFFF', '000000', 'EEECE1', '1F497D', '4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646', '0000FF', '800080'];
const themeParser = new XMLParser({ ignoreAttributes: false, removeNSPrefix: true, parseTagValue: false });

async function readTheme(zip) {
  const theme = zip.file('xl/theme/theme1.xml');
  if (theme) {
    try {
      const scheme = themeParser.parse(await theme.async('string')).theme?.themeElements?.clrScheme;
      return THEME_KEYS.map((key, i) =>
        scheme?.[key]?.srgbClr?.['@_val'] || scheme?.[key]?.sysClr?.['@_lastClr'] || OFFICE_COLORS[i]);
    } catch {
      // Use the Office palette for an unreadable theme part.
    }
  }
  return OFFICE_COLORS;
}

function argbToHex(argb) {
  if (!argb || typeof argb !== 'string') return null;
  const clean = argb.replace(/^#/, '');
  if (/^[0-9a-f]{8}$/i.test(clean)) return '#' + clean.slice(2).toUpperCase();
  if (/^[0-9a-f]{6}$/i.test(clean)) return '#' + clean.toUpperCase();
  return null;
}

function hexToArgb(hex) {
  if (!hex || typeof hex !== 'string') return undefined;
  const clean = hex.replace(/^#/, '').trim();
  if (/^[0-9a-f]{6}$/i.test(clean)) return 'FF' + clean.toUpperCase();
  if (/^[0-9a-f]{8}$/i.test(clean)) return clean.toUpperCase();
  return undefined;
}

function excelColorToHex(color, theme) {
  const hex = argbToHex(color?.argb || theme[color?.theme]);
  const tint = Math.max(-1, Math.min(1, Number(color?.tint) || 0));
  if (!hex || !tint) return hex;

  // Convert to HSL and change only luminance. Interpolate the RGB channels
  // around the new luminance using the original hue and saturation.
  const rgb = hex.slice(1).match(/../g).map((value) => parseInt(value, 16) / 255);
  const min = Math.min(...rgb);
  const max = Math.max(...rgb);
  const light = (min + max) / 2;
  const tinted = tint < 0 ? light * (1 + tint) : light + (1 - light) * tint;
  const chromaScale = max === min ? 0 : Math.min(tinted, 1 - tinted) / Math.min(light, 1 - light);
  return '#' + rgb.map((value) => {
    const channel = Math.round((tinted + (value - light) * chromaScale) * 255);
    return channel.toString(16).padStart(2, '0').toUpperCase();
  }).join('');
}

export function colIndexToLetter(col0) {
  let n = col0 + 1;
  let s = '';
  while (n > 0) {
    const mod = (n - 1) % 26;
    s = String.fromCharCode(65 + mod) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function letterToColIndex(letters) {
  let col = 0;
  const up = String(letters).toUpperCase();
  for (let i = 0; i < up.length; i++) {
    col = col * 26 + (up.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function parseA1Address(addr) {
  const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(String(addr || '').trim());
  if (!m) throw new Error(`Invalid A1 cell address: ${addr}`);
  return {
    col: letterToColIndex(m[1]),
    row: parseInt(m[2], 10) - 1,
  };
}

export function parseA1Range(rangeStr) {
  const parts = String(rangeStr || '').trim().split(':');
  const start = parseA1Address(parts[0]);
  const end = parts[1] ? parseA1Address(parts[1]) : start;
  return {
    startRow: Math.min(start.row, end.row),
    endRow: Math.max(start.row, end.row),
    startColumn: Math.min(start.col, end.col),
    endColumn: Math.max(start.col, end.col),
  };
}

function a1Selection(range) {
  const match = /^(?:(?:'((?:[^']|'')+)'|([^!]+))!)?\s*(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)$/i.exec(String(range).trim());
  if (!match) throw studioError('STUDIO_BAD_REQUEST', `Invalid A1 range: ${range}`);
  const bounds = parseA1Range(match[3]);
  if (!validBounds(bounds)) {
    throw studioError('STUDIO_BAD_REQUEST', `A1 range is outside the worksheet: ${range}`);
  }
  return { sheet: match[1]?.replace(/''/g, "'") ?? match[2], bounds };
}

function validBounds({ startRow, endRow, startColumn, endColumn }) {
  return [startRow, endRow, startColumn, endColumn].every(Number.isSafeInteger) &&
    startRow >= 0 && endRow >= startRow && endRow < MAX_EXCEL_ROWS &&
    startColumn >= 0 && endColumn >= startColumn && endColumn < MAX_EXCEL_COLUMNS;
}

function rangeAddress({ startRow, endRow, startColumn, endColumn }) {
  return `${colIndexToLetter(startColumn)}${startRow + 1}:${colIndexToLetter(endColumn)}${endRow + 1}`;
}

function inWindow(window, row, column) {
  return !window || (row >= window.startRow && row <= window.endRow &&
    column >= window.startColumn && column <= window.endColumn);
}

function intersectsWindow(merge, window) {
  return !window || (merge.startRow <= window.endRow && merge.endRow >= window.startRow &&
    merge.startColumn <= window.endColumn && merge.endColumn >= window.startColumn);
}

function parseDelimitedText(text, sep) {
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;
  const src = String(text || '').replace(/\r\n?/g, '\n');
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (inQuotes) {
      if (ch === '"' && src[i + 1] === '"') {
        field += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === sep) {
      row.push(field);
      field = '';
    } else if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

function serializeDelimitedText(rows, sep) {
  return rows
    .map((r) =>
      r
        .map((cell) => {
          const s = cell == null ? '' : String(cell);
          if (s.includes(sep) || s.includes('"') || s.includes('\n')) {
            return `"${s.replace(/"/g, '""')}"`;
          }
          return s;
        })
        .join(sep)
    )
    .join('\n') + '\n';
}

function extractExcelCellPrimitive(cell) {
  const val = cell.value;
  if (val === null || val === undefined) return { v: null, f: null };
  if (typeof val === 'number' || typeof val === 'string' || typeof val === 'boolean') {
    return { v: val, f: null };
  }
  if (val instanceof Date) {
    return { v: val.toISOString().slice(0, 10), f: null };
  }
  if (typeof val === 'object') {
    if (typeof val.formula === 'string' || typeof val.sharedFormula === 'string') {
      const rawF = cell.formula || '';
      const f = rawF ? (rawF.startsWith('=') ? rawF : '=' + rawF) : null;
      let res = cell.result;
      if (res && typeof res === 'object' && res.error) res = String(res.error);
      if (res instanceof Date) res = res.toISOString().slice(0, 10);
      return { v: res !== undefined ? res : null, f };
    }
    if (Array.isArray(val.richText)) {
      return { v: val.richText.map((rt) => rt.text || '').join(''), f: null };
    }
    if (typeof val.text === 'string') {
      return { v: val.text, f: null };
    }
    if (typeof val.error === 'string') return { v: val.error, f: null };
  }
  return { v: String(val), f: null };
}

function excelStyleToUniver(cell, theme) {
  const s = {};
  let hasAny = false;

  if (cell.font) {
    if (cell.font.name) { s.ff = cell.font.name; hasAny = true; }
    if (cell.font.size) { s.fs = Number(cell.font.size); hasAny = true; }
    if (cell.font.bold) { s.bl = BN_TRUE; hasAny = true; }
    if (cell.font.italic) { s.it = BN_TRUE; hasAny = true; }
    if (cell.font.underline) { s.ul = { s: BN_TRUE }; hasAny = true; }
    if (cell.font.strike) { s.st = { s: BN_TRUE }; hasAny = true; }
    const fg = excelColorToHex(cell.font.color, theme);
    if (fg) { s.cl = { rgb: fg }; hasAny = true; }
  }

  if (cell.fill && cell.fill.type === 'pattern' && cell.fill.pattern === 'solid') {
    const bg = excelColorToHex(cell.fill.fgColor, theme);
    if (bg) { s.bg = { rgb: bg }; hasAny = true; }
  }

  if (cell.alignment) {
    // Univer HorizontalAlign: LEFT=1, CENTER=2, RIGHT=3
    if (cell.alignment.horizontal === 'left') { s.ht = 1; hasAny = true; }
    else if (cell.alignment.horizontal === 'center') { s.ht = 2; hasAny = true; }
    else if (cell.alignment.horizontal === 'right') { s.ht = 3; hasAny = true; }

    // Univer VerticalAlign: TOP=1, MIDDLE=2, BOTTOM=3
    if (cell.alignment.vertical === 'top') { s.vt = 1; hasAny = true; }
    else if (cell.alignment.vertical === 'middle') { s.vt = 2; hasAny = true; }
    else if (cell.alignment.vertical === 'bottom') { s.vt = 3; hasAny = true; }

    if (cell.alignment.wrapText) { s.tb = 3; hasAny = true; }
  }

  if (typeof cell.numFmt === 'string' && cell.numFmt && cell.numFmt !== 'General') {
    s.n = { pattern: cell.numFmt };
    hasAny = true;
  }

  if (cell.border) {
    const bd = {};
    let hasBd = false;
    for (const [k, uk] of [['top', 't'], ['bottom', 'b'], ['left', 'l'], ['right', 'r']]) {
      const b = cell.border[k];
      if (b && b.style) {
        bd[uk] = {
          s: b.style === 'medium' ? 2 : b.style === 'thick' ? 3 : 1,
          cl: { rgb: excelColorToHex(b.color, theme) || '#CBD5E1' },
        };
        hasBd = true;
      }
    }
    if (hasBd) { s.bd = bd; hasAny = true; }
  }

  return hasAny ? s : null;
}

function applyUniverStyleToExcelCell(cell, styleObj, theme) {
  if (styleObj === undefined || typeof styleObj !== 'object') return;
  const current = excelStyleToUniver(cell, theme) || {};
  if (styleObj === null) {
    styleObj = {
      ...(current.ff ? { ff: null } : {}), ...(current.fs ? { fs: null } : {}),
      ...(current.bl ? { bl: 0 } : {}), ...(current.it ? { it: 0 } : {}),
      ...(current.ul ? { ul: { s: 0 } } : {}), ...(current.st ? { st: { s: 0 } } : {}),
      ...(current.cl ? { cl: null } : {}), ...(current.bg ? { bg: null } : {}),
      ...(current.ht ? { ht: 0 } : {}), ...(current.vt ? { vt: 0 } : {}),
      ...(current.tb ? { tb: 0 } : {}), ...(current.n ? { n: null } : {}),
      ...(current.bd ? { bd: Object.fromEntries(Object.keys(current.bd).map((key) => [key, null])) } : {}),
    };
  }
  // Loaded cells may share a style object.
  cell.style = { ...cell.style };
  const font = { ...(cell.font || {}) };
  let hasFont = false;
  if (styleObj.ff) { font.name = styleObj.ff; hasFont = true; }
  if (styleObj.fs) { font.size = Number(styleObj.fs); hasFont = true; }
  if (styleObj.ff === null) { delete font.name; hasFont = true; }
  if (styleObj.fs === null) { delete font.size; hasFont = true; }
  if (styleObj.bl !== undefined) { font.bold = styleObj.bl === BN_TRUE || styleObj.bl === true; hasFont = true; }
  if (styleObj.it !== undefined) { font.italic = styleObj.it === BN_TRUE || styleObj.it === true; hasFont = true; }
  if (styleObj.ul?.s !== undefined && Boolean(styleObj.ul.s) !== Boolean(current.ul?.s)) {
    font.underline = Boolean(styleObj.ul.s); hasFont = true;
  }
  if (styleObj.st?.s !== undefined) { font.strike = Boolean(styleObj.st.s); hasFont = true; }
  if (styleObj.cl !== undefined && styleObj.cl?.rgb?.toUpperCase() !== current.cl?.rgb) {
    const argb = hexToArgb(styleObj.cl?.rgb);
    if (argb || styleObj.cl === null) { font.color = argb ? { argb } : undefined; hasFont = true; }
  }
  if (hasFont) cell.font = font;

  if (styleObj.bg !== undefined && styleObj.bg?.rgb?.toUpperCase() !== current.bg?.rgb) {
    const argb = hexToArgb(styleObj.bg?.rgb);
    if (argb) {
      cell.fill = {
        ...cell.fill,
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb },
      };
    } else if (styleObj.bg === null) {
      cell.fill = undefined;
    }
  }

  const align = { ...(cell.alignment || {}) };
  let hasAlign = false;
  if (styleObj.ht === 1) { align.horizontal = 'left'; hasAlign = true; }
  else if (styleObj.ht === 2) { align.horizontal = 'center'; hasAlign = true; }
  else if (styleObj.ht === 3) { align.horizontal = 'right'; hasAlign = true; }
  if (styleObj.vt === 1) { align.vertical = 'top'; hasAlign = true; }
  else if (styleObj.vt === 2) { align.vertical = 'middle'; hasAlign = true; }
  else if (styleObj.vt === 3) { align.vertical = 'bottom'; hasAlign = true; }
  if (styleObj.tb !== undefined) { align.wrapText = styleObj.tb === 3; hasAlign = true; }
  if (styleObj.ht === 0) { delete align.horizontal; hasAlign = true; }
  if (styleObj.vt === 0) { delete align.vertical; hasAlign = true; }
  if (hasAlign) cell.alignment = align;

  if (styleObj.n !== undefined) cell.numFmt = styleObj.n?.pattern || 'General';

  if (styleObj.bd) {
    const border = { ...cell.border };
    for (const [uk, k] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) {
      const b = styleObj.bd[uk];
      if (b && b.s && (b.s !== current.bd?.[uk]?.s || b.cl?.rgb?.toUpperCase() !== current.bd?.[uk]?.cl?.rgb)) {
        border[k] = {
          style: b.s === 2 ? 'medium' : b.s === 3 ? 'thick' : 'thin',
          color: { argb: hexToArgb(b.cl?.rgb) || 'FFCBD5E1' },
        };
      }
      if (b === null || b?.s === 0) delete border[k];
    }
    cell.border = border;
  }
}

const FORMULA_TOKEN = /\s*(?:((?:(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w.\s]*\()|((?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?)|("(?:[^"]|"")*")|([A-Z_][\w.]*)|(<=|>=|<>|[=<>+*/(),;-]))/iyu;
const FORMULA_PRECEDENCE = { '=': 1, '<>': 1, '>': 1, '<': 1, '>=': 1, '<=': 1, '+': 2, '-': 2, '*': 3, '/': 3 };

function parseFormula(source) {
  const tokens = [];
  FORMULA_TOKEN.lastIndex = 0;
  while (FORMULA_TOKEN.lastIndex < source.length) {
    const match = FORMULA_TOKEN.exec(source);
    if (!match) throw new Error('Unsupported formula token');
    const [, reference, number, string, name, operator] = match;
    if (reference) tokens.push({ reference });
    else if (number) tokens.push({ value: Number(number) });
    else if (string) tokens.push({ value: string.slice(1, -1).replace(/""/g, '"') });
    else if (name) tokens.push({ name: name.toUpperCase() });
    else tokens.push(operator);
  }

  let i = 0;
  const expect = (token) => {
    if (tokens[i++] !== token) throw new Error('Invalid formula syntax');
  };
  const expression = (precedence = 0) => {
    const token = tokens[i++];
    let node;
    if (token === '+' || token === '-') {
      node = { operator: token, right: expression(4) };
    } else if (token === '(') {
      node = expression();
      expect(')');
    } else if (token?.name && tokens[i] === '(') {
      i++;
      const operands = [];
      if (tokens[i] !== ')') {
        do {
          operands.push(expression());
          if (tokens[i] !== ',' && tokens[i] !== ';') break;
          i++;
        } while (i < tokens.length);
      }
      expect(')');
      node = { name: token.name, operands };
    } else if (token?.name === 'TRUE' || token?.name === 'FALSE') {
      node = { value: token.name === 'TRUE' };
    } else if (token?.reference || (token && Object.hasOwn(token, 'value'))) {
      node = token;
    } else {
      throw new Error('Invalid formula expression');
    }
    while (typeof tokens[i] === 'string' && FORMULA_PRECEDENCE[tokens[i]] > precedence) {
      const operator = tokens[i++];
      node = { operator, left: node, right: expression(FORMULA_PRECEDENCE[operator]) };
    }
    return node;
  };

  const ast = expression();
  if (i !== tokens.length) throw new Error('Unsupported formula syntax');
  return ast;
}

function numeric(value) {
  if (typeof value === 'number' || typeof value === 'boolean' || value == null ||
      (typeof value === 'string' && value.trim() !== '' && Number.isFinite(Number(value)))) {
    return Number(value ?? 0);
  }
  throw new Error('Expected a number');
}

function scalarOperation(operator, left, right) {
  switch (operator) {
    case '+': return numeric(left) + numeric(right);
    case '-': return numeric(left) - numeric(right);
    case '*': return numeric(left) * numeric(right);
    case '/': return numeric(left) / numeric(right);
    default: {
      const normalize = (value) => typeof value === 'string' ? value.toUpperCase() : value ?? 0;
      const a = normalize(left);
      const b = normalize(right);
      switch (operator) {
        case '=': return a === b;
        case '<>': return a !== b;
        case '<': return a < b;
        case '>': return a > b;
        case '<=': return a <= b;
        case '>=': return a >= b;
      }
    }
  }
}

function isFormulaRange(value) {
  return value && typeof value === 'object' && Symbol.iterator in value;
}

function formulaOperation(operator, left, right) {
  const leftRange = isFormulaRange(left);
  const rightRange = isFormulaRange(right);
  if (!leftRange && !rightRange) return scalarOperation(operator, left, right);
  const { rows, columns } = leftRange ? left : right;
  if (leftRange && rightRange && (rows !== right.rows || columns !== right.columns)) {
    throw new Error('Formula ranges must have matching dimensions');
  }
  const at = (row, column) => scalarOperation(operator,
    leftRange ? left.at(row, column) : left, rightRange ? right.at(row, column) : right);
  return {
    rows, columns, at,
    *[Symbol.iterator]() {
      if (rows * columns > MAX_EXCEL_ROWS) throw new Error('Formula array exceeds the evaluator limit');
      for (let row = 0; row < rows; row++) {
        for (let column = 0; column < columns; column++) yield at(row, column);
      }
    },
  };
}

function worksheetByName(wb, name) {
  return name == null ? wb.worksheets[0] :
    wb.getWorksheet(name) || wb.worksheets.find((sheet) => sheet.name.toLowerCase() === String(name).toLowerCase());
}

// Fill missing caches without evaluating JavaScript or replacing Excel formulas.
export function evaluateWorkbookFormulas(workbook) {
  const active = new Set();
  const unsupported = new Set();

  const evaluateCell = (cell) => {
    if (!cell) return null;
    const formula = cell.formula;
    if (!formula) {
      if (cell.type === ExcelJS.ValueType.Error) throw new Error('Referenced cell contains an error');
      if (cell.value instanceof Date) {
        return cell.value.getTime() / 86_400_000 + (workbook.properties.date1904 ? 24_107 : 25_569);
      }
      return extractExcelCellPrimitive(cell).v;
    }
    if (cell.result != null) {
      if (cell.result.error) throw new Error('Referenced formula contains an error');
      return cell.result;
    }
    if (active.has(cell) || unsupported.has(cell)) throw new Error('Unresolved formula reference');
    active.add(cell);
    try {
      const result = evaluate(parseFormula(formula.trim().replace(/^=/, '')), cell.worksheet);
      if (!(Number.isFinite(result) || typeof result === 'string' || typeof result === 'boolean' || result === null)) {
        throw new Error('Unsupported formula result');
      }
      cell.value = { ...cell.value, result: result ?? 0 };
      return cell.result;
    } catch (error) {
      unsupported.add(cell);
      throw error;
    } finally {
      active.delete(cell);
    }
  };

  const evaluate = (node, sheet) => {
    if (node.reference) {
      const { sheet: name, bounds } = a1Selection(node.reference);
      const ws = name ? worksheetByName(workbook, name) : sheet;
      if (!ws) throw new Error('Unknown worksheet reference');
      const { startRow, endRow, startColumn, endColumn } = bounds;
      if (!node.reference.split('!').at(-1).includes(':')) {
        const cell = ws.findCell(startRow + 1, startColumn + 1);
        return evaluateCell(cell?.master);
      }
      return {
        rows: endRow - startRow + 1,
        columns: endColumn - startColumn + 1,
        at: (row, column) => {
          const cell = ws.findCell(startRow + row + 1, startColumn + column + 1);
          return cell?.master === cell ? evaluateCell(cell) : null;
        },
        *[Symbol.iterator]() {
          const rows = ws.findRows(startRow + 1, endRow - startRow + 1);
          for (const row of rows) {
            if (!row) continue;
            const values = [];
            row.eachCell((cell, col) => {
              if (col > startColumn && col <= endColumn + 1 && cell.master === cell) values.push(evaluateCell(cell));
            });
            yield* values;
          }
        },
      };
    }
    if (node.operator) {
      const left = node.left ? evaluate(node.left, sheet) : 0;
      return formulaOperation(node.operator, left, evaluate(node.right, sheet));
    }
    if (!node.name) return node.value;
    if (node.name === 'IF' && node.operands.length >= 2 && node.operands.length <= 3) {
      const [test, whenTrue, whenFalse] = node.operands;
      const condition = evaluate(test, sheet);
      if (typeof condition === 'object' && condition !== null) throw new Error('Expected an IF condition');
      return condition ? evaluate(whenTrue, sheet) : whenFalse ? evaluate(whenFalse, sheet) : false;
    }

    const args = node.operands.map((operand) => evaluate(operand, sheet));
    if (node.name === 'ABS' && args.length === 1) return Math.abs(numeric(args[0]));
    if (node.name === 'ROUND' && args.length === 2) {
      const number = numeric(args[0]);
      const places = Math.trunc(numeric(args[1]));
      const factor = 10 ** places;
      const scaled = Math.abs(number) * factor;
      return Math.sign(number) * Math.round(scaled + scaled * Number.EPSILON) / factor;
    }
    if (!['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT'].includes(node.name)) throw new Error('Unsupported Excel function');
    let count = 0;
    let sum = 0;
    let min = Infinity;
    let max = -Infinity;
    for (const [index, arg] of args.entries()) {
      const isRange = isFormulaRange(arg);
      const isReference = isRange || node.operands[index].reference;
      const values = isRange ? arg : [arg];
      for (const value of values) {
        if (value == null || (isReference && typeof value !== 'number')) continue;
        if (node.name === 'COUNT' && !Number.isFinite(Number(value))) continue;
        const n = numeric(value);
        count++;
        sum += n;
        min = Math.min(min, n);
        max = Math.max(max, n);
      }
    }
    switch (node.name) {
      case 'SUM': return sum;
      case 'AVERAGE': return sum / count;
      case 'MIN': return count ? min : 0;
      case 'MAX': return count ? max : 0;
      case 'COUNT': return count;
    }
  };

  workbook.eachSheet((sheet) => sheet.eachRow((row) => row.eachCell((cell) => {
    if (cell.type !== ExcelJS.ValueType.Formula || cell.result != null) return;
    try {
      evaluateCell(cell);
    } catch {
      // Excel can calculate unsupported functions and display invalid/circular references.
    }
  })));
  return workbook;
}

export async function readSpreadsheet(filePath, { sheet, range, maxRows = 40 } = {}) {
  const canon = canonicalizePath(filePath);
  const ext = path.extname(canon).toLowerCase();
  const rawBytes = await fsp.readFile(canon);
  const revision = makeRevision('xlsx', rawBytes);
  const selection = range == null || range === '' ? null : a1Selection(range);
  const window = selection?.bounds;
  const target = selection?.sheet ?? sheet;
  const matchesSheet = (name, id, index) => target == null ||
    [name, id].some((value) => value.toLowerCase() === String(target).toLowerCase()) ||
    target === index;
  const rowLimit = maxRows === Infinity ? Infinity : Math.max(1, Math.floor(Number(maxRows) || 40));
  const preview = (data) => formatUniverPreview(data, rowLimit, window);

  if (ext === '.csv' || ext === '.tsv') {
    const sep = ext === '.tsv' ? '\t' : ',';
    const grid = parseDelimitedText(rawBytes.toString('utf8').replace(/^\uFEFF/, ''), sep);
    const sheetId = 'sheet-1';
    const name = path.basename(canon, ext) || 'Sheet1';
    if (!matchesSheet(name, sheetId, 1) && String(target).toLowerCase() !== 'sheet1') {
      throw studioError('STUDIO_BAD_REQUEST', `Worksheet not found: ${target}`);
    }
    const cellData = {};
    let maxCol = 10;
    grid.forEach((row, rIdx) => {
      maxCol = Math.max(maxCol, row.length + 4);
      if (window && (rIdx < window.startRow || rIdx > window.endRow)) return;
      cellData[rIdx] = {};
      row.forEach((rawVal, cIdx) => {
        if (rawVal === '' || !inWindow(window, rIdx, cIdx)) return;
        const num = Number(rawVal);
        const isNum = rawVal.trim() !== '' && Number.isFinite(num) && !/^0\d+/.test(rawVal.trim());
        if (rawVal.startsWith('=')) {
          cellData[rIdx][cIdx] = { f: rawVal };
        } else {
          cellData[rIdx][cIdx] = { v: isNum ? num : rawVal };
        }
      });
    });

    const univerData = {
      id: `wb-${path.basename(canon)}`,
      name: path.basename(canon),
      appVersion: '0.6.10',
      sheetOrder: [sheetId],
      styles: {},
      sheets: {
        [sheetId]: {
          id: sheetId,
          name,
          rowCount: Math.max(100, grid.length + 30),
          columnCount: Math.max(26, maxCol),
          cellData,
          mergeData: [],
          columnData: {},
          rowData: {},
        },
      },
      ...(window ? { readWindow: { range: window } } : {}),
    };
    return {
      filePath: canon,
      format: ext.slice(1),
      revision,
      rawBytes,
      univerData,
      preview: preview(univerData),
    };
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(rawBytes);
  const theme = await readTheme(await JSZip.loadAsync(rawBytes));
  const selected = target == null ? null :
    worksheetByName(wb, target) || wb.worksheets.find((ws, index) => matchesSheet(ws.name, `sheet_${ws.id}`, index + 1));

  const styles = {};
  const styleKeyToId = new Map();
  let styleSeq = 1;
  const registerStyle = (sObj) => {
    if (!sObj) return null;
    const key = JSON.stringify(sObj);
    if (styleKeyToId.has(key)) return styleKeyToId.get(key);
    const id = `st_${styleSeq++}`;
    styles[id] = sObj;
    styleKeyToId.set(key, id);
    return id;
  };

  const sheetOrder = [];
  const sheets = {};

  for (const ws of wb.worksheets) {
    const sheetId = `sheet_${ws.id}`;
    if (target != null && ws !== selected) continue;
    sheetOrder.push(sheetId);

    const cellData = {};
    let maxR = Math.max(ws.rowCount || 0, 50);
    let maxC = Math.max(ws.columnCount || 0, 20);

    const rowData = {};
    const firstRow = window?.startRow ?? 0;
    const lastRow = Math.min(window?.endRow ?? Infinity, ws.rowCount - 1);
    ws.findRows(firstRow + 1, Math.max(0, lastRow - firstRow + 1)).forEach((row) => {
      const r0 = row.number - 1;
      maxR = Math.max(maxR, row.number + 25);
      if (Number.isFinite(row.height) && row.height > 0) {
        rowData[r0] = { h: Math.round(row.height * 1.33) };
      }
      for (const { address } of row.model?.cells || []) {
        const { col: c0 } = parseA1Address(address);
        if (!inWindow(window, r0, c0)) continue;
        const cell = row.findCell(c0 + 1);
        maxC = Math.max(maxC, c0 + 9);
        const { v, f } = cell.master === cell ? extractExcelCellPrimitive(cell) : { v: null, f: null };
        const sId = registerStyle(excelStyleToUniver(cell, theme));
        if (v !== null || f !== null || sId) {
          if (!cellData[r0]) cellData[r0] = {};
          const entry = {};
          if (v !== null && v !== undefined) entry.v = v;
          if (f) entry.f = f;
          if (sId) entry.s = sId;
          cellData[r0][c0] = entry;
        }
      }
    });

    const mergeData = [];
    const mergesModel = ws.hasMerges ? ws.model.merges : [];
    for (const rangeStr of mergesModel) {
      try {
        const merge = parseA1Range(rangeStr);
        if (intersectsWindow(merge, window)) mergeData.push(merge);
      } catch {
        // ignore malformed merge
      }
    }

    const columnData = {};
    if (Array.isArray(ws.columns)) {
      ws.columns.forEach((col, cIdx) => {
        if (col && Number.isFinite(col.width) && col.width > 0 &&
            (!window || (cIdx >= window.startColumn && cIdx <= window.endColumn))) {
          columnData[cIdx] = { w: Math.round(col.width * 7.5) };
        }
      });
    }

    sheets[sheetId] = {
      id: sheetId,
      name: ws.name || `Sheet${ws.id}`,
      rowCount: Math.max(100, maxR),
      columnCount: Math.max(26, maxC),
      cellData,
      mergeData,
      columnData,
      rowData,
    };
  }

  if (sheetOrder.length === 0) {
    if (target != null) throw studioError('STUDIO_BAD_REQUEST', `Worksheet not found: ${target}`);
    sheetOrder.push('sheet_1');
    sheets.sheet_1 = {
      id: 'sheet_1',
      name: 'Sheet1',
      rowCount: 100,
      columnCount: 26,
      cellData: {},
      mergeData: [],
      columnData: {},
      rowData: {},
    };
  }

  const univerData = {
    id: `wb-${path.basename(canon)}`,
    name: path.basename(canon),
    appVersion: '0.6.10',
    sheetOrder,
    styles,
    sheets,
    ...(window || target != null ? { readWindow: { range: window ?? null } } : {}),
  };

  return {
    filePath: canon,
    format: 'xlsx',
    revision,
    rawBytes,
    univerData,
    preview: preview(univerData),
  };
}

function renameWorksheetReferences(formula, renamed) {
  if (typeof formula !== 'string' || !renamed.size) return formula;
  return formula.replace(/"(?:[^"]|"")*"|'((?:[^']|'')+)'!|(?<![\p{L}\p{N}_.\]])([\p{L}_][\p{L}\p{N}_.]*)!/gu,
    (match, quoted, bare) => {
      const name = quoted?.replace(/''/g, "'") ?? bare;
      const next = name && renamed.get(name.toLowerCase());
      return next ? `'${next.replace(/'/g, "''")}'!` : match;
    });
}

function renameWorksheets(wb, updates) {
  const changes = updates.filter(([ws, name]) => name && name !== ws.name);
  const previous = changes.map(([ws]) => ws.name);
  for (const [ws] of changes) {
    let suffix = 0;
    let temporary;
    do {
      temporary = `Studio temporary ${ws.id}-${suffix++}`;
    } while (worksheetByName(wb, temporary) || changes.some(([, name]) => name.toLowerCase() === temporary.toLowerCase()));
    ws.name = temporary;
  }
  for (const [ws, name] of changes) ws.name = name;
  return new Map(changes.map(([ws], i) => [previous[i].toLowerCase(), ws.name]));
}

function updateSheetFormulas(wb, renamed) {
  if (!renamed.size) return;
  wb.eachSheet((ws) => ws.eachRow((row) => row.eachCell((cell) => {
    if (!cell.value?.formula) return;
    const formula = renameWorksheetReferences(cell.formula, renamed);
    if (formula !== cell.formula) cell.value = { ...cell.value, formula, result: cell.result };
  })));
}

function collectSharedFormulas(wb) {
  const groups = new Map();
  wb.eachSheet((sheet) => sheet.eachRow((row) => row.eachCell((cell) => {
    const address = cell.value?.sharedFormula;
    if (!address) return;
    const master = sheet.findCell(address);
    if (!master?.value?.formula) return;
    if (!groups.has(master)) groups.set(master, { formula: master.formula, cells: [] });
    groups.get(master).cells.push({ cell, formula: cell.formula });
  })));
  return groups;
}

function reconcileSharedFormulas(groups) {
  for (const [master, group] of groups) {
    const stillShares = master.master === master && master.value?.shareType === 'shared' && master.formula === group.formula;
    const members = group.cells.filter(({ cell }) => cell.master === cell && cell.value?.sharedFormula === master.address);
    if (stillShares && members.length === group.cells.length) continue;
    for (const { cell, formula } of members) cell.value = { formula, result: cell.result };
    if (master.master === master && master.value?.shareType === 'shared') {
      master.value = { formula: master.formula, result: master.result };
    }
  }
}

const workbookXmlOptions = { preserveOrder: true, ignoreAttributes: false, parseTagValue: false, trimValues: false };
const workbookXmlParser = new XMLParser(workbookXmlOptions);
const workbookXmlBuilder = new XMLBuilder({ ...workbookXmlOptions, suppressEmptyNode: true });
const workbookChildOrder = ['fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets', 'definedNames', 'calcPr'];
const sheetChildOrder = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetProtection', 'autoFilter', 'sortState',
  'mergeCells', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup',
  'headerFooter', 'rowBreaks', 'colBreaks', 'drawing', 'legacyDrawing', 'picture', 'tableParts', 'extLst',
];

function xmlTag(node) {
  return Object.keys(node).find((key) => key !== ':@' && key !== '#text');
}

async function readXmlPart(zip, part) {
  const file = zip.file(part);
  return file ? workbookXmlParser.parse(await file.async('string')) : [];
}

function copyXmlChildren(destination, source, tag, order) {
  const replacements = source.filter((node) => Object.hasOwn(node, tag));
  const index = destination.findIndex((node) => Object.hasOwn(node, tag));
  if (index >= 0) {
    destination.splice(index, 1, ...replacements);
    for (let i = destination.length - 1; i >= index + replacements.length; i--) {
      if (Object.hasOwn(destination[i], tag)) destination.splice(i, 1);
    }
  } else if (replacements.length) {
    const next = destination.findIndex((node) => order.indexOf(xmlTag(node)) > order.indexOf(tag));
    destination.splice(next < 0 ? destination.length : next, 0, ...replacements);
  }
}

function copyXmlNamespaces(destination, source) {
  destination[':@'] ??= {};
  for (const [key, value] of Object.entries(source[':@'] || {})) {
    if (key.startsWith('@_xmlns:')) destination[':@'][key] ??= value;
    if (key === '@_mc:Ignorable') {
      destination[':@'][key] = [...new Set(`${destination[':@'][key] || ''} ${value}`.trim().split(/\s+/))].join(' ');
    }
  }
}

function updateXmlFormulas(nodes, renamed, inFormula = false) {
  if (!renamed.size) return;
  for (const node of nodes) {
    const tag = xmlTag(node);
    if (tag) updateXmlFormulas(node[tag], renamed, /(?:^|:)(definedName|formula[12]?|f)$/.test(tag));
    else if (inFormula && typeof node['#text'] === 'string') {
      node['#text'] = renameWorksheetReferences(node['#text'], renamed);
    }
  }
}

async function serializeWorkbook(wb, source, originalSheets, renamed, viewChanges = new Set(), filterChanges = new Set()) {
  evaluateWorkbookFormulas(wb);
  const bytes = Buffer.from(await wb.xlsx.writeBuffer());
  if (!source) return bytes;

  // ExcelJS rebuilds these parts from a reduced model. Reuse the original
  // rules, view attributes and scoped names while retaining its new cell data.
  const output = await JSZip.loadAsync(bytes);
  const [oldBook, newBook, oldRels, oldStyles, newStyles] = await Promise.all([
    readXmlPart(source, 'xl/workbook.xml'), readXmlPart(output, 'xl/workbook.xml'),
    readXmlPart(source, 'xl/_rels/workbook.xml.rels'),
    readXmlPart(source, 'xl/styles.xml'), readXmlPart(output, 'xl/styles.xml'),
  ]);
  const oldRoot = oldBook.find((node) => node.workbook);
  const newRoot = newBook.find((node) => node.workbook);
  if (!oldRoot || !newRoot) return bytes;
  const oldSheets = oldRoot.workbook.find((node) => node.sheets)?.sheets.filter((node) => node.sheet) ?? [];
  const sheetRels = new Map((oldRels.find((node) => node.Relationships)?.Relationships ?? [])
    .filter((node) => node.Relationship).map((node) => [node[':@']['@_Id'], node[':@']['@_Target']]));
  const originalById = new Map(originalSheets.map((sheet) => [sheet.id, sheet]));
  const current = wb.worksheets;
  const indexMap = oldSheets.map((node) => current.indexOf(originalById.get(Number(node[':@']?.['@_sheetId']))));
  const structureChanged = renamed.size > 0 || current.length !== oldSheets.length || indexMap.some((index, i) => index !== i);

  const oldNames = oldRoot.workbook.find((node) => node.definedNames);
  if (oldNames) {
    oldNames.definedNames = oldNames.definedNames.filter((node) => {
      const scope = node[':@']?.['@_localSheetId'];
      if (scope === undefined) return true;
      const index = indexMap[Number(scope)];
      if (index === undefined || index < 0) return false;
      node[':@']['@_localSheetId'] = String(index);
      return true;
    });
    updateXmlFormulas(oldNames.definedNames, renamed);
  }
  for (const view of oldRoot.workbook.find((node) => node.bookViews)?.bookViews || []) {
    for (const flag of ['@_activeTab', '@_firstSheet']) {
      const old = view[':@']?.[flag];
      if (structureChanged && old !== undefined) view[':@'][flag] = String(Math.max(0, indexMap[Number(old)] ?? 0));
    }
  }
  copyXmlNamespaces(newRoot, oldRoot);
  for (const tag of ['fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'definedNames', 'calcPr']) {
    copyXmlChildren(newRoot.workbook, oldRoot.workbook, tag, workbookChildOrder);
  }
  output.file('xl/workbook.xml', workbookXmlBuilder.build(newBook));

  const oldStyleRoot = oldStyles.find((node) => node.styleSheet);
  const newStyleRoot = newStyles.find((node) => node.styleSheet);
  if (oldStyleRoot?.styleSheet.some((node) => node.dxfs) && newStyleRoot) {
    copyXmlNamespaces(newStyleRoot, oldStyleRoot);
    copyXmlChildren(newStyleRoot.styleSheet, oldStyleRoot.styleSheet, 'dxfs', ['dxfs', 'tableStyles', 'extLst']);
    output.file('xl/styles.xml', workbookXmlBuilder.build(newStyles));
  }

  await Promise.all(oldSheets.map(async (entry, i) => {
    if (indexMap[i] < 0) return;
    const sheet = current[indexMap[i]];
    const target = sheetRels.get(entry[':@']?.['@_r:id']);
    if (!target) return;
    const oldPath = target.startsWith('/') ? target.slice(1) : path.posix.normalize(path.posix.join('xl', target.trim()));
    const newPath = `xl/worksheets/sheet${sheet.id}.xml`;
    const [previous, generated] = await Promise.all([readXmlPart(source, oldPath), readXmlPart(output, newPath)]);
    const from = previous.find((node) => node.worksheet);
    const to = generated.find((node) => node.worksheet);
    if (!from || !to) return;
    copyXmlNamespaces(to, from);
    const tags = ['sheetPr', 'sheetFormatPr', 'sheetProtection', 'conditionalFormatting', 'dataValidations', 'headerFooter', 'rowBreaks', 'colBreaks'];
    if (!viewChanges.has(sheet)) tags.push('sheetViews');
    if (!filterChanges.has(sheet)) tags.push('autoFilter', 'sortState');
    for (const tag of tags) {
      const children = from.worksheet.filter((node) => Object.hasOwn(node, tag));
      updateXmlFormulas(children, renamed);
      copyXmlChildren(to.worksheet, children, tag, sheetChildOrder);
    }
    const extensions = from.worksheet.find((node) => node.extLst)?.extLst.filter((node) =>
      /^(?:\{78C0D931-6437-407D-A8EE-F0AAD7539E65\}|\{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF\})$/i.test(node[':@']?.['@_uri']));
    if (extensions?.length) {
      updateXmlFormulas(extensions, renamed);
      copyXmlChildren(to.worksheet, [{ extLst: extensions }], 'extLst', sheetChildOrder);
    }
    output.file(newPath, workbookXmlBuilder.build(generated));
  }));

  for (const part of ['docProps/core.xml', ...(!structureChanged ? ['docProps/app.xml'] : [])]) {
    if (source.file(part)) output.file(part, await source.file(part).async('nodebuffer'));
  }
  if (source.file('docProps/custom.xml')) {
    output.file('docProps/custom.xml', await source.file('docProps/custom.xml').async('nodebuffer'));
    const [rels, types] = await Promise.all([readXmlPart(output, '_rels/.rels'), readXmlPart(output, '[Content_Types].xml')]);
    const relationships = rels.find((node) => node.Relationships).Relationships;
    let id = relationships.length + 1;
    while (relationships.some((node) => node[':@']?.['@_Id'] === `rId${id}`)) id++;
    relationships.push({ Relationship: [], ':@': {
      '@_Id': `rId${id}`, '@_Target': 'docProps/custom.xml',
      '@_Type': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties',
    } });
    types.find((node) => node.Types).Types.push({ Override: [], ':@': {
      '@_PartName': '/docProps/custom.xml', '@_ContentType': 'application/vnd.openxmlformats-officedocument.custom-properties+xml',
    } });
    output.file('_rels/.rels', workbookXmlBuilder.build(rels));
    output.file('[Content_Types].xml', workbookXmlBuilder.build(types));
  }
  return output.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

function reconcileSheet(ws, sheet, styles, theme, window, renamed) {
  if (Array.isArray(sheet.mergeData)) {
    const desired = new Set(sheet.mergeData
      .filter((merge) => merge && validBounds(merge) &&
        (merge.endRow > merge.startRow || merge.endColumn > merge.startColumn) &&
        inWindow(window, merge.startRow, merge.startColumn) && inWindow(window, merge.endRow, merge.endColumn))
      .map(rangeAddress));
    for (const address of ws.hasMerges ? ws.model.merges : []) {
      const merge = parseA1Range(address);
      if (inWindow(window, merge.startRow, merge.startColumn) && inWindow(window, merge.endRow, merge.endColumn) &&
          !desired.delete(address)) {
        ws.unMergeCells(address);
      }
    }
    for (const address of desired) {
      try { ws.mergeCellsWithoutStyle(address); } catch { /* A retained merge can cross the window boundary. */ }
    }
  }

  for (const [key, meta] of Object.entries(sheet.columnData || {})) {
    const c = Number(key);
    const width = Number(meta?.w);
    if (!Number.isInteger(c) || c < 0 || c >= MAX_EXCEL_COLUMNS || !meta ||
        (window && (c < window.startColumn || c > window.endColumn))) continue;
    const column = ws.getColumn(c + 1);
    if (meta.w === null) column.width = undefined;
    else if (Number.isFinite(width) && width > 0 && Math.round(column.width * 7.5) !== width) {
      column.width = Math.round(width / 7.5 * 10) / 10;
    }
  }
  for (const [key, meta] of Object.entries(sheet.rowData || {})) {
    const r = Number(key);
    const height = Number(meta?.h);
    if (!Number.isInteger(r) || r < 0 || r >= MAX_EXCEL_ROWS || !meta ||
        (window && (r < window.startRow || r > window.endRow))) continue;
    const row = ws.getRow(r + 1);
    if (meta.h === null) delete row.height;
    else if (Number.isFinite(height) && height > 0 && Math.round(row.height * 1.33) !== height) {
      row.height = Math.round(height / 1.33 * 10) / 10;
    }
  }

  const { cellData } = sheet;
  if (!cellData || typeof cellData !== 'object') return;
  ws.eachRow((row) => row.eachCell((cell, column) => {
    if (cell.master === cell && inWindow(window, row.number - 1, column - 1) &&
        !cellData[row.number - 1]?.[column - 1]) cell.value = null;
  }));
  for (const [rowKey, entries] of Object.entries(cellData)) {
    const r = Number(rowKey);
    if (!Number.isInteger(r) || r < 0 || r >= MAX_EXCEL_ROWS || !entries) continue;
    for (const [columnKey, entry] of Object.entries(entries)) {
      const c = Number(columnKey);
      if (!Number.isInteger(c) || c < 0 || c >= MAX_EXCEL_COLUMNS || !entry || !inWindow(window, r, c)) continue;
      const cell = ws.getCell(r + 1, c + 1);
      if (cell.master === cell) {
        const { v, f } = extractExcelCellPrimitive(cell);
        const value = entry.v ?? null;
        const formula = typeof entry.f === 'string' ? renameWorksheetReferences(entry.f.trim(), renamed).replace(/^=/, '') : '';
        if (formula) {
          if (f !== `=${formula}` || (value !== null && !Object.is(v, value))) {
            const isSameFormula = f === `=${formula}`;
            cell.value = {
              ...(isSameFormula ? cell.value : { formula }),
              ...(value !== null ? { result: value } : {}),
            };
          }
        } else if (f || !Object.is(v, value)) {
          cell.value = value;
        }
      }
      const style = typeof entry.s === 'string' ? styles[entry.s] : entry.s;
      applyUniverStyleToExcelCell(cell, style, theme);
    }
  }
}

export async function writeSpreadsheetFromUniver(filePath, univerData) {
  const canon = canonicalizePath(filePath);
  const ext = path.extname(canon).toLowerCase();
  const window = univerData.readWindow?.range;
  if (window && !validBounds(window)) throw studioError('STUDIO_BAD_REQUEST', 'Invalid spreadsheet save window.');

  if (ext === '.csv' || ext === '.tsv') {
    const sep = ext === '.tsv' ? '\t' : ',';
    const firstId = univerData.sheetOrder?.[0] || Object.keys(univerData.sheets || {})[0];
    const sheet = univerData.sheets?.[firstId] || { cellData: {} };
    if (window) {
      const raw = await fsp.readFile(canon, 'utf8');
      const grid = parseDelimitedText(raw.replace(/^\uFEFF/, ''), sep);
      for (let r = window.startRow; r <= window.endRow; r++) {
        if (!grid[r] && !sheet.cellData?.[r]) continue;
        for (let c = window.startColumn; c <= window.endColumn; c++) {
          const entry = sheet.cellData?.[r]?.[c];
          if (entry || grid[r]?.[c] !== undefined) {
            grid[r] ??= [];
            grid[r][c] = entry?.f || (entry?.v ?? '');
          }
        }
      }
      const rows = Array.from(grid, (row) => Array.from(row || [], (value) => value ?? ''));
      const bytes = Buffer.from(serializeDelimitedText(rows, sep), 'utf8');
      await writeFileAtomic(canon, bytes);
      return { bytes, revision: makeRevision('xlsx', bytes) };
    }
    const rows = [];
    const rKeys = Object.keys(sheet.cellData || {}).map(Number).filter(Number.isFinite);
    const maxR = rKeys.length ? Math.max(...rKeys) : -1;
    for (let r = 0; r <= maxR; r++) {
      const rowObj = sheet.cellData?.[r] || {};
      const cKeys = Object.keys(rowObj).map(Number).filter(Number.isFinite);
      const maxC = cKeys.length ? Math.max(...cKeys) : -1;
      const outRow = [];
      for (let c = 0; c <= maxC; c++) {
        const cell = rowObj[c];
        outRow.push(cell?.f ? cell.f : cell?.v ?? '');
      }
      rows.push(outRow);
    }
    const bytes = Buffer.from(serializeDelimitedText(rows, sep), 'utf8');
    await writeFileAtomic(canon, bytes);
    return { bytes, revision: makeRevision('xlsx', bytes) };
  }

  const wb = new ExcelJS.Workbook();
  const existingBytes = await fsp.readFile(canon).catch((error) => {
    if (error.code !== 'ENOENT') throw error;
    return null;
  });
  const zip = existingBytes ? await JSZip.loadAsync(existingBytes) : null;
  const theme = zip ? await readTheme(zip) : OFFICE_COLORS;
  if (existingBytes) await wb.xlsx.load(existingBytes);
  else {
    wb.creator = 'MarkPilot Studio for Antigravity';
    wb.modified = new Date();
  }

  const stylesMap = univerData.styles || {};
  const order = Array.isArray(univerData.sheetOrder) && univerData.sheetOrder.length
    ? univerData.sheetOrder
    : Object.keys(univerData.sheets || {});

  const originalSheets = wb.worksheets;
  const assigned = new Set();
  const sheetPairs = [...new Set(order)].map((id) => [id, univerData.sheets?.[id]]).filter(([, sheet]) => sheet)
    .map(([id, sheet]) => {
      const match = /^sheet_(\d+)$/.exec(id);
      const ws = match && wb.getWorksheet(Number(match[1]));
      if (ws) assigned.add(ws);
      return { ws, sheet };
    });
  for (const pair of sheetPairs) {
    if (pair.ws || !pair.sheet.name) continue;
    const ws = worksheetByName(wb, pair.sheet.name);
    if (ws && !assigned.has(ws)) {
      pair.ws = ws;
      assigned.add(ws);
    }
  }
  if (!univerData.readWindow) {
    for (const ws of originalSheets) {
      if (!assigned.has(ws)) wb.removeWorksheet(ws.id);
    }
  }
  const renamed = renameWorksheets(wb, sheetPairs.filter(({ ws }) => ws).map(({ ws, sheet }) => [ws, sheet.name]));
  updateSheetFormulas(wb, renamed);
  const sharedFormulas = collectSharedFormulas(wb);
  for (const [index, pair] of sheetPairs.entries()) {
    const ws = pair.ws || wb.addWorksheet(pair.sheet.name || 'Sheet');
    if (!univerData.readWindow) ws.orderNo = index + 1;
    reconcileSheet(ws, pair.sheet, stylesMap, theme, window, renamed);
  }
  reconcileSharedFormulas(sharedFormulas);
  if (!wb.worksheets.length) wb.addWorksheet('Sheet1');
  const bytes = await serializeWorkbook(wb, zip, originalSheets, renamed);
  await writeFileAtomic(canon, bytes);
  return { bytes, revision: makeRevision('xlsx', bytes) };
}

/**
 * Structured AI / programmatic edits on `.xlsx` / `.csv` files.
 */
export async function applyAiSpreadsheetEdits({
  filePath,
  baseRevision,
  createIfMissing = false,
  sheetName,
  addSheets = [],
  deleteSheets = [],
  renameSheets = [],
  cells = [],
  table = null,
  merges = [],
  columnWidths = {},
  rowHeights = {},
  clearRanges = [],
  freezePane,
  autoFilter,
}) {
  const canon = canonicalizePath(filePath);
  const exists = fs.existsSync(canon);
  if (!exists && !createIfMissing) {
    throw new Error(`Spreadsheet does not exist: ${canon} (pass createIfMissing: true to create it)`);
  }

  let beforeBytes = Buffer.alloc(0);
  let beforePreview = '(new spreadsheet)';
  let beforeRev = 'rev1:xlsx:0:new';

  const wb = new ExcelJS.Workbook();
  let zip = null;
  if (exists) {
    const current = await readSpreadsheet(canon);
    if (baseRevision && baseRevision !== current.revision) {
      throw new Error(`Revision conflict on ${path.basename(canon)}: expected ${baseRevision}, got ${current.revision}`);
    }
    beforeBytes = current.rawBytes;
    beforePreview = current.preview;
    beforeRev = current.revision;
    if (current.format === 'xlsx') {
      await wb.xlsx.load(beforeBytes);
      zip = await JSZip.loadAsync(beforeBytes);
    } else {
      const ws = wb.addWorksheet('Sheet1');
      const firstSheet = Object.values(current.univerData.sheets)[0];
      for (const [r, rowObj] of Object.entries(firstSheet?.cellData || {})) {
        for (const [c, uCell] of Object.entries(rowObj || {})) {
          ws.getCell(Number(r) + 1, Number(c) + 1).value = uCell.f ? { formula: uCell.f.replace(/^=/, '') } : uCell.v;
        }
      }
    }
  }

  const originalSheets = wb.worksheets;
  for (const delName of deleteSheets) {
    const target = worksheetByName(wb, delName);
    if (target) wb.removeWorksheet(target.id);
  }

  for (const s of addSheets) {
    const name = typeof s === 'string' ? s : s.name;
    if (name && !wb.getWorksheet(name)) {
      wb.addWorksheet(name);
    }
  }

  const renameTargets = renameSheets.map(({ from, to }) => {
    const ws = from && worksheetByName(wb, from);
    if (!ws || typeof to !== 'string' || !to.trim()) {
      throw studioError('STUDIO_BAD_REQUEST', `Invalid worksheet rename: ${from} → ${to}`);
    }
    return [ws, to];
  });
  if (new Set(renameTargets.map(([ws]) => ws)).size !== renameTargets.length) {
    throw studioError('STUDIO_BAD_REQUEST', 'A worksheet can only be renamed once per edit.');
  }
  const renamed = renameWorksheets(wb, renameTargets);
  updateSheetFormulas(wb, renamed);
  const sharedFormulas = collectSharedFormulas(wb);

  const ensureSheet = (name) => {
    if (name) {
      return worksheetByName(wb, name) || worksheetByName(wb, renamed.get(String(name).toLowerCase()) || name) || wb.addWorksheet(name);
    }
    return wb.worksheets[0] || wb.addWorksheet('Sheet1');
  };

  for (const range of clearRanges) {
    const { sheet, bounds } = a1Selection(range);
    const ws = ensureSheet(sheet ?? sheetName);
    ws.eachRow((row) => {
      if (row.number - 1 < bounds.startRow || row.number - 1 > bounds.endRow) return;
      row.eachCell((cell, column) => {
        if (cell.master === cell && inWindow(bounds, row.number - 1, column - 1)) cell.value = null;
      });
    });
  }

  // Optional 2D table block insertion: { sheet?, startCell: "A1", headers?: [...], rows: [[...]], headerStyle?: true }
  if (table && Array.isArray(table.rows)) {
    const ws = ensureSheet(table.sheet || sheetName);
    const origin = parseA1Address(table.startCell || 'A1');
    let rCursor = origin.row;

    if (Array.isArray(table.headers) && table.headers.length > 0) {
      table.headers.forEach((h, idx) => {
        const cell = ws.getCell(rCursor + 1, origin.col + idx + 1);
        cell.value = h;
        cell.font = { bold: true, color: { argb: 'FF0F172A' }, size: 11 };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      });
      ws.getRow(rCursor + 1).height = 24;
      rCursor++;
    }

    for (const rowVals of table.rows) {
      if (!Array.isArray(rowVals)) continue;
      rowVals.forEach((v, idx) => {
        const cell = ws.getCell(rCursor + 1, origin.col + idx + 1);
        if (typeof v === 'string' && v.startsWith('=')) {
          cell.value = { formula: v.slice(1) };
        } else {
          cell.value = v;
        }
      });
      rCursor++;
    }
  }

  // Individual cell patches
  for (const patch of cells) {
    const ws = ensureSheet(patch.sheet || sheetName);
    const { row, col } = parseA1Address(patch.address);
    const cell = ws.getCell(row + 1, col + 1);

    if (patch.formula !== undefined) {
      const f = String(patch.formula || '').trim().replace(/^=/, '');
      const result = patch.result ?? patch.value;
      cell.value = f
        ? { formula: f, ...(result !== undefined ? { result } : {}) }
        : (patch.value ?? null);
    } else if (patch.value !== undefined) {
      if (typeof patch.value === 'string' && patch.value.startsWith('=')) {
        cell.value = { formula: patch.value.slice(1) };
      } else {
        cell.value = patch.value;
      }
    }

    if (patch.style && typeof patch.style === 'object') {
      const st = patch.style;
      cell.style = { ...cell.style };
      if (st.bold !== undefined || st.italic !== undefined || st.color || st.fontSize || st.fontName) {
        cell.font = {
          ...(cell.font || {}),
          ...(st.fontName ? { name: st.fontName } : {}),
          ...(st.fontSize ? { size: Number(st.fontSize) } : {}),
          ...(st.bold !== undefined ? { bold: !!st.bold } : {}),
          ...(st.italic !== undefined ? { italic: !!st.italic } : {}),
          ...(st.color ? { color: { argb: hexToArgb(st.color) } } : {}),
        };
      }
      if (st.fill) {
        const argb = hexToArgb(st.fill);
        if (argb) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb } };
      }
      if (st.numFmt) cell.numFmt = st.numFmt;
      if (st.align || st.valign || st.wrapText !== undefined) {
        cell.alignment = {
          ...(cell.alignment || {}),
          ...(st.align ? { horizontal: st.align } : {}),
          ...(st.valign ? { vertical: st.valign } : {}),
          ...(st.wrapText !== undefined ? { wrapText: !!st.wrapText } : {}),
        };
      }
    }
  }

  // Column widths: { "A": 22, "B": 16 }
  if (columnWidths && typeof columnWidths === 'object') {
    const ws = ensureSheet(sheetName);
    for (const [colKey, w] of Object.entries(columnWidths)) {
      const cIdx = /^\d+$/.test(colKey) ? Number(colKey) : letterToColIndex(colKey) + 1;
      if (cIdx >= 1 && Number.isFinite(Number(w))) {
        ws.getColumn(cIdx).width = Number(w);
      }
    }
  }

  for (const [row, value] of Object.entries(rowHeights || {})) {
    const r = Number(row);
    const height = Number(value);
    if (Number.isSafeInteger(r) && r >= 1 && r <= MAX_EXCEL_ROWS && Number.isFinite(height) && height > 0) {
      ensureSheet(sheetName).getRow(r).height = height;
    }
  }

  const viewChanges = new Set();
  if (freezePane) {
    const { row = 0, column = 0, sheet } = freezePane;
    if (!Number.isSafeInteger(row) || row < 0 || row >= MAX_EXCEL_ROWS ||
        !Number.isSafeInteger(column) || column < 0 || column >= MAX_EXCEL_COLUMNS) {
      throw studioError('STUDIO_BAD_REQUEST', 'Freeze pane row and column must be valid split counts.');
    }
    const ws = ensureSheet(sheet ?? sheetName);
    const [currentView, ...otherViews] = ws.views || [];
    ws.views = [{
      ...currentView, state: row || column ? 'frozen' : 'normal',
      xSplit: column, ySplit: row, topLeftCell: `${colIndexToLetter(column)}${row + 1}`,
    }, ...otherViews];
    viewChanges.add(ws);
  }

  const filterChanges = new Set();
  if (autoFilter !== undefined) {
    const range = typeof autoFilter === 'string' ? autoFilter : autoFilter?.range;
    const selection = range ? a1Selection(range) : null;
    const ws = ensureSheet(selection?.sheet ?? autoFilter?.sheet ?? sheetName);
    ws.autoFilter = selection ? rangeAddress(selection.bounds) : null;
    filterChanges.add(ws);
  }

  // Merges: ["A1:D1"]
  for (const mRange of merges) {
    const ws = ensureSheet(sheetName);
    try {
      ws.mergeCells(mRange);
    } catch {
      // ignore already merged
    }
  }

  if (wb.worksheets.length === 0) {
    wb.addWorksheet('Sheet1');
  }

  reconcileSharedFormulas(sharedFormulas);
  const ext = path.extname(canon).toLowerCase();
  let afterBytes;
  if (ext === '.csv' || ext === '.tsv') {
    evaluateWorkbookFormulas(wb);
    const sep = ext === '.tsv' ? '\t' : ',';
    const ws = wb.worksheets[0];
    const rows = [];
    ws.eachRow({ includeEmpty: true }, (row) => {
      const vals = [];
      for (let c = 1; c <= ws.columnCount; c++) {
        const { v, f } = extractExcelCellPrimitive(row.getCell(c));
        vals.push(f || (v ?? ''));
      }
      rows.push(vals);
    });
    afterBytes = Buffer.from(serializeDelimitedText(rows, sep), 'utf8');
  } else {
    afterBytes = await serializeWorkbook(wb, zip, originalSheets, renamed, viewChanges, filterChanges);
  }

  await writeFileAtomic(canon, afterBytes);
  const afterRead = await readSpreadsheet(canon);
  if (ext === '.csv' || ext === '.tsv') {
    const sheet = Object.values(afterRead.univerData.sheets)[0];
    wb.worksheets[0].eachRow((row) => row.eachCell((cell, column) => {
      const entry = sheet.cellData[row.number - 1]?.[column - 1];
      if (entry?.f && cell.result != null) entry.v = cell.result;
    }));
    afterRead.preview = formatUniverPreview(afterRead.univerData);
  }

  return {
    filePath: canon,
    baseRevision: beforeRev,
    revision: afterRead.revision,
    beforeBytes,
    afterBytes,
    beforePreview,
    afterPreview: afterRead.preview,
    univerData: afterRead.univerData,
  };
}

export function formatUniverPreview(univerData, maxRowsPerSheet = 40, window = univerData.readWindow?.range) {
  const lines = [];
  const order = univerData.sheetOrder || Object.keys(univerData.sheets || {});
  for (const id of order) {
    const sheet = univerData.sheets?.[id];
    if (!sheet) continue;
    lines.push(`### Sheet: ${sheet.name}`);
    const rKeys = Object.keys(sheet.cellData || {}).map(Number).filter(Number.isFinite).sort((a, b) => a - b);
    if (rKeys.length === 0) {
      lines.push('(empty sheet)\n');
      continue;
    }
    const firstRow = window?.startRow ?? 0;
    const firstColumn = window?.startColumn ?? 0;
    const maxR = Math.min(window?.endRow ?? rKeys.at(-1), firstRow + maxRowsPerSheet - 1);
    let maxC = firstColumn;
    for (const r of rKeys) {
      if (r > maxR) break;
      const cKeys = Object.keys(sheet.cellData[r] || {}).map(Number).filter(Number.isFinite);
      if (cKeys.length) maxC = Math.max(maxC, ...cKeys);
    }
    maxC = window?.endColumn ?? Math.min(maxC, 15);

    const headerCols = ['Row', ...Array.from({ length: maxC - firstColumn + 1 }, (_, c) => colIndexToLetter(c + firstColumn))];
    lines.push('| ' + headerCols.join(' | ') + ' |');
    lines.push('| ' + headerCols.map(() => '---').join(' | ') + ' |');

    for (const r of rKeys) {
      if (r < firstRow) continue;
      if (r > maxR) break;
      const rowObj = sheet.cellData?.[r];
      if (!rowObj) continue;
      const cells = [String(r + 1)];
      for (let c = firstColumn; c <= maxC; c++) {
        const cell = rowObj[c];
        if (!cell) {
          cells.push('');
        } else if (cell.f) {
          cells.push(cell.v !== undefined && cell.v !== null ? `${cell.v} \`(${cell.f})\`` : `\`${cell.f}\``);
        } else {
          cells.push(String(cell.v ?? '').replace(/\|/g, '\\|').replace(/\n/g, ' '));
        }
      }
      lines.push('| ' + cells.join(' | ') + ' |');
    }
    if (rKeys[rKeys.length - 1] > maxR) {
      lines.push(`*(… ${rKeys[rKeys.length - 1] - maxR} more rows)*`);
    }
    lines.push('');
  }
  return lines.join('\n');
}
