import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { writeFileAtomic, makeRevision, canonicalizePath } from './live-hub.mjs';

// Univer BooleanNumber: FALSE = 0, TRUE = 1
const BN_FALSE = 0;
const BN_TRUE = 1;

function argbToHex(argb) {
  if (!argb || typeof argb !== 'string') return null;
  const clean = argb.replace(/^#/, '');
  if (clean.length === 8) return '#' + clean.slice(2).toUpperCase();
  if (clean.length === 6) return '#' + clean.toUpperCase();
  return null;
}

function hexToArgb(hex) {
  if (!hex || typeof hex !== 'string') return undefined;
  const clean = hex.replace(/^#/, '').trim();
  if (clean.length === 6) return 'FF' + clean.toUpperCase();
  if (clean.length === 8) return clean.toUpperCase();
  return undefined;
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
      const rawF = val.formula || '';
      const f = rawF ? (rawF.startsWith('=') ? rawF : '=' + rawF) : null;
      let res = val.result;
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
  }
  return { v: String(val), f: null };
}

function excelStyleToUniver(cell) {
  const s = {};
  let hasAny = false;

  if (cell.font) {
    if (cell.font.name) { s.ff = cell.font.name; hasAny = true; }
    if (cell.font.size) { s.fs = Number(cell.font.size); hasAny = true; }
    if (cell.font.bold) { s.bl = BN_TRUE; hasAny = true; }
    if (cell.font.italic) { s.it = BN_TRUE; hasAny = true; }
    if (cell.font.underline) { s.ul = { s: BN_TRUE }; hasAny = true; }
    if (cell.font.strike) { s.st = { s: BN_TRUE }; hasAny = true; }
    const fg = argbToHex(cell.font.color?.argb);
    if (fg) { s.cl = { rgb: fg }; hasAny = true; }
  }

  if (cell.fill && cell.fill.type === 'pattern' && cell.fill.pattern === 'solid') {
    const bg = argbToHex(cell.fill.fgColor?.argb);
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
          cl: { rgb: argbToHex(b.color?.argb) || '#CBD5E1' },
        };
        hasBd = true;
      }
    }
    if (hasBd) { s.bd = bd; hasAny = true; }
  }

  return hasAny ? s : null;
}

function applyUniverStyleToExcelCell(cell, styleObj) {
  if (!styleObj || typeof styleObj !== 'object') return;

  const font = { ...(cell.font || {}) };
  let hasFont = false;
  if (styleObj.ff) { font.name = styleObj.ff; hasFont = true; }
  if (styleObj.fs) { font.size = Number(styleObj.fs); hasFont = true; }
  if (styleObj.bl !== undefined) { font.bold = styleObj.bl === BN_TRUE || styleObj.bl === true; hasFont = true; }
  if (styleObj.it !== undefined) { font.italic = styleObj.it === BN_TRUE || styleObj.it === true; hasFont = true; }
  if (styleObj.ul?.s) { font.underline = true; hasFont = true; }
  if (styleObj.st?.s) { font.strike = true; hasFont = true; }
  if (styleObj.cl?.rgb) {
    const argb = hexToArgb(styleObj.cl.rgb);
    if (argb) { font.color = { argb }; hasFont = true; }
  }
  if (hasFont) cell.font = font;

  if (styleObj.bg?.rgb) {
    const argb = hexToArgb(styleObj.bg.rgb);
    if (argb) {
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb },
      };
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
  if (styleObj.tb === 3) { align.wrapText = true; hasAlign = true; }
  if (hasAlign) cell.alignment = align;

  if (styleObj.n?.pattern) {
    cell.numFmt = styleObj.n.pattern;
  }

  if (styleObj.bd) {
    const border = {};
    for (const [uk, k] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) {
      const b = styleObj.bd[uk];
      if (b) {
        border[k] = {
          style: b.s === 2 ? 'medium' : b.s === 3 ? 'thick' : 'thin',
          color: { argb: hexToArgb(b.cl?.rgb) || 'FFCBD5E1' },
        };
      }
    }
    if (Object.keys(border).length > 0) cell.border = border;
  }
}

export async function readSpreadsheet(filePath) {
  const canon = canonicalizePath(filePath);
  const ext = path.extname(canon).toLowerCase();
  const rawBytes = await fsp.readFile(canon);
  const revision = makeRevision('xlsx', rawBytes);

  if (ext === '.csv' || ext === '.tsv') {
    const sep = ext === '.tsv' ? '\t' : ',';
    const grid = parseDelimitedText(rawBytes.toString('utf8'), sep);
    const cellData = {};
    let maxCol = 10;
    grid.forEach((row, rIdx) => {
      cellData[rIdx] = {};
      maxCol = Math.max(maxCol, row.length + 4);
      row.forEach((rawVal, cIdx) => {
        if (rawVal === '') return;
        const num = Number(rawVal);
        const isNum = rawVal.trim() !== '' && Number.isFinite(num) && !/^0\d+/.test(rawVal.trim());
        if (rawVal.startsWith('=')) {
          cellData[rIdx][cIdx] = { f: rawVal };
        } else {
          cellData[rIdx][cIdx] = { v: isNum ? num : rawVal };
        }
      });
    });

    const sheetId = 'sheet-1';
    const univerData = {
      id: `wb-${path.basename(canon)}`,
      name: path.basename(canon),
      appVersion: '0.6.10',
      sheetOrder: [sheetId],
      styles: {},
      sheets: {
        [sheetId]: {
          id: sheetId,
          name: path.basename(canon, ext) || 'Sheet1',
          rowCount: Math.max(100, grid.length + 30),
          columnCount: Math.max(26, maxCol),
          cellData,
          mergeData: [],
          columnData: {},
          rowData: {},
        },
      },
    };
    return {
      filePath: canon,
      format: ext.slice(1),
      revision,
      rawBytes,
      univerData,
      preview: formatUniverPreview(univerData),
    };
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(rawBytes);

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

  wb.eachSheet((ws, idx) => {
    const sheetId = `sheet_${idx}`;
    sheetOrder.push(sheetId);

    const cellData = {};
    let maxR = Math.max(ws.rowCount || 0, 50);
    let maxC = Math.max(ws.columnCount || 0, 20);

    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      const r0 = rowNumber - 1;
      maxR = Math.max(maxR, rowNumber + 25);
      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        const c0 = colNumber - 1;
        maxC = Math.max(maxC, colNumber + 8);
        // Skip slave cells in a merge if they carry duplicated reference values without independent content
        if (cell.isMerged && cell.master && cell.master.address !== cell.address) {
          const st = excelStyleToUniver(cell);
          if (st) {
            if (!cellData[r0]) cellData[r0] = {};
            cellData[r0][c0] = { s: registerStyle(st) };
          }
          return;
        }
        const { v, f } = extractExcelCellPrimitive(cell);
        const st = excelStyleToUniver(cell);
        const sId = registerStyle(st);
        if (v !== null || f !== null || sId) {
          if (!cellData[r0]) cellData[r0] = {};
          const entry = {};
          if (v !== null && v !== undefined) entry.v = v;
          if (f) entry.f = f;
          if (sId) entry.s = sId;
          cellData[r0][c0] = entry;
        }
      });
    });

    const mergeData = [];
    const mergesModel = ws.model?.merges || [];
    for (const rangeStr of mergesModel) {
      try {
        mergeData.push(parseA1Range(rangeStr));
      } catch {
        // ignore malformed merge
      }
    }

    const columnData = {};
    if (Array.isArray(ws.columns)) {
      ws.columns.forEach((col, cIdx) => {
        if (col && Number.isFinite(col.width) && col.width > 0) {
          columnData[cIdx] = { w: Math.round(col.width * 7.5) };
        }
      });
    }

    const rowData = {};
    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (Number.isFinite(row.height) && row.height > 0) {
        rowData[rowNumber - 1] = { h: Math.round(row.height * 1.33) };
      }
    });

    sheets[sheetId] = {
      id: sheetId,
      name: ws.name || `Sheet${idx}`,
      rowCount: Math.max(100, maxR),
      columnCount: Math.max(26, maxC),
      cellData,
      mergeData,
      columnData,
      rowData,
    };
  });

  if (sheetOrder.length === 0) {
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
  };

  return {
    filePath: canon,
    format: 'xlsx',
    revision,
    rawBytes,
    univerData,
    preview: formatUniverPreview(univerData),
  };
}

export async function writeSpreadsheetFromUniver(filePath, univerData) {
  const canon = canonicalizePath(filePath);
  const ext = path.extname(canon).toLowerCase();

  if (ext === '.csv' || ext === '.tsv') {
    const sep = ext === '.tsv' ? '\t' : ',';
    const firstId = univerData.sheetOrder?.[0] || Object.keys(univerData.sheets || {})[0];
    const sheet = univerData.sheets?.[firstId] || { cellData: {} };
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
  wb.creator = 'MarkPilot Studio for Antigravity';
  wb.modified = new Date();

  const stylesMap = univerData.styles || {};
  const order = Array.isArray(univerData.sheetOrder) && univerData.sheetOrder.length
    ? univerData.sheetOrder
    : Object.keys(univerData.sheets || {});

  for (const sheetId of order) {
    const uSheet = univerData.sheets?.[sheetId];
    if (!uSheet) continue;
    const ws = wb.addWorksheet(uSheet.name || 'Sheet');

    // Column widths
    if (uSheet.columnData) {
      for (const [cIdxStr, cMeta] of Object.entries(uSheet.columnData)) {
        const c1 = Number(cIdxStr) + 1;
        if (Number.isFinite(c1) && c1 >= 1 && cMeta?.w) {
          ws.getColumn(c1).width = Math.max(6, Math.round((Number(cMeta.w) / 7.5) * 10) / 10);
        }
      }
    }

    // Row heights
    if (uSheet.rowData) {
      for (const [rIdxStr, rMeta] of Object.entries(uSheet.rowData)) {
        const r1 = Number(rIdxStr) + 1;
        if (Number.isFinite(r1) && r1 >= 1 && rMeta?.h) {
          ws.getRow(r1).height = Math.max(12, Math.round((Number(rMeta.h) / 1.33) * 10) / 10);
        }
      }
    }

    // Cells
    const cellData = uSheet.cellData || {};
    for (const [rStr, rowObj] of Object.entries(cellData)) {
      const r1 = Number(rStr) + 1;
      if (!Number.isFinite(r1) || r1 < 1 || !rowObj) continue;
      for (const [cStr, uCell] of Object.entries(rowObj)) {
        const c1 = Number(cStr) + 1;
        if (!Number.isFinite(c1) || c1 < 1 || !uCell) continue;
        const excelCell = ws.getCell(r1, c1);
        if (typeof uCell.f === 'string' && uCell.f.trim()) {
          const cleanFormula = uCell.f.trim().replace(/^=/, '');
          excelCell.value = {
            formula: cleanFormula,
            ...(uCell.v !== undefined && uCell.v !== null ? { result: uCell.v } : {}),
          };
        } else if (uCell.v !== undefined && uCell.v !== null) {
          excelCell.value = uCell.v;
        }
        const stObj = typeof uCell.s === 'string' ? stylesMap[uCell.s] : uCell.s;
        if (stObj) applyUniverStyleToExcelCell(excelCell, stObj);
      }
    }

    // Merges
    if (Array.isArray(uSheet.mergeData)) {
      for (const m of uSheet.mergeData) {
        if (
          Number.isSafeInteger(m.startRow) &&
          Number.isSafeInteger(m.endRow) &&
          Number.isSafeInteger(m.startColumn) &&
          Number.isSafeInteger(m.endColumn) &&
          (m.endRow > m.startRow || m.endColumn > m.startColumn)
        ) {
          try {
            ws.mergeCells(m.startRow + 1, m.startColumn + 1, m.endRow + 1, m.endColumn + 1);
          } catch {
            // ignore overlapping merge
          }
        }
      }
    }
  }

  const arrayBuf = await wb.xlsx.writeBuffer();
  const bytes = Buffer.from(arrayBuf);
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
  cells = [],
  table = null,
  merges = [],
  columnWidths = {},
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

  for (const delName of deleteSheets) {
    const target = wb.getWorksheet(delName);
    if (target) wb.removeWorksheet(target.id);
  }

  for (const s of addSheets) {
    const name = typeof s === 'string' ? s : s.name;
    if (name && !wb.getWorksheet(name)) {
      wb.addWorksheet(name);
    }
  }

  const ensureSheet = (name) => {
    if (name) {
      return wb.getWorksheet(name) || wb.addWorksheet(name);
    }
    return wb.worksheets[0] || wb.addWorksheet('Sheet1');
  };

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
      cell.value = f
        ? { formula: f, ...(patch.value !== undefined ? { result: patch.value } : {}) }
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

  const ext = path.extname(canon).toLowerCase();
  let afterBytes;
  if (ext === '.csv' || ext === '.tsv') {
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
    afterBytes = Buffer.from(await wb.xlsx.writeBuffer());
  }

  await writeFileAtomic(canon, afterBytes);
  const afterRead = await readSpreadsheet(canon);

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

export function formatUniverPreview(univerData, maxRowsPerSheet = 40) {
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
    const maxR = Math.min(rKeys[rKeys.length - 1], maxRowsPerSheet - 1);
    let maxC = 0;
    for (const r of rKeys) {
      if (r > maxR) break;
      const cKeys = Object.keys(sheet.cellData[r] || {}).map(Number).filter(Number.isFinite);
      if (cKeys.length) maxC = Math.max(maxC, ...cKeys);
    }
    maxC = Math.min(maxC, 15);

    const headerCols = ['Row', ...Array.from({ length: maxC + 1 }, (_, c) => colIndexToLetter(c))];
    lines.push('| ' + headerCols.join(' | ') + ' |');
    lines.push('| ' + headerCols.map(() => '---').join(' | ') + ' |');

    for (let r = 0; r <= maxR; r++) {
      const rowObj = sheet.cellData?.[r];
      if (!rowObj) continue;
      const cells = [String(r + 1)];
      for (let c = 0; c <= maxC; c++) {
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
