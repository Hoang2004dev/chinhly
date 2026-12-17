import {
  RED,
  cellInGrid,
  colToLetters,
  columnCells,
  columnIndex,
  consecutiveRows,
  fmt,
  makePlan,
  parseCell,
  rng,
  rowHas,
} from './sheet-ops.js';

export const DEFAULT_ELLIPSIS_COLUMNS = ['B', 'C', 'D', 'F', 'H'];
const ELLIPSIS_RE = /\.{3}|\u2026/;

const EPOCH_UTC_MS = Date.UTC(1899, 11, 30);
const MONTH_YEAR_RE = /^\d{1,2}\s*[/.-]\s*\d{2,4}$/;
const YEAR_ONLY_RE = /^\d{4}$/;
const DMY_RE = /^(\d{1,2})\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*(\d{2,4})$/;
const YMD_RE = /^(\d{4})\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*(\d{1,2})$/;
const VN_DATE_RE = /^(?:ngày\s+)?(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})$/i;

function cellText(data = {}) {
  if ('formattedValue' in data) return String(data.formattedValue);
  const entered = data.userEnteredValue || {};
  const value = data.effectiveValue ?? ('formulaValue' in entered ? {} : entered);
  if ('numberValue' in value) {
    const n = value.numberValue;
    return Number.isInteger(n) ? String(Math.trunc(n)) : String(n);
  }
  return String(value.stringValue || '');
}

function redRequests(sheetId, column, rows) {
  return [...consecutiveRows([...rows].sort((a, b) => a - b))].map(block =>
    fmt(rng(sheetId, block[0], block[block.length - 1] + 1, column, column + 1),
      { backgroundColorStyle: { rgbColor: RED } }, ['backgroundColorStyle']),
  );
}

function formatUtcDate(ms) {
  const d = new Date(ms);
  const dd = String(d.getUTCDate()).padStart(2, '0');
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const yyyy = String(d.getUTCFullYear()).padStart(4, '0');
  return `${dd}/${mm}/${yyyy}`;
}

function validUtcDateMs(year, month, day) {
  if (month < 1 || month > 12 || day < 1 || day > 31 || year < 1 || year > 9999) return null;
  const ms = Date.UTC(year, month - 1, day);
  const d = new Date(ms);
  if (d.getUTCFullYear() !== year || d.getUTCMonth() !== month - 1 || d.getUTCDate() !== day) {
    return null;
  }
  return ms;
}

export function planSymbolNumbers(tab, grid, options, raw = []) {
  const sheetId = tab.sheetId;
  const name = tab.title;
  const address = options.cell;
  const [firstRow, column] = parseCell(address);
  if (!cellInGrid(tab, firstRow, column)) {
    return makePlan(sheetId, name, `Ô bắt đầu ${address} nằm ngoài tab`, [], 'BỎ QUA');
  }
  let stop = firstRow;
  for (let r = raw.length - 1; r >= firstRow; r--) {
    if (rowHas(raw[r])) {
      stop = r + 1;
      break;
    }
  }
  const cells = new Map(columnCells(grid, firstRow, column));
  const letter = colToLetters(column);

  const issues = new Map();
  let previous = null;
  let sameNumberSeen = new Map();
  for (let row = firstRow; row < stop; row++) {
    const text = cellText(cells.get(row) || {}).trim();
    if (!text) {
      issues.set(row, { cell: `${letter}${row + 1}`, value: '', reason: 'Ô số, ký hiệu trống.' });
      continue;
    }
    const match = /^([0-9]+)([a-zA-ZđĐ]*)/.exec(text);
    if (!match) continue;
    const number = Number(match[1]);
    const suffix = match[2].toLowerCase();
    const token = match[0];
    if (previous !== null) {
      if (number < previous.number) {
        if (!issues.has(previous.row)) {
          issues.set(previous.row, {
            cell: `${letter}${previous.row + 1}`,
            value: previous.text,
            reason: `Số đầu ${previous.token} không nhỏ hơn số kế tiếp ${token} ở ${letter}${row + 1}.`,
          });
        }
        issues.set(row, {
          cell: `${letter}${row + 1}`,
          value: text,
          reason: `Số đầu ${token} không lớn hơn số trước ${previous.token} ở ${letter}${previous.row + 1}.`,
        });
        sameNumberSeen = new Map([[suffix, [row, text, token]]]);
      } else if (number === previous.number) {
        if (sameNumberSeen.has(suffix)) {
          const [dupRow, dupText, dupToken] = sameNumberSeen.get(suffix);
          if (!issues.has(dupRow)) {
            issues.set(dupRow, {
              cell: `${letter}${dupRow + 1}`,
              value: dupText,
              reason: `Số đầu ${dupToken} trùng lặp với ${token} ở ${letter}${row + 1}.`,
            });
          }
          issues.set(row, {
            cell: `${letter}${row + 1}`,
            value: text,
            reason: `Số đầu ${token} không lớn hơn số trước ${dupToken} ở ${letter}${dupRow + 1}.`,
          });
        } else {
          sameNumberSeen.set(suffix, [row, text, token]);
        }
      } else {
        sameNumberSeen = new Map([[suffix, [row, text, token]]]);
      }
    } else {
      sameNumberSeen.set(suffix, [row, text, token]);
    }
    previous = { row, number, text, token };
  }

  const ordered = [...issues.keys()].sort((a, b) => a - b).map(r => issues.get(r));
  const requests = redRequests(sheetId, column, issues.keys());
  return makePlan(sheetId, name, `Từ ${address}, phát hiện ${ordered.length} ô lỗi.`, requests, 'OK', ordered);
}

export function parseDateCell(data = {}) {
  const entered = data.userEnteredValue || {};
  const value = data.effectiveValue ?? ('formulaValue' in entered ? {} : entered);
  const writable = 'stringValue' in entered || 'numberValue' in entered;
  const numberType = data.effectiveFormat?.numberFormat?.type;
  const formatted = cellText(data).trim();

  if ('numberValue' in value && (numberType === 'DATE' || numberType === 'DATE_TIME')) {
    if (MONTH_YEAR_RE.test(formatted) || YEAR_ONLY_RE.test(formatted)) {
      return { dateMs: null, replacement: null, writable, error: '' };
    }
    const dateMs = EPOCH_UTC_MS + Math.trunc(value.numberValue) * 86400000;
    const normalized = formatUtcDate(dateMs);
    const replacement = writable && formatted !== normalized ? normalized : null;
    return { dateMs, replacement, writable, error: '' };
  }

  const text = formatted;
  if (!text || MONTH_YEAR_RE.test(text) || YEAR_ONLY_RE.test(text)) {
    return { dateMs: null, replacement: null, writable, error: '' };
  }

  let year;
  let month;
  let day;
  let m;
  if ((m = DMY_RE.exec(text))) {
    day = Number(m[1]);
    month = Number(m[2]);
    const rawYear = Number(m[3]);
    year = m[3].length === 2 ? (rawYear >= 50 ? 1900 + rawYear : 2000 + rawYear) : rawYear;
  } else if ((m = YMD_RE.exec(text))) {
    year = Number(m[1]);
    month = Number(m[2]);
    day = Number(m[3]);
  } else if ((m = VN_DATE_RE.exec(text))) {
    day = Number(m[1]);
    month = Number(m[2]);
    year = Number(m[3]);
  } else {
    return { dateMs: null, replacement: null, writable, error: '' };
  }

  const dateMs = validUtcDateMs(year, month, day);
  if (dateMs === null) {
    return { dateMs: null, replacement: null, writable, error: `Ngày không hợp lệ: ${text}.` };
  }
  const normalized = formatUtcDate(dateMs);
  const replacement = writable && text !== normalized ? normalized : null;
  return { dateMs, replacement, writable, error: '' };
}

export function planDates(tab, grid, options, raw = []) {
  const sheetId = tab.sheetId;
  const name = tab.title;
  const address = options.cell;
  const [firstRow, column] = parseCell(address);
  if (!cellInGrid(tab, firstRow, column)) {
    return makePlan(sheetId, name, `Ô bắt đầu ${address} nằm ngoài tab`, [], 'BỎ QUA');
  }
  let stop = firstRow;
  for (let r = raw.length - 1; r >= firstRow; r--) {
    if (rowHas(raw[r])) {
      stop = r + 1;
      break;
    }
  }
  const cells = new Map(columnCells(grid, firstRow, column));
  const letter = colToLetters(column);

  const edits = new Map();
  const issues = new Map();
  let previous = null;

  for (let row = firstRow; row < stop; row++) {
    const data = cells.get(row) || {};
    const { dateMs, replacement, error } = parseDateCell(data);
    if (error) {
      issues.set(row, { cell: `${letter}${row + 1}`, value: cellText(data).trim(), reason: error });
      continue;
    }
    if (dateMs === null) {
      if (!cellText(data).trim()) {
        issues.set(row, { cell: `${letter}${row + 1}`, value: '', reason: 'Ô ngày tháng trống.' });
      }
      continue;
    }
    if (replacement !== null) edits.set(row, replacement);
    const display = replacement || formatUtcDate(dateMs);
    if (previous !== null) {
      const [prevRow, prevMs, prevText] = previous;
      if (dateMs < prevMs) {
        if (!issues.has(prevRow)) {
          issues.set(prevRow, {
            cell: `${letter}${prevRow + 1}`,
            value: prevText,
            reason: `Ngày ${prevText} lớn hơn ngày kế tiếp ${display} ở ${letter}${row + 1}.`,
          });
        }
        issues.set(row, {
          cell: `${letter}${row + 1}`,
          value: display,
          reason: `Ngày ${display} nhỏ hơn ngày trước ${prevText} ở ${letter}${prevRow + 1}.`,
        });
      }
    }
    previous = [row, dateMs, display];
  }

  const requests = [];
  for (const block of consecutiveRows([...edits.keys()].sort((a, b) => a - b))) {
    requests.push({
      updateCells: {
        start: { sheetId, rowIndex: block[0], columnIndex: column },
        rows: block.map(row => ({ values: [{ userEnteredValue: { stringValue: edits.get(row) } }] })),
        fields: 'userEnteredValue',
      },
    });
  }
  requests.push(...redRequests(sheetId, column, issues.keys()));
  const ordered = [...issues.keys()].sort((a, b) => a - b).map(r => issues.get(r));
  return makePlan(sheetId, name, `Từ ${address}, chuẩn hóa ${edits.size} ô, phát hiện ${ordered.length} ô lỗi.`, requests, 'OK', ordered);
}

export function planAuthors(tab, grid, options, raw = []) {
  const sheetId = tab.sheetId;
  const name = tab.title;
  const address = options.cell;
  const [firstRow, column] = parseCell(address);
  if (!cellInGrid(tab, firstRow, column)) {
    return makePlan(sheetId, name, `Ô bắt đầu ${address} nằm ngoài tab`, [], 'BỎ QUA');
  }
  const phrase = String(options.phrase || '').trim();
  if (!phrase) throw Error('Nhập tên xã hoặc cụm từ cần tìm.');
  const expected = phrase.normalize('NFC').toLowerCase();
  let stop = firstRow;
  for (let r = raw.length - 1; r >= firstRow; r--) {
    if (rowHas(raw[r])) {
      stop = r + 1;
      break;
    }
  }
  const cells = new Map(columnCells(grid, firstRow, column));
  const letter = colToLetters(column);

  const issues = new Map();
  for (let row = firstRow; row < stop; row++) {
    const value = String(cells.get(row)?.formattedValue || '');
    if (!value.normalize('NFC').toLowerCase().includes(expected)) {
      const reason = value.trim() ? `Thiếu cụm từ “${phrase}”.` : 'Ô tác giả trống.';
      issues.set(row, { cell: `${letter}${row + 1}`, value, reason });
    }
  }

  const ordered = [...issues.keys()].sort((a, b) => a - b).map(r => issues.get(r));
  const requests = redRequests(sheetId, column, issues.keys());
  return makePlan(sheetId, name, `Từ ${address}, phát hiện ${ordered.length} ô lỗi.`, requests, 'OK', ordered);
}

/**
 * Parse and validate column list for ellipsis checks (defaults to B, C, D, F, H).
 */
export function parseEllipsisColumns(columns = DEFAULT_ELLIPSIS_COLUMNS) {
  const rawList = Array.isArray(columns)
    ? columns
    : String(columns ?? '').split(/[\s,;]+/);
  const seen = new Set();
  const out = [];
  for (const token of rawList) {
    const clean = String(token || '').trim().toUpperCase().replaceAll('$', '');
    if (!clean) continue;
    if (!/^[A-Z]{1,3}$/.test(clean)) {
      throw Error(`Tên cột không hợp lệ: “${token}”. Nhập chữ cái cột từ A đến ZZZ.`);
    }
    if (!seen.has(clean)) {
      seen.add(clean);
      out.push(clean);
    }
  }
  if (!out.length) {
    throw Error('Nhập ít nhất một cột cần kiểm tra ký tự 3 chấm, ví dụ B, C, D, F, H.');
  }
  return out;
}

/**
 * Detect cells containing `...` or `…` across specified columns starting at `first_row`.
 */
export function planEllipsis(tab, shown = [], options = {}) {
  const sheetId = tab.sheetId;
  const name = tab.title;
  const columns = parseEllipsisColumns(options.columns ?? DEFAULT_ELLIPSIS_COLUMNS);
  const firstRowNum = Number(options.first_row ?? 5);
  if (!Number.isInteger(firstRowNum) || firstRowNum < 1 || firstRowNum > 10000000) {
    throw Error('Hàng bắt đầu phải là số nguyên từ 1 đến 10000000.');
  }
  const startRow = firstRowNum - 1;
  const colIndexes = columns.map(columnIndex);
  const targetCols = colIndexes.filter(col => cellInGrid(tab, startRow, col));
  if (!targetCols.length) {
    return makePlan(sheetId, name, `Các cột ${columns.join(', ')} từ hàng ${firstRowNum} nằm ngoài tab`, [], 'BỎ QUA');
  }

  let stop = startRow;
  for (let r = shown.length - 1; r >= startRow; r--) {
    if (rowHas(shown[r])) {
      stop = r + 1;
      break;
    }
  }

  const issues = [];
  const rowsByCol = new Map();
  for (let row = startRow; row < stop; row++) {
    const rowValues = shown[row] || [];
    for (const col of targetCols) {
      if (col >= rowValues.length) continue;
      const text = String(rowValues[col] ?? '');
      const match = ELLIPSIS_RE.exec(text);
      if (!match) continue;
      const addr = `${colToLetters(col)}${row + 1}`;
      issues.push({
        cell: addr,
        value: text.trim() || text,
        reason: `Ô chứa ký tự “${match[0]}”.`,
      });
      if (!rowsByCol.has(col)) rowsByCol.set(col, []);
      rowsByCol.get(col).push(row);
    }
  }

  const requests = [];
  for (const col of targetCols) {
    const rows = rowsByCol.get(col);
    if (rows?.length) {
      requests.push(...redRequests(sheetId, col, rows));
    }
  }
  const detail = `${columns.join(', ')} từ hàng ${firstRowNum}: phát hiện ${issues.length} ô lỗi.`;
  return makePlan(sheetId, name, detail, requests, 'OK', issues);
}
