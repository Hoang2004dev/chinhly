import {
  RED,
  cellInGrid,
  colToLetters,
  columnCells,
  consecutiveRows,
  fmt,
  makePlan,
  parseCell,
  rng,
  rowHas,
} from './sheet-ops.js';

export function readFolio(data = {}, nextStart = null) {
  const entered = data.userEnteredValue || {};
  const value = data.effectiveValue ?? ('formulaValue' in entered ? {} : entered);
  const text = 'formattedValue' in data ? String(data.formattedValue) : String(Object.values(value)[0] ?? '');
  const numberType = data.effectiveFormat?.numberFormat?.type;
  if ('numberValue' in value && (numberType === 'DATE' || numberType === 'DATE_TIME' || numberType === 'TIME')) {
    return { text, start: null, end: null, writable: false, error: 'Ô đang lưu ngày hoặc giờ, cần kiểm tra lại số tờ.', repaired: false };
  }
  let source;
  if ('numberValue' in value) {
    const number = value.numberValue;
    source = Number.isInteger(number) ? String(Math.trunc(number)) : String(number);
  } else {
    source = String(value.stringValue || '');
  }
  if (!source.trim() && (!Object.keys(value).length || 'stringValue' in value)) {
    return { text, start: null, end: null, writable: false, error: 'Ô số tờ trống.', repaired: false };
  }
  const match = /^([0-9]+)(?:\s*[-–—−‑‒]\s*([0-9]+))?$/.exec(source.trim());
  const list = /^[0-9]+[A-Za-z]?(?:\s*,\s*[0-9]+[A-Za-z]?)+$/.test(source.trim());
  if (!match && !list) {
    return { text, start: null, end: null, writable: false, error: 'Sai định dạng. Cần số nguyên, khoảng như 2-5 hoặc danh sách như 1A, 2, 3.', repaired: false };
  }
  const rawGroups = list ? source.trim().split(/\s*,\s*/).map(page => page.replace(/[A-Za-z]$/, ''))
    : [match[1], match[2]].filter(g => g !== undefined);
  const digits = rawGroups.map(n => n.replace(/^0+/, '') || '0');
  if (digits.some(n => n.length > 3 || Number(n) > 500)) {
    return { text, start: null, end: null, writable: false, error: 'Số tờ vượt quá 500.', repaired: false };
  }
  if (digits.includes('0')) {
    return { text, start: null, end: null, writable: false, error: 'Số tờ phải bắt đầu từ 1.', repaired: false };
  }
  const numbers = digits.map(Number);
  const start = numbers[0];
  const end = numbers.length > 1 ? numbers.at(-1) : null;
  if (list && numbers.some((number, i) => i > 0 && number < numbers[i - 1])) {
    return { text, start: null, end: null, writable: false, error: 'Số tờ trong danh sách phải theo thứ tự tăng dần.', repaired: false };
  }
  const writable = 'stringValue' in entered || 'numberValue' in entered;
  if (end !== null && end < start) {
    if (writable && nextStart !== null && nextStart > start) {
      return { text, start, end: nextStart - 1, writable, error: '', repaired: true };
    }
    return { text, start: null, end: null, writable, error: `Số cuối ${end} nhỏ hơn số đầu ${start}.`, repaired: false };
  }
  return { text, start, end, writable, error: '', repaired: false };
}

export function planFolios(tab, grid, options, raw = []) {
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
  const reportMissingEnd = options.report_missing_end !== false;
  const entries = [];
  let nextStart = null;
  for (let row = stop - 1; row >= firstRow; row--) {
    const entry = readFolio(cells.get(row) || {}, nextStart);
    entries.push(entry);
    nextStart = entry.start;
  }
  entries.reverse();

  const letter = colToLetters(column);
  const issues = new Map();
  const edits = new Map();
  let previous = null;

  for (let index = 0; index < entries.length; index++) {
    const entry = entries[index];
    const row = firstRow + index;
    const start = entry.start;
    let end = entry.end;
    let reason = entry.error;
    if (!reason && previous) {
      const [prevRow, prevEnd] = previous;
      if (start < prevEnd) {
        reason = `Số đầu ${start} nhỏ hơn số cuối ${prevEnd} ở ${letter}${prevRow + 1}.`;
      }
    }
    if (!reason && end === null && index + 1 < entries.length) {
      end = entries[index + 1].start;
      if (!entry.writable) {
        reason = 'Kết quả công thức chỉ có một số. Cần bổ sung mốc kết thúc trong công thức.';
      } else if (end === null) {
        if (!reportMissingEnd) continue;
        reason = 'Thiếu mốc để xác định số tờ kết thúc.';
      } else if (end < start) {
        reason = `Mốc kế tiếp ${end} nhỏ hơn số đầu ${start}.`;
      }
    }
    if (reason) {
      issues.set(row, { cell: `${letter}${row + 1}`, value: entry.text, reason });
      continue;
    }
    if (end !== null) {
      if (entry.repaired || entry.end === null) {
        edits.set(row, `${start}-${end}`);
      }
      previous = [row, end];
    }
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
  for (const block of consecutiveRows([...issues.keys()].sort((a, b) => a - b))) {
    requests.push(
      fmt(rng(sheetId, block[0], block[block.length - 1] + 1, column, column + 1),
        { backgroundColorStyle: { rgbColor: RED } }, ['backgroundColorStyle']),
    );
  }
  const detail = `Từ ${address}, chuẩn hóa ${edits.size} ô, phát hiện ${issues.size} ô lỗi.`;
  return makePlan(sheetId, name, detail, requests, 'OK', [...issues.values()]);
}
