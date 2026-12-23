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

export function readFolio(data = {}) {
  const entered = data.userEnteredValue || {};
  const value = data.effectiveValue ?? ('formulaValue' in entered ? {} : entered);
  const text = 'formattedValue' in data ? String(data.formattedValue) : String(Object.values(value)[0] ?? '');
  const numberType = data.effectiveFormat?.numberFormat?.type;
  if ('numberValue' in value && (numberType === 'DATE' || numberType === 'DATE_TIME' || numberType === 'TIME')) {
    return { text, start: null, end: null, writable: false, error: 'Ô đang lưu ngày hoặc giờ, cần kiểm tra lại số tờ.', normalized: null };
  }
  let source;
  if ('numberValue' in value) {
    const number = value.numberValue;
    source = Number.isInteger(number) ? String(Math.trunc(number)) : String(number);
  } else {
    source = String(value.stringValue || '');
  }
  const trimmed = source.trim();
  if (!trimmed && (!Object.keys(value).length || 'stringValue' in value)) {
    return { text, start: null, end: null, writable: false, error: 'Ô số tờ trống.', normalized: null };
  }
  const match = /^([0-9]+)(?:\s*[-\u2013\u2014\u2212\u2011\u2012]\s*([0-9]+))?$/.exec(trimmed);
  const list = /^[0-9]+[A-Za-z]?(?:\s*,\s*[0-9]+[A-Za-z]?)+$/.test(trimmed);
  if (!match && !list) {
    return { text, start: null, end: null, writable: false, error: 'Sai định dạng. Cần số nguyên, khoảng như 2-5 hoặc danh sách như 1A, 2, 3.', normalized: null };
  }
  const rawGroups = list
    ? trimmed.split(/\s*,\s*/).map(page => page.replace(/[A-Za-z]$/, ''))
    : [match[1], match[2]].filter(g => g !== undefined);
  const digits = rawGroups.map(n => n.replace(/^0+/, '') || '0');
  if (digits.some(n => n.length > 3 || Number(n) > 500)) {
    return { text, start: null, end: null, writable: false, error: 'Số tờ vượt quá 500.', normalized: null };
  }
  if (digits.includes('0')) {
    return { text, start: null, end: null, writable: false, error: 'Số tờ phải bắt đầu từ 1.', normalized: null };
  }
  const numbers = digits.map(Number);
  const start = numbers[0];
  const end = numbers.at(-1);
  if (list && numbers.some((number, i) => i > 0 && number < numbers[i - 1])) {
    return { text, start: null, end: null, writable: false, error: 'Số tờ trong danh sách phải theo thứ tự tăng dần.', normalized: null };
  }
  if (end < start) {
    return { text, start: null, end: null, writable: false, error: `Số cuối ${end} nhỏ hơn số đầu ${start}.`, normalized: null };
  }
  const writable = 'stringValue' in entered || 'numberValue' in entered;
  let normalized = null;
  if (writable && 'stringValue' in entered) {
    const canonical = list
      ? trimmed.split(/\s*,\s*/).join(', ')
      : match[2] !== undefined
        ? `${match[1]}-${match[2]}`
        : match[1];
    if (entered.stringValue !== canonical) {
      normalized = canonical;
    }
  }
  const kind = list ? 'list' : match[2] === undefined ? 'single' : 'range';
  return { text, start, end, kind, startText: match?.[1], writable, error: '', normalized };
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
  const letter = colToLetters(column);
  const issues = new Map();
  const edits = new Map();
  let previous = null;
  let next = readFolio(cells.get(firstRow) ?? {});

  for (let row = firstRow; row < stop; row++) {
    const entry = next;
    const nextRow = row + 1;
    next = nextRow < stop ? readFolio(cells.get(nextRow) ?? {}) : null;
    if (entry.error) {
      issues.set(row, { cell: `${letter}${row + 1}`, value: entry.text, reason: entry.error });
      continue;
    }
    const { start, text } = entry;
    let { end, normalized } = entry;
    if (previous !== null) {
      const [prevRow, prevEnd, prevText] = previous;
      if (start < prevEnd) {
        if (!issues.has(prevRow)) {
          issues.set(prevRow, {
            cell: `${letter}${prevRow + 1}`,
            value: prevText,
            reason: `Số cuối ${prevEnd} lớn hơn số đầu ${start} ở ${letter}${row + 1}.`,
          });
        }
        issues.set(row, {
          cell: `${letter}${row + 1}`,
          value: text,
          reason: `Số đầu ${start} nhỏ hơn số cuối ${prevEnd} ở ${letter}${prevRow + 1}.`,
        });
      } else if (start === prevEnd) {
        if (!issues.has(prevRow)) {
          issues.set(prevRow, {
            cell: `${letter}${prevRow + 1}`,
            value: prevText,
            reason: `Số cuối ${prevEnd} trùng với số đầu ${start} ở ${letter}${row + 1}.`,
          });
        }
        issues.set(row, {
          cell: `${letter}${row + 1}`,
          value: text,
          reason: `Số đầu ${start} trùng với số cuối ${prevEnd} ở ${letter}${prevRow + 1}.`,
        });
      }
    }
    if (!issues.has(row)) {
      if (entry.writable && next && !next.error && next.start > start) {
        const missingEnd = entry.kind === 'single' && next.start > start + 1;
        const sharedBoundary = entry.kind === 'range' && end === next.start;
        if (missingEnd || sharedBoundary) {
          end = next.start - 1;
          normalized = end === start ? entry.startText : `${entry.startText}-${end}`;
        }
      }
      if (normalized !== null) edits.set(row, normalized);
    }
    previous = [row, end, text];
  }

  for (const row of issues.keys()) {
    edits.delete(row);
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
  const orderedRows = [...issues.keys()].sort((a, b) => a - b);
  if (options.highlight_errors !== false) {
    for (const block of consecutiveRows(orderedRows)) {
      requests.push(
        fmt(rng(sheetId, block[0], block[block.length - 1] + 1, column, column + 1),
          { backgroundColorStyle: { rgbColor: RED } }, ['backgroundColorStyle']),
      );
    }
  }
  const orderedIssues = orderedRows.map(row => issues.get(row));
  const detail = `Từ ${address}, chuẩn hóa ${edits.size} ô, phát hiện ${orderedIssues.length} ô lỗi.`;
  return makePlan(sheetId, name, detail, requests, 'OK', orderedIssues);
}
