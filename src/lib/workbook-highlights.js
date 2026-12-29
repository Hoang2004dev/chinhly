import { catalogBase, catalogFingerprint, commitCatalog } from './workbook-catalog.js';
import { ref } from './workbook-xml.js';

const HIGHLIGHT = '#EA3323';
const TARGET_COLUMNS = [1, 2, 3, 6, 8];
const LAST_TARGET = Math.max(...TARGET_COLUMNS);
const BUILTIN_DATES = {14:'dd/mm/yyyy',15:'dd-mmm-yy',16:'dd-mmm',17:'mmm-yy',22:'dd/mm/yyyy h:mm'};

// The grid normalizes Excel dates to dd/mm/yyyy. Preserve the original order,
// separator and padding for this check only. Even 01/02/2024 is ambiguous if
// the native format is mm/dd/yyyy, so report the mismatch separately.
function nonstandardDate(styles, index, displayed) {
  const parts = /^(\d\d)\/(\d\d)\/(\d{4})$/.exec(displayed);
  if (!parts) return null;
  const id = Number(styles.xfs[index]?.attrs.numFmtId);
  const format = (styles.nums.get(id) || BUILTIN_DATES[id] || '').split(';')[0]
    .toLowerCase().replace(/\[[^\]]*\]/g,'').replace(/\\(.)|"([^"]*)"/g,'$1$2');
  if (/^d{1,2}\/m{1,2}\/yyyy$/.test(format) || !/[dy]/.test(format)) return null;
  const [,dd,mm,yyyy] = parts;
  const tokens = {dd,mm,yyyy,d:String(+dd),m:String(+mm),yy:yyyy.slice(-2)};
  const numeric = /^(?:d{1,2}|m{1,2}|yy(?:yy)?)(?:[./ -]+(?:d{1,2}|m{1,2}|yy(?:yy)?)){2}$/.test(format);
  return { text:numeric ? format.replace(/d+|m+|y+/g, key => tokens[key]) : displayed, wrongDateFormat:true };
}

// Array/shared formulas and metadata can cover blank cells without a <c> tag.
function eachCell(ranges, last, visit) {
  for (const m of ranges) {
    if (m.c1 > LAST_TARGET) continue;
    for (let r = Math.max(m.r1, 5); r <= Math.min(m.r2, last); r++) {
      for (const c of TARGET_COLUMNS) if (m.c1 <= c && c <= m.c2) visit(r, c);
    }
  }
}

async function highlightView(model, sheet, detailed) {
  const base = await catalogBase(model, sheet);
  const cells = Object.create(null), records = [];
  const merges = sheet.merges ?? base.merges;
  // Styling a missing cell must not change the record fingerprint.
  const maxCol = Math.max(base.maxCol, LAST_TARGET);
  const present = { text:'1', fill:'' };
  const inherited = Object.keys(base.rowStyles).length || Object.keys(base.columnStyles).length
    ? new Uint8Array(base.maxRow + 1) : null;
  function collect(address) {
    if (!/^[A-H]\d+$/.test(address)) return;
    const r = Number(address.slice(1)), c = address.charCodeAt(0) - 64;
    if (r < 5 && !(detailed && (address === 'A3' || address === 'H4'))) return;
    if (inherited) inherited[r] = 1;
    const original = base.cells[address], patch = sheet.edits.get(address), edit = patch?.value;
    const index = original?.styleIndex ?? base.rowStyles[r] ?? base.columnStyles[c] ?? 0;
    const numeric = edit ? edit.numeric : original?.xlsxNumber !== undefined;
    let text = edit ? (numeric ? model.styles.number(edit.value, index, model.date1904) : edit.value)
      : original?.emptyResult ? '' : original?.text ?? '';
    const date = c === 3 && (numeric || (!edit && original?.numericResult)) && nonstandardDate(model.styles, index, text);
    if (date) text = date.text;
    if (detailed || TARGET_COLUMNS.includes(c)) {
      const fill = (patch?.format?.fill !== undefined ? patch.format.fill : model.styles.display(index).fill) || '';
      if (text || fill || original?.emptyResult) {
        cells[address] = { ...date, text, fill:fill.toUpperCase() };
        if (detailed && (edit ?? original)?.formula) cells[address].formula = true;
      }
    } else if (text.trim()) {
      // Keep D:E and G presence for record and merge detection.
      cells[address] = present;
    }
    const raw = edit?.value ?? original?.xlsxNumber ?? original?.raw ?? '';
    if (!raw && !text) return;
    const type = (edit ?? original).formula ? 'f' : numeric ? 'n' : edit ? 's' : original.xlsxType || 's';
    records.push([address, date ? type + '-date' : type, raw, text]);
  }
  for (const address in base.cells) collect(address);
  for (const address of sheet.edits.keys()) if (!base.cells[address]) collect(address);
  // Missing cells may inherit a solid fill from a row or column style.
  if (inherited) {
    for (let r = 5; r <= base.maxRow; r++) {
      // An entire styled column does not create records in empty rows.
      if (!inherited[r] && base.rowStyles[r] === undefined) continue;
      for (const c of TARGET_COLUMNS) {
        const index = base.rowStyles[r] ?? base.columnStyles[c];
        if (index === undefined) continue;
        const fill = model.styles.display(index).fill;
        if (!fill) continue;
        const address = ref(r, c);
        if (!base.cells[address] && !sheet.edits.has(address)) cells[address] = { text:'', fill:fill.toUpperCase() };
      }
    }
  }
  eachCell(base.locked, base.maxRow, (r, c) => {
    const cell = cells[ref(r, c)] ??= { text:'', fill:'' };
    cell.locked = true;
  });
  return {
    id:sheet.id, name:sheet.name, cells, merges, maxCol,
    ...(detailed && {date1904: !!model.date1904}),
    protected:model.readOnly || base.protected, truncated:!!base.truncatedRows,
    signature:await catalogFingerprint(sheet, base, merges, records, maxCol)
  };
}

export async function readHighlights(model, tabs) {
  const views = [];
  for (const {id, name, detailed = false} of tabs) {
    const sheet = model.get(id);
    if (sheet.name !== name) throw Error('Tên sheet đã thay đổi. Hãy kiểm tra lại trước khi tô màu.');
    views.push(await highlightView(model, sheet, detailed));
  }
  return views;
}

export async function writeHighlights(model, batches, limit) {
  if (!Array.isArray(batches)) throw Error('Yêu cầu tô màu không hợp lệ.');
  const prepared = new Map();
  for (const {id, changes, clear = false} of batches) {
    const sheet = model.get(id);
    if (!/^\d/.test(sheet.name) || prepared.has(sheet) || !Array.isArray(changes)) {
      throw Error('Danh sách sheet cần tô màu không hợp lệ.');
    }
    const base = await catalogBase(model, sheet);
    if (model.readOnly || base.protected || base.truncatedRows) throw Error('Không thể tô màu trên sheet ' + sheet.name + '.');
    // One byte per row avoids searching every merged region for each change.
    const blocked = new Uint8Array(base.maxRow + 1);
    const block = (r, c) => { blocked[r] |= 1 << (c - 1); };
    eachCell(sheet.merges ?? base.merges, base.maxRow, block);
    eachCell(base.locked, base.maxRow, block);
    const before = new Map(), after = new Map(), maxCol = { before:base.maxCol, after:base.maxCol };
    prepared.set(sheet, { before, after, maxCol });
    for (const {r, c} of changes) {
      if (!Number.isInteger(r) || r < 5 || r > limit || r > base.maxRow || !TARGET_COLUMNS.includes(c)) {
        throw Error('Vị trí tô màu không hợp lệ trên sheet ' + sheet.name + '.');
      }
      const address = ref(r, c);
      if (after.has(address) || (blocked[r] & (1 << (c - 1)))) {
        throw Error('Không thể tô màu tại ' + sheet.name + '!' + address + '.');
      }
      const index = base.cells[address]?.styleIndex ?? base.rowStyles[r] ?? base.columnStyles[c] ?? 0;
      if (!model.styles.xfs[index] || !model.styles.fills.length) throw Error('Workbook thiếu định dạng chuẩn.');
      const old = sheet.edits.get(address);
      before.set(address, old);
      after.set(address, { ...old, format:{ ...old?.format, fill:clear ? null : HIGHLIGHT } });
      maxCol.after = Math.max(maxCol.after, c);
    }
  }
  return commitCatalog(model, prepared);
}
