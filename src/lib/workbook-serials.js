import { catalogBase, catalogFingerprint, commitCatalog } from './workbook-catalog.js';

function serialCell(model, original, edit) {
  if (edit) {
    const raw = edit.value;
    const text = edit.numeric ? model.styles.number(raw, original?.styleIndex ?? 0, model.date1904) : raw;
    return { raw, text, formula: edit.formula, numeric: !!edit.numeric };
  }
  return {
    raw: original.xlsxNumber ?? original.raw, text: original.text,
    formula: original.formula, numeric: original.xlsxNumber !== undefined,
    ...(original.xlsxType ? { locked: true } : {})
  };
}

// An STT scan returns only A values and the presence of displayed data in B:H.
// Content used to detect reordered records stays inside the workbook worker.
async function serialView(model, sheet, includeSignature) {
  const base = await catalogBase(model, sheet);
  const cells = Object.create(null);
  const merges = sheet.merges ?? base.merges;
  const records = [];
  let last = 0;
  function collect(address) {
    if (!/^[A-H]\d+$/.test(address)) return;
    const row = Number(address.slice(1));
    if (row < 5) return;
    const original = base.cells[address], edit = sheet.edits.get(address)?.value;
    if (!original && !edit) return;
    if (address[0] === 'A') {
      const cell = serialCell(model, original, edit);
      if (cell.raw !== '' || cell.locked) cells[address] = cell;
      return;
    }
    const raw = edit ? edit.value : original.xlsxNumber ?? original.raw;
    const text = edit ? edit.value : original.emptyResult ? '' : original.text;
    if (!raw && !text) return;
    if (text.trim()) {
      cells['B' + row] = { text: '1' };
      last = Math.max(last, row);
    }
    if (includeSignature) {
      const type = edit ? 's' : original.xlsxNumber !== undefined ? 'n' : original.xlsxType || 's';
      records.push([address, (edit ?? original).formula ? 'f' : type, raw, text]);
    }
  }
  for (const address in base.cells) collect(address);
  for (const address of sheet.edits.keys()) if (!base.cells[address]) collect(address);
  // A single array formula can lock cells that have no separate XML cell record.
  for (const range of base.locked) {
    if (range.c1 !== 1) continue;
    for (let r = Math.max(5, range.r1); r <= Math.min(last, range.r2); r++) {
      const cell = cells['A' + r] ??= { raw: '', text: '', formula: false, numeric: false };
      cell.locked = true;
    }
  }
  const view = {
    id: sheet.id, name: sheet.name, cells, merges,
    protected: model.readOnly || base.protected, truncated: !!base.truncatedRows
  };
  // A highlight can extend the used range to H without changing the records.
  if (includeSignature) view.signature = await catalogFingerprint(sheet, base, merges, records, Math.max(8, base.maxCol));
  return { view, last };
}

export async function readSerials(model, tabs) {
  const views = [];
  for (const { id, name } of tabs) {
    const sheet = model.get(id);
    if (sheet.name !== name) throw Error('Tên sheet đã thay đổi. Hãy kiểm tra lại STT.');
    const { view } = await serialView(model, sheet, true);
    views.push(view);
  }
  return views;
}

function serialValue(value, restore, limit) {
  if (restore && value === null) return { value: '', formula: false };
  if (restore && typeof value === 'string' && value.length <= 32767 &&
      /^\s*\d*\s*$/.test(value) && !/[\v\f]/.test(value)) {
    return { value, formula: false, explicitText: true };
  }
  if (!Number.isFinite(value) || (!restore && (!Number.isInteger(value) || value < 1 || value > limit))) {
    throw Error('Giá trị STT không hợp lệ.');
  }
  return { value: String(value), formula: false, numeric: true };
}

// Validate every tab before publishing a single undoable transaction. The
// general-purpose text editor would coerce numbers and retarget merged cells.
export async function writeSerials(model, batches, restore, limit) {
  if (typeof restore !== 'boolean' || !Array.isArray(batches)) throw Error('Yêu cầu ghi STT không hợp lệ.');
  const prepared = new Map();
  for (const { id, changes } of batches) {
    const sheet = model.get(id);
    if (!/^\d/.test(sheet.name) || prepared.has(sheet) || !Array.isArray(changes)) {
      throw Error('Danh sách sheet cần ghi STT không hợp lệ.');
    }
    const { view, last } = await serialView(model, sheet, false);
    if (view.protected || view.truncated) throw Error('Không thể ghi STT trên sheet ' + sheet.name + '.');
    const merges = view.merges.filter(m => m.c1 === 1 && m.r2 >= 5);
    const before = new Map(), after = new Map();
    prepared.set(sheet, { before, after });
    for (const { r, c, value } of changes) {
      const address = 'A' + r;
      if (c !== 1 || !Number.isInteger(r) || r < 5 || r > last || after.has(address)) {
        throw Error('Vị trí ghi STT không hợp lệ trên sheet ' + sheet.name + '.');
      }
      const current = view.cells[address];
      if (current?.formula || current?.locked || merges.some(m => m.r1 <= r && r <= m.r2) ||
          (current && !current.numeric && !/^\s*\d*\s*$/.test(current.raw))) {
        throw Error('Không thể sửa STT tại ' + sheet.name + '!' + address + '.');
      }
      const old = sheet.edits.get(address);
      before.set(address, old);
      after.set(address, { ...old, value: serialValue(value, restore, limit) });
    }
  }
  return commitCatalog(model, prepared);
}
