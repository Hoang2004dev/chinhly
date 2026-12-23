// Chuẩn hóa một sheet mục lục trong tệp Excel cục bộ theo mẫu 01-01.
// Cùng quy tắc và cùng dạng báo cáo với `src-tauri/src/gsheet_catalog.rs` (Google Sheets).
// Kiểm tra (apply=false) không để lại thay đổi nào; áp dụng là MỘT giao dịch hoàn tác được.
import { CATALOG_COLUMN_WIDTHS } from './catalog-format.js';
import { catalogBase } from './workbook-catalog.js';
import { prepareRows, prepareCols } from './workbook-rows.js';
import { rowPixels, wrappedLines } from './text-lines.js';
import { pos, ref } from './workbook-xml.js';

const FONT = 'Times New Roman', FONT_SIZE = 15, FONT_PX = FONT_SIZE * 4 / 3;
const HEADER_ROWS = 4, TITLE_ROWS = 3, DATE_COL = 3, PAGE_COL = 6, NOTE_COL = 7;
const MAX_SAMPLE = 30, MAX_DELETE = 50000;
const HEADERS = ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản',
  'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú'];
const DEFAULTS = { blackText: true, whiteBackground: false, removeEmptyRows: true, trimGrid: true, hideExtraCols: false, showExtraCols: false, clearNotes: false };
const STATE = ['rowXml', 'base', 'edits', 'sizes', 'merges', 'noteParts'];

const headerKey = s => String(s).trim().split(/\s+/).join(' ').toLowerCase().replaceAll(' /', '/').replaceAll('/ ', '/');
const pad = n => String(n).padStart(2, '0');
const inside = (r, c, m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2;
const isDateSerial = n => n >= 25000 && n <= 60000;
const sample = cells => cells.slice(0, 12).join(', ') + (cells.length > 12 ? '…' : '');

function parseDmy(s) {
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s.trim());
  return m && `${pad(+m[1])}/${pad(+m[2])}/${m[3]}`;
}

function serialDate(n, date1904) {
  const d = new Date(Date.UTC(1899, 11, 30) + (Math.floor(n) + (date1904 ? 1462 : 0)) * 86400000);
  return { d: d.getUTCDate(), m: d.getUTCMonth() + 1, y: d.getUTCFullYear() };
}

/** plain | date | month (chỉ có tháng-năm) | other (app không hiển thị được đúng như Excel) */
function numberKind(styles, index) {
  const id = Number(styles.xfs[index]?.attrs.numFmtId ?? 0);
  const code = styles.nums.get(id);
  if (code === undefined) {
    if ([0, 1, 2, 3, 4, 9, 10, 49].includes(id)) return 'plain';
    return id === 17 ? 'month' : [14, 15, 16, 22].includes(id) ? 'date' : 'other';
  }
  const format = code.split(';')[0];
  if (/^(?:general|@|)$/i.test(format) || /^[0#,]+(?:\.[0#]+)?$/.test(format) || /^[0#]+(?:\.[0#]+)?%$/.test(format)) return 'plain';
  const stripped = format.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '');
  if (!/[yd]/i.test(stripped) || /e[+-]/i.test(stripped)) return 'other';
  return /d/i.test(stripped) ? 'date' : 'month';
}

/** Excel đổi "1-2" thành ngày; thứ tự ngày/tháng tùy máy nên chọn khoảng tờ tăng dần. */
function pageRange(n, kind, date1904) {
  const { d, m, y } = serialDate(n, date1904);
  return kind === 'month' ? `${m}-${y % 100}` : `${Math.min(d, m)}-${Math.max(d, m)}`;
}

/** { text } nếu phải ghi lại thành chữ, { keep: true } nếu phải để nguyên số, null nếu đã đúng. */
function recover(model, c, cell) {
  if (cell.formula) return { keep: true };
  if (cell.number === null) {
    const s = cell.text;
    const text = (c === DATE_COL && parseDmy(s)) || s.trim();
    return text !== s ? { text } : cell.bool ? { text: s } : null;
  }
  const n = Number(cell.number), kind = numberKind(model.styles, cell.style), shown = cell.text.trim();
  const dated = kind === 'date' || kind === 'month';
  const serial = isDateSerial(n + (model.date1904 ? 1462 : 0));
  if (c === DATE_COL) {
    const date = parseDmy(shown);
    if (date) return { text: date };
    if (serial) { const { d, m, y } = serialDate(n, model.date1904); return { text: `${pad(d)}/${pad(m)}/${y}` }; }
  }
  if (c === PAGE_COL && (dated || serial)) return { text: pageRange(n, kind, model.date1904), guessed: true };
  if (kind === 'other') return { keep: true, odd: true };
  return { text: shown, guessed: dated && c !== DATE_COL };
}

/** Độ rộng chữ in đậm của ba hàng tiêu đề. */
function measurer() {
  const ctx = globalThis.OffscreenCanvas ? new OffscreenCanvas(1, 1).getContext('2d') : null;
  if (!ctx) return s => s.length * FONT_PX * 0.55;
  ctx.font = `bold ${FONT_PX}px "${FONT}"`;
  return s => ctx.measureText(s).width;
}

function snapshot(model) {
  const sheets = model.sheets.map(s => [s, Object.fromEntries(STATE.map(k => [k, s[k]]))]);
  return { sheets, book: model.rowBookXml, undos: [...model.undos], redos: [...model.redos], version: model.version };
}
function rollback(model, saved) {
  for (const [s, state] of saved.sheets) Object.assign(s, state);
  model.rowBookXml = saved.book;
  resetHistory(model, saved);
}
function resetHistory(model, saved) {
  model.undos = [...saved.undos]; model.redos = [...saved.redos]; model.version = saved.version;
}

function commit(model, saved, group) {
  const changes = saved.sheets.map(([s, before]) => ({ s, before, after: Object.fromEntries(STATE.map(k => [k, s[k]])) }))
    .filter(({ before, after }) => STATE.some(k => before[k] !== after[k]));
  const book = model.rowBookXml;
  resetHistory(model, saved);
  model.txn(() => { for (const c of changes) Object.assign(c.s, c.after); model.rowBookXml = book; },
    () => { for (const c of changes) Object.assign(c.s, c.before); model.rowBookXml = saved.book; });
  // Cả lượt chuẩn hóa nhiều sheet chỉ là một bước Ctrl+Z.
  const act = model.undos.at(-1), prior = model.undos.at(-2);
  act.group = group;
  if (group && prior?.group === group) {
    model.undos.splice(-2, 2, { group, before: prior.before, after: act.after,
      forward: () => { prior.forward(); act.forward(); }, backward: () => { act.backward(); prior.backward(); } });
  }
}

function plan(model, s, base, options) {
  const cellAt = (r, c) => {
    const a = ref(r, c), orig = base.cells[a], patch = s.edits.get(a)?.value;
    const style = orig?.styleIndex ?? base.rowStyles[r] ?? base.columnStyles[c] ?? 0;
    const shown = model.cell(s, a);
    const number = patch ? (patch.numeric && patch.value !== '' ? patch.value : null) : orig?.xlsxNumber ?? null;
    return { text: String(shown.text), formula: shown.formula, number, style, bool: !patch && orig?.xlsxType === 'b', rich: !patch && !!orig?.rich };
  };
  const filled = cell => cell.formula || cell.text.trim() !== '';
  if (headerKey(cellAt(4, 1).text) !== 'stt')
    throw Error(`NOT_CATALOG: Sheet "${s.name}" chưa đúng mẫu mục lục: ô A4 phải là "STT" (hàng 4 là tiêu đề cột). Không định dạng để tránh làm hỏng dữ liệu.`);

  const hasH = filled(cellAt(4, 8)), colCount = hasH ? 8 : 7, lastCol = hasH ? 'H' : 'G', warnings = [];
  HEADERS.forEach((expected, i) => {
    const actual = cellAt(4, i + 1).text.trim();
    if (headerKey(actual) !== headerKey(expected)) warnings.push(`Tiêu đề ${ref(4, i + 1)} là "${actual}" (chuẩn: "${expected}").`);
  });
  if (hasH && !['hồ sơ kèm theo', 'mshskt'].includes(headerKey(cellAt(4, 8).text)))
    warnings.push(`Tiêu đề H4 là "${cellAt(4, 8).text.trim()}" (chuẩn: "Hồ sơ kèm theo" hoặc "MSHSKT").`);
  const clearNotes = options.clearNotes && headerKey(cellAt(4, NOTE_COL).text) === 'ghi chú';
  if (options.clearNotes && !clearNotes) warnings.push('Ô G4 không phải "Ghi chú"; không xóa nội dung cột G.');

  // Hàng có dữ liệu ngoài bảng hoặc có nhận xét (comment): không bao giờ được xóa.
  const outside = new Set();
  let outsideCols = false;
  for (const a of new Set([...Object.keys(base.cells), ...s.edits.keys()])) {
    const [r, c] = pos(a), note = !!base.cells[a]?.note;
    if (!note && (c <= colCount || !filled(cellAt(r, c)))) continue;
    outside.add(r);
    if (c > colCount) outsideCols = true;
  }
  const content = r => {
    for (let c = 2; c <= colCount; c++) if (!(clearNotes && c === NOTE_COL) && filled(cellAt(r, c))) return true;
    // Cột A có chữ thật (không phải STT) cũng là dữ liệu, ví dụ dòng phân mục hoặc người lập.
    const a = cellAt(r, 1);
    return !a.formula && a.text.trim() !== '' && !/^\d+[a-z]?\.?$/i.test(a.text.trim());
  };
  let last = HEADER_ROWS;
  const contentRows = new Set();
  for (let r = HEADER_ROWS + 1; r <= base.maxRow; r++) if (content(r)) { contentRows.add(r); last = r; }
  const removed = [];
  for (let r = HEADER_ROWS + 1; r <= last; r++) {
    if (contentRows.has(r)) continue;
    if (outside.has(r)) warnings.push(`Hàng ${r} trống trong bảng nhưng có nhận xét hoặc dữ liệu ngoài cột ${lastCol}; giữ nguyên.`);
    else if (options.removeEmptyRows) removed.push(r);
    else warnings.push(`Hàng ${r} không có dữ liệu.`);
  }

  // Giá trị ghi lại, theo tọa độ gốc.
  const values = new Map(), keep = new Set(), fixed = [], guessed = [], odd = [], colored = [], gone = new Set(removed);
  let clearedNotes = 0;
  const write = (r, c, value) => {
    if (base.locked.some(m => inside(r, c, m))) throw Error(`Ô ${ref(r, c)} thuộc công thức mảng/chia sẻ hoặc dữ liệu đặc biệt. Hãy xử lý ô này trong Excel trước.`);
    values.set(ref(r, c), { value, formula: false });
  };
  if (clearNotes) for (let r = HEADER_ROWS + 1; r <= base.maxRow; r++) {
    const cell = cellAt(r, NOTE_COL);
    if (cell.text === '' && !cell.formula) continue;
    clearedNotes++;
    if (!gone.has(r)) write(r, NOTE_COL, '');
  }
  for (let r = 1; r <= last; r++) {
    if (gone.has(r)) continue;
    for (let c = 1; c <= colCount; c++) {
      const a = ref(r, c);
      if (values.has(a)) continue;
      const cell = cellAt(r, c), fix = r > HEADER_ROWS && c > 1 ? recover(model, c, cell) : null;
      if (fix?.keep) { keep.add(a); if (fix.odd) odd.push(a); continue; }
      if (cell.rich && !options.blackText) {
        // Ghi lại chữ sẽ làm mất màu riêng của từng đoạn: giữ nguyên và báo nếu ô còn cần sửa.
        if (fix) colored.push(a);
      } else if (fix) {
        write(r, c, fix.text); fixed.push(a);
        if (fix.guessed) guessed.push(`${a} → "${fix.text}"`);
      } else if (cell.rich && !cell.formula) write(r, c, cell.text); // Bỏ phông/màu riêng của từng đoạn chữ.
    }
  }
  if (guessed.length) warnings.push(`Excel đang lưu ${guessed.length} ô ở dạng ngày tháng, app đã suy ra chữ; hãy đối chiếu lại: ${sample(guessed)}`);
  if (odd.length) warnings.push(`Giữ nguyên ${odd.length} ô số có định dạng hiển thị riêng: ${sample(odd)}`);

  if (colored.length) warnings.push(`Giữ nguyên nội dung ${colored.length} ô có nhiều màu chữ, chưa chuẩn hóa ngày hoặc khoảng trắng: ${sample(colored)}`);

  const current = s.merges ?? base.merges;
  const isTitle = m => m.r1 === m.r2 && m.r1 <= TITLE_ROWS && m.c1 === 1 && m.c2 === colCount;
  const merges = current.filter(m => m.r1 > last || m.c1 > colCount || isTitle(m));
  const titles = [];
  for (let r = 1; r <= TITLE_ROWS; r++) {
    if (current.some(m => isTitle(m) && m.r1 === r)) continue;
    let clear = true;
    for (let c = 2; c <= colCount; c++) if (filled(cellAt(r, c))) clear = false;
    if (clear) titles.push(r);
    else warnings.push(`Hàng ${r} có dữ liệu ở cột B trở đi; không gộp ô tiêu đề.`);
  }
  return { colCount, lastCol, last, removed, values, keep, merges, titles, warnings, fixed, clearedNotes,
    unmerged: current.length - merges.length, outsideCols, outsideBelow: [...outside].some(r => r > last) };
}

async function deleteRows(model, id, from, to) {
  for (let end = to; end >= from; end -= MAX_DELETE) {
    const start = Math.max(from, end - MAX_DELETE + 1);
    await prepareRows(model, id, { action: 'delete', start, count: end - start + 1, includeHidden: true });
  }
}

/** Thử một bước cắt/xóa; tệp không cho phép (biểu đồ, macro…) thì trả lại nguyên trạng kèm lý do. */
async function attempt(model, warnings, label, step) {
  const saved = snapshot(model);
  try { await step(); return true; }
  catch (e) {
    rollback(model, saved);
    warnings.push(`${label}: ${String(e?.message || e)}`);
    return false;
  }
}

function applyFormat(model, s, p, options) {
  const { colCount } = p, gone = new Set(p.removed), edits = new Map(s.edits), sizes = new Map(s.sizes);
  const line = { style: 'SOLID', color: '#000000' };
  const common = { font: FONT, size: FONT_SIZE, italic: false, underline: false, strike: false, ...(options.blackText ? { color: '#000000' } : null), align: 'center', valign: 'center', wrap: true };
  const box = { left: line, right: line, top: line, bottom: line };
  const white = options.whiteBackground ? { fill: '#FFFFFF' } : null;
  const title = { ...common, bold: true, fill: null, ...white, borders: {} };
  const header = { ...title, borders: box };
  const number = { ...common, bold: false, ...white, borders: box };
  const text = { ...number, numFmt: '@' };

  CATALOG_COLUMN_WIDTHS.forEach((px, i) => sizes.set('c' + (i + 1), px));
  const extra = CATALOG_COLUMN_WIDTHS.length + 1;
  const widthOf = c => s.sizes.get('c' + c) ?? s.base.widths[c];
  let hidden = 0, shown = 0;
  for (let c = extra; c <= Math.max(s.base.maxCol, colCount); c++) {
    if (options.hideExtraCols) { sizes.set('c' + c, 0); hidden++; }
    else if (options.showExtraCols && widthOf(c) === 0) {
      sizes.set('c' + c, s.base.widths[c] || s.base.hiddenWidths[c] || s.base.defaultColWidth || 80); shown++;
    }
  }

  const merges = [...(s.merges ?? s.base.merges), ...p.titles.map(r => ({ r1: r, r2: r, c1: 1, c2: colCount }))];
  const merged = new Set(merges.filter(m => m.r1 <= TITLE_ROWS && m.c1 === 1 && m.c2 === colCount).map(m => m.r1));
  const colPx = c => sizes.get('c' + c) ?? s.base.widths[c] ?? (s.base.defaultColWidth || 80);
  let tableWidth = 0;
  for (let c = 1; c <= colCount; c++) tableWidth += colPx(c);
  const width = measurer();
  s.edits = edits; s.sizes = sizes; s.merges = merges;
  let row = 0;
  for (let r = 1; r <= p.last; r++) {
    if (gone.has(r)) continue;
    row++;
    for (let c = 1; c <= colCount; c++) {
      const from = ref(r, c), to = ref(row, c), old = edits.get(to), value = p.values.get(from);
      const format = r <= TITLE_ROWS ? title : r === HEADER_ROWS ? header : c === 1 || p.keep.has(from) ? number : text;
      edits.set(to, { ...old, ...(value ? { value } : {}), format: old?.format ? { ...old.format, ...format } : format });
    }
    const height = s.sizes.get('r' + row) ?? s.base.heights[row];
    if (height === 0) continue; // Hàng đang ẩn vẫn ẩn.
    // Excel tự giãn hàng khi mở tệp, trừ hàng có ô gộp: hàng tiêu đề phải đặt sẵn chiều cao.
    sizes.set('r' + row, merged.has(row)
      ? rowPixels(wrappedLines(model.cell(s, ref(row, 1)).text, tableWidth - 24, width), FONT_PX) : null);
  }
  return { hidden, shown };
}

export async function formatCatalog(model, id, name, options, apply = false, group = '') {
  options = { ...DEFAULTS, ...options };
  const s = model.sheets.find(x => x.id === id && x.worksheet);
  if (!s || s.name !== name) throw Error('Tab đã đổi tên hoặc bị xóa.');
  const cached = !!s.base, saved = snapshot(model);
  try {
    const base = await catalogBase(model, s);
    s.base = base;
    await model.editable(id, true);
    if (base.truncatedRows) throw Error('Sheet vượt giới hạn 100.000 dòng.');
    let p = plan(model, s, base, options);
    const failures = [];
    s.merges = p.merges;
    // Ghi chú nằm dưới bảng: xóa trước để phần thừa có thể được cắt.
    s.edits = new Map(s.edits);
    for (const [a, value] of p.values) if (pos(a)[0] > p.last) s.edits.set(a, { ...s.edits.get(a), value });
    const original = snapshot(model);

    if (p.removed.length && !await attempt(model, failures, 'Không xóa được hàng trống, giữ nguyên', async () => {
      for (let i = p.removed.length - 1; i >= 0; i--) {
        const end = p.removed[i];
        while (i > 0 && p.removed[i - 1] === p.removed[i] - 1) i--;
        await deleteRows(model, id, p.removed[i], end);
      }
    })) {
      rollback(model, original);
      p = plan(model, s, s.base, { ...options, removeEmptyRows: false });
    }
    const { warnings } = p;
    warnings.push(...failures);
    const lastRow = p.last - p.removed.length;

    let trimmedRows = 0, trimmedCols = 0;
    if (options.trimGrid) {
      const rows = s.base.maxRow - lastRow, cols = s.base.maxCol - p.colCount;
      if (rows > 0) {
        if (p.outsideBelow) warnings.push(`Có dữ liệu ngoài bảng bên dưới hàng ${lastRow}; không cắt bớt hàng.`);
        else if (await attempt(model, warnings, 'Không cắt được hàng thừa', () => deleteRows(model, id, lastRow + 1, lastRow + rows))) trimmedRows = rows;
      }
      if (cols > 0) {
        if (p.outsideCols) warnings.push(`Có dữ liệu ngoài cột ${p.lastCol}; không cắt bớt cột.`);
        else if (await attempt(model, warnings, 'Không cắt được cột thừa', () =>
          prepareCols(model, id, { action: 'delete', start: p.colCount + 1, count: cols, includeHidden: true }))) trimmedCols = cols;
      }
    }
    const { hidden, shown } = applyFormat(model, s, p, options);
    const report = {
      sheetTitle: s.name, columnCount: p.colCount, lastRow, dataRows: lastRow - HEADER_ROWS,
      fixedCount: p.fixed.length, fixedCells: p.fixed.slice(0, MAX_SAMPLE), removedRows: p.removed,
      trimmedRows, trimmedCols, hiddenCols: hidden, shownCols: shown, clearedNotes: p.clearedNotes,
      mergedTitleRows: p.titles, unmerged: p.unmerged, warnings, applied: !!apply,
    };
    if (!apply) { rollback(model, saved); return report; }
    // Đọc lại từ XML mới để nhận xét và kích thước vùng luôn khớp; sheet chưa mở thì không giữ trong bộ nhớ.
    s.base = undefined;
    if (cached) await model.load(s);
    commit(model, saved, group);
    return report;
  } catch (e) {
    rollback(model, saved);
    throw e;
  }
}
