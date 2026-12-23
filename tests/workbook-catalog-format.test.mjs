import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { WorkbookModel } from '../src/lib/workbook-model.js';
import { LocalWorkbookProvider } from '../src/lib/services/sheet-provider.js';

const fixture = await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx', import.meta.url));
const HEADERS = ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú'];
const str = (a, v, s) => `<c r="${a}" t="inlineStr"${s === undefined ? '' : ` s="${s}"`}><is><t xml:space="preserve">${v}</t></is></c>`;
const num = (a, v, s = 0) => `<c r="${a}" s="${s}"><v>${v}</v></c>`;
const row = (r, ...cells) => `<row r="${r}">${cells.join('')}</row>`;
const header = (...extra) => row(4, ...HEADERS.map((h, i) => str('ABCDEFG'[i] + 4, h)), ...extra);
// Kiểu 15–18: dd/mm/yyyy, d-mmm, mmm-yy, 0"/UBND"
const catalog = (...rows) => row(1, str('A1', 'MỤC LỤC')) + header() + rows.join('');
const DATA = catalog(
  row(5, num('A5', 1), num('B5', 12), num('C5', 39449, 15), str('D5', ' Quyết định '), str('E5', 'UBND'), num('F5', 46054, 16), str('G5', 'ghi chú')),
  row(6, num('A6', 2)),
  row(7, num('A7', 3), num('B7', 7, 18), num('C7', 1998), '<c r="D7" t="inlineStr"><is><r><rPr><b/></rPr><t>Công </t></r><r><t>văn</t></r></is></c>', '<c r="E7"><f>1+1</f><v>2</v></c>', num('F7', 5)),
  row(8, str('G8', 'chỉ ghi chú')),
  row(12, num('A12', 9)));

async function open(data, { cols = '', extra = '', hidden = false, files = {} } = {}) {
  const zip = await JSZip.loadAsync(fixture);
  const styles = await zip.file('xl/styles.xml').async('string');
  const xf = id => `<x:xf numFmtId="${id}" fontId="1" fillId="0" borderId="1" xfId="0"/>`;
  zip.file('xl/styles.xml', styles.replace('<x:numFmts count="1">', '<x:numFmts count="2">')
    .replace('</x:numFmts>', '<x:numFmt numFmtId="205" formatCode="0&quot;/UBND&quot;"/></x:numFmts>')
    .replace('<x:cellXfs count="15">', '<x:cellXfs count="19">').replace('</x:cellXfs>', [14, 16, 17, 205].map(xf).join('') + '</x:cellXfs>'));
  const sheet = body => '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + cols + '<sheetData>' + body + '</sheetData>' + extra + '</worksheet>';
  zip.file('xl/worksheets/sheet1.xml', sheet(data));
  zip.file('xl/worksheets/sheet2.xml', sheet(DATA));
  if (hidden) zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml').async('string')).replace(/(<(?:\w+:)?sheet )(?=[^>]*sheetId="2")/, '$1state="hidden" '));
  for (const [path, body] of Object.entries(files)) zip.file(path, body);
  const model = new WorkbookModel();
  await model.open(await zip.generateAsync({ type: 'uint8array' }));
  return model;
}
async function reopen(model) {
  const next = new WorkbookModel();
  await next.open(await model.exportBytes());
  return next;
}
const first = model => (({ id, name }) => [id, name])(model.sheets[0]);

test('checking a local catalog reports the changes and leaves the workbook untouched', async () => {
  const model = await open(DATA), [id, name] = first(model);
  const before = await model.sheet(id), status = model.status();
  const report = await model.formatCatalog(id, name, {});
  assert.equal(report.applied, false);
  assert.deepEqual(report.removedRows, [6]);
  assert.equal(report.trimmedRows, 4);
  assert.equal(report.dataRows, 3);
  assert.deepEqual(report.fixedCells, ['B5', 'C5', 'D5', 'F5', 'C7', 'F7']);
  assert.deepEqual(await model.sheet(id), before);
  assert.deepEqual(model.status(), status);
});

test('applying writes the 01-01 template, survives export and is undone in one step', async () => {
  const model = await open(DATA), [id, name] = first(model);
  const before = await model.sheet(id);
  const report = await model.formatCatalog(id, name, {}, true);
  for (const view of [await model.sheet(id), await (await reopen(model)).sheet(id)]) {
    const text = a => view.cells[a]?.text;
    assert.deepEqual(['A5', 'B5', 'C5', 'D5', 'F5', 'G5'].map(text), ['1', '12', '02/01/2008', 'Quyết định', '1-2', 'ghi chú']);
    assert.deepEqual(['A6', 'C6', 'D6', 'F6', 'G7'].map(text), ['3', '1998', 'Công văn', '5', 'chỉ ghi chú']);
    assert.equal(view.cells.E6.formula, true);
    assert.equal(text('B6'), '7');
    assert.equal(view.maxRow, 7);
    assert.deepEqual([1, 2, 3, 4, 5, 6, 7].map(c => view.widths[c]), [46, 140, 100, 310, 110, 75, 70]);
    assert.ok(view.heights[1] > 20);
    assert.equal(view.heights[5], undefined); // Tự giãn: Excel và khung xem tự tính.
    assert.deepEqual(view.merges.map(m => [m.r1, m.c1, m.r2, m.c2]), [[1, 1, 1, 7], [2, 1, 2, 7], [3, 1, 3, 7]]);
    const { font, size, bold, color, align, valign, wrap, borders } = view.cells.D5.style;
    assert.deepEqual({ font, size, bold, color, align, valign, wrap }, { font: 'Times New Roman', size: 15, bold: false, color: '#000000', align: 'center', valign: 'center', wrap: true });
    assert.deepEqual(Object.keys(borders).sort(), ['bottom', 'left', 'right', 'top']);
    assert.equal(view.cells.A4.style.bold, true);
    assert.equal(Object.keys(view.cells.A1.style.borders || {}).length, 0);
  }
  assert.ok(report.warnings.some(w => w.includes('F5 → "1-2"')));
  assert.ok(report.warnings.some(w => /định dạng hiển thị riêng: B7/.test(w)));
  const saved = await reopen(model), base = await saved.load(saved.sheets[0]);
  const format = a => saved.styles.xfs[base.cells[a].styleIndex].attrs.numFmtId;
  assert.deepEqual(['C5', 'F5', 'B6'].map(format), ['49', '49', '205']);
  assert.equal(base.cells.B6.xlsxNumber, '7');
  model.undo();
  assert.deepEqual(await model.sheet(id), before);
  assert.equal(model.status().dirty, false);
  model.redo();
  assert.equal((await model.sheet(id)).cells.F5.text, '1-2');
});

test('one run over several sheets, hidden ones included, is a single undo step', async () => {
  const model = await open(DATA, { hidden: true });
  const provider = new LocalWorkbookProvider(model), tabs = await provider.printTabs();
  assert.equal(tabs[1].hidden, true);
  const { results } = await provider.formatCatalogTabs(tabs.slice(0, 2), { apply: true });
  assert.deepEqual(results.map(r => r.status), ['ok', 'ok']);
  assert.equal(model.undos.length, 1);
  assert.equal(model.sheets[1].visible, false);
  assert.ok(model.sheets[1].edits.size);
  model.undo();
  assert.equal(model.sheets[1].edits.size, 0);
  assert.equal(model.status().dirty, false);
});

test('wrong templates are skipped and real text in column A is never deleted', async () => {
  let model = await open(row(4, str('A4', 'Khác')));
  const { results } = await new LocalWorkbookProvider(model).formatCatalogTabs([model.sheets[0]], { apply: true });
  assert.equal(results[0].status, 'skipped');
  assert.equal(model.undos.length, 0);
  model = await open(catalog(row(5, str('B5', 'x')), row(6, str('A6', 'Năm 2020')), row(7), row(9, str('A9', 'Người lập')), row(12, str('J12', 'ngoài'))));
  const [id, name] = first(model), report = await model.formatCatalog(id, name, {}, true), view = await model.sheet(id);
  assert.deepEqual(report.removedRows, [7, 8]);
  assert.deepEqual(['A6', 'A7', 'J10'].map(a => view.cells[a].text), ['Năm 2020', 'Người lập', 'ngoài']);
  assert.equal(report.trimmedRows + report.trimmedCols, 0);
});

test('clearing notes, hiding and showing columns from H keep other data and widths', async () => {
  const cols = '<cols><col min="8" max="8" width="20" customWidth="1"/></cols>';
  const data = catalog(row(5, str('B5', 'x'), str('G5', 'n1'), str('H5', 'giữ')), row(6, str('G6', 'n2')), row(8, str('G8', 'n3'), str('H8', 'giữ 2')));
  let model = await open(data, { cols }), [id, name] = first(model);
  const width = (await model.sheet(id)).widths[8];
  const report = await model.formatCatalog(id, name, { clearNotes: true, hideExtraCols: true }, true);
  assert.equal(report.clearedNotes, 3);
  assert.equal(report.hiddenCols, 1);
  model = await reopen(model);
  let view = await model.sheet(id);
  assert.deepEqual(['G5', 'G6', 'G8'].map(a => view.cells[a]?.text || ''), ['', '', '']);
  assert.deepEqual([view.cells.H5.text, view.cells.H8.text, view.widths[8]], ['giữ', 'giữ 2', 0]);
  assert.equal((await model.formatCatalog(id, name, { showExtraCols: true }, true)).shownCols, 1);
  view = await (await reopen(model)).sheet(id);
  assert.equal(view.widths[8], width);
});

test('workbooks that forbid deleting rows are still formatted, with the reason shown', async () => {
  const model = await open(DATA, { files: { 'xl/charts/chart1.xml': '<c/>' } }), [id, name] = first(model);
  const report = await model.formatCatalog(id, name, {}, true), view = await model.sheet(id);
  assert.deepEqual(report.removedRows, []);
  assert.ok(report.warnings.some(w => /Không xóa được hàng trống.*biểu đồ/.test(w)));
  assert.equal(view.cells.F7.text, '5');
  assert.equal(view.cells.D7.style.font, 'Times New Roman');
});

test('existing text colors, including rich text, can be kept', async () => {
  const rich = '<c r="C5" t="inlineStr"><is><r><rPr><color rgb="FFFF0000"/></rPr><t>1/2/</t></r><r><t>2008</t></r></is></c>';
  const data = catalog(row(5, str('B5', 'x'), rich, str('D5', ' y ')));
  const model = await open(data), [id, name] = first(model);
  await model.edit(id, [{ r: 5, c: 2, format: { color: '#FF0000' } }]);
  const report = await model.formatCatalog(id, name, { blackText: false }, true);
  const { cells } = await model.sheet(id);
  assert.deepEqual([cells.B5.style.color, cells.B5.style.font], ['#FF0000', 'Times New Roman']);
  assert.deepEqual([cells.C5.text, cells.D5.text], ['1/2/2008', 'y']);
  assert.ok(report.warnings.some(w => /nhiều màu chữ.*C5/.test(w)));
  const zip = await JSZip.loadAsync(await model.exportBytes());
  assert.match(await zip.file('xl/worksheets/sheet1.xml').async('string'), /FFFF0000/);
  await model.formatCatalog(id, name, {}, true);
  const black = (await model.sheet(id)).cells;
  assert.deepEqual([black.B5.style.color, black.C5.text], ['#000000', '01/02/2008']);
});

test('protected sheets are refused without leaving partial changes', async () => {
  const model = await open(DATA, { extra: '<sheetProtection sheet="1"/>' }), [id, name] = first(model);
  await assert.rejects(model.formatCatalog(id, name, {}, true), /được bảo vệ/);
  assert.equal(model.undos.length, 0);
});
