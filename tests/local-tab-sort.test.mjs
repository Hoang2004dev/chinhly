import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { WorkbookModel } from '../src/lib/workbook-model.js';
import { LocalWorkbookProvider } from '../src/lib/services/sheet-provider.js';
import { createLocalTabSort } from '../src/lib/local-tab-sort.js';
import { createTabOrderBackups } from '../src/lib/tab-order-backups.js';

const NS = 'http://schemas.openxmlformats.org/';
const TABS = ['2-10', '2-9', 'Ẩn', 'DM', '1-1'];
async function bytes(names = TABS, extra = {}) {
  const zip = new JSZip(), rel = NS + 'officeDocument/2006/relationships';
  const pkg = body => `<Relationships xmlns="${NS}package/2006/relationships">${body}</Relationships>`;
  zip.file('[Content_Types].xml', `<Types xmlns="${NS}package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`);
  zip.file('_rels/.rels', pkg(`<Relationship Id="a" Type="${rel}/officeDocument" Target="xl/workbook.xml"/>`));
  zip.file('xl/_rels/workbook.xml.rels', pkg(names.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${rel}/worksheet" Target="worksheets/s${i}.xml"/>`).join('')));
  zip.file('xl/workbook.xml', `<workbook xmlns="${NS}spreadsheetml/2006/main" xmlns:r="${rel}"><sheets>` +
    names.map((n, i) => `<sheet name="${n}" sheetId="${i + 1}" r:id="rId${i + 1}"${n === 'Ẩn' ? ' state="hidden"' : ''}/>`).join('') +
    `</sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="${names.indexOf('2-10')}">'2-10'!$A$1:$B$2</definedName></definedNames></workbook>`);
  names.forEach((n, i) => zip.file(`xl/worksheets/s${i}.xml`, `<worksheet xmlns="${NS}spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="str"><v>${n}</v></c></row></sheetData></worksheet>`));
  for (const [path, body] of Object.entries(extra)) zip.file(path, body);
  return zip.generateAsync({ type: 'uint8array' });
}
async function open(data) { const model = new WorkbookModel(); await model.open(data); return model; }
const order = model => model.sheets.map(s => s.name);
function memory() {
  const data = new Map();
  return createTabOrderBackups(() => ({ getItem: k => data.get(k) ?? null, setItem: (k, v) => data.set(k, v), removeItem: k => data.delete(k) }));
}

test('local tabs are sorted in one undo step, keep hidden positions, content and print areas', async () => {
  const model = await open(await bytes()), sort = createLocalTabSort(new LocalWorkbookProvider(model), 'k', memory());
  const report = await sort.preview();
  assert.deepEqual(order(model), TABS);
  assert.equal(await sort.apply(report), 4);
  const sorted = ['DM', '1-1', 'Ẩn', '2-9', '2-10'];
  assert.deepEqual(order(model), sorted);
  const saved = await open(await model.exportBytes());
  assert.deepEqual(order(saved), sorted);
  assert.equal(saved.sheets[2].visible, false);
  for (const { id, name } of saved.info().sheets) assert.equal((await saved.sheet(id)).cells.A1.text, name);
  const book = await (await JSZip.loadAsync(await model.exportBytes())).file('xl/workbook.xml').async('string');
  assert.match(book, /localSheetId="4"/);
  assert.equal((await sort.preview()).changed, 0);
  model.undo();
  assert.deepEqual(order(model), TABS);
  assert.equal(model.status().dirty, false);
  model.redo();
  assert.deepEqual(order(model), sorted);
});

test('the previous order is restored by tab name even after Excel renumbers sheet links', async () => {
  const backups = memory(), first = await open(await bytes());
  const sort = createLocalTabSort(new LocalWorkbookProvider(first), 'k', backups);
  assert.equal(sort.backupAt(), null);
  await assert.rejects(sort.restore(), /Chưa có thứ tự cũ/);
  await sort.apply(await sort.preview());
  const model = await open(await bytes(['DM', '1-1', 'Ẩn', '2-9', '2-10']));
  const again = createLocalTabSort(new LocalWorkbookProvider(model), 'k', backups);
  const report = await again.restore();
  await assert.rejects(again.apply({ ...report, restoreAt: 1 }), /không còn khớp/);
  await again.apply(report);
  assert.deepEqual(order(model), TABS);
  assert.equal(createLocalTabSort(new LocalWorkbookProvider(model), 'other', backups).backupAt(), null);
});

test('stale previews and unsupported workbooks change nothing and keep no backup', async () => {
  const model = await open(await bytes()), sort = createLocalTabSort(new LocalWorkbookProvider(model), 'k', memory());
  const report = await sort.preview();
  await model.sheetAction('rId1', 'rename', '3-1');
  await assert.rejects(sort.apply(report), /đã thay đổi/);
  assert.equal(sort.backupAt(), null);
  await assert.rejects(model.sortTabs(model.info().sheets, ['rId1', 'rId1', 'rId4', 'rId5']), /không hợp lệ/);
  const chart = await open(await bytes(TABS, { 'xl/charts/chart1.xml': '<c/>' }));
  const refused = createLocalTabSort(new LocalWorkbookProvider(chart), 'k', memory());
  await assert.rejects(refused.apply(await refused.preview()), /trong Excel/);
  assert.deepEqual(order(chart), TABS);
});
