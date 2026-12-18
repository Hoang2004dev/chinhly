import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { WorkbookModel } from '../src/lib/workbook-model.js';
import { LocalWorkbookProvider } from '../src/lib/services/sheet-provider.js';
import { createSerialTask, planSerials } from '../src/lib/serial-numbers.js';
import { parseXml, kids, one, text } from '../src/lib/workbook-xml.js';

const fixture = await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx', import.meta.url));
const firstPath = 'xl/worksheets/sheet1.xml';
const firstRows = [
  '<row r="4"><c r="A4" t="str"><v>STT</v></c></row>',
  '<row r="5"><c r="A5" s="14" t="n"><v>7</v></c><c r="B5" t="str"><v>Hồ sơ 05</v></c></row>',
  '<row r="6"><c r="A6" t="str"><v>  001  </v></c><c r="D6" t="inlineStr"><is><t>Mục lục</t></is></c></row>',
  '<row r="7"><c r="C7" t="str"><v>   </v></c></row>',
  '<row r="8"><c r="A8" t="str"><v>4</v></c><c r="E8"><f>1+2</f><v>3</v></c></row>',
  '<row r="9"><c r="H9"><v>0</v></c></row>',
  '<row r="10"><c r="A10"><v>99</v></c><c r="I10" t="str"><v>Ngoài phạm vi</v></c></row>'
].join('');
const secondRows = '<row r="5"><c r="A5"><v>2</v></c><c r="B5"><v>512</v></c></row>';
const worksheet = (rows, extra = '') => '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
  rows + '</sheetData>' + extra + '</worksheet>';

async function workbook(second = worksheet(secondRows)) {
  const zip = await JSZip.loadAsync(fixture);
  zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml').async('string')).replace('Ghi chú mẫu', '33-148'));
  zip.file(firstPath, worksheet(firstRows, '<mergeCells count="1"><mergeCell ref="D6:E6"/></mergeCells>'));
  zip.file('xl/worksheets/sheet2.xml', second);
  zip.file('xl/worksheets/_rels/sheet1.xml.rels',
    '<Relationships><Relationship Id="note" Target="../comments1.xml" Type="urn:test/comments"/></Relationships>');
  zip.file('xl/comments1.xml',
    '<comments><commentList><comment ref="A5"><text><t>Giữ lại</t></text></comment></commentList></comments>');
  const model = new WorkbookModel();
  await model.open(await zip.generateAsync({ type:'uint8array' }));
  return model;
}

const change = (r, value, c = 1) => ({r, c, value});

test('local STT scan includes pending edits, actual number types and display values without caching whole sheets', async () => {
  const model = await workbook();
  const tabs = model.info().sheets;
  const [view] = await model.readSerials(tabs);
  assert.ok(model.sheets.every(tab => !tab.base));
  assert.equal(view.cells.A4, undefined);
  assert.deepEqual(view.cells.A5, {raw:'7', text:'0007', numeric:true, formula:false});
  assert.deepEqual(view.cells.A6, {raw:'  001  ', text:'  001  ', numeric:false, formula:false});
  assert.equal(view.cells.B7, undefined);
  assert.equal(view.cells.B9.text, '1');
  assert.equal(view.cells.B10, undefined);
  assert.doesNotMatch(JSON.stringify(view), /Hồ sơ|Mục lục/);
  assert.match(view.signature, /^[a-f\d]{64}$/);
  await model.edit(tabs[0].id, [change(5, '3')]);
  const [editA] = await model.readSerials(tabs);
  assert.equal(editA.signature, view.signature);
  assert.equal(editA.cells.A5.numeric, false);
  await model.edit(tabs[0].id, [change(5, 'Khác', 2)]);
  const [editB] = await model.readSerials(tabs);
  assert.notEqual(editB.signature, view.signature);
  assert.ok(model.sheets[0].base);
  assert.ok(!model.sheets[1].base);
  const reopened = new WorkbookModel();
  await reopened.open(await model.exportBytes());
  assert.equal((await reopened.readSerials(tabs))[0].signature, editB.signature);
});

test('STT edits are one undo step and survive save, reopen and typed rollback without changing the record data', async () => {
  const model = await workbook();
  const provider = new LocalWorkbookProvider(model), tabs = model.info().sheets;
  const views = await provider.readSerials(tabs);
  const plans = await Promise.all(views.map(view => planSerials(view)));
  assert.deepEqual(plans[0].changes.map(ch => ch.r), [5,6,7,9]);
  assert.equal(plans[0].lastRow, 9);
  assert.equal(plans[0].blankCount, 1);
  assert.equal((await provider.writeSerials(plans)).dirty, true);
  assert.ok(model.sheets.every(tab => !tab.base));
  assert.equal(provider.undo().dirty, false);
  assert.deepEqual(await provider.readSerials(tabs), views);
  provider.redo();
  const bytes = await provider.exportBytes(tabs[0].id);
  const zip = await JSZip.loadAsync(bytes, {checkCRC32:true});
  const xml = parseXml(await zip.file(firstPath).async('string'));
  const cells = kids(one(xml.root,'sheetData'),'row').flatMap(row => kids(row,'c'));
  const at = address => cells.find(c => c.attrs.r === address);
  assert.equal(at('A5').attrs.s, '14');
  assert.equal(at('A5').attrs.t ?? 'n', 'n');
  assert.equal(text(one(at('A5'),'v')), '1');
  assert.equal(at('A8').attrs.t, 'str');
  assert.equal(text(one(at('A10'),'v')), '99');
  assert.equal(text(one(at('I10'),'v')), 'Ngoài phạm vi');
  assert.equal(text(one(at('E8'),'f')), '1+2');
  assert.equal(text(one(at('E8'),'v')), '3');

  const reopened = new WorkbookModel();
  await reopened.open(bytes);
  const after = await reopened.readSerials(tabs);
  const sheet = await reopened.sheet(tabs[0].id);
  assert.equal(sheet.cells.A5.note, 'Giữ lại');
  assert.equal(sheet.cells.A5.text, '0001');
  assert.equal(sheet.cells.A4.text, 'STT');
  assert.equal(sheet.cells.D6.text, 'Mục lục');
  const inverse = await Promise.all(after.map((view, i) => planSerials(view, false, plans[i])));
  assert.ok(inverse.every(row => row.status === 'ready'));
  await reopened.writeSerials(inverse, true);
  const restored = new WorkbookModel();
  await restored.open(await reopened.exportBytes());
  assert.deepEqual(await restored.readSerials(tabs), views);
});

test('STT writes reject non-A edits, duplicates, out-of-range rows and invalid typed values atomically', async () => {
  const model = await workbook();
  const [a,b] = model.info().sheets;
  const valid = { id:a.id, changes:[change(5,1)] };
  for (const changes of [
    [change(4,1)], [change(6,2)], [change(5,1,2)], [change(5,1),change(5,2)],
    [change(5,0)], [change(5,-1)], [change(5,1.5)], [change(5,'1')], [change(5,'=1+1')]
  ]) {
    await assert.rejects(model.writeSerials([valid, {id:b.id, changes}]));
    assert.equal(model.status().dirty, false);
  }
  await assert.rejects(model.writeSerials([valid,valid]));
  await assert.rejects(model.writeSerials([{id:b.id, changes:[change(5,'=2')]}],true));
  assert.equal(model.status().canUndo, false);
});

test('a generated STT backup validates reordered and unchanged records independently after reopening', async () => {
  const model = await workbook();
  const saved = new Map();
  const storage = {
    save(key, value) { saved.set(key, structuredClone(value)); },
    load(key) { return saved.get(key); }
  };
  const key = 'test:workbook';
  const task = createSerialTask(new LocalWorkbookProvider(model), key, storage);
  const preview = await task.scan({skipBlanks:true});
  const applied = await task.apply(preview);
  assert.deepEqual(applied.rows.map(row => row.status), ['applied','applied']);
  const reopened = new WorkbookModel();
  const {sheets} = await reopened.open(await model.exportBytes());
  const [first] = await reopened.readSerials(sheets);
  assert.equal(first.cells.A7, undefined);
  assert.equal(first.cells.A8.raw, '3');
  assert.equal(first.cells.A9.raw, '4');
  await reopened.edit(sheets[0].id, [change(5, 'Hồ sơ 06', 2),change(6, 'Hồ sơ 05', 2)]);
  const restore = createSerialTask(new LocalWorkbookProvider(reopened), key, storage);
  const inverse = await restore.restorePreview();
  assert.deepEqual(inverse.rows.map(row => row.status), ['changed','ready']);
  const result = await restore.apply(inverse);
  assert.deepEqual(result.rows.map(row => row.status), ['changed','applied']);
  const after = await reopened.readSerials(sheets);
  assert.equal(after[0].cells.A5.raw, '1');
  assert.equal(after[1].cells.A5.raw, '2');
});

test('ambiguous cell references cannot result in duplicate A cells', async () => {
  const duplicate = secondRows.replace('<c r="B5">', '<c r="A5"><v>8</v></c><c r="B5">');
  const model = await workbook(worksheet(duplicate));
  const [, tab] = model.info().sheets;
  await assert.rejects(model.readSerials([tab]), /trùng/);
  await assert.rejects(model.writeSerials([{id:tab.id, changes:[change(5,1)]}]), /trùng/);
  assert.equal(model.status().dirty, false);
});

test('formulas, locked ranges, protection, merges and truncated tabs are guarded even with a malformed caller', async () => {
  for (const xml of [
    worksheet(secondRows.replace('<v>2</v>', '<f>1+1</f><v>2</v>')),
    worksheet('<row r="4"><c r="A4"><f t="array" ref="A4:A7">1</f></c></row>' + secondRows),
    worksheet(secondRows.replace('r="A5"', 'r="A5" cm="1"')),
    worksheet(secondRows, '<mergeCells count="1"><mergeCell ref="A4:A5"/></mergeCells>'),
    worksheet(secondRows, '<sheetProtection sheet="1"/>'),
    worksheet(secondRows + '<row r="100001"><c r="B100001"><v>3</v></c></row>')
  ]) {
    const model = await workbook(xml);
    const tabs = model.info().sheets;
    const [, view] = await model.readSerials(tabs);
    assert.equal((await planSerials(view)).status, 'skipped');
    await assert.rejects(model.writeSerials(tabs.map(({id}) => ({id,changes:[change(5,1)]}))));
    assert.equal(model.status().dirty, false);
  }
});

test('one STT operation can cover more than the generic 50,000-cell paste limit', async () => {
  const model = await workbook(worksheet('<row r="50005"><c r="B50005"><v>2</v></c></row>'));
  const [, tab] = model.info().sheets;
  const changes = Array.from({length:50001}, (_, i) => change(5+i, i+1));
  await model.writeSerials([{id:tab.id,changes}]);
  assert.equal(model.get(tab.id).edits.size, 50001);
  assert.equal(model.undo().dirty, false);
  assert.equal(model.get(tab.id).edits.size, 0);
});
