import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { WorkbookModel } from '../src/lib/workbook-model.js';
import { LocalWorkbookProvider } from '../src/lib/services/sheet-provider.js';
import { createHighlightTask } from '../src/lib/catalog-highlights.js';
import { createSerialTask } from '../src/lib/serial-numbers.js';
import { parseXml, kids, one, text } from '../src/lib/workbook-xml.js';

const fixture = await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx', import.meta.url));
const path = 'xl/worksheets/sheet1.xml';
const red = '#EA3323';
const rows = [
  '<row r="4"><c r="B4" s="12" t="str"><v>Số hiệu</v></c></row>',
  '<row r="5" spans="1:7"><c r="A5"><v>9</v></c><c r="B5" s="11" t="str"><v>HS-01</v></c>',
  '<c r="C5" s="15"><v>44927</v></c><c r="D5" s="13"/><c r="E5" s="11" t="str"><f>IF(1,"","E")</f><v/></c>',
  '<c r="F5" s="14"><f>3+4</f><v>7</v></c><c r="G5" t="str"><v>Giữ nguyên</v></c></row>',
  '<row r="6"><c r="A6" s="13"/><c r="B6" s="14"><v>7</v></c><c r="C6" s="11" t="str"><f>IF(1,"","C")</f><v/></c>',
  '<c r="D6" t="str"><v>Hồ sơ gốc</v></c><c r="E6" t="str"><v>   </v></c><c r="F6"><v>0</v></c></row>',
  '<row r="7"><c r="A7" t="str"><v> 3 </v></c><c r="B7" t="str"><v> 10/QĐ </v></c>',
  '<c r="C7" t="str"><v> 01/01/2023 </v></c><c r="H7" t="str"><v>Kèm theo</v></c></row>'
].join('');
const second = '<row r="5"><c r="B5" t="str"><v>1</v></c></row>';
const sheetXml = (data, extra = '', cols = '', end = 'H7') =>
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:' + end + '"/>' +
  cols + '<sheetData>' + data + '</sheetData>' + extra + '</worksheet>';
const shortSheet = sheetXml(second, '', '<cols><col min="3" max="3" style="13"/></cols>', 'B5');

async function workbook(other = shortSheet, first = sheetXml(rows), dateStyles = []) {
  const zip = await JSZip.loadAsync(fixture);
  zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml').async('string')).replace('Ghi chú mẫu', '33-148'));
  const formats = dateStyles.map((code, i) => '<x:numFmt numFmtId="' + (201+i) + '" formatCode="' + code + '"/>');
  const styles = [14, ...dateStyles.map((_,i) => 201+i)].map(id =>
    '<x:xf numFmtId="' + id + '" fontId="1" fillId="0" borderId="1" xfId="0"/>');
  zip.file('xl/styles.xml', (await zip.file('xl/styles.xml').async('string'))
    .replace('<x:numFmts count="1">', '<x:numFmts count="' + (1+formats.length) + '">')
    .replace('</x:numFmts>', formats.join('') + '</x:numFmts>')
    .replace('<x:cellXfs count="15">', '<x:cellXfs count="' + (15+styles.length) + '">')
    .replace('</x:cellXfs>', styles.join('') + '</x:cellXfs>'));
  zip.file(path, first);
  zip.file('xl/worksheets/sheet2.xml', other);
  zip.file('xl/worksheets/_rels/sheet1.xml.rels',
    '<Relationships><Relationship Id="note" Target="../comments1.xml" Type="urn:test/comments"/></Relationships>');
  zip.file('xl/comments1.xml', '<comments><commentList><comment ref="C6"><text><t>Giữ ghi chú</t></text></comment></commentList></comments>');
  const model = new WorkbookModel();
  await model.open(await zip.generateAsync({ type:'uint8array' }));
  return model;
}

test('local highlights preserve untrimmed A:C, Excel dates, padding, blank caches and pending fills', async () => {
  const model = await workbook();
  const tabs = model.info().sheets, id = tabs[0].id;
  const [view, other] = await model.readHighlights(tabs);
  assert.ok(model.sheets.every(s => !s.base));
  assert.match(view.signature, /^[a-f\d]{64}$/);
  assert.equal(view.maxCol, 8);
  assert.equal(other.maxCol, 8);
  assert.equal(view.cells.B4, undefined);
  assert.deepEqual(view.cells.C5, {text:'01/01/2023', fill:''});
  assert.deepEqual(view.cells.A6, {text:'', fill:'#FFFF00'});
  assert.deepEqual(view.cells.B6, {text:'0007', fill:''});
  assert.deepEqual(view.cells.C6, {text:'', fill:''});
  assert.equal(view.cells.A7.text, ' 3 ');
  assert.equal(view.cells.B7.text, ' 10/QĐ ');
  assert.equal(view.cells.C7.text, ' 01/01/2023 ');
  assert.deepEqual(other.cells.C5, {text:'', fill:'#FFFF00'});
  await model.edit(id, [{r:6,c:1,format:{fill:null}}, {r:6,c:3,format:{fill:'#dDeEfF'}}]);
  const [edited] = await model.readHighlights(tabs);
  assert.equal(edited.signature, view.signature);
  assert.equal(edited.cells.A6?.fill ?? '', '');
  assert.deepEqual(edited.cells.C6, {text:'', fill:'#DDEEFF'});
  await model.edit(id, [{r:5,c:1,value:'2'}]);
  const [changed] = await model.readHighlights(tabs);
  assert.notEqual(changed.signature, view.signature);
  assert.ok(model.sheets[0].base && !model.sheets[1].base);
});

test('F and H retain their displayed text while D:E and G only indicate record presence', async () => {
  const model = await workbook(), [tab] = model.info().sheets;
  const [before] = await model.readHighlights([tab]);
  for (const addr of ['D6','G5']) assert.deepEqual(before.cells[addr], {text:'1',fill:''});
  assert.equal(before.cells.H7.text, 'Kèm theo');
  assert.equal(before.cells.F5.text, '0007');
  assert.equal(before.cells.F6.text, '0');
  for (const addr of ['D5','E5','E6']) assert.equal(before.cells[addr], undefined);
  assert.doesNotMatch(JSON.stringify(before.cells), /Giữ nguyên|Hồ sơ gốc/);
  const task = createHighlightTask(new LocalWorkbookProvider(model), 'temporary', tab.id);
  const preview = await task.scan({columns:['A','B','C'],scope:'current'});
  await model.edit(tab.id, [{r:6,c:4,value:'Nội dung mới'}]);
  const [updated] = await model.readHighlights([tab]);
  assert.deepEqual(updated.cells, before.cells);
  assert.notEqual(updated.signature, before.signature);
  const result = await task.apply(preview);
  assert.deepEqual(result.rows.map(row => row.status), ['changed']);
});

test('folio gaps and blanks are highlighted in F only and preserve attachments in H on export', async () => {
  const data = [
    '<row r="5"><c r="D5" t="str"><v>Hồ sơ 1</v></c><c r="F5" t="str"><v>1-2</v></c></row>',
    '<row r="6"><c r="D6" t="str"><v>Hồ sơ 2</v></c><c r="F6" t="str"><v>4-6</v></c></row>',
    '<row r="7"><c r="H7" s="13" t="str"><v>1, 2</v></c></row>'
  ].join('');
  const model = await workbook(shortSheet, sheetXml(data));
  const [tab] = model.info().sheets;
  const task = createHighlightTask(new LocalWorkbookProvider(model), 'folio', tab.id);
  const preview = await task.scan({scope:'current', docType:'tu_phap_ho_tich', columns:['F']});
  assert.deepEqual(preview.rows[0].issues.map(i => i.address), ['F6','F7']);
  const result = await task.apply(preview);
  assert.equal(result.rows[0].status, 'applied');
  const reopened = new WorkbookModel();
  await reopened.open(await model.exportBytes());
  const [view] = await reopened.readHighlights([tab]);
  assert.deepEqual(view.cells.F5, {text:'1-2',fill:''});
  assert.deepEqual(view.cells.F6, {text:'4-6',fill:red});
  assert.deepEqual(view.cells.F7, {text:'',fill:red});
  const {cells} = await reopened.sheet(tab.id);
  assert.equal(cells.H7.text, '1, 2');
  assert.equal(cells.H7.style.fill, '#FFFF00');
});

test('column C distinguishes native date styles, cached dates and literal text without changing the grid', async () => {
  const formats = ['yyyy-mm-dd','d/m/yyyy','dd-mm-yyyy','mm/dd/yyyy','dd/mm/yyyy','dd\\/mm\\/yyyy;@','dd&quot;/&quot;mm&quot;/&quot;yyyy'];
  const examples = formats.map((_,i) => '<row r="' + (5+i) + '"><c r="C' + (5+i) + '" s="' + (16+i) + '">' +
    (i === 3 ? '<f>DATE(2023,1,2)</f>' : '') + '<v>44928</v></c></row>');
  examples.push('<row r="12"><c r="C12" t="str" s="16"><v>02/01/2023</v></c></row>');
  examples.push('<row r="13"><c r="C13" t="str" s="16"><f>TEXT(44928,"dd/mm/yyyy")</f><v>02/01/2023</v></c></row>');
  const model = await workbook(shortSheet, sheetXml(examples.join(''), '', '', 'C13'), formats);
  const [tab] = model.info().sheets;
  const [view] = await model.readHighlights([tab]);
  assert.deepEqual([5,6,7,8].map(r => view.cells['C'+r].text), ['2023-01-02','02/01/2023','02-01-2023','01/02/2023']);
  for (const r of [5,7,8]) assert.equal(view.cells['C'+r].wrongDateFormat, true);
  for (const r of [6,9,10,11,12,13]) assert.deepEqual(view.cells['C'+r], {text:'02/01/2023',fill:''});
  assert.equal((await model.sheet(tab.id)).cells.C5.text, '02/01/2023');
  const task = createHighlightTask(new LocalWorkbookProvider(model), 'date-styles', tab.id);
  const preview = await task.scan({columns:['C'],scope:'current'});
  assert.deepEqual(preview.rows[0].changes.map(ch => ch.address), ['C5','C7','C8']);
  const result = await task.apply(preview);
  assert.equal(result.rows[0].status, 'applied');
  const reopened = new WorkbookModel();
  await reopened.open(await model.exportBytes());
  assert.deepEqual((await reopened.readHighlights([tab]))[0].cells.C8, {text:'01/02/2023',fill:red,wrongDateFormat:true});
});

test('highlight planner writes one undoable batch, verifies readback and exports uncached tabs without altering values or fonts', async () => {
  const model = await workbook();
  const provider = new LocalWorkbookProvider(model), tabs = model.info().sheets;
  const task = createHighlightTask(provider, 'in-memory', tabs[0].id);
  const before = await provider.readHighlights(tabs);
  const preview = await task.scan({columns:['A','B','C'],scope:'all'});
  assert.ok(preview.rows.every(row => row.status === 'ready'));
  assert.ok(preview.rows.every(row => row.changes.every(ch => /^[ABC]\d+$/.test(ch.address))));
  const firstTargets = preview.rows[0].changes.map(ch => ch.address);
  for (const addr of ['A5','B5','A6','C6','C7']) assert.ok(firstTargets.includes(addr),addr);
  assert.ok(!firstTargets.includes('C5'));
  assert.ok(preview.rows[1].changes.some(ch => ch.address === 'C5'));
  const result = await task.apply(preview);
  assert.deepEqual(result.rows.map(row => row.status), ['applied', 'applied']);
  assert.ok(model.sheets.every(s => !s.base));
  const after = await provider.readHighlights(tabs);
  assert.deepEqual(after.map(s => s.signature), before.map(s => s.signature));
  for (const addr of firstTargets) assert.equal(after[0].cells[addr].fill, red);
  assert.equal(after[1].cells.A5.fill, red);
  assert.equal(after[1].cells.C5.fill, red);
  assert.equal(provider.undo().dirty, false);
  assert.deepEqual(await provider.readHighlights(tabs), before);
  assert.equal(provider.redo().dirty, true);
  const bytes = await provider.exportBytes(tabs[0].id);
  assert.ok(model.sheets.every(s => !s.base));
  const zip = await JSZip.loadAsync(bytes, {checkCRC32:true});
  const xml = parseXml(await zip.file('xl/worksheets/sheet2.xml').async('string'));
  assert.equal(one(xml.root,'dimension').attrs.ref, 'A1:C5');
  const cells = kids(one(one(xml.root,'sheetData'),'row'),'c');
  assert.deepEqual(cells.map(c => c.attrs.r), ['A5','B5','C5']);
  assert.equal(text(one(cells[1], 'v')), '1');
  assert.equal(one(cells[2], 'v'), undefined);
  const reopened = new WorkbookModel();
  await reopened.open(bytes);
  assert.deepEqual(await reopened.readHighlights(tabs), after);
  const {cells:first} = await reopened.sheet(tabs[0].id);
  assert.equal(first.A5.text, '9');
  assert.equal(first.B5.text, 'HS-01');
  assert.equal(first.C5.text, '01/01/2023');
  assert.equal(first.C6.raw, '=IF(1,"","C")');
  assert.equal(first.C6.note, 'Giữ ghi chú');
  assert.deepEqual(first.C6.style, {...model.styles.display(11),fill:red});
  assert.equal(first.G5.text, 'Giữ nguyên');
  assert.equal(first.E5.raw, '=IF(1,"","E")');
  assert.deepEqual(first.E5.style, model.styles.display(11));
  assert.deepEqual(first.D5.style, model.styles.display(13));
  assert.deepEqual((await reopened.sheet(tabs[1].id)).cells.C5.style, {...model.styles.display(13),fill:red});
});

test('clearing selected red cells in local Excel is verified and can be undone', async () => {
  const model = await workbook();
  const provider = new LocalWorkbookProvider(model), [tab] = model.info().sheets;
  await provider.writeHighlights([{id:tab.id,changes:[{r:5,c:3},{r:6,c:3}]}]);
  const task = createHighlightTask(provider,'local-clear',tab.id);
  const preview = await task.scan({mode:'clear',scope:'current',columns:['C']});
  assert.deepEqual(preview.rows[0].changes.map(ch=>ch.address),['C5','C6']);
  const result = await task.apply(preview,{selection:new Map([[tab.id,new Set(['C5'])]])});
  assert.equal(result.rows[0].status,'applied');
  let [view] = await provider.readHighlights([tab]);
  assert.equal(view.cells.C5.fill,'');
  assert.equal(view.cells.C6.fill,red);
  provider.undo();
  [view] = await provider.readHighlights([tab]);
  assert.equal(view.cells.C5.fill,red);
});

test('checked addresses are scoped by tab, undo together and survive Excel export without changing unchecked fills', async () => {
  const model = await workbook(sheetXml(rows)), tabs = model.info().sheets;
  const provider = new LocalWorkbookProvider(model);
  const task = createHighlightTask(provider, 'checked', tabs[0].id);
  const before = await provider.readHighlights(tabs);
  const preview = await task.scan({scope:'all',columns:['A','B','C']});
  const selection = new Map([
    [tabs[0].id, new Set(['A5','C6'])],
    [tabs[1].id, new Set(['B5','C6'])]
  ]);
  const expected = await provider.readHighlights(tabs);
  for (const view of expected) {
    for (const address of selection.get(view.id)) view.cells[address].fill = red;
    assert.equal(view.cells.A6.fill, '#FFFF00');
  }
  const result = await task.apply(preview, {selection,onlyBlank:false});
  assert.deepEqual(result.rows.map(row => row.status), ['applied','applied']);
  assert.deepEqual(await provider.readHighlights(tabs), expected);
  assert.equal(provider.undo().dirty, false);
  assert.deepEqual(await provider.readHighlights(tabs), before);
  assert.equal(provider.redo().dirty, true);
  assert.deepEqual(await provider.readHighlights(tabs), expected);
  const reopened = new WorkbookModel();
  await reopened.open(await provider.exportBytes(tabs[0].id));
  assert.deepEqual(await reopened.readHighlights(tabs), expected);
  const first = await reopened.sheet(tabs[0].id);
  assert.equal(first.cells.C6.raw, '=IF(1,"","C")');
  assert.equal(first.cells.C6.note, 'Giữ ghi chú');
  assert.equal(first.cells.D5.style.fill, '#FFFF00');
});

test('blank-only selection accepts whitespace and empty formula results but skips nonblank errors and unchecked blanks', async () => {
  const model = await workbook(shortSheet, sheetXml(rows.replace('HS-01','   ')));
  const tabs = model.info().sheets, id = tabs[0].id;
  const task = createHighlightTask(new LocalWorkbookProvider(model), 'checked-blanks', id);
  const preview = await task.scan({scope:'all',columns:['A','B','C']});
  const blank = new Map(preview.rows[0].issues.map(issue => [issue.address,issue.blank]));
  for (const address of ['B5','A6','C6']) assert.equal(blank.get(address), true, address);
  for (const address of ['A5','C7']) assert.equal(blank.get(address), false, address);
  const selection = new Map([[id, new Set(['A5','B5','C6','C7'])]]);
  const expected = await model.readHighlights(tabs);
  expected[0].cells.B5.fill = red;
  expected[0].cells.C6.fill = red;
  const result = await task.apply(preview, {selection,onlyBlank:true});
  assert.equal(result.rows[0].status, 'applied');
  assert.deepEqual(await model.readHighlights(tabs), expected);
  const reopened = new WorkbookModel();
  await reopened.open(await model.exportBytes());
  assert.deepEqual(await reopened.readHighlights(tabs), expected);
});

test('an explicitly empty highlight selection leaves every tab and the undo history untouched', async () => {
  const model = await workbook(), tabs = model.info().sheets;
  const task = createHighlightTask(new LocalWorkbookProvider(model), 'none-checked', tabs[0].id);
  const before = await model.readHighlights(tabs);
  const preview = await task.scan({scope:'all',columns:['A','B','C']});
  assert.ok(preview.rows.every(row => row.changes.length > 0));
  await task.apply(preview, {selection:new Map(),onlyBlank:false});
  assert.deepEqual(await model.readHighlights(tabs), before);
  assert.equal(model.status().dirty, false);
  assert.equal(model.status().canUndo, false);
});

test('formatting pending content preserves the original edit and geometry on undo, including newly visible C', async () => {
  const model = await workbook();
  const [first, other] = model.info().sheets;
  await model.edit(first.id, [{r:5,c:3,value:'2020',format:{bold:true,fill:'#112233'}}]);
  const before = await model.sheet(first.id);
  await model.writeHighlights([{id:first.id,changes:[{r:5,c:3}, {r:5,c:1}]}, {id:other.id,changes:[{r:5,c:3}]}]);
  assert.equal((await model.sheet(other.id)).maxCol, 3);
  const edited = await model.sheet(first.id);
  assert.deepEqual(edited.cells.C5, {...before.cells.C5,style:{...before.cells.C5.style,fill:red}});
  assert.equal(edited.maxCol, 8);
  model.undo();
  assert.deepEqual(await model.sheet(first.id), before);
  assert.equal((await model.sheet(other.id)).maxCol, 2);
  assert.equal(model.status().dirty, true);
});

test('the A:C highlight task keeps STT backups valid in memory and after reopening', async () => {
  const model = await workbook(), tabs = model.info().sheets;
  const storage = {save(key, value) { this.value = structuredClone(value); }, load() { return this.value; }};
  const task = createSerialTask(new LocalWorkbookProvider(model), 'original', storage);
  const result = await task.apply(await task.scan());
  assert.deepEqual(result.rows.map(row => row.status), ['applied','applied']);
  const before = await model.readSerials(tabs);
  const highlight = createHighlightTask(new LocalWorkbookProvider(model), 'original', tabs[0].id);
  const marked = await highlight.apply(await highlight.scan({columns:['A','B','C'],scope:'all'}));
  assert.deepEqual(marked.rows.map(row => row.status), ['applied','applied']);
  assert.deepEqual(await model.readSerials(tabs), before);
  const reopened = new WorkbookModel();
  await reopened.open(await model.exportBytes());
  assert.deepEqual(await reopened.readSerials(tabs), before);
  const restore = createSerialTask(new LocalWorkbookProvider(reopened), 'original', storage);
  const restored = await restore.apply(await restore.restorePreview());
  assert.deepEqual(restored.rows.map(row => row.status), ['applied','applied']);
  const [first,other] = await reopened.readHighlights(tabs);
  assert.equal(first.cells.A5.text, '9');
  assert.equal(first.cells.C6.fill, red);
  assert.equal(other.cells.C5.fill, red);
});

test('highlight batches reject invalid coordinates, merges, locked ranges and unsafe sheets before any mutation', async () => {
  const locked = '<row r="5"><c r="A5"><f t="array" ref="A5:B6">1</f><v>1</v></c><c r="C5" cm="1"/><c r="F5" cm="1"/></row>';
  const model = await workbook(sheetXml(locked, '<mergeCells count="1"><mergeCell ref="B7:F7"/></mergeCells>'));
  const tabs = model.info().sheets;
  const [first, other] = await model.readHighlights(tabs);
  assert.equal(other.cells.B6.locked, true);
  assert.equal(other.cells.C5.locked, true);
  assert.equal(other.cells.F5.locked, true);
  const firstBatch = {id:first.id,changes:[{r:5,c:2}]};
  for (const [r,c] of [[5,1],[5,2],[5,3],[6,2],[7,2],[7,3],[4,1],[100001,2],[5.25,3],[7,1.5],
    [5,0],[5,4],[5,5],[5,6],[7,6],[5,7],[5,9]]) {
    await assert.rejects(model.writeHighlights([firstBatch, {id:other.id,changes:[{r,c}]}]));
  }
  await assert.rejects(model.writeHighlights([firstBatch, firstBatch]));
  await assert.rejects(model.writeHighlights([{id:first.id,changes:[{r:5,c:2},{r:5,c:2}]}]));
  await assert.rejects(model.readHighlights([{id:first.id,name:'1-1'}]), /Tên sheet/);
  assert.equal(model.status().dirty, false);
  assert.deepEqual(await model.readHighlights(tabs), [first, other]);
  for (const xml of [sheetXml(second, '<sheetProtection sheet="1"/>'), sheetXml(second + '<row r="100001"/>')]) {
    const unsafe = await workbook(xml);
    const [,view] = await unsafe.readHighlights(tabs);
    assert.ok(view.protected || view.truncated);
    await assert.rejects(unsafe.writeHighlights([firstBatch, {id:view.id, changes:[{r:5,c:2}]}]));
    assert.equal(unsafe.status().dirty, false);
  }
});

test('detailed local scans read metadata and formula flags through preview, fill and undo', async () => {
  const data = [
    '<row r="3"><c r="A3" t="str"><v>Năm: 2024</v></c></row>',
    '<row r="4"><c r="H4" t="str"><v>Hồ sơ kèm theo</v></c></row>',
    '<row r="5"><c r="A5"><f>ROW()-4</f><v>1</v></c><c r="B5"><v>1</v></c>',
    '<c r="C5" t="str"><v>31/04/2024</v></c><c r="D5" t="str"><v>Hồ sơ</v></c>',
    '<c r="G5" t="str"><v>Ghi chú cũ</v></c><c r="H5"><v>3</v></c></row>'
  ].join('');
  const model = await workbook(shortSheet, sheetXml(data));
  const [tab] = model.info().sheets;
  const provider = new LocalWorkbookProvider(model);
  const detailed = [{ ...tab, detailed:true }];
  const [before] = await model.readHighlights(detailed);
  assert.equal(before.cells.A3.text, 'Năm: 2024');
  assert.equal(before.cells.H4.text, 'Hồ sơ kèm theo');
  assert.equal(before.cells.A5.formula, true);
  assert.equal(before.cells.D5.text, 'Hồ sơ');
  const task = createHighlightTask(provider, 'temporary', tab.id);
  const report = await task.scan({ scope:'current', docType:'tu_phap_ho_tich', detailed:true, columns:['A','C','G','H'] });
  assert.deepEqual(report.rows[0].issues.map(i => i.address), ['A5','C5','G5']);
  assert.equal((await task.apply(report)).rows[0].status, 'applied');
  const [after] = await model.readHighlights(detailed);
  assert.equal(after.cells.C5.fill, red);
  assert.deepEqual(after.cells.G5, before.cells.G5);
  assert.equal(provider.undo().dirty, false);
  assert.deepEqual((await model.readHighlights(detailed))[0].cells, before.cells);
  await model.edit(tab.id, [{r:3,c:1,value:'Năm: 2025'}]);
  assert.notEqual((await model.readHighlights(detailed))[0].signature, before.signature);
});

test('local Excel Tư pháp hộ tịch highlights and clears column H with undo and export round-trip', async () => {
  const data = [
    '<row r="5"><c r="A5"><v>1</v></c><c r="B5" t="str"><v>1/2024</v></c><c r="C5" t="str"><v>01/05/2024</v></c><c r="D5" t="str"><v>Hồ sơ 1</v></c><c r="F5" t="str"><v>1-2</v></c><c r="H5" t="str"><v>1, 2, 3, GSK, Tờ khai</v></c></row>',
    '<row r="6"><c r="A6"><v>2</v></c><c r="B6" t="str"><v>2/2024</v></c><c r="C6" t="str"><v>02/05/2024</v></c><c r="D6" t="str"><v>Hồ sơ 2</v></c><c r="F6" t="str"><v>3-5</v></c></row>',
    '<row r="7"><c r="A7"><v>3</v></c><c r="B7" t="str"><v>3/2024</v></c><c r="C7" t="str"><v>03/05/2024</v></c><c r="D7" t="str"><v>Hồ sơ 3</v></c><c r="F7"><v>6</v></c><c r="H7" t="str"><v>1, 1</v></c></row>',
    '<row r="8"><c r="A8"><v>4</v></c><c r="B8" t="str"><v>4/2024</v></c><c r="C8" t="str"><v>04/05/2024</v></c><c r="D8" t="str"><v>Hồ sơ 4</v></c><c r="F8"><v>7</v></c></row>'
  ].join('');
  const model = await workbook(shortSheet, sheetXml(data));
  const [tab] = model.info().sheets;
  const provider = new LocalWorkbookProvider(model);
  const task = createHighlightTask(provider, 'local-civil-h', tab.id);
  const preview = await task.scan({ scope:'current', docType:'tu_phap_ho_tich' });
  assert.deepEqual(preview.rows[0].changes.map(c => c.address), ['H6','H7']);
  const applied = await task.apply(preview);
  assert.equal(applied.rows[0].status, 'applied');
  const reopened = new WorkbookModel();
  await reopened.open(await provider.exportBytes(tab.id));
  const [view] = await reopened.readHighlights([tab]);
  assert.equal(view.cells.H5.fill, '');
  assert.equal(view.cells.H6.fill, red);
  assert.equal(view.cells.H7.fill, red);
  assert.equal(view.cells.H8?.fill || '', '');
  const clearPreview = await task.scan({ mode:'clear', scope:'current', docType:'tu_phap_ho_tich' });
  assert.deepEqual(clearPreview.rows[0].changes.map(c => c.address), ['H6','H7']);
  assert.equal((await task.apply(clearPreview)).rows[0].status, 'applied');
  const [cleared] = await provider.readHighlights([tab]);
  assert.equal(cleared.cells.H6?.fill || '', '');
  assert.equal(cleared.cells.H7?.fill || '', '');
  provider.undo();
  const [restored] = await provider.readHighlights([tab]);
  assert.equal(restored.cells.H6.fill, red);
  assert.equal(restored.cells.H7.fill, red);
});
