import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import {WorkbookModel} from '../src/lib/workbook-model.js';

async function buildBook(sheetXml){
  const zip=new JSZip();
  zip.file('[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+
    '<Default Extension="xml" ContentType="application/xml"/>'+
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'+
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'+
    '</Types>');
  zip.file('_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'+
    '</Relationships>');
  zip.file('xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<Relationships xmlns="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'+
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'+
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'+
    '</Relationships>');
  zip.file('xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'+
    '<sheets><sheet name="Bang1" sheetId="1" r:id="rId1"/></sheets></workbook>');
  zip.file('xl/styles.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'+
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'+
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'+
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'+
    '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'+
    '</styleSheet>');
  zip.file('xl/worksheets/sheet1.xml',sheetXml);
  return zip.generateAsync({type:'uint8array'});
}

async function openBook(bytes){
  const m=new WorkbookModel(), info=await m.open(bytes);
  return [m,info.sheets[0].id];
}

test('merge promotes or preserves top-left value, clears covered cells, exports and undoes atomically',async()=>{
  const sheetXml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    '<dimension ref="A1:D4"/>'+
    '<sheetData>'+
    '<row r="1"><c r="B1" t="inlineStr"><is><t>Tiêu đề</t></is></c><c r="C1" t="inlineStr"><is><t>Bị xóa</t></is></c></row>'+
    '<row r="2"><c r="A2" t="inlineStr"><is><t>Gốc</t></is></c><c r="B2" t="inlineStr"><is><t>Phụ</t></is></c></row>'+
    '</sheetData>'+
    '</worksheet>';
  const [m,id]=await openBook(await buildBook(sheetXml));
  // Empty anchor A1 promotes B1 and clears B1, C1
  await m.merge(id,{r1:1,c1:1,r2:1,c2:3},'merge');
  let sh=await m.sheet(id);
  assert.deepEqual(sh.merges,[{r1:1,r2:1,c1:1,c2:3}]);
  assert.equal(sh.cells.A1.text,'Tiêu đề');
  assert.equal(sh.cells.B1?.text??'','');
  assert.equal(sh.cells.C1?.text??'','');

  // Editing covered cell B1 redirects to anchor A1
  await m.edit(id,[{r:1,c:2,value:'Mới'}]);
  assert.equal((await m.sheet(id)).cells.A1.text,'Mới');
  m.undo();

  // Undo merge restores original empty A1 and non-empty B1/C1
  m.undo();
  sh=await m.sheet(id);
  assert.deepEqual(sh.merges,[]);
  assert.equal(sh.cells.A1?.text??'','');
  assert.equal(sh.cells.B1.text,'Tiêu đề');
  assert.equal(sh.cells.C1.text,'Bị xóa');

  m.redo();
  const bytes=await m.exportBytes(), [re,id2]=await openBook(bytes);
  sh=await re.sheet(id2);
  assert.deepEqual(sh.merges,[{r1:1,r2:1,c1:1,c2:3}]);
  assert.equal(sh.cells.A1.text,'Tiêu đề');
  assert.equal(sh.cells.B1?.text??'','');
});

test('unmerge removes intersecting merges, removes empty mergeCells tag, and survives row/col shifts',async()=>{
  const sheetXml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    '<dimension ref="A1:D4"/>'+
    '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Gộp</t></is></c></row></sheetData>'+
    '<mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>'+
    '</worksheet>';
  const [m,id]=await openBook(await buildBook(sheetXml));
  await m.merge(id,{r1:1,c1:2,r2:1,c2:2},'unmerge');
  assert.deepEqual((await m.sheet(id)).merges,[]);

  // Now formerly covered cell B1 can be edited independently
  await m.edit(id,[{r:1,c:2,value:'Riêng'}]);
  assert.equal((await m.sheet(id)).cells.A1.text,'Gộp');
  assert.equal((await m.sheet(id)).cells.B1.text,'Riêng');

  const bytes=await m.exportBytes();
  const zip=await JSZip.loadAsync(bytes);
  const xml=await zip.file('xl/worksheets/sheet1.xml').async('string');
  assert.doesNotMatch(xml,/mergeCells/);

  // Undo edit and unmerge, then merge B2:C3 and insert a column before B -> shifts to C2:D3
  m.undo();m.undo();
  assert.deepEqual((await m.sheet(id)).merges,[{r1:1,r2:1,c1:1,c2:3}]);
  await m.merge(id,{r1:2,c1:2,r2:3,c2:3},'merge');
  await m.cols(id,{action:'insert',start:2,count:1,templateCol:2});
  assert.deepEqual((await m.sheet(id)).merges,[{r1:1,r2:1,c1:1,c2:4},{r1:2,r2:3,c1:3,c2:4}]);
});
