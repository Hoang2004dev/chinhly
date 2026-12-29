import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import {WorkbookModel} from '../src/lib/workbook-model.js';
import {rowFormula} from '../src/lib/workbook-rows.js';

async function buildBook({sheet1Xml,sheet2Xml,definedNames=''}={}){
  const zip=new JSZip();
  zip.file('[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+
    '<Default Extension="xml" ContentType="application/xml"/>'+
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'+
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'+
    '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'+
    '</Types>');
  zip.file('_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'+
    '</Relationships>');
  zip.file('xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'+
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'+
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'+
    '</Relationships>');
  zip.file('xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'+
    '<sheets><sheet name="Bang1" sheetId="1" r:id="rId1"/><sheet name="Bang2" sheetId="2" r:id="rId2"/></sheets>'+
    definedNames+'</workbook>');
  zip.file('xl/styles.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'+
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'+
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'+
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'+
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'+
    '</styleSheet>');
  zip.file('xl/worksheets/sheet1.xml',sheet1Xml);
  zip.file('xl/worksheets/sheet2.xml',sheet2Xml ||
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B2"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>');
  return zip.generateAsync({type:'uint8array'});
}

async function openBook(bytes){
  const m=new WorkbookModel(), info=await m.open(bytes);
  return [m,...info.sheets.map(s=>s.id)];
}

test('insert columns left/right copies blank template style and width, shifts cells/merges and roundtrips',async()=>{
  const sheet1Xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    '<dimension ref="A1:D4"/>'+
    '<cols><col min="2" max="2" width="18" customWidth="1"/></cols>'+
    '<sheetData>'+
    '<row r="1"><c r="A1" t="inlineStr"><is><t>Tiêu đề</t></is></c></row>'+
    '<row r="2"><c r="A2" t="inlineStr"><is><t>Cột A</t></is></c><c r="B2" s="1" t="inlineStr"><is><t>Cột B</t></is></c><c r="C2" t="inlineStr"><is><t>Cột C</t></is></c></row>'+
    '</sheetData>'+
    '<mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>'+
    '</worksheet>';
  const [m,id]=await openBook(await buildBook({sheet1Xml}));
  await m.edit(id,[{r:3,c:2,value:'Mới',format:{italic:true}}]);
  await m.layout(id,{cols:{2:145}});
  await m.cols(id,{action:'insert',start:2,count:2,templateCol:2});
  const a=await m.sheet(id);
  assert.equal(a.maxCol,6);
  assert.equal(a.cells.A2.text,'Cột A');
  assert.equal(a.cells.D2.text,'Cột B');
  assert.equal(a.cells.E2.text,'Cột C');
  assert.equal(a.cells.D3.text,'Mới');
  assert.equal(a.cells.B2.text,'');
  assert.equal(a.cells.B2.style.bold,true);
  assert.equal(a.cells.C3.style.italic,true);
  assert.equal(a.widths[2],145);assert.equal(a.widths[3],145);assert.equal(a.widths[4],145);
  assert.deepEqual(a.merges,[{r1:1,r2:1,c1:1,c2:5}]);

  m.undo();
  const reverted=await m.sheet(id);
  assert.equal(reverted.cells.B2.text,'Cột B');assert.equal(reverted.maxCol,4);
  m.redo();
  const reapplied=await m.sheet(id);
  assert.equal(reapplied.cells.D2.text,'Cột B');

  const bytes=await m.exportBytes(), [re,id2]=await openBook(bytes), b=await re.sheet(id2);
  assert.equal(b.cells.D2.text,'Cột B');assert.equal(b.cells.B2.style.bold,true);
  assert.equal(b.widths[2],145);assert.deepEqual(b.merges,[{r1:1,r2:1,c1:1,c2:5}]);
});

test('delete columns updates formulas, cross-sheet refs, autoFilter, print area, and undo/redo',async()=>{
  const sheet1Xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    '<dimension ref="A1:E4"/>'+
    '<sheetData>'+
    '<row r="1"><c r="A1" t="inlineStr"><is><t>H1</t></is></c><c r="B1" t="inlineStr"><is><t>H2</t></is></c><c r="C1" t="inlineStr"><is><t>H3</t></is></c><c r="D1" t="inlineStr"><is><t>H4</t></is></c></row>'+
    '<row r="2"><c r="A2"><v>10</v></c><c r="B2"><v>20</v></c><c r="C2"><v>30</v></c><c r="D2"><f>SUM(A2:C2)</f><v>60</v></c><c r="E2"><f>B2+1</f><v>21</v></c></row>'+
    '</sheetData>'+
    '<autoFilter ref="A1:D4"><filterColumn colId="2"/><filterColumn colId="3"/></autoFilter>'+
    '<mergeCells count="2"><mergeCell ref="B3:C3"/><mergeCell ref="B4:D4"/></mergeCells>'+
    '</worksheet>';
  const sheet2Xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    '<dimension ref="A1:B2"/>'+
    '<sheetData><row r="1"><c r="A1"><f>Bang1!$D$2+Bang1!B2</f><v>80</v></c></row></sheetData>'+
    '</worksheet>';
  const definedNames='<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">Bang1!$A$1:$E$4</definedName></definedNames>';
  const [m,id,other]=await openBook(await buildBook({sheet1Xml,sheet2Xml,definedNames}));

  await m.cols(id,{action:'delete',start:2,count:2}); // Delete B and C
  const a=await m.sheet(id), b=await m.sheet(other);
  assert.equal(a.cells.A2.text,'10');
  assert.equal(a.cells.B2.raw,'=SUM(A2:A2)');
  assert.equal(a.cells.C2.raw,'=#REF!+1');
  assert.equal(b.cells.A1.raw,'=Bang1!$B$2+#REF!');
  assert.deepEqual(a.merges,[]); // B3:C3 deleted, B4:D4 collapsed to B4:B4 -> unmerged

  const bytes=await m.exportBytes(), [re,id2]=await openBook(bytes);
  assert.equal((await re.sheet(id2)).cells.B2.raw,'=SUM(A2:A2)');
  const zip=await JSZip.loadAsync(bytes);
  const s1=await zip.file('xl/worksheets/sheet1.xml').async('string');
  assert.match(s1,/autoFilter ref="A1:B4"/);
  assert.match(s1,/filterColumn colId="1"/);
  assert.doesNotMatch(s1,/colId="2"/);
  const wb=await zip.file('xl/workbook.xml').async('string');
  assert.match(wb,/Bang1!\$A\$1:\$C\$4/);

  m.undo();
  assert.equal((await m.sheet(id)).cells.D2.raw,'=SUM(A2:C2)');
  assert.equal((await m.sheet(other)).cells.A1.raw,'=Bang1!$D$2+Bang1!B2');
});

test('column guards reject invalid ranges and exceeding 512 columns',async()=>{
  const sheet1Xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B2"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>';
  const [m,id]=await openBook(await buildBook({sheet1Xml}));
  await assert.rejects(()=>m.cols(id,{action:'delete',start:2,count:2}),/Khoảng cột/);
  await assert.rejects(()=>m.cols(id,{action:'insert',start:1,count:511,templateCol:1}),/Khoảng cột/);
  assert.equal(rowFormula('SUM($B$2:D5)+SUM(1:5)+"C9"','S1','S1',{axis:'col',action:'insert',start:3,count:2}),
    'SUM($B$2:F5)+SUM(1:5)+"C9"');
  assert.equal(rowFormula('B:D','S1','S1',{axis:'col',action:'delete',start:2,count:3}),'#REF!');
});

test('setColumnsVisibleMany hides and restores G and H across sheets atomically with width preservation',async()=>{
  const sheet1Xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    '<dimension ref="A1:I5"/>'+
    '<cols><col min="7" max="7" width="9.5" customWidth="1"/><col min="8" max="8" width="14" customWidth="1" hidden="1"/></cols>'+
    '<sheetData><row r="1"><c r="G1"><v>1</v></c><c r="H1"><v>2</v></c></row></sheetData>'+
    '</worksheet>';
  const sheet2Xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    '<dimension ref="A1:H4"/>'+
    '<cols><col min="7" max="8" width="12" customWidth="1"/></cols>'+
    '<sheetData><row r="1"><c r="G1"><v>3</v></c><c r="H1"><v>4</v></c></row></sheetData>'+
    '</worksheet>';
  const [m,id1,id2]=await openBook(await buildBook({sheet1Xml,sheet2Xml}));

  assert.equal((await m.sheet(id1)).widths[7],72);
  assert.equal((await m.sheet(id1)).widths[8],0);
  assert.equal((await m.sheet(id2)).widths[7],89);
  assert.equal((await m.sheet(id2)).widths[8],89);

  const hideRes=await m.setColumnsVisibleMany([id1,id2],[7,8],false);
  assert.equal(hideRes.updatedSheetCount,2);
  assert.equal(hideRes.updatedColumnCount,3); // id1 col 8 was already hidden
  assert.equal((await m.sheet(id1)).widths[7],0);
  assert.equal((await m.sheet(id1)).widths[8],0);
  assert.equal((await m.sheet(id2)).widths[7],0);
  assert.equal((await m.sheet(id2)).widths[8],0);

  const hiddenBytes=await m.exportBytes();
  const hiddenZip=await JSZip.loadAsync(hiddenBytes);
  const s2Xml=await hiddenZip.file('xl/worksheets/sheet2.xml').async('string');
  assert.match(s2Xml,/<col[^>]*min="7"[^>]*max="7"[^>]*width="12"[^>]*hidden="1"/);
  assert.match(s2Xml,/<col[^>]*min="8"[^>]*max="8"[^>]*width="12"[^>]*hidden="1"/);

  const [reHidden,reId1,reId2]=await openBook(hiddenBytes);
  assert.equal((await reHidden.sheet(reId1)).widths[7],0);
  assert.equal((await reHidden.sheet(reId2)).widths[8],0);

  // Restoring from reopened file recovers raw widths stored on hidden <col> tags (14*7+5 = 103)
  const showRes=await reHidden.setColumnsVisibleMany([reId1,reId2],[7,8],true);
  assert.equal(showRes.updatedSheetCount,2);
  assert.equal(showRes.updatedColumnCount,4);
  assert.equal((await reHidden.sheet(reId1)).widths[7],72);
  assert.equal((await reHidden.sheet(reId1)).widths[8],103);
  assert.equal((await reHidden.sheet(reId2)).widths[7],89);
  assert.equal((await reHidden.sheet(reId2)).widths[8],89);

  // Atomic Ctrl+Z undo in original model reverts both sheets in 1 step
  m.undo();
  assert.equal((await m.sheet(id1)).widths[7],72);
  assert.equal((await m.sheet(id2)).widths[7],89);
  assert.equal((await m.sheet(id2)).widths[8],89);
});

test('move columns shifts cells and widths, exports cleanly, and supports undo/redo',async()=>{
  const sheet1Xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'+
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    '<dimension ref="A1:D2"/>'+
    '<cols><col min="2" max="2" width="16" customWidth="1"/><col min="3" max="3" width="22" customWidth="1"/></cols>'+
    '<sheetData>'+
    '<row r="1"><c r="A1" t="inlineStr"><is><t>ColA</t></is></c><c r="B1" t="inlineStr"><is><t>ColB</t></is></c><c r="C1" t="inlineStr"><is><t>ColC</t></is></c><c r="D1" t="inlineStr"><is><t>ColD</t></is></c></row>'+
    '</sheetData>'+
    '</worksheet>';
  const [m,id]=await openBook(await buildBook({sheet1Xml}));
  const before=(await m.sheet(id));
  const widthB=before.widths[2];
  await m.cols(id,{action:'move',start:2,count:1,dest:4});
  const after=await m.sheet(id);
  assert.equal(after.cells.A1.text,'ColA');
  assert.equal(after.cells.B1.text,'ColC');
  assert.equal(after.cells.C1.text,'ColB');
  assert.equal(after.cells.D1.text,'ColD');
  assert.equal(after.widths[3],widthB);

  m.undo();
  assert.equal((await m.sheet(id)).cells.B1.text,'ColB');
  m.redo();
  assert.equal((await m.sheet(id)).cells.C1.text,'ColB');

  const [re,id2]=await openBook(await m.exportBytes());
  const roundtrip=await re.sheet(id2);
  assert.equal(roundtrip.cells.B1.text,'ColC');
  assert.equal(roundtrip.cells.C1.text,'ColB');
});
