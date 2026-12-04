import test from 'node:test';
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import JSZip from 'jszip';
import {WorkbookModel} from '../src/lib/workbook-model.js';
import {parseXml,kids,one,text} from '../src/lib/workbook-xml.js';

const sample=await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url));
const sheet1='xl/worksheets/sheet1.xml',sheet2='xl/worksheets/sheet2.xml';
async function open(bytes){
  const m=new WorkbookModel();await m.open(bytes);return m;
}
const commentNs='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
async function names(m){
  const wb=await JSZip.loadAsync(await m.exportBytes());
  return kids(one(parseXml(await wb.file('xl/workbook.xml').async('string')).root,'definedNames'),'definedName').map(n=>[n.attrs.localSheetId,text(n)]);
}

test('rename, move, clone and delete adjust sheet references, local names and unsaved formula edits as single transactions',async()=>{
  const z=await JSZip.loadAsync(sample);
  const orig="'33-147'!";
  z.file('xl/workbook.xml',(await z.file('xl/workbook.xml').async('string')).replace('</x:sheets>', '</x:sheets><x:definedNames><x:definedName name="_xlnm._FilterDatabase" localSheetId="0">'+orig+'$A$4:$G$7</x:definedName><x:definedName name="FirstDoc">'+orig+'$A$5</x:definedName></x:definedNames>'));
  z.file(sheet2,(await z.file(sheet2).async('string')).replace('>1+2</x:f>','>'+orig+'A5&amp;"'+orig+'"</x:f>').replace('</x:worksheet>','<x:hyperlinks><x:hyperlink ref="A1" location="'+orig+'A5"/></x:hyperlinks></x:worksheet>'));
  const m=await open(await z.generateAsync({type:'uint8array'}));
  const [a,b]=m.sheets.map(s=>s.id);
  await m.edit(b,[{r:2,c:2,value:"='33-147'!B5"}]);
  await m.sheetAction(a,'rename',"O'Brien");
  assert.equal((await m.sheet(b)).cells.B3.raw,'=\'O\'\'Brien\'!A5&"'+orig+'"');
  assert.equal((await m.sheet(b)).cells.B2.raw,"='O''Brien'!B5");
  const renamed=await JSZip.loadAsync(await m.exportBytes());
  assert.match(await renamed.file(sheet2).async('string'),/location="'O''Brien'!A5"/);
  await m.sheetAction(a,'move',1);
  assert.deepEqual(await names(m),[['1',"'O''Brien'!$A$4:$G$7"],[undefined,"'O''Brien'!$A$5"]]);
  await m.sheetAction(a,'clone','Bản sao');
  assert.deepEqual((await names(m))[2],['2',"'Bản sao'!$A$4:$G$7"]);
  await m.sheetAction(a,'delete');
  assert.equal((await m.sheet(b)).cells.B2.raw,'=#REF!B5');
  assert.deepEqual(await names(m),[[undefined,'#REF!$A$5'],['1',"'Bản sao'!$A$4:$G$7"]]);
  m.undo();assert.equal((await m.sheet(b)).cells.B2.raw,"='O''Brien'!B5");
  m.redo();assert.equal((await m.sheet(b)).cells.B2.raw,'=#REF!B5');
  const reopened=await open(await m.exportBytes(b));
  assert.equal(reopened.active,b);assert.equal(reopened.sheets[0].name,'Ghi chú mẫu');
});

test('deleting a sheet cleans private parts and preserves a drawing shared with another sheet',async()=>{
  const z=await JSZip.loadAsync(sample), drawing='xl/drawings/drawing1.xml',note='xl/comments1.xml';
  const drawingLink='<Relationship Id="d" Type="'+commentNs+'/drawing" Target="../drawings/drawing1.xml"/>';
  const rr=links=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+links+'</Relationships>';
  for(const s of [sheet1,sheet2]){
    z.file(s,(await z.file(s).async('string')).replace('</x:worksheet>','<x:drawing xmlns:r="'+commentNs+'" r:id="d"/></x:worksheet>'));
    z.file(s.replace(/([^/]+)$/,'_rels/$1.rels'),rr(drawingLink+(s===sheet1?'<Relationship Id="n" Type="'+commentNs+'/comments" Target="../comments1.xml"/>':'')));
  }
  z.file(drawing,'<wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>');
  z.file(note,'<comments/>');
  const m=await open(await z.generateAsync({type:'uint8array'}));
  const [a,b]=m.sheets.map(x=>x.id);await m.sheetAction(a,'delete');
  const zip=await JSZip.loadAsync(await m.exportBytes());assert.ok(zip.file(drawing));assert.equal(zip.file(note),null);assert.equal(zip.file('xl/worksheets/_rels/sheet1.xml.rels'),null);
  await assert.rejects(m.sheetAction(b,'delete'),/ít nhất/);
  m.undo();const restored=await JSZip.loadAsync(await m.exportBytes());assert.ok(restored.file(note));
});
