import test from 'node:test';
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import JSZip from 'jszip';
import {WorkbookModel} from '../src/lib/workbook-model.js';
import {parseXml,one,kids,text} from '../src/lib/workbook-xml.js';

const original=await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url));
const sheet1='xl/worksheets/sheet1.xml', sheet2='xl/worksheets/sheet2.xml';
async function open(bytes=original){const m=new WorkbookModel();const i=await m.open(bytes);return [m,...i.sheets.map(s=>s.id)];}
async function zipModified(updater){
  const z=await JSZip.loadAsync(original);await updater(z);return z.generateAsync({type:'uint8array'});
}
test('reads sample dimensions, merged title, rendered 0007, formula and cache',async()=>{
  const [m,id,id2]=await open();const a=await m.sheet(id),b=await m.sheet(id2);
  assert.deepEqual([a.maxRow,a.maxCol],[84,7]);
  assert.match(a.cells.A1.text,/MỤC LỤC/);assert.equal(a.cells.A1.style.font,'Times New Roman');
  assert.deepEqual(a.merges[0],{r1:1,r2:1,c1:1,c2:7});assert.equal(b.cells.B2.text,'0007');
  assert.equal(b.cells.B3.raw,'=1+2');assert.equal(b.cells.B3.text,'3');
});
test('evicted sheets retain edits, search, undo and base formatting on export',async()=>{
  const sample=await readFile(new URL('../MAU_THU/6. MỤC LỤC AN VIỄN SCAN 5_12.xlsx',import.meta.url));
  const [model,id,...others]=await open(sample);
  const originalCell=(await model.sheet(id)).cells.A1;
  await model.edit(id,[{r:1,c:1,value:'Mục cần tìm',format:{bold:true}}]);
  for(const tab of others.slice(0,5))await model.sheet(tab);
  assert.equal(model.baseCache.size,4);
  assert.equal(model.get(id).base,undefined);
  const [saved]=await open(await model.exportBytes());
  const savedCell=(await saved.sheet(id)).cells.A1;
  assert.equal(savedCell.style.font,originalCell.style.font);
  assert.equal(savedCell.style.bold,true);
  assert.deepEqual(await model.search(id,/cần tìm/g,null,10),[{id,r:1,c:1,raw:'Mục cần tìm'}]);
  assert.deepEqual(await model.search(id,/cần tìm/g,{r1:2,r2:10,c1:1,c2:1},10),[]);
  assert.equal(model.get(id).base,undefined);
  model.undo();
  assert.equal((await model.sheet(id)).cells.A1.raw,originalCell.raw);
});
test('single operation preserves untouched parts, formatting and exact special text',async()=>{
  const [m,id]=await open();const t='  A&B<" > &amp;\n0042, _x000A_  ';
  const update=await m.edit(id,[{r:5,c:4,value:t,format:{bold:true,fill:'#ab9922',wrap:true}}]);
  assert.equal(update.cells.D5.text,t);assert.equal(update.dirty,true);
  await m.layout(id,{rows:{5:84},cols:{4:300}});
  const bytes=await m.exportBytes(), out=await JSZip.loadAsync(bytes,{checkCRC32:true}),src=await JSZip.loadAsync(original);
  for(const [path,entry] of Object.entries(src.files))if(![sheet1,'xl/workbook.xml','xl/styles.xml'].includes(path))
    assert.deepEqual(await out.file(path).async('uint8array'),await entry.async('uint8array'));
  const [re,ri]=await open(bytes), a=await re.sheet(ri);
  assert.equal(a.cells.D5.text,t);assert.equal(a.cells.D5.style.bold,true);assert.equal(a.cells.D5.style.fill,'#ab9922');
  assert.equal(a.heights[5],84);assert.equal(a.widths[4],300);assert.deepEqual(a.merges[0],{r1:1,r2:1,c1:1,c2:7});
  assert.equal(m.markSaved().dirty,false);assert.equal(m.undo().canUndo,false);
});
test('clearing a saved fill supports undo and preserves the cell and its other styles on export',async()=>{
  const [source,id]=await open();
  await source.edit(id,[{r:5,c:4,value:'Hồ sơ',format:{fill:'#ff0000',bold:true}}]);
  const [book,sheetId]=await open(await source.exportBytes());
  await book.edit(sheetId,[{r:5,c:4,format:{fill:null}}]);
  book.undo();
  assert.equal((await book.sheet(sheetId)).cells.D5.style.fill,'#ff0000');
  book.redo();
  const [saved,savedId]=await open(await book.exportBytes());
  const cell=(await saved.sheet(savedId)).cells.D5;
  assert.equal(cell.style.fill,'');
  assert.equal(cell.style.bold,true);
  assert.equal(cell.text,'Hồ sơ');
});
test('edits on merged cells target anchor; undo/redo is atomic across worksheets',async()=>{
  const [m,id,id2]=await open();
  await m.editMany([{id,changes:[{r:1,c:3,value:'Mới'}]},{id:id2,changes:[{r:2,c:2,value:'0008'}]}]);
  assert.equal((await m.sheet(id)).cells.A1.text,'Mới');assert.equal((await m.sheet(id2)).cells.B2.text,'0008');
  assert.equal(m.undo().dirty,false);assert.equal((await m.sheet(id2)).cells.B2.text,'0007');
  assert.equal(m.redo().dirty,true);assert.equal((await m.sheet(id)).cells.A1.text,'Mới');
  await m.exportBytes();await m.edit(id,[{r:5,c:6,value:'01-08'}]);
  assert.throws(()=>m.markSaved(),/sửa tiếp/);
});
test('clone preserves unsaved edits, independent copy, color, sheet order and undo',async()=>{
  const [m,id,id2]=await open();
  await m.edit(id,[{r:5,c:4,value:'Ban đầu'}]);await m.sheetAction(id,'clone','A&B (sao)');
  const duplicate=m.info().sheets.find(s=>s.name==='A&B (sao)').id;
  await m.edit(duplicate,[{r:5,c:4,value:'Bản sao'}]);await m.sheetAction(id,'rename',' Hồ sơ ');
  await m.sheetAction(id,'color','#dd0033');await m.sheetAction(id2,'move',0);
  await m.sheetAction(id,'delete');m.undo();
  const [re]=await open(await m.exportBytes());
  assert.deepEqual(re.info().sheets.map(s=>s.name),['Ghi chú mẫu','Hồ sơ','A&B (sao)']);
  assert.equal((await re.sheet(id)).cells.D5.text,'Ban đầu');assert.equal((await re.sheet(id)).color,'#dd0033');
  assert.equal((await re.sheet(duplicate)).cells.D5.text,'Bản sao');assert.equal((await re.sheet(id2)).cells.B3.raw,'=1+2');
});
test('array formula, protected sheet, DTD and signed package are guarded',async()=>{
  const input=await zipModified(async z=>{
    z.file(sheet2,(await z.file(sheet2).async('string')).replace('<x:f>1+2','<x:f t="array" ref="A2:B3">1+2'));
  });
  const [m,a,b]=await open(input);
  await assert.rejects(m.editMany([{id:a,changes:[{r:5,c:3,value:'xx'}]},{id:b,changes:[{r:2,c:1,value:'xx'}]}]),/công thức mảng/);
  assert.equal(m.status().dirty,false);
  const protectedInput=await zipModified(async z=>z.file(sheet2,(await z.file(sheet2).async('string')).replace('<x:pageMargins','<x:sheetProtection sheet="1"/><x:pageMargins')));
  const [p,,s]=await open(protectedInput);await assert.rejects(p.edit(s,[{r:3,c:2,value:'x'}]),/bảo vệ/);
  const [signed,id]=await open(await zipModified(z=>z.file('_xmlsignatures/sig1.xml','sign')));
  assert.equal(signed.info().readOnly,true);await assert.rejects(signed.edit(id,[]),/chữ ký/);
  await assert.rejects(signed.exportBytes(),/chữ ký/);
  assert.throws(()=>parseXml('<!DOCTYPE foo><foo/>'),/DTD/);
});
test('preserves VBA payload and refuses unsafe structural editing',async()=>{
  const vba=new Uint8Array([0,1,2,200,255]);
  const bytes=await zipModified(z=>z.file('xl/vbaProject.bin',vba));
  const [m,id]=await open(bytes);await m.edit(id,[{r:5,c:3,value:'01/03/2026'}]);
  await assert.rejects(m.sheetAction(id,'rename','Không'),/macro/);
  const saved=await JSZip.loadAsync(await m.exportBytes());assert.deepEqual(await saved.file('xl/vbaProject.bin').async('uint8array'),vba);
});
test('removes obsolete calc chain on formula edit, preserves all other relationships',async()=>{
  const input=await zipModified(async z=>{
    const rel='xl/_rels/workbook.xml.rels', ct='[Content_Types].xml';
    z.file('xl/calcChain.xml','<calcChain/>');z.file(rel,(await z.file(rel).async('string')).replace('</Relationships>','<Relationship Id="calc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>'));
    z.file(ct,(await z.file(ct).async('string')).replace('</Types>','<Override PartName="/xl/calcChain.xml" ContentType="sample"/></Types>'));
  });
  const [m,,id]=await open(input);await m.edit(id,[{r:3,c:2,value:'=2+2'}]);
  const saved=await JSZip.loadAsync(await m.exportBytes());assert.equal(saved.file('xl/calcChain.xml'),null);
  assert.doesNotMatch(await saved.file('xl/_rels/workbook.xml.rels').async('string'),/calcChain/);
  assert.doesNotMatch(await saved.file('[Content_Types].xml').async('string'),/calcChain/);
  const cell=kids(kids(one(parseXml(await saved.file(sheet2).async('string')).root,'sheetData'),'row')[2],'c')[1];
  assert.equal(text(one(cell,'f')),'2+2');assert.equal(one(cell,'v'),undefined);
});
