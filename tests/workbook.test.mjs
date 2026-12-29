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

test('catalog formatting preserves values and fills, is atomic to undo, and survives export',async()=>{
  const [m,id]=await open();
  await m.edit(id,[{r:5,c:6,value:'01-08',format:{fill:'#ff0000'}}]);
  const before=await m.sheet(id),res=await m.formatCatalog(id,{5:100});
  const after=await m.sheet(id);
  assert.equal(after.cells.F5.raw,'01-08');assert.equal(after.cells.F5.style.fill,'#ff0000');
  assert.deepEqual(Object.values(after.widths).slice(0,7),[46,140,100,310,110,75,70]);
  assert.equal(after.cells.D5.style.font,'Times New Roman');assert.equal(after.cells.D5.style.bold,false);
  assert.equal(after.cells.A4.style.bold,true);assert.equal(after.heights[5],100);assert.ok(Array.isArray(res.warnings));
  m.undo();const undone=await m.sheet(id);assert.deepEqual(undone.merges,before.merges);assert.deepEqual(undone.widths,before.widths);assert.equal(undone.cells.F5.raw,'01-08');
  m.redo();const bytes=await m.exportBytes(), [re,rid]=await open(bytes), restored=await re.sheet(rid);
  assert.equal(restored.cells.F5.raw,'01-08');assert.equal(restored.cells.F5.style.fill,'#ff0000');assert.equal(restored.cells.D5.style.font,'Times New Roman');
  const z=await JSZip.loadAsync(bytes),root=parseXml(await z.file('xl/styles.xml').async('string')).root;
  assert.ok(kids(one(root,'borders'),'border').some(b=>one(b,'left')?.attrs.style==='thin'));
});

test('catalog batch black text is opt-in, undoable and saved without changing fills',async()=>{
  const [m,id]=await open();
  await m.edit(id,[{r:5,c:4,format:{color:'#ff0000',fill:'#ffff00'}}]);
  await m.formatCatalogMany([{id,rows:{}}]);
  assert.equal((await m.sheet(id)).cells.D5.style.color,'#ff0000');
  await m.formatCatalogMany([{id,rows:{},blackText:true}]);
  assert.equal((await m.sheet(id)).cells.D5.style.color,'#000000');
  assert.equal((await m.sheet(id)).cells.D5.style.fill,'#ffff00');
  m.undo();assert.equal((await m.sheet(id)).cells.D5.style.color,'#ff0000');
  m.redo();const [re,rid]=await open(await m.exportBytes());
  assert.equal((await re.sheet(rid)).cells.D5.style.color,'#000000');
});

test('catalog format keeps column H intact and refuses a merge spanning into H',async()=>{
 const source=await zipModified(async z=>{
   let xml=await z.file(sheet1).async('string');
   xml=xml.replace('<dimension ref="A1:G84"','<dimension ref="A1:H84"');
   xml=xml.replace('</x:row>', '<x:c r="H1" t="inlineStr"><x:is><x:t>KEEP-001</x:t></x:is></x:c></x:row>');
   z.file(sheet1,xml);
 });
 const [m,id]=await open(source), before=await m.sheet(id);assert.equal(before.cells.H1.raw,'KEEP-001');
 await m.formatCatalog(id,{});
 const saved=await m.exportBytes(),[re,rid]=await open(saved);assert.equal((await re.sheet(rid)).cells.H1.raw,'KEEP-001');
 const cross=await zipModified(async z=>{let xml=await z.file(sheet1).async('string');xml=xml.replace('ref="A1:G1"','ref="A1:H1"');z.file(sheet1,xml);});
 const [m2,id2]=await open(cross);await assert.rejects(m2.formatCatalog(id2,{}),/cột H/);assert.equal(m2.status().dirty,false);
});

test('catalog format leaves title rows unmerged when the sheet contains links',async()=>{
 const source=await zipModified(async z=>{
   let xml=await z.file(sheet1).async('string');
   xml=xml.replace(/<x:mergeCells\b[^>]*>[\s\S]*?<\/x:mergeCells>/,'');
   xml=xml.replace('</x:worksheet>','<x:hyperlinks><x:hyperlink ref="B1" location="Sheet2!A1"/></x:hyperlinks></x:worksheet>');
   z.file(sheet1,xml);
 });
 const [m,id]=await open(source), result=await m.formatCatalog(id,{});
 assert.ok(result.warnings.length);assert.equal((await m.sheet(id)).merges.length,0);
 const saved=await JSZip.loadAsync(await m.exportBytes());
 assert.match(await saved.file(sheet1).async('string'),/hyperlink[^>]+B1/);
});

test('formatCatalogMany formats multiple sheets in one atomic undoable transaction and skips invalid tabs',async()=>{
  const [m,id1,id2]=await open();
  await m.sheetAction(id1,'clone','48-155-02');
  const cloned=m.info().sheets.find(s=>s.name==='48-155-02').id;
  await m.edit(id1,[{r:5,c:6,value:'1-2'},{r:5,c:4,value:'Gốc 1',format:{font:'Arial',fill:'#ffff00'}}]);
  await m.edit(cloned,[{r:5,c:4,value:'Nội dung',format:{font:'Arial'}}]);
  const res=await m.formatCatalogMany([{id:id1,rows:{5:90}},{id:cloned,rows:{5:80}},{id:id2,rows:{}}]);
  assert.equal(res.formattedCount,2);
  assert.ok(res.warnings.some(w=>w.includes('ít nhất 7 cột')));
  const s1=await m.sheet(id1),sc=await m.sheet(cloned);
  assert.equal(s1.cells.D5.style.font,'Times New Roman');
  assert.equal(s1.cells.D5.style.fill,'#ffff00');
  assert.equal(sc.cells.D5.style.font,'Times New Roman');
  assert.deepEqual(Object.values(sc.widths).slice(0,7),[46,140,100,310,110,75,70]);
  m.undo();
  const u1=await m.sheet(id1),uc=await m.sheet(cloned);
  assert.equal(u1.cells.D5.style.font,'Arial');
  assert.equal(uc.cells.D5.style.font,'Arial');
});

test('cell fill can be set and cleared cleanly with empty string, surviving undo and export',async()=>{
  const [m,id]=await open();
  await m.edit(id,[{r:5,c:2,format:{fill:'#FFFF00'}}]);
  assert.equal((await m.sheet(id)).cells.B5.style.fill,'#FFFF00');
  await m.edit(id,[{r:5,c:2,format:{fill:''}}]);
  assert.equal((await m.sheet(id)).cells.B5.style.fill,'');
  m.undo();
  assert.equal((await m.sheet(id)).cells.B5.style.fill,'#FFFF00');
  m.redo();
  const bytes=await m.exportBytes(),[re,rid]=await open(bytes);
  assert.equal((await re.sheet(rid)).cells.B5.style.fill,'');
});
