import test from 'node:test';
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import JSZip from 'jszip';
import {WorkbookModel} from '../src/lib/workbook-model.js';
import {one,kids,text,parseXml} from '../src/lib/workbook-xml.js';

const sample=await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url));
const sheet='xl/worksheets/sheet1.xml',rels='xl/worksheets/_rels/sheet1.xml.rels',vml='xl/drawings/notes.vml';
const notes='xl/comments1.xml',threads='xl/threadedComments/threaded.xml',tasks='xl/documenttasks/task.xml';
const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const pRel='http://schemas.openxmlformats.org/package/2006/relationships';
const threaded='http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const task='http://schemas.microsoft.com/office/2019/04/relationships/documenttask';
const contents='[Content_Types].xml';

async function fixture({control=false,taskEntry='',shared=false}={}){
  const z=await JSZip.loadAsync(sample);
  const old=await z.file(sheet).async('string');
  z.file(sheet,old.replace('</x:worksheet>','<x:legacyDrawing xmlns:r="'+office.slice(0,-1)+'" r:id="v"/></x:worksheet>'));
  z.file(rels,'<Relationships xmlns="'+pRel+'">'+[['v',office+'vmlDrawing','../drawings/notes.vml'],['n',office+'comments','../comments1.xml'],['t',threaded,'../threadedComments/threaded.xml'],['k',task,'../documenttasks/task.xml']].map(([id,type,t])=>'<Relationship Id="'+id+'" Type="'+type+'" Target="'+t+'"/>').join('')+'</Relationships>');
  z.file(notes,'<comments><authors><author>Tác giả</author></authors><commentList><comment ref="F51" authorId="0"><text><t>Giữ nguyên!</t></text></comment></commentList></comments>');
  z.file(threads,'<ThreadedComments><threadedComment ref="F51" id="abc"><text>Đính chính</text></threadedComment><threadedComment ref="F51" parentId="abc" id="def"><text>Đã đọc</text></threadedComment></ThreadedComments>');
  z.file(tasks,'<Tasks>'+taskEntry+'</Tasks>');
  z.file(vml,'<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="s"/><v:shape id="shape" style="visibility:hidden"><x:ClientData ObjectType="'+(control?'Button':'Note')+'"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>6, 15, 51, 10, 10, 15, 57, 4</x:Anchor><x:Row>50</x:Row><x:Column>5</x:Column></x:ClientData></v:shape></xml>');
  z.file(contents,(await z.file(contents).async('string')).replace('</Types>',[notes,threads,vml,tasks].map(path=>'<Override PartName="/'+path+'" ContentType="application/xml"/>').join('')+'</Types>'));
  if(shared)z.file('xl/worksheets/_rels/sheet2.xml.rels','<Relationships xmlns="'+pRel+'"><Relationship Id="shared" Type="'+office+'comments" Target="../comments1.xml"/></Relationships>');
  return z.generateAsync({type:'uint8array'});
}
async function open(bytes){
  const m=new WorkbookModel(),i=await m.open(bytes);
  return [m,i.active];
}
const xml=async(z,path)=>parseXml(await z.file(path).async('string')).root;
async function verifyMoved(z){
  const legacy=one(one(await xml(z,notes),'commentList'),'comment');
  assert.equal(legacy.attrs.ref,'F53');assert.equal(text(one(one(legacy,'text'),'t')),'Giữ nguyên!');
  const messages=kids(await xml(z,threads),'threadedComment');
  assert.deepEqual(messages.map(x=>x.attrs.ref),['F53','F53']);assert.equal(messages[1].attrs.parentId,'abc');assert.equal(text(one(messages[1],'text')),'Đã đọc');
  const client=one(one(await xml(z,vml),'shape'),'ClientData');
  assert.equal(text(one(client,'Row')),'52');assert.equal(text(one(client,'Column')),'5');assert.equal(text(one(client,'Anchor')),'6, 15, 53, 10, 10, 15, 59, 4');
}
test('row operations preserve note texts, replies, VML and tasks across save, undo, reopen and last-note deletion',async()=>{
  const original=await fixture(),[m,id]=await open(original);
  const source=await JSZip.loadAsync(original);
  await m.rows(id,{action:'insert',start:5,count:2,templateRow:5});
  const moved=await m.exportBytes(), movedZip=await JSZip.loadAsync(moved);await verifyMoved(movedZip);
  for(const k of [rels,tasks,contents])assert.equal(await movedZip.file(k).async('string'),await source.file(k).async('string'));
  m.undo();const undid=await JSZip.loadAsync(await m.exportBytes());
  for(const k of [notes,threads,vml,rels,contents,tasks])assert.equal(await undid.file(k).async('string'),await source.file(k).async('string'));
  m.redo();await verifyMoved(await JSZip.loadAsync(await m.exportBytes()));
  const [re,key]=await open(moved);
  await re.rows(key,{action:'delete',start:53,count:1});
  const removed=await re.exportBytes(),z=await JSZip.loadAsync(removed);
  for(const k of [notes,threads,vml])assert.equal(z.file(k),null);
  assert(!one(await xml(z,sheet),'legacyDrawing'));assert.equal(kids(await xml(z,rels),'Relationship').length,1);
  assert.equal(kids(await xml(z,rels),'Relationship')[0].attrs.Type,task);
  const overrides=kids(await xml(z,contents),'Override').map(x=>x.attrs.PartName);
  for(const k of [notes,threads,vml])assert(!overrides.includes('/'+k));
  assert.equal(await z.file(tasks).async('string'),await source.file(tasks).async('string'));
  await re.rows(key,{action:'insert',start:6,templateRow:6});re.undo();re.undo();await verifyMoved(await JSZip.loadAsync(await re.exportBytes()));
  const [again,k]=await open(removed);await again.rows(k,{action:'delete',start:9});
});
test('actual VML controls, active document tasks, and shared note parts reject the full operation atomically',async()=>{
  for(const options of [{control:true},{taskEntry:'<Task/>'},{shared:true}]){
    const input=await fixture(options),[m,id]=await open(input);
    await assert.rejects(m.rows(id,{action:'insert',start:5,count:1,templateRow:5}),/chèn\/xóa hàng/);
    assert.equal(m.status().dirty,false);assert.equal(m.status().canUndo,false);
  }
});

test('cloned note threads, drawings and relational parts remain independent through edits, undo and reopen',async()=>{
  const z=await JSZip.loadAsync(await fixture());
  const draw='xl/drawings/drawing7.xml';
  z.file(draw,'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>');
  z.file(sheet,(await z.file(sheet).async('string')).replace('<x:legacyDrawing','<x:drawing xmlns:r="'+office.slice(0,-1)+'" r:id="d"/><x:legacyDrawing'));
  z.file(rels,(await z.file(rels).async('string')).replace('</Relationships>','<Relationship Id="d" Type="'+office+'drawing" Target="../drawings/drawing7.xml"/></Relationships>'));
  z.file(contents,(await z.file(contents).async('string')).replace('</Types>','<Override PartName="/'+draw+'" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'));
  const [m,id]=await open(await z.generateAsync({type:'uint8array'}));
  await m.rows(id,{action:'insert',start:5,templateRow:5});
  await m.edit(id,[{r:6,c:4,value:'Bản đang sửa'}]);
  await m.sheetAction(id,'clone','Bản sao 1');
  const copy=m.get(m.active),original=m.get(id);
  assert.equal((await m.sheet(copy.id)).cells.D6.raw,'Bản đang sửa');
  await m.rows(copy.id,{action:'insert',start:5,templateRow:5});
  await m.edit(copy.id,[{r:7,c:4,value:'Chỉ trên bản sao'}]);
  assert.equal((await m.sheet(id)).cells.D6.raw,'Bản đang sửa');
  let out=await JSZip.loadAsync(await m.exportBytes());
  const resolve=(sh,target)=>{const seg=sh.split('/');seg.pop();for(const k of target.split('/'))if(k==='..')seg.pop();else seg.push(k);return seg.join('/');};
  const relationships=async(sh)=>{
    const path=sh.replace(/([^/]+)$/,'_rels/$1.rels');
    return Object.fromEntries(kids(await xml(out,path),'Relationship').map(n=>[n.attrs.Id,resolve(sh,n.attrs.Target)]));
  };
  const cp=await relationships(copy.path),orig=await relationships(original.path);
  for(const key of ['v','t','n','d','k']){
    assert.notEqual(cp[key],orig[key]);assert.ok(out.file(cp[key]));
    assert.ok(kids(await xml(out,contents),'Override').some(n=>n.attrs.PartName==='/'+cp[key]));
  }
  assert.equal(await out.file(orig.d).async('string'),await out.file(cp.d).async('string'));
  const originalThread=kids(await xml(out,orig.t),'threadedComment'),thread=kids(await xml(out,cp.t),'threadedComment');
  assert.equal(thread[0].attrs.ref,'F53');assert.equal(originalThread[0].attrs.ref,'F52');
  assert.notEqual(thread[0].attrs.id,originalThread[0].attrs.id);assert.equal(thread[1].attrs.parentId,thread[0].attrs.id);
  assert.notEqual(one(await xml(out,cp.v),'shape').attrs.id,one(await xml(out,orig.v),'shape').attrs.id);
  // Clone the clone before saving, remove its last note, and keep both predecessors.
  await m.sheetAction(copy.id,'clone','Bản sao 2');const third=m.active;
  await m.rows(third,{action:'delete',start:53,count:1});
  out=await JSZip.loadAsync(await m.exportBytes());
  const newest=await relationships(m.get(third).path);
  assert.deepEqual(Object.keys(newest).sort(),['d','k']);
  assert.deepEqual(await relationships(copy.path),cp);assert.deepEqual(await relationships(original.path),orig);
  m.undo();m.undo();assert.equal(m.info().sheets.some(s=>s.id===third),false);
  m.redo();m.redo();
  const [again]=await open(await m.exportBytes());
  assert.equal((await again.sheet(again.info().sheets.find(s=>s.name==='Bản sao 1').id)).cells.D7.raw,'Chỉ trên bản sao');
});
