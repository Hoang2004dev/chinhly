import test from 'node:test';
import assert from 'node:assert/strict';
import {PDFDocument} from 'pdf-lib';
import {readFile} from 'node:fs/promises';
import {WorkbookModel} from '../src/lib/workbook-model.js';
import {exportDuplexBatch,mergeDuplex,verifySelection,printableTabs,unpackPdfParts} from '../src/lib/duplex-print.js';

async function makePdf(count){const doc=await PDFDocument.create();for(let i=0;i<count;i++)doc.addPage([595,842]);return doc.save();}

test('two-sided output preserves order and pads each odd-length sheet',async()=>{
  const parts=[{name:'1',bytes:await makePdf(1)},{name:'2',bytes:await makePdf(2)},{name:'3',bytes:await makePdf(3)}];
  const result=await mergeDuplex(parts,PDFDocument);
  assert.deepEqual(result.entries.map(x=>[x.name,x.pages,x.blank]),[['1',1,true],['2',2,false],['3',3,true]]);
  assert.equal(result.originalPages,6);assert.equal(result.blankPages,2);
  assert.equal((await PDFDocument.load(result.bytes)).getPageCount(),8);
});

test('batch preserves selection order, retries throttling and refuses renamed tabs',async()=>{
  const selected=[{id:'a',name:'1-1'},{id:'b',name:'1-2'}];let retries=0;
  const parts=await exportDuplexBatch(selected,async s=>{if(s.id==='a'&&!retries++)throw Error('429');return new Uint8Array([s.id.charCodeAt(0)]);},{concurrency:2,staggerMs:0,rateLimitPauseMs:0});
  assert.deepEqual(parts.map(p=>p.name),['1-1','1-2']);
  assert.throws(()=>verifySelection(selected,printableTabs([{id:'a',name:'changed'},{id:'b',name:'1-2'}],{includeNonNumeric:true}),{includeNonNumeric:true}),/thay đổi/);
});

test('rejects truncated native PDF batches',()=>{
  assert.throws(()=>unpackPdfParts(new Uint8Array([1,0,0,0,8,0,0,0,1]),['1']),/thiếu/);
});

test('Excel print list includes hidden worksheets without changing their visibility',async()=>{
  const book=new WorkbookModel();
  await book.open(await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url)));
  book.sheets[1].visible=false;
  const before=book.sheets.map(s=>s.visible);
  const tabs=await book.printTabs();
  assert.ok(tabs.some(s=>s.id===book.sheets[1].id&&!s.visible));
  assert.deepEqual(book.sheets.map(s=>s.visible),before);
  assert.equal(book.status().dirty,false);
});
