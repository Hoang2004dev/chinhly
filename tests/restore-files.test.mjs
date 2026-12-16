import test from 'node:test';
import assert from 'node:assert/strict';
import {loadRememberedDocuments,rememberWorkbookSheet,workbookStartSheet} from '../src/lib/restore-files.js';

const excel={id:'new-excel-session',name:'Mục lục.xlsx',size:100};
const pdf={id:'new-pdf-session',name:'Hồ sơ.pdf',size:200};

test('reopening Excel restores the last visible sheet independently for each workbook',()=>{
  const values=new Map(),storage={getItem:key=>values.get(key),setItem:(key,value)=>values.set(key,value)};
  const sheets=[{id:'rId1',name:'Mục lục'},{id:'rId2',name:'Ghi chú'}];
  const info={sheets,active:'rId1'};
  rememberWorkbookSheet('first-workbook','rId2','Ghi chú',storage);
  rememberWorkbookSheet('second-workbook','rId1','Mục lục',storage);
  assert.equal(workbookStartSheet(info,'first-workbook',storage),'rId2');
  assert.equal(workbookStartSheet(info,'second-workbook',storage),'rId1');
  assert.equal(workbookStartSheet({...info,sheets:[sheets[0],{id:'rId5',name:'Ghi chú'}]},'first-workbook',storage),'rId5');
  assert.equal(workbookStartSheet({...info,sheets:[sheets[0],{id:'rId2',name:'Ghi chú mới'}]},'first-workbook',storage),'rId2');
  assert.equal(workbookStartSheet({...info,sheets:[sheets[0]]},'first-workbook',storage),'rId1');
  assert.equal(workbookStartSheet(info,'new-workbook',storage),'rId1');
});

test('first launch with no remembered files does not load or prompt for any document',async()=>{
  const result=await loadRememberedDocuments({restore:async()=>({warnings:[]}),load:()=>assert.fail('No files to load'),close:()=>assert.fail('No handles to close')});
  assert.deepEqual(result,{loaded:[],warnings:[]});
});

test('startup loads the last Excel and PDF with fresh native IDs',async()=>{
  const calls=[];
  const result=await loadRememberedDocuments({restore:async()=>({excel,pdf,warnings:[]}),load:async(kind,file)=>calls.push([kind,file.id]),close:()=>assert.fail('Successful load must stay open')});
  assert.deepEqual(calls,[['excel',excel.id],['pdf',pdf.id]]);
  assert.deepEqual(result,{loaded:['excel','pdf'],warnings:[]});
});
test('the remembered PDF starts loading while the workbook is still opening',async()=>{
  let finishWorkbook;
  const workbook=new Promise(resolve=>{finishWorkbook=resolve;});
  const calls=[];
  const result=loadRememberedDocuments({restore:async()=>({excel,pdf}),load:async kind=>{
    calls.push(kind);
    if(kind==='excel')await workbook;
  }});
  await Promise.resolve();
  assert.deepEqual(calls,['excel','pdf']);
  finishWorkbook();
  assert.deepEqual((await result).loaded,['excel','pdf']);
});

test('missing native file reports a warning and still loads the available file',async()=>{
  const calls=[];
  const result=await loadRememberedDocuments({restore:async()=>({excel:null,pdf,warnings:['Không tìm thấy Mục lục.xlsx']}),load:async(kind)=>calls.push(kind),close:()=>assert.fail('No failed handles')});
  assert.deepEqual(calls,['pdf']);assert.deepEqual(result.loaded,['pdf']);assert.match(result.warnings[0],/Mục lục/);
});

test('invalid workbook releases only its new handle and still opens the PDF',async()=>{
  const calls=[],closed=[];
  const result=await loadRememberedDocuments({restore:async()=>({excel,pdf,warnings:[]}),load:async(kind)=>{calls.push(kind);if(kind==='excel')throw Error('Workbook không hợp lệ');},close:async file=>closed.push(file.id)});
  assert.deepEqual(calls,['excel','pdf']);assert.deepEqual(closed,[excel.id]);assert.deepEqual(result.loaded,['pdf']);
  assert.match(result.warnings[0],/Mục lục.xlsx.*Workbook không hợp lệ/);
});

test('invalid PDF or failed cleanup does not discard the workbook that opened successfully',async()=>{
  const closed=[];
  const result=await loadRememberedDocuments({restore:async()=>({excel,pdf,warnings:[]}),load:async(kind)=>{if(kind==='pdf')throw Error('PDF có mật khẩu');},close:async file=>{closed.push(file.id);throw Error('Handle already closed');}});
  assert.deepEqual(result.loaded,['excel']);assert.deepEqual(closed,[pdf.id]);assert.match(result.warnings[0],/PDF có mật khẩu/);
});

test('settings read errors return to the caller without loading any documents',async()=>{
  await assert.rejects(loadRememberedDocuments({restore:async()=>{throw Error('Không đọc được cài đặt');},load:()=>assert.fail('No files to load'),close:()=>assert.fail('No files opened')}),/Không đọc được cài đặt/);
});

test('restored PDF folder passes activeEntryId only when remembered PDF loads',async()=>{
  const pdfFolder={name:'HoSo',entries:[{id:'e1',name:'Hồ sơ.pdf',size:200}],activeEntryId:'e1'};
  let received=null;
  await loadRememberedDocuments({
    restore:async()=>({excel:null,pdf,pdfFolder,warnings:[]}),
    load:async()=>{},
    close:async()=>{},
    onPdfFolder:folder=>{received=folder;}
  });
  assert.equal(received?.name,'HoSo');
  assert.equal(received?.activeEntryId,'e1');

  let receivedOnFail=null;
  await loadRememberedDocuments({
    restore:async()=>({excel:null,pdf,pdfFolder,warnings:[]}),
    load:async()=>{throw Error('Corrupt PDF');},
    close:async()=>{},
    onPdfFolder:folder=>{receivedOnFail=folder;}
  });
  assert.equal(receivedOnFail?.name,'HoSo');
  assert.equal(receivedOnFail?.activeEntryId,null);
});
