import test from 'node:test';
import assert from 'node:assert/strict';
import {loadRememberedDocuments} from '../src/lib/restore-files.js';

const excel={id:'new-excel-session',name:'Mục lục.xlsx',size:100};
const pdf={id:'new-pdf-session',name:'Hồ sơ.pdf',size:200};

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

test('slow Google restore is cancelled and does not block the remembered PDF',async()=>{
  const gs={spreadsheetId:'sheet',title:'Bảng cũ'}, calls=[];
  let signal,finish;
  const result=await loadRememberedDocuments({
    restore:async()=>({googleSheet:gs,pdf,warnings:[]}), googleTimeoutMs:15,
    load:async(kind,item,options)=>{
      calls.push(kind);
      if(kind==='google'){
        signal=options.signal;
        await new Promise(resolve=>{finish=resolve;});
        if(signal.aborted)throw Error('Đã hủy');
        calls.push('late-commit');
      }
    }, close:async()=>{}
  });
  assert.equal(signal.aborted,true);
  assert.deepEqual(result.loaded,['pdf']);
  assert.match(result.warnings[0],/quá lâu/);
  finish();await new Promise(resolve=>setTimeout(resolve,0));
  assert.deepEqual(calls,['google','pdf']);
});

test('successful Google preparation clears the timeout before committing',async()=>{
  const gs={spreadsheetId:'sheet',title:'Bảng cũ'};
  const result=await loadRememberedDocuments({
    restore:async()=>({googleSheet:gs,warnings:[]}),googleTimeoutMs:15,
    load:async(kind,item,{onReady})=>{onReady();await new Promise(resolve=>setTimeout(resolve,25));},
    close:async()=>{}
  });
  assert.deepEqual(result,{loaded:['google'],warnings:[]});
});

test('a stalled native restore returns control and releases any late file handles',async()=>{
  let finish;const closed=[];
  await assert.rejects(loadRememberedDocuments({
    restore:()=>new Promise(resolve=>{finish=resolve;}),restoreTimeoutMs:15,
    load:()=>assert.fail('Timed out restore must not load files'),close:async file=>closed.push(file.id)
  }),/phản hồi quá lâu/);
  finish({excel,pdf,warnings:[]});
  await new Promise(resolve=>setTimeout(resolve,0));
  assert.deepEqual(closed,[excel.id,pdf.id]);
});
