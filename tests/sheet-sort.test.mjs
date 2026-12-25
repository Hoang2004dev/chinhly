import test from 'node:test';
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import JSZip from 'jszip';
import {sortedSheetIds, sortCatalogSheetIds, isCatalogCodeTabName, compareCatalogTabNames, reorderVisibleSheets, planSheetMoves} from '../src/lib/sheet-sort.js';
import {WorkbookModel} from '../src/lib/workbook-model.js';
import {GoogleSheetProvider} from '../src/lib/services/google-sheet-provider.js';
import {parseXml, kids, one, text} from '../src/lib/workbook-xml.js';

test('natural name sorting handles numbers, both directions and stable equal names',()=>{
  const tabs=[{id:'a',name:'2-10'},{id:'b',name:'2-9'},{id:'c',name:'10-1'},{id:'d',name:'2-09'}];
  assert.deepEqual(sortedSheetIds(tabs),['b','d','a','c']);
  assert.deepEqual(sortedSheetIds(tabs,'desc'),['c','a','b','d']);
  assert.throws(()=>sortedSheetIds(tabs,'bad'),/không hợp lệ/);
});

test('reordering retains hidden slots and rejects missing or duplicate tab ids',()=>{
  const sheets=[{id:'a',visible:true},{id:'hidden',visible:false},{id:'b',visible:true}];
  assert.deepEqual(reorderVisibleSheets(sheets,['b','a']).map(s=>s.id),['b','hidden','a']);
  for(const ids of [['a','a'],['a'],['a','hidden']])assert.throws(()=>reorderVisibleSheets(sheets,ids),/thay đổi/);
});

test('local workbook sorting is one undo step and retains hidden sheets, scoped names and active sheet after reopening',async()=>{
  const bytes=await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url));
  const zip=await JSZip.loadAsync(bytes);
  let xml=await zip.file('xl/workbook.xml').async('string');
  xml=xml.replace('</x:sheets>','</x:sheets><x:definedNames><x:definedName name="LocalMarker" localSheetId="0">\'33-147\'!$A$5</x:definedName></x:definedNames>');
  zip.file('xl/workbook.xml',xml);
  const book=new WorkbookModel();await book.open(await zip.generateAsync({type:'uint8array'}));
  const original=book.info().sheets[0].id;
  await book.sheetAction(original,'clone','2-10');
  await book.sheetAction(original,'clone','2-9');
  const hidden=book.sheets[1];hidden.visible=false;hidden.node.attrs.state='hidden';book.active=original;
  const before=book.sheets.map(s=>s.id), active=book.active;
  const order=sortedSheetIds(book.info().sheets);
  await book.sheetAction(original,'sort',order);
  const after=book.sheets.map(s=>s.id);
  assert.notDeepEqual(after,before);assert.equal(after[1],hidden.id);assert.equal(book.active,active);
  const output=await JSZip.loadAsync(await book.exportBytes(active));
  const wb=parseXml(await output.file('xl/workbook.xml').async('string')).root;
  const defined=kids(one(wb,'definedNames'),'definedName').find(n=>n.attrs.name==='LocalMarker');
  assert.equal(Number(defined.attrs.localSheetId),after.indexOf(original));
  assert.equal(text(defined),"'33-147'!$A$5");
  book.undo();assert.deepEqual(book.sheets.map(s=>s.id),before);
  book.redo();assert.deepEqual(book.sheets.map(s=>s.id),after);
  const reopened=new WorkbookModel();await reopened.open(await book.exportBytes(active));
  assert.deepEqual(reopened.sheets.map(s=>s.name),book.sheets.map(s=>s.name));
  assert.equal(reopened.active,active);
});

test('local sorting refuses macro workbooks without changing the sheet order',async()=>{
  const bytes=await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url));
  const zip=await JSZip.loadAsync(bytes);zip.file('xl/vbaProject.bin',new Uint8Array([1,2,3]));
  const book=new WorkbookModel();await book.open(await zip.generateAsync({type:'uint8array'}));
  const before=book.info().sheets.map(s=>s.id);
  await assert.rejects(book.sheetAction(before[0],'sort',[...before].reverse()),/macro/);
  assert.deepEqual(book.info().sheets.map(s=>s.id),before);
});

test('local sorting rejects three-dimensional formulas without changing tabs',async()=>{
  const bytes=await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url));
  const zip=await JSZip.loadAsync(bytes),path='xl/worksheets/sheet1.xml';
  const xml=await zip.file(path).async('string');
  zip.file(path,xml.replace('</x:sheetData>','<x:row r="99"><x:c r="A99"><x:f>SUM(\'33-147:Ghi chú mẫu\'!A1)</x:f></x:c></x:row></x:sheetData>'));
  const book=new WorkbookModel();await book.open(await zip.generateAsync({type:'uint8array'}));
  const before=book.info().sheets.map(s=>s.id);
  await assert.rejects(book.sheetAction(before[0],'sort',[...before].reverse()),/tham chiếu 3 chiều/);
  assert.deepEqual(book.info().sheets.map(s=>s.id),before);
});

test('Google sorting preserves hidden slots and can undo after synchronization',async()=>{
  let remote=[{id:'gid:1',gid:1,name:'2-10',visible:true},{id:'gid:9',gid:9,name:'Ẩn',visible:false},{id:'gid:2',gid:2,name:'2-9',visible:true}];
  const saves=[];
  const api={refreshMeta:async()=>structuredClone(remote),save:async(_session,ops)=>{
    saves.push(structuredClone(ops));
    for(const op of ops){const from=remote.findIndex(s=>s.id===op.sheetId);const [item]=remote.splice(from,1);remote.splice(op.index-(from<op.index?1:0),0,item);}
    return {appliedRequests:ops.length};
  }};
  const provider=new GoogleSheetProvider(api);
  await provider.open({sessionId:'s',spreadsheetId:'book',title:'Bảng',sheets:remote});
  const original=remote.map(s=>s.id);
  await provider.sheetAction('gid:1','sort',sortedSheetIds(provider.info().sheets));
  assert.deepEqual(provider.sheets.map(s=>s.id),['gid:2','gid:9','gid:1']);
  assert.ok(provider.hasPendingSort());
  await provider.flushRemote();
  assert.deepEqual(remote.map(s=>s.id),['gid:2','gid:9','gid:1']);
  assert.ok(saves[0].every(op=>!('_sortGuard' in op)));
  provider.undo();assert.deepEqual(provider.sheets.map(s=>s.id),original);
  await provider.flushRemote();assert.deepEqual(remote.map(s=>s.id),original);
});

test('Google sort refuses pending changes and detects remote reorder before writing',async()=>{
  let remote=[{id:'gid:1',gid:1,name:'2-10',visible:true},{id:'gid:2',gid:2,name:'2-9',visible:true}];
  let writes=0;
  const api={refreshMeta:async()=>structuredClone(remote),save:async()=>{writes++;return {}}};
  const provider=new GoogleSheetProvider(api);
  await provider.open({sessionId:'s',spreadsheetId:'book',sheets:remote});
  provider.pendingOps.push({op:'updateSheetProps',sheetId:'gid:1',color:'#FF0000'});
  await assert.rejects(provider.sheetAction('gid:1','sort',['gid:2','gid:1']),/lưu/);
  provider.pendingOps=[];
  await provider.sheetAction('gid:1','sort',['gid:2','gid:1']);
  remote.reverse();
  await assert.rejects(provider.flushRemote(),error=>error.code==='STALE_SORT' && /đã thay đổi/.test(error.message));
  assert.equal(writes,0);assert.ok(provider.hasPendingSort());
  provider.undo();assert.equal(provider.hasPendingSort(),false);
});

test('Google move planner generates safe pre-removal indices in both directions',()=>{
  const a={remoteId:'a'},b={remoteId:'b'},c={remoteId:'c'};
  assert.deepEqual(planSheetMoves([a,b,c],[c,b,a]),[{sheetId:'c',index:0},{sheetId:'b',index:1}]);
  assert.deepEqual(planSheetMoves([c,b,a],[a,b,c]),[{sheetId:'a',index:0},{sheetId:'b',index:1}]);
});

test('a lost Google save response is not replayed after the remote order changed',async()=>{
  let remote=[{id:'gid:1',gid:1,name:'2-10',visible:true},{id:'gid:2',gid:2,name:'2-9',visible:true}],writes=0;
  const api={refreshMeta:async()=>structuredClone(remote),save:async()=>{writes++;remote.reverse();throw Error('Mất kết nối');}};
  const provider=new GoogleSheetProvider(api);
  await provider.open({sessionId:'s',spreadsheetId:'book',sheets:remote});
  await provider.sheetAction('gid:1','sort',['gid:2','gid:1']);
  await assert.rejects(provider.flushRemote(),/Mất kết nối/);
  await assert.rejects(provider.flushRemote(),error=>error.code==='STALE_SORT');
  assert.equal(writes,1);
});

test('Google move planner produces the requested result for every four-tab permutation',()=>{
  const all=['a','b','c','d'].map(remoteId=>({remoteId}));
  const permute=items=>items.length?items.flatMap((item,i)=>permute(items.filter((_,j)=>j!==i)).map(rest=>[item,...rest])):[[]];
  for(const target of permute(all)){
    const actual=[...all];
    for(const {sheetId,index} of planSheetMoves(all,target)){
      const from=actual.findIndex(s=>s.remoteId===sheetId);
      assert.ok(from>index);
      actual.splice(index,0,actual.splice(from,1)[0]);
    }
    assert.deepEqual(actual,target);
  }
});

test('sortCatalogSheetIds keeps DANH MỤC/text tabs first and orders real catalog codes naturally', () => {
  const sheets = [
    { id: 'c1', name: '39A-144_2', visible: true },
    { id: 'c2', name: '39-143', visible: true },
    { id: 't1', name: 'DANH MỤC', visible: true },
    { id: 'c3', name: '3-19', visible: true },
    { id: 'c4', name: '39A-144.1', visible: true },
    { id: 'c5', name: '39A-144_1', visible: true },
    { id: 'c6', name: '50-174-1', visible: true },
    { id: 'c7', name: '50-174', visible: true },
    { id: 't2', name: 'Tổng hợp', visible: true },
    { id: 'hid', name: 'Hidden', visible: false },
    { id: 'c8', name: '14-54 (Hợp nhất)', visible: true },
    { id: 'c9', name: '14-54', visible: true }
  ];

  assert.equal(isCatalogCodeTabName('DANH MỤC'), false);
  assert.equal(isCatalogCodeTabName('39A-144_1'), true);
  assert.equal(isCatalogCodeTabName('39A-144.1'), true);
  assert.ok(compareCatalogTabNames('39-143', '39A-144.1') < 0);
  assert.ok(compareCatalogTabNames('50-174', '50-174-1') < 0);
  assert.ok(compareCatalogTabNames('14-54', '14-54 (Hợp nhất)') < 0);

  // Default: text tabs kept at start in original order, code tabs naturally ascending
  const ascStart = sortCatalogSheetIds(sheets, { direction: 'asc', textPlacement: 'start' });
  assert.deepEqual(
    ascStart.map(id => sheets.find(s => s.id === id).name),
    ['DANH MỤC', 'Tổng hợp', '3-19', '14-54', '14-54 (Hợp nhất)', '39-143', '39A-144.1', '39A-144_1', '39A-144_2', '50-174', '50-174-1']
  );

  // End placement: text tabs at end, code tabs descending
  const descEnd = sortCatalogSheetIds(sheets, { direction: 'desc', textPlacement: 'end' });
  assert.deepEqual(
    descEnd.map(id => sheets.find(s => s.id === id).name),
    ['50-174-1', '50-174', '39A-144_2', '39A-144_1', '39A-144.1', '39-143', '14-54 (Hợp nhất)', '14-54', '3-19', 'DANH MỤC', 'Tổng hợp']
  );

  // Reverse current code tab order while keeping text tabs at start
  const revStart = sortCatalogSheetIds(sheets, { direction: 'reverse', textPlacement: 'start' });
  assert.deepEqual(revStart.slice(0, 2), ['t1', 't2']);
  assert.equal(revStart[2], 'c9');
  assert.equal(revStart[revStart.length - 1], 'c1');
});
