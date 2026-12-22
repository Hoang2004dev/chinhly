import test from 'node:test';
import assert from 'node:assert/strict';
import {normalizeOverlay,normalizeShifts,overlayRow,shiftToRow,pageForRow,overlayTarget,overlayCells,overlayHeading,stackOverlayCells} from '../src/lib/text-overlay.js';
import {shiftKey,loadShiftStore,saveShiftStore,withShifts} from '../src/lib/overlay-shifts.js';
import {shortcutAction,defaultKeys} from '../src/lib/keys.js';

const rows=(settings,total)=>Array.from({length:total},(_,i)=>overlayRow(settings,i+1));
test('a continuation page keeps its row; later pages follow and earlier pages stay',()=>{
  let s=normalizeOverlay({firstRow:5});
  assert.deepEqual(rows(s,5),[5,6,7,8,9]);
  s={...s,shifts:shiftToRow(s,3,6)};
  assert.deepEqual(rows(s,5),[5,6,6,7,8]);
  s={...s,shifts:shiftToRow(s,5,7)};
  assert.deepEqual(rows(s,5),[5,6,6,7,7]);
  // Sửa lại trang trước không làm sai khoảng cách của các trang sau.
  s={...s,shifts:shiftToRow(s,2,5)};
  assert.deepEqual(rows(s,5),[5,5,5,6,6]);
  assert.equal(pageForRow(s,6,5),4);assert.equal(pageForRow(s,99,5),0);
});
test('undoing a shift removes it entirely; bad stored shifts are dropped',()=>{
  const s=normalizeOverlay({}), moved={...s,shifts:shiftToRow(s,3,6)};
  assert.deepEqual(shiftToRow(moved,3,7),{});
  assert.deepEqual(normalizeShifts({2:-1,0:4,x:1,4:0,5:1.5,6:'1'}),{2:-1});
  assert.equal('shifts' in normalizeOverlay({}),false);
});
test('shifted pages target the right cell and silence the count warning',()=>{
  const snapshot={model:{name:'S',maxRow:6,maxCol:4,merges:[],cells:{D5:{text:'một'},D6:{text:'hai',style:{fill:'#FF0000'}}}},editable:true,sheetId:'1',workbook:{}};
  const at=(page,shifts)=>overlayTarget(snapshot,{page,total:3},{column:4,shifts});
  assert.match(at(1).warning,/2 dòng/);
  assert.equal(at(3,{2:-1}).address,'D6');assert.equal(at(2,{2:-1}).address,'D5');assert.equal(at(3,{2:-1}).warning,'');
  assert.equal(at(3,{2:-1}).fill,'#FF0000');
});
test('column names come from the STT row even when the first row was changed',()=>{
  const model={maxRow:9,cells:{A4:{text:'STT'},D4:{text:'Trích\n yếu'},D5:{text:'Quyết định'}},merges:[]};
  assert.equal(overlayHeading(model,5,4),'Trích yếu');assert.equal(overlayHeading(model,6,4),'Trích yếu');
  assert.equal(overlayHeading({maxRow:3,cells:{B1:{text:'Số'}},merges:[]},2,2),'Số');
  assert.equal(overlayHeading(null,5,1),'');
});
test('unplaced cells stack below each other by real height; placed cells do not move',()=>{
  const cell=(col,auto,y)=>({col,auto,point:{x:4,y}});
  const out=stackOverlayCells([cell(2,true,5),cell(4,true,12),cell(5,false,50),cell(6,true,19)],{2:40,4:200},1000);
  assert.deepEqual(out.map(c=>c.point.y),[5,10,50,31]);
  assert.deepEqual(stackOverlayCells([cell(2,true,5)],{},0)[0].point,{x:4,y:5});
});
test('row corrections are stored per sheet and PDF, bounded, and survive bad storage',()=>{
  const key=shiftKey({name:'a.xlsx'},'s1',{name:'b.pdf',size:9});
  assert.notEqual(key,shiftKey({name:'a.xlsx'},'s1',{name:'c.pdf',size:9}));
  assert.equal(shiftKey({name:'a.xlsx'},'',{name:'b.pdf'}),'');
  let store=withShifts({},key,{3:-1});
  const data={},storage={getItem:k=>data[k]??null,setItem:(k,v)=>{data[k]=v;}};
  assert.ok(saveShiftStore(storage,store));assert.deepEqual(loadShiftStore(storage),{[key]:{3:-1}});
  assert.deepEqual(withShifts(store,key,{}),{});assert.equal(withShifts(store,'',{1:1}),store);
  for(let i=0;i<305;i++)store=withShifts(store,'k'+i,{2:1});
  assert.equal(Object.keys(store).length,300);assert.equal(key in store,false);
  assert.deepEqual(loadShiftStore({getItem:()=>'{bad'}),{});
});
test('view choice is kept, unknown values fall back, and Alt+8 toggles the overlay',()=>{
  assert.equal(normalizeOverlay({view:'panel'}).view,'panel');assert.equal(normalizeOverlay({view:'x'}).view,'float');
  assert.equal(shortcutAction({key:'8',altKey:true},defaultKeys),'overlayToggle');
  assert.equal(overlayCells(null,{page:1,total:1},{}).length,0);
});
