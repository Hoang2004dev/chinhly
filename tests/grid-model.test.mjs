import test from 'node:test';
import assert from 'node:assert/strict';
import {addr,position,selectedPoints,offsets,indexAt,scrollTopForRow,mergeIndex,expandMergedRange,visibleCells,toTSV,fromTSV,fillPlan,sheetMatches,pdfPageFromRow} from '../src/lib/grid-model.js';

test('PDF page comes from column A in the error row',()=>{
  const cells={A6:{raw:'=ROW()-4',text:'02'}, C6:{text:'6'}, A7:{text:'',raw:'3'}, A8:{raw:'2.5'}, A9:{raw:'0'}, A10:{raw:'#REF!'}, A11:{raw:'9999999999999999999999'}};
  assert.equal(pdfPageFromRow(cells,'C6'),2);
  assert.equal(pdfPageFromRow(cells,'h7'),3);
  for(const address of ['C5','C8','C9','C10','C11','C0',''])assert.equal(pdfPageFromRow(cells,address),null);
});

test('1-based addresses and native scroll skip zero-height rows',()=>{
  for(const c of [1,26,27,52,255,512])assert.deepEqual(position(addr(193,c)),{r:193,c});
  const y=offsets(6,{2:0,3:50},20,2);
  assert.equal(indexAt(y,39),1);assert.equal(indexAt(y,40),3);assert.equal(y[3],140);
});
test('following the overlay reveals the mapped row with the least vertical scroll',()=>{
  const y=offsets(5,{2:0,3:75,5:180},20,1);
  assert.equal(scrollTopForRow(y,3,0,80),15);
  assert.equal(scrollTopForRow(y,3,15,80),15);
  assert.equal(scrollTopForRow(y,3,110,80),20);
  assert.equal(scrollTopForRow(y,5,0,80),115);
  assert.equal(scrollTopForRow(y,2,80,80),80);
  assert.equal(scrollTopForRow(y,6,80,80),80);
});
test('viewport renders merge owner above viewport without covered duplicate cells',()=>{
  const y=offsets(100000,{},24,1),x=offsets(512,{},80,1);
  const merges=mergeIndex([{r1:2,r2:15,c1:1,c2:3}]);
  const view=visibleCells(x,y,merges,90,240,250,45);
  assert.ok(view.cells.some(p=>p.r===2&&p.c===1));
  assert.ok(!view.cells.some(p=>p.r===11&&p.c===2));
  assert.ok(view.cells.length<40);
});
test('viewport skips a long run of hidden rows and reuses the same cell geometry within a band',()=>{
  const hidden=Object.fromEntries(Array.from({length:9997},(_,i)=>[i+2,0]));
  const y=offsets(10000,hidden,24,1), x=offsets(4,{},80,1), cache={};
  const merges=mergeIndex([{r1:1,r2:9999,c1:1,c2:2}]);
  const view=visibleCells(x,y,merges,0,0,160,30,cache);
  assert.deepEqual(view.rows,[1,9999,10000]);
  assert.equal(view.cells.filter(p=>p.r===1&&p.c===1).length,1);
  assert.ok(!view.cells.some(p=>p.r===9999&&p.c===2));
  assert.equal(visibleCells(x,y,merges,1,1,160,30,cache),view);
  assert.notEqual(visibleCells(x,y,merges,100,25,160,30,cache),view);
});
test('cell selection includes complete intersecting merges and stays inside the supported grid',()=>{
  const merges=mergeIndex([{r1:7,r2:7,c1:3,c2:5},{r1:8,r2:15,c1:4,c2:4}]);
  assert.deepEqual(expandMergedRange({r1:7,r2:8,c1:2,c2:3},merges,12,7),{r1:7,r2:12,c1:2,c2:5});
  assert.deepEqual(expandMergedRange({r1:7,r2:7,c1:3,c2:3},merges,12,4),{r1:7,r2:7,c1:3,c2:4});
});
test('Excel clipboard round trips tabs, quotes, line breaks and terminal newlines',()=>{
  const rows=[['tờ 01','Phạm "Minh"\nAnh','có\ttab'],[' ','','(1)']];
  assert.deepEqual(fromTSV(toTSV(rows)),rows);assert.deepEqual(fromTSV('a\tb\r\n'),[['a','b']]);
  assert.throws(()=>selectedPoints({r1:1,r2:70000,c1:1,c2:1}));
});
test('fill series preserves zeroes, does not infer folio or adjust formula',()=>{
 const data={cells:{A1:{raw:'08'},A2:{raw:'09'},B1:{raw:'01-02'},B2:{raw:'03-04'},C1:{raw:'=A1'}}};
 assert.deepEqual(fillPlan(data,{r1:1,r2:2,c1:1,c2:1},4,true).map(p=>p.value),['10','11']);
 assert.deepEqual(fillPlan(data,{r1:1,r2:2,c1:2,c2:2},4,true).map(p=>p.value),['01-02','03-04']);
 assert.equal(fillPlan(data,{r1:1,r2:1,c1:3,c2:3},2,false)[0].value,'=A1');
});
test('sheet search accepts Vietnamese accents and ranks exact result first',()=>{
 const s=['1-10','Sổ hộ tịch','1-1'].map(name=>({name}));
 assert.equal(sheetMatches(s,'1-1')[0].name,'1-1');
 assert.equal(sheetMatches(s,'so ho tich')[0].name,'Sổ hộ tịch');
});
