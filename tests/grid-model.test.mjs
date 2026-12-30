import test from 'node:test';
import assert from 'node:assert/strict';
import {addr,position,selectedPoints,offsets,indexAt,mergeIndex,expandMergedRange,visibleCells,toTSV,fromTSV,fillPlan,adjacentFillEnd,sheetMatches} from '../src/lib/grid-model.js';

test('1-based addresses and native scroll skip zero-height rows',()=>{
  for(const c of [1,26,27,52,255,512])assert.deepEqual(position(addr(193,c)),{r:193,c});
  const y=offsets(6,{2:0,3:50},20,2);
  assert.equal(indexAt(y,39),1);assert.equal(indexAt(y,40),3);assert.equal(y[3],140);
});
test('viewport renders merge owner above viewport without covered duplicate cells',()=>{
  const y=offsets(100000,{},24,1),x=offsets(512,{},80,1);
  const merges=mergeIndex([{r1:2,r2:15,c1:1,c2:3}]);
  const view=visibleCells(x,y,merges,90,240,250,45);
  assert.ok(view.cells.some(p=>p.r===2&&p.c===1));
  assert.ok(!view.cells.some(p=>p.r===11&&p.c===2));
  assert.ok(view.cells.length<40);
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
test('fill series preserves zeroes, increments slash doc numbers, does not infer folio or adjust formula',()=>{
 const data={cells:{A1:{raw:'08'},A2:{raw:'09'},B1:{raw:'01-02'},B2:{raw:'03-04'},C1:{raw:'=A1'},D1:{raw:'36/2015'},D2:{raw:'37/2015'},E1:{raw:'08/2015/QĐ'},E2:{raw:'09/2015/QĐ'}}};
 assert.deepEqual(fillPlan(data,{r1:1,r2:2,c1:1,c2:1},4,true).map(p=>p.value),['10','11']);
 assert.deepEqual(fillPlan(data,{r1:1,r2:2,c1:2,c2:2},4,true).map(p=>p.value),['01-02','03-04']);
 assert.equal(fillPlan(data,{r1:1,r2:1,c1:3,c2:3},2,false)[0].value,'=A1');
 assert.deepEqual(fillPlan(data,{r1:1,r2:2,c1:4,c2:4},5,true).map(p=>p.value),['38/2015','39/2015','40/2015']);
 assert.deepEqual(fillPlan(data,{r1:1,r2:2,c1:5,c2:5},4,true).map(p=>p.value),['10/2015/QĐ','11/2015/QĐ']);
});
test('drag-fill handles single-cell and multi-cell document codes like 201-02/2016 and adjacentFillEnd finds empty cells',()=>{
 const data={
   maxRow:7,
   maxCol:3,
   cells:{
     A1:{raw:'1'},A2:{raw:'2'},A3:{raw:'3'},A4:{raw:'4'},A5:{raw:'5'},A6:{raw:'6'},A7:{raw:''},
     B1:{raw:'201-02/2016'},B2:{raw:'202-02/2016'},B3:{raw:'203-02/2016'},
     C1:{raw:'007/QĐ-UBND'},
     D1:{raw:'HS-09'},
     E1:{raw:'01-02'}
   }
 };
 // Single cell 201-02/2016 increments +1 by default when series=true, copies verbatim when series=false
 assert.deepEqual(fillPlan(data,{r1:1,r2:1,c1:2,c2:2},4,true).map(p=>p.value),['202-02/2016','203-02/2016','204-02/2016']);
 assert.deepEqual(fillPlan(data,{r1:1,r2:1,c1:2,c2:2},3,false).map(p=>p.value),['201-02/2016','201-02/2016']);
 // Multi-cell >= 3 selection continues series seamlessly
 assert.deepEqual(fillPlan(data,{r1:1,r2:3,c1:2,c2:2},6,true).map(p=>p.value),['204-02/2016','205-02/2016','206-02/2016']);
 // Preserves zero padding with / and prefix codes, while leaving pure N-M folio untouched
 assert.deepEqual(fillPlan(data,{r1:1,r2:1,c1:3,c2:3},3,true).map(p=>p.value),['008/QĐ-UBND','009/QĐ-UBND']);
 assert.deepEqual(fillPlan(data,{r1:1,r2:1,c1:4,c2:4},3,true).map(p=>p.value),['HS-10','HS-11']);
 assert.deepEqual(fillPlan(data,{r1:1,r2:1,c1:5,c2:5},3,true).map(p=>p.value),['01-02','01-02']);
 // Double-click auto-fill stops at last contiguous row of adjacent col A
 assert.equal(adjacentFillEnd(data,{r1:1,r2:3,c1:2,c2:2}),6);
});
test('sheet search accepts Vietnamese accents and ranks exact result first',()=>{
 const s=['1-10','Sổ hộ tịch','1-1'].map(name=>({name}));
 assert.equal(sheetMatches(s,'1-1')[0].name,'1-1');
 assert.equal(sheetMatches(s,'so ho tich')[0].name,'Sổ hộ tịch');
});
