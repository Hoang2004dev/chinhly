import test from 'node:test';
import assert from 'node:assert/strict';
import {
  editorMove,
  dragSize,
  isColHidden,
  hiddenColSpans,
  allHiddenCols,
  adjacentHiddenCols,
  canHideCols,
  visibleColStep,
  firstVisibleCol,
  moveAxisIndex,
  movedSelectionRange,
  dropIndexForOffset,
} from '../src/lib/interaction.js';
import { DisplayHeights, fixedDisplayRows } from '../src/lib/display-heights.js';
test('Enter can stay or move down; Shift Enter and Tab navigation',()=>{
  assert.deepEqual(editorMove('Enter',false,false),[0,0]);
  assert.deepEqual(editorMove('Enter',false,true),[1,0]);
  assert.deepEqual(editorMove('Enter',true,true),[-1,0]);
  assert.deepEqual(editorMove('Tab',true,true),[0,-1]);
});
test('resize converts screen delta to workbook px and clamps to Excel bounds',()=>{
  assert.equal(dragSize('cols',80,40,2),100);
  assert.equal(dragSize('rows',24,-200,1),8);
  assert.equal(dragSize('rows',24,900,1),545);
  assert.equal(dragSize('cols',80,4000,1),1785);
});
test('manually resized row stays fixed even if content wraps',()=>{
  const h=new DisplayHeights(3,{2:25},1,new Set([2]));
  h.measure('A2',2,2,100);h.measure('A3',3,3,50);
  assert.deepEqual([...h.offsets()],[0,24,49,99]);
  assert.deepEqual([...fixedDisplayRows({2:25,3:40},new Map([[2,25],[3,20]]))],[2]);
});

test('hidden column helpers find spans, step over hidden cols, and protect last visible column',()=>{
  const widths={1:80,2:0,3:0,4:90,5:0,6:70};
  assert.equal(isColHidden(widths,2),true);
  assert.equal(isColHidden(widths,4),false);
  assert.deepEqual(hiddenColSpans(6,widths),[{start:2,end:3},{start:5,end:5}]);
  assert.deepEqual(allHiddenCols(6,widths),[2,3,5]);
  assert.deepEqual(adjacentHiddenCols(6,widths,4,4),[2,3,5]);
  assert.equal(canHideCols(6,widths,[1,2,3,4,5]),true);
  assert.equal(canHideCols(6,widths,[1,4,6]),false);
  assert.equal(visibleColStep(6,widths,1,1),4);
  assert.equal(visibleColStep(6,widths,4,-1),1);
  assert.equal(firstVisibleCol(6,{1:0,2:0,3:80},1),3);
});

test('moveAxisIndex, movedSelectionRange and dropIndexForOffset handle drag-move cleanly',()=>{
  assert.equal(moveAxisIndex(2,2,1,5),4);
  assert.equal(moveAxisIndex(3,2,1,5),2);
  assert.deepEqual(movedSelectionRange(2,2,6),{start:4,end:5});
  assert.deepEqual(movedSelectionRange(5,2,2),{start:2,end:3});
  const offsets=[0,50,100,150,200];
  const drop=dropIndexForOffset(offsets,160,1,1,4);
  assert.equal(drop.noop,false);
  assert.equal(drop.dest,4);
  const selfDrop=dropIndexForOffset(offsets,25,1,1,4);
  assert.equal(selfDrop.noop,true);
});
