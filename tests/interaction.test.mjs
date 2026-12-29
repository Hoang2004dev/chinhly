import test from 'node:test';
import assert from 'node:assert/strict';
import {
  editorMove,dragSize,isColHidden,hiddenColSpans,allHiddenCols,adjacentHiddenCols,
  canHideCols,visibleColStep,firstVisibleCol,moveAxisIndex,movedSelectionRange,dropIndexForOffset
} from '../src/lib/interaction.js';
import {DisplayHeights} from '../src/lib/display-heights.js';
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
});
test('hidden column helpers compute spans, adjacency, visibility guards, and navigation skipping',()=>{
  const widths={1:0,2:80,3:0,4:0,5:80,6:0};
  assert.equal(isColHidden(widths,1),true);
  assert.equal(isColHidden(widths,2),false);
  assert.deepEqual(hiddenColSpans(6,widths),[{start:1,end:1},{start:3,end:4},{start:6,end:6}]);
  assert.deepEqual(allHiddenCols(6,widths),[1,3,4,6]);
  assert.deepEqual(adjacentHiddenCols(6,widths,2,2),[1,3,4]);
  assert.deepEqual(adjacentHiddenCols(6,widths,5,5),[3,4,6]);
  assert.equal(canHideCols(6,widths,[2]),true);
  assert.equal(canHideCols(6,widths,[2,5]),false);
  assert.equal(visibleColStep(6,widths,2,1),5);
  assert.equal(visibleColStep(6,widths,5,-1),2);
  assert.equal(visibleColStep(6,widths,5,1),5);
  assert.equal(firstVisibleCol(6,widths,1),2);
  assert.equal(firstVisibleCol(6,widths,6),5);
});
test('drag-to-move index mapping and drop target calculation handle forward, backward, and hidden gaps',()=>{
  assert.deepEqual([1,2,3,4].map(i=>moveAxisIndex(i,2,1,4)),[1,3,2,4]);
  assert.deepEqual([1,2,3,4].map(i=>moveAxisIndex(i,3,1,2)),[1,3,2,4]);
  assert.deepEqual(movedSelectionRange(2,2,6),{start:4,end:5});
  assert.deepEqual(movedSelectionRange(4,2,2),{start:2,end:3});
  // Col 3 hidden: widths [80, 80, 0, 80, 80] => offsets [0, 80, 160, 160, 240, 320]
  const xs=new Float64Array([0,80,160,160,240,320]);
  assert.deepEqual(dropIndexForOffset(xs,130,2,1,5),{dest:4,noop:true,edge:160});
  assert.deepEqual(dropIndexForOffset(xs,210,2,1,5),{dest:5,noop:false,edge:240});
  assert.deepEqual(dropIndexForOffset(xs,20,2,1,5),{dest:1,noop:false,edge:0});
});
test('every built-in reload shortcut is recognised so unsaved work is never dropped', async () => {
  const { isReloadKey } = await import('../src/lib/keys.js');
  for (const code of ['F5', 'Shift+F5', 'Mod+F5', 'Mod+Shift+F5', 'Mod+R', 'Mod+Shift+R']) assert.ok(isReloadKey(code), code);
  for (const code of ['R', 'Shift+R', 'Alt+R', 'F6', 'Mod+S', '']) assert.ok(!isReloadKey(code), code);
});
