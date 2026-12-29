import test from 'node:test';
import assert from 'node:assert/strict';
import { DisplayHeights, fixedDisplayRows, GOOGLE_DEFAULT_ROW_HEIGHT } from '../src/lib/display-heights.js';

test('tallest cell determines view height; smaller edits release space without changing source heights',()=>{
  const source={2:35};
  const rows=new DisplayHeights(3,source,1);
  rows.measure('C2',2,2,50.1);
  rows.measure('D2',2,2,90.2);
  assert.deepEqual([...rows.offsets()],[0,24,115,139]);
  assert.equal(rows.measure('D2',2,2,90.7),false);
  rows.measure('D2',2,2,10);
  assert.deepEqual([...rows.offsets()],[0,24,75,99]);
  rows.measure('C2',2,2,16);
  assert.deepEqual([...rows.offsets()],[0,24,59,83]);
  assert.deepEqual(source,{2:35});
});

test('merged heading expands by its remaining deficit while hidden rows stay hidden at any zoom',()=>{
  const rows=new DisplayHeights(4,{1:16,2:0,3:20,4:0},1.25);
  rows.measure('D1',1,1,30);
  rows.measure('A1',1,4,94);
  rows.measure('G2',2,2,300);
  assert.deepEqual([...rows.offsets()],[0,30,30,94,94]);
});

test('Google rows treat stored pixelSize as minimum so imported/wrapped rows never clip while hidden and user-resized rows stay fixed',()=>{
  const source={1:20,2:21,3:61,4:0,5:21,6:20};
  const fixed=fixedDisplayRows(source,new Map([[5,21]]),true);
  const rows=new DisplayHeights(7,source,0.75,fixed,GOOGLE_DEFAULT_ROW_HEIGHT);
  rows.measure('A1',1,1,24);
  rows.measure('D2',2,2,59.4);
  rows.measure('C3',3,3,100);
  rows.measure('B4',4,4,90);
  rows.measure('A5',5,5,80);
  rows.measure('D6',6,6,12);
  // Row 1 (20px imported from Excel -> 15px zoomed) expands to 24px.
  // Row 2 (21px default) expands to 60px.
  // Row 3 (61px stored -> 45.75px zoomed) expands to 100px when wrapped text exceeds it.
  // Row 4 (hidden 0px) stays 0px.
  // Row 5 (manually resized to 21px -> 15.75px zoomed) stays fixed at 15.75px.
  // Row 6 (20px -> 15px zoomed) keeps its minimum 15px when content is shorter (12px).
  // Row 7 (default 21px -> 15.75px zoomed) stays 15.75px.
  assert.deepEqual([...rows.offsets()],[0,24,84,184,184,199.75,214.75,230.5]);
  assert.equal(source[1],20);
  assert.equal(source[2],21);
});

test('stored tall Google row keeps its height when text is shorter',()=>{
  const source={1:60,2:20};
  const fixed=fixedDisplayRows(source,new Map(),true);
  const rows=new DisplayHeights(2,source,1,fixed,GOOGLE_DEFAULT_ROW_HEIGHT);
  rows.measure('A1',1,1,24);
  rows.measure('D2',2,2,72.3);
  assert.deepEqual([...rows.offsets()],[0,60,133]);
});
