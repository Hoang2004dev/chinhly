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

test('Google default rows fit zoomed wrapped data while explicit sizes and hidden rows stay fixed',()=>{
  const source={1:21,2:21,3:61,4:0,5:21};
  const fixed=fixedDisplayRows(source,new Map([[5,21]]),true);
  const rows=new DisplayHeights(6,source,0.75,fixed,GOOGLE_DEFAULT_ROW_HEIGHT);
  rows.measure('A1',1,1,24);
  rows.measure('D2',2,2,59.4);
  rows.measure('C3',3,3,100);
  rows.measure('B4',4,4,90);
  rows.measure('A5',5,5,80);
  assert.deepEqual([...rows.offsets()],[0,24,84,129.75,129.75,145.5,161.25]);
  assert.equal(source[2],21);
});
