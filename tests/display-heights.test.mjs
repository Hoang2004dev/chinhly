import test from 'node:test';
import assert from 'node:assert/strict';
import { DisplayHeights } from '../src/lib/display-heights.js';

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
