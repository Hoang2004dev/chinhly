import test from 'node:test';
import assert from 'node:assert/strict';
import {cellEditValue} from '../src/lib/cell-edit-value.js';

test('native Google dates edit as displayed dates without changing formulas or ordinary numbers', () => {
  const date = {raw:'44558', text:'28/12/2021', dateValue:true};
  assert.equal(cellEditValue(date,true),'28/12/2021');
  assert.equal(cellEditValue(date,false),'44558');
  assert.equal(cellEditValue({...date,dateValue:false},true),'44558');
  assert.equal(cellEditValue({...date,raw:'=TODAY()',formula:true},true),'=TODAY()');
  assert.equal(cellEditValue({...date,text:'December 2021'},true),'44558');
});
