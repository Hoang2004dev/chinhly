import test from 'node:test';
import assert from 'node:assert/strict';
import {plainNumberDisplay,decimalDisplay} from '../src/lib/number-display.js';
test('general numeric integer display removes only redundant decimal zeros',()=>{
  for(const [source,expected] of [['1.0','1'],['2.00','2'],['3.000','3'],['0.0','0'],['-12.0','-12'],['1.25','1.25'],['1.20','1.20'],['0007','0007'],['9007199254740993.0','9007199254740993'],['','']])assert.equal(plainNumberDisplay(source),expected);
});
test('simple decimal formats hide integer fractions but retain real fractional values and grouping',()=>{
  assert.equal(decimalDisplay('1','0.0'),'1');
  assert.equal(decimalDisplay('2.0','0.00'),'2');
  assert.equal(decimalDisplay('1250.00','#,##0.00'),'1,250');
  assert.equal(decimalDisplay('2.5','0.00'),'2.50');
  assert.equal(decimalDisplay('1.02','0.0'),'1.0');
  assert.equal(decimalDisplay('-1.00','0.00'),'-1');
  assert.equal(decimalDisplay('9007199254740993.0','#,##0.0'),'9,007,199,254,740,993');
  assert.equal(decimalDisplay('-1250.0','#,##0.00'),'-1,250');
});
