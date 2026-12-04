import test from 'node:test';
import assert from 'node:assert/strict';
import {rangeTSV} from '../src/lib/clipboard-range.js';
import {fromTSV} from '../src/lib/grid-model.js';

test('copies all columns of selected rows and preserves codes and line breaks',()=>{
  const cells={A7:{raw:'02'},C7:{raw:'Giấy khai sinh\n“Bản sao”'},G7:{raw:'01-03'},B8:{raw:'x\t"y"'}};
  const out=rangeTSV(cells,{r1:7,r2:8,c1:1,c2:7});
  assert.deepEqual(fromTSV(out),[['02','','Giấy khai sinh\n“Bản sao”','','','','01-03'],['','x\t"y"','','','','','']]);
});
test('copy a sheet larger than 50,000 cells including its last data row',()=>{
  const out=rangeTSV({A1:{raw:'Danh mục'},G10001:{raw:'Dòng cuối'},T15000:{raw:''}},
    {r1:1,c1:1,r2:15000,c2:20},true);
  const lines=out.split('\n');
  assert.equal(lines.length,10001);
  assert.equal(lines[0],'Danh mục'+'\t'.repeat(6));
  assert.equal(lines[7500],'\t'.repeat(6));
  assert.equal(lines.at(-1),'\t'.repeat(6)+'Dòng cuối');
});
