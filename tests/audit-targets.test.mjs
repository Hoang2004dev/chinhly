import test from 'node:test';
import assert from 'node:assert/strict';
import {selectAuditTargets} from '../src/lib/audit-targets.js';

test('audit can select specific tabs and filter a range by color without touching system tabs',()=>{
  const sheets=[{id:'a',name:'DANH MỤC'},{id:'b',name:'1-1',color:'#FF0000'},{id:'c',name:'1-2',color:'#FFFF00'},{id:'d',name:'1-3',color:'#EA3323'}];
  assert.deepEqual(selectAuditTargets(sheets,{scope:'selected',selectedIds:['a','b','d'],color:'red'}).map(x=>x.id),['b','d']);
  assert.deepEqual(selectAuditTargets(sheets,{scope:'range',startSheetId:'b',endSheetId:'d',color:'yellow'}).map(x=>x.id),['c']);
  assert.deepEqual(selectAuditTargets(sheets,{scope:'current',activeSheetId:'c',color:'red'}).map(x=>x.id),['c']);
});
