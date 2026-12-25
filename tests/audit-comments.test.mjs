import test from 'node:test';
import assert from 'node:assert/strict';
import {planRedAuditComments} from '../src/lib/audit-comments.js';

test('groups distinct error messages for red cells and skips existing or uncolored cells',()=>{
  const target={sheetId:'1',sheetName:'A',issues:[{address:'B5',message:'Lỗi số'},{address:'B5',message:'Lỗi năm'},{address:'B5',message:'Lỗi số'},{address:'C5',message:'Lỗi ngày'},{address:'D5',message:'Lỗi khác'}]};
  const sheet={cells:{B5:{style:{fill:'#FF0000'}},C5:{style:{fill:'#EA3323'}},D5:{style:{fill:'#ffffff'}}}};
  const result=planRedAuditComments(target,sheet,[{sheet:'A',cell:'C5',text:'Lỗi ngày'}]);
  assert.deepEqual(result.jobs,[{sheetId:'1',sheet:'A',cell:'B5',content:'Lỗi số\nLỗi năm'}]);
  assert.equal(result.skipped,2);
});
