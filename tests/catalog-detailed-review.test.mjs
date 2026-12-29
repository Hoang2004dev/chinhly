import test from 'node:test';
import assert from 'node:assert/strict';
import {detailedReview} from '../src/lib/catalog-detailed-review.js';
import {buildAuditHighlightChanges} from '../src/lib/catalog-audit.js';

const cell=text=>({text,raw:text,style:{}});
test('detailed checks suggest folio ranges without creating automatic edits',()=>{
  const sheet={name:'1-1',maxRow:6,maxCol:8,merges:[],cells:{A3:cell('Năm: 2024'),A5:cell('1'),A6:cell('2'),D5:cell('Văn bản 1'),D6:cell('Văn bản 2'),F5:cell('1'),F6:cell('4')}};
  const before=structuredClone(sheet);
  const issues=detailedReview(sheet,['F']);
  assert.ok(issues.some(i=>i.address==='F5'&&i.suggestion==='1-3'));
  assert.ok(issues.every(i=>i.severity==='warning'&&i.reviewOnly));
  assert.deepEqual(buildAuditHighlightChanges({issues},{includeWarnings:true}),[]);
  assert.deepEqual(sheet,before);
});

test('selected columns scope additional checks and report attachment errors as review only',()=>{
  const sheet={name:'1-1',maxRow:5,maxCol:8,merges:[],cells:{A3:cell('Năm: 2024'),A5:cell('1'),D5:cell('Văn bản'),H4:cell('MSHSKT'),H5:cell('1,,1')}};
  const issues=detailedReview(sheet,['H']);
  assert.ok(issues.some(i=>i.address==='H5'&&/dấu phẩy|Trùng/.test(i.message)));
  assert.ok(issues.every(i=>i.address.startsWith('H')&&i.reviewOnly));
});

test('detailedReview respects explicit docType split between tu_phap_ho_tich and van_ban_di',()=>{
  const sheet={
    name:'1-1',
    maxRow:5,
    maxCol:8,
    merges:[],
    cells:{
      A3:cell('Năm: 2024'),
      A5:cell('1'),
      D5:cell('Quyết định phân công'),
      H4:cell('Khác'),
      H5:cell('1')
    }
  };
  const civilIssues=detailedReview(sheet,['H'],[],{docType:'tu_phap_ho_tich'});
  assert.ok(civilIssues.some(i=>i.address==='H4'&&i.suggestion==='Hồ sơ kèm theo'));
  const adminIssues=detailedReview(sheet,['H'],[],{docType:'van_ban_di'});
  assert.ok(adminIssues.some(i=>i.address==='H4'&&i.suggestion==='MSHSKT'));
});
