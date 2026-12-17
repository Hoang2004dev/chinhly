import test from 'node:test';
import assert from 'node:assert/strict';
import { createHighlightTask, planHighlights } from '../src/lib/catalog-highlights.js';
import { GoogleSheetClient } from '../src/lib/gsheet-client.js';

const red = '#EA3323';
const cell = (text, fill = '') => ({text:String(text),fill});
function example(index = 0, count = 3) {
  const cells = {A4:cell('STT'), B4:cell('Số, ký hiệu'), C4:cell('Ngày tháng')};
  for (let i=0;i<count;i++) {
    const r=i+5;
    cells['A'+r] = cell(i+1);
    cells['B'+r] = cell(i+1+'/QĐ');
    cells['C'+r] = cell('01/05/2024');
    cells['D'+r] = cell('Hồ sơ');
    cells['F'+r] = cell(i+1);
  }
  return {id:String(index),name:'1-'+(index+1),maxCol:8,cells,merges:[],signature:'data-'+index};
}
const addresses = report => report.changes.map(issue=>issue.address);
async function columnPlan(column,values) {
  const sheet=example(0,values.length);
  values.forEach((v,i)=>sheet.cells[column+(5+i)]=cell(v));
  return planHighlights(sheet,{columns:[column]});
}

test('A checks the position of each STT from 1 without rewriting values or blaming correct neighbors', async () => {
  for (const [data, expected] of [
    [[1,2,5,4,3],['A7','A9']],
    [[2,3,4],['A5','A6','A7']],
    [[1,'',3,4],['A6']],
    [[1,1,3,4],['A6']],
    [[1,3,5,7,6],['A6','A7','A8','A9']],
    [[0,2,'3a',4],['A5','A7']],
    [['001','2',' 3 '],[]]
  ]) assert.deepEqual(addresses(await columnPlan('A',data)),expected,String(data));
});

test('B accepts plain digits, slash suffixes, and gaps, comparing numbers instead of strings', async () => {
  for (const [data, expected] of [
    [[1,3,5,7,6],['B9']],
    [[1,3,5,7,10],[]],
    [['1/QĐ','003/UBND','05/2024/BC',7,'06/TB'],['B9']],
    [['9/QĐ','10/QĐ','123','125/BC'],[]],
    [['001','002/ KH','10 / QĐ-UBND'],[]],
    [['9007199254740992','9007199254740993'],[]],
    [['','  ','QĐ/3','123ABC','123-QĐ','123/','123//BC'],['B5','B6','B7','B8','B9','B10','B11']],
    [[5,'',3],['B6','B7']]
  ]) assert.deepEqual(addresses(await columnPlan('B',data)),expected,String(data));
});

test('B identifies all rows for a repeated numeric prefix within one tab, including nonadjacent matches', async () => {
  const repeated=await columnPlan('B',['123','125/BC','00123/QĐ','123/2026/UBND']);
  assert.deepEqual(addresses(repeated),['B5','B7','B8']);
  assert.ok(repeated.issues.every(issue=>/Trùng số 123/.test(issue.reason)));
  assert.match(repeated.issues[0].reason,/B7/);
  assert.match(repeated.issues[1].reason,/B5/);
  assert.deepEqual(addresses(await columnPlan('B',[123,123])),['B5','B6']);
  const both=await columnPlan('B',[7,6,6]);
  assert.deepEqual(addresses(both),['B6','B7']);
  assert.match(both.issues[0].reason,/nhỏ hơn.*Trùng/);
});

test('C enforces actual dd/mm/yyyy including leading zeroes and leap days without checks on year or sorting', async () => {
  const valid=['01/01/2024','31/12/2021','29/02/2000','29/02/2024','15/05/1930','01/01/2037'];
  assert.deepEqual(addresses(await columnPlan('C',valid)),[]);
  const bad=['','  ','1/2/2024','1/02/2024','01/2/2024','01-02-2024','2024-01-02','02/03/24',
    '31/02/2024','29/02/1900','29/02/2023','31/04/2026','00/01/2021','04/00/2024','13/13/2021',
    '01/01/0000','45291','01/02/2024 00:00',' 01/02/2024','01/02/2024 '];
  assert.deepEqual(addresses(await columnPlan('C',bad)),bad.map((_,i)=>'C'+(i+5)));
  const sheet=example();
  sheet.cells.C5.wrongDateFormat=true;
  assert.deepEqual(addresses(await planHighlights(sheet)),['C5']);
});

test('A, B, C and F can be checked independently, H is excluded', async () => {
  const sheet=example();
  Object.assign(sheet.cells,{H5:cell('Khuyết'),H6:cell('1, 2'),C7:cell('01/12/2019')});
  assert.equal((await planHighlights(sheet)).status,'correct');
  Object.assign(sheet.cells,{A5:cell(0),B6:cell(''),C7:cell(''),F5:cell('1-2')});
  assert.deepEqual(addresses(await planHighlights(sheet)),['A5','B6','F6','C7']);
  for (const [columns,expected] of [
    [['A'],['A5']], [['B'],['B6']], [['C'],['C7']], [['C','A'],['A5','C7']],
    [['F'],['F6']], [['F','B'],['B6','F6']],
    [['B','B','A','C'],['A5','B6','C7']]
  ]) assert.deepEqual(addresses(await planHighlights(sheet,{columns})),expected);
  for (const columns of [[],['A','H'],['D'],['H']]) await assert.rejects(planHighlights(sheet,{columns}));
});

test('F accepts consecutive single folios and ranges, and identifies missing or overlapping folios', async () => {
  assert.deepEqual(addresses(await columnPlan('F',['1-2',3,'4 – 6','7'])),[]);
  for (const [values, expected] of [
    [['1-2','4-6'],['F6']], [['1-3','2-4'],['F6']],
    [['1-3','3-4'],['F6']], [['1','', '3'],['F6']],
    [['Khuyết','4'],['F5']], [['3-1','4'],['F5']],
    [['1','1'],['F6']], [['1','3'],['F6']]
  ]) assert.deepEqual(addresses(await columnPlan('F',values)),expected,String(values));
  const {issues} = await columnPlan('F',['1-2','4-6','6-7','10']);
  assert.match(issues[0].reason,/Khuyết tờ 3 sau F5/);
  assert.match(issues[1].reason,/trùng.*F6/);
  assert.match(issues[2].reason,/Khuyết tờ 8-9 sau F7/);
});

test('skips blank separators, headings, non-numeric tabs, hidden tails and unbounded sheets', async () => {
  const sheet=example(0,1);
  Object.assign(sheet.cells,{A3:cell(99),B6:cell('  '),A7:cell(2),B7:cell('3'),C7:cell('01/01/2024'),
    H8:cell('1'),D9:cell('Người ký'),A12:cell(5)});
  sheet.merges=[{r1:9,r2:9,c1:4,c2:8}];
  assert.deepEqual(addresses(await planHighlights(sheet)),['F7','A8','B8','C8','F8']);
  assert.equal((await planHighlights({...sheet,name:'DANH MỤC'})).status,'skipped');
  assert.equal((await planHighlights({...sheet,truncated:true})).status,'skipped');
  assert.equal((await planHighlights({...sheet,cells:{A5:cell(1)}})).status,'empty');
});

test('a red, locked, merged or missing erroneous cell is reported without another write', async () => {
  const sheet=example();
  Object.assign(sheet.cells,{A5:cell(3,red),B6:{...cell(''),locked:true},C7:cell('3/5/2020')});
  sheet.merges=[{r1:7,r2:7,c1:3,c2:4}];
  const plan=await planHighlights(sheet);
  assert.equal(plan.status,'review');
  assert.deepEqual(plan.issues.map(i=>i.blocked),['red','locked','merged']);
  assert.deepEqual(plan.changes,[]);
  sheet.merges=[];
  assert.deepEqual(addresses(await planHighlights(sheet)),['C7']);
  assert.deepEqual(addresses(await planHighlights({...sheet,protected:true})),[]);
  assert.equal((await planHighlights({...sheet,maxCol:2})).issues[2].blocked,'missing');
});

function mock(count = 4) {
  const sheets = Array.from({length:count},(_,i)=>example(i));
  for (const sheet of sheets) {
    sheet.cells.B5 = cell('');
    sheet.cells.C6 = cell('2025');
    sheet.cells.A7 = cell('4');
    sheet.cells.F5 = cell('1-2');
    sheet.cells.F6 = cell('3-5');
    sheet.cells.F7 = cell('6');
  }
  const tabs = sheets.map(({id,name})=>({id,name}));
  const writes = [], reads = [];
  const api = {
    async gsheetOpen() { return {spreadsheetId:'test',active:'0',sheets:structuredClone(tabs)}; },
    async gsheetReadSheet(id,tab) { return structuredClone(sheets[Number(tab)]); },
    async gsheetReadHighlights(id, group) {
      assert.equal(id,'test');
      reads.push(group);
      return group.map(t=>structuredClone(sheets[Number(t.id)])).reverse();
    },
    async gsheetWriteHighlights(id,batch) {
      assert.equal(id,'test');
      writes.push(batch);
      for (const {id,changes} of batch) {
        const cells = sheets[Number(id)].cells;
        for (const change of changes) {
          assert.deepEqual(Object.keys(change).sort(),['c','r']);
          const address=String.fromCharCode(64+change.c)+change.r;
          assert.ok(['B5','C6','A7','F6'].includes(address));
          cells[address].fill=red;
        }
      }
    }
  };
  const book = new GoogleSheetClient(api);
  book.meta = {spreadsheetId:'test',sheets:structuredClone(tabs)};
  book.activeSheetId = '0';
  const task = createHighlightTask(book,'google:test','0');
  return {task,sheets,tabs,api,book,writes,reads};
}

test('Google Sheets highlights only column F for folio errors and verifies the result', async () => {
  const {task,sheets,writes} = mock(1);
  const {cells} = sheets[0];
  cells.F6 = cell('4-5');
  cells.H6 = cell('1, 2','#00FF00');
  const preview = await task.scan({columns:['F']});
  assert.deepEqual(addresses(preview.rows[0]),['F6']);
  const result = await task.apply(preview);
  assert.equal(result.rows[0].status,'applied');
  assert.deepEqual(writes,[[{id:'0',changes:[{r:6,c:6}]}]]);
  assert.deepEqual(cells.F6,cell('4-5',red));
  assert.deepEqual(cells.H6,cell('1, 2','#00FF00'));
});

test('a large Google tab limits selected writes instead of hiding individual issues', async () => {
  const {task,sheets,writes} = mock(1);
  const cells = {};
  for (let r = 5; r <= 12505; r++) cells['D'+r] = cell('Hồ sơ');
  cells.B5 = cell('');
  sheets[0].cells = cells;
  const preview = await task.scan();
  assert.equal(preview.rows[0].status, 'ready');
  assert.equal(preview.rows[0].issues.length, 50004);
  await assert.rejects(task.apply(preview), /50.000/);
  assert.equal(writes.length, 0);
  const selection = new Map([['0',new Set(['B5'])]]);
  const result = await task.apply(await task.scan(),{selection});
  assert.equal(result.rows[0].status,'applied');
  assert.deepEqual(writes,[[{id:'0',changes:[{r:5,c:2}]}]]);
});

test('checkbox selection addresses a single tab and keeps unchecked colors in the readback hash', async () => {
  const {task,sheets,reads,writes} = mock(3);
  sheets[0].cells.C6.fill = '#00FF00';
  sheets[2].cells.A7.locked = true;
  const preview = await task.scan();
  const selection = new Map([['0',new Set(['A7','B5','D5','B6'])],['2',new Set(['A7','C6'])]]);
  const result = await task.apply(preview,{selection});
  assert.deepEqual(result.rows.map(row=>row.status), ['applied','unselected','applied']);
  assert.deepEqual(result.rows.map(addresses), [['B5','A7'],[],['C6']]);
  assert.deepEqual(writes,[[{id:'0',changes:[{r:5,c:2},{r:7,c:1}]},{id:'2',changes:[{r:6,c:3}]}]]);
  assert.equal(sheets[0].cells.C6.fill,'#00FF00');
  assert.ok(reads.slice(1).every(batch=>batch.every(tab=>tab.id!=='1')));
  assert.deepEqual(preview.rows.map(row=>row.issues.length),[3,3,3]);
});

test('onlyBlank tests actual whitespace, rejects placeholder text and never expands an empty selection', async () => {
  const {task,sheets,writes} = mock(3);
  sheets[0].cells.B5.text = ' \t ';
  sheets[0].cells.C6.text = '(trống)';
  sheets[1].cells.B5.fill = red;
  const empty = await task.apply(await task.scan(),{selection:new Map(),onlyBlank:true});
  assert.equal(writes.length,0);
  assert.ok(empty.rows.every(row=>row.status==='unselected'));
  const selection = new Map([['0',new Set(['B5','A7','C6'])],['1',new Set(['B5','C6'])]]);
  const result = await task.apply(await task.scan(),{selection,onlyBlank:true});
  assert.deepEqual(result.rows.map(addresses),[['B5'],[],[]]);
  assert.deepEqual(writes,[[{id:'0',changes:[{r:5,c:2}]}]]);
});

test('a stale blank or an unexpected write to an unchecked issue is detected', async () => {
  const {task,sheets,writes,api} = mock(2);
  const preview = await task.scan();
  const selection = new Map([['0',new Set(['B5'])],['1',new Set(['B5'])]]);
  sheets[0].cells.B5.text = 'QĐ';
  const send = api.gsheetWriteHighlights;
  api.gsheetWriteHighlights = async (...args) => {
    await send(...args);
    sheets[1].cells.C6.fill = red;
  };
  const result = await task.apply(preview,{selection,onlyBlank:true});
  assert.deepEqual(result.rows.map(row=>row.status), ['changed','unknown']);
  assert.deepEqual(writes,[[{id:'1',changes:[{r:5,c:2}]}]]);
});

test('preview and apply recheck tab, content and prior fill, send coordinates only and verify color', async () => {
  const {task,sheets,tabs,writes,book} = mock();
  const preview = await task.scan();
  assert.equal(writes.length,0);
  assert.deepEqual(addresses(preview.rows[0]),['B5','C6','A7']);
  preview.rows[0].changes[0].c=7;
  sheets[1].signature='another editor changed data';
  sheets[2].cells.C6.fill='#008800';
  tabs[3].name='9-new';
  const result=await task.apply(preview);
  assert.deepEqual(result.rows.map(t=>t.status),['applied','changed','changed','changed']);
  assert.deepEqual(writes,[[{id:'0',changes:[{r:5,c:2},{r:6,c:3},{r:7,c:1}]}]]);
  assert.equal(book.sheets.get('0').cells.A7.fill,red);
  assert.equal(sheets[2].cells.C6.fill,'#008800');
  assert.equal(sheets[0].cells.C6.text,'2025');
  assert.equal(sheets[0].cells.B5.text,'');
  await assert.rejects(task.apply(preview), /quét lại/);
  assert.equal((await task.scan({scope:'current'})).rows[0].status,'review');
});

test('current-tab scope and individual rules only apply to the reviewed selection', async () => {
  const {task,reads,writes} = mock();
  const preview = await task.scan({scope:'current',columns:['C']});
  assert.equal(preview.rows.length,1);
  assert.deepEqual(addresses(preview.rows[0]),['C6']);
  await task.apply(preview);
  assert.deepEqual(writes,[[{id:'0',changes:[{r:6,c:3}]}]]);
  assert.ok(reads.every(t=>t.length===1 && t[0].id==='0'));
  await assert.rejects(task.scan({columns:[]}), /ít nhất/);
});

test('following a result keeps the original preview for apply, but a new current-tab scan follows the active sheet', async () => {
  const {book,writes} = mock(2);
  let active = '0';
  const task = createHighlightTask(book,'google:test',()=>active);
  const preview = await task.scan({scope:'current',columns:['C']});
  active = '1';
  await task.apply(preview);
  assert.deepEqual(writes,[[{id:'0',changes:[{r:6,c:3}]}]]);
  const next = await task.scan({scope:'current',columns:['C']});
  assert.deepEqual(next.rows.map(row=>row.id),['1']);
});

test('incomplete readback stops the next group, no resend after a lost response', async () => {
  const {task,writes,api,sheets} = mock(21);
  const send = api.gsheetWriteHighlights;
  api.gsheetWriteHighlights = async (...args) => {
    await send(...args);
    sheets[0].cells.B5.fill = '';
    throw Error('OUTCOME_UNKNOWN: lost');
  };
  const result = await task.apply(await task.scan());
  assert.equal(writes.length,1);
  assert.equal(result.rows[0].status,'unknown');
  assert.equal(result.rows[1].status,'applied');
  assert.equal(result.rows[20].status,'cancelled');
});
