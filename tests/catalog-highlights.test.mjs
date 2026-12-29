import test from 'node:test';
import assert from 'node:assert/strict';
import { createHighlightTask, planHighlights } from '../src/lib/catalog-highlights.js';
import { GoogleSheetClient } from '../src/lib/gsheet-client.js';
import { buildIssueReport } from '../src/lib/issue-report.js';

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

test('B distinguishes a letter suffix while still finding repeated suffixes', async () => {
  assert.deepEqual(addresses(await columnPlan('B',['441','441a','442'])),[]);
  assert.deepEqual(addresses(await columnPlan('B',['441','441a','0441A/QĐ'])),['B6','B7']);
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

test('C accepts day/month/year with optional leading zeroes and validates leap days', async () => {
  const valid=['01/01/2024','31/12/2021','29/02/2000','29/02/2024','15/05/1930','01/01/2037','2/12/2022','1/2/2024'];
  assert.deepEqual(addresses(await columnPlan('C',valid)),[]);
  const bad=['','  ','01-02-2024','2024-01-02','02/03/24',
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
    [['1-3','3-4'],['F6']], [['1','', '3'],['F5','F6']],
    [['Khuyết','4'],['F5']], [['3-1','4'],['F5']],
    [['1','1'],['F6']], [['1','3'],['F6']]
  ]) assert.deepEqual(addresses(await columnPlan('F',values)),expected,String(values));
  const {issues} = await columnPlan('F',['1-2','4-6','6-7','10']);
  assert.match(issues[0].reason,/Khuyết tờ 3 sau F5/);
  assert.match(issues[1].reason,/trùng.*F6/);
  assert.match(issues[2].reason,/Khuyết tờ 8-9 sau F7/);
});

test('a blank folio also flags the previous record without inferring an end or bridging the blank', async () => {
  const plan = await columnPlan('F',['1-2','3-6','  ','','11','12']);
  assert.deepEqual(addresses(plan),['F6','F7','F8']);
  assert.equal(plan.issues[0].sample,'3-6');
  assert.match(plan.issues[0].reason,/F7.*trống.*tờ cuối/);
  assert.deepEqual(plan.issues.map(issue=>issue.blank),[false,true,true]);
  assert.deepEqual(addresses(await columnPlan('F',['', '2', '3'])),['F5']);
  assert.deepEqual(addresses(await columnPlan('F',['1','Khuyết','3'])),['F6']);
  const gap = await columnPlan('F',['1','3','']);
  assert.deepEqual(addresses(gap),['F6','F7']);
  assert.match(gap.issues[0].reason,/Khuyết tờ 2.*F7.*trống/);
});

test('skips blank separators, headings, non-numeric tabs, hidden tails and unbounded sheets', async () => {
  const sheet=example(0,1);
  Object.assign(sheet.cells,{A3:cell(99),B6:cell('  '),A7:cell(2),B7:cell('3'),C7:cell('01/01/2024'),
    H8:cell('1'),D9:cell('Người ký'),A12:cell(5)});
  sheet.merges=[{r1:9,r2:9,c1:4,c2:8}];
  // Văn bản đi ignores column H so H8 does not create a record row.
  const vbdPlan=await planHighlights(sheet,{docType:'van_ban_di'});
  assert.deepEqual(addresses(vbdPlan),['F5','F7']);
  // Tư pháp hộ tịch includes column H so H8 is treated as a record row.
  const civilPlan=await planHighlights(sheet,{docType:'tu_phap_ho_tich',columns:['A','B','C','F']});
  assert.deepEqual(addresses(civilPlan),['F5','F7','A8','B8','C8','F8']);
  assert.match(civilPlan.issues[0].reason,/F7/);
  assert.equal((await planHighlights({...sheet,name:'DANH MỤC'})).status,'skipped');
  assert.equal((await planHighlights({...sheet,truncated:true})).status,'skipped');
  assert.equal((await planHighlights({...sheet,cells:{A5:cell(1)}})).status,'empty');
});

test('Tư pháp hộ tịch quick scan checks H (accepts numbers + labels like GSK, Tờ khai; allows empty H on 1-folio rows; flags blank on multi-folio/malformed/duplicates)', async () => {
  const validValues = ['1', '1, 2, 4, 5', '1,2,4,5', '1, 2, 3, GSK, Tờ khai', 'GSK, Tờ khai', '1, 2, BHYT', 'Tờ khai số 1, 2', '', '   '];
  const okSheet = example(0, validValues.length);
  validValues.forEach((v, i) => {
    const r = 5 + i;
    okSheet.cells['F' + r] = cell(i === validValues.length - 1 ? `${r}-${r}` : String(r));
    okSheet.cells['H' + r] = cell(v);
  });
  const okPlan = await planHighlights(okSheet, { docType: 'tu_phap_ho_tich', columns: ['H'] });
  assert.equal(okPlan.status, 'correct');

  const badCases = [
    ['1-2', ''],
    ['3-5', '   '],
    ['', ''],
    ['6', '1, 1'],
    ['7-8', '1, 01, 2'],
    ['9', '1; 2'],
    ['10-11', '1, , 2'],
    ['12-13', ', 1, 2'],
    ['14-15', '1, 2,'],
    ['16', '1 2'],
    ['17', '#REF!']
  ];
  const badSheet = example(0, badCases.length);
  badCases.forEach(([f, h], i) => {
    badSheet.cells['F' + (5 + i)] = cell(f);
    badSheet.cells['H' + (5 + i)] = cell(h);
  });
  const badPlan = await planHighlights(badSheet, { docType: 'tu_phap_ho_tich', columns: ['H'] });
  assert.deepEqual(addresses(badPlan), badCases.map((_, i) => 'H' + (5 + i)));
  assert.equal(badPlan.issues[0].blank, true);
  assert.match(badPlan.issues[0].reason, /Thiếu hồ sơ kèm theo/);
  assert.match(badPlan.issues[3].reason, /Trùng mã/);
  assert.match(badPlan.issues[5].reason, /dấu phẩy/);
  assert.match(badPlan.issues[10].reason, /Công thức/);
  await assert.rejects(planHighlights(badSheet, { docType: 'van_ban_di', columns: ['H'] }), /Cột kiểm tra không hợp lệ/);
  await assert.rejects(planHighlights(badSheet, { docType: 'invalid' }), /Loại hồ sơ/);
});

test('a red, locked, merged or missing erroneous cell is reported without another write', async () => {
  const sheet=example();
  Object.assign(sheet.cells,{A5:cell(3,red),B6:{...cell(''),locked:true},C7:cell('32/5/2020')});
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
          assert.ok(['B5','C6','A7','F5','F6','H5','H6','H7'].includes(address));
          cells[address] ??= cell('');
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

test('scans only selected tab colors, treating unset and white together', async () => {
  const {task,tabs,reads} = mock(4);
  tabs[0].color = '#000000';
  tabs[1].color = '#FFFF00';
  tabs[2].color = '';
  tabs[3].color = '#ffffff';
  const black = await task.scan({tabColors:['#000000']});
  assert.deepEqual(black.rows.map(r=>r.id),['0']);
  assert.deepEqual(reads.at(-1).map(t=>t.id),['0']);
  const white = await task.scan({tabColors:['']});
  assert.deepEqual(white.rows.map(r=>r.id),['2','3']);
  const both = await task.scan({tabColors:['#000000','#FFFF00']});
  assert.deepEqual(both.rows.map(r=>r.id),['0','1']);
  await assert.rejects(task.scan({tabColors:[]}),/ít nhất một màu/);
  await assert.rejects(task.scan({scope:'current',tabColors:['#FFFF00']}),/Không có tab/);
});

test('a reversed range includes both ends in workbook order and skips tabs moved outside before filling', async () => {
  const {task, tabs, reads, writes} = mock(7);
  tabs[2].name = 'Report';
  tabs[4].hidden = true;
  const preview = await task.scan({scope:'range', fromId:'5', toId:'1', columns:['B']});
  assert.deepEqual(preview.rows.map(row => row.id), ['1', '3', '5']);
  assert.deepEqual(reads.flat().map(tab => tab.id), ['1', '3', '5']);

  tabs.push(...tabs.splice(3, 1));
  const result = await task.apply(preview);
  assert.deepEqual(result.rows.map(row => row.status), ['applied', 'changed', 'applied']);
  assert.deepEqual(writes.flat().map(tab => tab.id), ['1', '5']);
});

test('range boundaries precede color filtering for reports and whole-tab clearing', async () => {
  const {task, tabs, writes} = mock(5);
  tabs[1].color = tabs[3].color = '#FFFF00';
  const options = {scope:'range', fromId:'1', toId:'3', tabColors:['']};
  const scan = await task.scan(options);
  assert.deepEqual(scan.rows.map(tab => tab.id), ['2']);
  assert.match(buildIssueReport(scan).summary, /Từ tab 1-2 đến tab 1-4/);
  await task.clearAll(options);
  assert.deepEqual(writes, [[{id:'2', changes:[], clear:true, whole_sheet:true}]]);
});

test('a range can target one tab and never expands when a boundary is missing or ineligible', async () => {
  const {task, tabs, writes} = mock();
  const preview = await task.scan({scope:'range', fromId:'0', toId:'0'});
  assert.deepEqual(preview.rows.map(row => row.id), ['0']);
  tabs[1].hidden = true;
  tabs[2].name = 'Ghi chú';
  for (const toId of [undefined, 'missing', '1', '2']) {
    const options = {scope:'range', fromId:'0', toId};
    await assert.rejects(task.scan(options), /tab đầu và tab cuối/);
    await assert.rejects(task.clearAll(options), /tab đầu và tab cuối/);
  }
  const next = await task.scan({scope:'range', fromId:'0', toId:'3'});
  tabs.pop();
  await assert.rejects(task.apply(next), /tab đầu và tab cuối/);
  assert.deepEqual(writes, []);
});

test('will not write when a selected tab no longer matches the color filter', async () => {
  const {task,tabs,writes} = mock(1);
  tabs[0].color = '#000000';
  const preview = await task.scan({tabColors:['#000000'],columns:['B']});
  tabs[0].color = '#FFFF00';
  const result = await task.apply(preview);
  assert.equal(result.rows[0].status,'changed');
  assert.equal(writes.length,0);
});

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

test('clear mode finds corrected red cells, removes only selected red and verifies readback', async () => {
  const {task,sheets,api,writes} = mock(1);
  const cells = sheets[0].cells;
  cells.C5.fill = red; // This is a valid date, no longer reported as an error.
  cells.B5.fill = red;
  cells.A7.fill = '#00FF00';
  cells.C6 = {...cells.C6,fill:red,locked:true};
  api.gsheetWriteHighlights = async (_id,batches) => {
    writes.push(batches);
    for (const batch of batches) for (const {r,c} of batch.changes)
      cells[String.fromCharCode(64+c)+r].fill = '';
  };
  const preview = await task.scan({mode:'clear',columns:['A','B','C']});
  assert.deepEqual(preview.rows[0].issues.map(x=>x.address),['B5','C5','C6']);
  assert.equal(preview.rows[0].issues[2].blocked,'locked');
  const result = await task.apply(preview,{selection:new Map([['0',new Set(['C5'])]])});
  assert.equal(result.rows[0].status,'applied');
  assert.deepEqual(writes,[[{id:'0',changes:[{r:5,c:3}],clear:true}]]);
  assert.equal(cells.C5.fill,'');
  assert.equal(cells.B5.fill,red);
  assert.equal(cells.C6.fill,red);
  assert.equal(cells.A7.fill,'#00FF00');
});

test('clear mode refuses a stale selection when a collaborator changes its fill', async () => {
  const {task,sheets,writes} = mock(1);
  sheets[0].cells.C5.fill = red;
  const preview = await task.scan({mode:'clear',columns:['C']});
  sheets[0].cells.C5.fill = '#00FF00';
  const result = await task.apply(preview,{selection:new Map([['0',new Set(['C5'])]])});
  assert.equal(result.rows[0].status,'changed');
  assert.equal(writes.length,0);
});

test('Google Sheets highlights both folios unless only blank cells are selected', async () => {
  for (const onlyBlank of [false,true]) {
    const {task,sheets,writes} = mock(1);
    const {cells} = sheets[0];
    cells.F6 = cell('');
    const preview = await task.scan({columns:['F']});
    assert.deepEqual(addresses(preview.rows[0]),['F5','F6']);
    const result = await task.apply(preview,{onlyBlank});
    assert.equal(result.rows[0].status,'applied');
    assert.deepEqual(writes,[[{id:'0',changes:onlyBlank ? [{r:6,c:6}] : [{r:5,c:6},{r:6,c:6}]}]]);
    assert.deepEqual(cells.F5,cell('1-2',onlyBlank ? '' : red));
    assert.deepEqual(cells.F6,cell('',red));
    assert.deepEqual(cells.F7,cell('6'));
  }
});

test('a Report tab contains the entire scan before and after a selective fill, keeping the active tab', async () => {
  const {task, api, tabs, book, writes, sheets} = mock(2);
  sheets[0].cells.B5.fill = red;
  const created = [];
  api.gsheetCreateIssueReport = async (spreadsheetId, report) => {
    assert.equal(spreadsheetId, 'test');
    created.push(structuredClone(report));
    const id = String(100 + created.length);
    const name = report.title + (created.length === 1 ? '' : ' (2)');
    tabs.push({id, name});
    return {id, name, info:{spreadsheetId, active:id, sheets:structuredClone(tabs)}};
  };
  await assert.rejects(task.createReport(), /quét lỗi/);
  const preview = await task.scan();
  const first = await task.createReport();
  assert.deepEqual(first, tabs.at(-1));
  assert.equal(writes.length, 0);
  assert.equal((await book.info()).active, '0');
  assert.equal(created[0].rows.length, 6);
  assert.equal(created[0].rows[0].note, 'Đã có nền đỏ');
  const selection = new Map([['1', new Set(['B5'])]]);
  const applied = await task.apply(preview, {selection, onlyBlank:true});
  assert.equal(applied.rows[1].status, 'applied');
  assert.deepEqual(writes, [[{id:'1', changes:[{r:5,c:2}]}]]);
  const second = await task.createReport();
  assert.notEqual(first.id, second.id);
  assert.deepEqual(created[1].rows, created[0].rows);
  assert.equal(created[1].summary, created[0].summary);
  assert.equal((await book.info()).sheets.length, 4);
  assert.equal(book.activeSheetId, '0');
  const stopped = await task.scan({isCancelled:()=>true});
  assert.equal(stopped.cancelled, true);
  await assert.rejects(task.createReport(), /quét lỗi/);
  assert.equal(created.length, 2);
});

test('report creation cannot overlap another write or send the scan to a different spreadsheet', async () => {
  const {task, api, book, tabs} = mock(1);
  const another = createHighlightTask(book, 'google:other', '0');
  let sent = 0, finish;
  api.gsheetCreateIssueReport = async (spreadsheetId, report) => {
    sent++;
    await new Promise(resolve => { finish = resolve; });
    const tab = {id:'99', name:report.title};
    return {...tab, info:{spreadsheetId, sheets:[...tabs, tab]}};
  };
  await another.scan();
  await assert.rejects(another.createReport(), /không thuộc/);
  await task.scan();
  book.failedQueue.push({sheetId:'0', changes:[{r:1,c:1,value:'1'}]});
  await assert.rejects(task.createReport(), /đồng bộ/);
  book.failedQueue = [];
  const first = task.createReport();
  assert.equal(book.getSyncState().pending, 1);
  await assert.rejects(task.createReport(), /đồng bộ/);
  assert.equal(sent, 1);
  finish();
  await first;
  assert.equal(book.getSyncState().pending, 0);
});

test('a rejected report keeps the scan and an unverified creation cannot be replayed', async () => {
  const {task, book, api, tabs} = mock(1);
  await task.scan();
  let calls = 0;
  api.gsheetCreateIssueReport = async (spreadsheetId, report) => {
    if (++calls === 1) throw Error('PERMISSION: Không thể tạo tab.');
    return {id:'99', name:report.title, info:{spreadsheetId, sheets:tabs}};
  };
  await assert.rejects(task.createReport(), /PERMISSION/);
  assert.equal(book.getSyncState().metadataUncertain, false);
  await assert.rejects(task.createReport(), /Chưa xác minh/);
  assert.equal(book.getSyncState().metadataUncertain, true);
  assert.equal(book.getSyncState().pending, 0);
  await assert.rejects(task.createReport(), /tải lại/);
  assert.equal(calls, 2);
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

test('quick scan reads just the active Google Sheets grid once and never writes during preview', async () => {
  const {book,reads,writes} = mock(24);
  const task = createHighlightTask(book,'google:test',()=>'17');
  const preview = await task.scan({scope:'current',columns:['A','B','C','F'],detailed:false,mode:'check'});
  assert.deepEqual(reads.map(group=>group.map(tab=>tab.id)), [['17']]);
  assert.deepEqual(preview.rows.map(row=>row.id), ['17']);
  assert.deepEqual(writes, []);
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


test('whole-tab background clearing batches 20 tabs and stops after an uncertain write', async () => {
  const tabs = Array.from({length:45}, (_, i) => ({id:String(i + 1),name:`${i + 1}-1`,color:'#FF0000'}));
  tabs.push({id:'46',name:'46-1',color:'#00FF00'}, {id:'47',name:'Report',color:'#FF0000'});
  const writes = [];
  const book = {liveSync:true, withCatalogBatch:fn => fn({tabs, writeHighlights:async batches => {
    writes.push(batches); if (batches[0].id === '21') throw Error('NETWORK: lost');
  }})};
  const task = createHighlightTask(book, 'book', () => '47');
  const result = await task.clearAll({scope:'all',tabColors:['#FF0000']});
  assert.deepEqual(writes.map(batch => batch.length), [20,20]);
  assert.deepEqual(writes[0][0], {id:'1',changes:[],clear:true,whole_sheet:true});
  assert.equal(result.rows.filter(row => row.status === 'applied').length, 20);
  assert.equal(result.rows.filter(row => row.status === 'unknown').length, 20);
  writes.length = 0;
  await task.clearAll({scope:'current',tabColors:['#FF0000']});
  assert.equal(writes[0][0].id, '47');
});

test('whole-tab background clearing sends a final partial batch and honours cancellation', async () => {
  const tabs = Array.from({length:45}, (_, i) => ({id:String(i + 1), name:`${i + 1}-1`}));
  const writes = [];
  const book = {liveSync:true, withCatalogBatch:fn => fn({tabs, writeHighlights:async batch => writes.push(batch)})};
  const task = createHighlightTask(book, 'book', () => '1');
  const result = await task.clearAll();
  assert.deepEqual(writes.map(batch => batch.length), [20,20,5]);
  assert.equal(result.rows.length, 45);
  writes.length = 0;
  const stopped = await task.clearAll({isCancelled:() => writes.length > 0});
  assert.deepEqual(writes.map(batch => batch.length), [20]);
  assert.equal(stopped.rows.length, 20);
});

test('read-only Google Sheets can be reviewed and refreshed without offering writes', async () => {
  const {task,book,writes} = mock(1);
  book.meta.readOnly = true;
  const report = await task.scan({detailed:true});
  assert.equal(report.readOnly, true);
  const next = await task.refresh(report, ['0']);
  assert.ok(next.rows[0].issues.some(i => i.blocked === 'locked'));
  assert.ok(next.rows[0].issues.every(i => ['locked','review'].includes(i.blocked)));
  assert.deepEqual(next.rows[0].changes, []);
  await assert.rejects(task.apply(next), /chỉ đọc/);
  await assert.rejects(task.createReport(), /chỉ đọc/);
  assert.deepEqual(writes, []);
});

test('detailed Google checks keep the same columns when rereading and verifying a selective fill', async () => {
  const {task,reads,writes,sheets} = mock(1);
  sheets[0].cells.A3 = cell('Năm: 2024');
  const report = await task.scan({detailed:true,columns:['B','C','G']});
  const next = await task.refresh(report, ['0']);
  assert.ok(next.rows[0].issues.some(i => i.address === 'G5' && i.suggestion));
  const result = await task.apply(next, {selection:new Map([['0',new Set(['B5'])]])});
  assert.equal(result.rows[0].status, 'applied');
  assert.deepEqual(writes, [[{id:'0',changes:[{r:5,c:2}]}]]);
  assert.ok(reads.length >= 4);
  assert.ok(reads.flat().every(tab => tab.detailed));
});

test('Google Sheets highlights and clears column H in Tư pháp hộ tịch while Văn bản đi leaves H untouched', async () => {
  const {task,sheets,api,writes} = mock(1);
  const {cells} = sheets[0];
  cells.H5 = cell('1, 2, 3, GSK, Tờ khai');
  cells.H6 = cell('');
  cells.H7 = cell('1, 1');
  const preview = await task.scan({docType:'tu_phap_ho_tich', columns:['H']});
  assert.deepEqual(addresses(preview.rows[0]), ['H6','H7']);
  assert.match(buildIssueReport(preview).summary, /Tư pháp hộ tịch.*Cột H/);
  assert.equal(buildIssueReport(preview).rows[0].column, 'Hồ sơ kèm theo');
  const applied = await task.apply(preview);
  assert.equal(applied.rows[0].status, 'applied');
  assert.deepEqual(writes, [[{id:'0', changes:[{r:6,c:8},{r:7,c:8}]}]]);
  assert.equal(cells.H6.fill, red);
  assert.equal(cells.H7.fill, red);
  api.gsheetWriteHighlights = async (_id, batches) => {
    writes.push(batches);
    for (const batch of batches) for (const {r,c} of batch.changes)
      cells[String.fromCharCode(64+c)+r].fill = '';
  };
  const vbdClear = await task.scan({mode:'clear', docType:'van_ban_di'});
  assert.equal(vbdClear.rows[0].issues.length, 0);
  const civilClear = await task.scan({mode:'clear', docType:'tu_phap_ho_tich'});
  assert.deepEqual(civilClear.rows[0].issues.map(i => i.address), ['H6','H7']);
  const cleared = await task.apply(civilClear);
  assert.equal(cleared.rows[0].status, 'applied');
  assert.equal(cells.H6.fill, '');
  assert.equal(cells.H7.fill, '');
});

test('a failed refresh blocks a stale Report until each affected sheet has been reread', async () => {
  const {task,api,tabs,sheets} = mock(2);
  const read = api.gsheetReadHighlights;
  const preview = await task.scan();
  api.gsheetReadHighlights = async () => { throw Error('Mất kết nối'); };
  await assert.rejects(task.refresh(preview, ['0']), /Mất kết nối/);
  await assert.rejects(task.createReport(), /kiểm tra lại/);
  api.gsheetReadHighlights = read;
  const other = await task.refresh(preview, ['1']);
  await assert.rejects(task.createReport(), /kiểm tra lại/);
  sheets[0].cells.B5 = cell('1/QĐ');
  await task.refresh(other, ['0']);
  api.gsheetCreateIssueReport = async (spreadsheetId, report) => {
    assert.equal(report.rows.length, 5);
    const tab = {id:'100',name:report.title};
    return {...tab,info:{spreadsheetId,active:tab.id,sheets:[...tabs,tab]}};
  };
  assert.equal((await task.createReport()).id, '100');
});
