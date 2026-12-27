import test from 'node:test';
import assert from 'node:assert/strict';
import { planSerials, createSerialTask } from '../src/lib/serial-numbers.js';
import { GoogleSheetClient } from '../src/lib/gsheet-client.js';

const cell = value => ({raw:String(value), text:String(value), numeric:typeof value === 'number'});
function example(index = 0) {
  return {
    id:String(index), name:'1-' + (index + 1), signature:'B:H-' + index, merges:[],
    cells:{
      A4:cell('STT'), B4:cell('Tên'), A5:cell('1'), B5:cell('Bìa'),
      A6:cell(2), D6:cell('Tên hồ sơ'), A7:cell(5), B7:cell('giữ nguyên'),
      A8:cell(4), F8:cell('Giấy tờ'), A9:cell(3), H9:cell(0),
      A10:cell(75), C10:cell('   '), I10:cell('ngoài vùng'), H11:{text:'',raw:'=""'}
    }
  };
}
const statuses = report => report.rows.map(row => row.status);
const key = 'google:demo';

function fixture(count = 1) {
  const sheets = Array.from({length:count}, (_, i) => example(i));
  const tabs = sheets.map(({id,name}) => ({id,name}));
  const reads = [], writes = [], saved = new Map();
  const storage = {
    async load(k) { return structuredClone(saved.get(k)); },
    async save(k, data) { saved.set(k, structuredClone(data)); }
  };
  const source = {
    liveSync:true, tabs,
    async readSerials(input) {
      reads.push(input);
      return input.map(({id}) => structuredClone(sheets[Number(id)])).reverse();
    },
    async writeSerials(batches, restore) {
      assert.ok(saved.get(key), 'a verified backup must exist before posting');
      writes.push({batches,restore});
      for (const {id,changes} of batches) {
        const sheet = sheets[Number(id)];
        for (const {r,c,value} of changes) {
          assert.equal(c,1);
          assert.ok(r >= 5 && r <= 9);
          if (value == null) delete sheet.cells['A'+r];
          else sheet.cells['A'+r] = cell(value);
        }
      }
    }
  };
  const book = {liveSync:true, withCatalogBatch:fn => fn(source)};
  return {sheets, tabs, reads, writes, saved, storage, source, task:createSerialTask(book,key,storage)};
}

test('1 2 5 4 3 only changes A7 and A9, stops at the last displayed B:H and resets per tab', async () => {
  const {task, sheets, reads, writes, saved} = fixture(3);
  sheets[1].cells.A5 = cell(6);
  const original = structuredClone(sheets);
  const preview = await task.scan();
  assert.deepEqual(sheets, original);
  assert.equal(writes.length, 0);
  assert.equal(saved.size, 0);
  assert.equal(preview.rows[0].lastRow, 9);
  assert.deepEqual(preview.rows[0].changes, [
    {r:7,c:1,before:5,value:3}, {r:9,c:1,before:3,value:5}
  ]);
  assert.equal(preview.rows[1].changes[0].value, 1);
  const result = await task.apply(preview);
  assert.deepEqual(statuses(result), ['applied','applied','applied']);
  assert.equal(reads.length, 3);
  assert.equal(writes.length, 1);
  assert.deepEqual(writes[0].batches[0], {id:'0',changes:[{r:7,c:1,value:3},{r:9,c:1,value:5}]});
  for (const {cells} of original) { cells.A7=cell(3); cells.A9=cell(5); }
  original[1].cells.A5=cell(1);
  assert.deepEqual(sheets, original);
  assert.doesNotMatch(JSON.stringify(saved.get(key)), /Bìa|giữ nguyên|Giấy tờ/);
  assert.deepEqual(statuses(await task.scan()), ['correct','correct','correct']);
  await assert.rejects(task.apply(preview), /quét lại/);
});

test('guards against headers, dates, formulas, labels, locked and merged cells, empty or truncated tabs', async () => {
  const sheet = example();
  for (const patch of [{protected:true}, {truncated:true}, {name:'Danh mục'}, {merges:[{c1:1,r1:4,r2:5}]}]) {
    assert.equal((await planSerials({...sheet,...patch})).status,'skipped');
  }
  for (const a of [cell('Ghi chú'),cell(2.3), {...cell(2),formula:true}, {...cell(2),locked:true},
      {...cell(45000),text:'15/03/2023'}]) {
    const plan = await planSerials({...sheet,cells:{...sheet.cells,A6:a}});
    assert.equal(plan.status,'skipped');
    assert.match(plan.reason,/A6/);
  }
  assert.equal((await planSerials({...sheet,cells:{A5:cell(1),C5:cell(' '),D4:cell('Title')}})).status,'empty');
  const {task, tabs, reads} = fixture(2);
  tabs[1].name = 'Tổng hợp';
  assert.deepEqual(statuses(await task.scan()), ['ready','skipped']);
  assert.deepEqual(reads[0].map(t=>t.id), ['0']);
});

test('interior blanks are included by default and can be left untouched, including when restoring', async () => {
  const {task, sheets:[sheet], writes} = fixture();
  delete sheet.cells.B7;
  sheet.cells.A7=cell(91);
  delete sheet.cells.A6;
  sheet.cells.A9=cell(' 008 ');
  const original = structuredClone(sheet);
  const standard = await task.scan();
  assert.equal(standard.rows[0].blankCount, 1);
  assert.equal(standard.rows[0].changes.find(c => c.r===7).value,3);
  const skip = await task.scan({skipBlanks:true});
  assert.deepEqual(skip.rows[0].changes.map(c=>[c.r,c.value]),[[6,2],[8,3],[9,4]]);
  await task.apply(skip);
  assert.equal(sheet.cells.A7.raw,'91');
  const inverse = await task.restorePreview();
  assert.equal(inverse.skipBlanks,true);
  assert.equal((await task.apply(inverse)).rows[0].status,'applied');
  assert.deepEqual(writes[1].batches[0].changes.map(c => c.value), [null,4,' 008 ']);
  assert.deepEqual(sheet,original);
  assert.deepEqual(statuses(await task.restorePreview()), ['correct']);
});

test('fresh identity, record and STT checks exclude changed tabs and ignore tampered preview payloads', async () => {
  const {task, sheets, tabs, writes} = fixture(5);
  const plan = await task.scan();
  sheets[0].signature = 'changed B:H';
  sheets[1].cells.A5 = cell(6);
  tabs[2].name = '8-9';
  tabs.splice(3,1);
  plan.rows[4].changes[0].c = 2;
  plan.rows[4].changes[0].value = 100;
  const result = await task.apply(plan);
  assert.deepEqual(statuses(result), ['changed','changed','changed','changed','applied']);
  assert.deepEqual(writes[0].batches, [{id:'4',changes:[{r:7,c:1,value:3},{r:9,c:1,value:5}]}]);
  sheets[4].signature = 'reordered';
  assert.deepEqual(statuses(await task.restorePreview()), ['changed']);
});

test('a stale or corrupted backup cannot be used to restore', async () => {
  const {task, saved, writes} = fixture();
  await assert.rejects(task.restorePreview(), /Chưa có/);
  await task.apply(await task.scan());
  const inverse = await task.restorePreview();
  saved.get(key).createdAt = 'other-run';
  await assert.rejects(task.apply(inverse), /sao lưu đã thay đổi/);
  saved.get(key).rows[0].changes[0].before = 62;
  assert.deepEqual(statuses(await task.restorePreview()), ['changed']);
  assert.equal(writes.length, 1);
});

test('storage failure prevents writes, stop or a permission denial preserves the previous backup', async () => {
  for (const mode of ['error','stop','denied']) {
    const {task, storage, saved, source, writes} = fixture();
    const prior = {key,rows:[],createdAt:'previous'};
    saved.set(key,prior);
    let stop = false;
    const save = storage.save;
    storage.save = async (...args) => {
      if (mode === 'error') throw Error('disk full');
      await save(...args);
      if (mode === 'stop') stop = true;
    };
    if (mode === 'denied') source.writeSerials = async () => { throw Error('PERMISSION: locked'); };
    const result = await task.apply(await task.scan(),{isCancelled:()=>stop});
    assert.deepEqual(statuses(result),[mode==='stop'?'cancelled':'error']);
    assert.equal(writes.length,0);
    assert.deepEqual(saved.get(key),prior);
  }
});

test('lost response is verified once without retry, unresolved writes stop subsequent groups', async () => {
  for (const changed of [false,true]) {
    const {task, source, sheets, writes} = fixture(21);
    const send = source.writeSerials;
    source.writeSerials = async (...args) => {
      await send(...args);
      if (changed) sheets[0].cells.A5 = cell(99);
      throw Error('OUTCOME_UNKNOWN: connection lost');
    };
    const result = await task.apply(await task.scan());
    assert.equal(writes.length,changed?1:2);
    assert.equal(writes[0].batches.length,20);
    assert.equal(result.rows[0].status,changed?'unknown':'applied');
    assert.equal(result.rows[20].status,changed?'cancelled':'applied');
    const inverse = await task.restorePreview();
    assert.equal(inverse.rows.length,changed?20:21);
    assert.equal(inverse.rows[0].status,changed?'changed':'ready');
  }
});

test('stop between groups keeps completed groups reversible and never writes the rest', async () => {
  const {task, writes, saved} = fixture(41);
  const result = await task.apply(await task.scan(),{isCancelled:()=>writes.length>0});
  assert.equal(result.cancelled, true);
  assert.equal(writes.length, 1);
  assert.equal(saved.get(key).rows.length,20);
  assert.equal(result.rows[19].status,'applied');
  assert.equal(result.rows[20].status,'cancelled');
  assert.deepEqual(statuses(await task.restorePreview()),Array(20).fill('ready'));
});

test('quota failures stop the scan and overlapping requests cannot publish a second preview', async () => {
  const {task, source} = fixture(61);
  let reads = 0;
  source.readSerials = async () => { reads++; throw Error('RATE_LIMIT: quota'); };
  const scan = task.scan();
  await assert.rejects(task.scan(), /Đang xử lý/);
  await assert.rejects(scan, /quota/);
  assert.equal(reads, 1);
});

function clientFixture() {
  const mock = fixture(3);
  const meta = {spreadsheetId:'demo',active:'0',sheets:mock.tabs,readOnly:false};
  const api = {
    gsheetOpen:async () => structuredClone(meta),
    gsheetReadSerials:async (id,tabs) => {
      assert.equal(id,'demo');
      return mock.source.readSerials(tabs);
    },
    gsheetWriteSerials:async (id,batches,restore) => {
      assert.equal(id,'demo');
      assert.equal(client.structureBusy,true);
      assert.equal(await client.pollSmart(),false);
      return mock.source.writeSerials(batches,restore);
    },
    gsheetReadSheet:async (id,tabId) => structuredClone(mock.sheets[Number(tabId)])
  };
  const client = new GoogleSheetClient(api);
  client.meta = structuredClone(meta);
  client.activeSheetId = '0';
  for (const sheet of mock.sheets) client.sheets.set(sheet.id,structuredClone(sheet));
  const task = createSerialTask(client,key,mock.storage);
  return {...mock,task,client,api,meta};
}

test('the live client blocks stale metadata, drafts and overlapping operations before any write', async () => {
  const {client,task,meta,writes} = clientFixture();
  for (const flag of ['activeEdits','structureBusy','_retryPromise','metadataUncertain','closed']) {
    client[flag] = true;
    await assert.rejects(task.scan());
    client[flag] = false;
  }
  client.failedQueue = [{changes:[{r:7,c:1}]}];
  await assert.rejects(task.scan(), /đồng bộ/);
  client.failedQueue = [];
  const report = await task.scan();
  meta.spreadsheetId = 'another-file';
  await assert.rejects(task.apply(report), /tải lại/);
  meta.spreadsheetId = 'demo';
  meta.readOnly = true;
  await assert.rejects(task.scan(), /chỉ đọc/);
  assert.equal(writes.length,0);
  assert.equal(client.structureBusy,false);
});

test('the live client refreshes the active tab, expires inactive caches and keeps unrelated undo history', async () => {
  const {client,task,sheets} = clientFixture();
  client.undos = [{sheetId:'1'},{sheetId:'2'}];
  client.redos = [{sheetId:'0'}];
  const plan = await task.scan();
  assert.equal(client.sheets.size,3);
  assert.equal(client.undos.length,2);
  sheets[2].signature='changed';
  assert.deepEqual(statuses(await task.apply(plan)), ['applied','applied','changed']);
  assert.equal(client.sheets.get('0').cells.A7.raw,'3');
  assert.equal(client.sheets.has('1'),false);
  assert.equal((await client.sheet('1')).cells.A7.raw,'3');
  assert.deepEqual(client.undos,[{sheetId:'2'}]);
  assert.deepEqual(client.redos,[]);
  assert.equal(client.structureBusy,false);
  assert.equal(client.syncState.status,'synced');
  await task.apply(await task.restorePreview());
  assert.equal(client.sheets.get('0').cells.A7.raw,'5');
  assert.equal((await client.sheet('1')).cells.A7.raw,'5');
});

test('a failed active tab refresh blocks subsequent edits instead of reusing stale data', async () => {
  const {client,task,api} = clientFixture();
  api.gsheetReadSheet = async () => {throw Error('NETWORK: offline');};
  const result = await task.apply(await task.scan());
  assert.match(result.message,/F5/);
  assert.equal(client.syncState.metadataUncertain,true);
  assert.equal(client.sheets.has('0'),false);
  assert.equal(client.structureBusy,false);
  await assert.rejects(task.scan(),/tải lại/);
});

test('large live scans pack 40 eligible tabs per request, run remaining batches in parallel and preserve order', async () => {
  const {task, source, sheets, tabs, reads} = fixture(130);
  // Insert 10 non-digit tabs scattered through the list; they must not fragment 40-tab read batches.
  for (let i = 0; i < 10; i++) {
    tabs.splice(i * 10, 0, {id:`skip-${i}`, name:`Ghi chú ${i}`});
  }
  let inFlight = 0, maxInFlight = 0;
  source.readSerials = async input => {
    reads.push(input.map(t => t.id));
    inFlight++;
    maxInFlight = Math.max(maxInFlight, inFlight);
    // Delay earlier parallel batches longer than later ones to verify output ordering.
    const delay = reads.length === 2 ? 30 : reads.length === 3 ? 15 : 5;
    await new Promise(r => setTimeout(r, delay));
    inFlight--;
    return input.map(({id}) => structuredClone(sheets[Number(id)]));
  };
  const report = await task.scan();
  // 130 eligible tabs -> 40 + 40 + 40 + 10 = 4 batches total (batch 1 probes alone, batches 2..4 run concurrently).
  assert.deepEqual(reads.map(batch => batch.length), [40, 40, 40, 10]);
  assert.ok(maxInFlight >= 2, `expected concurrent reads after warm-up, saw maxInFlight=${maxInFlight}`);
  assert.equal(report.rows.length, 140);
  assert.deepEqual(report.rows.map(r => r.id), tabs.map(t => t.id));
  assert.equal(report.rows.filter(r => r.status === 'skipped').length, 10);
  assert.equal(report.rows.filter(r => r.status === 'ready').length, 130);
});

test('replan recalculates skipBlanks from cached snapshots with zero extra reads and still applies safely', async () => {
  const {task, sheets:[sheet], reads, writes} = fixture(1);
  delete sheet.cells.B7;
  sheet.cells.A7 = cell(91);
  delete sheet.cells.A6;
  const first = await task.scan({skipBlanks:false});
  assert.equal(reads.length, 1);
  assert.equal(first.rows[0].changes.find(c => c.r === 7).value, 3);

  const replanned = await task.replan({skipBlanks:true});
  assert.equal(reads.length, 1, 'replan must not perform any network read');
  assert.equal(replanned.skipBlanks, true);
  assert.deepEqual(replanned.rows[0].changes.map(c => [c.r, c.value]), [[6, 2], [8, 3], [9, 4]]);

  const applied = await task.apply(replanned);
  assert.deepEqual(statuses(applied), ['applied']);
  assert.equal(writes.length, 1);
  assert.equal(sheet.cells.A7.raw, '91');
  const inverse = await task.restorePreview();
  assert.equal(inverse.skipBlanks, true);
});

test('serial scan supports current, range, tabs and tabColors scopes', async () => {
  const {sheets, tabs, reads, storage, source} = fixture(6);
  tabs[0].color = '#000000';
  tabs[1].color = '#000000';
  tabs[2].color = '#FFFF00';
  tabs[3].color = '';
  tabs[4].color = '#FFFF00';
  tabs[5].color = '#FF0000';
  const book = {liveSync:true, withCatalogBatch:fn => fn(source)};
  let active = '3';
  const task = createSerialTask(book, key, storage, () => active);

  const current = await task.scan({scope:'current'});
  assert.deepEqual(current.rows.map(r => r.id), ['3']);
  assert.deepEqual(reads.at(-1).map(t => t.id), ['3']);

  const rangeYellow = await task.scan({scope:'range', fromId:'1', toId:'4', tabColors:['#FFFF00']});
  assert.deepEqual(rangeYellow.rows.map(r => r.id), ['2', '4']);
  assert.deepEqual(reads.at(-1).map(t => t.id), ['2', '4']);
  assert.equal(rangeYellow.fromName, '1-2');
  assert.equal(rangeYellow.toName, '1-5');

  const uncolored = await task.scan({scope:'all', tabColors:['']});
  assert.deepEqual(uncolored.rows.map(r => r.id), ['3']);

  const picked = await task.scan({scope:'tabs', tabIds:['0', '5']});
  assert.deepEqual(picked.rows.map(r => r.id), ['0', '5']);
  const applied = await task.apply(picked);
  assert.deepEqual(statuses(applied), ['applied', 'applied']);
  assert.equal(sheets[0].cells.A7.raw, '3');
  assert.equal(sheets[5].cells.A7.raw, '3');
  assert.equal(sheets[1].cells.A7.raw, '5');
});
