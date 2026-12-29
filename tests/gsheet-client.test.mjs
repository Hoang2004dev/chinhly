import test from 'node:test';
import assert from 'node:assert/strict';
import { createTabOrderBackups } from '../src/lib/tab-order-backups.js';
import {
  MAX_RECENT, filterRecentSheets, formatOpenedAt, loadRecentSheets, parseGoogleSheetUrl, rememberRecentSheet, removeRecentSheet, saveRecentSheets, togglePinnedSheet
} from '../src/lib/gsheet-url.js';
import { GoogleSheetClient } from '../src/lib/gsheet-client.js';

function memoryStorage() {
  const map = new Map();
  return {
    getItem: k => (map.has(k) ? map.get(k) : null),
    setItem: (k, v) => map.set(k, String(v)),
    removeItem: k => map.delete(k),
  };
}

function makeFakeApi(overrides = {}) {
  const calls = { open: [], read: [], update: [] };
  const sheetData = {
    '10': {
      id: '10',
      name: "Hồ sơ '2026'",
      maxRow: 20,
      maxCol: 8,
      cells: {
        A1: { raw: 'Mã', text: 'Mã', style: { bold: true } },
        B2: { raw: '100', text: '100', style: {} },
      },
      widths: { 1: 120 },
      heights: { 1: 24 },
      merges: [],
      protected: false,
      color: '#FF0000',
      truncated: false,
    },
  };
  return {
    calls,
    sheetData,
    async gsheetOpen(url) {
      calls.open.push(url);
      return {
        spreadsheetId: '1AbC_dEf-1234567890',
        name: 'Mục lục 2026',
        active: '10',
        readOnly: false,
        structLocked: true,
        liveSync: true,
        sheets: [{ id: '10', name: "Hồ sơ '2026'", color: '#FF0000' }],
      };
    },
    async gsheetReadSheet(spreadsheetId, sheetId, sheetTitle) {
      calls.read.push({ spreadsheetId, sheetId, sheetTitle });
      return structuredClone(sheetData[sheetId]);
    },
    async gsheetUpdateCells(spreadsheetId, sheetTitle, changes) {
      calls.update.push({ spreadsheetId, sheetTitle, changes });
      const out = {};
      for (const ch of changes) {
        const key = String.fromCharCode(64 + ch.c) + ch.r;
        const clean = ch.value.startsWith("'") ? ch.value.slice(1) : ch.value;
        out[key] = { raw: clean, text: ch.value === '=1+2' ? '3' : clean };
      }
      return out;
    },
    ...overrides,
  };
}

function sortFixture() {
  const writes = [];
  const remote = {
    spreadsheetId: 'catalog', active: '10',
    sheets: [
      {id:'10', name:'2-4', color:'#000000'},
      {id:'0', name:'HSKT', color:''},
      {id:'12', name:'3', color:''},
      {id:'14', name:'1-2', color:'#FF0000'}
    ]
  };
  const api = makeFakeApi({
    async gsheetOpen() { return structuredClone(remote); },
    async gsheetSortTabs(id, expected, orderedIds) {
      writes.push({id, expected, orderedIds});
      if (!expected.every((t, i) => t.name === remote.sheets[i].name && t.id === remote.sheets[i].id))
        throw 'STALE_TABS: Danh sách tab đã thay đổi.';
      remote.sheets = orderedIds.map(id => remote.sheets.find(t => t.id === id));
      remote.active = remote.sheets[0].id;
      return structuredClone(remote);
    }
  });
  return {api, client:new GoogleSheetClient(api, {pollMs:0}), remote, writes};
}

test('tab sorting previews live metadata, submits once and retains the active grid and cell history', async () => {
  const {client, api, remote, writes} = sortFixture();
  await client.open('catalog');
  const grid = await client.sheet('10');
  await client.edit('10', [{r:2, c:2, value:'456'}]);
  remote.sheets[3].name = '1-1_2';
  const expected = remote.sheets.map(({id, name}) => ({id, name}));
  const report = await client.previewTabSort();
  assert.equal(report.before[3].name, '1-1_2');
  assert.equal(writes.length, 0);
  remote.sheets[0].color = '#00AA00';
  assert.equal(await client.applyTabSort(report), 3);
  assert.deepEqual(writes, [{id:'catalog', expected, orderedIds:['0','14','12','10']}]);
  const info = await client.info();
  assert.deepEqual(info.sheets, remote.sheets);
  assert.equal(info.active, '10');
  assert.equal(info.canUndo, true);
  assert.equal(await client.sheet('10'), grid);
  assert.equal(grid.color, '#00AA00');
  assert.equal(grid.cells.B2.raw, '456');
  assert.equal(client.getSyncState().status, 'synced');
  assert.equal(await client.applyTabSort(await client.previewTabSort()), 0);
  assert.equal(writes.length, 1);
  assert.equal(api.calls.update.length, 1);
  assert.equal(api.calls.read.length, 1);
});

test('tab sorting refuses another workbook, modified plans and pending edits without submitting', async () => {
  const {client, writes, api} = sortFixture();
  await client.open('catalog');
  const report = await client.previewTabSort();
  await assert.rejects(client.applyTabSort({...report, spreadsheetId:'other'}), /bảng đang mở/);
  await assert.rejects(client.applyTabSort({...report, after:report.before}), /không còn khớp/);
  client.failedQueue.push({sheetId:'10', changes:[{r:1, c:1, value:'1'}]});
  await assert.rejects(client.previewTabSort(), /đồng bộ/);
  await assert.rejects(client.applyTabSort(report), /đồng bộ/);
  assert.equal(writes.length, 0);
  assert.equal(api.calls.update.length, 0);
});

test('the order before a sort is saved, can be restored and survives a new client', async () => {
  const storage = memoryStorage();
  const {client, api, remote} = sortFixture();
  client.tabOrderBackups = createTabOrderBackups(() => storage);
  const ids = () => remote.sheets.map(t => t.id);
  const original = ids();
  await client.open('catalog');
  assert.equal(client.tabSortBackupAt(), null);
  await assert.rejects(client.previewTabRestore(), /Chưa có thứ tự cũ/);
  // Lỗi chắc chắn chưa ghi thì không để lại bản lưu sai.
  const stale = await client.previewTabSort();
  remote.sheets[1].name = 'DM';
  await assert.rejects(client.applyTabSort(stale), /đã thay đổi/);
  assert.equal(client.tabSortBackupAt(), null);

  await client.applyTabSort(await client.previewTabSort());
  const sorted = ids();
  assert.notDeepEqual(sorted, original);
  const reopened = new GoogleSheetClient(api, {pollMs: 0, tabOrderBackups: createTabOrderBackups(() => storage)});
  await reopened.open('catalog');
  const report = await reopened.previewTabRestore();
  assert.equal(report.restoreAt, client.tabSortBackupAt());
  await assert.rejects(reopened.applyTabSort({...report, restoreAt: 1}), /không còn khớp/);
  await reopened.applyTabSort(report);
  assert.deepEqual(ids(), original);
  // Khôi phục cũng hoàn tác được.
  await reopened.applyTabSort(await reopened.previewTabRestore());
  assert.deepEqual(ids(), sorted);
});

test('a stale tab preview requires a fresh review without retrying or locking editing', async () => {
  const {client, remote, writes} = sortFixture();
  await client.open('catalog');
  const report = await client.previewTabSort();
  remote.sheets[1].name = 'DM';
  await assert.rejects(client.applyTabSort(report), /Danh sách tab đã thay đổi/);
  assert.equal(client.getSyncState().metadataUncertain, false);
  assert.equal(writes.length, 1);
  const reviewed = await client.previewTabSort();
  assert.equal(reviewed.after[0].name, 'DM');
  await client.applyTabSort(reviewed);
  assert.equal(writes.length, 2);
});

test('wrong or unverified sort results block further writes until reload', async () => {
  for (const result of ['mismatch', 'unknown']) {
    const {client, remote, api} = sortFixture();
    await client.open('catalog');
    const report = await client.previewTabSort();
    let submitted = 0;
    api.gsheetSortTabs = async () => {
      submitted++;
      if (result === 'mismatch') return remote;
      throw 'OUTCOME_UNKNOWN: Chưa xác minh kết quả.';
    };
    await assert.rejects(client.applyTabSort(report), /Chưa xác minh/);
    assert.equal(client.getSyncState().metadataUncertain, true);
    assert.equal(client.getSyncState().pending, 0);
    await assert.rejects(client.applyTabSort(report), /tải lại/);
    assert.equal(submitted, 1);
    await client.reload();
    assert.equal(client.getSyncState().metadataUncertain, false);
  }
});

test('parseGoogleSheetUrl parses full URLs with gid, query params, raw IDs and rejects invalid links', () => {
  assert.deepEqual(
    parseGoogleSheetUrl('https://docs.google.com/spreadsheets/d/1AbC_dEf-1234567890/edit#gid=98765'),
    { spreadsheetId: '1AbC_dEf-1234567890', gid: '98765' }
  );
  assert.deepEqual(
    parseGoogleSheetUrl('https://docs.google.com/spreadsheets/d/1AbC_dEf-1234567890/edit?usp=sharing&gid=42'),
    { spreadsheetId: '1AbC_dEf-1234567890', gid: '42' }
  );
  assert.deepEqual(
    parseGoogleSheetUrl('1AbC_dEf-1234567890'),
    { spreadsheetId: '1AbC_dEf-1234567890', gid: null }
  );
  assert.throws(() => parseGoogleSheetUrl('https://example.com/test'));
  assert.throws(() => parseGoogleSheetUrl('   '));
});

test('rememberRecentSheet deduplicates by spreadsheetId, orders newest first and keeps every sheet', () => {
  const storage = memoryStorage();
  for (let i = 1; i <= 6; i++) {
    rememberRecentSheet(storage, {
      spreadsheetId: '1AbC_dEf-123456789' + i,
      name: 'Sheet ' + i,
      url: 'https://docs.google.com/spreadsheets/d/1AbC_dEf-123456789' + i + '/edit',
    });
  }
  const list = rememberRecentSheet(storage, {
    spreadsheetId: '1AbC_dEf-1234567893',
    name: 'Sheet 3 Updated',
    url: 'https://docs.google.com/spreadsheets/d/1AbC_dEf-1234567893/edit',
  });
  assert.equal(list.length, 6);
  assert.equal(list[0].spreadsheetId, '1AbC_dEf-1234567893');
  assert.equal(list[0].name, 'Sheet 3 Updated');
  assert.equal(loadRecentSheets(storage).length, 6);
});

test('recent sheets can be pinned, removed, restored and searched without accents', () => {
  const storage = memoryStorage();
  const id = i => '1AbC_dEf-' + String(i).padStart(10, '0');
  const entry = (i, name) => ({ spreadsheetId: id(i), name, url: 'https://docs.google.com/spreadsheets/d/' + id(i) + '/edit' });
  rememberRecentSheet(storage, entry(1, 'Mục lục Đất đai 2008'));
  rememberRecentSheet(storage, entry(2, 'Hộ tịch'));
  assert.equal(togglePinnedSheet(storage, id(1)).find(x => x.spreadsheetId === id(1)).pinned, true);
  // Mở lại bảng đã ghim không làm mất ghim.
  assert.equal(rememberRecentSheet(storage, entry(1, 'Mục lục Đất đai 2008'))[0].pinned, true);
  const before = loadRecentSheets(storage);
  assert.deepEqual(filterRecentSheets(before, ' dat  MUC ').map(x => x.spreadsheetId), [id(1)]);
  assert.equal(filterRecentSheets(before, '').length, 2);
  assert.equal(filterRecentSheets(before, 'không có').length, 0);
  assert.deepEqual(removeRecentSheet(storage, id(1)).map(x => x.spreadsheetId), [id(2)]);
  saveRecentSheets(storage, before);
  assert.deepEqual(loadRecentSheets(storage), before);
  // Đầy danh sách: bảng cũ chưa ghim bị bỏ trước, bảng ghim luôn còn.
  const many = Array.from({ length: MAX_RECENT + 5 }, (_, i) => entry(i + 10, 'S' + i));
  const kept = saveRecentSheets(storage, [...many, { ...entry(1, 'Ghim'), pinned: true }]);
  assert.equal(kept.length, MAX_RECENT);
  assert.equal(kept.at(-1).name, 'Ghim');
});

test('opened time reads as today, yesterday or a full date', () => {
  const now = new Date(2026, 0, 1, 9, 0).getTime();
  assert.equal(formatOpenedAt(new Date(2026, 0, 1, 8, 5).getTime(), now), 'Hôm nay 08:05');
  assert.equal(formatOpenedAt(new Date(2025, 11, 31, 23, 59).getTime(), now), 'Hôm qua 23:59');
  assert.equal(formatOpenedAt(new Date(2025, 11, 30, 7, 0).getTime(), now), '30/12/2025 07:00');
  assert.equal(formatOpenedAt(undefined, now), '');
});

test('optimistic edit pushes only edited cells, applies formatted response and marks synced', async () => {
  const api = makeFakeApi();
  const states = [];
  const client = new GoogleSheetClient(api, { pollMs: 0, onSyncState: s => states.push(s) });
  await client.open('https://docs.google.com/spreadsheets/d/1AbC_dEf-1234567890/edit');
  await client.sheet('10');

  const res = await client.edit('10', [{ r: 2, c: 2, value: '=1+2' }]);
  assert.equal(api.calls.update.length, 1);
  assert.deepEqual(api.calls.update[0].changes, [{ r: 2, c: 2, value: '=1+2' }]);
  assert.equal(res.cells.B2.raw, '=1+2');
  assert.equal(res.cells.B2.text, '3');
  assert.equal(client.getSyncState().status, 'synced');
  assert.equal(client.getSyncState().pending, 0);
  assert.ok(states.some(s => s.status === 'syncing'));
  client.close();
});

test('polling merges remote changes and deletions while skipping editing cell and in-flight writes', async () => {
  let resolveWrite;
  const api = makeFakeApi({
    gsheetUpdateCells() {
      return new Promise(r => {
        resolveWrite = () => r({ B2: { raw: 'LocalPending', text: 'LocalPending' } });
      });
    },
  });
  const remotePatches = [];
  const client = new GoogleSheetClient(api, {
    pollMs: 0,
    getEditingCell: () => ({ sheetId: '10', address: 'A1' }),
    onRemoteUpdate: (sheetId, patch) => remotePatches.push({ sheetId, patch }),
  });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  api.sheetData['10'].cells = {
    A1: { raw: 'TypingRemoteShouldSkip', text: 'TypingRemoteShouldSkip' },
    B2: { raw: 'InFlightRemoteShouldSkip', text: 'InFlightRemoteShouldSkip' },
    C3: { raw: 'FromColleague', text: 'FromColleague' },
  };
  const writePromise = client.edit('10', [{ r: 2, c: 2, value: 'LocalPending' }]);
  await client.pollNow();

  assert.equal(remotePatches.length, 1);
  assert.equal(remotePatches[0].patch.C3.text, 'FromColleague');
  assert.equal(remotePatches[0].patch.A1, undefined);
  assert.equal(remotePatches[0].patch.B2, undefined);

  resolveWrite();
  await writePromise;
  const sheet = await client.sheet('10');
  assert.equal(sheet.cells.A1.raw, 'Mã');
  assert.equal(sheet.cells.B2.raw, 'LocalPending');
  assert.equal(sheet.cells.C3.raw, 'FromColleague');
  client.close();
});

test('network failure queues retryable edit; permission 403 reverts local cell immediately', async () => {
  let failNet = true;
  const api = makeFakeApi({
    async gsheetUpdateCells(spreadsheetId, sheetTitle, changes) {
      if (changes[0].value === 'LOCKED') {
        throw Error('PERMISSION: Ô đang bị bảo vệ.');
      }
      if (failNet) {
        throw Error('NETWORK: Mất kết nối mạng.');
      }
      return { B2: { raw: changes[0].value, text: changes[0].value } };
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  await assert.rejects(() => client.edit('10', [{ r: 2, c: 2, value: 'LOCKED' }]), /PERMISSION/);
  assert.equal((await client.sheet('10')).cells.B2.raw, '100');

  await client.edit('10', [{ r: 2, c: 2, value: 'OfflineDraft' }]);
  assert.equal(client.getSyncState().status, 'error');
  assert.equal(client.getSyncState().pending, 1);
  assert.equal((await client.sheet('10')).cells.B2.raw, 'OfflineDraft');

  failNet = false;
  await client.retryFailed();
  assert.equal(client.getSyncState().status, 'synced');
  assert.equal(client.getSyncState().pending, 0);
  client.close();
});

test('manual save joins an automatic retry and a newer edit cannot evict another queued cell', async () => {
  const sent = [];
  let release;
  const api = makeFakeApi({
    async gsheetUpdateCells(_id, _title, [change]) {
      sent.push(change.value);
      if (sent.length <= 2) throw Error('NETWORK: offline');
      if (sent.length === 3) await new Promise(resolve => { release = resolve; });
      const key = change.c === 1 ? 'A1' : 'B1';
      return { [key]: { raw: change.value, text: change.value } };
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('book');
  const sheet = await client.sheet('10');
  const edit = (c, value) => client.edit('10', [{ r: 1, c, value }]);
  await edit(1, 'A');
  await edit(2, 'B');
  const auto = client._autoRetryFailed();
  const save = client.retryFailed();
  const newer = edit(1, 'A2');
  await Promise.resolve();
  assert.deepEqual(sent, ['A', 'B', 'A']);
  assert.ok(client.getSyncState().pending > 0);
  release();
  await Promise.all([auto, save, newer]);
  assert.deepEqual(sent, ['A', 'B', 'A', 'B', 'A2']);
  assert.equal(sheet.cells.A1.raw, 'A2');
  assert.equal(sheet.cells.B1.raw, 'B');
  assert.equal(client.getSyncState().pending, 0);
  client.close();
});

test('a write in progress stays dirty even if a retry is requested before the server replies', async () => {
  let finish;
  const api = makeFakeApi({
    gsheetUpdateCells() { return new Promise(resolve => { finish = resolve; }); },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('book');
  await client.sheet('10');
  const write = client.edit('10', [{ r: 1, c: 1, value: 'queued' }]);
  await assert.rejects(client.retryFailed(), /đang được cập nhật/);
  assert.equal(client.getSyncState().pending, 1);
  assert.equal(client.getSyncState().status, 'syncing');
  assert.equal(await client.pollSmart(), false);
  assert.equal(api.calls.read.length, 1);
  finish({});
  await write;
  assert.equal(client.getSyncState().pending, 0);
  client.close();
});

test('offline changes to the same cell send only the newest value on retry', async () => {
  const api = makeFakeApi();
  const send = api.gsheetUpdateCells;
  api.gsheetUpdateCells = async () => { throw Error('NETWORK: offline'); };
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('book');
  await client.edit('10', [{r:1, c:1, value:'a'}, {r:2, c:2, value:'b'}]);
  await client.edit('10', [{r:1, c:1, value:'new'}]);
  assert.equal(client.getSyncState().pending, 2);
  api.gsheetUpdateCells = send;
  await client.retryFailed();
  assert.deepEqual(api.calls.update.flatMap(x => x.changes.map(ch => ch.value)), ['b', 'new']);
  client.close();
});

test('starting an edit during a background read defers that revision until the next poll', async () => {
  let editing = false, finish;
  const api = makeFakeApi({ async gsheetCheckRevision() { return 'rev1'; } });
  const client = new GoogleSheetClient(api, { pollMs: 0, shouldDeferPoll: () => editing });
  await client.open('book');
  const sheet = await client.sheet('10');
  const read = api.gsheetReadSheet;
  api.sheetData['10'].cells.A1.text = 'from server';
  api.gsheetReadSheet = () => new Promise(resolve => { finish = resolve; });
  const poll = client.pollSmart();
  await Promise.resolve();
  editing = true;
  finish(structuredClone(api.sheetData['10']));
  assert.equal(await poll, false);
  assert.equal(sheet.cells.A1.text, 'Mã');
  api.gsheetReadSheet = read;
  editing = false;
  assert.equal(await client.pollSmart(), true);
  assert.equal(sheet.cells.A1.text, 'from server');
  client.close();
});

test('poll reads formatting, blank styled cells and dimensions even when no values changed', async () => {
  const api = makeFakeApi();
  const events = [];
  const client = new GoogleSheetClient(api, {
    pollMs: 0,
    onRemoteUpdate: (id, patch, sheet) => events.push({ id, patch, sheet }),
  });
  await client.open('book');
  await client.sheet('10');
  const server = api.sheetData['10'];
  const borders = { bottom: { style: 'SOLID', color: '#000000' } };
  server.cells.A1 = { ...server.cells.A1, style: { bold: true, wrapMode: 'wrap', borders }, enteredFormat: { wrapMode: 'wrap' } };
  server.cells.C5 = { raw: '', text: '', formula: false, style: { fill: '#123456' } };
  server.heights[1] = 76;
  server.pixelHeights = { 1: 76 };
  server.defaultStyle = { font: 'Times New Roman', size: 15 };
  assert.equal(await client.pollNow(), true);
  assert.deepEqual(Object.keys(events[0].patch).sort(), ['A1', 'C5']);
  assert.deepEqual(events[0].sheet.cells.A1.style.borders, borders);
  assert.deepEqual(events[0].sheet.defaultStyle, server.defaultStyle);
  assert.equal(events[0].sheet.heights[1], 76);
  assert.equal(events[0].sheet.pixelHeights[1], 76);
  assert.equal(api.calls.read.length, 2); // initial snapshot, followed by one full-grid poll

  server.cells.A1.style = { borders, wrapMode: 'wrap', bold: true };
  assert.equal(await client.pollNow(), false);
  assert.equal(events.length, 1);
  server.widths[1] = 245;
  assert.equal(await client.pollNow(), true);
  assert.deepEqual(events[1].patch, {});
  assert.equal(events[1].sheet.widths[1], 245);
  delete server.cells.C5;
  await client.pollNow();
  assert.equal(events[2].patch.C5, null);
  assert.equal((await client.sheet('10')).cells.C5, undefined);
  client.close();
});

test('remote structural changes preserve an editor draft and retire history at old coordinates', async () => {
  const api = makeFakeApi();
  let editing = null;
  let lastState;
  const client = new GoogleSheetClient(api, {
    pollMs: 0,
    getEditingCell: () => editing,
    onRemoteUpdate: (_id, _patch, _sheet, state) => { lastState = state; },
  });
  await client.open('book');
  await client.edit('10', [{ r: 2, c: 2, value: 'changed' }]);
  assert.equal((await client.info()).canUndo, true);
  const server = api.sheetData['10'];
  server.maxRow = 19;
  server.merges = [{ r1: 1, c1: 1, r2: 1, c2: 4 }];
  editing = { sheetId: '10', address: 'B2' };
  assert.equal(await client.pollNow(), false);
  assert.deepEqual((await client.sheet('10')).merges, []);
  assert.equal((await client.sheet('10')).cells.B2.raw, 'changed');
  editing = null;
  assert.equal(await client.pollNow(), true);
  assert.equal((await client.sheet('10')).maxRow, 19);
  assert.deepEqual((await client.sheet('10')).merges, server.merges);
  assert.equal(lastState.canUndo, false);
  assert.equal(lastState.canRedo, false);
  client.close();
});

test('undo and redo push reversed values and round-trip overlay literal strings', async () => {
  const api = makeFakeApi();
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  await client.edit('10', [{ r: 2, c: 2, value: "'=not-a-formula" }]);
  assert.equal((await client.sheet('10')).cells.B2.raw, '=not-a-formula');
  assert.equal((await client.info()).canUndo, true);

  await client.undo();
  assert.equal((await client.sheet('10')).cells.B2.raw, '100');
  assert.equal((await client.info()).canRedo, true);

  await client.redo();
  assert.equal((await client.sheet('10')).cells.B2.raw, '=not-a-formula');
  client.close();
});

test('undo keeps text that looks like a date as text', async () => {
  const api = makeFakeApi();
  api.sheetData['10'].cells.C2 = { raw: '1-2', text: '1-2', formula: false, textValue: true, style: {} };
  for (const writeDebounceMs of [0, 5]) {
    const client = new GoogleSheetClient(api, { pollMs: 0, writeDebounceMs });
    await client.open('1AbC_dEf-1234567890');
    await client.edit('10', [{ r: 2, c: 3, value: 'x' }]);
    assert.equal((await client.sheet('10')).cells.C2.textValue, undefined);
    await client.undo();
    await client.flushWrites();
    assert.equal(api.calls.update.at(-1).changes[0].value, "'1-2");
    assert.equal((await client.sheet('10')).cells.C2.raw, '1-2');
    client.close();
  }
});

test('an edit made while a failed write is retried still wins, and no queued write is lost', async () => {
  const api = makeFakeApi();
  const send = api.gsheetUpdateCells, server = {};
  let calls = 0, release;
  const gate = new Promise(resolve => { release = resolve; });
  api.gsheetUpdateCells = async function (book, title, changes) {
    calls++;
    if (calls <= 2) throw Error('NETWORK: down');
    if (calls === 3) await gate;
    for (const ch of changes) server[ch.r] = ch.value;
    return send.call(this, book, title, changes);
  };
  const client = new GoogleSheetClient(api, { pollMs: 0, writeDebounceMs: 5 });
  await client.open('1AbC_dEf-1234567890');
  await client.edit('10', [{ r: 2, c: 2, value: 'old' }]);
  await client.flushWrites();
  await client.edit('10', [{ r: 3, c: 2, value: 'other' }]);
  await client.flushWrites();
  assert.equal(client.failedQueue.length, 2);

  const retries = [client.retryFailed(), client.retryFailed()];
  while (calls < 3) await new Promise(resolve => setTimeout(resolve, 1));
  await client.edit('10', [{ r: 2, c: 2, value: 'NEW' }]);
  await new Promise(resolve => setTimeout(resolve, 20)); // let the debounce timer fire during the retry
  release();
  await Promise.all(retries);
  await client.flushWrites();

  assert.deepEqual(server, { 2: 'NEW', 3: 'other' });
  assert.equal((await client.sheet('10')).cells.B2.raw, 'NEW');
  assert.equal(client.failedQueue.length, 0);
  assert.equal(client.getSyncState().status, 'synced');
  client.close();
});

test('formatting an empty cell preserves contents and can be undone back to inherited formatting', async () => {
  const operations = [];
  const api = makeFakeApi({
    async gsheetGridUpdate(spreadsheetId, sheetId, batch) {
      assert.equal(spreadsheetId, '1AbC_dEf-1234567890');
      assert.equal(sheetId, '10');
      operations.push(batch);
      const [op] = batch;
      const cells = this.sheetData[sheetId].cells;
      if (op.format.bold === true) {
        cells.A2 = { raw: '', text: '', formula: false, style: { bold: true }, enteredFormat: { bold: true } };
      } else {
        delete cells.A2;
      }
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.edit('10', [{ r: 2, c: 1, format: { bold: true } }]);
  assert.equal((await client.sheet('10')).cells.A2.style.bold, true);
  await client.undo();
  assert.equal((await client.sheet('10')).cells.A2, undefined);
  await client.redo();
  assert.equal((await client.sheet('10')).cells.A2.style.bold, true);
  assert.deepEqual(operations.map(batch => batch[0].format.bold), [true, null, true]);
  for (const batch of operations) {
    assert.equal(batch.length, 1);
    assert.equal(batch[0].kind, 'format');
    assert.deepEqual(batch[0].range, { r1: 2, c1: 1, r2: 2, c2: 1 });
  }
  assert.equal(api.calls.update.length, 0);
  assert.equal((await client.sheet('10')).cells.A1.raw, 'Mã');
  client.close();
});

test('grid commands use the selected tab, reflect readback and invalidate stale cell addresses', async () => {
  const operations = [];
  const api = makeFakeApi({
    async gsheetGridUpdate(_book, sheetId, batch) {
      assert.equal(sheetId, '10');
      operations.push(...batch);
      const sheet = this.sheetData[sheetId];
      for (const op of batch) {
        if (op.kind === 'resize') sheet.widths[op.start] = op.pixels;
        if (op.kind === 'autofit') sheet.heights[op.start] = 44;
        if (op.kind === 'merge') sheet.merges.push(op.range);
        if (op.kind === 'unmerge') sheet.merges = [];
        if (op.kind === 'insert') sheet.gridRows = ++sheet.maxRow;
        if (op.kind === 'delete') sheet.gridCols = --sheet.maxCol;
      }
    },
  });
  Object.assign(api.sheetData['10'], { gridRows: 20, gridCols: 8 });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  const region = { r1: 4, c1: 2, r2: 4, c2: 3 };

  await client.layout('10', { cols: { 2: 150 } });
  assert.equal((await client.sheet('10')).widths[2], 150);
  await client.layout('10', { autoRows: [3] });
  assert.equal((await client.sheet('10')).heights[3], 44);
  await client.merge('10', region, 'merge');
  assert.deepEqual((await client.sheet('10')).merges, [region]);
  await client.merge('10', { ...region, c2: 2 }, 'unmerge');
  assert.deepEqual((await client.sheet('10')).merges, []);
  assert.deepEqual(operations.slice(2, 4).map(op => op.range), [region, region]);

  await client.edit('10', [{ r: 2, c: 2, value: 'mới' }]);
  await client.rows('10', { action: 'insert', start: 2, count: 1, templateRow: 2 });
  assert.equal((await client.info()).canUndo, false);
  assert.equal((await client.sheet('10')).maxRow, 21);
  await client.cols('10', { action: 'delete', start: 3, count: 1 });
  assert.equal((await client.sheet('10')).maxCol, 7);
  assert.deepEqual(operations.map(op => op.kind), ['resize', 'autofit', 'merge', 'unmerge', 'insert', 'delete']);
  assert.deepEqual(operations.filter(op => op.axis).map(op => [op.axis, op.start, op.count]), [
    ['cols', 2, 1], ['rows', 3, 1], ['rows', 2, 1], ['cols', 3, 1],
  ]);
  client.close();
});

test('denied grid changes preserve the cell and an ambiguous insertion requires reloading', async () => {
  let writes = 0;
  const api = makeFakeApi({
    async gsheetGridUpdate() {
      writes++;
      if (writes === 1) throw Error('PERMISSION: Vùng đang được bảo vệ.');
      throw Error('OUTCOME_UNKNOWN: Mất kết nối sau khi gửi.');
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await assert.rejects(client.edit('10', [{ r: 2, c: 2, format: { italic: true } }]), /bảo vệ/);
  assert.equal((await client.sheet('10')).cells.B2.raw, '100');
  assert.equal((await client.sheet('10')).cells.B2.style.italic, undefined);
  assert.equal(client.getSyncState().metadataUncertain, false);
  const insert = () => client.rows('10', { action: 'insert', start: 3, count: 1, templateRow: 3 });
  await assert.rejects(insert());
  assert.equal(client.getSyncState().metadataUncertain, true);
  await assert.rejects(insert());
  assert.equal(writes, 2);
  await client.reload();
  assert.equal(client.getSyncState().metadataUncertain, false);
  client.close();
});

test('sheet actions update metadata, active sheet, caches and call the service with each action', async () => {
  let remote = [
    { id: '10', name: 'A', color: '' },
    { id: '20', name: 'B', color: '' },
  ];
  const actions = [];
  const api = makeFakeApi({
    async gsheetOpen() {
      return { spreadsheetId: 'book', name: 'Book', active: '10', sheets: structuredClone(remote) };
    },
    async gsheetReadSheet(_book, id, title) {
      return { id, name: title, maxRow: 1, maxCol: 1, cells: {}, merges: [] };
    },
    async gsheetSheetAction(spreadsheetId, id, action, value, targetSheetId) {
      actions.push({ spreadsheetId, id, action, value, targetSheetId });
      const at = remote.findIndex(s => s.id === id);
      if (action === 'rename') remote[at].name = value;
      if (action === 'color') remote[at].color = value || '';
      if (action === 'move') remote.splice(value, 0, remote.splice(at, 1)[0]);
      if (action === 'delete') remote.splice(at, 1);
      if (action === 'clone') { remote.splice(at + 1, 0, { ...remote[at], id: '30', name: value }); return { newSheetId: '30' }; }
      return { newSheetId: null };
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('book');
  await client.sheet('10');
  await client.sheetAction('10', 'rename', 'New');
  assert.equal((await client.sheet('10')).name, 'New');
  await client.sheetAction('20', 'color', '#00FF00');
  await client.sheetAction('20', 'move', 0);
  assert.deepEqual((await client.info()).sheets.map(s => s.id), ['20', '10']);
  await client.sheetAction('20', 'clone', 'Copy');
  assert.equal((await client.info()).active, '30');
  assert.equal((await client.sheet('30')).name, 'Copy');
  await client.sheetAction('10', 'delete', 'A');
  assert.deepEqual((await client.info()).sheets.map(s => [s.id, s.name, s.color]), [
    ['20', 'B', '#00FF00'], ['30', 'Copy', '#00FF00'],
  ]);
  assert.equal((await client.info()).active, '30');
  assert.deepEqual(actions.map(a => a.action), ['rename', 'color', 'move', 'clone', 'delete']);
  assert.equal(actions.find(a => a.action === 'move').targetSheetId, '10');
  assert.ok(actions.every(a => a.spreadsheetId === 'book'));
  client.close();
});

test('sheet actions wait for all pending cell changes and ignore stale poll responses', async () => {
  let finishPoll;
  let finishWrite;
  let called = 0;
  const api = makeFakeApi({
    gsheetUpdateCells() { return new Promise(resolve => { finishWrite = resolve; }); },
    async gsheetSheetAction() { called++; return { newSheetId: null }; },
    async gsheetOpen() { return { spreadsheetId: 'book', name: 'Book', active: '10', sheets: [{id:'10',name:'A',color:''}, {id:'20',name:'B',color:''}] }; },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('book');
  await client.sheet('10');
  api.gsheetReadSheet = () => new Promise(resolve => { finishPoll = resolve; });
  const poll = client.pollNow();
  const edit = client.edit('10', [{ r: 2, c: 2, value: 'edited' }]);
  await assert.rejects(() => client.sheetAction('10', 'rename', 'New'), /chưa đồng bộ/);
  assert.equal(called, 0);
  await Promise.resolve();
  finishWrite({ B2: {raw:'edited', text:'edited'} });
  await edit;
  await client.sheetAction('10', 'rename', 'New');
  finishPoll({ B2: {raw:'stale', text:'stale'} });
  assert.equal(await poll, false);
  assert.equal(client.getSyncState().status, 'synced');
  assert.equal(called, 1);
  client.close();
});

test('successful sheet action is not repeated when metadata refresh fails', async () => {
  let opens = 0, actions = 0;
  const api = makeFakeApi({
    async gsheetOpen() {
      if (++opens === 2) throw Error('offline');
      return { spreadsheetId:'book', name:'Book', active:'10', sheets:[{id:'10', name:'A', color:''}] };
    },
    async gsheetSheetAction() { actions++; return { newSheetId:'20' }; },
  });
  const client = new GoogleSheetClient(api, { pollMs:0 });
  await client.open('book');
  await client.sheetAction('10', 'clone', 'Copy');
  assert.equal(actions, 1);
  assert.equal((await client.info()).active, '20');
  assert.deepEqual((await client.info()).sheets.map(s => s.name), ['A','Copy']);
  assert.match(client.getSyncState().error, /Đã thực hiện thao tác/);
  assert.match(client.getSyncState().error, /offline/);
  assert.equal(client.getSyncState().metadataUncertain, true);
  await assert.rejects(() => client.edit('10', [{ r: 1, c: 1, value: 'blocked' }]), /tải lại/);
  await assert.rejects(() => client.sheetAction('10', 'rename', 'Blocked'), /tải lại/);
  await assert.rejects(() => client.retryFailed(), /tải lại/);
  await client.reload();
  assert.equal(client.getSyncState().metadataUncertain, false);
  client.close();
});

test('unknown sheet action outcome blocks edits until a successful reload', async () => {
  const api = makeFakeApi({ async gsheetSheetAction() { throw Error('OUTCOME_UNKNOWN: timeout'); } });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('book');
  await assert.rejects(() => client.sheetAction('10', 'rename', 'New'), /kiểm tra trước khi thử lại/);
  assert.equal(client.getSyncState().metadataUncertain, true);
  await assert.rejects(() => client.edit('10', [{ r: 1, c: 1, value: 'blocked' }]), /tải lại/);
  await client.reload();
  assert.equal(client.getSyncState().metadataUncertain, false);
  await client.edit('10', [{ r: 2, c: 2, value: 'safe' }]);
  client.close();
});

test('reload and sheet actions do not discard edits queued after a network error', async () => {
  const api = makeFakeApi({ async gsheetUpdateCells() { throw Error('offline'); } });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('book');
  await client.edit('10', [{ r: 2, c: 2, value: 'pending' }]);
  await assert.rejects(() => client.reload(), /chưa đồng bộ/);
  await assert.rejects(() => client.sheetAction('10', 'rename', 'New'), /chưa đồng bộ/);
  assert.equal(client.getSyncState().pending, 1);
  assert.equal((await client.sheet('10')).cells.B2.raw, 'pending');
  client.close();
});

test('multi-account Google Sheets URL (/u/0/d/...) parses spreadsheetId and gid', () => {
  assert.deepEqual(
    parseGoogleSheetUrl('https://docs.google.com/spreadsheets/u/0/d/1AbC_dEf-1234567890/edit?gid=1#gid=99'),
    { spreadsheetId: '1AbC_dEf-1234567890', gid: '99' }
  );
});

test('stale poll response never overwrites a cell edited after the poll started', async () => {
  let resolvePoll;
  const api = makeFakeApi();
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  api.gsheetReadSheet = () => new Promise(resolve => { resolvePoll = resolve; });
  const pollPromise = client.pollNow();
  await client.edit('10', [{ r: 2, c: 2, value: 'NewValue' }]);
  resolvePoll(structuredClone(api.sheetData['10']));
  await pollPromise;

  assert.equal((await client.sheet('10')).cells.B2.raw, 'NewValue');
  client.close();
});

test('reading another sheet for Find does not hijack activeSheetId polling; poll expands grid bounds', async () => {
  const api = makeFakeApi({
    async gsheetOpen() {
      return {
        spreadsheetId: '1AbC_dEf-1234567890',
        name: 'Book',
        active: '10',
        readOnly: false,
        structLocked: true,
        liveSync: true,
        sheets: [
          { id: '10', name: 'Tab1', color: '' },
          { id: '20', name: 'Tab2', color: '' },
        ],
      };
    },
  });
  api.sheetData['20'] = { ...api.sheetData['10'], id: '20', name: 'Tab2' };
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  client.setActiveSheet('10');
  await client.sheet('10');
  await client.sheet('20'); // Simulates Find Across All Sheets reading Tab2

  api.sheetData['10'].maxRow = 25;
  api.sheetData['10'].cells.H25 = { raw: 'Expanded', text: 'Expanded', formula: false };
  await client.pollNow();
  assert.deepEqual(api.calls.read.map(call => call.sheetId), ['10', '20', '10']);
  const tab1 = await client.sheet('10');
  assert.equal(tab1.cells.H25.text, 'Expanded');
  assert.ok(tab1.maxRow >= 25 && tab1.maxCol >= 8);
  client.close();
});

test('formula flag is set on formulas and false on overlay literal strings', async () => {
  const api = makeFakeApi();
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  await client.edit('10', [{ r: 2, c: 2, value: '=1+2' }]);
  assert.equal((await client.sheet('10')).cells.B2.formula, true);

  await client.edit('10', [{ r: 2, c: 2, value: "'=not-formula" }]);
  assert.equal((await client.sheet('10')).cells.B2.formula, false);
  client.close();
});

test('newer succeeded edit supersedes older failedQueue entry; poll error with 0 pending is not dirty; 403 in retryFailed drops job', async () => {
  let mode = 'netfail';
  const api = makeFakeApi({
    async gsheetUpdateCells(sid, title, changes) {
      if (mode === 'netfail') throw Error('NETWORK: offline');
      if (mode === 'permfail') throw Error('PERMISSION: revoked');
      const out = {};
      for (const ch of changes) {
        const k = String.fromCharCode(64 + ch.c) + ch.r;
        out[k] = { raw: ch.value, text: ch.value, formula: false };
      }
      return out;
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  // Read-only poll failure with 0 pending should NOT mark dirty
  api.gsheetReadSheet = async () => { throw Error('NETWORK: poll offline'); };
  await client.pollNow();
  // Transient poll failures stay quiet until they repeat 3 times in a row.
  assert.equal(client.getSyncState().status, 'synced');
  await client.pollNow();
  await client.pollNow();
  assert.equal(client.getSyncState().status, 'error');
  assert.equal((await client.info()).dirty, false);

  // Edit 1 on B2 fails into failedQueue
  await client.edit('10', [{ r: 2, c: 2, value: 'OldFailed' }]);
  assert.equal(client.getSyncState().pending, 1);

  // Edit 2 on B2 succeeds -> should supersede OldFailed in failedQueue
  mode = 'ok';
  await client.edit('10', [{ r: 2, c: 2, value: 'NewSuccess' }]);
  assert.equal(client.getSyncState().pending, 0);
  assert.equal(client.getSyncState().status, 'synced');

  // Queue another edit that fails with network, then retry fails with 403 PERMISSION -> job dropped
  mode = 'netfail';
  await client.edit('10', [{ r: 3, c: 2, value: 'WillBeRevoked' }]);
  assert.equal(client.getSyncState().pending, 1);
  mode = 'permfail';
  await assert.rejects(() => client.retryFailed(), /PERMISSION/);
  assert.equal(client.getSyncState().pending, 0);
  client.close();
});

test('polling syncs remote tab colors across all sheets via gsheetOpen without losing multi-tab list', async () => {
  const remoteTabs = [
    { id: '10', name: "Hồ sơ '2026'", color: '#FF0000' },
    { id: '20', name: 'Hồ sơ 02', color: '' },
    { id: '30', name: 'Hồ sơ 03', color: '' },
  ];
  const api = makeFakeApi({
    async gsheetOpen() {
      return {
        spreadsheetId: '1AbC_dEf-1234567890',
        name: 'Mục lục 2026',
        active: '10',
        readOnly: false,
        structLocked: false,
        liveSync: true,
        sheets: remoteTabs.map(t => ({ ...t })),
      };
    },
  });
  const updates = [];
  const client = new GoogleSheetClient(api, {
    pollMs: 0,
    tabPollEvery: 2,
    onRemoteUpdate: (sheetId, patch, sheet, _state, remoteSheets) => {
      updates.push({ sheetId, patch, sheet, remoteSheets });
    },
  });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  // First poll: active sheet unchanged, does not drop multi-tab list.
  assert.equal(await client.pollNow(), false);
  assert.equal((await client.info()).sheets.length, 3);

  // Collaborator colors tab 20 black on Google Sheets while we stay on tab 10.
  remoteTabs[1].color = '#000000';
  assert.equal(await client.pollNow(), true);
  assert.equal(updates.length, 1);
  assert.equal(updates[0].patch, null);
  assert.equal(updates[0].sheet, null);
  assert.equal(updates[0].remoteSheets.length, 3);
  assert.equal(updates[0].remoteSheets[1].color, '#000000');
  assert.equal((await client.info()).sheets[1].color, '#000000');
  assert.equal(await client.pollNow(), false);
  client.close();
});

test('cell notes sync through grid updates, undo/redo, polling, and survive clearing cell text', async () => {
  const ops = [];
  const api = makeFakeApi({
    async gsheetGridUpdate(_book, sheetId, batch) {
      ops.push(...batch);
      const cells = this.sheetData[sheetId].cells;
      for (const op of batch) {
        if (op.kind === 'note') {
          const k = String.fromCharCode(64 + op.range.c1) + op.range.r1;
          const prev = cells[k] || { raw: '', text: '', formula: false, style: {} };
          if (op.note) cells[k] = { ...prev, note: op.note };
          else {
            const copy = { ...prev };
            delete copy.note;
            if (!copy.raw && !copy.text && !Object.keys(copy.style || {}).length) delete cells[k];
            else cells[k] = copy;
          }
        }
      }
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  // Add note on blank cell C4
  await client.note('10', { r: 4, c: 3, note: 'Ô bị khuyết' });
  assert.equal((await client.sheet('10')).cells.C4.note, 'Ô bị khuyết');
  assert.equal(ops[0].kind, 'note');
  assert.equal(ops[0].note, 'Ô bị khuyết');

  // Undo & redo note
  await client.undo();
  assert.equal((await client.sheet('10')).cells.C4?.note, undefined);
  await client.redo();
  assert.equal((await client.sheet('10')).cells.C4.note, 'Ô bị khuyết');

  // Add note on B2 and clear B2's text -> note must survive
  await client.note('10', { r: 2, c: 2, note: 'Đội sau dò lại' });
  api.gsheetUpdateCells = async () => ({ B2: { raw: '', text: '', formula: false } });
  await client.edit('10', [{ r: 2, c: 2, value: '' }]);
  assert.equal((await client.sheet('10')).cells.B2.raw, '');
  assert.equal((await client.sheet('10')).cells.B2.note, 'Đội sau dò lại');

  // Remote collaborator updates note on A1 -> pollNow picks it up
  api.sheetData['10'].cells.A1 = { ...api.sheetData['10'].cells.A1, note: 'Cmt từ đồng nghiệp' };
  assert.equal(await client.pollNow(), true);
  assert.equal((await client.sheet('10')).cells.A1.note, 'Cmt từ đồng nghiệp');
  client.close();
});

test('threaded comments support insert, reply, resolve, reopen, update, delete and survive clearing cell text', async () => {
  const ops = [];
  const api = makeFakeApi({
    async gsheetGridUpdate(_book, sheetId, batch) {
      ops.push(...batch);
      const cells = this.sheetData[sheetId].cells;
      for (const op of batch) {
        if (op.kind === 'insertcomment') {
          const k = String.fromCharCode(64 + op.c) + op.r;
          const prev = cells[k] || { raw: '', text: '', formula: false, style: {} };
          const thread = {
            commentId: 'cmt-' + ops.length,
            anchorId: 'anc-' + ops.length,
            status: 'OPEN',
            headPost: { postId: 'post-' + ops.length, content: op.content, author: { displayName: 'Bot', me: true } },
            replies: [],
          };
          cells[k] = { ...prev, comments: [...(prev.comments || []), thread] };
        } else if (op.kind === 'addcommentreply') {
          for (const cell of Object.values(cells)) {
            const t = cell.comments?.find(c => c.commentId === op.commentId);
            if (!t) continue;
            if (op.action === 'RESOLVE') t.status = 'RESOLVED';
            else if (op.action === 'REOPEN') t.status = 'OPEN';
            t.replies.push({ postId: 'rep-' + ops.length, content: op.content || '', commentAction: op.action || null, author: { displayName: 'Bot', me: true } });
          }
        } else if (op.kind === 'updatecommentpost') {
          for (const cell of Object.values(cells)) {
            const t = cell.comments?.find(c => c.commentId === op.commentId);
            if (!t) continue;
            if (t.headPost.postId === op.postId) t.headPost.content = op.content;
            const r = t.replies.find(rep => rep.postId === op.postId);
            if (r) r.content = op.content;
          }
        } else if (op.kind === 'deletecomment') {
          for (const cell of Object.values(cells)) {
            if (cell.comments) cell.comments = cell.comments.filter(c => c.commentId !== op.commentId);
          }
        }
      }
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  await client.comment('10', { kind: 'insert', r: 3, c: 2, content: '[Lan] Kiểm tra giúp' });
  const cell = (await client.sheet('10')).cells.B3;
  assert.equal(cell.comments.length, 1);
  assert.equal(cell.comments[0].status, 'OPEN');
  assert.equal((await client.info()).canUndo, false);

  const cid = cell.comments[0].commentId;
  const pid = cell.comments[0].headPost.postId;
  await client.comment('10', { kind: 'reply', commentId: cid, content: 'Đang sửa' });
  await client.comment('10', { kind: 'resolve', commentId: cid });
  assert.equal((await client.sheet('10')).cells.B3.comments[0].status, 'RESOLVED');

  await client.comment('10', { kind: 'reopen', commentId: cid });
  assert.equal((await client.sheet('10')).cells.B3.comments[0].status, 'OPEN');

  await client.comment('10', { kind: 'update', commentId: cid, postId: pid, content: 'Đã chỉnh lại câu chữ' });
  assert.equal((await client.sheet('10')).cells.B3.comments[0].headPost.content, 'Đã chỉnh lại câu chữ');

  // Clearing text on B2 with a threaded comment keeps the comment thread.
  await client.comment('10', { kind: 'insert', r: 2, c: 2, content: 'B2 lỗi' });
  api.gsheetUpdateCells = async () => ({ B2: { raw: '', text: '', formula: false } });
  await client.edit('10', [{ r: 2, c: 2, value: '' }]);
  assert.equal((await client.sheet('10')).cells.B2.comments.length, 1);

  await client.comment('10', { kind: 'delete', commentId: cid });
  assert.equal((await client.sheet('10')).cells.B3.comments.length, 0);
  client.close();
});

test('Drive revision gate skips Sheets read when revision is unchanged and syncs immediately when bumped', async () => {
  let revision = '101|2026-12-15T06:00:00Z|revA';
  let revisionChecks = 0;
  let editing = null;
  const remoteTabs = [{ id: '10', name: "Hồ sơ '2026'", color: '#FF0000' }];
  const api = makeFakeApi({
    async gsheetOpen(url) {
      api.calls.open.push(url);
      return {
        spreadsheetId: '1AbC_dEf-1234567890',
        name: 'Mục lục 2026',
        active: '10',
        readOnly: false,
        structLocked: true,
        liveSync: true,
        sheets: remoteTabs.map(s => ({ ...s })),
      };
    },
    async gsheetCheckRevision() {
      revisionChecks++;
      return revision;
    },
  });
  const updates = [];
  const client = new GoogleSheetClient(api, {
    pollMs: 0,
    tabPollEvery: 10,
    getEditingCell: () => editing,
    onRemoteUpdate: (id, patch, sheet, _state, tabs) => updates.push({ id, patch, sheet, tabs }),
  });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');
  assert.equal(api.calls.read.length, 1);

  // First smart poll captures baseline revision and checks sheet once.
  assert.equal(await client.pollSmart(), false);
  assert.equal(revisionChecks, 1);
  assert.equal(api.calls.read.length, 2);

  // Subsequent polls with unchanged revision skip gsheetReadSheet completely.
  assert.equal(await client.pollSmart(), false);
  assert.equal(await client.pollSmart(), false);
  assert.equal(revisionChecks, 3);
  assert.equal(api.calls.read.length, 2);

  // Structural remote edit while local cell is being edited defers without advancing lastRevision.
  revision = '102|2026-12-15T06:00:02Z|revB';
  api.sheetData['10'].cells.C3 = { raw: 'New', text: 'New', style: {} };
  api.sheetData['10'].merges = [{ r1: 1, c1: 1, r2: 1, c2: 2 }];
  remoteTabs[0].color = '#000000';
  editing = { sheetId: '10', address: 'A1' };
  assert.equal(await client.pollSmart(), false);
  assert.equal(api.calls.read.length, 3);

  // Once editing finishes, next poll retries because revision was not marked consumed.
  editing = null;
  assert.equal(await client.pollSmart(), true);
  assert.equal(api.calls.read.length, 4);
  assert.equal(updates.length, 1);
  assert.equal(updates[0].patch.C3.text, 'New');
  assert.equal(updates[0].tabs[0].color, '#000000');

  // Next poll at same revision skips Sheets API again.
  assert.equal(await client.pollSmart(), false);
  assert.equal(api.calls.read.length, 4);
  client.close();
});

test('a Drive timeout falls back to Sheets immediately and resumes gating after a full refresh', async () => {
  let now = 10_000, probes = 0, fastReads = 0;
  const api = makeFakeApi({
    async gsheetCheckRevision() {
      if (++probes === 2) throw 'NETWORK: Hết thời gian chờ đọc dữ liệu từ Google.';
      return 'rev-1';
    },
    async gsheetFastPoll() {
      fastReads++;
      return structuredClone(api.sheetData['10']);
    },
  });
  const client = new GoogleSheetClient(api, { now: () => now, pollMs: 1200, fastPollMs: 1800 });
  await client.open('book');
  client._stopPolling();
  await client.sheet('10');
  await client.pollSmart();
  api.sheetData['10'].cells.A1.text = 'Changed';
  api.sheetData['10'].widths[1] = 200;
  assert.equal(await client.pollSmart(), true);
  assert.equal((await client.sheet('10')).cells.A1.text, 'Changed');
  assert.equal(client.getSyncState().status, 'synced');
  assert.equal(client._nextPollDelay(), 1800);

  now += 29_999;
  await client.pollSmart();
  assert.equal(probes, 2);
  assert.equal(fastReads, 2);
  assert.equal((await client.sheet('10')).widths[1], 120);

  now++;
  const fullRead = api.gsheetReadSheet;
  api.gsheetReadSheet = async () => { throw Error('NETWORK: Sheets offline'); };
  await client.pollSmart();
  api.gsheetReadSheet = fullRead;
  assert.equal(await client.pollSmart(), true);
  assert.equal((await client.sheet('10')).widths[1], 200);
  assert.equal(client._nextPollDelay(), 1200);
  assert.equal(await client.pollSmart(), false);
  assert.equal(probes, 5);
  assert.equal(api.calls.read.length, 3);
  assert.equal(fastReads, 2);
  client.close();
});

test('Sheets failures during Drive downtime remain visible and recover after a successful read', async () => {
  let probes = 0;
  const api = makeFakeApi({
    async gsheetCheckRevision() { probes++; throw Error('NETWORK: Drive offline'); },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0, now: () => 100 });
  await client.open('book');
  await client.sheet('10');
  const fullRead = api.gsheetReadSheet;
  api.gsheetReadSheet = async () => { throw Error('NETWORK: Sheets offline'); };
  await client.pollSmart();
  await client.pollSmart();
  assert.equal(client.getSyncState().status, 'synced');
  await client.pollSmart();
  assert.equal(client.getSyncState().error, 'NETWORK: Sheets offline');
  assert.equal(client.getSyncState().pending, 0);
  api.gsheetReadSheet = fullRead;
  await client.pollSmart();
  assert.equal(client.getSyncState().status, 'synced');
  assert.equal(probes, 1);
  client.close();
});

test('Drive quota and authentication errors do not trigger extra Sheets reads', async () => {
  let error = 'RATE_LIMIT: quota';
  const api = makeFakeApi({ async gsheetCheckRevision() { throw Error(error); } });
  const client = new GoogleSheetClient(api, { pollMs: 1200, now: () => 100 });
  await client.open('book');
  client._stopPolling();
  await client.sheet('10');
  await client.pollSmart();
  assert.ok(client._nextPollDelay() >= 10_000);
  error = 'AUTH: expired';
  await client.pollSmart();
  assert.equal(client.getSyncState().error, error);
  assert.equal(api.calls.read.length, 1);
  client.close();
});

test('an obsolete or blocked Drive probe cannot start a fallback read', async () => {
  for (const block of ['closed', 'activeSheetId', 'structureVersion', 'structureBusy', 'metadataUncertain', 'editing', 'pending']) {
    let rejectProbe, editing = false;
    const api = makeFakeApi({
      gsheetCheckRevision: () => new Promise((_, reject) => { rejectProbe = reject; }),
      async gsheetUpdateCells() { throw Error('NETWORK: write pending'); },
    });
    const client = new GoogleSheetClient(api, { pollMs: 0, shouldDeferPoll: () => editing });
    await client.open('book');
    await client.sheet('10');
    const poll = client.pollSmart();
    if (block === 'editing') editing = true;
    else if (block === 'pending') await client.edit('10', [{ r: 1, c: 1, value: 'draft' }]);
    else if (block === 'activeSheetId') client.activeSheetId = 'other';
    else if (block === 'structureVersion') client.structureVersion++;
    else client[block] = true;
    rejectProbe(Error('NETWORK: Drive offline'));
    assert.equal(await poll, false, block);
    assert.equal(api.calls.read.length, 1, block);
    assert.equal(client._driveRetryAt, 0, block);
    if (block === 'pending') assert.equal(client.getSyncState().error, 'NETWORK: write pending');
    client.close();
  }
});

test('fallback 2-tier fast poll preserves local formatting/dimensions and periodically runs full read', async () => {
  let fastCalls = 0;
  const api = makeFakeApi({
    async gsheetCheckRevision() {
      return null; // Simulate Drive API disabled in GCP project
    },
    async gsheetFastPoll(spreadsheetId, sheetId) {
      fastCalls++;
      const full = api.sheetData[sheetId];
      // Fast poll strips styles, comments, widths, heights, defaultStyle
      const fastCells = {};
      for (const [k, cell] of Object.entries(full.cells)) {
        if (cell.raw || cell.text || cell.note) {
          fastCells[k] = {
            raw: cell.raw,
            text: cell.text,
            formula: !!cell.formula,
            ...(cell.note !== undefined ? { note: cell.note } : {}),
          };
        }
      }
      return {
        id: full.id,
        name: full.name,
        maxRow: full.maxRow,
        maxCol: full.maxCol,
        merges: structuredClone(full.merges),
        color: full.color,
        cells: fastCells,
        widths: {},
        heights: {},
      };
    },
  });
  // Seed rich formatting, blank styled cell, comment and dimension on sheet 10.
  api.sheetData['10'].cells.A1 = {
    raw: 'Mã',
    text: 'Mã',
    formula: false,
    style: { bold: true, fill: '#FFEEAA' },
    enteredFormat: { bold: true },
    comments: [{ commentId: 'c1', anchorId: 'a1', status: 'OPEN', headPost: { postId: 'p1', content: 'Hi' }, replies: [] }],
  };
  api.sheetData['10'].cells.D4 = { raw: '', text: '', formula: false, style: { fill: '#112233' } };

  const client = new GoogleSheetClient(api, { pollMs: 0, fullPollEvery: 3 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');
  assert.equal(api.calls.read.length, 1);

  // Remote edits A1 value and adds C2; clears B2.
  api.sheetData['10'].cells.A1.raw = 'Mã mới';
  api.sheetData['10'].cells.A1.text = 'Mã mới';
  api.sheetData['10'].cells.C2 = { raw: '=1+1', text: '2', formula: true, note: 'Ghi chú' };
  delete api.sheetData['10'].cells.B2;

  // Tick 1: Drive probe returns null -> falls back immediately to gsheetFastPoll in same tick.
  assert.equal(await client.pollSmart(), true);
  assert.equal(fastCalls, 1);
  assert.equal(api.calls.read.length, 1);
  const sheetAfterFast = await client.sheet('10');
  assert.equal(sheetAfterFast.cells.A1.text, 'Mã mới');
  assert.deepEqual(sheetAfterFast.cells.A1.style, { bold: true, fill: '#FFEEAA' });
  assert.equal(sheetAfterFast.cells.A1.comments.length, 1);
  assert.equal(sheetAfterFast.widths[1], 120);
  assert.equal(sheetAfterFast.heights[1], 24);
  assert.equal(sheetAfterFast.cells.D4.style.fill, '#112233');
  assert.equal(sheetAfterFast.cells.C2.note, 'Ghi chú');
  assert.equal(sheetAfterFast.cells.B2, undefined);

  // Tick 2: still fast poll
  assert.equal(await client.pollSmart(), false);
  assert.equal(fastCalls, 2);

  // Tick 3: fullPollEvery === 3 triggers full gsheetReadSheet (picks up style/dimension updates)
  api.sheetData['10'].widths[1] = 260;
  assert.equal(await client.pollSmart(), true);
  assert.equal(fastCalls, 2);
  assert.equal(api.calls.read.length, 2);
  assert.equal((await client.sheet('10')).widths[1], 260);
  client.close();
});

test('adaptive polling relaxes interval when idle and wakes immediately on activity or focus', async () => {
  let fakeNow = 10_000;
  const api = makeFakeApi({
    async gsheetCheckRevision() { return '1'; },
    async gsheetFastPoll() { return structuredClone(api.sheetData['10']); },
  });
  const client = new GoogleSheetClient(api, {
    pollMs: 1200,
    fastPollMs: 1800,
    idlePollMs: 4500,
    idleAfterMs: 60000,
    now: () => fakeNow,
  });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  assert.equal(client._nextPollDelay(), 1200);
  fakeNow += 65_000;
  assert.equal(client._nextPollDelay(), 4500);
  client.notifyActivity();
  assert.equal(client._nextPollDelay(), 1200);

  // When Drive probe is disabled, active cadence uses fastPollMs.
  client._driveAvailable = false;
  assert.equal(client._nextPollDelay(), 1800);

  // onWindowFocus runs an immediate smart poll.
  api.sheetData['10'].cells.E5 = { raw: 'Focused', text: 'Focused', style: {} };
  const updated = await client.onWindowFocus();
  assert.equal(updated, true);
  assert.equal((await client.sheet('10')).cells.E5.text, 'Focused');
  client.close();
});

test('no-op polls keep syncState quiet without emitting redundant UI updates', async () => {
  const emissions = [];
  const api = makeFakeApi({
    async gsheetCheckRevision() { return 'rev-1'; },
  });
  const client = new GoogleSheetClient(api, {
    pollMs: 0,
    onSyncState: s => emissions.push(s),
  });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');
  assert.equal(emissions.length, 1);

  await client.pollSmart();
  await client.pollSmart();
  await client.pollSmart();
  assert.equal(emissions.length, 1);
  assert.ok(client.getSyncState().lastSyncedAt > 0);
  client.close();
});

test('fast fallback and window focus sync web edits even when Drive revision lags', async () => {
  let fakeNow = 10_000;
  let fastCalls = 0;
  const api = makeFakeApi({
    async gsheetCheckRevision() {
      return 'stuck-rev-1';
    },
    async gsheetFastPoll(_spreadsheetId, sheetId) {
      fastCalls++;
      return structuredClone(api.sheetData[sheetId]);
    },
  });
  const updates = [];
  const client = new GoogleSheetClient(api, {
    pollMs: 1200,
    idleAfterMs: 60_000,
    fastFallbackEvery: 2,
    now: () => fakeNow,
    onRemoteUpdate: (_id, patch) => updates.push(patch),
  });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  // Baseline poll consumes initial null -> 'stuck-rev-1' via full read.
  assert.equal(await client.pollSmart(), false);
  assert.equal(api.calls.read.length, 2);
  assert.equal(fastCalls, 0);

  // Web edit happens while Drive revision stays stuck at 'stuck-rev-1'.
  api.sheetData['10'].cells.C4 = { raw: 'Web edit 1', text: 'Web edit 1', style: {} };

  // First unchanged revision tick skips Sheets API; second tick falls back to fast poll and syncs.
  assert.equal(await client.pollSmart(), false);
  assert.equal(fastCalls, 0);
  assert.equal(await client.pollSmart(), true);
  assert.equal(fastCalls, 1);
  assert.equal((await client.sheet('10')).cells.C4.text, 'Web edit 1');
  assert.equal(updates.length, 1);

  // Focusing the window bypasses the revision gate immediately without waiting for another tick.
  api.sheetData['10'].cells.C5 = { raw: 'Web edit 2', text: 'Web edit 2', style: {} };
  assert.equal(await client.onWindowFocus(), true);
  assert.equal(fastCalls, 2);
  assert.equal((await client.sheet('10')).cells.C5.text, 'Web edit 2');

  // When idle, every tick falls back to fast poll even if Drive revision stays stuck.
  fakeNow += 65_000;
  api.sheetData['10'].cells.C6 = { raw: 'Web edit 3', text: 'Web edit 3', style: {} };
  assert.equal(await client.pollSmart(), true);
  assert.equal(fastCalls, 3);
  assert.equal((await client.sheet('10')).cells.C6.text, 'Web edit 3');
  client.close();
});

test('failed writes are re-sent automatically with backoff and rate limits slow polling', async () => {
  let fakeNow = 100_000;
  let mode = 'netfail';
  let attempts = 0;
  const api = makeFakeApi({
    async gsheetUpdateCells(_sid, _title, changes) {
      attempts++;
      if (mode === 'netfail') throw Error('RATE_LIMIT: slow down');
      const out = {};
      for (const ch of changes) out[String.fromCharCode(64 + ch.c) + ch.r] = { raw: ch.value, text: ch.value, formula: false };
      return out;
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 1200, now: () => fakeNow });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');
  client._stopPolling();

  await client.edit('10', [{ r: 4, c: 2, value: 'Queued' }]);
  assert.equal(client.getSyncState().pending, 1);

  // First auto-retry fails and schedules the next attempt later.
  await client._autoRetryFailed();
  assert.equal(attempts, 2);
  await client._autoRetryFailed(); // too early: backoff not elapsed
  assert.equal(attempts, 2);

  mode = 'ok';
  fakeNow += 60_000;
  await client._autoRetryFailed();
  assert.equal(attempts, 3);
  assert.equal(client.getSyncState().pending, 0);
  assert.equal(client.getSyncState().status, 'synced');

  // A rate-limited poll backs the cadence off.
  api.gsheetReadSheet = async () => { throw Error('RATE_LIMIT: slow down'); };
  await client.pollNow();
  assert.ok(client._nextPollDelay() >= 10_000);
  client.close();
});

test('debounced write coalescing resolves edits immediately, batches rapid edits into one request and reconciles formulas', async () => {
  const remotePatches = [];
  const api = makeFakeApi({
    async gsheetUpdateCells(spreadsheetId, sheetTitle, changes) {
      api.calls.update.push({ spreadsheetId, sheetTitle, changes });
      const out = {};
      for (const ch of changes) {
        const key = String.fromCharCode(64 + ch.c) + ch.r;
        const isFormula = ch.value.startsWith('=');
        out[key] = {
          raw: ch.value,
          text: isFormula ? '42' : ch.value,
          formula: isFormula,
        };
      }
      return out;
    },
  });
  const client = new GoogleSheetClient(api, {
    pollMs: 0,
    writeDebounceMs: 40,
    onRemoteUpdate: (id, patch) => remotePatches.push({ id, patch }),
  });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  // Three rapid edits (two on the same cell B2, one formula on C2) return immediately with optimistic values.
  const r1 = await client.edit('10', [{ r: 2, c: 2, value: 'tam-1' }]);
  const r2 = await client.edit('10', [{ r: 2, c: 2, value: 'chot-2' }]);
  const r3 = await client.edit('10', [{ r: 2, c: 3, value: '=40+2' }]);
  assert.equal(r1.cells.B2.text, 'tam-1');
  assert.equal(r2.cells.B2.text, 'chot-2');
  assert.equal(r3.cells.C2.text, '=40+2');
  assert.equal(api.calls.update.length, 0);
  assert.equal(client.getSyncState().status, 'syncing');

  // Flushing sends only ONE coalesced batch with the latest value for B2 and C2.
  await client.flushWrites();
  assert.equal(api.calls.update.length, 1);
  assert.deepEqual(api.calls.update[0].changes, [
    { r: 2, c: 2, value: 'chot-2' },
    { r: 2, c: 3, value: '=40+2' },
  ]);
  assert.equal(client.getSyncState().status, 'synced');
  assert.equal((await client.sheet('10')).cells.C2.text, '42');
  assert.equal(remotePatches.length, 1);
  assert.equal(remotePatches[0].patch.C2.text, '42');

  // Permission error on background flush reverts the optimistic edit via onRemoteUpdate.
  api.gsheetUpdateCells = async () => { throw Error('PERMISSION: protected range'); };
  await client.edit('10', [{ r: 2, c: 2, value: 'forbidden' }]);
  assert.equal((await client.sheet('10')).cells.B2.text, 'forbidden');
  await client.flushWrites();
  assert.equal((await client.sheet('10')).cells.B2.text, 'chot-2');
  assert.equal(client.getSyncState().status, 'error');
  client.close();
});

test('optimistic format, resize and note skip full sheet reload and roll back on error', async () => {
  const remoteUpdates = [];
  let rejectPending = null;
  let holdNext = false;
  const api = makeFakeApi({
    async gsheetGridUpdate(_book, _sheetId, batch) {
      api.calls.grid = (api.calls.grid || 0) + 1;
      if (holdNext) {
        holdNext = false;
        return new Promise((_resolve, reject) => { rejectPending = reject; });
      }
      return batch;
    },
  });
  const client = new GoogleSheetClient(api, {
    pollMs: 0,
    writeDebounceMs: 40,
    onRemoteUpdate: (id, patch, sheet) => remoteUpdates.push({ id, patch, sheet }),
  });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');
  assert.equal(api.calls.read.length, 1);

  // Format, resize and note update local sheet immediately without any extra gsheetReadSheet calls.
  await client.edit('10', [{ r: 1, c: 1, format: { bold: true, fill: '#FFEEAA' } }]);
  await client.layout('10', { cols: { 2: 220 } });
  await client.note('10', { r: 2, c: 2, note: 'Ghi chú tức thì' });
  const sh = await client.sheet('10');
  assert.equal(sh.cells.A1.style.bold, true);
  assert.equal(sh.cells.A1.style.fill, '#FFEEAA');
  assert.equal(sh.widths[2], 220);
  assert.equal(sh.cells.B2.note, 'Ghi chú tức thì');

  await client.flushWrites();
  assert.equal(api.calls.grid, 3);
  assert.equal(api.calls.read.length, 1); // Zero redundant full-sheet reloads!
  assert.equal(client.getSyncState().status, 'synced');

  // If background grid update fails, optimistic formatting is visible immediately and rolled back on rejection.
  holdNext = true;
  await client.edit('10', [{ r: 1, c: 1, format: { italic: true } }]);
  assert.equal((await client.sheet('10')).cells.A1.style.italic, true);
  rejectPending(Error('PERMISSION: cannot format'));
  await client.flushWrites();
  assert.equal((await client.sheet('10')).cells.A1.style.italic, undefined);
  assert.equal(remoteUpdates.length, 1);
  assert.equal(client.getSyncState().status, 'error');
  client.close();
});

test('tab prefetching warms adjacent tab cache in the background for instant tab switching', async () => {
  const api = makeFakeApi({
    async gsheetOpen(url) {
      api.calls.open.push(url);
      return {
        spreadsheetId: '1AbC_dEf-1234567890',
        name: 'Mục lục 2026',
        active: '10',
        readOnly: false,
        structLocked: true,
        liveSync: true,
        sheets: [
          { id: '10', name: "Hồ sơ '2026'", color: '#FF0000' },
          { id: '20', name: 'Trang 2', color: '' },
        ],
      };
    },
  });
  api.sheetData['20'] = {
    id: '20',
    name: 'Trang 2',
    maxRow: 10,
    maxCol: 4,
    cells: { A1: { raw: 'Tab 2', text: 'Tab 2', style: {} } },
    widths: {},
    heights: {},
    merges: [],
    protected: false,
    color: '',
    truncated: false,
  };
  const client = new GoogleSheetClient(api, {
    pollMs: 0,
    prefetchTabs: true,
    prefetchDelayMs: 5,
  });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');
  assert.equal(api.calls.read.length, 1);

  await new Promise(resolve => setTimeout(resolve, 35));
  assert.equal(api.calls.read.length, 2);
  assert.equal(api.calls.read[1].sheetId, '20');

  // Switching to tab '20' hits the warm cache with zero extra reads.
  const tab20 = await client.sheet('20');
  assert.equal(tab20.name, 'Trang 2');
  assert.equal(api.calls.read.length, 2);
  client.close();
});

test('background reads stay within a budget while colleagues edit, without losing the last change', async () => {
  let now = 1_000_000, revision = 0, reads = 0;
  const api = makeFakeApi({ async gsheetCheckRevision() { return String(revision); } });
  for (const name of ['gsheetOpen', 'gsheetReadSheet']) {
    const original = api[name];
    api[name] = (...args) => { reads++; return original(...args); };
  }
  const client = new GoogleSheetClient(api, { pollMs: 1200, readRefillMs: 6000, tabCheckGapMs: 15000, now: () => now });
  await client.open('book');
  client._stopPolling();
  await client.sheet('10');
  await client.pollSmart();
  reads = 0;
  // An isolated change is read on the very next poll.
  revision++;
  api.sheetData['10'].cells.A1.text = 'v1';
  assert.equal(await client.pollSmart(), true);

  for (let i = 0; i < 50; i++) {
    now += 1200;
    revision++;
    api.sheetData['10'].cells.A1.text = 'edit ' + i;
    await client.pollSmart();
  }
  assert.ok(reads <= 20, `${reads} reads in a minute`);
  // Editing stops: the skipped revision is still picked up.
  for (let i = 0; i < 6; i++) { now += 1200; await client.pollSmart(); }
  assert.equal((await client.sheet('10')).cells.A1.text, 'edit 49');

  client._notePollFailure(Error('RATE_LIMIT: quota'));
  assert.equal(client._readSlowdown, 2);
  now += 120_000;
  client._canReadInBackground();
  assert.equal(client._readSlowdown, 1);
  client.close();
});

test('losing the network during a format and a cell edit recovers without a deadlock', async () => {
  let down = true;
  const api = makeFakeApi({ async gsheetGridUpdate() { if (down) throw Error('OUTCOME_UNKNOWN: timeout'); } });
  const send = api.gsheetUpdateCells;
  api.gsheetUpdateCells = async (...args) => { if (down) throw Error('NETWORK: offline'); return send(...args); };
  const client = new GoogleSheetClient(api, { pollMs: 0, writeDebounceMs: 40 });
  await client.open('book');
  await client.sheet('10');
  await client.edit('10', [{ r: 2, c: 2, value: 'quan trọng' }]);
  await client.edit('10', [{ r: 1, c: 1, format: { italic: true } }]);
  await client.flushWrites();
  assert.equal(client.getSyncState().status, 'error');
  assert.equal(client.getSyncState().metadataUncertain, false);
  down = false;
  await client.retryFailed();
  assert.equal(api.calls.update[0].changes[0].value, 'quan trọng');
  // The unconfirmed format never reached Google, so the full refresh removes it.
  api.sheetData['10'].cells.B2 = { raw: 'quan trọng', text: 'quan trọng', style: {} };
  await client.pollSmart();
  assert.equal((await client.sheet('10')).cells.A1.style.italic, undefined);
  assert.equal(client.getSyncState().status, 'synced');
  client.close();
});

test('an unconfirmed row insertion unlocks by itself but never under an open editor', async () => {
  let now = 10_000, editing = false;
  const updates = [];
  const api = makeFakeApi({ async gsheetGridUpdate() { throw Error('OUTCOME_UNKNOWN: timeout'); } });
  const client = new GoogleSheetClient(api, {
    pollMs: 0, now: () => now, shouldDeferPoll: () => editing,
    onRemoteUpdate: (id, _patch, sheet) => updates.push({ id, sheet }),
  });
  await client.open('book');
  await client.sheet('10');
  await assert.rejects(client.rows('10', { action: 'insert', start: 3, count: 1, templateRow: 3 }));
  assert.equal(client.getSyncState().metadataUncertain, true);
  await client._autoRecover();
  now += 3000;
  editing = true;
  await client._autoRecover();
  assert.equal(client.getSyncState().metadataUncertain, true);
  editing = false;
  await client._autoRecover();
  assert.equal(client.getSyncState().metadataUncertain, false);
  assert.equal(updates.at(-1).sheet, await client.sheet('10'));
  client.close();
});

test('failed optimistic grid update decrements pending to 0 and rollback preserves concurrent cell text edits', async () => {
  let rejectFormat;
  const api = makeFakeApi({
    gsheetGridUpdate() {
      return new Promise((_, reject) => { rejectFormat = reject; });
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0, writeDebounceMs: 40 });
  try {
    await client.open('book');
    await client.sheet('10');

    // First: standalone failed optimistic format must leave syncState.pending === 0 (never stuck at 1).
    await client.edit('10', [{ r: 1, c: 1, format: { italic: true } }]);
    assert.equal(client.getSyncState().pending, 1);
    rejectFormat(Error('RATE_LIMIT: 429'));
    await client.flushWrites();
    assert.equal(client.getSyncState().status, 'error');
    assert.equal(client.getSyncState().pending, 0);

    // Second: format fails AFTER a newer text edit on the same cell -> rollback keeps the new text.
    await client.edit('10', [{ r: 2, c: 2, format: { bold: true, fill: '#FFEEAA' } }]);
    await client.edit('10', [{ r: 2, c: 2, value: 'NewText' }]);
    await client._triggerFlush(); // text write succeeds first
    rejectFormat(Error('PERMISSION: cannot format'));
    await client.flushWrites();

    const b2 = (await client.sheet('10')).cells.B2;
    assert.equal(b2.raw, 'NewText');
    assert.equal(b2.text, 'NewText');
    assert.equal(b2.style?.bold, undefined);
    assert.equal(b2.style?.fill, undefined);
    assert.equal(client.getSyncState().pending, 0);
  } finally {
    client.close();
  }
});

test('debounced write failures deduplicate failedQueue, back off on RATE_LIMIT, and clean up cleared cells on retry', async () => {
  let fakeNow = 50_000;
  let mode = 'net';
  const sent = [];
  const api = makeFakeApi({
    async gsheetUpdateCells(_id, title, changes) {
      sent.push({ title, changes: structuredClone(changes) });
      if (mode === 'net') throw Error('NETWORK: offline');
      if (mode === 'quota') throw Error('RATE_LIMIT: 429');
      const out = {};
      for (const ch of changes) {
        const key = String.fromCharCode(64 + ch.c) + ch.r;
        out[key] = { raw: ch.value, text: ch.value, formula: false };
      }
      return out;
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 1200, writeDebounceMs: 20, now: () => fakeNow });
  await client.open('book');
  client._stopPolling();
  await client.sheet('10');

  await client.edit('10', [{ r: 2, c: 2, value: 'v1' }]);
  await client.flushWrites();
  mode = 'quota';
  await client.edit('10', [{ r: 2, c: 2, value: '' }]);
  await client.flushWrites();

  assert.equal(client.failedQueue.length, 1);
  assert.equal(client.getSyncState().pending, 1);
  assert.ok(client._nextPollDelay() >= 10_000);

  mode = 'ok';
  sent.length = 0;
  await client.retryFailed();
  assert.equal(sent.length, 1);
  assert.deepEqual(sent[0].changes, [{ r: 2, c: 2, value: '' }]);
  assert.equal((await client.sheet('10')).cells.B2, undefined);
  assert.equal(client.getSyncState().status, 'synced');
  assert.equal(client.getSyncState().pending, 0);
  client.close();
});

test('switching to a cached tab after a remote Drive revision change refreshes that tab in full', async () => {
  let revision = 'rev-1';
  const api = makeFakeApi({
    async gsheetOpen() {
      return {
        spreadsheetId: 'book',
        name: 'Book',
        active: '10',
        readOnly: false,
        structLocked: false,
        liveSync: true,
        sheets: [
          { id: '10', name: 'Tab1', color: '' },
          { id: '20', name: 'Tab2', color: '' },
        ],
      };
    },
    async gsheetCheckRevision() { return revision; },
  });
  api.sheetData['20'] = {
    id: '20',
    name: 'Tab2',
    maxRow: 10,
    maxCol: 4,
    cells: { A1: { raw: 'Old', text: 'Old', style: {} } },
    widths: {},
    heights: {},
    merges: [],
    protected: false,
    color: '',
    truncated: false,
  };
  const updates = [];
  const client = new GoogleSheetClient(api, {
    pollMs: 0,
    onRemoteUpdate: (id, patch, sheet) => updates.push({ id, patch, sheet }),
  });
  await client.open('book');
  await client.sheet('10');
  await client.sheet('20'); // Tab 20 cached at rev-1
  await client.pollSmart(); // Baseline captures rev-1

  // Colleague edits Tab 20 (both text and formatting) while user is on Tab 10.
  revision = 'rev-2';
  api.sheetData['20'].cells.A1 = { raw: 'Fresh', text: 'Fresh', style: { fill: '#FF0000' } };
  await client.pollSmart(); // Polls Tab 10 and advances lastRevision to rev-2

  // User switches to cached Tab 20: next pollSmart MUST fetch Tab 20 in full despite rev-2 matching lastRevision.
  client.setActiveSheet('20');
  assert.equal(await client.pollSmart(), true);
  const tab20 = await client.sheet('20');
  assert.equal(tab20.cells.A1.text, 'Fresh');
  assert.equal(tab20.cells.A1.style.fill, '#FF0000');
  assert.equal(updates.at(-1).id, '20');
  client.close();
});

test('non-optimistic autofit flushes debounced cell edits before reading back from server', async () => {
  const api = makeFakeApi({
    async gsheetUpdateCells(_book, _title, changes) {
      const out = {};
      for (const ch of changes) {
        const key = String.fromCharCode(64 + ch.c) + ch.r;
        api.sheetData['10'].cells[key] = { raw: ch.value, text: ch.value, style: {} };
        out[key] = { raw: ch.value, text: ch.value, formula: false };
      }
      return out;
    },
    async gsheetGridUpdate() {},
  });
  const client = new GoogleSheetClient(api, { pollMs: 0, writeDebounceMs: 60 });
  await client.open('book');
  await client.sheet('10');

  await client.edit('10', [{ r: 2, c: 2, value: 'MustSurviveAutofit' }]);
  await client.layout('10', { autoRows: [2] });
  assert.equal((await client.sheet('10')).cells.B2.raw, 'MustSurviveAutofit');
  client.close();
});

test('catalog tools flush pending debounced writes instead of throwing sync errors', async () => {
  const { client, api } = sortFixture();
  client.writeDebounceMs = 60;
  await client.open('catalog');
  await client.sheet('10');

  await client.edit('10', [{ r: 2, c: 2, value: 'JustTyped' }]);
  const report = await client.previewTabSort();
  assert.equal(report.before.length, 4);
  assert.equal(api.calls.update.length, 1);
  assert.equal(api.calls.update[0].changes[0].value, 'JustTyped');
  client.close();
});

test('in-flight poll preserves expanded bounds for concurrent edits and onWindowFocus retries failedQueue', async () => {
  let resolvePoll;
  let failWrite = true;
  const api = makeFakeApi({
    async gsheetUpdateCells(_id, _title, changes) {
      if (failWrite) throw Error('NETWORK: offline');
      const out = {};
      for (const ch of changes) {
        const key = String.fromCharCode(64 + ch.c) + ch.r;
        out[key] = { raw: ch.value, text: ch.value, formula: false };
      }
      return out;
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 1200, writeDebounceMs: 20 });
  try {
    await client.open('book');
    client._stopPolling();
    await client.sheet('10');

    const origRead = api.gsheetReadSheet;
    api.gsheetReadSheet = () => new Promise(resolve => { resolvePoll = resolve; });
    const poll = client.pollNow();
    await client.edit('10', [{ r: 30, c: 10, value: 'ExpandedCell' }]);
    resolvePoll(structuredClone(api.sheetData['10']));
    await poll;
    const sh = await client.sheet('10');
    assert.ok(sh.maxRow >= 30);
    assert.ok(sh.maxCol >= 10);
    assert.equal(sh.cells.J30.raw, 'ExpandedCell');

    // Flush fails into failedQueue; when network recovers, onWindowFocus drains it automatically.
    api.gsheetReadSheet = origRead;
    await client.flushWrites();
    assert.equal(client.failedQueue.length, 1);
    failWrite = false;
    await client.onWindowFocus();
    assert.equal(client.failedQueue.length, 0);
    assert.equal(client.getSyncState().status, 'synced');
  } finally {
    client.close();
  }
});

test('GoogleSheetClient hides/unhides columns optimistically with rollback, autofits cols, and moves cols/rows', async () => {
  const sent = [];
  let failNext = false;
  const api = makeFakeApi({
    async gsheetGridUpdate(_book, _sheetId, ops) {
      sent.push(ops);
      if (failNext) {
        failNext = false;
        throw Error('PERMISSION: denied');
      }
      return ops;
    },
  });
  api.sheetData['10'].maxCol = 4;
  api.sheetData['10'].gridCols = 4;
  api.sheetData['10'].widths = { 1: 80, 2: 140, 3: 100, 4: 100 };
  api.sheetData['10'].pixelWidths = { 1: 80, 2: 140, 3: 100, 4: 100 };
  api.sheetData['10'].merges = [{ r1: 1, c1: 3, r2: 1, c2: 4 }];
  const client = new GoogleSheetClient(api, { pollMs: 0, writeDebounceMs: 0 });
  try {
    await client.open('1AbC_dEf-1234567890');
    await client.sheet('10');

    // Optimistic hide preserves pixelWidth and unhiding restores 140px without full reload.
    const readsBefore = api.calls.read.length;
    await client.layout('10', { hideCols: [2] });
    assert.equal((await client.sheet('10')).widths[2], 0);
    assert.equal(api.calls.read.length, readsBefore);
    assert.deepEqual(sent.at(-1), [{ kind: 'hidden', axis: 'cols', start: 2, count: 1, hidden: true }]);

    await client.layout('10', { showCols: [2] });
    assert.equal((await client.sheet('10')).widths[2], 140);
    assert.equal(api.calls.read.length, readsBefore);
    assert.deepEqual(sent.at(-1), [{ kind: 'hidden', axis: 'cols', start: 2, count: 1, hidden: false }]);

    // Guard against hiding all visible columns.
    await assert.rejects(() => client.layout('10', { hideCols: [1, 2, 3, 4] }), /ít nhất một cột hiển thị/);

    // Rollback on permission error restores width immediately.
    failNext = true;
    await assert.rejects(() => client.layout('10', { hideCols: [2] }), /PERMISSION/);
    assert.equal((await client.sheet('10')).widths[2], 140);

    // Autofit columns emits autofit on cols.
    await client.layout('10', { autoCols: [1, 2] });
    assert.deepEqual(sent.at(-1), [{ kind: 'autofit', axis: 'cols', start: 1, count: 2 }]);

    // Move rejects splitting merge C1:D1, allows moving C:D together, and allows moving rows.
    await assert.rejects(() => client.cols('10', { action: 'move', start: 3, count: 1, dest: 1 }), /ô gộp/);
    await client.cols('10', { action: 'move', start: 3, count: 2, dest: 1 });
    assert.deepEqual(sent.at(-1), [{ kind: 'move', axis: 'cols', start: 3, count: 2, dest: 1 }]);
    await client.rows('10', { action: 'move', start: 2, count: 2, dest: 6 });
    assert.deepEqual(sent.at(-1), [{ kind: 'move', axis: 'rows', start: 2, count: 2, dest: 6 }]);
  } finally {
    client.close();
  }
});
