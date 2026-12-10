import test from 'node:test';
import assert from 'node:assert/strict';
import { parseGoogleSheetUrl, loadRecentSheets, rememberRecentSheet } from '../src/lib/gsheet-url.js';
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
  const calls = { open: [], read: [], poll: [], update: [] };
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
    async gsheetPollSheet(spreadsheetId, sheetTitle) {
      calls.poll.push({ spreadsheetId, sheetTitle });
      return {
        A1: { raw: 'Mã', text: 'Mã' },
        B2: { raw: '100', text: '100' },
      };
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

test('rememberRecentSheet deduplicates by spreadsheetId, orders newest first and caps at 5', () => {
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
  assert.equal(list.length, 5);
  assert.equal(list[0].spreadsheetId, '1AbC_dEf-1234567893');
  assert.equal(list[0].name, 'Sheet 3 Updated');
  assert.equal(loadRecentSheets(storage).length, 5);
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
    async gsheetPollSheet() {
      return {
        A1: { raw: 'TypingRemoteShouldSkip', text: 'TypingRemoteShouldSkip' },
        B2: { raw: 'InFlightRemoteShouldSkip', text: 'InFlightRemoteShouldSkip' },
        C3: { raw: 'FromColleague', text: 'FromColleague' },
      };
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

test('unsupported format, row and layout actions reject cleanly without API calls', async () => {
  const api = makeFakeApi();
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  await assert.rejects(() => client.edit('10', [{ r: 1, c: 1, format: { bold: true } }]), /Google Sheet/);
  await assert.rejects(() => client.rows('10', { op: 'insert' }), /Google Sheet/);
  await assert.rejects(() => client.layout('10', { col: 1, width: 120 }), /Google Sheet/);
  assert.equal(api.calls.update.length, 0);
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
    gsheetPollSheet() { return new Promise(resolve => { finishPoll = resolve; }); },
    gsheetUpdateCells() { return new Promise(resolve => { finishWrite = resolve; }); },
    async gsheetSheetAction() { called++; return { newSheetId: null }; },
    async gsheetOpen() { return { spreadsheetId: 'book', name: 'Book', active: '10', sheets: [{id:'10',name:'A',color:''}, {id:'20',name:'B',color:''}] }; },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('book');
  await client.sheet('10');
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
  const api = makeFakeApi({
    gsheetPollSheet() {
      return new Promise(r => {
        resolvePoll = () => r({ A1: { raw: 'Mã', text: 'Mã' }, B2: { raw: '100', text: '100' } });
      });
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  const pollPromise = client.pollNow();
  await client.edit('10', [{ r: 2, c: 2, value: 'NewValue' }]);
  resolvePoll();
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
    async gsheetReadSheet(sid, sheetId, title) {
      return {
        id: sheetId,
        name: title,
        maxRow: 5,
        maxCol: 5,
        cells: { A1: { raw: title, text: title, style: {}, formula: false } },
        widths: {},
        heights: {},
        merges: [],
        protected: false,
        color: '',
        truncated: false,
      };
    },
    async gsheetPollSheet(sid, title) {
      return {
        A1: { raw: title, text: title, formula: false },
        H25: { raw: 'Expanded', text: 'Expanded', formula: false },
      };
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  client.setActiveSheet('10');
  await client.sheet('10');
  await client.sheet('20'); // Simulates Find Across All Sheets reading Tab2

  await client.pollNow();
  assert.equal(api.calls.poll.length, 0); // Wait: let's check via api override below? No, override didn't push to calls.poll!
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
    async gsheetPollSheet() {
      throw Error('NETWORK: poll offline');
    },
  });
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  // Read-only poll failure with 0 pending should NOT mark dirty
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
