import test from 'node:test';
import assert from 'node:assert/strict';
import { parseGoogleSheetUrl, loadSheetLinks, removeSheetLink, saveSheetLink } from '../src/lib/gsheet-url.js';
import { GoogleSheetClient } from '../src/lib/gsheet-client.js';

function memoryStorage() {
  const map = new Map();
  return {
    getItem: k => (map.has(k) ? map.get(k) : null),
    setItem: (k, v) => map.set(k, String(v)),
    removeItem: k => map.delete(k),
  };
}

function draftStorage() {
  const records = new Map();
  return {
    async load(id) { return structuredClone(records.get(id) || new Map()); },
    async save(id, drafts) { records.set(id, structuredClone(drafts)); },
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
  assert.throws(() => parseGoogleSheetUrl('https://example.com/docs.google.com/spreadsheets/d/1AbC_dEf-1234567890/edit'));
  assert.throws(() => parseGoogleSheetUrl('   '));
});

test('saved links retain recent entries and allow editing and removing any entry beyond the old five-link limit', () => {
  const storage = memoryStorage();
  const id = '1AbC_dEf-1234567890';
  const url = `https://docs.google.com/spreadsheets/d/${id}/edit`;
  storage.setItem('doi-chieu.recent-gsheets.v1', JSON.stringify([
    { spreadsheetId: id, name: 'Recently opened', url: url + '?usp=sharing', updatedAt: 100 },
  ]));
  assert.deepEqual(loadSheetLinks(storage), [{ name: 'Recently opened', url }]);
  for (let i = 1; i <= 6; i++) {
    saveSheetLink(storage, { name: 'Tab ' + i, url: url + '#gid=' + i });
  }
  assert.equal(loadSheetLinks(storage).length, 7);
  assert.throws(() => saveSheetLink(storage, { name: 'Duplicate', url: url + '?gid=1' }), /đã có/);
  const edited = saveSheetLink(storage, { name: 'Renamed', url: url + '#gid=42' }, url + '#gid=1');
  assert.deepEqual(edited.link, { name: 'Renamed', url: url + '#gid=42' });
  assert.equal(loadSheetLinks(storage).some(item => item.url === url + '#gid=1'), false);
  assert.throws(() => saveSheetLink(storage, { name: 'Duplicate edit', url }, edited.link.url), /đã có/);
  removeSheetLink(storage, url);
  const remaining = loadSheetLinks(storage);
  assert.equal(remaining.length, 6);
  assert.deepEqual(remaining.at(-1), edited.link);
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

test('manual save keeps drafts across reopening and blocks a conflicting remote edit', async () => {
  const api = makeFakeApi();
  const draftStore = draftStorage();
  const first = new GoogleSheetClient(api, { pollMs: 0, manualSave: true, draftStore });
  await first.open('1AbC_dEf-1234567890');
  await first.edit('10', [{ r: 2, c: 2, value: "'=literal" }]);
  await first.edit('10', [{ r: 2, c: 2, value: '=1+2' }]);
  await first.undo();
  assert.equal((await first.sheet('10')).cells.B2.formula, false);
  await first.redo();
  first.close();
  assert.equal(api.calls.update.length, 0);

  api.sheetData['10'].cells.C3 = { raw: 'Remote', text: 'Remote', style: {} };
  const reopened = new GoogleSheetClient(api, { pollMs: 0, draftStore });
  await reopened.open('1AbC_dEf-1234567890');
  assert.deepEqual([reopened.getSyncState().manual, reopened.getSyncState().drafts], [true, 1]);
  assert.equal((await reopened.sheet('10')).cells.B2.raw, '=1+2');
  const originalB2 = structuredClone(api.sheetData['10'].cells.B2);
  api.sheetData['10'].cells.B2.raw = 'Another remote edit';
  api.sheetData['10'].cells.C3 = { raw: 'New remote', text: 'New remote', style: {} };
  await reopened.pollNow();
  assert.equal((await reopened.sheet('10')).cells.B2.raw, '=1+2');
  assert.equal((await reopened.sheet('10')).cells.C3.raw, 'New remote');
  assert.equal(api.calls.update.length, 0);

  await assert.rejects(() => reopened.retryFailed(), /Ô B2.*đã thay đổi/);
  assert.equal(api.calls.update.length, 0);
  assert.equal((await draftStore.load('1AbC_dEf-1234567890')).get('10').changes.size, 1);
  api.sheetData['10'].cells.B2 = originalB2;
  await reopened.retryFailed();
  assert.deepEqual(api.calls.update[0].changes, [{ r: 2, c: 2, value: '=1+2' }]);
  assert.equal((await reopened.sheet('10')).cells.B2.text, '3');
  assert.equal(reopened.getSyncState().drafts, 0);
  assert.equal(reopened.getSyncState().manual, false);
  await reopened.edit('10', [{ r: 1, c: 1, value: 'Live again' }]);
  assert.equal(api.calls.update.length, 2);
  assert.equal((await draftStore.load('1AbC_dEf-1234567890')).size, 0);
  reopened.close();
});

test('manual save retires successful tabs and keeps rejected tabs available for a later save', async () => {
  const api = makeFakeApi();
  api.sheetData['11'] = { ...structuredClone(api.sheetData['10']), id: '11', name: 'Tab 2' };
  const open = api.gsheetOpen;
  api.gsheetOpen = async url => {
    const meta = await open(url);
    return { ...meta, sheets: [...meta.sheets, { id: '11', name: 'Tab 2' }] };
  };
  const update = api.gsheetUpdateCells;
  let rejectSecond = true;
  api.gsheetUpdateCells = async (id, title, changes) => {
    if (title === 'Tab 2' && rejectSecond) throw Error('PERMISSION: tab is protected');
    return update(id, title, changes);
  };
  const draftStore = draftStorage();
  const client = new GoogleSheetClient(api, { pollMs: 0, manualSave: true, draftStore });
  await client.open('1AbC_dEf-1234567890');
  await client.edit('10', [{ r: 1, c: 1, value: 'First tab' }]);
  await client.edit('11', [{ r: 2, c: 2, value: '' }]);
  await client.setManualSave(false);
  assert.equal(api.calls.update.length, 0);
  await assert.rejects(client.retryFailed(), /PERMISSION/);
  assert.equal(client.getSyncState().drafts, 1);
  assert.deepEqual([...((await draftStore.load('1AbC_dEf-1234567890')).keys())], ['11']);
  rejectSecond = false;
  await client.retryFailed();
  assert.deepEqual(api.calls.update.map(call => call.sheetTitle), ["Hồ sơ '2026'", 'Tab 2']);
  assert.deepEqual(api.calls.update[1].changes, [{ r: 2, c: 2, value: '' }]);
  assert.equal(client.getSyncState().manual, false);
  client.close();
});

test('a conflict retains only conflicting drafts and accepts a cleared Google cell without writing it', async () => {
  const api = makeFakeApi();
  const remote = api.sheetData['10'].cells;
  remote.D5 = { raw: 'Original', text: 'Original' };
  const draftStore = draftStorage();
  const spreadsheetId = '1AbC_dEf-1234567890';
  const client = new GoogleSheetClient(api, { pollMs: 0, manualSave: true, draftStore });
  await client.open(spreadsheetId);
  await client.edit('10', [
    { r: 5, c: 4, value: 'Draft for D5' },
    { r: 2, c: 2, value: 'Safe change' },
    { r: 3, c: 3, value: '=1+2' },
  ]);
  delete remote.D5;
  remote.C3 = { raw: '=1+2', text: '3', formula: true };

  await assert.rejects(client.retryFailed(), /Ô D5.*đã thay đổi/);
  const state = client.getSyncState();
  assert.equal(state.status, 'conflict');
  assert.equal(state.pending, 1);
  assert.deepEqual(api.calls.update.map(call => call.changes), [[{ r: 2, c: 2, value: 'Safe change' }]]);
  assert.deepEqual([...((await draftStore.load(spreadsheetId)).get('10').changes.keys())], ['D5']);
  const sheet = await client.sheet('10');
  assert.equal(sheet.cells.D5.raw, 'Draft for D5');
  assert.equal(sheet.cells.C3.text, '3');

  await client.resolveDraftConflict(state.conflicts[0], false);
  assert.equal(sheet.cells.D5, undefined);
  assert.equal((await draftStore.load(spreadsheetId)).size, 0);
  assert.equal(client.getSyncState().status, 'synced');
  await client.undo();
  assert.equal(api.calls.update.length, 1);
  assert.equal(sheet.cells.D5, undefined);
  assert.equal(sheet.cells.B2.raw, '100');
  assert.equal(client.getSyncState().pending, 2);
  client.close();
});

test('using the local draft rechecks Google before writing and persists the chosen baseline', async () => {
  const api = makeFakeApi();
  const remote = api.sheetData['10'].cells;
  const draftStore = draftStorage();
  const spreadsheetId = '1AbC_dEf-1234567890';
  const client = new GoogleSheetClient(api, { pollMs: 0, manualSave: true, draftStore });
  await client.open(spreadsheetId);
  await client.edit('10', [{ r: 2, c: 2, value: 'Local' }]);
  remote.B2.raw = 'First remote change';
  await assert.rejects(client.retryFailed(), /Ô B2/);
  const [conflict] = client.getSyncState().conflicts;
  assert.equal(conflict.local, 'Local');
  assert.equal(conflict.remote, 'First remote change');
  await client.resolveDraftConflict(conflict, true);
  assert.equal((await draftStore.load(spreadsheetId)).get('10').changes.get('B2').base, 'First remote change');
  remote.B2.raw = 'Second remote change';
  await assert.rejects(client.retryFailed(), /Ô B2/);
  assert.equal(api.calls.update.length, 0);
  const [latest] = client.getSyncState().conflicts;
  assert.equal(latest.remote, 'Second remote change');
  await assert.rejects(client.resolveDraftConflict(conflict, true), /Thông tin xung đột đã thay đổi/);
  await client.resolveDraftConflict(latest, true);
  await client.retryFailed();
  assert.deepEqual(api.calls.update[0].changes, [{ r: 2, c: 2, value: 'Local' }]);
  assert.equal(client.getSyncState().drafts, 0);
  client.close();
});

test('an interrupted write which Google already applied is retired without resending', async () => {
  const api = makeFakeApi();
  const update = api.gsheetUpdateCells;
  api.gsheetUpdateCells = async (...args) => {
    const result = await update(...args);
    api.sheetData['10'].cells.B2 = result.B2;
    throw Error('NETWORK: response lost');
  };
  const client = new GoogleSheetClient(api, { pollMs: 0, manualSave: true, draftStore: draftStorage() });
  await client.open('1AbC_dEf-1234567890');
  await client.edit('10', [{ r: 2, c: 2, value: 'Saved by Google' }]);
  await assert.rejects(client.retryFailed(), /NETWORK/);
  assert.equal(client.getSyncState().drafts, 1);
  await client.retryFailed();
  assert.equal(api.calls.update.length, 1);
  assert.equal(client.getSyncState().drafts, 0);
  client.close();
});

test('turning queued live edits into drafts keeps the original server baseline', async () => {
  const api = makeFakeApi();
  api.gsheetUpdateCells = async () => { throw Error('NETWORK: offline'); };
  const draftStore = draftStorage();
  const spreadsheetId = '1AbC_dEf-1234567890';
  const client = new GoogleSheetClient(api, { pollMs: 0, draftStore });
  await client.open(spreadsheetId);
  await client.edit('10', [{ r: 2, c: 2, value: 'First local change' }]);
  await client.edit('10', [{ r: 2, c: 2, value: 'Latest local change' }]);
  await client.setManualSave(true);
  const change = (await draftStore.load(spreadsheetId)).get('10').changes.get('B2');
  assert.equal(change.base, '100');
  assert.equal(change.value, 'Latest local change');
  api.sheetData['10'].cells.B2.raw = 'Changed on Google';
  await assert.rejects(client.retryFailed(), /Ô B2/);
  client.close();
});

test('evicting inactive sheet snapshots restores local drafts and keeps queued live edits available', async () => {
  const api = makeFakeApi();
  const open = api.gsheetOpen;
  api.gsheetOpen = async url => {
    const meta = await open(url);
    return { ...meta, sheets: Object.values(api.sheetData).map(({id,name})=>({id,name})) };
  };
  const ids = ['11','12','13','14','15'];
  for (const id of ids) api.sheetData[id] = { ...structuredClone(api.sheetData['10']), id, name: 'Tab ' + id };
  api.gsheetUpdateCells = async () => { throw Error('NETWORK: offline'); };
  const client = new GoogleSheetClient(api, { pollMs: 0, draftStore: draftStorage() });
  await client.open('1AbC_dEf-1234567890');
  await client.edit('10', [{r:2,c:2,value:'Local'}]);
  for (const id of ids) {
    await client.sheet(id);
    client.setActiveSheet(id);
  }
  assert.ok(client.sheets.has('10'));
  await client.setManualSave(true);
  for (const id of ids) await client.sheet(id);
  assert.equal(client.sheets.size,4);
  assert.equal(client.sheets.has('10'),false);
  assert.equal((await client.sheet('10')).cells.B2.raw,'Local');
  client.close();
  assert.equal(client.sheets.size,0);
});

test('manual drafts stay durable when storage or remote layout changes prevent saving', async () => {
  const api = makeFakeApi();
  const draftStore = draftStorage();
  const client = new GoogleSheetClient(api, { pollMs: 0, manualSave: true, draftStore });
  await client.open('1AbC_dEf-1234567890');
  const persist = draftStore.save;
  draftStore.save = async () => { throw Error('quota'); };
  await assert.rejects(client.edit('10', [{ r: 2, c: 2, value: 'Local' }]), /Không lưu được bản nháp/);
  assert.equal((await client.sheet('10')).cells.B2.raw, '100');
  draftStore.save = persist;
  await client.edit('10', [{ r: 2, c: 2, value: 'Local' }]);
  await client.reload();
  assert.equal((await client.sheet('10')).cells.B2.raw, 'Local');
  api.sheetData['10'].maxRow += 1;
  await assert.rejects(client.retryFailed(), /đã thay đổi/);
  assert.equal(client.getSyncState().drafts, 1);
  assert.equal(api.calls.update.length, 0);
  await client.reload({ discardDrafts: true });
  assert.equal(client.getSyncState().drafts, 0);
  assert.equal((await client.sheet('10')).cells.B2.raw, '100');
  client.close();
});
