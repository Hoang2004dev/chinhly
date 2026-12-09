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

test('unsupported format, row, layout and sheet structure actions reject cleanly without API calls', async () => {
  const api = makeFakeApi();
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('1AbC_dEf-1234567890');
  await client.sheet('10');

  await assert.rejects(() => client.edit('10', [{ r: 1, c: 1, format: { bold: true } }]), /Google Sheet/);
  await assert.rejects(() => client.rows('10', { op: 'insert' }), /Google Sheet/);
  await assert.rejects(() => client.layout('10', { col: 1, width: 120 }), /Google Sheet/);
  await assert.rejects(() => client.sheetAction('10', 'rename', 'New'), /Google Sheet/);
  assert.equal(api.calls.update.length, 0);
  client.close();
});
