import test from 'node:test';
import assert from 'node:assert/strict';
import { GoogleSheetProvider } from '../src/lib/services/google-sheet-provider.js';

function makeMockApi(initialCells = {}) {
  const state = {
    cells: structuredClone(initialCells),
    color: '',
    savedBatches: [],
    onSave: null,
    onRead: null
  };
  const api = {
    open: async () => ({
      sessionId: 'sess-rt',
      spreadsheetId: '1RealtimeSheetExample_0123456789',
      title: 'Realtime Sheet',
      url: 'https://docs.google.com/spreadsheets/d/1RealtimeSheetExample_0123456789/edit#gid=0',
      activeGid: 0,
      sheets: [{ id: 'gid:0', gid: 0, name: 'DM', color: '', visible: true }]
    }),
    readSheet: async () => {
      if (state.onRead) await state.onRead();
      return {
        id: 'gid:0',
        gid: 0,
        name: 'DM',
        color: state.color,
        maxRow: 10,
        maxCol: 6,
        cells: structuredClone(state.cells),
        widths: {},
        heights: {},
        merges: [],
        protected: false
      };
    },
    save: async (_sid, ops) => {
      if (state.onSave) await state.onSave(ops);
      state.savedBatches.push(structuredClone(ops));
      return {
        spreadsheetId: '1RealtimeSheetExample_0123456789',
        title: 'Realtime Sheet',
        newGids: {},
        appliedRequests: ops.length
      };
    },
    close: async () => {},
    rememberTab: async () => {}
  };
  return { api, state };
}

test('flushRemote preserves undo history and keeps edits queued during in-flight save', async () => {
  const { api, state } = makeMockApi({ A1: { text: '1', raw: '1', formula: false, style: {} } });
  const provider = new GoogleSheetProvider(api);
  await provider.open('1RealtimeSheetExample_0123456789');
  await provider.sheet('gid:0');

  let releaseSave;
  state.onSave = () => new Promise(resolve => { releaseSave = resolve; });

  await provider.edit('gid:0', [{ r: 1, c: 1, value: '2' }]);
  const flushing = provider.flushRemote();
  // User makes another edit while the first batchUpdate is still in flight
  await provider.edit('gid:0', [{ r: 1, c: 2, value: '3' }]);
  releaseSave();

  const res1 = await flushing;
  assert.equal(res1.remaining, 1, 'second edit must remain queued');
  assert.equal(res1.dirty, true);
  assert.equal(res1.canUndo, true, 'undo history must be preserved after realtime flush');

  state.onSave = null;
  const res2 = await provider.flushRemote();
  assert.equal(res2.remaining, 0);
  assert.equal(res2.dirty, false);
  assert.equal(state.savedBatches.length, 2);
});

test('refreshSheetFromRemote pulls remote edits cleanly and never overwrites local pending edits', async () => {
  const { api, state } = makeMockApi({ A1: { text: 'old', raw: 'old', formula: false, style: {} } });
  const provider = new GoogleSheetProvider(api);
  await provider.open('1RealtimeSheetExample_0123456789');
  await provider.sheet('gid:0');

  // Unchanged remote returns changed: false
  const same = await provider.refreshSheetFromRemote('gid:0');
  assert.equal(same.changed, false);
  assert.equal(same.skipped, false);

  // Remote teammate updates B2 and tab color
  state.cells.B2 = { text: 'remote-val', raw: 'remote-val', formula: false, style: {}, note: 'từ máy khác' };
  state.color = '#00b050';
  const pulled = await provider.refreshSheetFromRemote('gid:0');
  assert.equal(pulled.changed, true);
  assert.equal(pulled.sheet.cells.B2.text, 'remote-val');
  assert.equal(pulled.sheet.cells.B2.note, 'từ máy khác');
  assert.equal(pulled.sheet.color, '#00b050');

  // Local unsaved edit prevents remote overwrite
  await provider.edit('gid:0', [{ r: 1, c: 1, value: 'local-draft' }]);
  state.cells.A1 = { text: 'stale-remote', raw: 'stale-remote', formula: false, style: {} };
  const skipped = await provider.refreshSheetFromRemote('gid:0');
  assert.equal(skipped.skipped, true);
  assert.equal((await provider.sheet('gid:0')).cells.A1.text, 'local-draft');
});

test('post-flush Undo emits reverse updateCells op and editMany works for Find & Replace', async () => {
  const { api, state } = makeMockApi({
    D43: { text: 'Nguyễn Đạt Hoàng Phú', raw: 'Nguyễn Đạt Hoàng Phú', formula: false, style: {} },
    D44: { text: 'Nguyễn Đạt Hoàng An', raw: 'Nguyễn Đạt Hoàng An', formula: false, style: {} }
  });
  const provider = new GoogleSheetProvider(api);
  await provider.open('1RealtimeSheetExample_0123456789');
  await provider.sheet('gid:0');
  assert.deepEqual(provider.loadedSheetIds(), ['gid:0']);

  // Simulate Find & Replace via editMany
  await provider.editMany([
    {
      id: 'gid:0',
      changes: [
        { r: 43, c: 4, value: 'Nguyễn Đạt Hoàng Phúc' },
        { r: 44, c: 4, value: 'Nguyễn Đạt Hoàng Anh' }
      ]
    }
  ]);
  let sh = await provider.sheet('gid:0');
  assert.equal(sh.cells.D43.text, 'Nguyễn Đạt Hoàng Phúc');
  assert.equal(sh.cells.D44.text, 'Nguyễn Đạt Hoàng Anh');

  // Flush to Google Sheets
  await provider.flushRemote();
  assert.equal(state.savedBatches.length, 1);
  assert.equal(provider.pendingOps.length, 0);

  // Undo AFTER realtime flush must queue a reverse updateCells op
  provider.undo();
  sh = await provider.sheet('gid:0');
  assert.equal(sh.cells.D43.text, 'Nguyễn Đạt Hoàng Phú');
  assert.equal(provider.pendingOps.length, 1);
  assert.equal(provider.pendingOps[0].op, 'updateCells');
  assert.equal(provider.pendingOps[0].cells.find(c => c.r === 43 && c.c === 4).value, 'Nguyễn Đạt Hoàng Phú');

  await provider.flushRemote();
  assert.equal(state.savedBatches.length, 2);
});
