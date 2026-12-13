import test from 'node:test';
import assert from 'node:assert/strict';
import { assertSheetProvider } from '../src/lib/services/sheet-provider.js';
import { GoogleSheetProvider } from '../src/lib/services/google-sheet-provider.js';
import { WorkbookModel } from '../src/lib/workbook-model.js';
import { loadRememberedDocuments } from '../src/lib/restore-files.js';

function createMockGoogleApi() {
  const calls = { open: [], readSheet: [], save: [], rememberTab: [], close: [] };
  const grids = new Map([
    [
      101,
      {
        id: 'gid:101',
        gid: 101,
        name: '1-1',
        color: '#00b050',
        maxRow: 6,
        maxCol: 7,
        cells: {
          A1: { text: 'MỤC LỤC VĂN BẢN', raw: 'MỤC LỤC VĂN BẢN', formula: false, style: { bold: true, align: 'center' } },
          A5: { text: '1', raw: '1', formula: false, style: {} },
          B5: { text: '0007', raw: '0007', formula: false, style: {} },
          D5: { text: 'Về việc đăng ký khai sinh cho Nguyễn Văn A', raw: 'Về việc đăng ký khai sinh cho Nguyễn Văn A', formula: false, style: { wrap: true } },
          F5: { text: '1-2', raw: '1-2', formula: false, style: {} },
          F6: { text: '3', raw: '3', formula: false, style: {} }
        },
        widths: { 1: 46, 2: 140, 4: 310, 6: 75 },
        heights: { 5: 36 },
        merges: [{ r1: 1, c1: 1, r2: 1, c2: 7 }],
        protected: false
      }
    ],
    [
      202,
      {
        id: 'gid:202',
        gid: 202,
        name: '1-2',
        color: '',
        maxRow: 5,
        maxCol: 7,
        cells: {
          A5: { text: '1', raw: '1', formula: false, style: {} },
          D5: { text: 'Quyết định về việc khen thưởng', raw: 'Quyết định về việc khen thưởng', formula: false, style: {} }
        },
        widths: {},
        heights: {},
        merges: [],
        protected: false
      }
    ]
  ]);

  return {
    calls,
    async open(urlOrId, gid) {
      calls.open.push([urlOrId, gid]);
      return {
        sessionId: 'sess-1',
        spreadsheetId: '1TestSpreadsheetIdExample_0123456789abcdef',
        title: 'Mục lục Long Bình Tân',
        url: 'https://docs.google.com/spreadsheets/d/1TestSpreadsheetIdExample_0123456789abcdef/edit#gid=202',
        activeGid: gid ?? 202,
        sheets: [
          { id: 'gid:101', gid: 101, name: '1-1', color: '#00b050', visible: true },
          { id: 'gid:202', gid: 202, name: '1-2', color: '', visible: true }
        ]
      };
    },
    async readSheet(sessionId, gid) {
      calls.readSheet.push([sessionId, gid]);
      return structuredClone(grids.get(gid));
    },
    async save(sessionId, ops) {
      calls.save.push([sessionId, structuredClone(ops)]);
      const newGids = {};
      for (const op of ops) {
        if (op.op === 'duplicateSheet') {
          newGids[op.tempId] = 999;
        }
      }
      return {
        spreadsheetId: '1TestSpreadsheetIdExample_0123456789abcdef',
        title: 'Mục lục Long Bình Tân',
        newGids,
        appliedRequests: ops.length
      };
    },
    async rememberTab(spreadsheetId, gid) {
      calls.rememberTab.push([spreadsheetId, gid]);
    },
    async close(sessionId) {
      calls.close.push(sessionId);
    }
  };
}

test('GoogleSheetProvider satisfies SheetProvider contract and lazy-loads tabs by gid', async () => {
  const api = createMockGoogleApi();
  const provider = assertSheetProvider(new GoogleSheetProvider(api));
  const info = await provider.open('https://docs.google.com/spreadsheets/d/1TestSpreadsheetIdExample_0123456789abcdef/edit#gid=202');

  assert.equal(info.active, 'gid:202');
  assert.equal(info.sheets.length, 2);
  assert.equal(api.calls.readSheet.length, 0);

  const tab2 = await provider.sheet('gid:202');
  assert.equal(tab2.name, '1-2');
  assert.equal(api.calls.readSheet.length, 1);

  // Subsequent reads use cached sheet data without hitting network again.
  await provider.sheet('gid:202');
  assert.equal(api.calls.readSheet.length, 1);
});

test('edits, undo/redo, structural ops and clone keep pendingOps in lockstep for batchUpdate', async () => {
  const api = createMockGoogleApi();
  const provider = new GoogleSheetProvider(api);
  await provider.open('1TestSpreadsheetIdExample_0123456789abcdef');

  // Edit on merged cell C1 targets anchor A1; folio 1-4 and yellow highlight preserved.
  await provider.edit('gid:101', [
    { r: 1, c: 3, value: 'MỤC LỤC HỒ SƠ MỚI' },
    { r: 5, c: 6, value: '1-4', format: { fill: '#ffff00', bold: true } }
  ]);
  let s1 = await provider.sheet('gid:101');
  assert.equal(s1.cells.A1.text, 'MỤC LỤC HỒ SƠ MỚI');
  assert.equal(s1.cells.F5.text, '1-4');
  assert.equal(s1.cells.F5.style.fill, '#ffff00');

  // Insert row then undo it -> row insertion op must NOT be sent on saveRemote!
  await provider.rows('gid:101', { action: 'insert', start: 6, count: 2, templateRow: 5 });
  assert.equal((await provider.sheet('gid:101')).maxRow, 8);
  provider.undo();
  assert.equal((await provider.sheet('gid:101')).maxRow, 6);
  assert.equal(provider.pendingOps.length, 1);

  // Clone tab 1-1 -> 1-3 and edit a cell on the cloned tab before saving.
  await provider.sheetAction('gid:101', 'clone', '1-3');
  const clonedId = provider.info().active;
  assert.match(clonedId, /^temp:/);
  await provider.edit(clonedId, [{ r: 5, c: 4, value: 'Trích yếu bản sao' }]);

  const saveRes = await provider.saveRemote();
  provider.markSaved(false);
  assert.equal(provider.info().dirty, false);
  assert.equal(saveRes.appliedRequests, 3);
  assert.equal(api.calls.save[0][1][0].op, 'updateCells');
  assert.equal(api.calls.save[0][1][1].op, 'duplicateSheet');
  assert.equal(api.calls.save[0][1][2].op, 'updateCells');
  assert.equal(api.calls.save[0][1][2].sheetId, clonedId);

  // After saveRemote resolves newGids, future edits on the cloned tab use gid:999!
  await provider.edit(clonedId, [{ r: 5, c: 4, value: 'Sửa lần 2' }]);
  await provider.saveRemote();
  assert.equal(api.calls.save[1][1][0].sheetId, 'gid:999');
});

test('exportBytes produces valid OOXML .xlsx preserving leading zeros, folios, formulas, merges and colors', async () => {
  const api = createMockGoogleApi();
  const provider = new GoogleSheetProvider(api);
  await provider.open('1TestSpreadsheetIdExample_0123456789abcdef');
  await provider.edit('gid:101', [
    { r: 7, c: 1, value: '=SUM(A5:A6)' },
    { r: 5, c: 2, format: { fill: '#ffff00' } }
  ]);

  const bytes = await provider.exportBytes('gid:101');
  const wb = new WorkbookModel();
  const info = await wb.open(bytes);
  assert.equal(info.sheets.length, 2);
  assert.equal(info.sheets[0].name, '1-1');
  assert.equal(info.sheets[0].color.toLowerCase(), '#00b050');

  const loaded = await wb.sheet(info.sheets[0].id);
  assert.equal(loaded.cells.B5.text, '0007');
  assert.equal(loaded.cells.F5.text, '1-2');
  assert.equal(loaded.cells.A7.formula, true);
  assert.equal(loaded.cells.A7.raw, '=SUM(A5:A6)');
  assert.equal(loaded.cells.B5.style.fill.toLowerCase(), '#ffff00');
  assert.deepEqual(loaded.merges, [{ r1: 1, c1: 1, r2: 1, c2: 7 }]);
});

test('loadRememberedDocuments restores remembered Google Sheet or warns without blocking PDF', async () => {
  const gs = { spreadsheetId: '1TestSpreadsheetIdExample_0123456789abcdef', title: 'Mục lục LBT', url: 'https://docs.google.com/spreadsheets/d/1TestSpreadsheetIdExample_0123456789abcdef/edit', gid: 101 };
  const pdf = { id: 'pdf-1', name: '1-1.pdf', size: 500 };

  const okCalls = [];
  const okRes = await loadRememberedDocuments({
    restore: async () => ({ excel: null, googleSheet: gs, pdf, warnings: [] }),
    load: async (kind, item) => okCalls.push([kind, item.title || item.name]),
    close: async () => {}
  });
  assert.deepEqual(okCalls, [['google', 'Mục lục LBT'], ['pdf', '1-1.pdf']]);
  assert.deepEqual(okRes, { loaded: ['google', 'pdf'], warnings: [] });

  const offlineRes = await loadRememberedDocuments({
    restore: async () => ({ excel: null, googleSheet: gs, pdf, warnings: [] }),
    load: async kind => { if (kind === 'google') throw Error('Mất kết nối mạng'); },
    close: async () => {}
  });
  assert.deepEqual(offlineRes.loaded, ['pdf']);
  assert.match(offlineRes.warnings[0], /Mục lục LBT.*Mất kết nối mạng/);
});

test('refreshSheetFromRemote syncs tab colors across all sheets even when active sheet cells are unchanged', async () => {
  let remoteMeta = [
    { id: 'gid:0', gid: 0, name: '1-1', color: '', visible: true },
    { id: 'gid:2', gid: 2, name: '1-2', color: '#00B050', visible: true }
  ];
  const provider = new GoogleSheetProvider({
    open: async () => ({
      sessionId: 's1',
      spreadsheetId: 'sp1',
      title: 'Test',
      sheets: remoteMeta
    }),
    readSheet: async () => ({
      gid: 0,
      name: '1-1',
      color: remoteMeta[0].color,
      maxRow: 5,
      maxCol: 2,
      cells: { A1: { text: 'STT', raw: 'STT' } },
      widths: {},
      heights: {},
      merges: [],
      protected: false
    }),
    refreshMeta: async () => remoteMeta,
    save: async () => ({ appliedRequests: 0 }),
    close: async () => {},
    rememberTab: async () => {}
  });
  await provider.open('sp1');
  await provider.sheet('gid:0');

  // Remote changes color of another tab (gid:2) and active tab (gid:0)
  remoteMeta = [
    { id: 'gid:0', gid: 0, name: '1-1', color: '#000000', visible: true },
    { id: 'gid:2', gid: 2, name: '1-2', color: '#FF0000', visible: true }
  ];
  const res = await provider.refreshSheetFromRemote('gid:0');
  assert.equal(res.changed, true);
  assert.equal(res.tabsChanged, true);
  assert.deepEqual(
    res.info.sheets.map(s => [s.id, s.color]),
    [['gid:0', '#000000'], ['gid:2', '#FF0000']]
  );
});
