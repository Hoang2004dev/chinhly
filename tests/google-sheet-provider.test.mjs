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

test('refresh ignores changes in native map key order when sheet contents are unchanged', async () => {
  const api=createMockGoogleApi(), read=api.readSheet.bind(api);let reverse=false;
  api.readSheet=async (...args)=>{
    const grid=await read(...args);
    if(reverse)for(const key of ['cells','widths','heights'])grid[key]=Object.fromEntries(Object.entries(grid[key]).reverse());
    reverse=true;return grid;
  };
  const provider=new GoogleSheetProvider(api);await provider.open('test');await provider.sheet('gid:101');
  const result=await provider.refreshSheetFromRemote('gid:101');
  assert.equal(result.changed,false);
});

test('catalog formatting preserves Google values and queues a single format-only operation', async () => {
  const api = createMockGoogleApi(), provider = new GoogleSheetProvider(api);
  await provider.open('test');
  const id = 'gid:101', before = await provider.sheet(id);
  const result = await provider.formatCatalog(id, { 5: 80 });
  const changed = await provider.sheet(id);
  assert.equal(changed.cells.B5.raw, '0007');
  assert.equal(changed.cells.F5.raw, '1-2');
  assert.equal(changed.cells.D5.style.font, 'Times New Roman');
  assert.deepEqual(changed.merges, [
    ...before.merges,
    { r1: 2, c1: 1, r2: 2, c2: 7 },
    { r1: 3, c1: 1, r2: 3, c2: 7 }
  ]);
  assert.equal(changed.widths[3], 100);
  assert.ok(result.warnings.length);
  provider.undo();
  assert.deepEqual(await provider.sheet(id), before);
  provider.redo();
  await provider.flushRemote();
  assert.deepEqual(api.calls.save[0][1], [{ op: 'formatCatalog', sheetId: id, lastRow: 6, mergeRows: [2, 3] }]);
  assert.equal(provider.status().canUndo, false);
});

test('catalog formatting refuses unsynced Google changes before checking the remote sheet', async () => {
  const api = createMockGoogleApi(), provider = new GoogleSheetProvider(api);
  await provider.open('test');
  await provider.edit('gid:101', [{ r: 5, c: 2, value: '008' }]);
  const reads = api.calls.readSheet.length;
  await assert.rejects(provider.formatCatalog('gid:101'), /đồng bộ/);
  assert.equal(api.calls.readSheet.length, reads);
  assert.equal((await provider.sheet('gid:101')).cells.B5.raw, '008');
});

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

test('closing a Google session while its tab loads does not remember the late tab', async () => {
  const api=createMockGoogleApi(), read=api.readSheet.bind(api);
  let release;
  api.readSheet=async (...args)=>{await new Promise(resolve=>{release=resolve;});return read(...args);};
  const provider=new GoogleSheetProvider(api);
  await provider.open('test');
  const pending=provider.sheet('gid:101');
  provider.close();
  release();
  await pending;
  assert.deepEqual(api.calls.rememberTab,[]);
});

test('printing reads fresh metadata including hidden tabs and refuses pending changes',async()=>{
  const api=createMockGoogleApi();
  api.refreshMeta=async()=>[{id:'gid:101',gid:101,name:'1-1',visible:true},{id:'gid:202',gid:202,name:'1-2',visible:false}];
  const provider=new GoogleSheetProvider(api);await provider.open('test');
  const tabs=await provider.printTabs();
  assert.deepEqual(tabs.map(t=>[t.id,t.visible]),[['gid:101',true],['gid:202',false]]);
  await provider.edit('gid:101',[{r:5,c:1,value:'changed'}]);
  await assert.rejects(provider.printTabs(),/đồng bộ/);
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

test('formatCatalogMany formats all target Google tabs in batches and preserves existing data', async () => {
  const savedOps = [];
  const provider = new GoogleSheetProvider({
    open: async () => ({
      sessionId: 's1',
      spreadsheetId: 'sp1',
      title: 'Test',
      sheets: [
        { id: 'gid:0', gid: 0, name: 'DANH MỤC', visible: true },
        { id: 'gid:1', gid: 1, name: '11', visible: true },
        { id: 'gid:2', gid: 2, name: '12 (Hà)', visible: true }
      ]
    }),
    readSheet: async (_sid, gid) => ({
      gid,
      name: gid === 1 ? '11' : '12 (Hà)',
      maxRow: 6,
      maxCol: 7,
      cells: {
        A1: { text: 'MỤC LỤC', raw: 'MỤC LỤC' },
        A4: { text: 'STT', raw: 'STT' },
        F6: { text: '1-2', raw: '1-2' }
      },
      widths: {},
      heights: {},
      merges: [],
      protected: false
    }),
    refreshMeta: async () => null,
    save: async (_sid, ops) => {
      savedOps.push(ops);
      return { appliedRequests: ops.length };
    },
    close: async () => {},
    rememberTab: async () => {}
  });
  await provider.open('sp1');
  const res = await provider.formatCatalogMany(['gid:1', 'gid:2']);
  assert.equal(res.formattedCount, 2);
  assert.equal(res.dirty, false);
  assert.deepEqual(savedOps, [[
    { op: 'formatCatalog', sheetId: 'gid:1', lastRow: 6, mergeRows: [1, 2, 3] },
    { op: 'formatCatalog', sheetId: 'gid:2', lastRow: 6, mergeRows: [1, 2, 3] }
  ]]);
  const s1 = await provider.sheet('gid:1');
  assert.equal(s1.cells.F6.raw, '1-2');
  assert.equal(s1.cells.F6.style.font, 'Times New Roman');
  assert.equal(s1.widths[4], 310);
});

test('GoogleSheetProvider allows clearing cell fill with empty string and queues clear patch', async () => {
  const savedOps = [];
  const provider = new GoogleSheetProvider({
    open: async () => ({
      sessionId: 's1',
      spreadsheetId: 'sp1',
      title: 'Test',
      sheets: [{ id: 'gid:0', gid: 0, name: '1-1', visible: true }]
    }),
    readSheet: async () => ({
      gid: 0,
      name: '1-1',
      maxRow: 5,
      maxCol: 4,
      cells: { B5: { text: '1', raw: '1', style: { fill: '#FFFF00' } } },
      widths: {},
      heights: {},
      merges: [],
      protected: false
    }),
    refreshMeta: async () => [],
    save: async (_sid, ops) => {
      savedOps.push(ops);
      return { appliedRequests: ops.length };
    },
    close: async () => {},
    rememberTab: async () => {}
  });
  await provider.open('sp1');
  await provider.sheet('gid:0');
  await provider.edit('gid:0', [{ r: 5, c: 2, format: { fill: '' } }]);
  const sh = await provider.sheet('gid:0');
  assert.equal(sh.cells.B5.style.fill, undefined);
  await provider.flushRemote();
  assert.equal(savedOps[0][0].cells[0].format.fill, '');
});

test('GoogleSheetProvider uses native batched formatCatalogMany when available and updates loaded tabs cleanly', async () => {
  let readCalls = 0;
  let batchCalls = [];
  const provider = new GoogleSheetProvider({
    open: async () => ({
      sessionId: 's1',
      spreadsheetId: 'sp1',
      title: 'Test',
      sheets: [
        { id: 'gid:1', gid: 1, name: '11', visible: true },
        { id: 'gid:2', gid: 2, name: '12', visible: true }
      ]
    }),
    readSheet: async () => {
      readCalls++;
      return {
        gid: 1,
        name: '11',
        maxRow: 6,
        maxCol: 7,
        cells: {
          A1: { text: 'MỤC LỤC', raw: 'MỤC LỤC' },
          F6: { text: '1-2', raw: '1-2' }
        },
        widths: {},
        heights: {},
        merges: [],
        protected: false
      };
    },
    formatCatalogMany: async (sid, ids, blackText) => {
      batchCalls.push([sid, ids, blackText]);
      return {
        formattedCount: 2,
        formattedSheets: [
          { id: 'gid:1', lastRow: 6 },
          { id: 'gid:2', lastRow: 5 }
        ],
        warnings: []
      };
    },
    close: async () => {},
    rememberTab: async () => {}
  });
  await provider.open('sp1');
  await provider.sheet('gid:1'); // only gid:1 loaded locally; gid:2 remains unloaded
  const res = await provider.formatCatalogMany(['gid:1', 'gid:2']);
  assert.equal(readCalls, 1);
  assert.deepEqual(batchCalls, [['s1', ['gid:1', 'gid:2'], false]]);
  assert.equal(res.formattedCount, 2);
  assert.equal(res.dirty, false);
  const s1 = await provider.sheet('gid:1');
  assert.equal(s1.cells.F6.style.font, 'Times New Roman');
  assert.equal(s1.widths[4], 310);
  await provider.formatCatalogMany(['gid:1'], null, { blackText: true });
  assert.deepEqual(batchCalls.at(-1), ['s1', ['gid:1'], true]);
  assert.equal((await provider.sheet('gid:1')).cells.F6.style.color, '#000000');
});

test('GoogleSheetProvider fallback formatCatalogMany retries HTTP 429 rate-limit errors', async () => {
  let readAttempts = 0;
  let saveAttempts = 0;
  const provider = new GoogleSheetProvider({
    open: async () => ({
      sessionId: 's1',
      spreadsheetId: 'sp1',
      title: 'Test',
      sheets: [{ id: 'gid:1', gid: 1, name: '11', visible: true }]
    }),
    readSheet: async () => {
      readAttempts++;
      if (readAttempts === 1) {
        throw Error('Google Sheets vượt giới hạn tần suất gọi API (429). Hãy chờ vài giây rồi thử lại.');
      }
      return {
        gid: 1,
        name: '11',
        maxRow: 5,
        maxCol: 7,
        cells: { A4: { text: 'STT', raw: 'STT' }, B5: { text: '001', raw: '001' } },
        widths: {},
        heights: {},
        merges: [],
        protected: false
      };
    },
    save: async (_sid, ops) => {
      saveAttempts++;
      if (saveAttempts === 1) {
        throw Error('Google Sheets vượt giới hạn tần suất gọi API (429). Hãy chờ vài giây rồi thử lại.');
      }
      return { appliedRequests: ops.length };
    },
    close: async () => {},
    rememberTab: async () => {}
  });
  await provider.open('sp1');
  const res = await provider.formatCatalogMany(['gid:1'], null, { retryDelays: [1, 1] });
  assert.equal(res.formattedCount, 1);
  assert.equal(readAttempts, 2);
  assert.equal(saveAttempts, 2);
});

test('GoogleSheetProvider.renumberSttMany uses native batch API when present and retries 429 on fallback', async () => {
  let readCalls = 0;
  const nativeProvider = new GoogleSheetProvider({
    open: async () => ({
      sessionId: 's1',
      spreadsheetId: 'sp1',
      title: 'Test',
      sheets: [
        { id: 'gid:1', gid: 1, name: '39A-144_1', visible: true },
        { id: 'gid:2', gid: 2, name: '39A-144_2', visible: true }
      ]
    }),
    readSheet: async () => {
      readCalls++;
      return {
        gid: 1,
        name: '39A-144_1',
        maxRow: 6,
        maxCol: 6,
        cells: {
          A4: { text: 'STT', raw: 'STT' },
          A5: { text: '1', raw: '1' },
          B5: { text: '01/QĐ', raw: '01/QĐ' },
          A6: { text: '9', raw: '9' },
          B6: { text: '02/QĐ', raw: '02/QĐ' }
        },
        widths: {},
        heights: {},
        merges: [],
        protected: false
      };
    },
    renumberSttMany: async () => ({
      updatedSheetCount: 1,
      updatedCellCount: 1,
      updatedSheets: [{ id: 'gid:1', changes: [{ r: 6, c: 1, value: '2' }] }],
      warnings: []
    }),
    close: async () => {},
    rememberTab: async () => {}
  });
  await nativeProvider.open('sp1');
  await nativeProvider.sheet('gid:1');
  const nativeRes = await nativeProvider.renumberSttMany(['gid:1', 'gid:2']);
  assert.equal(readCalls, 1);
  assert.equal(nativeRes.updatedSheetCount, 1);
  assert.equal(nativeRes.updatedCellCount, 1);
  assert.equal((await nativeProvider.sheet('gid:1')).cells.A6.raw, '2');

  let reads = 0;
  let saves = 0;
  const fallbackProvider = new GoogleSheetProvider({
    open: async () => ({
      sessionId: 's1',
      spreadsheetId: 'sp1',
      title: 'Test',
      sheets: [{ id: 'gid:1', gid: 1, name: '11', visible: true }]
    }),
    readSheet: async () => {
      reads++;
      if (reads === 1) throw Error('Google Sheets vượt giới hạn tần suất gọi API (429).');
      return {
        gid: 1,
        name: '11',
        maxRow: 6,
        maxCol: 6,
        cells: {
          A4: { text: 'STT', raw: 'STT' },
          A5: { text: '1', raw: '1' },
          B5: { text: '01/QĐ', raw: '01/QĐ' },
          A6: { text: '4', raw: '4' },
          B6: { text: '02/QĐ', raw: '02/QĐ' }
        },
        widths: {},
        heights: {},
        merges: [],
        protected: false
      };
    },
    save: async (_sid, ops) => {
      saves++;
      if (saves === 1) throw Error('Google Sheets vượt giới hạn tần suất gọi API (429).');
      return { appliedRequests: ops.length };
    },
    close: async () => {},
    rememberTab: async () => {}
  });
  await fallbackProvider.open('sp1');
  const fbRes = await fallbackProvider.renumberSttMany(['gid:1'], null, { retryDelays: [1] });
  assert.equal(fbRes.updatedSheetCount, 1);
  assert.equal(fbRes.updatedCellCount, 1);
  assert.equal(reads, 2);
  assert.equal(saves, 2);
  assert.equal((await fallbackProvider.sheet('gid:1')).cells.A6.raw, '2');
});

test('GoogleSheetProvider.setColumnsVisibleMany updates native batch endpoint and local width cache cleanly', async () => {
  const calls = [];
  const provider = new GoogleSheetProvider({
    open: async () => ({
      sessionId: 's1',
      spreadsheetId: 'sp1',
      title: 'Test',
      sheets: [
        { id: 'gid:1', gid: 1, name: '11', visible: true },
        { id: 'gid:2', gid: 2, name: '12', visible: true }
      ]
    }),
    readSheet: async (_sid, gid) => ({
      gid,
      name: gid === 1 ? '11' : '12',
      maxRow: 5,
      maxCol: 8,
      cells: {},
      widths: { 7: 70, 8: 124 },
      heights: {},
      merges: [],
      protected: false
    }),
    setColumnsVisibleMany: async (sessionId, sheetIds, cols, visible) => {
      calls.push({ sessionId, sheetIds, cols, visible });
      return {
        updatedSheetCount: 2,
        updatedColumnCount: 4,
        updatedSheets: ['gid:1', 'gid:2'],
        warnings: []
      };
    },
    close: async () => {},
    rememberTab: async () => {}
  });
  await provider.open('sp1');
  await provider.sheet('gid:1');

  const hideRes = await provider.setColumnsVisibleMany(['gid:1', 'gid:2'], [7, 8], false);
  assert.equal(hideRes.updatedSheetCount, 2);
  assert.deepEqual(calls[0], { sessionId: 's1', sheetIds: ['gid:1', 'gid:2'], cols: [7, 8], visible: false });
  assert.equal((await provider.sheet('gid:1')).widths[7], 0);
  assert.equal((await provider.sheet('gid:1')).widths[8], 0);

  const showRes = await provider.setColumnsVisibleMany(['gid:1', 'gid:2'], [7, 8], true);
  assert.equal(showRes.updatedSheetCount, 2);
  assert.equal((await provider.sheet('gid:1')).widths[7], 70);
  assert.equal((await provider.sheet('gid:1')).widths[8], 124);
});

test('GoogleSheetProvider skips merging title row when B1:G3 holds values or overlapping merges and warns', async () => {
  const savedOps = [];
  const provider = new GoogleSheetProvider({
    open: async () => ({
      sessionId: 's1',
      spreadsheetId: 'sp1',
      title: 'Test',
      sheets: [{ id: 'gid:1', gid: 1, name: '4-57-1', visible: true }]
    }),
    readSheet: async () => ({
      gid: 1,
      name: '4-57-1',
      maxRow: 6,
      maxCol: 7,
      cells: {
        A1: { text: 'MỤC LỤC', raw: 'MỤC LỤC', style: {} },
        C1: { text: 'Không đè', raw: 'Không đè', style: {} },
        A2: { text: 'Số HS: 4-57-1', raw: 'Số HS: 4-57-1', style: {} },
        A3: { text: 'Năm: 2016', raw: 'Năm: 2016', style: {} },
        A6: { text: '2', raw: '2', style: {} }
      },
      widths: { 1: 46 },
      heights: { 2: 180 },
      merges: [],
      protected: false
    }),
    save: async (_sid, ops) => {
      savedOps.push(ops);
      return { appliedRequests: ops.length };
    },
    close: async () => {},
    rememberTab: async () => {}
  });
  await provider.open('sp1');
  const res = await provider.formatCatalog('gid:1', {});
  assert.ok(res.warnings.some(w => w.includes('C1')));
  const s1 = await provider.sheet('gid:1');
  assert.deepEqual(s1.merges, [
    { r1: 2, c1: 1, r2: 2, c2: 7 },
    { r1: 3, c1: 1, r2: 3, c2: 7 }
  ]);
  assert.equal(s1.heights[2], undefined);
  await provider.flushRemote();
  assert.deepEqual(savedOps, [[
    { op: 'formatCatalog', sheetId: 'gid:1', lastRow: 6, mergeRows: [2, 3] }
  ]]);
});

test('GoogleSheetProvider supports row/col move, setTabColorsMany, and extended formatCatalog options', async () => {
  const savedOps = [];
  const batchColorCalls = [];
  const provider = new GoogleSheetProvider({
    open: async () => ({
      sessionId: 's1',
      spreadsheetId: 'sp1',
      title: 'Test',
      sheets: [
        { id: 'gid:1', gid: 1, name: '4-57-1', color: '', visible: true },
        { id: 'gid:2', gid: 2, name: '4-57-2', color: '#FF0000', visible: true }
      ]
    }),
    readSheet: async (_sid, gid) => ({
      gid,
      name: gid === 1 ? '4-57-1' : '4-57-2',
      maxRow: 6,
      maxCol: 8,
      cells: {
        A1: { text: 'MỤC LỤC', raw: 'MỤC LỤC', style: {} },
        A5: { text: '1', raw: '1', style: {} },
        B5: { text: '01/QĐ', raw: '01/QĐ', style: {} },
        A6: { text: '2', raw: '2', style: {} },
        B6: { text: '02/QĐ', raw: '02/QĐ', style: {} },
        G5: { text: 'Ghi chú cũ', raw: 'Ghi chú cũ', style: {} }
      },
      widths: { 1: 46, 2: 140 },
      heights: {},
      merges: [],
      protected: false
    }),
    setTabColorsMany: async (sessionId, sheetIds, color) => {
      batchColorCalls.push({ sessionId, sheetIds, color });
      return { updatedIds: ['gid:1'], unchangedIds: [] };
    },
    formatCatalogMany: async (_sid, sheetIds, opts) => {
      savedOps.push({ formatCatalogMany: sheetIds, opts });
      return { formattedSheets: [{ id: 'gid:1', lastRow: 6 }], formattedCount: 1, warnings: [] };
    },
    save: async (_sid, ops) => {
      savedOps.push(ops);
      return { appliedRequests: ops.length };
    },
    close: async () => {},
    rememberTab: async () => {}
  });
  await provider.open('sp1');

  await provider.rows('gid:1', { action: 'move', start: 5, count: 1, dest: 7 });
  let s1 = await provider.sheet('gid:1');
  assert.equal(s1.cells.B5.text, '02/QĐ');
  assert.equal(s1.cells.B6.text, '01/QĐ');
  provider.undo();
  s1 = await provider.sheet('gid:1');
  assert.equal(s1.cells.B5.text, '01/QĐ');

  await provider.cols('gid:1', { action: 'move', start: 1, count: 1, dest: 3 });
  assert.equal((await provider.sheet('gid:1')).cells.A5.text, '01/QĐ');
  provider.undo();

  const colorRes = await provider.setTabColorsMany(['gid:1'], '#000000');
  assert.deepEqual(colorRes.updatedIds, ['gid:1']);
  assert.equal(batchColorCalls[0].color, '#000000');
  assert.equal(provider.info().sheets[0].color, '#000000');

  await provider.formatCatalogMany(['gid:1'], null, {
    blackText: true,
    whiteBackground: true,
    clearNotes: true,
    extraCols: 'hide'
  });
  const afterFmt = await provider.sheet('gid:1');
  assert.equal(afterFmt.cells.G5.text, '');
  assert.equal(afterFmt.cells.G5.style.color, '#000000');
  assert.equal(afterFmt.widths[8], 0);
});
