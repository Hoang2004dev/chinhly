import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import {
  QUICK_TAB_COLORS,
  defaultTargetForSource,
  filterTabsBySource,
  formatBatchTabColorResult,
  normalizeTargetColor,
  planTabColorUpdate,
  sameStoredTabColor,
  summarizeSourceColors,
  targetColorLabel,
} from '../src/lib/batch-tab-colors.js';
import { WorkbookModel } from '../src/lib/workbook-model.js';
import { LocalWorkbookProvider } from '../src/lib/services/sheet-provider.js';
import { GoogleSheetClient } from '../src/lib/gsheet-client.js';

const read = (p) => readFileSync(new URL('../' + p, import.meta.url), 'utf8');

test('batch-tab-colors summarizes exact colors, color families and multi-shade detection', () => {
  const tabs = [
    { id: '1', name: '1-01', color: '#ff0000' },
    { id: '2', name: '1-02', color: '#FF0000' },
    { id: '3', name: '1-03', color: '#ea4335' },
    { id: '4', name: '1-04', color: '#000000' },
    { id: '5', name: '1-05', color: '' },
    { id: '6', name: '1-06', color: '#FFFFFF' },
  ];

  const stats = summarizeSourceColors(tabs);
  assert.equal(stats.total, 6);
  assert.equal(stats.uncoloredCount, 2);
  assert.equal(stats.coloredCount, 4);
  assert.equal(stats.hasMultipleShades, true);
  assert.deepEqual(
    stats.exact.map((c) => [c.key, c.count]),
    [
      ['#FF0000', 2],
      ['#000000', 1],
      ['#EA4335', 1],
    ]
  );
  assert.deepEqual(
    stats.families.map((f) => [f.family, f.count, f.shades]),
    [
      ['red', 3, ['#EA4335', '#FF0000']],
      ['black', 1, ['#000000']],
    ]
  );

  const singleShade = summarizeSourceColors([
    { id: '1', name: '1-01', color: '#FF0000' },
    { id: '2', name: '1-02', color: '#00B050' },
  ]);
  assert.equal(singleShade.hasMultipleShades, false);
});

test('filterTabsBySource and planTabColorUpdate handle quick color replacement and clear', () => {
  const tabs = [
    { id: '1', name: '1-01', color: '#ff0000' },
    { id: '2', name: '1-02', color: '#ea4335' },
    { id: '3', name: '1-03', color: '#00b050' },
    { id: '4', name: '1-04', color: '' },
  ];

  assert.deepEqual(
    filterTabsBySource(tabs, 'color:#FF0000').map((t) => t.id),
    ['1']
  );
  assert.deepEqual(
    filterTabsBySource(tabs, 'family:red').map((t) => t.id),
    ['1', '2']
  );
  assert.deepEqual(
    filterTabsBySource(tabs, 'uncolored').map((t) => t.id),
    ['4']
  );
  assert.deepEqual(
    filterTabsBySource(tabs, 'colored', '03').map((t) => t.id),
    ['3']
  );

  const plan = planTabColorUpdate(tabs, new Set(['1', '3', '4']), '#00b050');
  assert.equal(plan.targetColor, '#00B050');
  assert.deepEqual(plan.toChange.map((t) => t.id), ['1', '4']);
  assert.deepEqual(plan.alreadyTarget.map((t) => t.id), ['3']);
  assert.deepEqual(plan.items, [
    { id: '1', name: '1-01', color: '#FF0000' },
    { id: '4', name: '1-04', color: '' },
  ]);

  const clearPlan = planTabColorUpdate(tabs, new Set(['1', '4']), '');
  assert.deepEqual(clearPlan.toChange.map((t) => t.id), ['1']);
  assert.deepEqual(clearPlan.alreadyTarget.map((t) => t.id), ['4']);

  assert.equal(defaultTargetForSource('color:#000000'), '');
  assert.equal(defaultTargetForSource('family:black'), '');
  assert.equal(defaultTargetForSource('color:#FF0000'), '#000000');
  assert.equal(normalizeTargetColor('#00b050'), '#00B050');
  assert.equal(normalizeTargetColor(''), '');
  assert.throws(() => normalizeTargetColor('invalid'), /không hợp lệ/);
  assert.equal(sameStoredTabColor('#ff0000', '#FF0000'), true);
  assert.equal(sameStoredTabColor('#FFFFFF', ''), false);
  assert.match(targetColorLabel(''), /Bỏ màu/);
  assert.ok(QUICK_TAB_COLORS.some((c) => c.hex === '#000000'));
  assert.ok(QUICK_TAB_COLORS.some((c) => c.hex === ''));
});

test('formatBatchTabColorResult reports updated, kept, skipped and local save hint', () => {
  const localNotes = formatBatchTabColorResult(
    { updated: ['1-01', '1-02'], unchanged: ['1-03'], kept: ['1-04'], skipped: ['1-05'] },
    '#00B050',
    { local: true }
  );
  assert.match(localNotes[0], /Đã đổi màu 2 tab/);
  assert.match(localNotes[0], /Ctrl\+S/);
  assert.match(localNotes[1], /1 tab đã ở đúng màu đích/);
  assert.match(localNotes[2], /1-04/);
  assert.match(localNotes[3], /1-05/);

  const clearNotes = formatBatchTabColorResult(
    { updated: ['1-01'], unchanged: [], kept: [], skipped: [] },
    '',
    { local: false }
  );
  assert.equal(clearNotes.length, 1);
  assert.match(clearNotes[0], /Đã bỏ màu 1 tab/);
  assert.doesNotMatch(clearNotes[0], /Ctrl\+S/);
});

test('WorkbookModel.setTabColors updates multiple tabs atomically with undo, redo, hidden tabs and export round-trip', async () => {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  zip.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="1-01" sheetId="1" r:id="rId1"/><sheet name="1-02" sheetId="2" r:id="rId2"/><sheet name="1-03" sheetId="3" state="hidden" r:id="rId3"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file('xl/styles.xml', '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs></styleSheet>');
  zip.file('xl/worksheets/sheet1.xml', '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><tabColor rgb="FFFF0000"/></sheetPr><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>STT</t></is></c></row></sheetData></worksheet>');
  zip.file('xl/worksheets/sheet2.xml', '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><tabColor rgb="FF00B050"/></sheetPr><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>STT</t></is></c></row></sheetData></worksheet>');
  zip.file('xl/worksheets/sheet3.xml', '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>STT</t></is></c></row></sheetData></worksheet>');

  const model = new WorkbookModel();
  await model.open(await zip.generateAsync({ type: 'uint8array' }));
  const tabs = await model.printTabs();
  assert.equal(tabs.length, 3);
  const [t0, t1, t2] = tabs;
  assert.equal(t0.color.toUpperCase(), '#FF0000');
  assert.equal(t1.color.toUpperCase(), '#00B050');
  assert.equal(t2.color, '');
  assert.equal(t2.hidden, true);

  // Batch change t0 (#FF0000) and hidden t2 (uncolored) to #000000, while t1 has mismatched expected color.
  const res = await model.setTabColors(
    [
      { id: t0.id, name: t0.name, color: '#ff0000' },
      { id: t0.id, name: t0.name, color: '#ff0000' },
      { id: t1.id, name: t1.name, color: '#FF0000' },
      { id: t2.id, name: t2.name, color: '' },
      { id: 'missing-id', name: 'KhongTonTai', color: '' },
    ],
    '#000000'
  );
  assert.deepEqual(res.updated, ['1-01', '1-03']);
  assert.deepEqual(res.kept, ['1-02']);
  assert.deepEqual(res.skipped, ['KhongTonTai']);
  assert.deepEqual(res.unchanged, []);

  let after = await model.printTabs();
  assert.equal(after[0].color, '#000000');
  assert.equal(after[1].color.toUpperCase(), '#00B050');
  assert.equal(after[2].color, '#000000');

  // Single undo restores all changed tabs at once.
  model.undo();
  after = await model.printTabs();
  assert.equal(after[0].color.toUpperCase(), '#FF0000');
  assert.equal(after[2].color, '');

  // Single redo reapplies and persists on export.
  model.redo();
  const exported = new WorkbookModel();
  await exported.open(await model.exportBytes());
  const roundTripped = await exported.printTabs();
  assert.equal(roundTripped[0].color.toUpperCase(), '#000000');
  assert.equal(roundTripped[2].color.toUpperCase(), '#000000');

  // Clear batch back to uncolored.
  const cleared = await model.setTabColors(
    [
      { id: t0.id, name: t0.name, color: '#000000' },
      { id: t2.id, name: t2.name, color: '#000000' },
    ],
    ''
  );
  assert.deepEqual(cleared.updated, ['1-01', '1-03']);
  assert.equal((await model.printTabs())[0].color, '');

  // Rejects invalid colors.
  await assert.rejects(() => model.setTabColors([], 'not-a-color'), /Màu tab không hợp lệ/);
});

test('LocalWorkbookProvider delegates setTabColors', async () => {
  const calls = [];
  const provider = new LocalWorkbookProvider({
    setTabColors: async (items, color) => {
      calls.push([items, color]);
      return { updated: ['1-01'], unchanged: [], kept: [], skipped: [] };
    },
  });
  const items = [{ id: '1', name: '1-01', color: '#FF0000' }];
  const res = await provider.setTabColors(items, '#00B050');
  assert.deepEqual(res.updated, ['1-01']);
  assert.deepEqual(calls, [[items, '#00B050']]);
});

test('GoogleSheetClient.setTabColors calls gsheetBatchTabColors and syncs tab colors', async () => {
  const calls = [];
  let openedColors = ['#FF0000', '#FF0000', ''];
  const api = {
    gsheetOpen: async () => ({
      spreadsheetId: 'sheet-123',
      name: 'Ho so',
      active: '1',
      readOnly: false,
      sheets: [
        { id: '1', name: '1-01', color: openedColors[0] },
        { id: '2', name: '1-02', color: openedColors[1] },
        { id: '3', name: '1-03', color: openedColors[2] },
      ],
    }),
    gsheetReadSheet: async (_sid, id, title) => ({
      id,
      name: title,
      color: openedColors[Number(id) - 1],
      maxRow: 10,
      maxCol: 8,
      cells: {},
      widths: {},
      heights: {},
      merges: [],
    }),
    gsheetBatchTabColors: async (spreadsheetId, items, targetColor) => {
      calls.push({ spreadsheetId, items, targetColor });
      openedColors = ['#00B050', '#00B050', ''];
      return { updated: ['1-01', '1-02'], unchanged: [], kept: [], skipped: [] };
    },
  };

  const client = new GoogleSheetClient(api, { pollMs: 0, prefetchTabs: false });
  await client.open('https://docs.google.com/spreadsheets/d/sheet-123/edit');
  await client.sheet('1');

  const res = await client.setTabColors(
    [
      { id: '1', name: '1-01', color: '#FF0000' },
      { id: '2', name: '1-02', color: '#FF0000' },
    ],
    '#00b050'
  );
  assert.deepEqual(res.updated, ['1-01', '1-02']);
  assert.equal(calls.length, 1);
  assert.equal(calls[0].targetColor, '#00B050');
  assert.equal(client.meta.sheets[0].color, '#00B050');
  assert.equal(client.meta.sheets[1].color, '#00B050');
  assert.equal(client.sheets.get('1').color, '#00B050');
  client.close();
});

test('batch tab color command and UI entry points are registered and wired', () => {
  assert.match(
    read('src/lib/gsheet-api.js'),
    /invoke\('gsheet_batch_tab_colors',\s*\{ spreadsheetId, items, targetColor \}\)/
  );
  assert.match(
    read('src-tauri/src/desktop.rs'),
    /tauri::generate_handler!\[[^\]]*\bgsheet_batch_tab_colors\b/
  );
  assert.ok(read('src/App.svelte').includes("onclick={()=>openCatalogTool('batchTabColor')}"));
  const pane = read('src/lib/ExcelPane.svelte');
  assert.ok(pane.includes('<BatchTabColorDialog'));
  assert.ok(pane.includes("if(kind==='batchTabColor')"));
  assert.ok(read('src/lib/excel/ExcelDialogs.svelte').includes('Đổi màu nhiều tab…'));
  assert.ok(read('src/lib/excel/ExcelDialogs.svelte').includes('Đổi màu hàng loạt…'));
});
