import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import {
  CATALOG_COLUMN_WIDTHS, CATALOG_FORMAT_DEFAULTS, CATALOG_FORMAT_STORAGE_KEY, CATALOG_STANDARD,
  catalogFormatBrief, catalogFormatChanges, catalogFormatOptionsSummary, eligibleTabs, groupCounts,
  loadCatalogFormatOptions, normalizeCatalogFormatOptions, quickCatalogFormatStatus, resultGroup,
  sameCatalogFormatOptions, saveCatalogFormatOptions, toggleTab
} from '../src/lib/catalog-format.js';
import { reservedKeys, validScroll } from '../src/lib/keys.js';
import { GoogleSheetClient } from '../src/lib/gsheet-client.js';

const read = p => readFileSync(new URL('../' + p, import.meta.url), 'utf8');

const report = {
  sheetTitle: '12-34', columnCount: 7, lastRow: 40, dataRows: 36, fixedCount: 3,
  fixedCells: ['C5', 'F5', 'C9'], removedRows: [12], trimmedRows: 960, trimmedCols: 19,
  mergedTitleRows: [1, 2, 3], unmerged: 1, warnings: ['Hàng 2 có dữ liệu ở cột B trở đi; không gộp ô tiêu đề.'], applied: false,
};

test('catalog format describes the shared template once and lists changes per sheet', () => {
  assert.deepEqual(CATALOG_COLUMN_WIDTHS, [46, 140, 100, 310, 110, 75, 70]);
  const standard = CATALOG_STANDARD.join('\n');
  assert.match(standard, /chữ đen tuyền \(#000000\)/);
  assert.match(standard, /46 \/ 140 \/ 100 \/ 310 \/ 110 \/ 75 \/ 70 px/);
  const text = catalogFormatChanges(report).join('\n');
  assert.match(text, /Ghi lại 3 ô thành chữ.*C5, F5, C9$/m);
  assert.match(text, /Xóa 1 hàng trống giữa bảng: hàng 12/);
  assert.match(text, /Cắt 960 hàng và 19 cột/);
  assert.match(text, /Gộp ô tiêu đề hàng 1, 2, 3 \(A:G\)/);
  assert.match(text, /Bỏ 1 vùng gộp/);
  assert.match(catalogFormatChanges({ ...report, fixedCount: 50 })[0], /C9…$/);
  assert.doesNotMatch(text, /Ẩn/);
  assert.match(catalogFormatChanges({ ...report, hiddenCols: 2 }).join('\n'), /Ẩn 2 cột từ H trở đi/);
  assert.equal(catalogFormatBrief({ dataRows: 5, hiddenCols: 1 }), '5 dòng · ẩn 1 cột từ H');
  assert.doesNotMatch(text, /Hiện lại/);
  assert.match(catalogFormatChanges({ ...report, shownCols: 2 }).join('\n'), /Hiện lại 2 cột đang ẩn từ H trở đi/);
  assert.equal(catalogFormatBrief({ dataRows: 5, shownCols: 1 }), '5 dòng · hiện lại 1 cột từ H');
  assert.doesNotMatch(text, /Ghi chú/);
  assert.match(catalogFormatChanges({ ...report, clearedNotes: 4 }).join('\n'), /Xóa nội dung 4 ô ở cột Ghi chú/);
  assert.equal(catalogFormatBrief({ dataRows: 5, clearedNotes: 4 }), '5 dòng · xóa 4 ghi chú');
  assert.match(read('src/lib/CatalogFormatDialog.svelte'), /bind:checked=\{clearNotes\}/);
  assert.match(read('src/lib/CatalogFormatDialog.svelte'), /bind:checked=\{hideExtraCols\}/);
  assert.match(read('src/lib/CatalogFormatDialog.svelte'), /bind:checked=\{showExtraCols\}/);
  assert.match(read('src-tauri/src/gsheet_catalog.rs'), /merges,data\(startRow,startColumn,columnMetadata\(hiddenByUser\),rowData/);
  assert.equal(catalogFormatBrief(report), '36 dòng · 3 ô sửa về chữ · xóa 1 hàng trống');
  assert.equal(catalogFormatBrief({ dataRows: 5, fixedCount: 0, removedRows: [] }), '5 dòng · chỉ chỉnh định dạng');
});

test('results are grouped so that warnings, wrong templates and unfinished sheets stand out', () => {
  assert.equal(resultGroup({ status: 'ok', report: { warnings: [] } }), 'ready');
  assert.equal(resultGroup({ status: 'ok', report }), 'warn');
  assert.equal(resultGroup({ status: 'cancelled' }), 'pending');
  const results = new Map([['1', { status: 'skipped' }], ['2', { status: 'error' }]]);
  assert.deepEqual(groupCounts([{ id: '1' }, { id: '2' }, { id: '3' }], results),
    { all: 3, ready: 0, warn: 0, skipped: 1, error: 1, pending: 1 });
});

test('sheet picker filters tabs and shift-click applies to the whole visible run', () => {
  const tabs = [{ id: 'a', name: '12-01' }, { id: 'b', name: 'Mẫu' }, { id: 'c', name: '12-02', hidden: true }, { id: 'd', name: '13-01' }];
  const ids = list => [...list].map(t => t.id ?? t);
  assert.deepEqual(ids(eligibleTabs(tabs)), ['a', 'c', 'd']);
  assert.deepEqual(ids(eligibleTabs(tabs, { skipHidden: true })), ['a', 'd']);
  assert.deepEqual(ids(eligibleTabs(tabs, { digitsOnly: false, query: ' mẪu ' })), ['b']);
  const visible = eligibleTabs(tabs);
  assert.deepEqual(ids(toggleTab(new Set(), visible, 'd', true, { shift: true, anchor: 'a' })), ['a', 'c', 'd']);
  assert.deepEqual(ids(toggleTab(new Set(['a', 'c', 'd']), visible, 'a', false, { shift: true, anchor: 'c' })), ['d']);
  // Mốc cũ đã bị bộ lọc ẩn đi: chỉ đổi đúng tab vừa bấm.
  assert.deepEqual(ids(toggleTab(new Set(), visible, 'd', true, { shift: true, anchor: 'b' })), ['d']);
  // Lọc theo màu tab: rỗng / #FFFFFF là chưa có màu.
  const coloredTabs = [
    { id: '1', name: '1-1', color: '#000000' },
    { id: '2', name: '1-2', color: '#FF0000' },
    { id: '3', name: '1-3', color: '' },
    { id: '4', name: '1-4', color: '#FFFFFF' },
  ];
  assert.deepEqual(ids(eligibleTabs(coloredTabs, { tabColors: ['#000000'] })), ['1']);
  assert.deepEqual(ids(eligibleTabs(coloredTabs, { tabColors: [''] })), ['3', '4']);
  assert.deepEqual(ids(eligibleTabs(coloredTabs, { tabColors: ['#000000', '#ff0000'] })), ['1', '2']);
});

test('formatCatalog previews without writing, then applies and reloads the tab', async () => {
  const calls = [];
  const meta = { spreadsheetId: '1AbC_dEf-1234567890', name: 'Mục lục', active: '10', readOnly: false, sheets: [{ id: '10', name: '12-34' }] };
  const api = {
    async gsheetOpen() { calls.push('open'); return structuredClone(meta); },
    async gsheetReadSheet(_, id) { calls.push('read'); return { id, name: '12-34', maxRow: 40, maxCol: 7, cells: {}, merges: [] }; },
    async gsheetUpdateCells() { return {}; },
    async gsheetFormatCatalog(spreadsheetId, sheetId, title, options, apply) {
      calls.push(['format', spreadsheetId, sheetId, title, apply]);
      return { ...report, applied: apply };
    },
  };
  const client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('https://docs.google.com/spreadsheets/d/1AbC_dEf-1234567890/edit');
  await client.sheet('10');
  calls.length = 0;
  const preview = await client.formatCatalog('10');
  assert.equal(preview.applied, false);
  assert.deepEqual(calls, [['format', '1AbC_dEf-1234567890', '10', '12-34', false]]);
  calls.length = 0;
  const done = await client.formatCatalog('10', { apply: true });
  assert.equal(done.report.applied, true);
  assert.equal(done.sheet.maxRow, 40);
  assert.deepEqual(calls, [['format', '1AbC_dEf-1234567890', '10', '12-34', true], 'open', 'read']);
  assert.equal(client.structureBusy, false);
  client.close();
});

test('catalog format command is registered and wired into the toolbar', () => {
  assert.match(read('src/lib/gsheet-api.js'), /invoke\('gsheet_format_catalog',\s*\{ spreadsheetId, sheetId, sheetTitle, options, apply \}\)/);
  assert.match(read('src-tauri/src/desktop.rs'), /tauri::generate_handler!\[[^\]]*\bgsheet_format_catalog\b/);
  const pane = read('src/lib/ExcelPane.svelte');
  assert.match(pane, /if\(kind==='catalogFormat'\)\{\s*openCatalogFormat\(\);/);
  assert.ok(pane.includes('<CatalogFormatDialog'));
  assert.ok(pane.includes("class:gsheet={!!info.liveSync}"));
  assert.ok(read('src/App.svelte').includes("onclick={()=>openCatalogTool('catalogFormat')}"));
});

test('ExcelPane accepts every tool offered by the catalog menu', () => {
  const menu = read('src/App.svelte');
  const tools = new Set(Array.from(menu.matchAll(/openCatalogTool\('([^']+)'\)/g), match => match[1]));
  assert.ok(tools.has('catalogFormat'));
  assert.ok(tools.has('duplexPrint'));

  const pane = read('src/lib/ExcelPane.svelte');
  const allowed = pane.match(/\[([^\]]+)\]\.includes\(kind\)/)?.[1];
  for (const tool of tools) {
    assert.ok(allowed?.includes(`'${tool}'`), `ExcelPane rejects menu tool ${tool}`);
  }
});

test('Ctrl+Alt+F quick catalog format uses safe defaults, formats clear status messages, and is wired', () => {
  assert.deepEqual(CATALOG_FORMAT_DEFAULTS, {
    removeEmptyRows: true,
    trimGrid: true,
    blackText: true,
    whiteBackground: false,
    hideExtraCols: false,
    showExtraCols: false,
    clearNotes: false,
  });
  assert.equal(reservedKeys.has('Mod+Alt+F'), true);
  assert.equal(validScroll('Mod+Alt+F'), false);

  const gsOk = quickCatalogFormatStatus('12-34', { status: 'ok', report: { ...report, warnings: [] } }, true);
  assert.equal(gsOk.ok, true);
  assert.match(gsOk.text, /Đã format nhanh sheet “12-34”: 36 dòng · 3 ô sửa về chữ · xóa 1 hàng trống\./);
  assert.doesNotMatch(gsOk.text, /Ctrl\+S/);

  const localWarn = quickCatalogFormatStatus('12-34', { status: 'ok', report }, false);
  assert.equal(localWarn.ok, true);
  assert.match(localWarn.text, /1 lưu ý:/);
  assert.match(localWarn.text, /Ctrl\+S để lưu, Ctrl\+Z để hoàn tác/);

  const skipped = quickCatalogFormatStatus('DANH MỤC', { status: 'skipped', message: 'Thiếu tiêu đề STT ở ô A4.' }, true);
  assert.equal(skipped.ok, false);
  assert.match(skipped.text, /Không format nhanh được sheet “DANH MỤC”.*STT/);

  const failed = quickCatalogFormatStatus('12-34', { status: 'error', message: 'Mất kết nối.' }, true);
  assert.equal(failed.ok, false);
  assert.match(failed.text, /Lỗi format nhanh sheet “12-34”: Mất kết nối\./);

  const empty = quickCatalogFormatStatus('12-34', null, true);
  assert.equal(empty.ok, false);

  assert.match(read('src/App.svelte'), /code==='Mod\+Alt\+F'/);
  assert.doesNotMatch(read('src/App.svelte'), /onclick=\{quickFormatCatalog\}/);
  assert.match(read('src/App.svelte'), /text="Chuẩn hóa…" shortcut=\{mod\+'\+Alt\+F'\}/);
  assert.match(read('src/lib/ExcelPane.svelte'), /export async function quickFormatCatalog\(customOptions=null\)/);
  assert.match(read('src/lib/ExcelPane.svelte'), /onquickformat=\{opts=>fire\(quickFormatCatalog\(opts\)\)\}/);
  assert.match(read('src/lib/CatalogFormatDialog.svelte'), /Lưu cấu hình/);
  assert.match(read('src/lib/CatalogFormatDialog.svelte'), /Format nhanh sheet này/);
});

test('saved catalog format options persist, normalize mutual exclusions, and fall back safely', () => {
  const store = new Map();
  const storage = {
    getItem: k => (store.has(k) ? store.get(k) : null),
    setItem: (k, v) => store.set(k, String(v)),
  };
  assert.deepEqual(loadCatalogFormatOptions(storage), CATALOG_FORMAT_DEFAULTS);

  const saved = saveCatalogFormatOptions({
    removeEmptyRows: false,
    trimGrid: true,
    blackText: false,
    whiteBackground: true,
    hideExtraCols: true,
    showExtraCols: true, // conflict: hideExtraCols wins
    clearNotes: true,
  }, storage);
  assert.equal(saved.hideExtraCols, true);
  assert.equal(saved.showExtraCols, false);
  assert.equal(saved.whiteBackground, true);
  assert.equal(saved.clearNotes, true);
  assert.equal(store.has(CATALOG_FORMAT_STORAGE_KEY), true);
  assert.equal(sameCatalogFormatOptions(loadCatalogFormatOptions(storage), saved), true);
  assert.match(catalogFormatOptionsSummary(saved), /cắt thừa · ẩn cột H\+ · nền trắng · xóa ghi chú/);

  storage.setItem(CATALOG_FORMAT_STORAGE_KEY, '{bad-json');
  assert.deepEqual(loadCatalogFormatOptions(storage), CATALOG_FORMAT_DEFAULTS);
  assert.deepEqual(normalizeCatalogFormatOptions(null), CATALOG_FORMAT_DEFAULTS);
});
