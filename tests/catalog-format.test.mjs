import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { catalogFormatSummary, catalogFormatDone, CATALOG_COLUMN_WIDTHS } from '../src/lib/catalog-format.js';
import { GoogleSheetClient } from '../src/lib/gsheet-client.js';

const read = p => readFileSync(new URL('../' + p, import.meta.url), 'utf8');

const report = {
  sheetTitle: '12-34', columnCount: 7, lastRow: 40, dataRows: 36, fixedCount: 3,
  fixedCells: ['C5', 'F5', 'C9'], removedRows: [12], trimmedRows: 960, trimmedCols: 19,
  mergedTitleRows: [1, 2, 3], unmerged: 1, warnings: ['Hàng 2 có dữ liệu ở cột B trở đi; không gộp ô tiêu đề.'], applied: false,
};

test('catalog format summary lists every planned change and warning', () => {
  assert.deepEqual(CATALOG_COLUMN_WIDTHS, [46, 140, 100, 310, 110, 75, 70]);
  const text = catalogFormatSummary(report);
  assert.match(text, /36 dòng dữ liệu \(hàng 5–40\)/);
  assert.match(text, /46 \/ 140 \/ 100 \/ 310 \/ 110 \/ 75 \/ 70 px/);
  assert.match(text, /Ghi lại 3 ô thành chữ.*C5, F5, C9/);
  assert.match(text, /Xóa 1 hàng trống giữa bảng: 12/);
  assert.match(text, /Cắt bỏ 960 hàng và 19 cột/);
  assert.match(text, /Gộp tiêu đề hàng 1, 2, 3 \(A:G\)/);
  assert.match(text, /Lưu ý:\n– Hàng 2/);
  assert.match(catalogFormatDone(report), /^Đã chuẩn hóa sheet 12-34 · 3 ô chuyển về chữ · xóa 1 hàng trống/);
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
  assert.ok(pane.includes('onformatcatalog={openCatalogFormat}'));
  assert.ok(pane.includes('<CatalogFormatDialog'));
  assert.ok(pane.includes("class:gsheet={!!info.liveSync}"));
  assert.ok(read('src/lib/excel/ExcelFormatBar.svelte').includes('on:click={onformatcatalog}'));
});
