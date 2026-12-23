import test from 'node:test';
import assert from 'node:assert/strict';
import {
  tabsInRange, runCatalogBatch, cleanError, batchCounts, formatDuration, RATE_LIMIT_WAITS
} from '../src/lib/catalog-batch.js';
import { GoogleSheetClient } from '../src/lib/gsheet-client.js';

const tabs = [
  { id: '1', name: '12-01' }, { id: '2', name: 'Mẫu scan' }, { id: '3', name: '12-02', hidden: true },
  { id: '4', name: '12-03' }, { id: '5', name: '13-01' },
];
const report = (extra = {}) => ({ sheetTitle: 'x', dataRows: 3, fixedCount: 1, removedRows: [], warnings: [], ...extra });

test('range keeps sheet order, swaps reversed ends and applies filters', () => {
  assert.deepEqual(tabsInRange(tabs, '1', '4').map(t => t.id), ['1', '3', '4']);
  assert.deepEqual(tabsInRange(tabs, '4', '1').map(t => t.id), ['1', '3', '4']);
  assert.deepEqual(tabsInRange(tabs, '1', '4', { skipHidden: true }).map(t => t.id), ['1', '4']);
  assert.deepEqual(tabsInRange(tabs, '1', '5', { digitsOnly: false }).length, 5);
  assert.deepEqual(tabsInRange(tabs, '1', 'x'), []);
  assert.deepEqual(cleanError(Error('NOT_CATALOG: sai mẫu')), { code: 'NOT_CATALOG', message: 'sai mẫu' });
  assert.equal(formatDuration(125), '2 phút 05 giây');
});

test('batch paces requests, waits on rate limit, skips wrong templates and continues', async () => {
  const slept = [], calls = [], events = [];
  let rateHits = 0;
  const results = await runCatalogBatch({
    tabs: tabs.filter(t => t.id !== '2'),
    paceMs: 1000,
    sleep: async ms => { slept.push(ms); },
    onProgress: e => events.push(e.phase),
    call: async tab => {
      calls.push(tab.id);
      if (tab.id === '3' && rateHits++ === 0) throw Error('RATE_LIMIT: chậm lại');
      if (tab.id === '4') throw Error('NOT_CATALOG: A4 không phải STT');
      return report();
    },
  });
  assert.deepEqual(results.map(r => r.status), ['ok', 'ok', 'skipped', 'ok']);
  assert.deepEqual(calls, ['1', '3', '3', '4', '5']);
  assert.ok(events.includes('wait'));
  // 20s rate-limit wait in 500ms slices plus 3 pauses of 1000ms in 500ms slices.
  assert.equal(slept.reduce((a, b) => a + b, 0), RATE_LIMIT_WAITS[0] + 3000);
  assert.equal(batchCounts([{ status: 'ok', report: report({ clearedNotes: 4 }) }]).notes, 4);
  assert.deepEqual(batchCounts(results), { ok: 3, skipped: 1, error: 0, cancelled: 0, fixed: 3, removed: 0, notes: 0, warnings: 0 });
});

test('unknown write outcome or cancel stops the remaining tabs', async () => {
  const stopped = await runCatalogBatch({
    tabs, apply: true, sleep: async () => {},
    call: async tab => { if (tab.id === '2') throw Error('OUTCOME_UNKNOWN: mạng rớt'); return report(); },
  });
  assert.deepEqual(stopped.map(r => r.status), ['ok', 'error', 'cancelled', 'cancelled', 'cancelled']);
  let cancel = false;
  const cancelled = await runCatalogBatch({
    tabs, sleep: async () => {}, isCancelled: () => cancel,
    call: async () => { cancel = true; return report(); },
  });
  assert.deepEqual(batchCounts(cancelled).cancelled, 4);
});

test('client applies a tab range once, blocks edits meanwhile and reloads the active tab', async () => {
  const meta = { spreadsheetId: '1AbC_dEf-1234567890', name: 'Mục lục', active: '1', readOnly: false, sheets: [{ id: '1', name: '12-01' }, { id: '4', name: '12-03' }] };
  const calls = [];
  let client;
  const api = {
    async gsheetOpen() { calls.push('open'); return structuredClone(meta); },
    async gsheetReadSheet(_, id) { calls.push('read:' + id); return { id, name: '12-01', maxRow: 10, maxCol: 7, cells: {}, merges: [] }; },
    async gsheetUpdateCells() { return {}; },
    async gsheetFormatCatalog(sid, id, name, options, apply) {
      assert.equal(client.structureBusy, apply);
      calls.push(['fmt', id, apply, options.trimGrid, options.blackText]);
      return report({ sheetTitle: name, applied: apply });
    },
  };
  client = new GoogleSheetClient(api, { pollMs: 0 });
  await client.open('https://docs.google.com/spreadsheets/d/1AbC_dEf-1234567890/edit');
  await client.sheet('1');
  calls.length = 0;
  const range = [{ id: '1', name: '12-01' }, { id: '3', name: '12-02', hidden: true }];
  const options = { trimGrid: true, blackText: false };
  const preview = await client.formatCatalogTabs(range, { options, sleep: async () => {} });
  assert.equal(preview.results.length, 2);
  assert.equal(preview.info, undefined);
  assert.deepEqual(calls, [['fmt', '1', false, true, false], ['fmt', '3', false, true, false]]);
  calls.length = 0;
  const out = await client.formatCatalogTabs(range, { apply: true, options, sleep: async () => {} });
  assert.deepEqual(calls, [['fmt', '1', true, true, false], ['fmt', '3', true, true, false], 'open', 'read:1']);
  assert.equal(out.sheet.id, '1');
  assert.equal(client.structureBusy, false);
  client.close();
});
