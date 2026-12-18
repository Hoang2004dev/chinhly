import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { PDFDocument } from 'pdf-lib';
import {
  DUPLEX_FILTERS, colorType, isPrintableName, printableTabs, countByColor, filterTabs, verifySelection,
  exportDuplexBatch, mergeDuplex, duplexLogLine, duplexFileName, duplexSummary, formatEta
} from '../src/lib/duplex-print.js';

const read = p => readFileSync(new URL('../' + p, import.meta.url), 'utf8');

async function pdfWith(pages, size = [595.28, 841.89]) {
  const doc = await PDFDocument.create();
  for (let i = 0; i < pages; i++) doc.addPage(size);
  return doc.save();
}

const tabs = [
  { id: '1', name: '1-01', color: '#ff0000', hidden: false },
  { id: '2', name: 'Mẫu scan', color: '#FF0000', hidden: false },
  { id: '3', name: '1-02', color: '', hidden: true },
  { id: '4', name: '1-03', color: '#34A853', hidden: false },
  { id: '5', name: '2-01', color: '#EA3323', hidden: false },
  { id: '6', name: '2-02', color: '#FFFF00', hidden: false },
];

test('tab colours and names are classified like the Apps Script', () => {
  assert.equal(colorType('#ea3323'), 'red');
  assert.equal(colorType('#FFFFFF'), 'white');
  assert.equal(colorType(''), 'white');
  assert.equal(colorType('#00b050'), 'green');
  assert.equal(colorType('#123456'), 'other');
  assert.ok(isPrintableName('12-03'));
  assert.ok(!isPrintableName(' 12-03'));
  assert.ok(!isPrintableName('Mẫu scan'));

  const list = printableTabs(tabs);
  assert.deepEqual(list.map(t => t.name), ['1-01', '1-02', '1-03', '2-01', '2-02']);
  assert.deepEqual(countByColor(list), { all: 5, red: 2, white: 1, green: 1, other: 1 });
  assert.deepEqual(filterTabs(list).map(t => t.id), ['1', '5']);
  assert.deepEqual(filterTabs(list, 'all', '2-').map(t => t.id), ['5', '6']);
  assert.equal(filterTabs(list, 'white')[0].hidden, true);
});

test('selection is rejected when a sheet was renamed or removed', () => {
  const list = printableTabs(tabs);
  assert.throws(() => verifySelection([list[0]], printableTabs([{ ...tabs[0], name: '1-01 moi' }])), /Tên sheet đã thay đổi/);
  assert.throws(() => verifySelection([list[0]], []), /Không tìm thấy sheet/);
  assert.equal(verifySelection([list[0]], printableTabs([{ ...tabs[0], color: '#FFFFFF' }]))[0].colorType, 'white');
});

test('odd-page records get one blank page so every record starts on a front side', async () => {
  const logs = [];
  const merged = await mergeDuplex([
    { name: '1-01', bytes: await pdfWith(3) },
    { name: '1-02', bytes: await pdfWith(2) },
    { name: '1-03', bytes: await pdfWith(1, [600, 400]) },
  ], PDFDocument, e => logs.push(duplexLogLine(e)));
  assert.equal(merged.originalPages, 6);
  assert.equal(merged.blankPages, 2);
  assert.equal(merged.totalPages, 8);
  assert.equal(merged.sheets, 4);
  assert.deepEqual(logs, [
    '1-01 | 3 trang | Thêm 1 trang trắng',
    '1-02 | 2 trang | Không cần thêm trang trắng',
    '1-03 | 1 trang | Thêm 1 trang trắng',
  ]);
  const out = await PDFDocument.load(merged.bytes);
  assert.equal(out.getPageCount(), 8);
  // Each record starts on an odd (front) page: 1, 5, 7.
  const blank = out.getPage(7).getSize();
  assert.deepEqual([blank.width, blank.height], [600, 400]);
  const text = duplexSummary({ selected: 3, merged, colors: { cleared: ['1-01'], kept: [], skipped: [] }, nonRed: 2, redLeft: 0 });
  assert.match(text, /Trang trắng đã chèn: 2/);
  assert.match(text, /Số tờ giấy in hai mặt: 4/);
  assert.match(text, /Số sheet giữ nguyên màu: 2/);
  assert.equal(duplexFileName('Mục lục 2026', 3), 'IN_2_MAT - Mục lục 2026 - 3 HO SO.pdf');
});

test('an empty export aborts the whole merge', async () => {
  const empty = { getPageCount: () => 0 };
  const fake = { create: PDFDocument.create.bind(PDFDocument), load: async () => empty };
  await assert.rejects(mergeDuplex([{ name: '9-9', bytes: new Uint8Array() }], fake), /không có trang PDF/);
});

test('duplex print commands are registered and wired to the toolbar', () => {
  const desktop = read('src-tauri/src/desktop.rs');
  for (const cmd of ['gsheet_print_tabs', 'gsheet_export_pdf', 'gsheet_clear_tab_colors', 'save_pdf_file']) {
    assert.match(desktop, new RegExp('tauri::generate_handler!\\[[^\\]]*\\b' + cmd + '\\b'));
  }
  const api = read('src/lib/gsheet-api.js');
  assert.match(api, /invoke\('save_pdf_file', bytes, \{ headers: \{ 'x-file-name': encodeURIComponent\(fileName\) \} \}\)/);
  const pane = read('src/lib/ExcelPane.svelte');
  assert.ok(pane.includes('onduplexprint={openDuplexPrint}'));
  assert.ok(pane.includes('<DuplexPrintDialog'));
  const dialog = read('src/lib/DuplexPrintDialog.svelte');
  // Tab colours change only after the merged PDF is saved.
  assert.ok(dialog.indexOf('api.savePdfFile') < dialog.indexOf('api.gsheetClearTabColors'));
  assert.ok(read('src/lib/excel/ExcelFormatBar.svelte').includes('on:click={onduplexprint}'));
});

test('exportDuplexBatch exports concurrently while preserving exact sheet order', async () => {
  const selected = [
    { id: '1', name: '1-01' },
    { id: '2', name: '1-02' },
    { id: '3', name: '1-03' },
    { id: '4', name: '1-04' },
  ];
  let inFlight = 0;
  let peak = 0;
  const delays = { '1': 45, '2': 10, '3': 30, '4': 5 };
  const progress = [];
  const parts = await exportDuplexBatch(
    selected,
    async tab => {
      inFlight++;
      peak = Math.max(peak, inFlight);
      await new Promise(r => setTimeout(r, delays[tab.id]));
      inFlight--;
      return new Uint8Array([Number(tab.id)]);
    },
    { concurrency: 4, staggerMs: 0, onProgress: ev => progress.push(ev.done) }
  );
  assert.ok(peak >= 2, `expected parallel exports, got peak=${peak}`);
  assert.deepEqual(parts.map(p => p.name), ['1-01', '1-02', '1-03', '1-04']);
  assert.deepEqual(parts.map(p => p.bytes[0]), [1, 2, 3, 4]);
  assert.deepEqual(progress, [1, 2, 3, 4]);
});

test('exportDuplexBatch throttles and retries once on 429 rate limit and supports cancel', async () => {
  const selected = [{ id: '1', name: '1-01' }, { id: '2', name: '1-02' }];
  let firstAttempts = 0;
  let sawThrottle = false;
  const parts = await exportDuplexBatch(
    selected,
    async tab => {
      if (tab.id === '1' && firstAttempts++ === 0) {
        throw Error('Không xuất được PDF: Google đang giới hạn tốc độ xuất PDF.');
      }
      return new Uint8Array([Number(tab.id)]);
    },
    {
      concurrency: 2,
      staggerMs: 0,
      rateLimitPauseMs: 5,
      onProgress: ev => { if (ev.throttled) sawThrottle = true; },
    }
  );
  assert.equal(sawThrottle, true);
  assert.equal(firstAttempts, 2);
  assert.deepEqual(parts.map(p => p.name), ['1-01', '1-02']);

  let cancel = false;
  await assert.rejects(
    exportDuplexBatch(
      selected,
      async tab => {
        cancel = true;
        return new Uint8Array([Number(tab.id)]);
      },
      { concurrency: 1, staggerMs: 0, isCancelled: () => cancel }
    ),
    /Đã dừng theo yêu cầu/
  );
});

test('duplex print UI and filters use clean icons without emojis and format ETA', () => {
  const emojiRe = /[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]/u;
  for (const f of DUPLEX_FILTERS) {
    assert.equal(emojiRe.test(f.label), false);
    assert.equal('icon' in f, false);
  }
  const dialog = read('src/lib/DuplexPrintDialog.svelte');
  assert.equal(emojiRe.test(dialog), false);
  assert.equal(formatEta(0), '');
  assert.equal(formatEta(12400), '~12 giây');
  assert.equal(formatEta(85000), '~1 phút 25 giây');
});
