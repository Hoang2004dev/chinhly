import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import {
  stripPdfExt,
  formatPdfSize,
  matchPdfEntries,
  indexPdfEntries,
  stepPdfEntry,
  formatPdfProgress,
  countDonePdfEntries,
  filterPdfEntries,
  findMatchingPdf,
  findMatchingSheet,
  resolvePdfEntryStatus
} from '../src/lib/pdf/pdf-folder.js';
import {
  isBlackTabColor,
  hasTabColor,
  isSheetDone,
  countDoneSheets,
  summarizeSheetColors,
  filterSheetTabs
} from '../src/lib/sheet-done.js';
import { tabColorName } from '../src/lib/tab-color-filter.js';
import { sheetMatches } from '../src/lib/grid-model.js';

const read = (p) => readFileSync(new URL('../' + p, import.meta.url), 'utf8');

test('stripPdfExt removes trailing .pdf case-insensitively and preserves fallback', () => {
  assert.equal(stripPdfExt('HS_01.pdf'), 'HS_01');
  assert.equal(stripPdfExt('Hồ sơ 2025.PDF'), 'Hồ sơ 2025');
  assert.equal(stripPdfExt('a.b.Pdf'), 'a.b');
  assert.equal(stripPdfExt('noext'), 'noext');
  assert.equal(stripPdfExt('.pdf'), '.pdf');
});

test('formatPdfSize formats bytes, KB, and MB cleanly', () => {
  assert.equal(formatPdfSize(512), '512 B');
  assert.equal(formatPdfSize(1536), '1.5 KB');
  assert.equal(formatPdfSize(25 * 1024), '25 KB');
  assert.equal(formatPdfSize(2.5 * 1024 * 1024), '2.5 MB');
  assert.equal(formatPdfSize(24 * 1024 * 1024), '24 MB');
  assert.equal(formatPdfSize(-1), '');
});

test('matchPdfEntries filters Vietnamese names accent-insensitively with multi-term queries', () => {
  const entries = [
    { id: '1', name: 'Hồ sơ 01 - Đồng Nai.pdf', size: 100 },
    { id: '2', name: 'Hồ sơ 02 - Biên Hòa.pdf', size: 200 },
    { id: '3', name: 'Bản đồ địa chính 10.PDF', size: 300 }
  ];
  assert.equal(matchPdfEntries(entries, '').length, 3);
  assert.deepEqual(
    matchPdfEntries(entries, 'dong nai').map((e) => e.id),
    ['1']
  );
  assert.deepEqual(
    matchPdfEntries(entries, 'ho so 02').map((e) => e.id),
    ['2']
  );
  assert.deepEqual(
    matchPdfEntries(entries, 'dia chinh 10').map((e) => e.id),
    ['3']
  );
  assert.deepEqual(matchPdfEntries(entries, 'khong ton tai'), []);
});

test('stepPdfEntry navigates prev/next and handles unselected state', () => {
  const entries = [
    { id: 'a', name: '1.pdf', size: 10 },
    { id: 'b', name: '2.pdf', size: 20 },
    { id: 'c', name: '3.pdf', size: 30 }
  ];
  assert.equal(stepPdfEntry([], '', 1), null);
  assert.equal(stepPdfEntry(entries, '', 1)?.id, 'a');
  assert.equal(stepPdfEntry(entries, '', -1)?.id, 'c');
  assert.equal(stepPdfEntry(entries, 'a', -1), null);
  assert.equal(stepPdfEntry(entries, 'a', 1)?.id, 'b');
  assert.equal(stepPdfEntry(entries, 'c', 1), null);
  assert.equal(stepPdfEntry(entries, 'c', -1)?.id, 'b');
});

test('PDF folder IPC keeps paths isolated in Rust and lazy-opens individual entries', () => {
  const filesJs = read('src/lib/files.js');
  const rustDesktop = read('src-tauri/src/desktop.rs');
  assert.match(filesJs, /invoke\('select_pdf_folder'/);
  assert.match(filesJs, /invoke\('refresh_pdf_folder'/);
  assert.match(filesJs, /invoke\('open_pdf_entry'/);
  assert.match(filesJs, /invoke\('save_pdf_progress'/);
  assert.match(rustDesktop, /fn select_pdf_folder/);
  assert.match(rustDesktop, /fn refresh_pdf_folder/);
  assert.match(rustDesktop, /fn open_pdf_entry/);
  assert.match(rustDesktop, /fn save_pdf_progress/);
  assert.match(rustDesktop, /scan_pdf_folder/);
  assert.match(rustDesktop, /PdfProgressStore/);
});

test('findMatchingSheet pairs PDF filenames with Excel sheets by normalized name without ambiguous matches', () => {
  const sheets = [
    { id: 's1', name: 'Hồ sơ 01' },
    { id: 's2', name: 'Biên bản' },
    { id: 's3', name: 'HS 02' },
    { id: 's4', name: 'Quyết định' },
    { id: 's5', name: 'Tổng hợp A' },
    { id: 's6', name: 'Tổng hợp B' }
  ];

  assert.equal(findMatchingSheet('Hồ sơ 01.pdf', sheets)?.id, 's1');
  assert.equal(findMatchingSheet('Ho so 01.PDF', sheets)?.id, 's1');
  assert.equal(findMatchingSheet('02_Bien_ban.pdf', sheets)?.id, 's2');
  assert.equal(findMatchingSheet('HS02.pdf', sheets)?.id, 's3');
  assert.equal(findMatchingSheet('Quyet_dinh-2026.pdf', sheets)?.id, 's4');
  assert.equal(findMatchingSheet('Tổng hợp.pdf', sheets), null);
  assert.equal(findMatchingSheet('Khong_khop_gi.pdf', sheets), null);
});

test('findMatchingPdf pairs Excel sheet tab names with PDF folder entries including zero-padded catalog codes without ambiguous matches', () => {
  const entries = [
    { id: 'p1', name: 'Ho so 01.PDF' },
    { id: 'p2', name: '01-01.pdf' },
    { id: 'p3', name: '1-10.pdf' },
    { id: 'p4', name: 'HS02.pdf' },
    { id: 'p5', name: 'Quyet_dinh-2026.pdf' },
    { id: 'p6', name: 'HS 12-03.pdf' },
    { id: 'p7', name: 'Tổng hợp A.pdf' },
    { id: 'p8', name: 'Tổng hợp B.pdf' }
  ];

  assert.equal(findMatchingPdf('Hồ sơ 01', entries)?.id, 'p1');
  assert.equal(findMatchingPdf('1-1', entries)?.id, 'p2');
  assert.equal(findMatchingPdf('1-10', entries)?.id, 'p3');
  assert.equal(findMatchingPdf('HS 02', entries)?.id, 'p4');
  assert.equal(findMatchingPdf('Quyết định', entries)?.id, 'p5');
  assert.equal(findMatchingPdf('12-3', entries)?.id, 'p6');
  assert.equal(findMatchingPdf('Tổng hợp', entries), null);
  assert.equal(findMatchingPdf('Khong_khop', entries), null);
});

test('PDF counter, tab badges and search share a sheet lookup and rebuild on new progress and colors', () => {
  let nameReads = 0;
  const sheets = Array.from({length: 300}, (_, i) => ({
    id: String(i), color: i % 2 ? '' : '#000000',
    get name() { nameReads++; return 'HS-' + i; }
  }));
  const entries = sheets.map(({id}) => ({ id, name: 'hs-' + id + '.PDF' }));
  const index = indexPdfEntries(entries, sheets);
  assert.equal(index.doneCount, 150);
  assert.equal(index.statuses.get(entries[220]).matchedSheet, sheets[220]);
  assert.equal(index.filter('hs-220', 'done')[0], entries[220]);
  assert.equal(index.filter('', 'pending').length, 150);
  assert.equal(nameReads, sheets.length);
  const reordered = [...sheets].reverse();
  reordered[0].color = '#000000';
  const next = indexPdfEntries([{ ...entries[1], progress: {done:true} }, entries[299]], reordered);
  assert.equal(next.doneCount, 2);
  assert.equal(next.statuses.get(entries[299]).sheetDone, true);
  assert.equal(index.statuses.get(entries[299]).sheetDone, false);
});

test('formatPdfProgress, countDonePdfEntries and filterPdfEntries track review status cleanly', () => {
  const entries = [
    { id: '1', name: '01_A.pdf', size: 100, progress: { lastPage: 5, totalPages: 12, done: false } },
    { id: '2', name: '02_B.pdf', size: 200, progress: { lastPage: 8, totalPages: 8, done: true } },
    { id: '3', name: '03_C.pdf', size: 300, progress: null }
  ];

  assert.equal(formatPdfProgress(entries[0].progress), 'Tr. 5/12');
  assert.equal(formatPdfProgress(entries[1].progress), '✓ Xong · 8 tr.');
  assert.equal(formatPdfProgress(entries[2].progress), '');
  assert.equal(countDonePdfEntries(entries), 1);
  assert.deepEqual(filterPdfEntries(entries, '', 'all').map((e) => e.id), ['1', '2', '3']);
  assert.deepEqual(filterPdfEntries(entries, '', 'pending').map((e) => e.id), ['1', '3']);
  assert.deepEqual(filterPdfEntries(entries, '', 'done').map((e) => e.id), ['2']);
  assert.deepEqual(filterPdfEntries(entries, '03', 'pending').map((e) => e.id), ['3']);
});

test('App, PdfPane and PdfFileTabs wire auto-match sheet and PDF progress controls', () => {
  const app = read('src/App.svelte');
  const excelPane = read('src/lib/ExcelPane.svelte');
  const excelDialogs = read('src/lib/excel/ExcelDialogs.svelte');
  const pdfPane = read('src/lib/PdfPane.svelte');
  const pdfTabs = read('src/lib/pdf/PdfFileTabs.svelte');
  assert.match(app, /findMatchingSheet/);
  assert.match(app, /findMatchingPdf/);
  assert.match(app, /syncPdfForSheet/);
  assert.match(app, /findPdfForSheet/);
  assert.match(app, /savePdfProgress/);
  assert.match(app, /autoMatchSheet/);
  assert.match(excelPane, /onfindpdf/);
  assert.match(excelPane, /pdf-match-btn/);
  assert.match(excelDialogs, /menuSheetPdf/);
  assert.match(pdfPane, /initialPage\s*=\s*1/);
  assert.match(pdfPane, /findPdfFile\(initialQuery/);
  assert.match(pdfTabs, /Khớp sheet/);
  assert.match(pdfTabs, /openFinder\(initialQuery/);
  assert.match(pdfTabs, /ontoggledone/);
});

test('black sheet tabs mark matching PDF entries done and support filtering and counts', () => {
  assert.equal(isBlackTabColor('#000000'), true);
  assert.equal(isBlackTabColor('#0c0c0c'), true);
  assert.equal(isBlackTabColor('#3f3f3f'), false);
  assert.equal(isBlackTabColor('#002060'), false);
  assert.equal(isBlackTabColor(''), false);

  const sheets = [
    { id: 's1', name: 'Ho so 01', color: '#000000' },
    { id: 's2', name: 'Ho so 02', color: '#FF0000' },
    { id: 's3', name: 'Ho so 03', color: '#0C0C0C' },
    { id: 's4', name: 'Ho so 04', color: '' }
  ];
  assert.equal(isSheetDone(sheets[0]), true);
  assert.equal(isSheetDone(sheets[1]), false);
  assert.equal(countDoneSheets(sheets), 2);
  assert.deepEqual(filterSheetTabs(sheets, '', 'done', sheetMatches).map((s) => s.id), ['s1', 's3']);
  assert.deepEqual(filterSheetTabs(sheets, '02', 'pending', sheetMatches).map((s) => s.id), ['s2']);

  const entries = [
    { id: 'p1', name: 'Hồ sơ 01.pdf', progress: { lastPage: 4, totalPages: 10, done: false } },
    { id: 'p2', name: 'Hồ sơ 02.pdf', progress: { lastPage: 2, totalPages: 5, done: true } },
    { id: 'p3', name: 'Hồ sơ 03.pdf', progress: null },
    { id: 'p4', name: 'Hồ sơ 04.pdf', progress: null }
  ];

  const st1 = resolvePdfEntryStatus(entries[0], sheets);
  assert.equal(st1.done, true);
  assert.equal(st1.sheetDone, true);
  assert.equal(st1.localDone, false);
  assert.equal(st1.matchedSheet?.id, 's1');

  assert.equal(formatPdfProgress(entries[0].progress, st1.sheetDone), '✓ Tab đen · 10 tr.');
  assert.equal(formatPdfProgress(entries[2].progress, true), '✓ Tab đen');
  assert.equal(countDonePdfEntries(entries, sheets), 3);
  assert.deepEqual(filterPdfEntries(entries, '', 'done', sheets).map((e) => e.id), ['p1', 'p2', 'p3']);
  assert.deepEqual(filterPdfEntries(entries, '', 'pending', sheets).map((e) => e.id), ['p4']);
});

test('sheet color analysis treats uncolored tabs as pending and supports filtering by color', () => {
  const sheets = [
    { id: 's1', name: '1-1', color: '#000000' },
    { id: 's2', name: '1-2', color: '#FF0000' },
    { id: 's3', name: '1-3', color: '#FF0000' },
    { id: 's4', name: '1-4', color: '' },
    { id: 's5', name: '1-5', color: '#FFFFFF' },
    { id: 's6', name: '1-6', color: '#00B050' }
  ];

  assert.equal(hasTabColor(sheets[0]), true);
  assert.equal(hasTabColor(sheets[3]), false);
  assert.equal(hasTabColor(sheets[4]), false);
  assert.equal(tabColorName('#000000'), 'Đen');
  assert.equal(tabColorName('#FF0000'), 'Đỏ');
  assert.equal(tabColorName('#00B050'), 'Xanh lá');
  assert.equal(tabColorName('#FFFFFF'), 'Không màu');

  const stats = summarizeSheetColors(sheets);
  assert.equal(stats.total, 6);
  assert.equal(stats.uncoloredCount, 2);
  assert.equal(stats.coloredCount, 4);
  assert.deepEqual(
    stats.colors.map((c) => [c.key, c.name, c.count]),
    [
      ['#FF0000', 'Đỏ', 2],
      ['#000000', 'Đen', 1],
      ['#00B050', 'Xanh lá', 1]
    ]
  );

  assert.deepEqual(filterSheetTabs(sheets, '', 'uncolored', sheetMatches).map((s) => s.id), ['s4', 's5']);
  assert.deepEqual(filterSheetTabs(sheets, '', 'colored', sheetMatches).map((s) => s.id), ['s1', 's2', 's3', 's6']);
  assert.deepEqual(filterSheetTabs(sheets, '', 'color:#ff0000', sheetMatches).map((s) => s.id), ['s2', 's3']);
  assert.deepEqual(filterSheetTabs(sheets, '1-3', 'color:#FF0000', sheetMatches).map((s) => s.id), ['s3']);
});
