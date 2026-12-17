import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import {
  stripPdfExt,
  formatPdfSize,
  matchPdfEntries,
  matchSheetPdf,
  stepPdfEntry
} from '../src/lib/pdf/pdf-folder.js';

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

test('sheet pairing respects saved file keys and requires a unique title match', () => {
  const entries = [
    { id: '1', key: 'v', name: 'Văn bản 1.pdf' },
    { id: '2', key: 'plain', name: 'Van ban 1.PDF' },
    { id: '3', key: 'note', name: 'Ghi chú.pdf' },
    { id: '4', key: 'same-name', name: 'Ghi chú.pdf' }
  ];
  assert.equal(matchSheetPdf(entries, '  VĂN BẢN 1.pdf ')?.id, '1');
  assert.equal(matchSheetPdf(entries, 'Văn bản 1', 'plain')?.id, '2');
  assert.equal(matchSheetPdf([{ ...entries[1], id: 'refreshed' }], 'Văn bản 1', 'plain')?.id, 'refreshed');
  assert.equal(matchSheetPdf(entries, 'Ghi chú'), null);
  assert.equal(matchSheetPdf(entries, 'Ghi chú', 'same-name')?.id, '4');
  assert.equal(matchSheetPdf(entries, 'Văn bản 1', 'removed'), null);
  assert.equal(matchSheetPdf(entries, 'Văn bàn 1'), null);
  assert.equal(matchSheetPdf([entries[1]], 'Văn bản 1')?.id, '2');
  assert.equal(matchSheetPdf(entries, 'Văn bản'), null);
});

test('sheet pairing matches relative names while respecting digit boundaries', () => {
  const entries = [
    { id: '1', key: 'hop', name: 'hộp 104-294.pdf' },
    { id: '2', key: 'noise', name: 'asdsa500-600dsf.pdf' },
    { id: '3', key: 'longer', name: '104-2940.pdf' },
    { id: '4', key: 'ten', name: 'hộp 10.pdf' },
  ];
  assert.equal(matchSheetPdf(entries, '104-294')?.id, '1');
  assert.equal(matchSheetPdf(entries, '500-600')?.id, '2');
  assert.equal(matchSheetPdf([{ id: 'x', key: 'x', name: '104-294.pdf' }], 'hộp 104-294')?.id, 'x');
  assert.equal(matchSheetPdf(entries, '1'), null);
  assert.equal(matchSheetPdf(entries, '10')?.id, '4');
});

test('PDF folder IPC keeps paths isolated in Rust and lazy-opens individual entries', () => {
  const filesJs = read('src/lib/files.js');
  const rustDesktop = read('src-tauri/src/desktop.rs');
  assert.match(filesJs, /invoke\('select_pdf_folder'/);
  assert.match(filesJs, /invoke\('refresh_pdf_folder'/);
  assert.match(filesJs, /invoke\('open_pdf_entry'/);
  assert.match(rustDesktop, /fn select_pdf_folder/);
  assert.match(rustDesktop, /fn refresh_pdf_folder/);
  assert.match(rustDesktop, /fn open_pdf_entry/);
  assert.match(rustDesktop, /scan_pdf_folder/);
});
