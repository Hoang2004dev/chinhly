import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import {
  stripPdfExt,
  formatPdfSize,
  matchPdfEntries,
  findMatchingPdf,
  findMatchingSheet,
  findMatchingPdfEntry,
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

test('matchPdfEntries ranks exact stem match first and findMatchingPdfEntry matches sheet names', () => {
  const entries = [
    { id: '10', name: '1-10.pdf', size: 100 },
    { id: '11', name: '11-1.pdf', size: 100 },
    { id: '1', name: '1-1.pdf', size: 100 },
    { id: '2', name: 'Hồ sơ 05.PDF', size: 200 }
  ];
  assert.deepEqual(
    matchPdfEntries(entries, '1-1').map((e) => e.id),
    ['1', '10', '11']
  );
  assert.equal(findMatchingPdfEntry(entries, '1-1')?.id, '1');
  assert.equal(findMatchingPdfEntry(entries, '  ho so  05 ')?.id, '2');
  assert.equal(findMatchingPdfEntry(entries, '9-99'), null);

  assert.equal(findMatchingPdf('1-1', entries)?.id, '1');
  assert.equal(findMatchingSheet('1-10.pdf', [{ id: 's1', name: '1-10' }, { id: 's2', name: '1-2' }])?.id, 's1');
  assert.equal(findMatchingSheet('khong_khop.pdf', [{ id: 's1', name: '1-1' }]), null);
});

test('PDF folder IPC keeps paths isolated in Rust and lazy-opens individual entries', () => {
  const filesJs = read('src/lib/files.js');
  const rustDesktop = read('src-tauri/src/desktop.rs');
  assert.match(filesJs, /invoke\('select_pdf_folder'/);
  assert.match(filesJs, /invoke\('refresh_pdf_folder'/);
  assert.match(filesJs, /invoke\('open_pdf_parent_folder'/);
  assert.match(filesJs, /invoke\('open_pdf_entry'/);
  assert.match(rustDesktop, /fn select_pdf_folder/);
  assert.match(rustDesktop, /fn refresh_pdf_folder/);
  assert.match(rustDesktop, /fn open_pdf_parent_folder/);
  assert.match(rustDesktop, /fn open_pdf_entry/);
  assert.match(rustDesktop, /scan_pdf_folder/);
});
