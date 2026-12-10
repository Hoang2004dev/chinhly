import test from 'node:test';
import assert from 'node:assert/strict';
import {
  stripBookExt,
  matchPdfEntries,
  EXCEL_MARK_STORAGE_KEY,
  getPdfMark,
  setPdfMark,
  countFolderPdfMarks,
  clearFolderPdfMarks
} from '../src/lib/pdf/pdf-folder.js';
import { defaultExcelFiles, defaultKeys, shortcutAction } from '../src/lib/keys.js';
import { loadRememberedDocuments } from '../src/lib/restore-files.js';

test('stripBookExt strips xlsx, xlsm, pdf extensions', () => {
  assert.equal(stripBookExt('101-376.xlsx'), '101-376');
  assert.equal(stripBookExt('Book.XLSM'), 'Book');
  assert.equal(stripBookExt('hoso.PDF'), 'hoso');
});

test('matchPdfEntries matches and ranks Excel filenames', () => {
  const entries = [
    { id: '1', name: '101-376-extra.xlsx', size: 100 },
    { id: '2', name: '101-376.xlsx', size: 100 },
    { id: '3', name: '102-380.xlsx', size: 100 }
  ];
  const hits = matchPdfEntries(entries, '101-376');
  assert.deepEqual(
    hits.map((h) => h.id),
    ['2', '1']
  );
});

test('Excel tab marks use dedicated storage key and track counts per folder', () => {
  assert.equal(EXCEL_MARK_STORAGE_KEY, 'doi-chieu.excelMarks.v1');
  const entries = [
    { id: '1', name: '101-376.xlsx' },
    { id: '2', name: '101-377.xlsx' }
  ];
  let marks = setPdfMark({}, 'output', '101-376.xlsx', 'done', true);
  assert.equal(getPdfMark(marks, 'output', '101-376.xlsx'), 'done');
  assert.equal(countFolderPdfMarks(marks, 'output', entries), 1);

  marks = setPdfMark(marks, 'output', '101-376.xlsx', 'done', true);
  assert.equal(getPdfMark(marks, 'output', '101-376.xlsx'), '');
  assert.equal(countFolderPdfMarks(marks, 'output', entries), 0);

  marks = setPdfMark(marks, 'output', '101-377.xlsx', 'warn', true);
  marks = clearFolderPdfMarks(marks, 'output');
  assert.equal(countFolderPdfMarks(marks, 'output', entries), 0);
});

test('defaultExcelFiles shortcuts resolve even when Excel grid has protected focus', () => {
  assert.deepEqual(defaultExcelFiles, {
    excelFilePrev: 'Alt+Shift+ArrowUp',
    excelFileNext: 'Alt+Shift+ArrowDown',
    excelFileMark: 'Alt+E'
  });
  const keyEvent = (key, extra = {}) => ({
    key,
    ctrlKey: false,
    metaKey: false,
    altKey: true,
    shiftKey: false,
    isComposing: false,
    defaultPrevented: false,
    ...extra
  });
  assert.equal(
    shortcutAction(keyEvent('e'), defaultKeys, { excelVisible: true, protectedFocus: true }),
    'excelFileMark'
  );
  assert.equal(
    shortcutAction(keyEvent('ArrowDown', { shiftKey: true }), defaultKeys, {
      excelVisible: true,
      protectedFocus: true
    }),
    'excelFileNext'
  );
  assert.equal(
    shortcutAction(keyEvent('e'), defaultKeys, { excelVisible: false, protectedFocus: false }),
    ''
  );
});

test('loadRememberedDocuments forwards excelFolder with activeEntryId gated on loaded excel', async () => {
  let received = null;
  await loadRememberedDocuments({
    restore: async () => ({
      excel: { id: 'e1', name: '101-376.xlsx' },
      excelFolder: { name: 'output', entries: [{ id: 'ent1', name: '101-376.xlsx', size: 10 }], activeEntryId: 'ent1' },
      warnings: []
    }),
    load: async () => {},
    close: async () => {},
    onExcelFolder: (folder) => {
      received = folder;
    }
  });
  assert.equal(received?.name, 'output');
  assert.equal(received?.activeEntryId, 'ent1');

  let failedReceived = null;
  await loadRememberedDocuments({
    restore: async () => ({
      excel: { id: 'e1', name: '101-376.xlsx' },
      excelFolder: { name: 'output', entries: [{ id: 'ent1', name: '101-376.xlsx', size: 10 }], activeEntryId: 'ent1' },
      warnings: []
    }),
    load: async () => {
      throw new Error('missing');
    },
    close: async () => {},
    onExcelFolder: (folder) => {
      failedReceived = folder;
    }
  });
  assert.equal(failedReceived?.activeEntryId, null);
});
