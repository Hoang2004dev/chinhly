import test from 'node:test';
import assert from 'node:assert/strict';
import {
  normalizePdfMarks,
  getPdfMark,
  setPdfMark,
  clearFolderPdfMarks,
  countFolderPdfMarks
} from '../src/lib/pdf/pdf-folder.js';
import { defaultKeys, normalizeKeymap, shortcutAction } from '../src/lib/keys.js';

test('PDF tab marks toggle, switch colors, count per folder, and survive JSON normalization', () => {
  const entries = [
    { id: 'u1', name: 'hộp 81-290.pdf' },
    { id: 'u2', name: 'hộp 81-291.pdf' },
    { id: 'u3', name: 'hộp 81-292.pdf' }
  ];

  let marks = {};
  marks = setPdfMark(marks, 'ThanhBinh', 'hộp 81-292.pdf', 'done', true);
  assert.equal(getPdfMark(marks, 'ThanhBinh', 'hộp 81-292.pdf'), 'done');
  assert.equal(countFolderPdfMarks(marks, 'ThanhBinh', entries), 1);

  // Toggling same mark clears it
  marks = setPdfMark(marks, 'ThanhBinh', 'hộp 81-292.pdf', 'done', true);
  assert.equal(getPdfMark(marks, 'ThanhBinh', 'hộp 81-292.pdf'), '');
  assert.equal(countFolderPdfMarks(marks, 'ThanhBinh', entries), 0);

  // Switching between mark colors and preserving separate folders
  marks = setPdfMark(marks, 'ThanhBinh', 'hộp 81-290.pdf', 'done', true);
  marks = setPdfMark(marks, 'ThanhBinh', 'hộp 81-291.pdf', 'warn', true);
  marks = setPdfMark(marks, 'AnBinh', '1-2.pdf', 'error', true);
  assert.equal(countFolderPdfMarks(marks, 'ThanhBinh', entries), 2);

  // Normalization strips invalid mark values while keeping valid ones
  const restored = normalizePdfMarks({
    ...marks,
    ThanhBinh: { ...marks.ThanhBinh, 'bad.pdf': 'invalid-mark' }
  });
  assert.equal(getPdfMark(restored, 'ThanhBinh', 'bad.pdf'), '');
  assert.equal(getPdfMark(restored, 'ThanhBinh', 'hộp 81-291.pdf'), 'warn');
  assert.equal(getPdfMark(restored, 'AnBinh', '1-2.pdf'), 'error');

  // Clearing one folder leaves other folders untouched
  const cleared = clearFolderPdfMarks(restored, 'ThanhBinh');
  assert.equal(countFolderPdfMarks(cleared, 'ThanhBinh', entries), 0);
  assert.equal(getPdfMark(cleared, 'AnBinh', '1-2.pdf'), 'error');
});

test('Alt+M triggers pdfFileMark shortcut even when focus is in Excel grid', () => {
  const km = normalizeKeymap();
  assert.equal(defaultKeys.pdfFileMark, 'Alt+M');
  assert.equal(km.pdfFileMark, 'Alt+M');

  const ev = { key: 'm', altKey: true, ctrlKey: false, metaKey: false, shiftKey: false, isComposing: false, defaultPrevented: false };
  assert.equal(shortcutAction(ev, km, { pdfVisible: true, protectedFocus: true }), 'pdfFileMark');
  assert.equal(shortcutAction(ev, km, { pdfVisible: false, protectedFocus: false }), '');
  assert.equal(shortcutAction(ev, km, { pdfVisible: true, editing: true }), '');
});
