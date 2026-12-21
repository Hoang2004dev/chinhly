import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import {
  PDF_PINS_STORAGE_KEY,
  pdfPinKey,
  effectivePinStart,
  normalizePdfPin,
  loadAllPdfPins,
  saveAllPdfPins,
  getPdfPins,
  upsertPdfPin,
  removePdfPin,
  clearPdfPins,
  resolvePinSegment,
  applyPinFirstRow,
  updateSegmentFirstRow
} from '../src/lib/pdf/pdf-pins.js';
import { defaultKeys, defaultPdfPins, normalizeKeymap, shortcutAction } from '../src/lib/keys.js';
import { defaultOverlay, overlayTarget, overlayRowTarget } from '../src/lib/text-overlay.js';

function memoryStorage() {
  const data = new Map();
  return {
    getItem: (k) => data.get(k) ?? null,
    setItem: (k, v) => data.set(k, v)
  };
}

test('duplicate PDF page pin switches firstRow before and from/after pinned page', () => {
  const fileA = { name: 'HS_01.pdf', size: 12000 };
  const fileB = { name: 'HS_02.pdf', size: 15000 };
  let map = {};

  // Page 10 was scanned twice: before page 10 uses firstRow=5, from page 10 onward uses firstRow=4.
  map = upsertPdfPin(map, fileA, {
    id: 'p10',
    page: 10,
    mode: 'from',
    beforeFirstRow: 5,
    afterFirstRow: 4,
    note: 'Trùng tờ 9'
  });

  const pinsA = getPdfPins(map, fileA);
  assert.equal(pinsA.length, 1);
  assert.equal(effectivePinStart(pinsA[0]), 10);

  // Before page 10: firstRow stays 5 (page 9 -> Excel row 13)
  assert.equal(resolvePinSegment(pinsA, 9, 5).firstRow, 5);
  assert.equal(applyPinFirstRow(defaultOverlay, pinsA, 9).firstRow, 5);

  // At/after page 10: firstRow jumps to 4 (page 10 -> Excel row 13, page 11 -> Excel row 14)
  const seg10 = resolvePinSegment(pinsA, 10, 5);
  assert.equal(seg10.firstRow, 4);
  assert.equal(seg10.exactPin?.page, 10);
  assert.equal(resolvePinSegment(pinsA, 11, 5).firstRow, 4);

  const snapshot = {
    sheetId: 's1',
    editable: true,
    workbook: {},
    model: {
      name: 'Sheet1',
      maxRow: 40,
      maxCol: 8,
      merges: [],
      cells: {
        H13: { text: 'VB 9', raw: 'VB 9' },
        H14: { text: 'VB 10', raw: 'VB 10' }
      }
    }
  };

  const prefs9 = applyPinFirstRow(defaultOverlay, pinsA, 9);
  const prefs10 = applyPinFirstRow(defaultOverlay, pinsA, 10);
  const prefs11 = applyPinFirstRow(defaultOverlay, pinsA, 11);
  assert.equal(overlayTarget(snapshot, { page: 9, total: 20 }, prefs9).address, 'H13');
  assert.equal(overlayTarget(snapshot, { page: 10, total: 20 }, prefs10).address, 'H13');
  assert.equal(overlayTarget(snapshot, { page: 11, total: 20 }, prefs11).address, 'H14');
  assert.equal(overlayRowTarget(snapshot, { page: 10, total: 20 }, prefs10).row, 13);
  assert.equal(overlayRowTarget(snapshot, { page: 11, total: 20 }, prefs11).row, 14);

  // Unpinned PDF B keeps base default firstRow=5 without interference
  assert.deepEqual(getPdfPins(map, fileB), []);
  assert.equal(applyPinFirstRow(defaultOverlay, getPdfPins(map, fileB), 10).firstRow, 5);
});

test('supports "after" mode, multiple pins per PDF, segment firstRow updates, and storage round-trip', () => {
  const file = { name: 'HS_MULTI.pdf', size: 99999 };
  let map = {};

  // Pin 1: after page 5 (> 5, effectivePage=6): before=5, after=4
  map = upsertPdfPin(map, file, {
    id: 'p5',
    page: 5,
    mode: 'after',
    beforeFirstRow: 5,
    afterFirstRow: 4
  });
  // Pin 2: from page 12 (>= 12): before=4, after=2
  map = upsertPdfPin(map, file, {
    id: 'p12',
    page: 12,
    mode: 'from',
    beforeFirstRow: 4,
    afterFirstRow: 2
  });

  const pins = getPdfPins(map, file);
  assert.equal(pins.length, 2);
  assert.equal(resolvePinSegment(pins, 5, 5).firstRow, 5);
  assert.equal(resolvePinSegment(pins, 6, 5).firstRow, 4);
  assert.equal(resolvePinSegment(pins, 11, 5).firstRow, 4);
  assert.equal(resolvePinSegment(pins, 12, 5).firstRow, 2);
  assert.equal(resolvePinSegment(pins, 20, 5).firstRow, 2);

  // Updating firstRow via Alt+9 while viewing page 14 updates pin 2's afterFirstRow
  map = updateSegmentFirstRow(map, file, 14, 1);
  assert.equal(resolvePinSegment(getPdfPins(map, file), 14, 5).firstRow, 1);
  assert.equal(resolvePinSegment(getPdfPins(map, file), 8, 5).firstRow, 4);

  const storage = memoryStorage();
  saveAllPdfPins(storage, map);
  assert.ok(storage.getItem(PDF_PINS_STORAGE_KEY));
  const reloaded = loadAllPdfPins(storage);
  assert.deepEqual(getPdfPins(reloaded, file), getPdfPins(map, file));

  // Delete one pin and clear remaining
  map = removePdfPin(reloaded, file, 'p5');
  assert.equal(getPdfPins(map, file).length, 1);
  map = clearPdfPins(map, file);
  assert.deepEqual(getPdfPins(map, file), []);
  assert.equal(pdfPinKey(null), '');
  assert.equal(normalizePdfPin({ page: 0 }), null);
});

test('overlayPinPage shortcut resolves across panes and PdfPinDialog is wired', () => {
  assert.deepEqual(defaultPdfPins, { overlayPinPage: 'Alt+P' });
  const keys = normalizeKeymap(defaultKeys);
  assert.equal(shortcutAction({ key: 'p', altKey: true }, keys, { protectedFocus: true }), 'overlayPinPage');
  assert.equal(shortcutAction({ key: 'p', altKey: true }, keys, { pdfVisible: false }), '');

  const read = (f) => readFileSync(new URL('../src/' + f, import.meta.url), 'utf8');
  const app = read('App.svelte');
  const pdf = read('lib/PdfPane.svelte');
  assert.match(app, /PdfPinDialog/);
  assert.match(app, /applyPinFirstRow/);
  assert.match(pdf, /class="pin-page-btn"/);
});
