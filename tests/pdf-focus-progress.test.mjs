import test from 'node:test';
import assert from 'node:assert/strict';
import {
  createFocusTracker,
  excelLocationFromState,
  findProgressSheet,
  formatFocusProgress,
  formatFocusProgressTitle,
  normalizeFocusProgress,
  sameExcelLocation,
  sameWorkbook,
  stepFocusProgress
} from '../src/lib/pdf/focus-progress.js';

const loc = (fileName, sheet, cell, { workbookKey = `key:${fileName}`, sheetId = `id:${sheet}` } = {}) => ({
  fileName,
  workbookKey,
  sheet,
  sheetId,
  cell
});

test('focus progress normalizes valid data, rejects invalid payloads and formats labels', () => {
  const valid = normalizeFocusProgress({
    fileName: 'MUC_LUC.xlsx',
    workbookKey: 'k1',
    sheet: 'HoSo 1',
    sheetId: 's1',
    cell: ' c15 ',
    updatedAt: 1700000000000
  });
  assert.deepEqual(valid, {
    fileName: 'MUC_LUC.xlsx',
    workbookKey: 'k1',
    sheet: 'HoSo 1',
    sheetId: 's1',
    cell: 'C15',
    updatedAt: 1700000000000
  });
  assert.deepEqual(normalizeFocusProgress(JSON.parse(JSON.stringify(valid))), valid);
  assert.equal(formatFocusProgress(valid), 'MUC_LUC.xlsx · HoSo 1 · C15');
  assert.match(formatFocusProgressTitle(valid), /MUC_LUC\.xlsx · HoSo 1 · C15/);

  for (const bad of [null, undefined, {}, { fileName: 'a.xlsx' }, { sheet: 'S1', cell: 'A1' }]) {
    assert.equal(normalizeFocusProgress(bad), null);
  }
});

test('excelLocationFromState uses atomic state metadata and matches workbook/sheets reliably', () => {
  const location = excelLocationFromState(
    { fileName: 'New.xlsx', workbookKey: 'k-new', sheet: 'Sheet2', sheetId: 's2', cell: 'D42' },
    { name: 'Old.xlsx', workbookKey: 'k-old' }
  );
  assert.deepEqual(location, {
    fileName: 'New.xlsx',
    workbookKey: 'k-new',
    sheet: 'Sheet2',
    sheetId: 's2',
    cell: 'D42'
  });
  assert.equal(excelLocationFromState({ fileName: '', sheet: 'S1', cell: 'A1' }), null);

  const saved = { fileName: 'New.xlsx', workbookKey: 'k-new', sheet: 'Sheet2', sheetId: 's2', cell: 'D42', updatedAt: 1 };
  assert.equal(sameWorkbook(saved, location), true);
  assert.equal(sameExcelLocation(saved, location), true);
  assert.equal(sameWorkbook(saved, loc('New.xlsx', 'Sheet2', 'D42', { workbookKey: 'other-folder' })), false);
  assert.equal(sameExcelLocation(saved, { ...location, cell: 'D43' }), false);

  assert.equal(findProgressSheet(saved, [{ id: 's1', name: 'Sheet1' }, { id: 's2', name: 'Renamed' }])?.id, 's2');
  assert.equal(findProgressSheet(saved, [{ id: 's9', name: 'Sheet2' }])?.id, 's9');
  assert.equal(findProgressSheet(saved, [{ id: 's1', name: 'Sheet1' }]), null);
});

test('focus progress records while Focus Box is active and persists across app restart without losing saved position', () => {
  let tracker = createFocusTracker();
  let progress = null;

  // Idle while Focus Box is off.
  let step = stepFocusProgress(tracker, progress, {
    focusActive: false,
    location: loc('MUC_LUC.xlsx', 'Sheet1', 'A1'),
    now: 100
  });
  assert.equal(step.changed, false);
  assert.equal(step.progress, null);
  tracker = step.tracker;

  // First activation with no prior progress records the current Excel location.
  step = stepFocusProgress(tracker, progress, {
    focusActive: true,
    location: loc('MUC_LUC.xlsx', 'Sheet1', 'C10'),
    now: 200
  });
  assert.equal(step.changed, true);
  assert.equal(step.progress.cell, 'C10');
  tracker = step.tracker;
  progress = step.progress;

  // Moving cells and switching sheets while Focus Box is active updates progress.
  step = stepFocusProgress(tracker, progress, {
    focusActive: true,
    location: loc('MUC_LUC.xlsx', 'Sheet2', 'D45'),
    now: 300
  });
  assert.equal(step.changed, true);
  assert.equal(step.progress.fileName, 'MUC_LUC.xlsx');
  assert.equal(step.progress.sheet, 'Sheet2');
  assert.equal(step.progress.cell, 'D45');

  // Simulated app restart: saved progress is restored from storage, Excel reopens at A1.
  const persisted = normalizeFocusProgress(JSON.parse(JSON.stringify(step.progress)));
  let restartedTracker = createFocusTracker();

  // Turning Focus Box back on after restart preserves D45 instead of overwriting with A1.
  step = stepFocusProgress(restartedTracker, persisted, {
    focusActive: true,
    location: loc('MUC_LUC.xlsx', 'Sheet2', 'A1'),
    now: 400
  });
  assert.equal(step.changed, false);
  assert.equal(step.progress.cell, 'D45');
  restartedTracker = step.tracker;

  // Turning Focus Box on before Excel finishes loading, then Excel opens at A1, still preserves D45.
  let earlyTracker = createFocusTracker();
  step = stepFocusProgress(earlyTracker, persisted, { focusActive: true, location: null, now: 410 });
  assert.equal(step.changed, false);
  earlyTracker = step.tracker;
  step = stepFocusProgress(earlyTracker, persisted, {
    focusActive: true,
    location: loc('MUC_LUC.xlsx', 'Sheet2', 'A1'),
    now: 420
  });
  assert.equal(step.changed, false);
  assert.equal(step.progress.cell, 'D45');

  // Opening a different workbook while Focus Box is on also keeps prior progress until user navigates inside it.
  step = stepFocusProgress(restartedTracker, persisted, {
    focusActive: true,
    location: loc('OTHER.xlsx', 'Sheet1', 'A1'),
    now: 500
  });
  assert.equal(step.changed, false);
  assert.equal(step.progress.fileName, 'MUC_LUC.xlsx');
  restartedTracker = step.tracker;

  // Moving inside the active workbook updates progress immediately.
  step = stepFocusProgress(restartedTracker, persisted, {
    focusActive: true,
    location: loc('OTHER.xlsx', 'Sheet1', 'B12'),
    now: 600
  });
  assert.equal(step.changed, true);
  assert.equal(step.progress.fileName, 'OTHER.xlsx');
  assert.equal(step.progress.cell, 'B12');
});
