import test from 'node:test';
import assert from 'node:assert/strict';
import {
  suggestPushTabName,
  extractSpreadsheetIdFromInput,
  loadSavedPushLinks,
  upsertSavedPushLink,
  removeSavedPushLink,
  selectPushTargetSheets,
  selectCodeTabIds
} from '../src/lib/sheet-push.js';

function memoryStorage() {
  const map = new Map();
  return {
    getItem(k) { return map.has(k) ? map.get(k) : null; },
    setItem(k, v) { map.set(k, String(v)); }
  };
}

test('suggestPushTabName prefers workbook stem when single generic sheet matches catalog convention', () => {
  assert.equal(suggestPushTabName('14-54.xlsx', 'Sheet1', 1), '14-54');
  assert.equal(suggestPushTabName('14-54.xlsx', 'Mục lục', 1), '14-54');
  assert.equal(suggestPushTabName('14-54.xlsx', '1-2', 1), '1-2');
  assert.equal(suggestPushTabName('Book.xlsx', 'Sheet1', 2), 'Sheet1');
});

test('extractSpreadsheetIdFromInput and saved push links CRUD dedupe cleanly', () => {
  const urlA = 'https://docs.google.com/spreadsheets/d/1gmzGBs7CspQch2k9bu_4V7DFemtxVxmdeaJOR5rWUps/edit#gid=0';
  const urlB = 'https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz0123456789/edit';
  assert.equal(extractSpreadsheetIdFromInput(urlA), '1gmzGBs7CspQch2k9bu_4V7DFemtxVxmdeaJOR5rWUps');
  assert.equal(extractSpreadsheetIdFromInput('not-a-link'), '');

  const store = memoryStorage();
  assert.deepEqual(loadSavedPushLinks(store), []);
  upsertSavedPushLink({ url: urlA, label: 'Long Bình' }, store);
  upsertSavedPushLink({ url: urlB, label: 'Phường A' }, store);
  const updated = upsertSavedPushLink({ url: urlA, label: 'Long Bình mới' }, store);
  assert.equal(updated.length, 2);
  assert.equal(updated[0].label, 'Long Bình mới');

  const afterRemove = removeSavedPushLink('1gmzGBs7CspQch2k9bu_4V7DFemtxVxmdeaJOR5rWUps', store);
  assert.equal(afterRemove.length, 1);
  assert.equal(afterRemove[0].label, 'Phường A');
});

test('selectPushTargetSheets and selectCodeTabIds support active, selected, and code-tab filtering', () => {
  const sheets = [
    { id: 'gid:1', name: 'DANH MỤC', visible: true },
    { id: 'gid:2', name: '1-1', visible: true },
    { id: 'gid:3', name: '1-2', visible: true },
    { id: 'gid:4', name: '1-3', visible: false }
  ];
  assert.deepEqual(selectCodeTabIds(sheets), ['gid:2', 'gid:3']);
  assert.deepEqual(selectPushTargetSheets(sheets, { mode: 'active', activeId: 'gid:2' }).map(s => s.id), ['gid:2']);
  assert.deepEqual(selectPushTargetSheets(sheets, { mode: 'selected', selectedIds: ['gid:1', 'gid:3'] }).map(s => s.id), ['gid:1', 'gid:3']);
  assert.equal(selectPushTargetSheets(sheets, { mode: 'all' }).length, 4);
});
