import test from 'node:test';
import assert from 'node:assert/strict';
import {
  QUICK_TAB_COLORS,
  normalizeTargetColor,
  sameStoredTabColor,
  targetColorLabel,
  summarizeSourceColors,
  filterTabsBySource,
  defaultTargetForSource,
  planTabColorUpdate,
  formatBatchTabColorResult,
} from '../src/lib/batch-tab-colors.js';
import {
  isBlackTabColor,
  hasTabColor,
  isSheetDone,
  countDoneSheets,
  summarizeSheetColors,
  filterSheetTabs,
} from '../src/lib/sheet-done.js';

test('normalizeTargetColor and sameStoredTabColor normalize valid colors and clear values', () => {
  assert.equal(normalizeTargetColor(''), '');
  assert.equal(normalizeTargetColor('  #ff0000 '), '#FF0000');
  assert.throws(() => normalizeTargetColor('invalid-color'), /Màu tab không hợp lệ/);
  assert.equal(sameStoredTabColor('#00b050', '#00B050'), true);
  assert.equal(sameStoredTabColor('', ''), true);
  assert.equal(sameStoredTabColor('#000000', '#FF0000'), false);
  assert.equal(targetColorLabel(''), 'Bỏ màu (không màu)');
  assert.ok(QUICK_TAB_COLORS.some((c) => c.hex === '#000000'));
});

test('summarizeSourceColors and filterTabsBySource group exact colors and color families', () => {
  const tabs = [
    { id: '1', name: '1-1', color: '#000000' },
    { id: '2', name: '1-2', color: '#00B050' },
    { id: '3', name: '1-3', color: '#00FF00' },
    { id: '4', name: 'DANH MỤC', color: '' },
  ];
  const summary = summarizeSourceColors(tabs);
  assert.equal(summary.total, 4);
  assert.equal(summary.uncoloredCount, 1);
  assert.equal(summary.coloredCount, 3);
  assert.equal(filterTabsBySource(tabs, 'uncolored').map((t) => t.id).join(','), '4');
  assert.equal(filterTabsBySource(tabs, 'colored').length, 3);
  assert.equal(filterTabsBySource(tabs, 'color:#000000').map((t) => t.id).join(','), '1');
  assert.equal(filterTabsBySource(tabs, 'all', '1-2').map((t) => t.id).join(','), '2');
  assert.equal(defaultTargetForSource('color:#000000'), '');
  assert.equal(defaultTargetForSource('uncolored'), '#000000');
});

test('planTabColorUpdate separates changed tabs from already-matching tabs cleanly', () => {
  const tabs = [
    { id: '1', name: '1-1', color: '#000000' },
    { id: '2', name: '1-2', color: '#FF0000' },
    { id: '3', name: '1-3', color: '' },
  ];
  const plan = planTabColorUpdate(tabs, ['1', '2', '3'], '#000000');
  assert.equal(plan.targetColor, '#000000');
  assert.deepEqual(plan.alreadyTarget.map((t) => t.id), ['1']);
  assert.deepEqual(plan.toChange.map((t) => t.id), ['2', '3']);

  const msgs = formatBatchTabColorResult({ updatedIds: ['2', '3'], unchangedIds: ['1'] }, '#000000', { local: true });
  assert.match(msgs[0], /Đã đổi màu 2 tab/);
  assert.match(msgs[0], /Ctrl\+S/);
  assert.match(msgs[1], /1 tab đã ở đúng màu đích/);
});

test('sheet-done helpers identify done tabs, count progress, and filter sheet lists', () => {
  const sheets = [
    { id: 'a', name: 'DANH MỤC', color: '' },
    { id: 'b', name: '1-1', color: '#000000' },
    { id: 'c', name: '1-2', color: '#FF0000' },
    { id: 'd', name: '1-3', color: '#00B050' },
  ];
  assert.equal(isBlackTabColor('#000000'), true);
  assert.equal(hasTabColor(sheets[2]), true);
  assert.equal(isSheetDone(sheets[1]), true);
  assert.equal(isSheetDone(sheets[3]), false);
  assert.equal(isSheetDone(sheets[0]), false);
  assert.equal(countDoneSheets(sheets), 1);

  const summary = summarizeSheetColors(sheets);
  assert.ok(summary.colors.some((b) => b.key === '#000000' && b.count === 1));
  assert.deepEqual(filterSheetTabs(sheets, '', 'pending').map((s) => s.id), ['a', 'c', 'd']);
  assert.deepEqual(filterSheetTabs(sheets, '', 'done').map((s) => s.id), ['b']);
  assert.deepEqual(
    filterSheetTabs(sheets, '1-2', 'all', (list, q) => list.filter((s) => s.name.includes(q))).map((s) => s.id),
    ['c']
  );
  assert.deepEqual(filterSheetTabs(sheets, '', 'color:#FF0000').map((s) => s.id), ['c']);
});
