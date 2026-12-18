import test from 'node:test';
import assert from 'node:assert/strict';
import {createHighlightTask} from '../src/lib/catalog-highlights.js';
import {buildIssueReport} from '../src/lib/issue-report.js';

const now = new Date('2026-12-31T17:00:01Z');

function scan(tabs, options = {}) {
  const sheets = tabs.map((tab, i) => ({
    id: String(i), signature: String(i), cells: {}, merges: [], maxCol: 8, ...tab
  }));
  const book = {
    liveSync: true,
    withCatalogBatch: run => run({
      tabs: sheets,
      readHighlights: async group => group.map(tab => sheets[Number(tab.id)])
    })
  };
  return createHighlightTask(book, 'google:test', '0').scan(options);
}

test('title uses export time and summary uses scan time across midnight in Vietnam', async () => {
  const result = await scan([
    {name: '1-3', cells: {B5: {text: '001/UBND'}, F5: {text: '1'}}},
    {name: '2-4', cells: {D5: {text: 'Other tab'}}}
  ], {scope: 'current', columns: ['B', 'F']});
  result.scannedAt = '2026-12-31T16:59:05Z';
  const report = buildIssueReport(result, now);
  assert.equal(report.title, 'Report 2027-01-01 00-00-01');
  assert.match(report.summary, /23:59:05 ngày 31\/12\/2026/);
  assert.match(report.summary, /Tab hiện tại 1-3.*Cột B, F.*Đã kiểm tra 1 tab.*0 lỗi.*0 tab chưa kiểm tra được/);
  assert.deepEqual(report.rows, []);
  assert.equal(buildIssueReport(result, new Date(+now + 1000)).title, 'Report 2027-01-01 00-00-02');
});

test('all issue pages, blocked cells, samples and reasons survive regardless of selection', async () => {
  const cells = {
    A5: {text: '0008', fill: '#EA3323'}, B5: {text: '   ', locked: true},
    C5: {text: '31/02/2024'}, F5: {text: '4-2'},
    B6: {text: '=1+2'}, B7: {text: 'Q'.repeat(150)}
  };
  for (let r = 5; r <= 9; r++) cells['D' + r] = {text: 'Hồ sơ'};
  const result = await scan([
    {name: '2-5', cells, maxCol: 5, merges: [{r1: 5, r2: 5, c1: 3, c2: 3}]},
    {name: '5', cells: {D5: {text: 'Hồ sơ'}}, protected: true}
  ]);
  result.selection = new Map([['0', new Set(['C6'])]]);
  result.onlyBlank = true;
  const original = structuredClone(result);
  const {rows, summary} = buildIssueReport(result, now);
  assert.deepEqual(result, original);
  assert.equal(rows.length, 24);
  assert.match(summary, /Đã kiểm tra 2 tab.*24 lỗi.*0 tab chưa kiểm tra được/);
  assert.deepEqual(rows.slice(0, 4).map(row => [row.column, row.value, row.note]), [
    ['STT', '0008', 'Đã có nền đỏ'], ['Số, ký hiệu', '(trống)', 'Bị khóa'],
    ['Ngày tháng', '31/02/2024', 'Ô gộp'], ['Tờ số / Trang số', '4-2', 'Ngoài bảng']
  ]);
  assert.deepEqual(rows.map(row => [row.tab, row.address, row.value, row.reason]),
    result.rows.flatMap(tab => tab.issues.map(i => [tab.name, i.address, i.fullValue ?? i.sample, i.reason])));
  assert.equal(rows[5].value, '=1+2');
  assert.equal(rows[9].value, 'Q'.repeat(150));
  assert.equal(rows.at(-1).note, 'Bị khóa');
});

test('an absent folio and its preceding range are both listed, even if the range is already red', async () => {
  const cells = {F5: {text: '01-03', fill: '#EA3323'}, D6: {text: 'Hồ sơ'}};
  const result = await scan([{name: '1-3', cells}], {columns: ['F']});
  const {rows} = buildIssueReport(result, now);
  assert.deepEqual(rows.map(row => [row.address, row.value, row.note]), [
    ['F5', '01-03', 'Đã có nền đỏ'], ['F6', '(trống)', '']
  ]);
  assert.match(rows[0].reason, /F6.*trống.*tờ cuối/);
  assert.match(rows[1].reason, /Thiếu số tờ/);
});

test('warnings distinguish inaccessible numeric tabs from issues and exclude old reports and raw diagnostics', async () => {
  const result = await scan([
    {name: 'HSKT'}, {name: 'Report 2026-01-01 00-00-01'}, {name: '1-1'},
    {name: '2-3', truncated: true},
    {name: '4', error: 'PERMISSION: private details'},
    {name: '5', cells: {D5: {text: 'Hồ sơ'}}}
  ], {columns: ['A']});
  const report = buildIssueReport(result, now);
  assert.match(report.summary, /Tất cả tab hiển thị.*Đã kiểm tra 2 tab \(1 tab không có hồ sơ\).*1 lỗi.*2 tab chưa kiểm tra được/);
  assert.deepEqual(report.rows.map(row => [row.tab, row.address]), [['2-3', ''], ['4', ''], ['5', 'A5']]);
  assert.match(report.rows[0].reason, /vượt phạm vi/);
  assert.ok(report.rows.slice(0, 2).every(row => row.note.includes('kiểm tra lại')));
  assert.doesNotMatch(JSON.stringify(report), /PERMISSION|private details|HSKT|Report 2026/);
});

test('a cancelled scan cannot produce a misleading partial report', async () => {
  const result = await scan([{name: '1-1'}]);
  assert.throws(() => buildIssueReport({...result, cancelled: true}, now), /hoàn tất quét lỗi/);
  assert.throws(() => buildIssueReport(null, now), /hoàn tất quét lỗi/);
});
