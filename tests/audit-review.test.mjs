import test from 'node:test';
import assert from 'node:assert/strict';
import { kindCounts, filterIssues, selectAll, setSelected, countSelected, mergeSelection, reviewRows, stepIssue, auditSignature, issueText, problemRows } from '../src/lib/audit-review.js';
import { createHighlightTask } from '../src/lib/catalog-highlights.js';
import { buildIssueReport } from '../src/lib/issue-report.js';

const issue = (address, extra = {}) => ({ address, kind: address[0], r: Number(address.slice(1)), c: address.charCodeAt(0) - 64, sample: 'x', reason: 'Lỗi', blocked: '', blank: false, ...extra });
const row = (id, issues, status = 'ready') => ({ id, name: id + '-1', status, issues, changes: issues.filter(i => !i.blocked) });
const rows = () => [
  row('1', [issue('A5'), issue('B6', { blank: true, sample: '(trống)', reason: 'Thiếu số, ký hiệu.' }), issue('F6', { blocked: 'merged' })]),
  row('2', [], 'correct'),
  row('3', [issue('C9', { sample: '31/04/2024', reason: 'Ngày không tồn tại trên lịch.' })]),
];

test('counts and filters issues by kind, blanks and unaccented text', () => {
  assert.deepEqual(kindCounts(rows()), { all: 4, A: 1, B: 1, C: 1, F: 1, blank: 1 });
  const at = f => filterIssues(rows(), f).map(g => [g.row.id, g.issues.map(i => i.address)]);
  assert.deepEqual(at({ kind: 'blank' }), [['1', ['B6']]]);
  assert.deepEqual(at({ query: 'ngay khong' }), [['3', ['C9']]]);
  assert.deepEqual(at({ query: '1-1' }), [['1', ['A5', 'B6', 'F6']]]);
  assert.deepEqual(problemRows([...rows(), row('4', [], 'error')]).map(r => r.id), ['4']);
});
test('selection covers only fillable cells and filtered toggles leave the rest alone', () => {
  const data = rows(), all = selectAll(data);
  assert.deepEqual([...all].map(([k, v]) => [k, [...v]]), [['1', ['A5', 'B6']], ['3', ['C9']]]);
  const off = setSelected(all, filterIssues(data, { kind: 'blank' }), false);
  assert.deepEqual([...off.get('1')], ['A5']);assert.equal(all.get('1').size, 2);
  assert.deepEqual(countSelected(off, filterIssues(data)), { total: 3, chosen: 2 });
  assert.equal(setSelected(new Map(), filterIssues(data, { kind: 'F' }), true).size, 0);
});
test('rechecking keeps unticked cells unticked and ticks newly found ones', () => {
  const [before] = rows();
  const after = row('1', [issue('A5'), issue('B7')]);
  assert.deepEqual([...mergeSelection(new Map([['1', new Set(['B6'])]]), before, after).get('1')], ['B7']);
  assert.equal(mergeSelection(new Map([['1', new Set(['A5'])]]), before, row('1', [], 'correct')).has('1'), false);
});
test('next and previous cross sheets, and continue from a fixed issue', () => {
  const data = rows(), go = (cur, dir) => { const x = stepIssue(data, cur, dir); return x && x.row.id + x.issue.address; };
  assert.equal(go(null, 1), '1A5');assert.equal(go({ id: '1', address: 'F6', r: 6, c: 6 }, 1), '3C9');
  assert.equal(go({ id: '3', address: 'C9', r: 9, c: 3 }, 1), null);assert.equal(go({ id: '3', address: 'C9', r: 9, c: 3 }, -1), '1F6');
  data[0] = row('1', [issue('A5'), issue('F6')]);
  assert.equal(go({ id: '1', address: 'B6', r: 6, c: 2 }, 1), '1F6');assert.equal(go({ id: '1', address: 'B6', r: 6, c: 2 }, -1), '1A5');
  data[2] = row('3', [], 'correct');
  assert.equal(go({ id: '3', address: 'C9', r: 9, c: 3 }, 1), null);assert.equal(go({ id: '3', address: 'C9', r: 9, c: 3 }, -1), '1F6');
});
test('signature reacts to checked content and fill only; copied text stays one line per issue', () => {
  const m = { maxRow: 6, cells: { A5: { text: '1' } } }, base = auditSignature(m);
  m.cells.J5 = { text: 'z' };m.cells.A1 = { text: 'tiêu đề' };assert.equal(auditSignature(m), base);
  m.cells.A5 = { text: '1', style: { fill: '#EA3323' } };assert.notEqual(auditSignature(m), base);
  const text = issueText([{ row: row('1', []), issues: [issue('B5', { sample: 'a\n\tb' })] }]);
  assert.deepEqual(text.split('\n'), ['Sheet\tÔ\tCột\tGiá trị\tLỗi', '1-1\tB5\tSố, ký hiệu\ta b\tLỗi']);
});

function book() {
  const make = id => ({ id, name: id + '-1', maxCol: 8, merges: [], signature: 's' + id, cells: Object.fromEntries([5, 6].flatMap(r => [['A' + r, { text: '9', fill: '' }], ['D' + r, { text: 'Hồ sơ', fill: '' }]])) });
  const sheets = ['1', '2', '3'].map(make), writes = [];
  return { sheets, writes, info: async () => ({ sheets: sheets.map(({ id, name }) => ({ id, name })) }),
    readHighlights: async tabs => structuredClone(tabs.map(t => sheets.find(s => s.id === t.id))),
    writeHighlights: async batches => { writes.push(batches); for (const b of batches) for (const { r } of b.changes) sheets.find(s => s.id === b.id).cells['A' + r].fill = '#EA3323'; } };
}
test('scans only the chosen sheets and rejects an empty choice', async () => {
  const task = createHighlightTask(book(), 'excel:x', '1');
  const report = await task.scan({ scope: 'tabs', tabIds: ['3', '1'], columns: ['A'] });
  assert.deepEqual(report.rows.map(r => r.id), ['1', '3']);
  assert.match(buildIssueReport(report).summary, /2 tab đã chọn/);
  await assert.rejects(task.scan({ scope: 'tabs', tabIds: [] }), /ít nhất một sheet/);
});
test('a rechecked sheet can still be filled; without the recheck a stale preview is refused', async () => {
  const b = book(), task = createHighlightTask(b, 'excel:x', '1');
  const edit = () => { b.sheets[0].cells.A5.text = '1'; b.sheets[0].signature += '!'; };
  let report = await task.scan({ columns: ['A'] });
  edit();
  const fresh = await task.refresh(report, ['1']);
  assert.deepEqual(fresh.rows[0].issues.map(i => i.address), ['A6']);assert.equal(fresh.rows[1], report.rows[1]);
  await assert.rejects(task.apply(report), /quét lại/);
  const done = await task.apply(fresh);
  assert.deepEqual(done.rows.map(r => r.status), ['applied', 'applied', 'applied']);assert.deepEqual(b.writes[0][0].changes, [{ r: 6, c: 1 }]);
  report = await task.scan({ columns: ['A'] });
  b.sheets[1].name = 'đổi';
  await assert.rejects(task.refresh(report, ['2']), /đổi tên/);
});

test('filtered navigation can cross an already corrected sheet and search full text and suggestions', () => {
  const data = [
    row('1', [issue('G5', { blocked:'review', suggestion:'Bổ sung tờ số' })]),
    row('2', [issue('A5')]),
    row('3', [issue('D6', { blocked:'review', fullValue:'Trích yếu đầy đủ' })])
  ];
  assert.equal(kindCounts(data).review, 2);
  const groups = filterIssues(data, { kind:'review' });
  const visible = reviewRows(data, groups);
  const current = { id:'2', address:'D5', r:5, c:4 };
  assert.equal(stepIssue(visible, current, -1).issue.address, 'G5');
  assert.equal(stepIssue(visible, current, 1).issue.address, 'D6');
  assert.equal(filterIssues(data, { query:'bo sung' })[0].row.id, '1');
  assert.equal(filterIssues(data, { query:'day du' })[0].row.id, '3');
  assert.match(issueText(groups), /Gợi ý: Bổ sung tờ số/);
  assert.equal(countSelected(selectAll(data), groups).total, 0);
});

test('changing year, attachment header or a formula invalidates the audit', () => {
  const model = { maxRow:5, cells:{ A5:{ text:'1' } } };
  const signatures = new Set([auditSignature(model)]);
  for (const [address, value] of [['A3',{ text:'Năm: 2024' }],['H4',{ text:'MSHSKT' }],['A5',{ text:'1', formula:'ROW()-4' }]]) {
    model.cells[address] = value;
    signatures.add(auditSignature(model));
  }
  assert.equal(signatures.size, 4);
});
