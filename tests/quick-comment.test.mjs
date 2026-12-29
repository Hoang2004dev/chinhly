import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { WorkbookModel } from '../src/lib/workbook-model.js';
import { GoogleSheetClient } from '../src/lib/gsheet-client.js';
import { normalizeQuickComment, planQuickComment } from '../src/lib/quick-comment.js';

const sample = await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx', import.meta.url));
const red = { fill: '#ff0000' }, none = { fill: null };
const open = async bytes => { const m = new WorkbookModel(), i = await m.open(bytes); await m.sheet(i.active); return [m, i.active]; };
const note = async (m, id, a) => (await m.sheet(id)).cells[a]?.note;
const thread = (content, extra = {}) => ({ commentId: 'c1', status: 'OPEN', headPost: { content, author: { me: true } }, replies: [], ...extra });

test('settings keep earlier texts so old quick comments are still recognised', () => {
  const s = normalizeQuickComment({ on: true, text: ' ⚠️ ', clear: 'x', used: ['❌', 3, '⚠️'] });
  assert.deepEqual(s, { on: true, text: '⚠️', clear: 'delete', used: ['⚠️', '❌'] });
  assert.deepEqual(normalizeQuickComment({ ...s, text: 'Sai' }).used, ['Sai', '⚠️', '❌']);
  assert.equal(normalizeQuickComment().on, false);
  assert.ok(normalizeQuickComment({ text: '  ' }).text);
});

test('Google plan inserts once, reopens, and clears only quick comments made by the app', () => {
  const s = normalizeQuickComment({ on: true, text: '❌', used: ['Sai'] }), at = { r: 5, c: 2 };
  const plan = (comments, marked, set = s) => planQuickComment({ comments }, at, marked, set, 'Lan');
  assert.deepEqual(planQuickComment(undefined, at, true, s, 'Lan'), [{ kind: 'insert', ...at, content: '[Lan] ❌' }]);
  assert.deepEqual(plan([thread('[Lan] ❌')], true), []);
  assert.deepEqual(plan([thread('❌', { status: 'RESOLVED' })], true), [{ kind: 'reopen', commentId: 'c1' }]);
  assert.deepEqual(plan([thread('[Hùng] Sai')], false), [{ kind: 'delete', commentId: 'c1' }]);
  assert.deepEqual(plan([thread('❌')], false, { ...s, clear: 'resolve' }), [{ kind: 'resolve', commentId: 'c1' }]);
  assert.deepEqual(plan([thread('❌', { replies: [{ content: 'Đã sửa' }] })], false), [{ kind: 'resolve', commentId: 'c1' }]);
  assert.deepEqual(plan([thread('❌', { replies: [{ content: '', commentAction: 'REOPEN' }] })], false), [{ kind: 'delete', commentId: 'c1' }]);
  assert.deepEqual(plan([thread('Sai ngày'), thread('❌', { headPost: { content: '❌', author: {} } }), thread('❌', { status: 'RESOLVED' })], false), []);
});

test('local mark writes a note, survives save, and is one undo step', async () => {
  const [m, id] = await open(sample);
  const first = await m.markCell(id, { r: 6, c: 2, format: red, note: { add: '[Lan] ❌ <Sai> & thiếu' } });
  assert.deepEqual([first.noted, first.noteError], [true, '']);
  assert.equal(first.cells.B6.note, '[Lan] ❌ <Sai> & thiếu');
  await m.markCell(id, { r: 7, c: 4, format: red, note: { add: '⚠️' } });
  const [saved, key] = await open(await m.exportBytes());
  assert.equal(await note(saved, key, 'B6'), '[Lan] ❌ <Sai> & thiếu');
  assert.equal((await saved.sheet(key)).cells.B6.style.fill.toLowerCase(), '#ff0000');
  assert.equal(await note(saved, key, 'D7'), '⚠️');

  m.undo();
  assert.equal(await note(m, id, 'D7'), undefined);
  assert.equal(await note(m, id, 'B6'), '[Lan] ❌ <Sai> & thiếu');
  m.undo();
  assert.equal(await note(m, id, 'B6'), undefined);
  m.redo();
  assert.equal(await note(m, id, 'B6'), '[Lan] ❌ <Sai> & thiếu');

  const off = await saved.markCell(key, { r: 6, c: 2, format: none, note: { remove: ['❌ <Sai> & thiếu'] } });
  assert.equal(off.noted, true);
  const kept = await saved.markCell(key, { r: 7, c: 4, format: none, note: { remove: ['khác'] } });
  assert.equal(kept.noted, false);
  await saved.markCell(key, { r: 7, c: 4, format: none, note: { remove: ['⚠️'] } });
  // Hết ghi chú thì các phần liên quan cũng được dọn.
  const z = await JSZip.loadAsync(await saved.exportBytes());
  assert.deepEqual(Object.keys(z.files).filter(p => /comments|vmlDrawing/i.test(p)), []);
  assert.doesNotMatch(await z.file('[Content_Types].xml').async('string'), /comments|vmlDrawing\d/);
  assert.doesNotMatch(await z.file('xl/worksheets/sheet1.xml').async('string'), /legacyDrawing/);
});

test('an existing note is neither overwritten nor removed', async () => {
  const [m, id] = await open(sample);
  await m.markCell(id, { r: 6, c: 2, format: red, note: { add: 'Người khác viết' } });
  const again = await m.markCell(id, { r: 6, c: 2, format: red, note: { add: '❌' } });
  assert.equal(again.noted, false);
  await m.markCell(id, { r: 6, c: 2, format: none, note: { remove: ['❌'] } });
  assert.equal(await note(m, id, 'B6'), 'Người khác viết');
});

test('quick notes follow inserted rows and cloned sheets', async () => {
  const [m, id] = await open(sample);
  await m.markCell(id, { r: 6, c: 2, format: red, note: { add: '❌' } });
  await m.rows(id, { action: 'insert', start: 5, count: 2, templateRow: 5 });
  assert.equal(await note(m, id, 'B8'), '❌');
  await m.sheetAction(id, 'clone', 'Bản sao');
  const copy = m.info().sheets.find(s => s.name === 'Bản sao').id;
  assert.equal(await note(m, copy, 'B8'), '❌');
  await m.markCell(copy, { r: 8, c: 2, format: none, note: { remove: ['❌'] } });
  assert.equal(await note(m, id, 'B8'), '❌');
  const [re] = await open(await m.exportBytes()), sheets = re.info().sheets;
  assert.equal(await note(re, sheets.find(s => s.name === 'Bản sao').id, 'B8'), undefined);
  assert.equal(await note(re, sheets[0].id, 'B8'), '❌');
  await m.markCell(id, { r: 8, c: 2, format: none, note: { remove: ['❌'] } });
  await m.rows(id, { action: 'delete', start: 5, count: 1 });
  assert.equal(await note(m, id, 'B7'), undefined);
});

function googleFixture(send = () => {}) {
  const requests = [], shown = [], server = { B3: { raw: 'x', text: 'x', formula: false, style: {} } };
  const client = new GoogleSheetClient({
    gsheetOpen: async () => ({ spreadsheetId: 'book', title: 'T', active: '10', sheets: [{ id: '10', name: 'A' }], readOnly: false }),
    gsheetReadSheet: async () => ({ id: '10', name: 'A', maxRow: 9, maxCol: 5, cells: structuredClone(server), merges: [], widths: {}, heights: {} }),
    gsheetGridUpdate: async (_b, _s, ops) => {
      requests.push(ops.map(op => op.kind));
      const after = send(ops);
      for (const op of ops) {
        if (op.kind === 'format') server.B3.style = op.format.fill ? { fill: op.format.fill } : {};
        else if (after) continue;
        else server.B3.comments = op.kind === 'insertcomment' ? [thread(op.content)] : [];
      }
      if (after) throw after;
    },
  }, { pollMs: 0, writeDebounceMs: 20, onRemoteUpdate: (_id, patch) => shown.push(patch.B3?.style?.fill) });
  return { client, requests, shown, server };
}
const at = { r: 3, c: 2 }, quick = normalizeQuickComment({ on: true, text: '❌' });
const openGoogle = async client => { await client.open('1AbC_dEf-1234567890'); await client.sheet('10'); };
const plan = async (client, marked) => planQuickComment((await client.sheet('10')).cells.B3, at, marked, quick);

test('Google: colour and comment travel in one request; undo restores only the colour', async () => {
  const { client, requests, shown } = googleFixture();
  await openGoogle(client);
  const done = await client.markCell('10', { ...at, format: red }, await plan(client, true));
  assert.deepEqual(requests, [['format', 'insertcomment']]);
  assert.equal(done.commentError, '');
  assert.equal(shown[0], '#ff0000');
  let cell = (await client.sheet('10')).cells.B3;
  assert.equal(cell.style.fill, '#ff0000');
  assert.equal(cell.comments[0].headPost.content, '❌');
  await client.undo(); await client.flushWrites();
  await client.redo(); await client.flushWrites();
  assert.deepEqual(requests.slice(1), [['format'], ['format']]);
  await client.markCell('10', { ...at, format: none }, await plan(client, false));
  assert.deepEqual(requests.at(-1), ['format', 'deletecomment']);
  cell = (await client.sheet('10')).cells.B3;
  assert.deepEqual([cell.comments, cell.style.fill], [[], undefined]);
  client.close();
});

test('Google: a rejected comment still leaves the cell coloured and is reported', async () => {
  // Cả nhóm bị từ chối: tô màu lại bằng yêu cầu riêng.
  const all = googleFixture(ops => { if (ops.length > 1) throw Error('PERMISSION: không được comment'); });
  await openGoogle(all.client);
  const first = await all.client.markCell('10', { ...at, format: red }, await plan(all.client, true));
  await all.client.flushWrites();
  assert.match(first.commentError, /không được comment/);
  assert.deepEqual(all.requests, [['format', 'insertcomment'], ['format']]);
  assert.equal(all.server.B3.style.fill, '#ff0000');
  all.client.close();
  // Màu đã áp dụng, riêng comment hỏng: không gửi lại.
  const part = googleFixture(ops => ops.length > 1 ? Error('COMMENT_FAILED: hỏng') : null);
  await openGoogle(part.client);
  const second = await part.client.markCell('10', { ...at, format: red }, await plan(part.client, true));
  assert.equal(second.commentError, 'hỏng');
  assert.equal(part.requests.length, 1);
  assert.equal((await part.client.sheet('10')).cells.B3.style.fill, '#ff0000');
  part.client.close();
  // Lỗi mạng tạm: trả lại màu cũ.
  const rate = googleFixture(() => { throw Error('RATE_LIMIT: chậm lại'); });
  await openGoogle(rate.client);
  await assert.rejects(rate.client.markCell('10', { ...at, format: red }, await plan(rate.client, true)), /RATE_LIMIT/);
  assert.deepEqual(rate.shown, ['#ff0000', undefined]);
  rate.client.close();
});

test('renaming a sheet used in a formula keeps notes and does not duplicate them', async () => {
  const [m, id] = await open(sample), other = m.info().sheets[1];
  await m.edit(id, [{ r: 7, c: 4, value: "='" + other.name + "'!A5" }]);
  await m.markCell(id, { r: 6, c: 2, format: red, note: { add: '❌' } });
  // Mở lại để công thức nằm trong XML của sheet, không phải trong các ô vừa sửa.
  const [k, key] = await open(await m.exportBytes());
  await k.sheetAction(k.info().sheets[1].id, 'rename', 'Tên mới');
  assert.equal(await note(k, key, 'B6'), '❌');
  assert.equal((await k.markCell(key, { r: 6, c: 2, format: red, note: { add: '❌' } })).noted, false);
  k.undo(); k.undo();
  assert.equal(await note(k, key, 'B6'), '❌');
});
