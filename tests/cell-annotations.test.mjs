import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { WorkbookModel } from '../src/lib/workbook-model.js';
import { GoogleSheetProvider } from '../src/lib/services/google-sheet-provider.js';

const sampleBytes = readFileSync(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx', import.meta.url));

test('local xlsx cell notes and threaded comments survive undo, redo, export and reopen', async () => {
  const wb = new WorkbookModel();
  const info = await wb.open(sampleBytes);
  const sheetId = info.sheets[0].id;

  // Add a cell note and verify undo/redo
  await wb.edit(sheetId, [{ r: 5, c: 2, note: 'Kiểm tra số tờ bản scan' }]);
  let sh = await wb.sheet(sheetId);
  assert.equal(sh.cells.B5.note, 'Kiểm tra số tờ bản scan');

  wb.undo();
  sh = await wb.sheet(sheetId);
  assert.equal(sh.cells.B5?.note, undefined);

  wb.redo();
  sh = await wb.sheet(sheetId);
  assert.equal(sh.cells.B5.note, 'Kiểm tra số tờ bản scan');

  // Add a threaded comment, reply, and resolve
  const added = await wb.commentAction(sheetId, {
    action: 'add',
    cell: 'D5',
    content: 'Cần đối chiếu lại ngày ký',
    author: 'Huy'
  });
  assert.equal(added.comments.length, 1);
  const cid = added.item.id;
  await wb.commentAction(sheetId, {
    action: 'reply',
    commentId: cid,
    content: 'Đã kiểm tra xong',
    author: 'Lan'
  });
  const resolved = await wb.commentAction(sheetId, {
    action: 'resolve',
    commentId: cid
  });
  assert.equal(resolved.comments[0].resolved, true);
  assert.equal(resolved.comments[0].replies.length, 1);

  // Export and reopen in a fresh WorkbookModel
  const exported = await wb.exportBytes(sheetId);
  const wb2 = new WorkbookModel();
  const info2 = await wb2.open(exported);
  const sh2 = await wb2.sheet(info2.sheets[0].id);
  assert.equal(sh2.cells.B5.note, 'Kiểm tra số tờ bản scan');

  const comments2 = await wb2.listComments();
  assert.equal(comments2.length, 1);
  assert.equal(comments2[0].cell, 'D5');
  assert.equal(comments2[0].text, 'Cần đối chiếu lại ngày ký');
  assert.equal(comments2[0].resolved, true);
  assert.equal(comments2[0].replies.length, 1);
  assert.equal(comments2[0].replies[0].text, 'Đã kiểm tra xong');
});

test('GoogleSheetProvider tracks cell notes in pendingOps/undo and delegates Drive comments', async () => {
  const savedOps = [];
  const fakeComments = [];
  const api = {
    open: async () => ({
      sessionId: 'sess-1',
      spreadsheetId: '1SpreadsheetIdExample_0123456789',
      title: 'Hồ sơ',
      url: 'https://docs.google.com/spreadsheets/d/1SpreadsheetIdExample_0123456789/edit#gid=0',
      activeGid: 0,
      sheets: [{ id: 'gid:0', gid: 0, name: '1-1', color: '', visible: true }]
    }),
    readSheet: async () => ({
      id: 'gid:0',
      gid: 0,
      name: '1-1',
      color: '',
      maxRow: 10,
      maxCol: 8,
      cells: { B5: { text: '79', raw: '79', formula: false, style: {}, note: 'Ghi chú cũ' } },
      widths: {},
      heights: {},
      merges: [],
      protected: false
    }),
    save: async (_sid, ops) => {
      savedOps.push(...ops);
      return { spreadsheetId: '1SpreadsheetIdExample_0123456789', title: 'Hồ sơ', newGids: {}, appliedRequests: ops.length };
    },
    close: async () => {},
    rememberTab: async () => {},
    listComments: async () => [...fakeComments],
    addComment: async (_sid, content, sheet, cell) => {
      const item = { id: 'c1', author: 'SA', text: content, time: '2026-12-08T00:00:00Z', resolved: false, sheet, cell, quoted: '', replies: [] };
      fakeComments.push(item);
      return item;
    },
    replyComment: async (_sid, _cid, content, action) => ({ id: 'r1', author: 'SA', text: content, time: '2026-12-08T00:01:00Z', action }),
    deleteComment: async (_sid, cid) => {
      const idx = fakeComments.findIndex(c => c.id === cid);
      if (idx >= 0) fakeComments.splice(idx, 1);
    }
  };

  const provider = new GoogleSheetProvider(api);
  await provider.open('1SpreadsheetIdExample_0123456789');
  let sh = await provider.sheet('gid:0');
  assert.equal(sh.cells.B5.note, 'Ghi chú cũ');

  await provider.edit('gid:0', [{ r: 5, c: 2, note: 'Ghi chú mới' }]);
  sh = await provider.sheet('gid:0');
  assert.equal(sh.cells.B5.note, 'Ghi chú mới');
  assert.equal(provider.pendingOps.length, 1);
  assert.equal(provider.pendingOps[0].cells[0].hasNote, true);
  assert.equal(provider.pendingOps[0].cells[0].note, 'Ghi chú mới');

  provider.undo();
  sh = await provider.sheet('gid:0');
  assert.equal(sh.cells.B5.note, 'Ghi chú cũ');
  assert.equal(provider.pendingOps.length, 0);

  provider.redo();
  await provider.saveRemote();
  assert.equal(savedOps.length, 1);
  assert.equal(savedOps[0].cells[0].note, 'Ghi chú mới');

  const created = await provider.addComment({ content: 'Kiểm tra ô B5', sheet: '1-1', cell: 'B5', quoted: '79' });
  assert.equal(created.id, 'c1');
  assert.equal((await provider.listComments()).length, 1);
  const rep = await provider.replyComment({ commentId: 'c1', content: 'OK', action: 'resolve' });
  assert.equal(rep.action, 'resolve');
  await provider.deleteComment('c1');
  assert.equal((await provider.listComments()).length, 0);
});
