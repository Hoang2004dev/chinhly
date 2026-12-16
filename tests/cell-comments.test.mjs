import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import {
  isRedCellColor,
  collectSheetComments,
  countSheetComments,
  cellCommentSummary,
  commentAuthorName,
  applyReviewerPrefix
} from '../src/lib/cell-comments.js';
import { WorkbookModel } from '../src/lib/workbook-model.js';

const sample = await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx', import.meta.url));
const commentNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

test('toolbar counts match the list for mixed notes, resolved threads and blank cells', () => {
  const model = { cells:{
    A1:{ text:'no notes' }, B1:{ note:'   ' }, C2:{ note:'Ghi chú' },
    A3:{ comments:[{status:'RESOLVED'}] },
    B4:{ comments:[{status:'OPEN'}, {status:'RESOLVED'}] },
    C5:{ note:'note',comments:[{status:'RESOLVED'}] },
    invalid:{ note:'outside the grid' },
  }};
  const items = collectSheetComments(model);
  assert.deepEqual(countSheetComments(model), {total:items.length,open:items.filter(item => item.hasOpen).length});
  assert.deepEqual(countSheetComments(null), {total:0,open:0});
});

test('isRedCellColor detects red and light-red highlights without matching other hues', () => {
  assert.equal(isRedCellColor('#FF0000'), true);
  assert.equal(isRedCellColor('#c00000'), true);
  assert.equal(isRedCellColor('#F4CCCC'), true);
  assert.equal(isRedCellColor('#FFFFFF'), false);
  assert.equal(isRedCellColor('#FFFF00'), false);
  assert.equal(isRedCellColor('#00B050'), false);
  assert.equal(isRedCellColor('#0070C0'), false);
  assert.equal(isRedCellColor(''), false);
});

test('collectSheetComments sorts cells, includes blank noted cells, and filters red highlights and Vietnamese queries', () => {
  const model = {
    cells: {
      C5: { text: '120', style: { fill: '#FF0000' }, note: 'Sai đơn giá, đội sau kiểm tra' },
      A2: { text: '', style: {}, note: 'Thiếu số chứng từ' },
      B1: { text: 'OK', style: { fill: '#FFFFFF' }, note: '   ' },
      B3: { text: 'Nguyễn Văn A', style: { fill: '#F4CCCC' }, note: 'Dò lại họ tên' },
    },
  };

  const all = collectSheetComments(model);
  assert.deepEqual(all.map((x) => x.address), ['A2', 'B3', 'C5']);
  assert.equal(all[0].isRedFill, false);
  assert.equal(all[1].isRedFill, true);
  assert.equal(all[2].isRedFill, true);

  assert.deepEqual(collectSheetComments(model, '', 'red').map((x) => x.address), ['B3', 'C5']);
  assert.deepEqual(collectSheetComments(model, 'chung tu', 'all').map((x) => x.address), ['A2']);
  assert.deepEqual(collectSheetComments(model, 'nguyen c5', 'all').map((x) => x.address), []);
  assert.deepEqual(collectSheetComments(model, 'don gia', 'red').map((x) => x.address), ['C5']);
});

test('cellCommentSummary and collectSheetComments handle Google Sheet threaded comments, authors, resolve states, and reviewer prefix', () => {
  assert.equal(applyReviewerPrefix('Thiếu số tờ', 'Lan'), '[Lan] Thiếu số tờ');
  assert.equal(applyReviewerPrefix('[Lan] Thiếu số tờ', 'Lan'), '[Lan] Thiếu số tờ');
  assert.equal(commentAuthorName({ author: { displayName: 'Minh', me: false } }), 'Minh');
  assert.equal(commentAuthorName({ author: { displayName: 'ServiceBot', me: true } }), 'ServiceBot (App)');

  const model = {
    cells: {
      B2: {
        text: '100',
        style: { fill: '#FF0000' },
        comments: [
          {
            commentId: 'c1',
            status: 'OPEN',
            headPost: { postId: 'p1', content: 'Cần dò lại', createTime: '2026-12-15T02:00:00Z', author: { displayName: 'Minh', me: false } },
            replies: [{ postId: 'p2', content: 'Đang kiểm tra', author: { displayName: 'Lan', me: true } }]
          }
        ]
      },
      D4: {
        text: '',
        style: {},
        comments: [
          {
            commentId: 'c2',
            status: 'RESOLVED',
            headPost: { postId: 'p3', content: 'Đã bổ sung xong', author: { displayName: 'Hùng', me: false } },
            replies: [{ postId: 'p4', commentAction: 'RESOLVE', author: { displayName: 'Minh', me: false } }]
          }
        ]
      }
    }
  };

  const sB2 = cellCommentSummary(model.cells.B2);
  assert.equal(sB2.hasOpen, true);
  assert.equal(sB2.onlyResolved, false);
  assert.equal(sB2.primaryAuthor, 'Minh');
  assert.equal(sB2.primaryReplyCount, 1);

  const sD4 = cellCommentSummary(model.cells.D4);
  assert.equal(sD4.hasOpen, false);
  assert.equal(sD4.onlyResolved, true);

  assert.deepEqual(collectSheetComments(model, '', 'open').map((x) => x.address), ['B2']);
  assert.deepEqual(collectSheetComments(model, '', 'resolved').map((x) => x.address), ['D4']);
  assert.deepEqual(collectSheetComments(model, 'hung', 'all').map((x) => x.address), ['D4']);
  assert.deepEqual(collectSheetComments(model, 'kiem tra', 'open').map((x) => x.address), ['B2']);
});

test('WorkbookModel loads legacy comments and threadedComments onto cells including blank cells', async () => {
  const z = await JSZip.loadAsync(sample);
  z.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rIdC" Type="${commentNs}/comments" Target="../comments1.xml"/>` +
      `<Relationship Id="rIdT" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>` +
    `</Relationships>`
  );
  z.file(
    'xl/comments1.xml',
    `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `<authors><author>User</author></authors>` +
      `<commentList><comment ref="Z99" authorId="0"><text><t>Ghi chú ô trống</t></text></comment></commentList>` +
    `</comments>`
  );
  z.file(
    'xl/threadedComments/threadedComment1.xml',
    `<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">` +
      `<threadedComment ref="A4" id="{1}"><text>Cần kiểm tra lại</text></threadedComment>` +
      `<threadedComment ref="A4" id="{2}" parentId="{1}"><text>Đã xác nhận thiếu</text></threadedComment>` +
    `</ThreadedComments>`
  );

  const model = new WorkbookModel();
  await model.open(await z.generateAsync({ type: 'uint8array' }));
  const sheet = await model.sheet(model.sheets[0].id);
  assert.equal(sheet.cells.Z99.note, 'Ghi chú ô trống');
  assert.equal(sheet.cells.Z99.text, '');
  assert.equal(sheet.cells.A4.note, 'Cần kiểm tra lại\nĐã xác nhận thiếu');
});
