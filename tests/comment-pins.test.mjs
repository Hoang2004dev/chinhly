import test from 'node:test';
import assert from 'node:assert/strict';
import { COMMENT_PINS_KEY, readCommentPins, toggleCommentPin, pinnedCommentsByCell } from '../src/lib/comment-pins.js';

test('comment pins persist as IDs and appear only at their own sheet and cell', () => {
  const storage = { getItem: key => key === COMMENT_PINS_KEY ? '["a","b"]' : null };
  let pins = readCommentPins(storage);
  pins = toggleCommentPin(pins, 'b');
  pins = toggleCommentPin(pins, 'c');
  const comments = [
    { id: 'a', sheetId: 'one', sheet: 'Tên cũ', cell: 'b5', text: 'Kiểm tra' },
    { id: 'b', sheetId: 'one', cell: 'B5', text: 'Đã bỏ ghim' },
    { id: 'c', sheet: ' Trang 1 ', cell: 'C6', text: 'Google' },
    { id: 'a', sheetId: 'two', cell: 'B5', text: 'Trang khác' },
    { id: 'c', cell: 'C6', text: 'Không có trang' }
  ];
  const result = pinnedCommentsByCell(comments, pins, 'one', 'trang 1');
  assert.deepEqual(Object.keys(result), ['B5', 'C6']);
  assert.equal(result.B5[0].text, 'Kiểm tra');
  assert.equal(result.C6[0].text, 'Google');
  assert.deepEqual([...readCommentPins({getItem(){throw Error('denied');}})], []);
});
