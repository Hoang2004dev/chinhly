import test from 'node:test';
import assert from 'node:assert/strict';
import { countSheetComments } from '../src/lib/comment-counts.js';

test('counts unresolved cell threads by sheet id or Google sheet name', () => {
  const sheets = [{ id: 'local', name: 'Trang mới' }, { id: 'gid:2', name: 'Hồ sơ' }];
  const counts = countSheetComments(sheets, [
    { sheetId: 'local', sheet: 'Tên cũ', cell: 'A1' },
    { sheet: ' HỒ SƠ ', cell: 'B2' },
    { sheet: 'Hồ sơ', cell: 'C3', resolved: true },
    { sheet: 'Hồ sơ', cell: '' },
    { sheet: 'Không còn', cell: 'A1' },
    { sheetId: 'deleted', sheet: 'Hồ sơ', cell: 'A1' }
  ]);
  assert.deepEqual({ ...counts }, { local: 1, 'gid:2': 1 });
});
