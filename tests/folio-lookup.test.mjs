import test from 'node:test';
import assert from 'node:assert/strict';
import { indexFolios, matchingFolios, parseFolioRange } from '../src/lib/folio-lookup.js';

const cells = Object.fromEntries(Object.entries({
  F4: '12', F12: '112', F7: '12a', D7: 'Phụ lục', F6: '10–14', D6: 'Công văn',
  F11: '014 — 16b', A8: '12', F9: '14-10', F10: 'khuyết', F13: '12B', F14: 5,
}).map(([key, text]) => [key, { text }]));
const entries = indexFolios(cells);
const rows = query => matchingFolios(entries, parseFolioRange(query)).map(entry => entry.row);

test('dò số nguyên và khoảng giao nhau theo thứ tự dòng ở cột F', () => {
  assert.deepEqual(rows('12'), [6]);
  assert.deepEqual(rows('12–14'), [6, 7, 11, 13]);
  assert.deepEqual(rows('16B'), [11]);
  assert.deepEqual(rows('12A'), [6, 7]);
  assert.deepEqual(rows('5'), [14]);
  assert.equal(entries[0].title, 'Công văn');
});

test('loại giá trị trống, đảo khoảng, số 0 và truy vấn sai định dạng', () => {
  for (const query of ['', '0', '3-1', '15b–15a', '9/12', '3.5', '9007199254740993']) {
    assert.equal(parseFolioRange(query), null);
    assert.deepEqual(rows(query), []);
  }
});
