import test from 'node:test';
import assert from 'node:assert/strict';
import {
  tabNameOf,
  nameKey,
  normalizeTabList,
  classifyFiles,
  filesInRange,
} from '../src/lib/excel-upload.js';

test('tabNameOf and nameKey normalize extensions, Unicode NFC, and whitespace', () => {
  assert.equal(tabNameOf('1-1.xlsx'), '1-1');
  assert.equal(tabNameOf('Hồ sơ 01.XLSM'), 'Hồ sơ 01');
  assert.equal(nameKey('  Ho\u0302\u0300   sơ  '), 'hồ sơ');
  assert.deepEqual(normalizeTabList({ tabs: [{ name: 'A' }] }), [{ name: 'A' }]);
  assert.equal(normalizeTabList(null), null);
});

test('classifyFiles detects new, existing, repeated, invalid, and unknown tabs', () => {
  const files = [
    { id: '1', name: '1-1.xlsx' },
    { id: '2', name: '1-2.xlsx' },
    { id: '3', name: '1-2.xlsm' },
    { id: '4', name: 'legacy.xls' },
    { id: '5', name: 'x'.repeat(105) + '.xlsx' },
  ];
  const classified = classifyFiles(files, [{ name: '1-1', hidden: true }]);
  assert.deepEqual(
    classified.map((f) => f.status),
    ['exists', 'new', 'repeat', 'invalid', 'invalid']
  );
  assert.match(classified[0].reason, /đang ẩn/);

  const withoutTabs = classifyFiles([{ id: '1', name: '1-1.xlsx' }], null);
  assert.equal(withoutTabs[0].status, 'unknown');
});

test('filesInRange slices forward or backward selections inclusively', () => {
  const list = [{ id: 'a' }, { id: 'b' }, { id: 'c' }, { id: 'd' }];
  assert.deepEqual(filesInRange(list, 'b', 'd').map((x) => x.id), ['b', 'c', 'd']);
  assert.deepEqual(filesInRange(list, 'd', 'b').map((x) => x.id), ['b', 'c', 'd']);
  assert.deepEqual(filesInRange(list, 'b', 'missing'), []);
});
