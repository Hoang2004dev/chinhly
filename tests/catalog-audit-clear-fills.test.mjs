import test from 'node:test';
import assert from 'node:assert/strict';
import { isAuditRedFill, buildClearFillChanges } from '../src/lib/catalog-audit.js';

const styledCell = (fill, text = 'x') => ({ text, raw: text, style: fill ? { fill } : {} });

test('isAuditRedFill recognizes audit reds and ignores non-red colors', () => {
  assert.equal(isAuditRedFill('#EA3323'), true);
  assert.equal(isAuditRedFill('#ff0000'), true);
  assert.equal(isAuditRedFill('#e06666'), true);
  assert.equal(isAuditRedFill('#FFFF00'), false);
  assert.equal(isAuditRedFill('#00B050'), false);
  assert.equal(isAuditRedFill('#FFFFFF'), false);
  assert.equal(isAuditRedFill(''), false);
});

test('buildClearFillChanges supports red-only vs all-fill mode and column scoping', () => {
  const sheet = {
    name: '1-1',
    cells: {
      A5: styledCell('#EA3323', '1'),
      B5: styledCell('#FFFF00', '01/QĐ'),
      C5: styledCell('#FF0000', '2015'),
      D5: styledCell('', 'Trích yếu'),
      H5: styledCell('#00B050', '1'),
    },
  };

  assert.deepEqual(buildClearFillChanges(sheet, { mode: 'red' }), [
    { r: 5, c: 1, format: { fill: '' } },
    { r: 5, c: 3, format: { fill: '' } },
  ]);

  assert.deepEqual(buildClearFillChanges(sheet, { mode: 'all' }), [
    { r: 5, c: 1, format: { fill: '' } },
    { r: 5, c: 2, format: { fill: '' } },
    { r: 5, c: 3, format: { fill: '' } },
    { r: 5, c: 8, format: { fill: '' } },
  ]);

  assert.deepEqual(buildClearFillChanges(sheet, { mode: 'all', columns: ['B', 'C'] }), [
    { r: 5, c: 2, format: { fill: '' } },
    { r: 5, c: 3, format: { fill: '' } },
  ]);
});
