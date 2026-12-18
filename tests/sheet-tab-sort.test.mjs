import test from 'node:test';
import assert from 'node:assert/strict';
import {planTabSort} from '../src/lib/sheet-tab-sort.js';

const tabs = names => names.map((name, i) => ({id: String(i), name, color: i ? '' : '#000000'}));
const namesAfter = report => report.after.map(tab => tab.name);

test('the catalog example places a missing-box dossier between 1-2 and 2-4', () => {
  const source = Object.freeze(tabs(['2-4', '3', 'HSKT', '1-2', '1-1_1', 'DM', '1-1']).map(Object.freeze));
  const report = planTabSort(source);
  assert.deepEqual(namesAfter(report), ['HSKT', 'DM', '1-1', '1-1_1', '1-2', '3', '2-4']);
  assert.deepEqual(report.before.map(({kind, ...tab}) => tab), source);
  assert.deepEqual(report.before.map(tab => tab.kind), ['full', 'bare', 'text', 'full', 'full', 'text', 'full']);
  assert.deepEqual(report.after.at(-1), {...source[0], kind: 'full'});
  assert.deepEqual(report.counts, {text: 2, full: 4, bare: 1, other: 0});
  assert.equal(report.changed, 7);
  assert.equal(report.hasNumberReset, false);
  const again = planTabSort(report.after);
  assert.deepEqual(again.after, report.after);
  assert.equal(again.changed, 0);
});

test('box, dossier and optional sub compare numerically and equal keys remain stable', () => {
  const input = tabs(['10-20', '2-10', '2-2_10', '2-2-2', '02-02.02', '2-2_2', '2-2-0', '2-2', '1-1', '2', '02']);
  const report = planTabSort(input);
  assert.deepEqual(namesAfter(report), [
    '1-1', '2-2', '2-2-0', '2-2-2', '02-02.02', '2-2_2', '2-2_10', '2', '02', '2-10', '10-20'
  ]);
  assert.equal(report.hasNumberReset, false);
  assert.doesNotThrow(() => JSON.stringify(report));
});

test('a named dossier precedes its numbered parts and dot precedes comma for equal parts', () => {
  const report = planTabSort(tabs(['52-222,1', '52-222 (nguyễn văn A)', '52-222.1', '51-221']));
  assert.deepEqual(namesAfter(report), ['51-221', '52-222 (nguyễn văn A)', '52-222.1', '52-222,1']);
  assert.equal(report.counts.full, 4);
  assert.equal(planTabSort(report.after).changed, 0);
});

test('annotations preserve original names and equal-key order while parts still sort numerically', () => {
  const report = planTabSort(tabs([
    '2-5', '2-4.10', ' 2-4,2 (B) ', '2-4_2', '2-4(B)', '2-4 Nguyễn Văn A',
    '2-4.02 (A)', '2-4,1', '2-4-2', '2-4,1.2'
  ]));
  assert.deepEqual(namesAfter(report), [
    '2-4(B)', '2-4 Nguyễn Văn A', '2-4,1', '2-4_2', '2-4.02 (A)', '2-4-2',
    ' 2-4,2 (B) ', '2-4.10', '2-5', '2-4,1.2'
  ]);
  assert.equal(report.counts.other, 1);
});

test('bare dossiers join before the first strictly larger dossier even if a later box restarts numbering', () => {
  const report = planTabSort(tabs(['9', '2-1', '5', '1-9', '12', '3-10', '2', '1-9_1']));
  assert.deepEqual(namesAfter(report), ['2', '5', '1-9', '1-9_1', '2-1', '9', '3-10', '12']);
  assert.equal(report.hasNumberReset, true);
  assert.equal(planTabSort(report.after).changed, 0);
});

test('classifies Unicode letters and unrecognized formats stably, without renaming tabs', () => {
  const report = planTabSort(tabs(['!ghi chú', ' Địa chính', '2-4a', ' 2-4 ', 'Ủy ban', '2-4.1.2', ' 3', 'Án 1', '2_4']));
  assert.deepEqual(namesAfter(report), [' Địa chính', 'Ủy ban', 'Án 1', ' 3', ' 2-4 ', '!ghi chú', '2-4a', '2-4.1.2', '2_4']);
  assert.deepEqual(report.counts, {text: 3, full: 1, bare: 1, other: 4});
});

test('numbers beyond the JS safe integer range keep distinct values', () => {
  const report = planTabSort(tabs(['1-9007199254740993', '9007199254740992', '1-9007199254740992']));
  assert.deepEqual(namesAfter(report), ['1-9007199254740992', '9007199254740992', '1-9007199254740993']);
});

test('no full codes are required and unchanged positions do not count as moves', () => {
  assert.equal(planTabSort([]).changed, 0);
  assert.equal(planTabSort(tabs(['HSKT'])).changed, 0);
  const report = planTabSort(tabs(['Danh mục', '10', '2', '#']));
  assert.deepEqual(namesAfter(report), ['Danh mục', '2', '10', '#']);
  assert.equal(report.changed, 2);
});

test('refuses missing or duplicate tab identities and missing names', () => {
  for (const bad of [[{name: 'DM'}], [{id: '0'}], [{id: '1', name: 'A'}, {id: '1', name: 'B'}]]) {
    assert.throws(() => planTabSort(bad), /không hợp lệ/);
  }
});
