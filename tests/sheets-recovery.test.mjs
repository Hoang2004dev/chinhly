import test from 'node:test';
import assert from 'node:assert/strict';
import { createSheetsRecovery, listSheetsRecovery } from '../src/lib/services/sheets-recovery.js';
import { GoogleSheetProvider } from '../src/lib/services/google-sheet-provider.js';

function memoryStorage() {
  const data = new Map();
  return {
    get length() { return data.size; }, key(i) { return [...data.keys()][i] ?? null; },
    getItem(k) { return data.get(k) ?? null; }, setItem(k, v) { data.set(k, String(v)); },
    removeItem(k) { data.delete(k); }
  };
}

test('recovery retains separate sessions and only removes an acknowledged empty session', () => {
  const storage = memoryStorage();
  const a = createSheetsRecovery(storage, 'sheet-a', 'A', '1');
  const b = createSheetsRecovery(storage, 'sheet-a', 'A', '2');
  const c = createSheetsRecovery(storage, 'sheet-b', 'B', '1');
  a.setOps([{ op: 'updateCells', cells: [{ value: 'chưa lưu' }] }]);
  a.setDraft({ address: 'A1', value: 'đang nhập' });
  a.setOps([], 'pending');
  b.setOps([{ op: 'deleteDimension' }], 'sending');
  c.setOps([{ op: 'updateCells' }]);
  assert.equal(listSheetsRecovery(storage, 'sheet-a').length, 2);
  assert.equal(listSheetsRecovery(storage, 'sheet-b').length, 1);
  a.setDraft(null);
  assert.deepEqual(listSheetsRecovery(storage, 'sheet-a').map(x => x.record.state), ['sending']);
});

test('pending changes survive a failed remote save and are never replayed automatically', async () => {
  const storage = memoryStorage();
  const journal = createSheetsRecovery(storage, 'sheet-a', 'A', '1');
  let calls = 0;
  const p = new GoogleSheetProvider({ save: async () => { calls++; throw Error('timeout'); } });
  p.spreadsheetId = 'sheet-a'; p.sessionId = 's'; p.recovery = journal;
  let value = 0;
  p._txn(() => value = 1, () => value = 0, [{ op: 'deleteDimension' }]);
  await assert.rejects(p.saveRemote(), /chưa rõ|Không xác định/);
  assert.equal(listSheetsRecovery(storage, 'sheet-a')[0].record.state, 'sending');
  await assert.rejects(p.saveRemote(), /chưa rõ/);
  assert.equal(calls, 1);
  assert.equal(value, 1);
});

test('failure to write a backup prevents the corresponding edit', () => {
  const p = new GoogleSheetProvider({});
  p.recovery = { setOps() { throw Error('full'); } };
  let value = 0;
  assert.throws(() => p._txn(() => value = 1, () => value = 0, [{ op: 'updateCells' }]), /khôi phục/);
  assert.equal(value, 0);
  assert.equal(p.pendingOps.length, 0);
});

test('edits made while a save is in flight stay backed up after acknowledgement', async () => {
  const storage = memoryStorage();
  let finish;
  const p = new GoogleSheetProvider({ save: () => new Promise(resolve => { finish = resolve; }) });
  p.spreadsheetId = 'sheet-a'; p.sessionId = 's';
  p.recovery = createSheetsRecovery(storage, 'sheet-a', 'A', '1');
  p._txn(() => {}, () => {}, [{ op: 'updateCells', n: 1 }]);
  const saving = p.saveRemote();
  assert.throws(() => p.undo(), /Đang đồng bộ/);
  p._txn(() => {}, () => {}, [{ op: 'updateCells', n: 2 }]);
  assert.equal(listSheetsRecovery(storage, 'sheet-a')[0].record.state, 'sending');
  finish({});
  await saving;
  const [backup] = listSheetsRecovery(storage, 'sheet-a');
  assert.deepEqual(backup.record.ops, [{ op: 'updateCells', n: 2 }]);
  assert.equal(backup.record.state, 'pending');
});
