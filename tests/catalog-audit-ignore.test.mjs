import test from 'node:test';
import assert from 'node:assert/strict';
import { AUDIT_RED, auditCatalogSheet, buildAuditHighlightChanges } from '../src/lib/catalog-audit.js';
import {
  applyIgnoredIssuesToResult,
  auditDocumentKey,
  auditIssueKey,
  clearIgnoredAuditIssues,
  ignoreAuditIssue,
  loadIgnoredAuditIssues,
  unignoreAuditIssue
} from '../src/lib/catalog-audit-ignore.js';

function createMemoryStorage() {
  const data = new Map();
  return {
    getItem(k) {
      return data.has(k) ? data.get(k) : null;
    },
    setItem(k, v) {
      data.set(k, String(v));
    },
    removeItem(k) {
      data.delete(k);
    }
  };
}

test('auditDocumentKey builds isolated keys for Google Sheet ID vs local filename', () => {
  assert.equal(auditDocumentKey({ spreadsheetId: 'abc123', fileName: 'test.xlsx' }), 'gsheet:abc123');
  assert.equal(auditDocumentKey({ spreadsheetId: '', fileName: 'test.xlsx' }), 'local:test.xlsx');
  assert.equal(auditDocumentKey({}), '');
});

test('ignoreAuditIssue, unignoreAuditIssue, clearIgnoredAuditIssues persist per Google Sheet ID without cross-leaking', () => {
  const storage = createMemoryStorage();
  const keyA = auditDocumentKey({ spreadsheetId: 'sheet-A' });
  const keyB = auditDocumentKey({ spreadsheetId: 'sheet-B' });

  const issue1 = { r: 5, c: 2, address: 'B5', category: 'Lỗi số văn bản', message: 'Khuyết văn bản 4', sample: '5/2020' };
  const issue2 = { r: 6, c: 3, address: 'C6', category: 'Sai năm', message: 'Sai năm ngày tháng 2019', sample: '01/02/2019' };

  ignoreAuditIssue(keyA, 'tab-1', '1-1', issue1, 'Hồ sơ thực tế lỗi', storage);
  ignoreAuditIssue(keyA, 'tab-2', '1-2', issue2, 'Hồ sơ thực tế lỗi', storage);
  ignoreAuditIssue(keyB, 'tab-1', '1-1', issue1, 'Hồ sơ thực tế lỗi', storage);

  const loadedA = loadIgnoredAuditIssues(keyA, storage);
  const loadedB = loadIgnoredAuditIssues(keyB, storage);
  assert.equal(loadedA.size, 2);
  assert.equal(loadedB.size, 1);

  const k1 = auditIssueKey('tab-1', issue1);
  unignoreAuditIssue(keyA, k1, storage);
  assert.equal(loadIgnoredAuditIssues(keyA, storage).size, 1);
  assert.equal(loadIgnoredAuditIssues(keyB, storage).size, 1);

  clearIgnoredAuditIssues(keyA, {}, storage);
  assert.equal(loadIgnoredAuditIssues(keyA, storage).size, 0);
  assert.equal(loadIgnoredAuditIssues(keyB, storage).size, 1);
});

test('applyIgnoredIssuesToResult hides ignored error from highlights, recalculates >=3/10 resubmit, and invalidates on sample change', () => {
  const storage = createMemoryStorage();
  const docKey = auditDocumentKey({ spreadsheetId: '1IC9utod4jKVVsZDsS7cRrNpFQPK_m_za2cSWO0UkbBo' });

  const makeSheet = (row3Date) => {
    const cells = {
      A1: { text: 'STT', raw: 'STT' },
      B1: { text: 'Số, ký hiệu văn bản', raw: 'Số, ký hiệu văn bản' },
      C1: { text: 'Ngày tháng văn bản', raw: 'Ngày tháng văn bản' },
      D1: { text: 'Tên loại và trích yếu nội dung văn bản', raw: 'Tên loại và trích yếu nội dung văn bản' },
      E1: { text: 'Tác giả văn bản', raw: 'Tác giả văn bản' },
      F1: { text: 'Tờ số/ Trang số', raw: 'Tờ số/ Trang số' }
    };
    for (let i = 1; i <= 10; i++) {
      const r = i + 1;
      const dateVal = i === 2 || i === 5 ? '01/05/2019' : i === 3 ? row3Date : '01/05/2020';
      cells[`A${r}`] = { text: String(i), raw: String(i) };
      cells[`B${r}`] = { text: `${i}/2020`, raw: `${i}/2020` };
      cells[`C${r}`] = { text: dateVal, raw: dateVal };
      cells[`D${r}`] = { text: `Quyết định số ${i}`, raw: `Quyết định số ${i}` };
      cells[`E${r}`] = { text: 'UBND phường Trung Dũng', raw: 'UBND phường Trung Dũng' };
      cells[`F${r}`] = { text: String(i), raw: String(i) };
    }
    return { id: 'tab-1', name: '1-1', maxRow: 11, maxCol: 6, cells, merges: [] };
  };

  const res = auditCatalogSheet(makeSheet('01/05/2019'));
  assert.equal(res.needsResubmit, true);
  assert.equal(res.issues.length, 3);

  // Ignore the 2nd issue (C4)
  const issueC4 = res.issues.find((i) => i.address === 'C4');
  const map = ignoreAuditIssue(docKey, res.sheetId, res.sheetName, issueC4, undefined, storage);

  const filtered = applyIgnoredIssuesToResult(res, map);
  assert.equal(filtered.activeIssues.length, 2);
  assert.equal(filtered.ignoredIssues.length, 1);
  assert.equal(filtered.activeNeedsResubmit, false);
  assert.deepEqual(
    buildAuditHighlightChanges({ ...filtered, issues: filtered.activeIssues }),
    [
      { r: 3, c: 3, format: { fill: AUDIT_RED, color: '#000000' } },
      { r: 6, c: 3, format: { fill: AUDIT_RED, color: '#000000' } }
    ]
  );

  // If the cell's value changes to a different erroneous date, the old ignore does NOT suppress it
  const changedRes = auditCatalogSheet(makeSheet('02/06/2018'));
  const filteredChanged = applyIgnoredIssuesToResult(changedRes, map);
  assert.equal(filteredChanged.activeIssues.length, 3);
  assert.equal(filteredChanged.ignoredIssues.length, 0);
  assert.equal(filteredChanged.activeNeedsResubmit, true);
});
