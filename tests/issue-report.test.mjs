import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildAuditIssueReport,
  formatIssueReportText,
  formatIssueReportCsv,
} from '../src/lib/issue-report.js';
import { cellEditValue } from '../src/lib/cell-edit-value.js';

test('buildAuditIssueReport formats structured text and BOM CSV in Vietnam timezone', () => {
  const results = [
    {
      sheetName: '1-1',
      skipped: false,
      activeIssues: [
        {
          address: 'C5',
          category: 'Ngày tháng',
          severity: 'error',
          sample: '2015',
          message: 'Sai năm trong hộp',
          suggestion: '2016',
        },
      ],
    },
    {
      sheetName: 'DANH MỤC',
      skipped: true,
      skipReason: 'Tab tổng hợp',
    },
  ];
  const report = buildAuditIssueReport(
    results,
    { docType: 'van_ban_di', columns: ['A', 'B', 'C'], detailed: true, scopeLabel: 'Toàn bộ' },
    new Date('2026-05-01T08:15:30Z')
  );
  assert.equal(report.checkedTabs, 1);
  assert.equal(report.skippedTabs, 1);
  assert.equal(report.issueCount, 1);
  assert.match(report.summary, /Văn bản đi/);
  assert.match(report.summary, /Cột A, B, C/);

  const text = formatIssueReportText(report);
  assert.match(text, /\[Tab: 1-1\]/);
  assert.match(text, /C5 \[Lỗi · Ngày tháng\] Sai năm trong hộp/);
  assert.match(text, /Gợi ý: 2016/);

  const csv = formatIssueReportCsv(report);
  assert.ok(csv.startsWith('\uFEFFTab,Ô,Mức độ'));
  assert.match(csv, /1-1,C5,Lỗi,Ngày tháng,2015,Sai năm trong hộp,2016/);
});

test('cellEditValue uses formatted DD/MM/YYYY date for live Google date cells and raw otherwise', () => {
  assert.equal(cellEditValue({ raw: 46143, text: '01/05/2026', dateValue: true, formula: false }, true), '01/05/2026');
  assert.equal(cellEditValue({ raw: '=TODAY()', text: '01/05/2026', dateValue: true, formula: true }, true), '=TODAY()');
  assert.equal(cellEditValue({ raw: 46143, text: '01/05/2026', dateValue: true, formula: false }, false), '46143');
  assert.equal(cellEditValue({ raw: '0007', text: '0007' }, true), '0007');
});
