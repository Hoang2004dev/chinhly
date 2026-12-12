import test from 'node:test';
import assert from 'node:assert/strict';
import {
  DAILY_REPORT_STORAGE_KEY,
  countSheetRecordsFromRow,
  todayKey,
  formatDateVi,
  normalizeDailyReport,
  upsertDailyEntry,
  toggleDailyEntry,
  updateDailyEntry,
  removeDailyEntry,
  clearDailyDate,
  listReportDates,
  summarizeDay,
  formatReportTabText,
  formatDailyListText,
  formatDifficultFilesMarkdown,
  serializeDailyReportTxt,
  parseDailyReportTxt,
  mergeDailyReports
} from '../src/lib/daily-report.js';
import { defaultDailyReport, defaultKeys, normalizeKeymap, shortcutAction } from '../src/lib/keys.js';

test('daily report tracks rà soát and đẩy per date without duplicates', () => {
  assert.equal(DAILY_REPORT_STORAGE_KEY, 'doi-chieu.dailyReport.v1');
  const d = todayKey(new Date(2026, 11, 10, 15, 30));
  assert.equal(d, '2026-12-10');
  assert.equal(formatDateVi(d), '10/12/2026');

  let r = {};
  ({ report: r } = upsertDailyEntry(r, d, {
    code: '101-376',
    fileName: '101-376.xlsx',
    folder: 'an_binh',
    category: 'ra_soat',
    vbCount: 45
  }));
  // Re-checking same file in same category updates instead of duplicating
  ({ report: r } = upsertDailyEntry(r, d, {
    code: '101-376',
    fileName: '101-376.xlsx',
    folder: 'an_binh',
    category: 'ra_soat',
    severity: 'Trung bình',
    symptoms: 'Viết tay nhiều'
  }));
  assert.equal(r[d].length, 1);
  assert.equal(r[d][0].vbCount, 45);
  assert.equal(r[d][0].severity, 'Trung bình');

  // Same code in 'day' category is tracked separately
  const toggled = toggleDailyEntry(r, d, {
    code: '101-376',
    fileName: '101-376.pdf',
    folder: 'an_binh',
    category: 'day',
    vbCount: 45
  });
  assert.equal(toggled.checked, true);
  r = toggled.report;
  assert.equal(r[d].length, 2);

  const summary = summarizeDay(r[d]);
  assert.deepEqual(summary, {
    total: 2,
    raSoatCount: 1,
    dayCount: 1,
    raSoatVb: 45,
    dayVb: 45,
    totalVb: 90,
    issueCount: 1
  });

  // Update, normalize, remove, clear
  r = updateDailyEntry(r, d, r[d][0].id, { reviewPages: 'Trang PDF 3-5' });
  const roundtrip = normalizeDailyReport(JSON.parse(JSON.stringify(r)));
  assert.equal(roundtrip[d][0].reviewPages, 'Trang PDF 3-5');
  assert.deepEqual(listReportDates(roundtrip), ['2026-12-10']);

  const untoggled = toggleDailyEntry(roundtrip, d, { code: '101-376', folder: 'an_binh', category: 'day' });
  assert.equal(untoggled.checked, false);
  assert.equal(untoggled.report[d].length, 1);

  const removed = removeDailyEntry(untoggled.report, d, untoggled.report[d][0].id);
  assert.equal(removed[d], undefined);
  assert.deepEqual(clearDailyDate(roundtrip, d), {});
});

test('daily report formats Tab Report, List VB, and BAO-CAO-RA-SOAT.md', () => {
  const entries = [
    {
      id: '1',
      code: '101-376',
      fileName: '101-376.pdf',
      folder: 'an_binh',
      category: 'day',
      vbCount: 30,
      docType: 'Giấy khai sinh',
      symptoms: 'Scan mờ',
      reviewPages: 'Trang PDF 4',
      severity: 'Cao'
    },
    {
      id: '2',
      code: '101-377',
      fileName: '101-377.xlsx',
      folder: 'an_binh',
      category: 'ra_soat',
      vbCount: 20,
      docType: '',
      symptoms: '',
      reviewPages: '',
      severity: ''
    }
  ];

  const tabText = formatReportTabText(entries, { folderLabel: 'an_binh' });
  assert.match(tabText, /Đẩy mục lục an_binh \(1\): 101-376/);
  assert.match(tabText, /Rà soát mục lục an_binh \(1\): 101-377/);
  assert.match(tabText, /Tổng cộng: 30 VB/);

  const listText = formatDailyListText(entries, { dateKey: '2026-12-10' });
  assert.match(listText, /# Ngày: 10\/12\/2026/);
  assert.match(listText, /101-376: 30 VB \[Đẩy\]/);
  assert.match(listText, /Tổng: 50 VB/);

  const md = formatDifficultFilesMarkdown(entries, { title: 'an_binh', onlyWithIssues: true });
  assert.match(md, /\| \[101-376\.pdf\]\(Input\/101-376\.pdf\) \| Giấy khai sinh \| Scan mờ \| Trang PDF 4 \| Cao \|/);
  assert.doesNotMatch(md, /101-377/);
});

test('daily report shortcuts resolve across panes and survive normalization', () => {
  assert.deepEqual(defaultDailyReport, {
    dailyReportOpen: 'Alt+B',
    dailyCheckRaSoat: 'Alt+R',
    dailyCheckDay: 'Alt+D'
  });
  const norm = normalizeKeymap(defaultKeys);
  assert.equal(new Set(Object.values(norm)).size, Object.keys(defaultKeys).length);

  const ev = (key) => ({
    key,
    ctrlKey: false,
    metaKey: false,
    altKey: true,
    shiftKey: false,
    isComposing: false,
    defaultPrevented: false
  });
  assert.equal(
    shortcutAction(ev('b'), norm, { pdfVisible: false, excelVisible: true, protectedFocus: true }),
    'dailyReportOpen'
  );
  assert.equal(
    shortcutAction(ev('r'), norm, { pdfVisible: true, excelVisible: false, protectedFocus: true }),
    'dailyCheckRaSoat'
  );
  assert.equal(
    shortcutAction(ev('d'), norm, { pdfVisible: true, excelVisible: true, protectedFocus: true }),
    'dailyCheckDay'
  );
});

test('daily report .txt log round-trips losslessly and merges without duplicates', () => {
  let report = {};
  ({ report } = upsertDailyEntry(report, '2026-12-10', {
    code: '101-376',
    fileName: '101-376.xlsx',
    folder: 'an_binh',
    category: 'ra_soat',
    sourceKind: 'excel',
    vbCount: 45,
    severity: 'Cao',
    docType: 'Giấy khai sinh',
    symptoms: 'Viết tay\nnhiều',
    reviewPages: 'Trang 3\t5',
    checkedAt: '15:30'
  }));
  ({ report } = upsertDailyEntry(report, '2026-12-09', {
    code: '102-380',
    fileName: '102-380.pdf',
    folder: 'input',
    category: 'day',
    sourceKind: 'pdf',
    vbCount: null,
    checkedAt: '09:15'
  }));

  const txt = serializeDailyReportTxt(report);
  assert.match(txt, /^# DOI CHIEU EXCEL PDF/m);
  const parsed = parseDailyReportTxt(txt);
  assert.equal(parsed['2026-12-10'].length, 1);
  assert.equal(parsed['2026-12-10'][0].code, '101-376');
  assert.equal(parsed['2026-12-10'][0].vbCount, 45);
  assert.equal(parsed['2026-12-10'][0].severity, 'Cao');
  assert.equal(parsed['2026-12-10'][0].symptoms, 'Viết tay nhiều');
  assert.equal(parsed['2026-12-10'][0].reviewPages, 'Trang 3 5');
  assert.equal(parsed['2026-12-09'][0].vbCount, null);

  const extra = parseDailyReportTxt(
    '2026-12-10\t16:00\tday\t101-378\t101-378.pdf\tinput\t12\t\t\t\t\tpdf\n'
  );
  const merged = mergeDailyReports(parsed, extra);
  assert.equal(merged['2026-12-10'].length, 2);
  assert.equal(merged['2026-12-09'].length, 1);
});

test('countSheetRecordsFromRow counts non-empty rows from row 5 and keeps multi-folder entries distinct', () => {
  const cells = {
    A1: { text: 'MỤC LỤC' },
    B4: { text: 'Số VB' },
    A5: { text: '1' },
    D5: { text: 'Trích yếu 1' },
    A6: { text: '2' },
    D7: { text: '   ' },
    B8: { raw: '003' }
  };
  assert.equal(countSheetRecordsFromRow(cells, 5), 3);

  let report = {};
  ({ report } = upsertDailyEntry(report, '2026-12-10', {
    code: '1-1',
    fileName: '1-1',
    folder: 'Sông Trầu',
    category: 'ra_soat',
    vbCount: 15
  }));
  ({ report } = upsertDailyEntry(report, '2026-12-10', {
    code: '1-1',
    fileName: '1-1',
    folder: 'Quảng Tiến',
    category: 'ra_soat',
    vbCount: 22
  }));
  assert.equal(report['2026-12-10'].length, 2);
  const text = formatReportTabText(report['2026-12-10']);
  assert.match(text, /Rà soát mục lục Sông Trầu \(1\): 1-1/);
  assert.match(text, /Rà soát mục lục Quảng Tiến \(1\): 1-1/);
  assert.match(text, /Tổng cộng \(rà soát\): 37 VB/);
});
