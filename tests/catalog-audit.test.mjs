import test from 'node:test';
import assert from 'node:assert/strict';
import { addr } from '../src/lib/grid-model.js';
import {
  AUDIT_RED,
  auditCatalogSheet,
  buildAuditHighlightChanges,
  buildSttRenumberChanges,
  clearSttErrorsFromAuditResult,
  isSkippedCatalogSheet,
  normalizeCatalogCode,
  parseCatalogReference,
  selectCatalogSheetRange
} from '../src/lib/catalog-audit.js';

function makeSheet(name, rows, { id = 's1', merges = [] } = {}) {
  const cells = {};
  let maxRow = rows.length;
  let maxCol = 1;
  rows.forEach((row, rIdx) => {
    const r = rIdx + 1;
    if (row.length > maxCol) maxCol = row.length;
    row.forEach((val, cIdx) => {
      if (val !== undefined && val !== null && val !== '') {
        cells[addr(r, cIdx + 1)] = { text: String(val), raw: String(val) };
      }
    });
  });
  return { id, name, maxRow, maxCol, cells, merges };
}

test('isSkippedCatalogSheet skips system/catalog tabs and keeps mục lục tabs', () => {
  assert.equal(isSkippedCatalogSheet('DANH MỤC'), true);
  assert.equal(isSkippedCatalogSheet('DM'), true);
  assert.equal(isSkippedCatalogSheet('LỖI VĂN BẢN ĐI'), true);
  assert.equal(isSkippedCatalogSheet('QUY ĐỊNH BẢNG MÀU'), true);
  assert.equal(isSkippedCatalogSheet('QUY ĐỊNH BẢNG MÀU'), true);
  assert.equal(isSkippedCatalogSheet('__VBD_INDEX'), true);
  assert.equal(isSkippedCatalogSheet('LS_BAO_CAO_20260101'), true);

  assert.equal(isSkippedCatalogSheet('1-1'), false);
  assert.equal(isSkippedCatalogSheet('25-115'), false);
  assert.equal(isSkippedCatalogSheet('50-195'), false);
});

test('normalizeCatalogCode strips suffixes and normalizes dashes', () => {
  assert.equal(normalizeCatalogCode(' 25–115.pdf '), '25-115');
  assert.equal(normalizeCatalogCode('32—137 (đánh số lại)'), '32-137');
  assert.equal(normalizeCatalogCode('10-55_2'), '10-55');
});

test('strict single-year rule: allows out-of-order dates in same year, flags any second year red', () => {
  // Out-of-order dates in same year 2020 -> ZERO errors
  const sameYearSheet = makeSheet('46-185', [
    ['MỤC LỤC VĂN BẢN, TÀI LIỆU'],
    ['Số, ký hiệu hồ sơ: 46-185'],
    ['Năm: 2020'],
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú', 'Hồ sơ kèm theo'],
    ['1', '166/2020', '25/07/2020', 'Về việc đăng ký khai sinh cho Nguyễn Văn An (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '1-5', '', '1, 2'],
    ['2', '167/2020', '02/07/2020', 'Về việc đăng ký khai sinh cho Trần Thị Bình (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '6-10', '', '1, 2'],
    ['3', '168/2020', '01/01/2020', 'Về việc đăng ký khai sinh cho Lê Hoàng Cường (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '11-15', '', '1, 2']
  ]);

  const okRes = auditCatalogSheet(sameYearSheet);
  assert.equal(okRes.skipped, false);
  assert.equal(okRes.issues.length, 0);
  assert.equal(okRes.expectedYear, '2020');

  // Different year in Col C and Col B -> critical red errors
  const diffYearSheet = makeSheet('46-185', [
    ['MỤC LỤC VĂN BẢN, TÀI LIỆU'],
    ['Số, ký hiệu hồ sơ: 46-185'],
    ['Năm: 2020'],
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú', 'Hồ sơ kèm theo'],
    ['1', '166/2020', '25/07/2020', 'Về việc đăng ký khai sinh cho Nguyễn Văn An (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '1-5', '', '1, 2'],
    ['2', '167/2021', '02/07/2020', 'Về việc đăng ký khai sinh cho Trần Thị Bình (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '6-10', '', '1, 2'],
    ['3', '168/2020', '15/08/2019', 'Về việc đăng ký khai sinh cho Lê Hoàng Cường (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '11-15', '', '1, 2']
  ]);

  const badRes = auditCatalogSheet(diffYearSheet);
  const yearIssues = badRes.issues.filter((i) => i.category === 'Sai năm');
  assert.equal(yearIssues.length, 2);
  assert.deepEqual(yearIssues.map((i) => i.address).sort(), ['B6', 'C7']);
  assert.ok(yearIssues.every((i) => i.severity === 'critical'));
  const changes = buildAuditHighlightChanges(badRes);
  assert.deepEqual(changes, [
    { r: 6, c: 2, format: { fill: AUDIT_RED, color: '#000000' } },
    { r: 7, c: 3, format: { fill: AUDIT_RED, color: '#000000' } }
  ]);
});

test('2-year tie with no catalog/header year flags all date cells', () => {
  const tieSheet = makeSheet('1-1', [
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số'],
    ['1', '01/QĐ-UBND', '04/01/2007', 'Quyết định về việc A', 'UBND phường Trung Dũng', '1'],
    ['2', '02/QĐ-UBND', '08/01/2008', 'Quyết định về việc B', 'UBND phường Trung Dũng', '2']
  ]);

  const res = auditCatalogSheet(tieSheet);
  const yearIssues = res.issues.filter((i) => i.category === 'Sai năm');
  assert.equal(yearIssues.length, 2);
  assert.deepEqual(yearIssues.map((i) => i.address), ['C2', 'C3']);
  assert.deepEqual(res.foundYears, ['2007', '2008']);
});

test('parseCatalogReference handles merged boxes, two Số tờ columns (picks last), and checks total pages', () => {
  const dm = makeSheet(
    'DANH MỤC',
    [
      ['HỘP SỐ', 'Số Hồ sơ', 'Mã tạm', 'Tiêu đề hồ sơ', 'Thời gian tài liệu', 'Ngày bắt đầu', 'Ngày kết thúc', 'Số tờ', 'Số tờ', 'Ghi chú'],
      ['', '', '', 'II. LĨNH VỰC TƯ PHÁP HỘ TỊCH'],
      ['49', '191', 'T298', 'Hồ sơ về việc đăng ký khai sinh cho công dân tại phường Trung Dũng từ số 1-2 năm 2021', '', '06/01/2021', '05/08/2021', 'thanh bình', '12', ''],
      ['', '192', 'T299', 'Hồ sơ về việc đăng ký khai sinh cho công dân tại phường Trung Dũng từ số 3-4 năm 2021', '', '22/09/2021', '23/12/2021', 'thanh bình', '20', '']
    ],
    { merges: [{ r1: 3, r2: 4, c1: 1, c2: 1 }] }
  );

  const ref = parseCatalogReference(dm);
  assert.equal(ref.get('49-191')?.pages, 12);
  assert.equal(ref.get('49-192')?.pages, 20);
  assert.equal(ref.get('49-192')?.year, '2021');
  assert.deepEqual(ref.get('49-192')?.range, [3, 4]);

  const sh = makeSheet('49-192', [
    ['MỤC LỤC VĂN BẢN, TÀI LIỆU'],
    ['Số, ký hiệu hồ sơ: 49-999'],
    ['Năm: 2021'],
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú', 'Hồ sơ kèm theo'],
    ['1', '3/2021', '22/09/2021', 'Về việc đăng ký khai sinh cho Nguyễn An (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '1-8', '', '1, 2'],
    ['2', '4/2021', '23/09/2021', 'Về việc đăng ký khai sinh cho Lê Bình (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '9-18', '', '1, 2']
  ]);

  const res = auditCatalogSheet(sh, ref);
  assert.ok(res.issues.some((i) => i.category === 'Đầu trang không khớp' && i.address === 'A2'));
  assert.ok(res.issues.some((i) => i.category === 'Lệch tổng số tờ Danh mục' && i.address === 'F6'));
});

test('STT breaks, doc number gaps/duplicates, col G acknowledgements with Unicode dashes, and exact duplicate rows', () => {
  const sh = makeSheet('31-137', [
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú', 'Hồ sơ kèm theo'],
    ['1', '10/2012', '22/10/2012', 'Về việc đăng ký khai sinh cho Nguyễn A (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '1-5', '', '1, 2'],
    // Missing 11–12 acknowledged with en-dash in col G; STT skips to 4 (break)
    ['4', '13/2012', '22/10/2012', 'Về việc đăng ký khai sinh cho Nguyễn B (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '6-10', 'Khuyết số văn bản 11–12', '1, 2'],
    // Exact duplicate of row 3 (except STT and page)
    ['5', '13/2012', '22/10/2012', 'Về việc đăng ký khai sinh cho Nguyễn B (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', 'UBND phường Trung Dũng', '11-15', '', '1, 2']
  ]);

  const res = auditCatalogSheet(sh);
  assert.ok(!res.issues.some((i) => /Khuyết văn bản 11-12/.test(i.message)));
  assert.ok(res.issues.some((i) => i.category === 'Lỗi STT' && i.address === 'A3'));
  assert.ok(res.issues.some((i) => i.category === 'Trùng thừa văn bản' && i.address === 'B3'));
  assert.ok(res.issues.some((i) => i.category === 'Trùng thừa văn bản' && i.address === 'D4'));
});

test('Hồ sơ kèm theo, khai sinh mismatch, spelling, duplicate name, ALL-CAPS warning, leading zero page', () => {
  const sh = makeSheet('32-137', [
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú', 'Hồ sơ kèm theo'],
    ['1', '1/2012', '07/11/2012', 'Về việc đăng ký khai sinh cho LƯƠNG NGUYỄN ANH KHÔI (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh, Giấy khai sinh cũ)', 'UBND phường Trung Dũng', '01-06', '', '1, 2, 6,'],
    ['2', '2/2012', '08/11/2012', 'Về việc đăng kỷ khai sinh cho LƯƠNG NGUYỄN ANH KHÔI', 'UBND phường Trung Dũng', '7-12', '', '1, 2']
  ]);

  const res = auditCatalogSheet(sh);
  assert.ok(res.issues.some((i) => i.category === 'Trích yếu không khớp kèm theo' && i.address === 'D2'));
  assert.ok(res.issues.some((i) => i.category === 'Định dạng tên riêng' && i.severity === 'warning' && i.address === 'D2'));
  assert.ok(res.issues.some((i) => i.category === 'Định dạng tờ số' && i.severity === 'warning' && i.address === 'F2'));
  assert.ok(res.issues.some((i) => i.category === 'Định dạng hồ sơ kèm theo' && i.severity === 'warning' && i.address === 'H2'));
  assert.ok(res.issues.some((i) => i.category === 'Lỗi chính tả' && i.address === 'D3'));
  assert.ok(res.issues.some((i) => i.category === 'Thiếu phần kèm theo' && i.address === 'D3'));
  assert.ok(res.issues.some((i) => i.category === 'Trùng tên riêng' && i.address === 'D2'));
});

test('Văn bản đi: symbol vs trích yếu mismatch, formula errors, AI placeholders', () => {
  const sh = makeSheet('10-55', [
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số'],
    ['1', '303/BC-UBND', '07/10/2019', 'Bảng biểu II thống kê số lượng người hoạt động không chuyên trách', 'UBND phường Trung Dũng', '1'],
    ['2', '304/BC-UBND', '07/10/2019', 'Báo cáo kết quả thực hiện công tác (not in source)', '#REF!', '2']
  ]);

  const res = auditCatalogSheet(sh);
  assert.ok(res.issues.some((i) => i.category === 'Ký hiệu chưa khớp trích yếu' && i.address === 'D2'));
  assert.ok(res.issues.some((i) => i.category === 'Nội dung AI / chưa rõ' && i.address === 'D3'));
  assert.ok(res.issues.some((i) => i.category === 'Lỗi công thức' && i.address === 'E3'));
});

test('Sliding window >= 3 error rows in 10 consecutive rows sets needsResubmit', () => {
  const makeRow = (n, valid) => [
    String(n),
    `${n}/2020`,
    valid ? '01/05/2020' : '01/05/2019',
    `Quyết định số ${n}`,
    'UBND phường Trung Dũng',
    String(n)
  ];

  const rows2 = [
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số'],
    ...Array.from({ length: 10 }, (_, i) => makeRow(i + 1, i !== 1 && i !== 8))
  ];
  const res2 = auditCatalogSheet(makeSheet('1-1', rows2));
  assert.equal(res2.errorRows.length, 2);
  assert.equal(res2.needsResubmit, false);

  const rows3 = [
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số'],
    ...Array.from({ length: 10 }, (_, i) => makeRow(i + 1, i !== 1 && i !== 4 && i !== 8))
  ];
  const res3 = auditCatalogSheet(makeSheet('1-1', rows3));
  assert.equal(res3.errorRows.length, 3);
  assert.equal(res3.needsResubmit, true);
});

test('column-by-column audit: single column C flags only year/date errors using full-sheet/header context', () => {
  const sh = makeSheet('32-137', [
    ['MỤC LỤC VĂN BẢN, TÀI LIỆU'],
    ['Số, ký hiệu hồ sơ: 32-999'],
    ['Năm: 2012'],
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú', 'Hồ sơ kèm theo'],
    // STT broken (5), SKH wrong year (1/2011), Trích yếu typo + missing att, Author missing, Page leading zero, Trailing comma in H
    ['5', '1/2011', '07/11/2013', 'Về việc đăng kỷ khai sinh cho LƯƠNG NGUYỄN ANH KHÔI', '', '09', '', '1, 2,']
  ]);

  const resC = auditCatalogSheet(sh, null, { columns: ['C'] });
  assert.deepEqual(resC.selectedColumns, ['C']);
  assert.equal(resC.issues.length, 1);
  assert.equal(resC.issues[0].address, 'C5');
  assert.equal(resC.issues[0].category, 'Sai năm');
  assert.deepEqual(buildAuditHighlightChanges(resC), [
    { r: 5, c: 3, format: { fill: AUDIT_RED, color: '#000000' } }
  ]);
});

test('column-by-column audit: single column F flags page errors and DANH MỤC total-page mismatch only', () => {
  const dm = makeSheet('DANH MỤC', [
    ['HỘP SỐ', 'Số Hồ sơ', 'Tiêu đề hồ sơ', 'Số tờ'],
    ['32', '137', 'Hồ sơ về việc đăng ký khai sinh cho công dân phường Trung Dũng năm 2012', '10']
  ]);
  const ref = parseCatalogReference(dm);
  const sh = makeSheet('32-137', [
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số'],
    ['9', 'bad-skh', '07/11/2013', 'Về việc đăng kỷ khai sinh cho LƯƠNG NGUYỄN ANH KHÔI', '', '2-8']
  ]);

  const resF = auditCatalogSheet(sh, ref, { columns: ['F'] });
  assert.ok(resF.issues.length >= 2);
  assert.ok(resF.issues.every((i) => i.c === 6));
  assert.ok(resF.issues.some((i) => i.category === 'Lệch tổng số tờ Danh mục'));
});

test('column-by-column audit: multiple columns [B, D] and single column E formula/AI filtering', () => {
  const sh = makeSheet('10-55', [
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số'],
    ['5', '303/BC-UBND', '07/10/2018', 'Bảng biểu II thống kê (not in source)', '#REF!', '9'],
    ['6', '', '07/10/2019', 'Báo cáo kết quả', 'UBND phường Trung Dũng', '10']
  ]);

  const resBD = auditCatalogSheet(sh, null, { columns: ['B', 'D'] });
  assert.ok(resBD.issues.length > 0);
  assert.ok(resBD.issues.every((i) => i.c === 2 || i.c === 4));
  const changesBD = buildAuditHighlightChanges(resBD);
  assert.ok(changesBD.every((ch) => ch.c === 2 || ch.c === 4));

  const resE = auditCatalogSheet(sh, null, { columns: ['E'] });
  assert.ok(resE.issues.some((i) => i.address === 'E2' && i.category === 'Lỗi công thức'));
  assert.ok(!resE.issues.some((i) => i.address === 'D2'));
});

test('col D flags both rows red when both Số ký hiệu (B) and Ngày tháng năm (C) match', () => {
  const sh = makeSheet('1-1', [
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số'],
    ['1', '12/QĐ-UBND', '05/03/2020', 'Quyết định về việc thứ nhất', 'UBND phường Trung Dũng', '1'],
    ['2', '12/QĐ-UBND', '5/3/2020', 'Quyết định về việc thứ hai', 'UBND phường Trung Dũng', '2'],
    // Same SKH as above, different date -> NOT flagged for 'Trùng số ký hiệu và ngày tháng'
    ['3', '12/QĐ-UBND', '06/03/2020', 'Quyết định về việc thứ ba', 'UBND phường Trung Dũng', '3']
  ]);

  const resD = auditCatalogSheet(sh, null, { columns: ['D'] });
  const dupBC = resD.issues.filter((i) => i.category === 'Trùng số ký hiệu và ngày tháng');
  assert.equal(dupBC.length, 2);
  assert.deepEqual(dupBC.map((i) => i.address), ['D2', 'D3']);
  assert.ok(dupBC.every((i) => i.severity === 'critical'));
  assert.deepEqual(buildAuditHighlightChanges(resD), [
    { r: 2, c: 4, format: { fill: AUDIT_RED, color: '#000000' } },
    { r: 3, c: 4, format: { fill: AUDIT_RED, color: '#000000' } }
  ]);
});

test('selectCatalogSheetRange handles current, all, and custom sheet range skipping system tabs', () => {
  const sheets = [
    { id: 'dm', name: 'DANH MỤC' },
    { id: 's1', name: '1-1' },
    { id: 'vbd', name: 'LỖI VĂN BẢN ĐI' },
    { id: 's2', name: '1-2' },
    { id: 's3', name: '1-3' },
    { id: 's4', name: '2-8' }
  ];

  assert.deepEqual(
    selectCatalogSheetRange(sheets, { scope: 'current', activeSheetId: 's2' }).map((s) => s.id),
    ['s2']
  );
  assert.deepEqual(
    selectCatalogSheetRange(sheets, { scope: 'all' }).map((s) => s.id),
    ['s1', 's2', 's3', 's4']
  );
  assert.deepEqual(
    selectCatalogSheetRange(sheets, { scope: 'range', startSheetId: 's1', endSheetId: 's3' }).map((s) => s.id),
    ['s1', 's2', 's3']
  );
  assert.throws(
    () => selectCatalogSheetRange(sheets, { scope: 'range', startSheetId: 's3', endSheetId: 's1' }),
    /Sheet kết thúc nằm trước/
  );
});

test('column H audit flags missing cell when D has Kèm theo, trailing comma, and double/leading commas', () => {
  const sh = makeSheet('25-115', [
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú', 'Hồ sơ kèm theo'],
    ['9', 'bad', '01/01/2099', 'Về việc đăng ký khai sinh cho Nguyễn A (Kèm theo: Tờ khai đăng ký khai sinh)', '', '99', '', ''],
    ['10', 'bad2', '01/01/2099', 'Về việc đăng ký khai sinh cho Nguyễn B (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', '', '100', '', '1, 2,'],
    ['11', 'bad3', '01/01/2099', 'Về việc đăng ký khai sinh cho Nguyễn C (Kèm theo: Tờ khai đăng ký khai sinh, Giấy chứng sinh)', '', '101', '', ',1,, 2']
  ]);

  const resH = auditCatalogSheet(sh, null, { columns: ['H'] });
  assert.equal(resH.issues.length, 3);
  assert.ok(resH.issues.every((i) => i.c === 8));
  assert.equal(resH.issues[0].address, 'H2');
  assert.equal(resH.issues[0].category, 'Thiếu hồ sơ kèm theo');
  assert.equal(resH.issues[1].address, 'H3');
  assert.equal(resH.issues[1].category, 'Định dạng hồ sơ kèm theo');
  assert.equal(resH.issues[2].address, 'H4');
  assert.equal(resH.issues[2].category, 'Định dạng hồ sơ kèm theo');
});

test('buildSttRenumberChanges produces minimal sequential 1..N patches and clearSttErrorsFromAuditResult cleans Lỗi STT', () => {
  const sh = makeSheet('39A-144_1', [
    ['MỤC LỤC VĂN BẢN, TÀI LIỆU'],
    ['Số hồ sơ: 39A-144_1'],
    ['Năm: 2017'],
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng', 'Trích yếu', 'Tác giả', 'Tờ số'],
    ['1', '01/QĐ', '01/01/2017', 'Quyết định A', 'UBND', '1'],
    ['', '02/QĐ', '02/01/2017', 'Quyết định B', 'UBND', '2'],
    ['4', '03/QĐ', '03/01/2017', 'Quyết định C', 'UBND', '3'],
    ['', '', '', '', '', '']
  ]);

  const changes = buildSttRenumberChanges(sh);
  assert.deepEqual(changes, [
    { r: 6, c: 1, value: '2' },
    { r: 7, c: 1, value: '3' }
  ]);

  // Applying changes clears all STT errors from auditCatalogSheet
  const before = auditCatalogSheet(sh, null);
  assert.ok(before.issues.some((i) => i.category === 'Lỗi STT'));
  const cleared = clearSttErrorsFromAuditResult(before);
  assert.equal(cleared.issues.some((i) => i.category === 'Lỗi STT'), false);
  for (const ch of changes) {
    sh.cells[addr(ch.r, ch.c)] = { text: ch.value, raw: ch.value };
  }
  const after = auditCatalogSheet(sh, null);
  assert.equal(after.issues.some((i) => i.category === 'Lỗi STT'), false);
});
