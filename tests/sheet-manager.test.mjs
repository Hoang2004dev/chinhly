import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';

import {
  activeWorkspacePanes,
  normalizeWorkspaceLayout,
  paneGridColumns,
  revealWorkspacePane,
  toggleWorkspacePane,
  workspacePaneColumn,
} from '../src/lib/pane-layout.js';
import {
  RED,
  attachmentCodeUpdate,
  parseCell,
  planAttachmentCodes,
  planClearColumn,
  planForm,
  sortRequests,
} from '../src/lib/manager/sheet-ops.js';
import { planFolios } from '../src/lib/manager/folio-tools.js';
import {
  DEFAULT_ELLIPSIS_COLUMNS,
  parseEllipsisColumns,
  planAuthors,
  planDates,
  planEllipsis,
  planSymbolNumbers,
} from '../src/lib/manager/record-checks.js';
import { cleanName, planRenames, sequenceRequest, tabStatistics } from '../src/lib/manager/project-tools.js';
import { buildAuditJobXlsx, readAuditReportXlsx } from '../src/lib/manager/excel-reports.js';
import {
  buildHyperlinkFormula,
  formulaArgSeparator,
  parseInternalHyperlink,
  readReportTabIssues,
  updateReportRowFlags,
  updateReportRowsBatch,
  writeAuditReportTab,
} from '../src/lib/manager/report-sheet.js';
import { SheetRunner } from '../src/lib/manager/sheet-runner.js';

const TAB = { sheetId: 10, title: '1-1', gridProperties: { rowCount: 1000, columnCount: 20 } };

function makeGrid(values, address) {
  const [row, col] = parseCell(address);
  const rowData = values.map(value => {
    if (value && typeof value === 'object') return { values: [value] };
    if (value === null || value === undefined) return {};
    const field = typeof value === 'number' ? 'numberValue' : 'stringValue';
    return { values: [{ userEnteredValue: { [field]: value } }] };
  });
  return [
    { startRow: row, startColumn: col, rowData },
    [...Array.from({ length: row }, () => []), ...values.map(() => ['Hồ sơ'])],
  ];
}

test('3-pane workspace layout toggles independently, supports solo manager and 3-column grid', () => {
  const def = normalizeWorkspaceLayout({});
  assert.deepEqual(def, { paneMode: 'both', showCompare: true, managerVisible: false });
  assert.deepEqual(activeWorkspacePanes(def), ['excel', 'pdf']);

  const withMgr = toggleWorkspacePane(def, 'manager');
  assert.deepEqual(activeWorkspacePanes(withMgr), ['excel', 'pdf', 'manager']);
  assert.equal(workspacePaneColumn(['excel', 'pdf', 'manager'], 'manager'), '5');

  const noExcel = toggleWorkspacePane(withMgr, 'excel');
  assert.deepEqual(activeWorkspacePanes(noExcel), ['pdf', 'manager']);

  const soloMgr = toggleWorkspacePane(noExcel, 'pdf');
  assert.deepEqual(activeWorkspacePanes(soloMgr), ['manager']);
  assert.equal(toggleWorkspacePane(soloMgr, 'manager').showCompare, true);
  assert.deepEqual(activeWorkspacePanes(revealWorkspacePane(soloMgr, 'excel')), ['excel', 'manager']);

  assert.equal(paneGridColumns(['manager'], 50, 42), 'minmax(0,1fr)');
  assert.match(paneGridColumns(['excel', 'pdf', 'manager'], 50, 40), /^30fr 7px 30fr 7px 40fr$/);
});

test('planSymbolNumbers highlights both cells on inversion/equality and flags blanks', () => {
  const [grid, raw] = makeGrid(['600/2013', '602/2013', '601/2013', null, '603'], 'B5');
  const plan = planSymbolNumbers(TAB, grid, { cell: 'B5' }, raw);
  assert.deepEqual(
    plan.issues.map(i => i.cell),
    ['B6', 'B7', 'B8'],
  );
  assert.equal(plan.requests[0].repeatCell.cell.userEnteredFormat.backgroundColorStyle.rgbColor, RED);

  const [suffixGrid1, suffixRaw1] = makeGrid(['38/QĐ', '39/TB-BCĐ', '39a/TB-UBND', '40/QĐ'], 'B5');
  assert.deepEqual(planSymbolNumbers(TAB, suffixGrid1, { cell: 'B5' }, suffixRaw1).issues, []);

  const [suffixGrid2, suffixRaw2] = makeGrid(['38/QĐ', '39a/TB-UBND', '39/TB-BCĐ', '40/QĐ'], 'B5');
  assert.deepEqual(planSymbolNumbers(TAB, suffixGrid2, { cell: 'B5' }, suffixRaw2).issues, []);

  const [dupGrid, dupRaw] = makeGrid(['39/TB-BCĐ', '39/TB-UBND', '39a/QĐ', '39A/QĐ', '38/QĐ'], 'B5');
  assert.deepEqual(
    planSymbolNumbers(TAB, dupGrid, { cell: 'B5' }, dupRaw).issues.map(i => i.cell),
    ['B5', 'B6', 'B7', 'B8', 'B9'],
  );
});

test('planDates normalizes dd/mm/yyyy, skips mm/yy, checks order and blanks', () => {
  const serial = Math.round((Date.UTC(2020, 4, 4) - Date.UTC(1899, 11, 30)) / 86400000);
  const [grid, raw] = makeGrid([
    '1/5/2020',
    '05/2020',
    {
      userEnteredValue: { numberValue: serial },
      effectiveValue: { numberValue: serial },
      formattedValue: '4/5/2020',
      effectiveFormat: { numberFormat: { type: 'DATE' } },
    },
    '2/5/2020',
    null,
  ], 'C5');
  const plan = planDates(TAB, grid, { cell: 'C5' }, raw);
  assert.deepEqual(
    plan.issues.map(i => i.cell),
    ['C7', 'C8', 'C9'],
  );
  const edits = plan.requests.filter(r => r.updateCells).flatMap(r => r.updateCells.rows.map(x => x.values[0].userEnteredValue.stringValue));
  assert.deepEqual(edits, ['01/05/2020', '04/05/2020', '02/05/2020']);
});

test('planFolios, planAttachmentCodes, planClearColumn, planAuthors and planForm work accurately', () => {
  const [fGrid, fRaw] = makeGrid([1, '2', 3, '4-5'], 'F5');
  const fPlan = planFolios(TAB, fGrid, { cell: 'F5' }, fRaw);
  assert.equal(fPlan.issues.length, 0);
  assert.equal(fPlan.requests.length, 0);

  const [overlapGrid, overlapRaw] = makeGrid(['1-3', '2-4', '3-5', '4-5'], 'F5');
  const overlapPlan = planFolios(TAB, overlapGrid, { cell: 'F5' }, overlapRaw);
  assert.deepEqual(
    overlapPlan.issues.map(i => [i.cell, i.value]),
    [
      ['F5', '1-3'],
      ['F6', '2-4'],
      ['F7', '3-5'],
      ['F8', '4-5'],
    ],
  );
  assert.equal(overlapPlan.requests.filter(r => r.updateCells).length, 0);
  assert.equal(overlapPlan.requests[0].repeatCell.cell.userEnteredFormat.backgroundColorStyle.rgbColor, RED);

  const [normFolioGrid, normFolioRaw] = makeGrid([' 1 ', '2 – 3', '4,5, 6', '7-8'], 'F5');
  const normFolioPlan = planFolios(TAB, normFolioGrid, { cell: 'F5' }, normFolioRaw);
  assert.equal(normFolioPlan.issues.length, 0);
  assert.deepEqual(
    normFolioPlan.requests[0].updateCells.rows.map(r => r.values[0].userEnteredValue.stringValue),
    ['1', '2-3', '4, 5, 6'],
  );

  const [dupSingleGrid, dupSingleRaw] = makeGrid([1, 2, 2, '5-3', 6], 'F5');
  const dupSinglePlan = planFolios(TAB, dupSingleGrid, { cell: 'F5' }, dupSingleRaw);
  assert.deepEqual(
    dupSinglePlan.issues.map(i => i.cell),
    ['F6', 'F7', 'F8'],
  );
  assert.match(dupSinglePlan.issues[2].reason, /nhỏ hơn số đầu/);

  const [aGrid, aRaw] = makeGrid(['1,2', '1, 3, 4, 7, 11', '1,3,4,7,11', null], 'H5');
  const aPlan = planAttachmentCodes(TAB, aGrid, { cell: 'H5', highlight_blanks: true }, aRaw);
  assert.equal(aPlan.requests.length, 3);
  assert.equal(aPlan.requests[0].updateCells.rows[0].values[0].userEnteredValue.stringValue, '1, 2');
  assert.equal(aPlan.requests[1].updateCells.rows[0].values[0].userEnteredValue.stringValue, '1, 3, 4, 7, 11');
  assert.equal(attachmentCodeUpdate({ userEnteredValue: { stringValue: '1, 3, 4, 7, 11' } }), null);
  assert.equal(attachmentCodeUpdate({ userEnteredValue: { stringValue: '1,3,4,7,11' } }), '1, 3, 4, 7, 11');
  assert.equal(attachmentCodeUpdate({ userEnteredValue: { stringValue: '1 3 4 7 11' } }), '1, 3, 4, 7, 11');
  assert.equal(attachmentCodeUpdate({ userEnteredValue: { stringValue: '11' } }), null);
  assert.equal(attachmentCodeUpdate({ userEnteredValue: { stringValue: '1A, 2, 3' } }), null);
  assert.equal(attachmentCodeUpdate({ userEnteredValue: { stringValue: '1A 2 3' } }), '1A, 2, 3');
  assert.equal(attachmentCodeUpdate({ userEnteredValue: { stringValue: '1Giấy trích lục 5' } }), '1, Giấy trích lục, 5');

  const [cGrid] = makeGrid(['khuyết tên', 'xóa dòng'], 'G5');
  const cPlan = planClearColumn(TAB, cGrid, { cell: 'G5', keep_khuyet: true });
  assert.equal(cPlan.requests.length, 1);

  const [auGrid, auRaw] = makeGrid([{ formattedValue: 'UBND xã Trung Dũng' }, { formattedValue: 'UBND xã Khác' }], 'E5');
  const auPlan = planAuthors(TAB, auGrid, { cell: 'E5', phrase: 'Trung Dũng' }, auRaw);
  assert.deepEqual(auPlan.issues.map(i => i.cell), ['E6']);

  const formTab = { sheetId: 1, title: '1-1', gridProperties: { rowCount: 10, columnCount: 12 }, merges: [] };
  const rows = [
    [],
    ['STT', 'Số, ký hiệu văn bản', 'Ngày tháng văn bản', 'Tên loại và trích yếu nội dung văn bản', 'Tác giả văn bản', 'Tờ số/ Trang số', 'Ghi chú'],
    ['', '600', '01/05/2020', 'VB', 'UBND', '1', ''],
  ];
  const formPlan = planForm(formTab, rows, rows, { widths: [55, 140, 115, 470, 120, 95, 105], delete_from: 'K', hide_from: 'H' });
  assert.equal(formPlan.status, 'OK');
  assert.ok(formPlan.requests.length > 5);
});

test('project tools cleanName, tabStatistics, planRenames, sequenceRequest and sortRequests work', () => {
  assert.equal(cleanName('Bản sao của 1 - 2  (1)', 'Bản sao của '), '1-2 (1)');
  const tabs = [
    { sheetId: 1, title: '2', index: 0, tabColorStyle: { rgbColor: { red: 1, green: 0, blue: 0 } } },
    { sheetId: 2, title: '4', index: 1 },
  ];
  const stats = tabStatistics(tabs);
  assert.equal(stats.last, 4);
  assert.deepEqual(stats.missing, [[1, 1], [3, 3]]);
  assert.equal(planRenames(tabs, new Map([[1, '1']])).length, 2);
  const [sortReq] = sortRequests([
    { sheetId: 2, title: '10', index: 0 },
    { sheetId: 1, title: '2', index: 1 },
  ]);
  assert.equal(sortReq.length, 1);
  assert.ok(sequenceRequest({ sheetId: 1, title: '1', gridProperties: { columnCount: 7 } }, [[], [], [], [], ['', 'x'], ['', 'y']], 'A5'));
});

test('SheetRunner audit mode and buildAuditJobXlsx produce valid multi-sheet Excel report', async () => {
  const [symGrid, raw] = makeGrid(['600/2013', '602/2013', '601/2013'], 'B5');
  const [dateGrid] = makeGrid(['10/05/2020', '05/05/2020', '06/05/2020'], 'C5');
  const [folioGrid] = makeGrid(['1A, 2, 3', '4-5', '6-8'], 'F5');
  const [attGrid] = makeGrid(['1A, 2, 3', '3', '4'], 'H5');
  const [invalidListGrid, invalidListRaw] = makeGrid(['1A, 501'], 'F5');
  assert.match(planFolios(TAB, invalidListGrid, { cell: 'F5' }, invalidListRaw).issues[0].reason, /vượt quá 500/);
  const [authGrid] = makeGrid([
    { formattedValue: 'UBND xã Trung Dũng' },
    { formattedValue: 'UBND xã Khác' },
    { formattedValue: 'UBND xã Trung Dũng' },
  ], 'E5');
  const gridMap = { B5: symGrid, C5: dateGrid, F5: folioGrid, H5: attGrid, E5: authGrid };

  const api = {
    metadata: async () => ({
      sheets: [{ properties: TAB, merges: [] }],
    }),
    valuesGet: async () => ({ valueRanges: [{ values: raw }] }),
    valuesFilter: async () => ({
      valueRanges: [
        { dataFilters: [{ gridRange: { sheetId: 10, startColumnIndex: 1 } }], valueRange: { values: [['600/2013', '600/2013']] } },
        { dataFilters: [{ gridRange: { sheetId: 10, startColumnIndex: 3 } }], valueRange: { values: [['VB 1', 'VB 1']] } },
      ],
    }),
    gridGet: async (_sid, ranges) => {
      const addr = ranges[0].split('!')[1].split(':')[0];
      return { sheets: [{ properties: TAB, data: [gridMap[addr]] }] };
    },
    batchUpdate: async () => {
      throw Error('Preview must not write');
    },
  };

  const runner = new SheetRunner(api, 'sid-test', new AbortController().signal);
  runner.waitMs = async () => {};
  const job = {
    sid: 'sid-test',
    mode: 'audit',
    options: {
      batch: 100,
      checks: {
        symbols: { cell: 'B5' },
        dates: { cell: 'C5' },
        folios: { cell: 'F5' },
        attachment_codes: { cell: 'H5', highlight_blanks: false },
        authors: { cell: 'E5', phrase: 'Trung Dũng' },
        duplicates: { columns: ['B', 'D'], first_row: 5 },
      },
    },
    ids: [10],
    index: 0,
    pending: [],
    results: {},
  };

  const result = await runner.run(job, null, true);
  assert.equal(result.index, 1);
  assert.equal(result.duplicateGroups.length, 1);
  assert.match(result.results['10'].detail, /Số tờ: .*chuẩn hóa 0 ô, phát hiện 0 ô lỗi/);
  assert.match(result.results['10'].detail, /Mã kèm theo: .*chuẩn hóa 0 ô/);

  const bytes = await buildAuditJobXlsx(result);
  const zip = await JSZip.loadAsync(bytes);
  const wbXml = await zip.file('xl/workbook.xml').async('string');
  assert.match(wbXml, /Tổng hợp lỗi/);
  assert.match(wbXml, /Trùng thừa/);
  const sheet1Xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  assert.match(sheet1Xml, /Số, ký hiệu/);
  assert.match(sheet1Xml, /Ngày tháng/);
  assert.match(sheet1Xml, /Tác giả khác xã/);
  const rels1Xml = await zip.file('xl/worksheets/_rels/sheet1.xml.rels').async('string');
  assert.match(rels1Xml, /https:\/\/docs\.google\.com\/spreadsheets\/d\/sid-test\/edit#gid=10&amp;range=B6/);

  const [validSingleGrid, validSingleRaw] = makeGrid([1, '2', 3, '4-5'], 'F5');
  const [overlapAuditGrid, overlapAuditRaw] = makeGrid(['1-3', '2-4', '3-5', '4-5'], 'F5');
  for (const [label, grid, rawRows, expectedCells] of [
    ['valid', validSingleGrid, validSingleRaw, []],
    ['overlap', overlapAuditGrid, overlapAuditRaw, ['F5', 'F6', 'F7', 'F8']],
  ]) {
    const folioApi = {
      metadata: async () => ({ sheets: [{ properties: TAB, merges: [] }] }),
      valuesGet: async () => ({ valueRanges: [{ values: rawRows }] }),
      valuesFilter: async () => ({ valueRanges: [] }),
      gridGet: async () => ({ sheets: [{ properties: TAB, data: [grid] }] }),
      batchUpdate: async () => {
        throw Error(`Preview (${label}) must not write`);
      },
    };
    const folioRunner = new SheetRunner(folioApi, 'sid-folio', new AbortController().signal);
    folioRunner.waitMs = async () => {};
    const foliosRes = await folioRunner.run({
      sid: 'sid-folio',
      mode: 'folios',
      options: { batch: 100, cell: 'F5' },
      ids: [10],
      index: 0,
      pending: [],
      results: {},
    }, null, true);
    assert.deepEqual((foliosRes.results['10'].issues || []).map(i => i.cell), expectedCells);

    const auditFolioRes = await folioRunner.run({
      sid: 'sid-folio',
      mode: 'audit',
      options: { batch: 100, checks: { folios: { cell: 'F5' } } },
      ids: [10],
      index: 0,
      pending: [],
      results: {},
    }, null, true);
    assert.deepEqual(auditFolioRes.reportTabItems.map(i => i.cell), expectedCells);
  }
});

test('folio normalization infers and repairs the inclusive end in both write modes', async () => {
  for (const mode of ['folios', 'audit']) {
    for (const first of [53, '53', '53-59', ' 53 – 59 ']) {
      let [grid, raw] = makeGrid([first, '59-60'], 'F5');
      const writes = [];
      const api = {
        metadata: async () => ({ sheets: [{ properties: TAB }] }),
        valuesGet: async () => ({ valueRanges: [{ values: raw }] }),
        gridGet: async () => ({ sheets: [{ properties: TAB, data: [grid] }] }),
        batchUpdate: async (_sid, requests) => writes.push(...requests),
      };
      const runner = new SheetRunner(api, 'sid-folio', new AbortController().signal);
      runner.waitMs = async () => {};
      const options = mode === 'folios'
        ? { cell: 'F5' }
        : { checks: { folios: { cell: 'F5' } }, publish_report: false };
      const run = () => runner.run({ sid: 'sid-folio', mode, options, ids: [10], index: 0, pending: [], results: {} });

      const result = await run();
      assert.match(result.results['10'].detail, /chuẩn hóa 1 ô, phát hiện 0 ô lỗi/);
      assert.deepEqual(result.results['10'].issues ?? [], []);
      assert.deepEqual(writes, [{
        updateCells: {
          start: { sheetId: 10, rowIndex: 4, columnIndex: 5 },
          rows: [{ values: [{ userEnteredValue: { stringValue: '53-58' } }] }],
          fields: 'userEnteredValue',
        },
      }]);

      [grid, raw] = makeGrid([writes[0].updateCells.rows[0].values[0], '59-60'], 'F5');
      writes.length = 0;
      const repeated = await run();
      assert.match(repeated.results['10'].detail, /chuẩn hóa 0 ô, phát hiện 0 ô lỗi/);
      assert.deepEqual(writes, []);
    }
  }
});

test('folio checks still normalize values and report errors with highlighting disabled', () => {
  const [grid, raw] = makeGrid([53, '59-60', '61-'], 'F5');
  const highlighted = planFolios(TAB, grid, { cell: 'F5', highlight_errors: true }, raw);
  const unhighlighted = planFolios(TAB, grid, { cell: 'F5', highlight_errors: false }, raw);

  assert.deepEqual(highlighted.issues.map(issue => issue.cell), ['F7']);
  assert.deepEqual(unhighlighted.issues, highlighted.issues);
  assert.equal(highlighted.requests[1].repeatCell.cell.userEnteredFormat.backgroundColorStyle.rgbColor, RED);
  assert.deepEqual(unhighlighted.requests, [highlighted.requests[0]]);
  assert.equal(unhighlighted.requests[0].updateCells.rows[0].values[0].userEnteredValue.stringValue, '53-58');
});

test('folio normalization uses adjacent valid rows and updates only writable single numbers and ranges', () => {
  const formula = {
    userEnteredValue: { formulaValue: '="61-65"' },
    effectiveValue: { stringValue: '61-65' },
  };
  const [grid, raw] = makeGrid([
    53, null, '59 – 60', formula, '65-66', '67, 68', '68-71', '72-73', '73-74',
  ], 'F5');
  const plan = planFolios(TAB, grid, { cell: 'F5' }, raw);
  assert.deepEqual(plan.issues.map(issue => issue.cell), ['F6', 'F8', 'F9', 'F10', 'F11']);
  assert.deepEqual(plan.requests.flatMap(({ updateCells }) => updateCells
    ? [[updateCells.start.rowIndex + 1, updateCells.rows[0].values[0].userEnteredValue.stringValue]]
    : []), [[7, '59-60'], [12, '72']]);

  const [blockedGrid, blockedRaw] = makeGrid(['50-55', '53-59', '59-60'], 'F5');
  const blocked = planFolios(TAB, blockedGrid, { cell: 'F5' }, blockedRaw);
  assert.deepEqual(blocked.issues.map(issue => issue.cell), ['F5', 'F6', 'F7']);
  assert.equal(blocked.requests.some(request => request.updateCells), false);
});

test('local report import restores issues and duplicate links from an exported Excel file', async () => {
  const sid = '1AbC_dEf-1234567890';
  const bytes = await buildAuditJobXlsx({
    sid,
    results: { 10: { name: '1-1', issues: [
      { category: 'Số tờ', cell: 'F6', value: '2 & 3', reason: 'Thiếu số cuối' },
    ] } },
    options: { checks: { duplicates: { columns: ['B', 'D'] } } },
    duplicateGroups: [[[11, '2-2', 7, 'A/1', 'Quyết định']]],
    duplicateSkipped: [['3-3', 'Tab chưa kiểm tra']],
  });
  assert.deepEqual(await readAuditReportXlsx(bytes), [
    { stt: 1, sid, gid: '10', category: 'Số tờ', tabName: '1-1', cell: 'F6',
      value: '2 & 3', reason: 'Thiếu số cuối', solved: false, notIt: false },
    { stt: 2, sid, gid: '11', category: 'Trùng thừa', tabName: '2-2', cell: 'B7',
      value: 'A/1 | Quyết định', reason: 'Nhóm trùng #1', solved: false, notIt: false },
  ]);
  assert.deepEqual(await readAuditReportXlsx(await buildAuditJobXlsx({ sid })), []);
  const unrelated = new JSZip();
  unrelated.file('xl/workbook.xml', '<workbook><sheets><sheet name="Data"/></sheets></workbook>');
  await assert.rejects(readAuditReportXlsx(await unrelated.generateAsync({ type: 'uint8array' })), /đã xuất từ ứng dụng/);
});

test('App.svelte and desktop.rs wire SheetManagerPane and manager commands cleanly', () => {
  const read = p => readFileSync(new URL('../' + p, import.meta.url), 'utf8');
  const app = read('src/App.svelte');
  const rust = read('src-tauri/src/desktop.rs');
  const pane = read('src/lib/SheetManagerPane.svelte');
  const excelPane = read('src/lib/ExcelPane.svelte');
  assert.match(app, /import SheetManagerPane from '\.\/lib\/SheetManagerPane\.svelte'/);
  assert.match(app, /class:parked=\{!managerVisible\}/);
  assert.match(app, />Quản lý Sheet<\/button>/);
  assert.match(app, /onjumptoerror=\{jumpToAuditError\}/);
  assert.match(app, /manager\?\.handleShortcut\?\.\(code,e\)/);
  assert.doesNotMatch(pane, /setInterval\s*\(/);
  assert.match(excelPane, /pollMs:\s*0/);
  assert.match(pane, /loadReport = false/);
  assert.match(pane, /gsheetManagerMetadata\(sid, true\)/);
  assert.match(pane, /'Kiểm tra và chuẩn hóa số tờ'/);
  assert.match(pane, /'Kiểm tra ký tự 3 chấm \(\.\.\.\)'/);
  assert.match(pane, /Ký tự 3 chấm \(\.\.\.\)/);
  assert.doesNotMatch(pane, /Báo thiếu mốc kết thúc/);
  assert.match(pane, /'Chạy lại số thứ tự'/);
  assert.match(pane, /Báo cáo lỗi/);
  assert.match(pane, /user-select:\s*none/);
  assert.match(pane, /removeAllRanges/);
  assert.match(pane, /class="col-open"/);
  assert.match(pane, /class="col-goto"/);
  assert.match(pane, /mgr-zoom-ctrl/);
  assert.match(pane, /Lưu đồng bộ/);
  assert.match(pane, /updateReportRowsBatch/);
  assert.doesNotMatch(pane, />Đi tới ô</);
  assert.doesNotMatch(pane, />Excel<\/button>|>Web<\/button>/);
  assert.doesNotMatch(pane, /<th>GID<\/th>|<th>Hiển thị<\/th>|<th>Lưới<\/th>|<th>Dòng<\/th>/);
  assert.match(excelPane, /parseInternalHyperlink/);
  for (const cmd of [
    'gsheet_manager_metadata',
    'gsheet_manager_values_get',
    'gsheet_manager_values_filter',
    'gsheet_manager_grid_get',
    'gsheet_manager_batch_update',
    'gsheet_manager_export_xlsx',
    'save_manager_file',
    'open_gsheet_in_browser',
  ]) {
    assert.ok(rust.includes(cmd), 'Missing Rust command: ' + cmd);
  }
});

test('parseInternalHyperlink parses #gid and full docs.google.com hyperlinks', () => {
  assert.deepEqual(parseInternalHyperlink('=HYPERLINK("#gid=123&range=B6", "Mở 1-1!B6")'), {
    sheetId: '123',
    cell: 'B6',
  });
  assert.deepEqual(
    parseInternalHyperlink('=HYPERLINK("https://docs.google.com/spreadsheets/d/abc123456789012/edit#gid=0&range=C12", "Mở")'),
    { sheetId: '0', cell: 'C12' },
  );
  assert.equal(parseInternalHyperlink('600/2013'), null);
});

test('renumber mode and audit report tab creation/update preserve checkboxes and build hyperlinks', async () => {
  const raw = [[], [], [], [], ['', '600/2013'], ['', '602/2013'], ['', '601/2013']];
  const batches = [];
  const existingReport = { sheetId: 999, title: 'BAO_CAO_KIEM_TRA', index: 0, gridProperties: { rowCount: 100, columnCount: 9 } };

  const api = {
    metadata: async () => ({
      sheets: [{ properties: TAB, merges: [] }, { properties: existingReport, merges: [] }],
    }),
    valuesGet: async (_sid, ranges, render) => {
      if (ranges[0].includes('BAO_CAO_KIEM_TRA')) {
        assert.deepEqual(ranges, ["'BAO_CAO_KIEM_TRA'!A:I"]);
        if (render === 'FORMULA') {
          return {
            valueRanges: [{
              values: [
                ['STT', 'Loại', 'Tên tab', 'Vị trí', 'Giá trị', 'Mô tả', 'Solved', 'Ngoài IT', 'Link'],
                [1, 'Số, ký hiệu', '1-1', 'B6', '602/2013', 'Lỗi cũ', false, true, '=HYPERLINK("#gid=10&range=B6", "Mở 1-1!B6")'],
              ],
            }],
          };
        }
        return {
          valueRanges: [{
            values: [
              ['STT', 'Loại', 'Tên tab', 'Vị trí', 'Giá trị', 'Mô tả', 'Solved', 'Ngoài IT', 'Link'],
              ['1', 'Số, ký hiệu', '1-1', 'B6', '602/2013', 'Lỗi cũ', 'FALSE', 'TRUE', 'Mở 1-1!B6'],
            ],
          }],
        };
      }
      return { valueRanges: [{ values: raw }] };
    },
    valuesFilter: async () => ({ valueRanges: [] }),
    gridGet: async () => ({ sheets: [{ properties: TAB, data: [makeGrid(['600/2013', '602/2013', '601/2013'], 'B5')[0]] }] }),
    batchUpdate: async (_sid, requests) => {
      batches.push(requests);
      return { replies: [] };
    },
  };

  const runner = new SheetRunner(api, 'sid-test', new AbortController().signal);
  runner.waitMs = async () => {};

  const renumberRes = await runner.run({
    sid: 'sid-test',
    mode: 'renumber',
    options: { batch: 100, cell: 'A5' },
    ids: [10],
    index: 0,
    pending: [],
    results: {},
  }, null, false);
  assert.equal(renumberRes.results['10'].status, 'OK');
  assert.equal(batches[0][0].updateCells.rows.length, 3);

  const originalMetadata = api.metadata;
  const originalValues = api.valuesGet;
  for (const hasReport of [false, true]) {
    api.metadata = async () => hasReport ? originalMetadata() : { sheets: [{ properties: TAB, merges: [] }] };
    api.valuesGet = async (sid, ranges, render) => {
      assert.ok(ranges.every(range => !range.includes('BAO_CAO_KIEM_TRA')));
      return originalValues(sid, ranges, render);
    };
    const start = batches.length;
    const result = await runner.run({
      sid: 'sid-test',
      mode: 'audit',
      options: { batch: 100, checks: { symbols: { cell: 'B5' } }, publish_report: false },
      ids: [10],
      index: 0,
      pending: [],
      results: {},
    }, null, false);
    assert.equal(result.reportSheetId, null);
    assert.equal(result.reportTabItems.length, 2);
    assert.ok(result.reportTabItems.every(item => item.reportRow === undefined));
    assert.ok(batches.length > start);
    assert.ok(batches.slice(start).flat().every(request =>
      request.repeatCell?.range?.sheetId === 10));
    assert.ok((await buildAuditJobXlsx(result)).length > 0);
  }
  api.metadata = originalMetadata;
  api.valuesGet = originalValues;

  const auditRes = await runner.run({
    sid: 'sid-test',
    mode: 'audit',
    options: { batch: 100, checks: { symbols: { cell: 'B5' } } },
    ids: [10],
    index: 0,
    pending: [],
    results: {},
  }, null, false);

  assert.equal(auditRes.reportSheetId, 999);
  assert.equal(auditRes.reportTabItems.length, 2);
  // Preserved notIt=true on (10, B6, Số, ký hiệu)
  assert.equal(auditRes.reportTabItems[0].notIt, true);
  assert.equal(auditRes.reportTabItems[1].notIt, false);

  const writeRowsReq = batches.flat().find(r => r.updateCells?.start?.sheetId === 999);
  assert.ok(writeRowsReq);
  assert.equal(writeRowsReq.updateCells.rows[1].values[7].userEnteredValue.boolValue, true);
  assert.equal(
    writeRowsReq.updateCells.rows[1].values[8].userEnteredValue.formulaValue,
    '=HYPERLINK("#gid=10&range=B6", "Mở 1-1!B6")',
  );

  const readBack = await readReportTabIssues(api, 'sid-test', existingReport);
  assert.equal(readBack.items.length, 1);
  assert.equal(readBack.items[0].gid, '10');
  assert.equal(readBack.items[0].notIt, true);

  await updateReportRowFlags(api, 'sid-test', 999, 2, { solved: true, notIt: false });
  const flagBatch = batches.at(-1)[0];
  assert.equal(flagBatch.updateCells.rows[0].values[0].userEnteredValue.boolValue, true);
  assert.equal(flagBatch.updateCells.rows[0].values[1].userEnteredValue.boolValue, false);

  const batchBefore = batches.length;
  await updateReportRowsBatch(api, 'sid-test', 999, [
    { reportRow: 5, solved: false, notIt: true },
    { reportRow: 2, solved: true, notIt: false },
    { reportRow: 3, solved: true, notIt: true },
  ]);
  assert.equal(batches.length, batchBefore + 1);
  const groupedReqs = batches.at(-1);
  assert.equal(groupedReqs.length, 2);
  assert.equal(groupedReqs[0].updateCells.start.rowIndex, 1);
  assert.equal(groupedReqs[0].updateCells.rows.length, 2);
  assert.equal(groupedReqs[0].updateCells.rows[1].values[1].userEnteredValue.boolValue, true);
  assert.equal(groupedReqs[1].updateCells.start.rowIndex, 4);
  assert.equal(groupedReqs[1].updateCells.rows.length, 1);
  assert.equal(groupedReqs[1].updateCells.rows[0].values[1].userEnteredValue.boolValue, true);
});

test('planEllipsis checks columns B-H excluding E and G from row 5, ignores shorter/excluded cols, and wires runner', async () => {
  assert.deepEqual(DEFAULT_ELLIPSIS_COLUMNS, ['B', 'C', 'D', 'F', 'H']);
  assert.deepEqual(parseEllipsisColumns('b, c d; f h'), ['B', 'C', 'D', 'F', 'H']);

  const shownRows = [
    ['STT', 'Số...', 'Ngày…', 'Trích yếu...', 'Tác giả...', 'Tờ...', 'Ghi chú...', 'Kèm...'], // row 1 header (ignored)
    [],
    [],
    [],
    ['1', '600...', '01/05/2020', 'VB bình thường..', 'UBND...', '1-2', 'Ghi chú...', '1, 2…'], // row 5: B5, H5 error; E5 & G5 ignored!
    ['2', '601', '02/05/2020', 'Nội dung thiếu…', 'UBND', '2-5', 'xem thêm...', '3'],       // row 6: D6 error; G6 ignored!
    ['3', '602...', '03/05/2020...', 'Tốt', 'UBND...', '5…8', 'G', '4', 'cột I...'],          // row 7: B7, C7, F7 error; A/E/G/I ignored!
  ];
  const narrowTab = { sheetId: 20, title: '1-2', gridProperties: { rowCount: 20, columnCount: 7 } };
  const narrowPlan = planEllipsis(narrowTab, shownRows);
  assert.deepEqual(
    narrowPlan.issues.map(i => i.cell),
    ['B5', 'D6', 'B7', 'C7', 'F7'],
  );

  const widePlan = planEllipsis(TAB, shownRows);
  assert.deepEqual(
    widePlan.issues.map(i => i.cell),
    ['B5', 'H5', 'D6', 'B7', 'C7', 'F7'],
  );
  assert.equal(widePlan.requests[0].repeatCell.cell.userEnteredFormat.backgroundColorStyle.rgbColor, RED);

  const batches = [];
  const reportTab = { sheetId: 888, title: 'BAO_CAO_KIEM_TRA', index: 0, gridProperties: { rowCount: 50, columnCount: 9 } };
  const api = {
    metadata: async () => ({
      sheets: [{ properties: TAB, merges: [] }, { properties: reportTab, merges: [] }],
    }),
    valuesGet: async (_sid, ranges) => {
      if (ranges[0].includes('BAO_CAO_KIEM_TRA')) return { valueRanges: [{ values: [] }] };
      return { valueRanges: [{ values: shownRows }] };
    },
    valuesFilter: async () => ({ valueRanges: [] }),
    gridGet: async () => ({ sheets: [{ properties: TAB, data: [{}] }] }),
    batchUpdate: async (_sid, requests) => {
      batches.push(requests);
      return { replies: [] };
    },
  };

  const runner = new SheetRunner(api, 'sid-ellipsis', new AbortController().signal);
  runner.waitMs = async () => {};

  const standalonePreview = await runner.run({
    sid: 'sid-ellipsis',
    mode: 'ellipsis',
    options: { batch: 100, columns: DEFAULT_ELLIPSIS_COLUMNS, first_row: 5 },
    ids: [10],
    index: 0,
    pending: [],
    results: {},
  }, null, true);
  assert.equal(standalonePreview.reportTabItems.length, 6);
  assert.equal(standalonePreview.reportTabItems[0].category, 'Ký tự 3 chấm');
  assert.equal(batches.length, 0);

  const standaloneRun = await runner.run({
    sid: 'sid-ellipsis',
    mode: 'ellipsis',
    options: { batch: 100, columns: DEFAULT_ELLIPSIS_COLUMNS, first_row: 5 },
    ids: [10],
    index: 0,
    pending: [],
    results: {},
  }, null, false);
  assert.equal(standaloneRun.reportSheetId, 888);
  assert.equal(standaloneRun.reportTabItems.length, 6);
  assert.ok(batches.flat().some(r => r.repeatCell?.cell?.userEnteredFormat?.backgroundColorStyle?.rgbColor));

  const auditPreview = await runner.run({
    sid: 'sid-ellipsis',
    mode: 'audit',
    options: {
      batch: 100,
      checks: { ellipsis: { columns: DEFAULT_ELLIPSIS_COLUMNS, first_row: 5 } },
    },
    ids: [10],
    index: 0,
    pending: [],
    results: {},
  }, null, true);
  assert.equal(auditPreview.reportTabItems.length, 6);
  assert.equal(auditPreview.reportTabItems[1].cell, 'H5');
  const xlsx = await buildAuditJobXlsx(auditPreview);
  const zip = await JSZip.loadAsync(xlsx);
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  assert.match(sheetXml, /Ký tự 3 chấm/);
  assert.match(sheetXml, /D6/);
});

test('HYPERLINK separator adapts to sheet locale and falls back on #ERROR!, and single folios keep single numbers across blanks', async () => {
  assert.equal(formulaArgSeparator('vi_VN'), ';');
  assert.equal(formulaArgSeparator('fr_FR'), ';');
  assert.equal(formulaArgSeparator('de_DE'), ';');
  assert.equal(formulaArgSeparator('de_CH'), ',');
  assert.equal(formulaArgSeparator('en_US'), ',');
  assert.equal(formulaArgSeparator(''), ',');

  const semi = buildHyperlinkFormula('10', 'B6', 'Mở "tab" 1!B6', ';');
  assert.equal(semi, '=HYPERLINK("#gid=10&range=B6"; "Mở ""tab"" 1!B6")');
  assert.deepEqual(parseInternalHyperlink(semi), { sheetId: '10', cell: 'B6' });

  const [fGrid, fRaw] = makeGrid([
    { userEnteredValue: { formulaValue: '=ROW()-4' }, effectiveValue: { numberValue: 1 }, formattedValue: '1' },
    null,
    4,
  ], 'F5');
  const defaultFolio = planFolios(TAB, fGrid, { cell: 'F5' }, fRaw);
  assert.deepEqual(defaultFolio.issues.map(i => [i.cell, i.reason]), [
    ['F6', 'Ô số tờ trống.'],
  ]);
  assert.equal(defaultFolio.requests.filter(r => r.updateCells).length, 0);

  const reportTab = { sheetId: 777, title: 'BAO_CAO_KIEM_TRA', index: 0, gridProperties: { rowCount: 50, columnCount: 9 } };
  const writes = [];
  let checkReads = 0;
  const api = {
    metadata: async () => ({
      properties: { title: 'Test VN', locale: 'vi_VN' },
      sheets: [{ properties: TAB, merges: [] }, { properties: reportTab, merges: [] }],
    }),
    valuesGet: async (_sid, ranges, render) => {
      if (ranges[0] === "'BAO_CAO_KIEM_TRA'!I2" && render === 'FORMATTED_VALUE') {
        checkReads++;
        return { valueRanges: [{ values: [['Mở 1-1!B6']] }] };
      }
      return { valueRanges: [{ values: [] }] };
    },
    batchUpdate: async (_sid, reqs) => {
      writes.push(reqs);
      return { replies: [] };
    },
  };
  const runner = new SheetRunner(api, 'sid-vn', new AbortController().signal);
  runner.waitMs = async () => {};
  const vnJob = {
    sid: 'sid-vn',
    results: {
      10: { name: '1-1', issues: [{ category: 'Số, ký hiệu', cell: 'B6', value: 'x', reason: 'Lỗi' }] },
    },
  };
  await writeAuditReportTab(runner, vnJob);
  assert.equal(checkReads, 1);
  const formulaWritten = writes.flat().find(r => r.updateCells?.start?.columnIndex === 0 && r.updateCells.rows.length > 1);
  assert.equal(
    formulaWritten.updateCells.rows[1].values[8].userEnteredValue.formulaValue,
    '=HYPERLINK("#gid=10&range=B6"; "Mở 1-1!B6")',
  );

  const fallbackWrites = [];
  const unknownApi = {
    metadata: async () => ({
      properties: { title: 'Custom Locale', locale: 'custom_XX' },
      sheets: [{ properties: TAB, merges: [] }, { properties: reportTab, merges: [] }],
    }),
    valuesGet: async (_sid, ranges, render) => {
      if (ranges[0] === "'BAO_CAO_KIEM_TRA'!I2" && render === 'FORMATTED_VALUE') {
        return { valueRanges: [{ values: [['#ERROR!']] }] };
      }
      return { valueRanges: [{ values: [] }] };
    },
    batchUpdate: async (_sid, reqs) => {
      fallbackWrites.push(reqs);
      return { replies: [] };
    },
  };
  const runner2 = new SheetRunner(unknownApi, 'sid-xx', new AbortController().signal);
  runner2.waitMs = async () => {};
  await writeAuditReportTab(runner2, vnJob);
  const colIRewrite = fallbackWrites.flat().find(r => r.updateCells?.start?.columnIndex === 8);
  assert.ok(colIRewrite);
  assert.equal(
    colIRewrite.updateCells.rows[0].values[0].userEnteredValue.formulaValue,
    '=HYPERLINK("#gid=10&range=B6"; "Mở 1-1!B6")',
  );
});
