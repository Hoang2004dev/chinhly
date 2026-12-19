import { AUDIT_REPORT_TAB, consecutiveRows, parseCell } from './sheet-ops.js';

const SEMICOLON_LOCALES = new Set([
  'af', 'az', 'be', 'bg', 'bs', 'ca', 'cs', 'da', 'de', 'el', 'es', 'et', 'eu',
  'fi', 'fr', 'gl', 'hr', 'hu', 'hy', 'id', 'is', 'it', 'ka', 'kk', 'ky', 'lt',
  'lv', 'mk', 'mn', 'nb', 'nl', 'nn', 'no', 'pl', 'pt', 'ro', 'ru', 'sk', 'sl',
  'sq', 'sr', 'sv', 'tr', 'uk', 'uz', 'vi',
]);

const COMMA_EXCEPTION_LOCALES = new Set([
  'de_ch', 'de_li', 'fr_ch', 'it_ch',
  'es_419', 'es_do', 'es_gt', 'es_hn', 'es_mx', 'es_ni', 'es_pa', 'es_pe', 'es_pr', 'es_sv', 'es_us',
]);

export function formulaArgSeparator(locale) {
  const norm = String(locale || '').trim().toLowerCase().replaceAll('-', '_');
  if (!norm) return ',';
  if (COMMA_EXCEPTION_LOCALES.has(norm)) return ',';
  const [lang] = norm.split('_');
  if (norm === 'ar_dz' || norm === 'ar_lb' || norm === 'ar_ma' || norm === 'ar_tn') return ';';
  return SEMICOLON_LOCALES.has(lang) ? ';' : ',';
}

export function buildHyperlinkFormula(gid, cell, label, separator = ',') {
  const escaped = escapeFormulaStr(label);
  return `=HYPERLINK("#gid=${gid}&range=${cell}"${separator} "${escaped}")`;
}

export function parseInternalHyperlink(raw) {
  const text = String(raw || '').trim();
  if (!text) return null;
  const m = /^=\s*HYPERLINK\s*\(\s*"(?:https:\/\/docs\.google\.com\/spreadsheets\/d\/[^"#]+(?:\/edit)?)?#gid=(-?\d+)&range=([A-Z]{1,3}\d+)(?::[A-Z]{1,3}\d+)?"\s*[,;]\s*"(?:[^"]|"")*"\s*\)$/i.exec(text);
  if (!m) return null;
  return { sheetId: m[1], cell: m[2].toUpperCase() };
}

function escapeFormulaStr(value) {
  return String(value ?? '')
    .replace(/[\r\n]+/g, ' ')
    .replaceAll('"', '""');
}

export function collectAuditIssues(job) {
  const items = [];
  for (const [gid, tab] of Object.entries(job.results || {})) {
    for (const issue of tab.issues || []) {
      items.push({
        category: issue.category || '',
        gid: String(gid),
        tabName: tab.name,
        cell: issue.cell,
        value: String(issue.value ?? ''),
        reason: issue.reason || '',
        solved: false,
        notIt: false,
      });
    }
  }
  const dupCols = job.options?.checks?.duplicates?.columns;
  if (dupCols && job.duplicateGroups?.length) {
    job.duplicateGroups.forEach((group, idx) => {
      const groupNum = idx + 1;
      for (const [gid, tabName, row, first, second] of group) {
        const address = `${dupCols[0]}${row}`;
        const joined = [first, second].filter(Boolean).join(' | ');
        items.push({
          category: 'Trùng thừa',
          gid: String(gid),
          tabName,
          cell: address,
          value: joined,
          reason: `Nhóm trùng #${groupNum} (cột ${dupCols[0]} & ${dupCols[1]}, hàng ${row}).`,
          solved: false,
          notIt: false,
        });
      }
    });
  }
  return items;
}

export async function readReportTabIssues(api, sid, reportTab) {
  if (!reportTab) return { reportSheetId: null, items: [] };
  const quoted = `'${String(reportTab.title).replaceAll("'", "''")}'`;
  const [formulaRes, shownRes] = await Promise.all([
    api.valuesGet(sid, [`${quoted}!A:I`], 'FORMULA'),
    api.valuesGet(sid, [`${quoted}!A:I`], 'FORMATTED_VALUE'),
  ]);
  const fRows = formulaRes.valueRanges?.[0]?.values || [];
  const sRows = shownRes.valueRanges?.[0]?.values || [];
  const items = [];
  const maxRows = Math.max(fRows.length, sRows.length);
  for (let r = 1; r < maxRows; r++) {
    const fRow = fRows[r] || [];
    const sRow = sRows[r] || [];
    if (!sRow.some(v => String(v ?? '').trim()) && !fRow.some(v => String(v ?? '').trim())) continue;
    const category = String(sRow[1] ?? fRow[1] ?? '');
    const tabName = String(sRow[2] ?? fRow[2] ?? '');
    const cell = String(sRow[3] ?? fRow[3] ?? '').toUpperCase();
    const value = String(sRow[4] ?? fRow[4] ?? '');
    const reason = String(sRow[5] ?? fRow[5] ?? '');
    const solvedRaw = fRow[6] ?? sRow[6];
    const notItRaw = fRow[7] ?? sRow[7];
    const solved = solvedRaw === true || String(solvedRaw).toUpperCase() === 'TRUE';
    const notIt = notItRaw === true || String(notItRaw).toUpperCase() === 'TRUE';
    const linkInfo = parseInternalHyperlink(fRow[8]);
    items.push({
      reportRow: r + 1,
      stt: Number(sRow[0]) || items.length + 1,
      category,
      gid: linkInfo?.sheetId || '',
      tabName,
      cell: linkInfo?.cell || cell,
      value,
      reason,
      solved,
      notIt,
    });
  }
  return { reportSheetId: reportTab.sheetId, items };
}

function buildCheckboxValidation() {
  return { condition: { type: 'BOOLEAN' }, showCustomUi: true };
}

export async function writeAuditReportTab(runner, job) {
  const meta = await runner.meta();
  const existing = [...meta.values()].find(t => t.title === AUDIT_REPORT_TAB) || null;
  const previousStatus = new Map();

  if (existing) {
    try {
      const prev = await runner.read(() => readReportTabIssues(runner.api, runner.sid, existing));
      for (const item of prev.items) {
        if (item.solved || item.notIt) {
          previousStatus.set(`${item.gid}:${item.cell}:${item.category}`, {
            solved: item.solved,
            notIt: item.notIt,
          });
        }
      }
    } catch {
      // If previous report format differs, start fresh without failing the run.
    }
  }

  const items = collectAuditIssues(job);
  items.forEach((item, idx) => {
    item.stt = idx + 1;
    item.reportRow = idx + 2;
    const saved = previousStatus.get(`${item.gid}:${item.cell}:${item.category}`);
    if (saved) {
      item.solved = saved.solved;
      item.notIt = saved.notIt;
    }
  });

  const requiredRows = Math.max(50, items.length + 10);
  const requiredCols = 9;
  let reportSheetId = existing?.sheetId ?? null;

  if (reportSheetId === null) {
    const res = await runner.write([
      {
        addSheet: {
          properties: {
            title: AUDIT_REPORT_TAB,
            index: 0,
            gridProperties: {
              rowCount: requiredRows,
              columnCount: requiredCols,
              frozenRowCount: 1,
            },
            tabColorStyle: { rgbColor: { red: 0.85, green: 0.25, blue: 0.2 } },
          },
        },
      },
    ]);
    reportSheetId = res?.replies?.[0]?.addSheet?.properties?.sheetId;
    if (reportSheetId === undefined || reportSheetId === null) {
      const refreshed = await runner.meta();
      reportSheetId = [...refreshed.values()].find(t => t.title === AUDIT_REPORT_TAB)?.sheetId;
    }
  } else {
    const prep = [
      { clearBasicFilter: { sheetId: reportSheetId } },
      {
        updateCells: {
          range: { sheetId: reportSheetId },
          fields: 'userEnteredValue,userEnteredFormat,dataValidation',
        },
      },
      {
        updateSheetProperties: {
          properties: {
            sheetId: reportSheetId,
            gridProperties: {
              rowCount: Math.max(existing.gridProperties?.rowCount || 0, requiredRows),
              columnCount: Math.max(existing.gridProperties?.columnCount || 0, requiredCols),
              frozenRowCount: 1,
            },
          },
          fields: 'gridProperties.rowCount,gridProperties.columnCount,gridProperties.frozenRowCount',
        },
      },
    ];
    await runner.write(prep);
  }

  const headers = [
    'STT',
    'Loại kiểm tra',
    'Tên tab',
    'Vị trí',
    'Giá trị',
    'Mô tả lỗi',
    'Đã xử lý (Solved)',
    'Trường hợp khách quan (IT không thể sửa)',
    'Đi tới ô lỗi',
  ];
  const headerFormat = {
    backgroundColorStyle: { rgbColor: { red: 0.88, green: 0.92, blue: 0.96 } },
    textFormat: { bold: true, fontFamily: 'Times New Roman', fontSize: 11 },
    horizontalAlignment: 'CENTER',
    verticalAlignment: 'MIDDLE',
    wrapStrategy: 'WRAP',
  };

  const separator = formulaArgSeparator(runner.locale);
  const linkCell = (item, sep) => ({
    userEnteredValue: {
      formulaValue: buildHyperlinkFormula(item.gid, item.cell, `Mở ${item.tabName}!${item.cell}`, sep),
    },
    userEnteredFormat: {
      textFormat: { foregroundColorStyle: { rgbColor: { red: 0.02, green: 0.39, blue: 0.76 } }, underline: true },
    },
  });

  const allRowData = [
    {
      values: headers.map(h => ({
        userEnteredValue: { stringValue: h },
        userEnteredFormat: headerFormat,
      })),
    },
  ];

  for (const item of items) {
    allRowData.push({
      values: [
        { userEnteredValue: { numberValue: item.stt } },
        { userEnteredValue: { stringValue: item.category } },
        { userEnteredValue: { stringValue: item.tabName } },
        { userEnteredValue: { stringValue: item.cell } },
        { userEnteredValue: { stringValue: item.value } },
        { userEnteredValue: { stringValue: item.reason } },
        {
          userEnteredValue: { boolValue: Boolean(item.solved) },
          dataValidation: buildCheckboxValidation(),
        },
        {
          userEnteredValue: { boolValue: Boolean(item.notIt) },
          dataValidation: buildCheckboxValidation(),
        },
        linkCell(item, separator),
      ],
    });
  }

  for (let start = 0; start < allRowData.length; start += 400) {
    const slice = allRowData.slice(start, start + 400);
    await runner.write([
      {
        updateCells: {
          start: { sheetId: reportSheetId, rowIndex: start, columnIndex: 0 },
          rows: slice,
          fields: 'userEnteredValue,userEnteredFormat,dataValidation',
        },
      },
    ]);
  }

  if (items.length) {
    let parseFailed = false;
    try {
      const checkRange = `'${AUDIT_REPORT_TAB}'!I2`;
      const checkRes = await runner.read(() => runner.api.valuesGet(runner.sid, [checkRange], 'FORMATTED_VALUE'));
      const rendered = String(checkRes?.valueRanges?.[0]?.values?.[0]?.[0] ?? '').trim();
      if (rendered.startsWith('#')) {
        parseFailed = true;
      }
    } catch {
      // Ignore verification errors on minimal API mocks or transient read failures.
    }
    if (parseFailed) {
      const altSeparator = separator === ';' ? ',' : ';';
      for (let start = 0; start < items.length; start += 400) {
        const slice = items.slice(start, start + 400);
        await runner.write([
          {
            updateCells: {
              start: { sheetId: reportSheetId, rowIndex: start + 1, columnIndex: 8 },
              rows: slice.map(item => ({ values: [linkCell(item, altSeparator)] })),
              fields: 'userEnteredValue,userEnteredFormat',
            },
          },
        ]);
      }
    }
  }

  const colWidths = [55, 145, 130, 80, 180, 360, 130, 225, 160];
  const layoutReqs = colWidths.map((px, idx) => ({
    updateDimensionProperties: {
      range: { sheetId: reportSheetId, dimension: 'COLUMNS', startIndex: idx, endIndex: idx + 1 },
      properties: { pixelSize: px },
      fields: 'pixelSize',
    },
  }));
  layoutReqs.push({
    setBasicFilter: {
      filter: {
        range: {
          sheetId: reportSheetId,
          startRowIndex: 0,
          endRowIndex: Math.max(1, items.length + 1),
          startColumnIndex: 0,
          endColumnIndex: requiredCols,
        },
      },
    },
  });
  await runner.write(layoutReqs);

  runner.log(`Đã cập nhật tab báo cáo "${AUDIT_REPORT_TAB}" (${items.length} lỗi).`);
  return { reportSheetId, items };
}

export async function updateReportRowsBatch(api, sid, reportSheetId, entries) {
  const byRow = new Map();
  for (const entry of entries || []) {
    const row = Number(entry?.reportRow);
    if (!Number.isInteger(row) || row < 2) {
      throw Error('Dòng báo cáo không hợp lệ.');
    }
    byRow.set(row, { solved: Boolean(entry.solved), notIt: Boolean(entry.notIt) });
  }
  if (!byRow.size) return;
  const sortedRows = [...byRow.keys()].sort((a, b) => a - b);
  const requests = [];
  for (const block of consecutiveRows(sortedRows)) {
    for (let offset = 0; offset < block.length; offset += 400) {
      const slice = block.slice(offset, offset + 400);
      requests.push({
        updateCells: {
          start: { sheetId: reportSheetId, rowIndex: slice[0] - 1, columnIndex: 6 },
          rows: slice.map(r => {
            const flags = byRow.get(r);
            return {
              values: [
                {
                  userEnteredValue: { boolValue: flags.solved },
                  dataValidation: buildCheckboxValidation(),
                },
                {
                  userEnteredValue: { boolValue: flags.notIt },
                  dataValidation: buildCheckboxValidation(),
                },
              ],
            };
          }),
          fields: 'userEnteredValue,dataValidation',
        },
      });
    }
  }
  for (let offset = 0; offset < requests.length; offset += 1200) {
    await api.batchUpdate(sid, requests.slice(offset, offset + 1200));
  }
}

export async function updateReportRowFlags(api, sid, reportSheetId, reportRow, { solved, notIt }) {
  return updateReportRowsBatch(api, sid, reportSheetId, [{ reportRow, solved, notIt }]);
}
