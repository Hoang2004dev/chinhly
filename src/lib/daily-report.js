import { stripBookExt } from './pdf/pdf-folder.js';

export const DAILY_REPORT_STORAGE_KEY = 'doi-chieu.dailyReport.v1';
export const LAST_CHECK_DATE_KEY = 'doi-chieu.lastReportDate.v1';

/** Count non-empty data rows starting from `startRow` (default row 5, below 4-row header). */
export function countSheetRecordsFromRow(cells, startRow = 5) {
  if (!cells || typeof cells !== 'object') return 0;
  const rows = new Set();
  for (const [ref, cell] of Object.entries(cells)) {
    const m = /^[A-Z]+(\d+)$/i.exec(ref);
    if (!m) continue;
    const row = Number(m[1]);
    if (!Number.isInteger(row) || row < startRow) continue;
    const text = String(cell?.raw ?? cell?.text ?? '').trim();
    if (text) rows.add(row);
  }
  return rows.size;
}

function entryDedupKey(category, folder, code) {
  return `${category}:${String(folder || '').trim().toLowerCase()}:${String(code || '').trim().toLowerCase()}`;
}

export const REPORT_CATEGORIES = Object.freeze({
  ra_soat: Object.freeze({ id: 'ra_soat', label: 'Rà soát', short: 'Rà soát', color: '#1d9b5f' }),
  day: Object.freeze({ id: 'day', label: 'Đẩy', short: 'Đẩy', color: '#2563eb' })
});

export const REPORT_SEVERITIES = Object.freeze(['', 'Thấp', 'Trung bình', 'Cao']);

/** Return local calendar date key `YYYY-MM-DD`. */
export function todayKey(date = new Date()) {
  const d = date instanceof Date ? date : new Date(date);
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

/** Format `YYYY-MM-DD` as `DD/MM/YYYY`. */
export function formatDateVi(dateKey) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(dateKey || ''));
  if (!m) return String(dateKey || '');
  return `${m[3]}/${m[2]}/${m[1]}`;
}

function nowTimeLabel(date = new Date()) {
  const d = date instanceof Date ? date : new Date(date);
  return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}

function cleanVbCount(val) {
  if (val === '' || val === null || val === undefined) return null;
  const n = Number(val);
  if (!Number.isFinite(n) || n < 0) return null;
  return Math.round(n);
}

function normalizeEntry(raw) {
  if (!raw || typeof raw !== 'object') return null;
  const fileName = String(raw.fileName || raw.code || '').trim();
  const code = String(raw.code || stripBookExt(fileName)).trim();
  if (!code) return null;
  const category = raw.category === 'day' ? 'day' : 'ra_soat';
  const severity = REPORT_SEVERITIES.includes(raw.severity) ? raw.severity : '';
  return {
    id: String(raw.id || `${category}:${code.toLowerCase()}`),
    code,
    fileName: fileName || code,
    folder: String(raw.folder || '').trim(),
    category,
    sourceKind: ['excel', 'pdf', 'google'].includes(raw.sourceKind) ? raw.sourceKind : 'excel',
    vbCount: cleanVbCount(raw.vbCount),
    docType: String(raw.docType || '').trim(),
    symptoms: String(raw.symptoms || '').trim(),
    reviewPages: String(raw.reviewPages || '').trim(),
    severity,
    checkedAt: String(raw.checkedAt || '').trim() || '00:00'
  };
}

/** Safely normalize stored per-day check report map. */
export function normalizeDailyReport(raw) {
  const out = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  for (const [dateKey, list] of Object.entries(raw)) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey) || !Array.isArray(list)) continue;
    const seen = new Set();
    const clean = [];
    for (const item of list) {
      const entry = normalizeEntry(item);
      if (!entry) continue;
      const key = entryDedupKey(entry.category, entry.folder, entry.code);
      if (seen.has(key)) continue;
      seen.add(key);
      clean.push(entry);
    }
    if (clean.length) out[dateKey] = clean;
  }
  return out;
}

/** Add or update a checked file under `dateKey`, deduplicated by (category, code). */
export function upsertDailyEntry(report, dateKey, item, now = new Date()) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(dateKey || ''))) {
    return { report, entry: null, added: false };
  }
  const normalized = normalizeEntry({
    ...item,
    checkedAt: item?.checkedAt || nowTimeLabel(now)
  });
  if (!normalized) return { report, entry: null, added: false };
  const base = report && typeof report === 'object' ? report : {};
  const list = Array.isArray(base[dateKey]) ? [...base[dateKey]] : [];
  const targetKey = entryDedupKey(normalized.category, normalized.folder, normalized.code);
  const idx = list.findIndex(
    (e) => entryDedupKey(e.category, e.folder, e.code) === targetKey
  );
  let entry;
  let added = false;
  if (idx >= 0) {
    const prev = list[idx];
    entry = {
      ...prev,
      ...normalized,
      id: prev.id,
      vbCount: normalized.vbCount !== null ? normalized.vbCount : prev.vbCount,
      docType: normalized.docType || prev.docType,
      symptoms: normalized.symptoms || prev.symptoms,
      reviewPages: normalized.reviewPages || prev.reviewPages,
      severity: normalized.severity || prev.severity
    };
    list[idx] = entry;
  } else {
    entry = {
      ...normalized,
      id: `${normalized.category}:${normalized.code.toLowerCase()}:${Date.now()}`
    };
    list.push(entry);
    added = true;
  }
  return { report: { ...base, [dateKey]: list }, entry, added };
}

/** Toggle a checked file under `dateKey` for `(category, code)`. */
export function toggleDailyEntry(report, dateKey, item, now = new Date()) {
  const base = report && typeof report === 'object' ? report : {};
  const list = Array.isArray(base[dateKey]) ? base[dateKey] : [];
  const category = item?.category === 'day' ? 'day' : 'ra_soat';
  const code = String(item?.code || stripBookExt(item?.fileName || '')).trim();
  const folder = String(item?.folder || '').trim();
  if (!code) return { report: base, checked: false, entry: null };
  const targetKey = entryDedupKey(category, folder, code);
  const existing = list.find(
    (e) => entryDedupKey(e.category, e.folder, e.code) === targetKey
  );
  if (existing) {
    return {
      report: removeDailyEntry(base, dateKey, existing.id),
      checked: false,
      entry: existing
    };
  }
  const res = upsertDailyEntry(base, dateKey, item, now);
  return { report: res.report, checked: true, entry: res.entry };
}

/** Update fields on an existing entry in `dateKey`. */
export function updateDailyEntry(report, dateKey, entryId, patch) {
  const base = report && typeof report === 'object' ? report : {};
  const list = Array.isArray(base[dateKey]) ? base[dateKey] : [];
  const idx = list.findIndex((e) => e.id === entryId);
  if (idx < 0) return base;
  const merged = normalizeEntry({ ...list[idx], ...patch, id: list[idx].id });
  if (!merged) return base;
  const nextList = [...list];
  nextList[idx] = merged;
  return { ...base, [dateKey]: nextList };
}

/** Remove a single entry from `dateKey`. */
export function removeDailyEntry(report, dateKey, entryId) {
  const base = report && typeof report === 'object' ? report : {};
  const list = Array.isArray(base[dateKey]) ? base[dateKey] : [];
  const nextList = list.filter((e) => e.id !== entryId);
  if (nextList.length === list.length) return base;
  const next = { ...base };
  if (nextList.length) next[dateKey] = nextList;
  else delete next[dateKey];
  return next;
}

/** Remove all entries for `dateKey`. */
export function clearDailyDate(report, dateKey) {
  const base = report && typeof report === 'object' ? report : {};
  if (!Object.hasOwn(base, dateKey)) return base;
  const next = { ...base };
  delete next[dateKey];
  return next;
}

/** Return sorted descending list of date keys that have entries. */
export function listReportDates(report) {
  if (!report || typeof report !== 'object') return [];
  return Object.keys(report)
    .filter((k) => /^\d{4}-\d{2}-\d{2}$/.test(k) && Array.isArray(report[k]) && report[k].length > 0)
    .sort((a, b) => b.localeCompare(a));
}

/** Compute counts and VB totals for a day's entries. */
export function summarizeDay(entries) {
  const list = Array.isArray(entries) ? entries : [];
  let raSoatCount = 0;
  let dayCount = 0;
  let raSoatVb = 0;
  let dayVb = 0;
  let issueCount = 0;
  for (const e of list) {
    const vb = Number.isFinite(e.vbCount) ? e.vbCount : 0;
    if (e.category === 'day') {
      dayCount++;
      dayVb += vb;
    } else {
      raSoatCount++;
      raSoatVb += vb;
    }
    if (e.severity || e.symptoms || e.reviewPages) issueCount++;
  }
  return {
    total: list.length,
    raSoatCount,
    dayCount,
    raSoatVb,
    dayVb,
    totalVb: raSoatVb + dayVb,
    issueCount
  };
}

/** Format entries for Tab Report (grouped by Đẩy / Rà soát, and by folder when multiple folders exist). */
export function formatReportTabText(entries, { folderLabel = '' } = {}) {
  const list = Array.isArray(entries) ? entries : [];
  if (!list.length) return '';
  const folders = [...new Set(list.map((e) => e.folder || folderLabel || ''))];
  const multiFolder = folders.length > 1;
  const blocks = [];
  for (const folder of folders) {
    const sub = multiFolder ? list.filter((e) => (e.folder || folderLabel || '') === folder) : list;
    const dayList = sub.filter((e) => e.category === 'day');
    const raSoatList = sub.filter((e) => e.category === 'ra_soat');
    const place = folder ? ` ${folder}` : '';
    if (dayList.length) {
      blocks.push(`Đẩy mục lục${place} (${dayList.length}): ${dayList.map((e) => e.code).join(' ')}`);
    }
    if (raSoatList.length) {
      blocks.push(`Rà soát mục lục${place} (${raSoatList.length}): ${raSoatList.map((e) => e.code).join(' ')}`);
    }
  }
  const summary = summarizeDay(list);
  if (summary.dayVb > 0) {
    blocks.push(`Tổng cộng: ${summary.dayVb} VB`);
  } else if (summary.raSoatVb > 0) {
    blocks.push(`Tổng cộng (rà soát): ${summary.raSoatVb} VB`);
  }
  return blocks.join('\n\n');
}

/** Format entries as per-code list grouped by folder (matching `*_list.txt`). */
export function formatDailyListText(entries, { dateKey = '', category = 'all' } = {}) {
  const raw = Array.isArray(entries) ? entries : [];
  const list = category === 'all' ? raw : raw.filter((e) => e.category === category);
  if (!list.length) return '';
  const groups = new Map();
  for (const e of list) {
    const key = e.folder || 'Khác';
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(e);
  }
  const sections = [];
  if (dateKey) sections.push(`# Ngày: ${formatDateVi(dateKey)}`);
  let grandVb = 0;
  let hasAnyVb = false;
  for (const [folder, items] of groups) {
    const lines = [`### Thư mục: ${folder}`];
    let folderVb = 0;
    let folderHasVb = false;
    for (const item of items) {
      const tag = item.category === 'day' ? '[Đẩy]' : '[Rà soát]';
      if (item.vbCount !== null) {
        lines.push(`${item.code}: ${item.vbCount} VB ${category === 'all' ? tag : ''}`.trim());
        folderVb += item.vbCount;
        grandVb += item.vbCount;
        folderHasVb = true;
        hasAnyVb = true;
      } else {
        lines.push(`${item.code}${category === 'all' ? ' ' + tag : ''}`);
      }
    }
    if (folderHasVb) lines.push(`Cộng thư mục: ${folderVb} VB`);
    sections.push(lines.join('\n'));
  }
  if (hasAnyVb) sections.push(`Tổng: ${grandVb} VB`);
  return sections.join('\n\n');
}

function escapeMdCell(text) {
  return String(text || '').replace(/\|/g, '\\|').replace(/\r?\n/g, ' ').trim();
}

/** Format entries as a Markdown table matching `BAO-CAO-RA-SOAT.md` (`bao-cao-ho-so-kho.md`). */
export function formatDifficultFilesMarkdown(entries, { title = '', onlyWithIssues = false } = {}) {
  const raw = Array.isArray(entries) ? entries : [];
  const list = onlyWithIssues
    ? raw.filter((e) => e.severity || e.symptoms || e.reviewPages || e.docType)
    : raw;
  if (!list.length) return '';
  const heading = title ? `# Báo cáo rà soát hồ sơ khó – ${title}` : '# Báo cáo rà soát hồ sơ khó';
  const rows = [
    heading,
    '',
    '| Tên file | Loại hồ sơ | Dấu hiệu | Vị trí cần xem lại | Mức độ |',
    '|---|---|---|---|---|'
  ];
  for (const item of list) {
    const nameCell = /\.pdf$/i.test(item.fileName)
      ? `[${item.fileName}](Input/${item.fileName})`
      : `\`${item.fileName}\``;
    const docType = escapeMdCell(item.docType || (item.category === 'day' ? 'Đẩy mục lục' : 'Rà soát'));
    const symptoms = escapeMdCell(item.symptoms || '—');
    const reviewPages = escapeMdCell(item.reviewPages || '—');
    const severity = escapeMdCell(item.severity || 'Thấp');
    rows.push(`| ${nameCell} | ${docType} | ${symptoms} | ${reviewPages} | ${severity} |`);
  }
  return rows.join('\n');
}

function cleanTsvField(val) {
  return String(val ?? '')
    .replace(/[\t\r\n]+/g, ' ')
    .trim();
}

/** Serialize daily report map into a human-readable UTF-8 `.txt` (TSV) log file. */
export function serializeDailyReportTxt(report) {
  const norm = normalizeDailyReport(report);
  const dates = listReportDates(norm);
  const lines = [
    '# DOI CHIEU EXCEL PDF - LOG BAO CAO THEO NGAY',
    '# Dinh dang: NGAY\tGIO\tLOAI\tMA\tFILE\tTHU_MUC\tSO_VB\tMUC_DO\tLOAI_HO_SO\tDAU_HIEU\tVI_TRI\tNGUON'
  ];
  for (const dateKey of dates) {
    for (const e of norm[dateKey]) {
      lines.push(
        [
          dateKey,
          cleanTsvField(e.checkedAt || '00:00'),
          e.category === 'day' ? 'day' : 'ra_soat',
          cleanTsvField(e.code),
          cleanTsvField(e.fileName || e.code),
          cleanTsvField(e.folder),
          e.vbCount !== null ? String(e.vbCount) : '',
          cleanTsvField(e.severity),
          cleanTsvField(e.docType),
          cleanTsvField(e.symptoms),
          cleanTsvField(e.reviewPages),
          cleanTsvField(e.sourceKind || 'excel')
        ].join('\t')
      );
    }
  }
  return lines.join('\n') + '\n';
}

/** Parse a UTF-8 `.txt` (TSV) daily report log file back into a normalized report map. */
export function parseDailyReportTxt(text) {
  let report = {};
  const lines = String(text || '').split(/\r?\n/);
  for (const rawLine of lines) {
    const line = rawLine.trim();
    if (!line || line.startsWith('#')) continue;
    const cols = rawLine.split('\t');
    if (cols.length < 4) continue;
    const dateKey = String(cols[0] || '').trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) continue;
    const checkedAt = String(cols[1] || '').trim() || '00:00';
    const category = String(cols[2] || '').trim() === 'day' ? 'day' : 'ra_soat';
    const code = String(cols[3] || '').trim();
    if (!code) continue;
    const fileName = String(cols[4] || '').trim() || code;
    const folder = String(cols[5] || '').trim();
    const vbRaw = String(cols[6] || '').trim();
    const vbCount = vbRaw === '' ? null : cleanVbCount(vbRaw);
    const severity = String(cols[7] || '').trim();
    const docType = String(cols[8] || '').trim();
    const symptoms = String(cols[9] || '').trim();
    const reviewPages = String(cols[10] || '').trim();
    const sourceKind = String(cols[11] || '').trim() || (category === 'day' ? 'pdf' : 'excel');
    const res = upsertDailyEntry(report, dateKey, {
      code,
      fileName,
      folder,
      category,
      sourceKind,
      vbCount,
      docType,
      symptoms,
      reviewPages,
      severity,
      checkedAt
    });
    report = res.report;
  }
  return report;
}

/** Merge two daily report maps without dropping existing entries or duplicating `(category, code)`. */
export function mergeDailyReports(baseReport, incomingReport) {
  let merged = normalizeDailyReport(baseReport);
  const incoming = normalizeDailyReport(incomingReport);
  for (const [dateKey, list] of Object.entries(incoming)) {
    for (const item of list) {
      merged = upsertDailyEntry(merged, dateKey, item).report;
    }
  }
  return merged;
}
