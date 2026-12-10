/** Strip trailing `.pdf` (case-insensitive) for compact tab labels. */
export function stripPdfExt(name) {
  const raw = String(name || '');
  const stripped = raw.replace(/\.pdf$/i, '');
  return stripped || raw;
}

/** Strip trailing `.xlsx`, `.xlsm`, or `.pdf` (case-insensitive) for compact tab labels. */
export function stripBookExt(name) {
  const raw = String(name || '');
  const stripped = raw.replace(/\.(?:xlsx|xlsm|pdf)$/i, '');
  return stripped || raw;
}

/** Format byte size into a compact label for tooltips and picker rows. */
export function formatPdfSize(bytes) {
  const n = Number(bytes);
  if (!Number.isFinite(n) || n < 0) return '';
  if (n < 1024) return `${Math.round(n)} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(n < 10 * 1024 ? 1 : 0)} KB`;
  return `${(n / (1024 * 1024)).toFixed(n < 10 * 1024 * 1024 ? 1 : 0)} MB`;
}

function foldSearch(text) {
  return String(text || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'd')
    .toLowerCase();
}

/** Filter PDF folder entries case- and accent-insensitively (multi-word), ranking exact stem matches first. */
export function matchPdfEntries(entries, query) {
  const list = Array.isArray(entries) ? entries : [];
  const q = foldSearch(query).trim();
  if (!q) return list;
  const terms = q.split(/\s+/).filter(Boolean);
  const matched = list.filter((entry) => {
    const hay = foldSearch(entry?.name);
    return terms.every((t) => hay.includes(t));
  });
  const normQ = stripBookExt(q).replace(/\s+/g, ' ');
  return matched.sort((a, b) => {
    const sa = foldSearch(stripBookExt(a?.name)).trim().replace(/\s+/g, ' ');
    const sb = foldSearch(stripBookExt(b?.name)).trim().replace(/\s+/g, ' ');
    const aExact = Number(sa === normQ);
    const bExact = Number(sb === normQ);
    if (aExact !== bExact) return bExact - aExact;
    const aStarts = Number(sa.startsWith(normQ));
    const bStarts = Number(sb.startsWith(normQ));
    return bStarts - aStarts;
  });
}

/** Find a PDF entry in the folder whose filename stem matches the active sheet name. */
export function findMatchingPdfEntry(entries, sheetName) {
  if (!Array.isArray(entries) || !entries.length) return null;
  const target = foldSearch(String(sheetName || '').trim()).replace(/\s+/g, ' ');
  if (!target) return null;
  return (
    entries.find(
      (entry) => foldSearch(stripPdfExt(entry?.name)).trim().replace(/\s+/g, ' ') === target
    ) || null
  );
}

/** Pick previous/next entry relative to the currently active entry. */
export function stepPdfEntry(entries, activeEntryId, delta) {
  if (!Array.isArray(entries) || !entries.length) return null;
  const idx = entries.findIndex((e) => e.id === activeEntryId);
  if (idx < 0) {
    return delta >= 0 ? entries[0] : entries[entries.length - 1];
  }
  const next = idx + (delta >= 0 ? 1 : -1);
  if (next < 0 || next >= entries.length) return null;
  return entries[next];
}

export const PDF_MARK_STORAGE_KEY = 'doi-chieu.pdfMarks.v1';
export const EXCEL_MARK_STORAGE_KEY = 'doi-chieu.excelMarks.v1';

export const PDF_MARKS = Object.freeze({
  done: Object.freeze({ id: 'done', label: 'Đã xong', badge: '✓', color: '#1d9b5f' }),
  warn: Object.freeze({ id: 'warn', label: 'Cần kiểm tra', badge: '!', color: '#d97706' }),
  error: Object.freeze({ id: 'error', label: 'Có lỗi', badge: '×', color: '#dc2626' }),
  info: Object.freeze({ id: 'info', label: 'Ghi nhớ', badge: '★', color: '#2563eb' })
});

export const PDF_MARK_LIST = Object.freeze(Object.values(PDF_MARKS));

/** Safely normalize stored per-folder PDF tab marks map. */
export function normalizePdfMarks(raw) {
  const out = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  for (const [folder, map] of Object.entries(raw)) {
    if (!folder || !map || typeof map !== 'object' || Array.isArray(map)) continue;
    const clean = {};
    for (const [name, mark] of Object.entries(map)) {
      if (name && typeof mark === 'string' && Object.hasOwn(PDF_MARKS, mark)) {
        clean[name] = mark;
      }
    }
    if (Object.keys(clean).length) out[folder] = clean;
  }
  return out;
}

/** Return the mark id ('done' | 'warn' | 'error' | 'info' | '') for a PDF file in a folder. */
export function getPdfMark(marks, folderName, fileName) {
  if (!folderName || !fileName) return '';
  const m = marks?.[folderName]?.[fileName];
  return typeof m === 'string' && Object.hasOwn(PDF_MARKS, m) ? m : '';
}

/** Set or toggle a mark on a PDF file in a folder. Passing '' removes the mark. */
export function setPdfMark(marks, folderName, fileName, markId = 'done', toggleSame = true) {
  if (!folderName || !fileName) return marks || {};
  const next = { ...(marks || {}) };
  const folderMap = { ...(next[folderName] || {}) };
  const current = folderMap[fileName] || '';
  if (!markId || (toggleSame && current === markId)) {
    delete folderMap[fileName];
  } else if (Object.hasOwn(PDF_MARKS, markId)) {
    folderMap[fileName] = markId;
  }
  if (Object.keys(folderMap).length) next[folderName] = folderMap;
  else delete next[folderName];
  return next;
}

/** Clear all marks for the given folder. */
export function clearFolderPdfMarks(marks, folderName) {
  if (!folderName || !marks?.[folderName]) return marks || {};
  const next = { ...marks };
  delete next[folderName];
  return next;
}

/** Count marked entries in the active folder list. */
export function countFolderPdfMarks(marks, folderName, entries) {
  const folderMap = marks?.[folderName];
  if (!folderMap || !Array.isArray(entries) || !entries.length) return 0;
  let count = 0;
  for (const e of entries) {
    if (e?.name && Object.hasOwn(PDF_MARKS, folderMap[e.name])) count++;
  }
  return count;
}
