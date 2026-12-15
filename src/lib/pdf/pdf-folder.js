import { isSheetDone } from '../sheet-done.js';

/** Strip trailing `.pdf` (case-insensitive) for compact tab labels. */
export function stripPdfExt(name) {
  const raw = String(name || '');
  const stripped = raw.replace(/\.pdf$/i, '');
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

/** Filter PDF folder entries case- and accent-insensitively (multi-word). */
export function matchPdfEntries(entries, query) {
  const list = Array.isArray(entries) ? entries : [];
  const q = foldSearch(query).trim();
  if (!q) return list;
  const terms = q.split(/\s+/).filter(Boolean);
  return list.filter((entry) => {
    const hay = foldSearch(entry?.name);
    return terms.every((t) => hay.includes(t));
  });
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

/** Resolve completion status from local PDF progress and any matching black sheet tab. */
export function resolvePdfEntryStatus(entry, sheets = []) {
  const localDone = !!entry?.progress?.done;
  const matchedSheet =
    Array.isArray(sheets) && sheets.length && entry?.name ? findMatchingSheet(entry.name, sheets) : null;
  const sheetDone = isSheetDone(matchedSheet);
  return {
    done: localDone || sheetDone,
    localDone,
    sheetDone,
    matchedSheet
  };
}

/** Format saved PDF progress into a concise badge/tooltip summary. */
export function formatPdfProgress(progress, sheetDone = false) {
  const hasObj = progress && typeof progress === 'object';
  const last = hasObj ? Number(progress.lastPage) || 0 : 0;
  const total = hasObj ? Number(progress.totalPages) || 0 : 0;
  if (hasObj && progress.done) {
    return total > 0 ? `✓ Xong · ${total} tr.` : '✓ Xong';
  }
  if (sheetDone) {
    return total > 0 ? `✓ Tab đen · ${total} tr.` : '✓ Tab đen';
  }
  if (last > 0 && total > 0) return `Tr. ${last}/${total}`;
  if (last > 0) return `Tr. ${last}`;
  return '';
}

/** Count entries marked as done (either locally on PDF or via black sheet tab). */
export function countDonePdfEntries(entries, sheets = []) {
  return Array.isArray(entries) ? entries.filter((e) => resolvePdfEntryStatus(e, sheets).done).length : 0;
}

/** Filter entries by completion status ('all' | 'pending' | 'done') and search query. */
export function filterPdfEntries(entries, query, statusFilter = 'all', sheets = []) {
  const list = Array.isArray(entries) ? entries : [];
  const byStatus =
    statusFilter === 'done'
      ? list.filter((e) => resolvePdfEntryStatus(e, sheets).done)
      : statusFilter === 'pending'
        ? list.filter((e) => !resolvePdfEntryStatus(e, sheets).done)
        : list;
  return matchPdfEntries(byStatus, query);
}

function normalizeSpaced(text) {
  return foldSearch(text)
    .replace(/[\s_\-./\\()[\]]+/g, ' ')
    .trim();
}

function stripLeadingOrder(spaced) {
  return spaced.replace(/^\d+\s+/, '').trim();
}

function isBoundaryPart(longer, shorter) {
  if (!longer || !shorter || shorter.length < 2 || longer.length <= shorter.length) return false;
  return longer.startsWith(shorter + ' ') || longer.endsWith(' ' + shorter);
}

/**
 * Find the best matching Excel sheet for a PDF filename (without extension).
 * Returns null if no confident match exists.
 */
export function findMatchingSheet(pdfName, sheets) {
  const base = stripPdfExt(pdfName).trim();
  if (!base || !Array.isArray(sheets) || !sheets.length) return null;

  const baseLower = base.toLocaleLowerCase('vi');
  const baseFold = foldSearch(base).trim();
  const baseSpaced = normalizeSpaced(base);
  const baseCompact = baseSpaced.replace(/\s+/g, '');
  const baseTail = stripLeadingOrder(baseSpaced);

  let best = null;
  let bestScore = 0;
  let tied = false;

  for (const sheet of sheets) {
    const rawName = String(sheet?.name || '').trim();
    if (!rawName) continue;
    const sheetLower = rawName.toLocaleLowerCase('vi');
    const sheetFold = foldSearch(rawName).trim();
    const sheetSpaced = normalizeSpaced(rawName);
    const sheetCompact = sheetSpaced.replace(/\s+/g, '');
    const sheetTail = stripLeadingOrder(sheetSpaced);

    let score = 0;
    if (sheetLower === baseLower) {
      score = 600;
    } else if (sheetFold === baseFold) {
      score = 500;
    } else if (sheetSpaced && sheetSpaced === baseSpaced) {
      score = 400;
    } else if (sheetCompact && sheetCompact === baseCompact) {
      score = 300;
    } else if (
      (baseTail.length >= 2 && baseTail === sheetSpaced) ||
      (sheetTail.length >= 2 && sheetTail === baseSpaced) ||
      (baseTail.length >= 2 && sheetTail.length >= 2 && baseTail === sheetTail)
    ) {
      score = 200;
    } else if (isBoundaryPart(baseSpaced, sheetSpaced) || isBoundaryPart(sheetSpaced, baseSpaced)) {
      score = 100 + Math.min(sheetSpaced.length, baseSpaced.length);
    }

    if (!score) continue;
    if (score > bestScore) {
      best = sheet;
      bestScore = score;
      tied = false;
    } else if (score === bestScore) {
      tied = true;
    }
  }

  // Require an unambiguous winner on loose boundary matches.
  if (tied && bestScore < 300) return null;
  return best;
}
