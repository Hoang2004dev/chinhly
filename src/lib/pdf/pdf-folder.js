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
  return entryStatus(entry, findMatchingSheet(entry?.name, sheets));
}

function entryStatus(entry, matchedSheet) {
  const localDone = !!entry?.progress?.done;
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

/** The tab strip, counter and finder share one match per file, including ambiguous misses. */
export function indexPdfEntries(entries, sheets) {
  const list = Array.isArray(entries) ? entries : [];
  const match = createSheetMatcher(sheets);
  const statuses = new Map();
  let doneCount = 0;
  for (const entry of list) {
    const status = entryStatus(entry, match(entry?.name));
    statuses.set(entry, status);
    if (status.done) doneCount++;
  }
  return {
    statuses, doneCount,
    filter(query, statusFilter) {
      const byStatus = statusFilter === 'done' || statusFilter === 'pending'
        ? list.filter(entry => statuses.get(entry).done === (statusFilter === 'done'))
        : list;
      return matchPdfEntries(byStatus, query);
    }
  };
}

export function countDonePdfEntries(entries, sheets = []) {
  return indexPdfEntries(entries, sheets).doneCount;
}

/** Filter entries by completion status ('all' | 'pending' | 'done') and search query. */
export function filterPdfEntries(entries, query, statusFilter = 'all', sheets = []) {
  return indexPdfEntries(entries, sheets).filter(query, statusFilter);
}

function normalizeSpaced(text) {
  return foldSearch(text)
    .replace(/[\s_\-./\\()[\]]+/g, ' ')
    .trim();
}

function normalizeNumericSpaced(spaced) {
  if (!spaced || !/\d/.test(spaced)) return '';
  return spaced
    .split(' ')
    .map((tok) => (/^\d+$/.test(tok) ? String(Number(tok)) : tok))
    .join(' ');
}

function stripLeadingOrder(spaced) {
  return spaced.replace(/^\d+\s+/, '').trim();
}

function isBoundaryPart(longer, shorter) {
  if (!longer || !shorter || shorter.length < 2 || longer.length <= shorter.length) return false;
  return longer.startsWith(shorter + ' ') || longer.endsWith(' ' + shorter);
}

function scoreNamePair(aRaw, bRaw) {
  const aFold = foldSearch(aRaw).trim();
  const bFold = foldSearch(bRaw).trim();
  if (!aFold || !bFold) return 0;
  if (aFold === bFold) return 500;

  const aSpaced = normalizeSpaced(aRaw);
  const bSpaced = normalizeSpaced(bRaw);
  if (aSpaced && aSpaced === bSpaced) return 400;

  const aNum = normalizeNumericSpaced(aSpaced);
  const bNum = normalizeNumericSpaced(bSpaced);
  if (aNum && aNum === bNum) return 350;

  const aCompact = aSpaced.replace(/\s+/g, '');
  const bCompact = bSpaced.replace(/\s+/g, '');
  if (aCompact && aCompact === bCompact) return 300;

  const aTail = stripLeadingOrder(aSpaced);
  const bTail = stripLeadingOrder(bSpaced);
  if (
    (aTail.length >= 2 && aTail === bSpaced) ||
    (bTail.length >= 2 && bTail === aSpaced) ||
    (aTail.length >= 2 && bTail.length >= 2 && aTail === bTail)
  ) {
    return 200;
  }

  if (isBoundaryPart(aSpaced, bSpaced) || isBoundaryPart(bSpaced, aSpaced)) {
    return 100 + Math.min(aSpaced.length, bSpaced.length);
  }
  if (aNum && bNum && (isBoundaryPart(aNum, bNum) || isBoundaryPart(bNum, aNum))) {
    return 90 + Math.min(aNum.length, bNum.length);
  }
  return 0;
}

/**
 * Find the best matching PDF entry in a folder for an Excel sheet tab name.
 * Returns null if no confident unambiguous match exists.
 */
export function findMatchingPdf(sheetName, entries) {
  const target = String(sheetName || '').trim();
  const list = Array.isArray(entries) ? entries : [];
  if (!target || !list.length) return null;

  const targetLower = target.toLocaleLowerCase('vi');
  let best = null;
  let bestScore = 0;
  let tied = false;

  for (const entry of list) {
    const base = stripPdfExt(entry?.name).trim();
    if (!base) continue;
    const score = base.toLocaleLowerCase('vi') === targetLower ? 600 : scoreNamePair(target, base);
    if (!score) continue;
    if (score > bestScore) {
      best = entry;
      bestScore = score;
      tied = false;
    } else if (score === bestScore) {
      tied = true;
    }
  }

  if (tied && bestScore < 300) return null;
  if (tied && bestScore < 600) return null;
  return best;
}

/**
 * Find the best matching Excel sheet for a PDF filename (without extension).
 * Returns null if no confident match exists.
 */
export function findMatchingSheet(pdfName, sheets) {
  return createSheetMatcher(sheets)(pdfName);
}

function createSheetMatcher(sheets) {
  const exact = new Map();
  const candidates = [];
  for (const sheet of Array.isArray(sheets) ? sheets : []) {
    const name = String(sheet?.name || '').trim();
    if (!name) continue;
    const lower = name.toLocaleLowerCase('vi');
    if (!exact.has(lower)) exact.set(lower, sheet);
    const spaced = normalizeSpaced(name);
    candidates.push({
      sheet,
      folded: foldSearch(name),
      spaced,
      numSpaced: normalizeNumericSpaced(spaced),
      compact: spaced.replace(/\s+/g, ''),
      tail: stripLeadingOrder(spaced)
    });
  }
  return (pdfName) => matchPrepared(pdfName, exact, candidates);
}

function matchPrepared(pdfName, exact, candidates) {
  const base = stripPdfExt(pdfName).trim();
  if (!base || !candidates.length) return null;

  const baseLower = base.toLocaleLowerCase('vi');
  if (exact.has(baseLower)) return exact.get(baseLower);
  const baseFold = foldSearch(base).trim();
  const baseSpaced = normalizeSpaced(base);
  const baseNum = normalizeNumericSpaced(baseSpaced);
  const baseCompact = baseSpaced.replace(/\s+/g, '');
  const baseTail = stripLeadingOrder(baseSpaced);

  let best = null;
  let bestScore = 0;
  let tied = false;

  for (const { sheet, folded, spaced: sheetSpaced, numSpaced: sheetNum, compact, tail: sheetTail } of candidates) {
    let score = 0;
    if (folded === baseFold) {
      score = 500;
    } else if (sheetSpaced && sheetSpaced === baseSpaced) {
      score = 400;
    } else if (baseNum && sheetNum && sheetNum === baseNum) {
      score = 350;
    } else if (compact && compact === baseCompact) {
      score = 300;
    } else if (
      (baseTail.length >= 2 && baseTail === sheetSpaced) ||
      (sheetTail.length >= 2 && sheetTail === baseSpaced) ||
      (baseTail.length >= 2 && sheetTail.length >= 2 && baseTail === sheetTail)
    ) {
      score = 200;
    } else if (isBoundaryPart(baseSpaced, sheetSpaced) || isBoundaryPart(sheetSpaced, baseSpaced)) {
      score = 100 + Math.min(sheetSpaced.length, baseSpaced.length);
    } else if (baseNum && sheetNum && (isBoundaryPart(baseNum, sheetNum) || isBoundaryPart(sheetNum, baseNum))) {
      score = 90 + Math.min(sheetNum.length, baseNum.length);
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
