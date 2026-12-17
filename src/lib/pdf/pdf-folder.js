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

function containsWithDigitBoundary(haystack, needle) {
  if (!haystack || !needle) return false;
  const startsDigit = /^\d/.test(needle);
  const endsDigit = /\d$/.test(needle);
  let pos = 0;
  while ((pos = haystack.indexOf(needle, pos)) !== -1) {
    const before = pos > 0 ? haystack[pos - 1] : '';
    const after = pos + needle.length < haystack.length ? haystack[pos + needle.length] : '';
    if ((!startsDigit || !/\d/.test(before)) && (!endsDigit || !/\d/.test(after))) {
      return true;
    }
    pos++;
  }
  return false;
}

export function matchSheetPdf(entries, sheetName, preferredFile) {
  const unique = matches => matches.length && matches.every(entry => (entry.key||entry.id)===(matches[0].key||matches[0].id)) ? matches[0] : null;
  if (preferredFile) return entries.find(entry => entry.key === preferredFile) ?? unique(entries.filter(entry => entry.name === preferredFile));
  const nameKey = name => stripPdfExt(String(name || '').trim()).normalize('NFC').trim().replace(/\s+/g, ' ').toLowerCase();
  const key = nameKey(sheetName);
  if (!key) return null;
  const exact = entries.filter(entry => nameKey(entry.name) === key);
  if (exact.length) return unique(exact);
  const folded = foldSearch(key);
  const foldedExact = entries.filter(entry => foldSearch(nameKey(entry.name)) === folded);
  if (foldedExact.length) return unique(foldedExact);
  const containsSheet = entries.filter(entry => containsWithDigitBoundary(foldSearch(nameKey(entry.name)), folded));
  if (containsSheet.length) return unique(containsSheet);
  const sheetContains = entries.filter(entry => containsWithDigitBoundary(folded, foldSearch(nameKey(entry.name))));
  return unique(sheetContains);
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
