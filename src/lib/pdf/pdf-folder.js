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
  const normQ = stripPdfExt(q).replace(/\s+/g, ' ');
  return matched.sort((a, b) => {
    const sa = foldSearch(stripPdfExt(a?.name)).trim().replace(/\s+/g, ' ');
    const sb = foldSearch(stripPdfExt(b?.name)).trim().replace(/\s+/g, ' ');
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
