// So sánh số trước, hậu tố sau, ví dụ 9 < 10 < 10a < 11.
function compare(a, b) {
  return a.number - b.number || a.suffix.localeCompare(b.suffix, 'en');
}

export function parseFolioRange(value) {
  const match = /^(\d+)\s*([a-z]*)(?:\s*[-–—]\s*(\d+)\s*([a-z]*))?$/i.exec(String(value ?? '').trim());
  if (!match) return null;
  const point = (n, s) => ({ number: Number(n), suffix: s.toLowerCase() });
  const start = point(match[1], match[2]);
  const end = match[3] ? point(match[3], match[4]) : start;
  if (!Number.isSafeInteger(start.number) || !Number.isSafeInteger(end.number) || start.number < 1 || compare(start, end) > 0) return null;
  return { start, end };
}

export function indexFolios(cells) {
  const entries = [];
  for (const address in cells) {
    if (!/^F[1-9]\d*$/.test(address)) continue;
    const row = Number(address.slice(1));
    if (row < 5) continue;
    const label = cells[address]?.text;
    const range = parseFolioRange(label);
    if (range) entries.push({ row, label, title: cells['D' + row]?.text || '', ...range });
  }
  return entries.sort((a, b) => a.row - b.row);
}

export function matchingFolios(entries, range) {
  return range ? entries.filter(entry => compare(entry.start, range.end) <= 0 && compare(range.start, entry.end) <= 0) : [];
}
