export const PDF_PINS_STORAGE_KEY = 'doi-chieu.pdfDuplicatePins.v1';

const clampInt = (val, fallback, min, max) => {
  const n = Number(val);
  if (!Number.isFinite(n) || val === null || val === '') return fallback;
  return Math.max(min, Math.min(max, Math.round(n)));
};

export function pdfPinKey(file) {
  if (!file || !file.name) return '';
  const size = Number.isFinite(Number(file.size)) ? Number(file.size) : 0;
  return `${String(file.name)}|${size}`;
}

export function effectivePinStart(pin) {
  if (!pin) return 1;
  return pin.mode === 'after' ? pin.page + 1 : pin.page;
}

export function normalizePdfPin(raw) {
  if (!raw || typeof raw !== 'object') return null;
  const rawPage = Number(raw.page);
  if (!Number.isFinite(rawPage) || Math.round(rawPage) < 1) return null;
  const page = Math.min(100000, Math.round(rawPage));
  const mode = raw.mode === 'after' ? 'after' : 'from';
  const beforeFirstRow = clampInt(raw.beforeFirstRow, 5, -100000, 100000);
  const afterFirstRow = clampInt(raw.afterFirstRow, beforeFirstRow - 1, -100000, 100000);
  const note = String(raw.note ?? '').trim().slice(0, 100);
  const id = typeof raw.id === 'string' && raw.id.trim() ? raw.id.trim() : `pin:${page}:${mode}`;
  return { id, page, mode, beforeFirstRow, afterFirstRow, note };
}

export function sortAndDedupePins(list) {
  if (!Array.isArray(list)) return [];
  const byPage = new Map();
  for (const item of list) {
    const clean = normalizePdfPin(item);
    if (!clean) continue;
    byPage.set(clean.page, clean);
  }
  const byEffective = new Map();
  const ordered = [...byPage.values()].sort(
    (a, b) => effectivePinStart(a) - effectivePinStart(b) || a.page - b.page
  );
  for (const item of ordered) {
    byEffective.set(effectivePinStart(item), item);
  }
  return [...byEffective.values()].sort(
    (a, b) => effectivePinStart(a) - effectivePinStart(b) || a.page - b.page
  );
}

export function normalizePdfPinsMap(raw) {
  const out = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  for (const [key, list] of Object.entries(raw)) {
    if (!key || !Array.isArray(list)) continue;
    const clean = sortAndDedupePins(list);
    if (clean.length) out[key] = clean;
  }
  return out;
}

export function loadAllPdfPins(storage) {
  try {
    const raw = storage?.getItem?.(PDF_PINS_STORAGE_KEY);
    if (!raw) return {};
    return normalizePdfPinsMap(JSON.parse(raw));
  } catch {
    return {};
  }
}

export function saveAllPdfPins(storage, map) {
  const clean = normalizePdfPinsMap(map);
  storage?.setItem?.(PDF_PINS_STORAGE_KEY, JSON.stringify(clean));
  return clean;
}

export function getPdfPins(map, file) {
  const key = pdfPinKey(file);
  if (!key) return [];
  return Array.isArray(map?.[key]) ? map[key] : [];
}

export function upsertPdfPin(map, file, input) {
  const key = pdfPinKey(file);
  if (!key) return map || {};
  const nextPin = normalizePdfPin(input);
  if (!nextPin) throw Error('Số trang ghim không hợp lệ.');
  const current = getPdfPins(map, file).filter(
    (p) => p.id !== nextPin.id && p.page !== nextPin.page && effectivePinStart(p) !== effectivePinStart(nextPin)
  );
  const nextList = sortAndDedupePins([...current, nextPin]);
  return { ...(map || {}), [key]: nextList };
}

export function removePdfPin(map, file, pinId) {
  const key = pdfPinKey(file);
  if (!key || !map?.[key]) return map || {};
  const nextList = map[key].filter((p) => p.id !== pinId);
  const nextMap = { ...map };
  if (nextList.length) nextMap[key] = nextList;
  else delete nextMap[key];
  return nextMap;
}

export function clearPdfPins(map, file) {
  const key = pdfPinKey(file);
  if (!key || !map?.[key]) return map || {};
  const nextMap = { ...map };
  delete nextMap[key];
  return nextMap;
}

export function resolvePinSegment(pins, page, fallbackFirstRow = 5) {
  const list = Array.isArray(pins) ? pins : [];
  const p = Number(page) || 0;
  if (!list.length || p < 1) {
    return { firstRow: fallbackFirstRow, activePin: null, side: 'none', exactPin: null };
  }
  const exactPin = list.find((item) => item.page === p) || null;
  if (p < effectivePinStart(list[0])) {
    return {
      firstRow: list[0].beforeFirstRow,
      activePin: list[0],
      side: 'before',
      exactPin
    };
  }
  let matched = list[0];
  for (const item of list) {
    if (effectivePinStart(item) <= p) matched = item;
    else break;
  }
  return {
    firstRow: matched.afterFirstRow,
    activePin: matched,
    side: 'after',
    exactPin
  };
}

export function applyPinFirstRow(settings, pins, page) {
  if (!Array.isArray(pins) || !pins.length) return settings;
  const seg = resolvePinSegment(pins, page, settings?.firstRow ?? 5);
  if (seg.firstRow === settings?.firstRow) return settings;
  return { ...settings, firstRow: seg.firstRow };
}

export function updateSegmentFirstRow(map, file, page, nextFirstRow) {
  const key = pdfPinKey(file);
  if (!key || !Array.isArray(map?.[key]) || !map[key].length) return map || {};
  const list = map[key];
  const seg = resolvePinSegment(list, page, nextFirstRow);
  if (!seg.activePin) return map;
  const cleanRow = clampInt(nextFirstRow, seg.firstRow, -100000, 100000);
  const nextList = list.map((p) => {
    if (p.id !== seg.activePin.id) return p;
    return seg.side === 'before'
      ? { ...p, beforeFirstRow: cleanRow }
      : { ...p, afterFirstRow: cleanRow };
  });
  return { ...(map || {}), [key]: nextList };
}
