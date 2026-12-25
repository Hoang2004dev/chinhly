import { isCatalogCodeTab } from './catalog-format-plan.js';

export const SAVED_PUSH_LINKS_KEY = 'doi-chieu.gsheets.saved-links.v1';

export function suggestPushTabName(fileName, sheetName, sheetCount = 1) {
  const stem = String(fileName || '').replace(/\.(?:xlsx|xlsm)$/i, '').trim();
  const rawSheet = String(sheetName || '').trim();
  if (sheetCount === 1 && stem && /^(?:sheet\d*|mục lục.*|muc luc.*)$/i.test(rawSheet)) {
    return stem.slice(0, 100);
  }
  return (rawSheet || stem || 'Sheet1').slice(0, 100);
}

export function extractSpreadsheetIdFromInput(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  const m = /\/spreadsheets\/d\/([a-zA-Z0-9_-]{15,})/.exec(s);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{20,}$/.test(s)) return s;
  return '';
}

export function loadSavedPushLinks(storage = typeof localStorage !== 'undefined' ? localStorage : null) {
  if (!storage) return [];
  try {
    const raw = storage.getItem(SAVED_PUSH_LINKS_KEY);
    const parsed = raw ? JSON.parse(raw) : [];
    if (!Array.isArray(parsed)) return [];
    return parsed
      .filter(item => item && typeof item.url === 'string' && item.url.trim())
      .map(item => ({
        id: String(item.id || extractSpreadsheetIdFromInput(item.url) || item.url).trim(),
        url: item.url.trim(),
        label: String(item.label || '').trim() || 'Google Sheets'
      }));
  } catch {
    return [];
  }
}

export function upsertSavedPushLink(
  { url, label },
  storage = typeof localStorage !== 'undefined' ? localStorage : null
) {
  const cleanUrl = String(url || '').trim();
  if (!cleanUrl) return loadSavedPushLinks(storage);
  const sid = extractSpreadsheetIdFromInput(cleanUrl);
  const key = sid || cleanUrl;
  const cleanLabel = String(label || '').trim() || (sid ? `Sheets ${sid.slice(0, 8)}…` : 'Google Sheets');
  const existing = loadSavedPushLinks(storage).filter(item => item.id !== key && item.url !== cleanUrl);
  const next = [{ id: key, url: cleanUrl, label: cleanLabel }, ...existing].slice(0, 12);
  try {
    storage?.setItem(SAVED_PUSH_LINKS_KEY, JSON.stringify(next));
  } catch {}
  return next;
}

export function removeSavedPushLink(
  idOrUrl,
  storage = typeof localStorage !== 'undefined' ? localStorage : null
) {
  const needle = String(idOrUrl || '').trim();
  const next = loadSavedPushLinks(storage).filter(item => item.id !== needle && item.url !== needle);
  try {
    storage?.setItem(SAVED_PUSH_LINKS_KEY, JSON.stringify(next));
  } catch {}
  return next;
}

export function selectPushTargetSheets(sheets = [], { mode = 'active', activeId = '', selectedIds = [] } = {}) {
  const list = Array.isArray(sheets) ? sheets : [];
  if (mode === 'all') return list;
  if (mode === 'selected') {
    const wanted = new Set(Array.isArray(selectedIds) ? selectedIds : []);
    return list.filter(s => wanted.has(s.id));
  }
  return list.filter(s => s.id === activeId);
}

export function selectCodeTabIds(sheets = []) {
  return (Array.isArray(sheets) ? sheets : [])
    .filter(s => s && s.visible !== false && isCatalogCodeTab(s.name))
    .map(s => s.id);
}
