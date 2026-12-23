import { foldText } from './ui/select-options.js';

const RECENT_KEY = 'doi-chieu.recent-gsheets.v1';
/** Đủ lớn để danh sách coi như đầy đủ, vẫn chặn localStorage phình vô hạn. */
export const MAX_RECENT = 300;

function validId(id) {
  return /^[A-Za-z0-9_-]{15,128}$/.test(id || '');
}

function extractGid(rest) {
  const hashIdx = (rest || '').indexOf('#');
  if (hashIdx >= 0) {
    const hashMatch = /(?:^|[#&])gid=(-?\d+)/.exec(rest.slice(hashIdx));
    if (hashMatch) return hashMatch[1];
  }
  const m = /[?#&]gid=(-?\d+)/.exec(rest || '');
  return m ? m[1] : null;
}

export function parseGoogleSheetUrl(input) {
  const trimmed = String(input || '').trim();
  if (!trimmed) throw Error('Hãy dán đường link hoặc mã Google Sheet.');

  if (!trimmed.includes('://') && !trimmed.includes('/')) {
    if (validId(trimmed)) return { spreadsheetId: trimmed, gid: null };
    throw Error('Đường link Google Sheet không hợp lệ.');
  }

  const lower = trimmed.toLowerCase();
  if (!lower.includes('docs.google.com/spreadsheets')) {
    throw Error('Đường link không phải Google Sheets (docs.google.com/spreadsheets).');
  }

  const spPos = lower.indexOf('/spreadsheets/');
  if (spPos < 0) throw Error('Không tìm thấy mã bảng tính trong đường link Google Sheet.');
  const afterSp = trimmed.slice(spPos + '/spreadsheets/'.length);
  const dMatch = /(?:^|\/)d\/([^/?#]+)/i.exec(afterSp);
  if (!dMatch) throw Error('Không tìm thấy mã bảng tính trong đường link Google Sheet.');

  const id = dMatch[1];
  if (!validId(id)) throw Error('Mã Google Sheet trong đường link không hợp lệ.');

  const rest = afterSp.slice(dMatch.index + dMatch[0].length);
  return { spreadsheetId: id, gid: extractGid(rest) };
}

const defaultStorage = () => (typeof localStorage !== 'undefined' ? localStorage : null);

/** Toàn bộ bảng đã mở, mới nhất trước. */
export function loadRecentSheets(storage = defaultStorage()) {
  if (!storage) return [];
  try {
    const raw = JSON.parse(storage.getItem(RECENT_KEY) || '[]');
    if (!Array.isArray(raw)) return [];
    const seen = new Set();
    return raw
      .filter(item => item && validId(item.spreadsheetId) && typeof item.url === 'string'
        && !seen.has(item.spreadsheetId) && seen.add(item.spreadsheetId))
      .map(item => ({ ...item, name: String(item.name || 'Google Sheet') }));
  } catch {
    return [];
  }
}

/** Ghi danh sách; khi quá giới hạn thì bỏ bảng cũ nhất chưa ghim. */
export function saveRecentSheets(storage, list) {
  let spare = Math.max(0, MAX_RECENT - list.filter(item => item.pinned).length);
  const next = list.filter(item => item.pinned || spare-- > 0);
  try {
    storage?.setItem(RECENT_KEY, JSON.stringify(next));
  } catch {}
  return next;
}

export function rememberRecentSheet(storage, entry) {
  const list = loadRecentSheets(storage);
  const old = list.find(item => item.spreadsheetId === entry.spreadsheetId);
  return saveRecentSheets(storage, [
    {
      spreadsheetId: entry.spreadsheetId,
      name: String(entry.name || 'Google Sheet'),
      url: String(entry.url || ''),
      updatedAt: Date.now(),
      ...(old?.pinned ? { pinned: true } : {}),
    },
    ...list.filter(item => item !== old),
  ]);
}

export function togglePinnedSheet(storage, id) {
  return saveRecentSheets(storage, loadRecentSheets(storage)
    .map(item => item.spreadsheetId === id ? { ...item, pinned: !item.pinned } : item));
}

export function removeRecentSheet(storage, id) {
  return saveRecentSheets(storage, loadRecentSheets(storage).filter(item => item.spreadsheetId !== id));
}

/** Tìm không phân biệt hoa thường và dấu; mọi từ đều phải có trong tên hoặc link. */
export function filterRecentSheets(list, query) {
  const words = foldText(query).split(/\s+/).filter(Boolean);
  return list.filter(item => {
    const text = foldText(item.name + ' ' + item.url);
    return words.every(word => text.includes(word));
  });
}

/** "Hôm nay 08:05" | "Hôm qua 08:05" | "20/12/2026 08:05" */
export function formatOpenedAt(time, now = Date.now()) {
  const d = new Date(time);
  if (!time || Number.isNaN(d.getTime())) return '';
  const two = n => String(n).padStart(2, '0');
  const today = new Date(now);
  const daysAgo = n => new Date(today.getFullYear(), today.getMonth(), today.getDate() - n).toDateString();
  const day = d.toDateString() === daysAgo(0) ? 'Hôm nay'
    : d.toDateString() === daysAgo(1) ? 'Hôm qua'
    : `${two(d.getDate())}/${two(d.getMonth() + 1)}/${d.getFullYear()}`;
  return `${day} ${two(d.getHours())}:${two(d.getMinutes())}`;
}
