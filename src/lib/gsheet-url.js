const RECENT_KEY = 'doi-chieu.recent-gsheets.v1';
const MAX_RECENT = 5;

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

export function loadRecentSheets(storage = typeof localStorage !== 'undefined' ? localStorage : null) {
  if (!storage) return [];
  try {
    const raw = JSON.parse(storage.getItem(RECENT_KEY) || '[]');
    if (!Array.isArray(raw)) return [];
    return raw
      .filter(item => item && validId(item.spreadsheetId) && typeof item.url === 'string')
      .slice(0, MAX_RECENT);
  } catch {
    return [];
  }
}

export function rememberRecentSheet(storage, entry) {
  const list = loadRecentSheets(storage).filter(item => item.spreadsheetId !== entry.spreadsheetId);
  const next = [
    {
      spreadsheetId: entry.spreadsheetId,
      name: String(entry.name || 'Google Sheet'),
      url: String(entry.url || ''),
      updatedAt: Date.now(),
    },
    ...list,
  ].slice(0, MAX_RECENT);
  try {
    storage?.setItem(RECENT_KEY, JSON.stringify(next));
  } catch {}
  return next;
}
