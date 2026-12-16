// Reuse the previous recent-links storage so existing bookmarks remain available.
const LINKS_KEY = 'doi-chieu.recent-gsheets.v1';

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

  let url;
  try { url = new URL(trimmed.includes('://') ? trimmed : 'https://' + trimmed); }
  catch { throw Error('Đường link Google Sheet không hợp lệ.'); }
  if (!['http:', 'https:'].includes(url.protocol) || url.host !== 'docs.google.com' || url.username || url.password) {
    throw Error('Đường link không phải Google Sheets (docs.google.com/spreadsheets).');
  }

  const dMatch = /^\/spreadsheets\/(?:u\/\d+\/)?d\/([^/]+)/i.exec(url.pathname);
  if (!dMatch) throw Error('Không tìm thấy mã bảng tính trong đường link Google Sheet.');

  const id = dMatch[1];
  if (!validId(id)) throw Error('Mã Google Sheet trong đường link không hợp lệ.');

  return { spreadsheetId: id, gid: extractGid(url.search + url.hash) };
}

function sheetLink(name, input) {
  const { spreadsheetId, gid } = parseGoogleSheetUrl(input);
  const url = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit` + (gid === null ? '' : `#gid=${gid}`);
  return { name: String(name ?? '').trim() || spreadsheetId, url };
}

export function loadSheetLinks(storage) {
  const saved = storage.getItem(LINKS_KEY);
  let raw;
  try {
    raw = JSON.parse(saved || '[]');
  } catch { return []; }
  if (!Array.isArray(raw)) return [];
  const links = new Map();
  for (const item of raw) {
    if (typeof item?.url !== 'string') continue;
    try {
      const link = sheetLink(item.name, item.url);
      if (!links.has(link.url)) links.set(link.url, link);
    } catch { /* Skip entries that cannot be opened. */ }
  }
  return [...links.values()];
}

export function saveSheetLink(storage, { name, url }, previousUrl = '') {
  const link = sheetLink(name, url);
  const links = loadSheetLinks(storage);
  if (links.some(item => item.url === link.url && item.url !== previousUrl)) {
    throw Error('Liên kết Google Sheet này đã có trong danh sách.');
  }
  if (previousUrl) {
    const index = links.findIndex(item => item.url === previousUrl);
    if (index < 0) throw Error('Liên kết cần sửa không còn trong danh sách.');
    links[index] = link;
  } else {
    links.unshift(link);
  }
  storage.setItem(LINKS_KEY, JSON.stringify(links));
  return { links, link };
}

export function removeSheetLink(storage, url) {
  const links = loadSheetLinks(storage).filter(item => item.url !== url);
  storage.setItem(LINKS_KEY, JSON.stringify(links));
  return links;
}
