import { tabColorKey, tabColorName } from './tab-color-filter.js';

/** Parse #RRGGBB hex and treat true black / near-black (#000000..#121212) as done. */
export function isBlackTabColor(color) {
  const match = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(String(color || '').trim());
  if (!match) return false;
  const r = parseInt(match[1], 16);
  const g = parseInt(match[2], 16);
  const b = parseInt(match[3], 16);
  return r <= 18 && g <= 18 && b <= 18;
}

/** Return true when a sheet tab has any color assigned (excluding empty / pure white). */
export function hasTabColor(sheet) {
  return Boolean(tabColorKey(sheet?.color));
}

/** Return true when a sheet tab is colored black (marked as done). */
export function isSheetDone(sheet) {
  return isBlackTabColor(sheet?.color);
}

/** Count sheet tabs marked done (black tab color). */
export function countDoneSheets(sheets) {
  return Array.isArray(sheets) ? sheets.filter(isSheetDone).length : 0;
}

/** Analyze sheet tabs by color: uncolored (no color / #FFFFFF) means not started / pending. */
export function summarizeSheetColors(sheets) {
  const list = Array.isArray(sheets) ? sheets : [];
  const total = list.length;
  const counts = new Map();
  let uncoloredCount = 0;
  for (const sheet of list) {
    const key = tabColorKey(sheet?.color);
    if (!key) {
      uncoloredCount++;
    } else {
      counts.set(key, (counts.get(key) || 0) + 1);
    }
  }
  const colors = [...counts.entries()]
    .map(([key, count]) => ({
      key,
      color: key,
      name: tabColorName(key),
      count,
      percent: total ? Math.round((count / total) * 100) : 0,
    }))
    .sort((a, b) => b.count - a.count || a.key.localeCompare(b.key));
  return {
    total,
    uncoloredCount,
    coloredCount: total - uncoloredCount,
    colors,
  };
}

/** Filter sheet tabs by status/color ('all' | 'uncolored' | 'colored' | 'color:#RRGGBB' | 'pending' | 'done') and optional matcher. */
export function filterSheetTabs(sheets, query, statusFilter = 'all', matcher = null) {
  const list = Array.isArray(sheets) ? sheets : [];
  let byStatus = list;
  if (statusFilter === 'done') {
    byStatus = list.filter(isSheetDone);
  } else if (statusFilter === 'pending') {
    byStatus = list.filter((s) => !isSheetDone(s));
  } else if (statusFilter === 'uncolored') {
    byStatus = list.filter((s) => !hasTabColor(s));
  } else if (statusFilter === 'colored') {
    byStatus = list.filter(hasTabColor);
  } else if (typeof statusFilter === 'string' && statusFilter.startsWith('color:')) {
    const target = tabColorKey(statusFilter.slice(6));
    byStatus = list.filter((s) => tabColorKey(s?.color) === target);
  }
  return typeof matcher === 'function' ? matcher(byStatus, query) : byStatus;
}
