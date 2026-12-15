/** Parse #RRGGBB hex and treat true black / near-black (#000000..#121212) as done. */
export function isBlackTabColor(color) {
  const match = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(String(color || '').trim());
  if (!match) return false;
  const r = parseInt(match[1], 16);
  const g = parseInt(match[2], 16);
  const b = parseInt(match[3], 16);
  return r <= 18 && g <= 18 && b <= 18;
}

/** Return true when a sheet tab is colored black (marked as done). */
export function isSheetDone(sheet) {
  return isBlackTabColor(sheet?.color);
}

/** Count sheet tabs marked done (black tab color). */
export function countDoneSheets(sheets) {
  return Array.isArray(sheets) ? sheets.filter(isSheetDone).length : 0;
}

/** Filter sheet tabs by completion status ('all' | 'pending' | 'done') and optional matcher. */
export function filterSheetTabs(sheets, query, statusFilter = 'all', matcher = null) {
  const list = Array.isArray(sheets) ? sheets : [];
  const byStatus =
    statusFilter === 'done'
      ? list.filter(isSheetDone)
      : statusFilter === 'pending'
        ? list.filter((s) => !isSheetDone(s))
        : list;
  return typeof matcher === 'function' ? matcher(byStatus, query) : byStatus;
}
