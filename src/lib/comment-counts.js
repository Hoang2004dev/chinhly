// Count only cell-anchored, unresolved threads belonging to a known sheet.
export function countSheetComments(sheets, comments) {
  const counts = Object.create(null);
  const byId = new Map(sheets.map(sheet => [sheet.id, sheet]));
  const byName = new Map(sheets.map(sheet => [String(sheet.name).trim().toLowerCase(), sheet]));
  for (const comment of comments || []) {
    if (comment.resolved || !comment.cell) continue;
    const sheet = comment.sheetId ? byId.get(comment.sheetId)
      : comment.sheet ? byName.get(String(comment.sheet).trim().toLowerCase()) : null;
    if (sheet) counts[sheet.id] = (counts[sheet.id] || 0) + 1;
  }
  return counts;
}
