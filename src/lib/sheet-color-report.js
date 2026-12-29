import { countSheetRecordsFromRow } from './daily-report.js';

// Changing a tab color does not always mean that its review is complete.
export async function notifySheetColorChange({ action, report = true, book, id, sheetId, model, sheets, oldName, value, onmark }) {
  if (action !== 'color' || !report) return;
  const target = sheets.find(sheet => sheet.id === id);
  const cells = id === sheetId && model ? model.cells : (await book.sheet(id).catch(() => null))?.cells;
  onmark({ sheetId: id, name: target?.name || oldName, color: value || '', marked: !!value, vbCount: countSheetRecordsFromRow(cells, 5) });
}
