/**
 * Helpers for tracking and persisting the last Excel workbook location visited
 * while Focus Box mode is enabled.
 */

export function normalizeFocusProgress(value) {
  if (!value || typeof value !== 'object') return null;
  const fileName = typeof value.fileName === 'string' && value.fileName ? value.fileName : '';
  const sheet = typeof value.sheet === 'string' ? value.sheet : '';
  const sheetId = typeof value.sheetId === 'string' ? value.sheetId : '';
  const cell = typeof value.cell === 'string' ? value.cell.trim().toUpperCase() : '';
  const workbookKey = typeof value.workbookKey === 'string' ? value.workbookKey : '';
  if (!fileName || (!sheet && !cell)) return null;
  const updatedAt = Number.isFinite(value.updatedAt) && value.updatedAt > 0 ? Math.trunc(value.updatedAt) : 0;
  return { fileName, workbookKey, sheet, sheetId, cell, updatedAt };
}

export function excelLocationFromState(state, excelFile = null) {
  const fileName = (typeof state?.fileName === 'string' && state.fileName) || excelFile?.name || '';
  const sheet = typeof state?.sheet === 'string' ? state.sheet : '';
  const sheetId = typeof state?.sheetId === 'string' ? state.sheetId : '';
  const cell = typeof state?.cell === 'string' ? state.cell.trim().toUpperCase() : '';
  const workbookKey = (typeof state?.workbookKey === 'string' && state.workbookKey)
    || excelFile?.workbookKey
    || excelFile?.spreadsheetId
    || '';
  if (!fileName || !sheet || !cell) return null;
  return { fileName, workbookKey, sheet, sheetId, cell };
}

function workbookId(location) {
  if (!location) return '';
  return location.workbookKey ? `key:${location.workbookKey}` : `name:${location.fileName}`;
}

function locationKey(location) {
  if (!location) return '';
  return JSON.stringify([workbookId(location), location.sheetId || location.sheet, location.cell]);
}

export function sameWorkbook(progress, location) {
  if (!progress || !location) return false;
  if (progress.workbookKey && location.workbookKey) {
    return progress.workbookKey === location.workbookKey;
  }
  return progress.fileName === location.fileName;
}

export function sameExcelLocation(progress, location) {
  if (!sameWorkbook(progress, location)) return false;
  const sameSheet = progress.sheetId && location.sheetId
    ? progress.sheetId === location.sheetId
    : progress.sheet === location.sheet;
  return sameSheet && progress.cell === location.cell;
}

export function findProgressSheet(progress, sheets = []) {
  if (!progress || !Array.isArray(sheets)) return null;
  return sheets.find(s => progress.sheetId && s.id === progress.sheetId)
    || sheets.find(s => progress.sheet && s.name === progress.sheet)
    || null;
}

export function formatFocusProgress(progress) {
  if (!progress) return '';
  return [progress.fileName, progress.sheet, progress.cell].filter(Boolean).join(' · ');
}

export function formatFocusProgressTitle(progress) {
  if (!progress) return '';
  const summary = formatFocusProgress(progress);
  if (!progress.updatedAt) return `Vị trí Excel cuối cùng đã đứng: ${summary}`;
  const time = new Date(progress.updatedAt).toLocaleString('vi-VN');
  return `Vị trí Excel cuối cùng đã đứng: ${summary}\nGhi lúc: ${time}`;
}

export function createFocusTracker() {
  return { baselineKey: null, baselineWorkbook: '', hadLocation: false };
}

/**
 * Advance the Focus Box Excel-tracking state machine.
 * Existing saved progress is preserved when Focus Box turns on or when a workbook
 * opens/restores at its default cell, and updates once the user moves within an open workbook.
 */
export function stepFocusProgress(tracker, progress, { focusActive, location, now = Date.now() }) {
  if (!focusActive) {
    return { progress, tracker: createFocusTracker(), changed: false };
  }

  const key = locationKey(location);
  const book = workbookId(location);

  if (tracker.baselineKey === null) {
    const nextTracker = { baselineKey: key, baselineWorkbook: book, hadLocation: !!location };
    if (!progress && location) {
      return {
        progress: { ...location, updatedAt: now },
        tracker: nextTracker,
        changed: true
      };
    }
    return { progress, tracker: nextTracker, changed: false };
  }

  if (!location) {
    return {
      progress,
      tracker: { baselineKey: '', baselineWorkbook: '', hadLocation: false },
      changed: false
    };
  }

  // Opening/restoring a workbook defaults the cursor to A1; keep prior saved progress
  // intact until the user actually navigates within the workbook.
  if ((!tracker.hadLocation || book !== tracker.baselineWorkbook) && progress) {
    return {
      progress,
      tracker: { baselineKey: key, baselineWorkbook: book, hadLocation: true },
      changed: false
    };
  }

  if (key !== tracker.baselineKey) {
    return {
      progress: { ...location, updatedAt: now },
      tracker: { baselineKey: key, baselineWorkbook: book, hadLocation: true },
      changed: true
    };
  }

  return { progress, tracker, changed: false };
}
