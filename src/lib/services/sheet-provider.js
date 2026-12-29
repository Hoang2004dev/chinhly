import { WorkbookClient } from '../workbook-client.js';

export const SHEET_PROVIDER_METHODS = Object.freeze([
  'open',
  'info',
  'sheet',
  'edit',
  'editMany',
  'rows',
  'cols',
  'merge',
  'layout',
  'sheetAction',
  'undo',
  'redo',
  'markSaved',
  'exportBytes',
  'close'
]);

/**
 * Validates that a spreadsheet backend (local XLSX worker, future MCP/API adapter)
 * implements the unified SheetProvider interface expected by ExcelPane.
 */
export function assertSheetProvider(provider) {
  if (!provider || typeof provider !== 'object') {
    throw TypeError('SheetProvider không hợp lệ.');
  }
  for (const method of SHEET_PROVIDER_METHODS) {
    if (typeof provider[method] !== 'function') {
      throw TypeError(`SheetProvider thiếu phương thức bắt buộc: ${method}`);
    }
  }
  return provider;
}

/**
 * Default local XLSX/XLSM provider backed by the dedicated Web Worker.
 * Future adapters (e.g. MCP spreadsheet sync or remote APIs) implement the same surface.
 */
export class LocalWorkbookProvider {
  constructor(client = new WorkbookClient()) {
    this.id = 'local-xlsx';
    this.kind = 'local';
    this.capabilities = Object.freeze({
      saveLocal: true,
      saveCopy: true,
      undo: true,
      structuralEdit: true,
      merge: true,
      remoteSync: false
    });
    this.client = client;
  }

  open(bytes) { return this.client.open(bytes); }
  info() { return this.client.info(); }
  printTabs() { return this.client.printTabs(); }
  sheet(id) { return this.client.sheet(id); }
  edit(id, changes) { return this.client.edit(id, changes); }
  editMany(batches) { return this.client.editMany(batches); }
  rows(id, options) { return this.client.rows(id, options); }
  cols(id, options) { return this.client.cols(id, options); }
  merge(id, range, mode = 'merge') { return this.client.merge(id, range, mode); }
  formatCatalog(id, rows, options) { return this.client.formatCatalog(id, rows, options); }
  formatCatalogMany(items) { return this.client.formatCatalogMany(items); }
  layout(id, options) { return this.client.layout(id, options); }
  setColumnsVisibleMany(ids, cols, visible) { return this.client.setColumnsVisibleMany(ids, cols, visible); }
  setTabColorsMany(ids, color) { return this.client.setTabColorsMany(ids, color); }
  sheetAction(id, action, value) { return this.client.sheetAction(id, action, value); }
  listComments() { return this.client.listComments(); }
  commentAction(id, op) { return this.client.commentAction(id, op); }
  undo() { return this.client.undo(); }
  redo() { return this.client.redo(); }
  markSaved(keepHistory = false) { return this.client.markSaved(keepHistory); }
  exportBytes(currentSheet) { return this.client.exportBytes(currentSheet); }
  close(reason) { return this.client.close(reason); }
}

export function createLocalSheetProvider() {
  return new LocalWorkbookProvider();
}
