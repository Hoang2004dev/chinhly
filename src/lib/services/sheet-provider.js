import { WorkbookClient } from '../workbook-client.js';
import { runCatalogBatch } from '../catalog-batch.js';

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
  sheet(id) { return this.client.sheet(id); }
  edit(id, changes) { return this.client.edit(id, changes); }
  markCell(id, change) { return this.client.markCell(id, change); }
  editMany(batches) { return this.client.editMany(batches); }
  readSerials(tabs) { return this.client.readSerials(tabs); }
  writeSerials(batches, restore = false) { return this.client.writeSerials(batches, restore); }
  readHighlights(tabs) { return this.client.readHighlights(tabs); }
  writeHighlights(batches) { return this.client.writeHighlights(batches); }
  // Cùng giao diện với GoogleSheetClient.formatCatalogTabs; khung Excel tự tải lại sheet đang mở.
  async formatCatalogTabs(tabs, { apply = false, options = {}, onProgress, isCancelled } = {}) {
    const group = apply ? crypto.randomUUID() : '';
    const call = tab => this.client.formatCatalog(tab.id, tab.name, options, apply, group);
    return { results: await runCatalogBatch({ tabs, call, apply, paceMs: 0, onProgress, isCancelled }) };
  }
  rows(id, options) { return this.client.rows(id, options); }
  cols(id, options) { return this.client.cols(id, options); }
  merge(id, range, mode = 'merge') { return this.client.merge(id, range, mode); }
  layout(id, options) { return this.client.layout(id, options); }
  sheetAction(id, action, value) { return this.client.sheetAction(id, action, value); }
  sortTabs(before, after) { return this.client.sortTabs(before, after); }
  printTabs() { return this.client.printTabs(); }
  clearTabColors(items) { return this.client.clearTabColors(items); }
  setTabColors(items, targetColor) { return this.client.setTabColors(items, targetColor); }
  undo() { return this.client.undo(); }
  redo() { return this.client.redo(); }
  markSaved(keepHistory = false) { return this.client.markSaved(keepHistory); }
  exportBytes(currentSheet) { return this.client.exportBytes(currentSheet); }
  close(reason) { return this.client.close(reason); }
}

export function createLocalSheetProvider() {
  return new LocalWorkbookProvider();
}
