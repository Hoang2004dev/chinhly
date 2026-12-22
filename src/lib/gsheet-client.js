import { addr } from './grid-model.js';
import { dimensionPlan, formatPlan, layoutPlan, mergePlan } from './gsheet-grid.js';

const MAX_UNDO = 100;
const MAX_CACHED_TABS = 4;
const DRAFT_BATCH_SIZE = 2000;

// Rust serializes several grid maps in arbitrary key order.
function sameGridValue(a, b) {
  if (a === b) return true;
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
  if (Array.isArray(a) !== Array.isArray(b)) return false;
  let count = 0;
  for (const key in a) {
    if (!Object.hasOwn(a, key)) continue;
    if (!Object.hasOwn(b, key) || !sameGridValue(a[key], b[key])) return false;
    count++;
  }
  for (const key in b) if (Object.hasOwn(b, key) && --count < 0) return false;
  return count === 0;
}

function sameCell(a, b) {
  return a === b || (!!a && !!b && a.raw === b.raw && a.text === b.text && a.formula === b.formula &&
    sameGridValue(a.style, b.style) && sameGridValue(a.enteredFormat, b.enteredFormat));
}

function isPermissionOrValidationError(err) {
  const msg = String(err?.message || err || '');
  return msg.startsWith('PERMISSION:') || msg.startsWith('AUTH:');
}

function stripLeadingQuote(v) {
  return v.startsWith("'") ? v.slice(1) : v;
}

function encodeValueForApi(raw, literalEscaped) {
  if (literalEscaped) return raw;
  return String(raw ?? '');
}

function cellValue(cell) {
  return cell && !cell.formula && /^[=']/.test(cell.raw) ? "'" + cell.raw : cell?.raw ?? '';
}

function applyCellValue(sheet, { r, c, value }) {
  const key = addr(r, c);
  const previous = sheet.cells[key];
  const raw = stripLeadingQuote(value);
  if (!raw && !Object.keys(previous?.style || {}).length && !previous?.enteredFormat) {
    delete sheet.cells[key];
  } else {
    sheet.cells[key] = {
      ...previous, raw, text: raw, formula: value.startsWith('=') && value.length > 1,
      style: previous?.style || {},
    };
  }
  sheet.maxRow = Math.max(sheet.maxRow, r);
  sheet.maxCol = Math.max(sheet.maxCol, c);
  return sheet.cells[key] ?? null;
}

function gridShape(sheet) {
  return { rows: sheet.gridRows ?? sheet.maxRow, cols: sheet.gridCols ?? sheet.maxCol, merges: sheet.merges || [] };
}

export class GoogleSheetClient {
  constructor(api, options = {}) {
    this.api = api;
    this.pollMs = options.pollMs ?? 4000;
    this.onSyncState = options.onSyncState || (() => {});
    this.onRemoteUpdate = options.onRemoteUpdate || (() => {});
    this.getEditingCell = options.getEditingCell || (() => null);
    this.isDocumentHidden = options.isDocumentHidden || (() => typeof document !== 'undefined' && document.hidden);
    this.manualSave = options.manualSave === true;
    this.draftStore = options.draftStore;
    this.drafts = new Map();
    this.draftsLoaded = false;

    this.liveSync = true;
    this.url = '';
    this.meta = null;
    this.activeSheetId = '';
    this.sheets = new Map();
    this.inFlight = new Map();
    this.writeEpoch = 0;
    this.pollSheetId = null;
    this.cellsWrittenDuringPoll = new Set();
    this.failedQueue = [];
    this.undos = [];
    this.redos = [];
    this.closed = false;
    this.polling = false;
    this.structureBusy = false;
    this.structureVersion = 0;
    this.activeEdits = 0;
    this.metadataUncertain = false;
    this.timer = null;
    this.syncState = { status: 'synced', pending: 0, error: '', conflicts: [], lastSyncedAt: 0, metadataUncertain: false };
  }

  _emitSync(patch = {}) {
    const conflicts = patch.status && patch.status !== 'conflict' ? [] : this.syncState.conflicts;
    this.syncState = { ...this.syncState, conflicts, ...patch, manual: this._usesDrafts(), drafts: this._draftCount() };
    this.onSyncState(this.syncState);
  }

  _pendingCount() {
    return this._realtimePendingCount() + this._draftCount();
  }

  _realtimePendingCount() {
    let count = this.failedQueue.reduce((sum, item) => sum + item.changes.length, 0);
    for (const set of this.inFlight.values()) count += set.size;
    return count;
  }

  _draftCount() {
    let count = 0;
    for (const draft of this.drafts.values()) count += draft.changes.size;
    return count;
  }

  _usesDrafts() {
    return this.manualSave || this.drafts.size > 0;
  }

  _draftStatus() {
    this._emitSync({ status: this.drafts.size ? 'draft' : 'synced', pending: this._pendingCount(), error: '' });
  }

  _reportDraftConflicts(conflicts) {
    const { address, sheetName, base } = conflicts[0];
    const location = address + ' trong “' + sheetName + '”';
    const reason = base == null
      ? 'Chưa xác minh được giá trị gốc của ô ' + location
      : 'Ô ' + location + ' đã thay đổi trên Google Sheet';
    const error = reason + '. Bản nháp vẫn được lưu trên máy.';
    this._emitSync({ status: 'conflict', pending: this._pendingCount(), error, conflicts });
    return error;
  }

  async _loadDrafts() {
    if (this.draftsLoaded) return;
    try {
      this.drafts = await this.draftStore.load(this.meta.spreadsheetId);
      this.draftsLoaded = true;
    } catch {
      throw Error('Không đọc được bản nháp Google Sheet trên máy.');
    }
  }

  async _storeDrafts(next) {
    try {
      await this.draftStore.save(this.meta.spreadsheetId, next);
    } catch {
      throw Error('Không lưu được bản nháp Google Sheet trên máy.');
    }
    this.drafts = next;
  }

  async setManualSave(enabled) {
    if (this.structureBusy || this.activeEdits) throw Error('Google Sheet đang được cập nhật.');
    if (enabled) {
      await this._loadDrafts();
      if (this.failedQueue.length) {
        const next = new Map(this.drafts);
        for (const job of this.failedQueue) {
          const existing = next.get(job.sheetId);
          const changes = new Map(existing?.changes);
          for (const change of job.changes) {
            const key = addr(change.r, change.c);
            const base = changes.has(key) ? changes.get(key).base : job.bases.get(key);
            changes.set(key, { ...change, base });
          }
          next.set(job.sheetId, { grid: existing?.grid || gridShape(this.sheets.get(job.sheetId)), changes });
        }
        await this._storeDrafts(next);
        this.failedQueue = [];
      }
    }
    this.manualSave = enabled;
    this._draftStatus();
  }

  _applySavedDraft(id, sheet) {
    const draft = this.drafts.get(id);
    if (!draft || !sameGridValue(draft.grid, gridShape(sheet))) return;
    for (const change of draft.changes.values()) applyCellValue(sheet, change);
  }

  _statusPayload() {
    const pending = this._pendingCount();
    return {
      dirty: pending > 0,
      canUndo: this.undos.length > 0,
      canRedo: this.redos.length > 0,
    };
  }

  _bumpCellEpoch(sheetId, key) {
    this.writeEpoch += 1;
    if (sheetId === this.pollSheetId) this.cellsWrittenDuringPoll.add(key);
  }

  _supersedeFailed(sheetId, keys) {
    if (!this.failedQueue.length) return;
    const keySet = new Set(keys);
    this.failedQueue = this.failedQueue
      .map(job => {
        if (job.sheetId !== sheetId) return job;
        const remaining = job.changes.filter(ch => !keySet.has(addr(ch.r, ch.c)));
        return remaining.length ? { ...job, changes: remaining } : null;
      })
      .filter(Boolean);
  }

  setActiveSheet(id) {
    if (id && this.meta?.sheets?.some(s => s.id === id)) {
      this.activeSheetId = id;
      this._useCachedSheet(id);
      this._trimSheets();
    }
  }

  _useCachedSheet(id) {
    const sheet = this.sheets.get(id);
    if (sheet) {
      this.sheets.delete(id);
      this.sheets.set(id, sheet);
    }
    return sheet;
  }

  _trimSheets(keepId) {
    if (this.activeEdits || this.structureBusy || this.sheets.size <= MAX_CACHED_TABS) return;
    const queued = new Set(this.failedQueue.map(job => job.sheetId));
    for (const id of this.sheets.keys()) {
      if (this.sheets.size <= MAX_CACHED_TABS) break;
      if (id === this.activeSheetId || id === keepId || queued.has(id) || this.inFlight.get(id)?.size) continue;
      this.sheets.delete(id);
      this.inFlight.delete(id);
    }
  }

  getSyncState() {
    return { ...this.syncState };
  }

  _startPolling() {
    this._stopPolling();
    if (this.pollMs > 0 && !this.closed) {
      this.timer = setInterval(() => {
        if (!this.closed && !this.isDocumentHidden()) {
          this.pollNow().catch(() => {});
        }
      }, this.pollMs);
    }
  }

  _stopPolling() {
    if (this.timer) {
      clearInterval(this.timer);
      this.timer = null;
    }
  }

  async open(url) {
    this.url = String(url || '').trim();
    this.meta = await this.api.gsheetOpen(this.url);
    this.activeSheetId = this.meta.active;
    this.sheets.clear();
    this.inFlight.clear();
    this.failedQueue = [];
    this.undos = [];
    this.redos = [];
    this.metadataUncertain = false;
    this.drafts = new Map();
    this.draftsLoaded = false;
    if (this.draftStore || this.manualSave) {
      try { await this._loadDrafts(); }
      catch (error) { if (this.manualSave) throw error; }
    }
    this._emitSync({ status: this.drafts.size ? 'draft' : 'synced', pending: this._pendingCount(), error: '', lastSyncedAt: Date.now(), metadataUncertain: false });
    this._startPolling();
    return this.info();
  }

  async info() {
    if (!this.meta) throw Error('Chưa mở Google Sheet.');
    return {
      ...this._statusPayload(),
      spreadsheetId: this.meta.spreadsheetId,
      name: this.meta.name,
      active: this.activeSheetId || this.meta.active,
      readOnly: !!this.meta.readOnly,
      structLocked: false,
      liveSync: true,
      sheets: this.meta.sheets.map(s => ({ ...s })),
    };
  }

  _sheetMeta(id) {
    const found = this.meta?.sheets?.find(s => s.id === id);
    if (!found) throw Error('Không tìm thấy tab sheet trong Google Sheet.');
    return found;
  }

  async sheet(id) {
    if (this.closed) throw Error('Google Sheet đã đóng.');
    if (!this.activeSheetId) this.activeSheetId = id;
    const cached = this._useCachedSheet(id);
    if (cached) return cached;
    if (this.structureBusy) throw Error('Google Sheet đang được cập nhật. Hãy thử lại.');
    const tab = this._sheetMeta(id);
    const version = this.structureVersion;
    const loaded = await this.api.gsheetReadSheet(this.meta.spreadsheetId, tab.id, tab.name);
    if (this.closed) throw Error('Google Sheet đã đóng.');
    if (version !== this.structureVersion) {
      if (this.structureBusy) throw Error('Danh sách sheet đang được cập nhật. Hãy thử lại.');
      return this.sheet(id);
    }
    const current = this._useCachedSheet(id);
    if (current) return current;
    this._applySavedDraft(id, loaded);
    this.sheets.set(id, loaded);
    this._trimSheets(id);
    return loaded;
  }

  async reload({ discardDrafts = false } = {}) {
    if (!this.url) throw Error('Chưa mở Google Sheet để tải lại.');
    if (this.structureBusy || this.activeEdits || this._realtimePendingCount()) throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi tải lại.');
    const prevId = this.activeSheetId;
    this.structureBusy = true;
    this.structureVersion++;
    try {
      const meta = await this.api.gsheetOpen(this.url);
      const targetId = meta.sheets.some(s => s.id === prevId) ? prevId : meta.active;
      const tab = meta.sheets.find(s => s.id === targetId);
      if (!tab) throw Error('Không tìm thấy sheet để tải lại.');
      const loaded = await this.api.gsheetReadSheet(meta.spreadsheetId, tab.id, tab.name);
      if (discardDrafts && this.drafts.size) await this._storeDrafts(new Map());
      this.meta = meta;
      // A refresh may reveal a collaborator's inserted/deleted rows or columns.
      // History records use absolute coordinates from the previous snapshot.
      this.undos = [];
      this.redos = [];
      this.sheets.clear();
      this._applySavedDraft(targetId, loaded);
      this.sheets.set(targetId, loaded);
      this.activeSheetId = targetId;
      this.metadataUncertain = false;
      this._emitSync({ status: this.drafts.size ? 'draft' : 'synced', pending: this._pendingCount(), error: '', lastSyncedAt: Date.now(), metadataUncertain: false });
      return { info: await this.info(), sheet: loaded };
    } finally {
      this.structureBusy = false;
    }
  }

  async edit(id, changes) {
    if (changes?.some(change => change.format)) {
      return this._updateGrid(id, sheet => formatPlan(sheet, changes));
    }
    return this._applyEdit(id, changes, { recordUndo: true });
  }

  async editMany(batches) {
    let last = null;
    for (const batch of batches || []) {
      last = await this.edit(batch.sheetId || batch.id, batch.changes || []);
    }
    return last || this._statusPayload();
  }

  async _applyEdit(id, changes, { recordUndo }) {
    if (this.metadataUncertain) throw Error('Hãy tải lại Google Sheet trước khi sửa nội dung.');
    if (this.structureBusy) throw Error('Danh sách sheet đang được cập nhật. Hãy thử lại sau.');
    if (this._usesDrafts() && this.activeEdits) throw Error('Đang lưu bản nháp Google Sheet.');
    this.activeEdits++;
    try {
      return await this._applyEditInner(id, changes, { recordUndo });
    } finally {
      this.activeEdits--;
      this._trimSheets();
    }
  }

  async _applyEditInner(id, changes, { recordUndo }) {
    if (!changes?.length) return { ...this._statusPayload(), cells: {} };
    const sheet = await this.sheet(id);
    const tab = this._sheetMeta(id);
    if (this._usesDrafts()) return this._stageCellEdits(id, sheet, changes, recordUndo);
    const inflightSet = this.inFlight.get(id) || new Set();
    this.inFlight.set(id, inflightSet);

    const before = [];
    const after = [];
    const apiPayload = [];
    const optimisticCells = {};

    for (const ch of changes) {
      const key = addr(ch.r, ch.c);
      const prevCell = sheet.cells[key] ? structuredClone(sheet.cells[key]) : null;
      const incoming = String(ch.value ?? '');
      const isFormula = incoming.startsWith('=') && incoming.length > 1;
      before.push({ r: ch.r, c: ch.c, key, prevCell, value: cellValue(prevCell) });
      after.push({ r: ch.r, c: ch.c, key, value: incoming, isFormula });
      apiPayload.push({ r: ch.r, c: ch.c, value: encodeValueForApi(incoming, true) });

      optimisticCells[key] = applyCellValue(sheet, { ...ch, value: incoming });
      inflightSet.add(key);
      this._bumpCellEpoch(id, key);
    }

    this._emitSync({ status: 'syncing', pending: this._pendingCount(), error: '' });

    try {
      const updated = await this.api.gsheetUpdateCells(this.meta.spreadsheetId, tab.name, apiPayload);
      const writtenKeys = [];
      for (const item of after) {
        inflightSet.delete(item.key);
        writtenKeys.push(item.key);
        this._bumpCellEpoch(id, item.key);
        const srv = updated?.[item.key];
        if (srv) {
          const style = sheet.cells[item.key]?.style || {};
          const formula = srv.formula ?? item.isFormula;
          if (srv.raw === '' && srv.text === '' && !Object.keys(style).length && !sheet.cells[item.key]?.enteredFormat) {
            delete sheet.cells[item.key];
            optimisticCells[item.key] = null;
          } else {
            sheet.cells[item.key] = { ...sheet.cells[item.key], raw: srv.raw, text: srv.text, formula, style };
            optimisticCells[item.key] = sheet.cells[item.key];
          }
        }
      }
      this._supersedeFailed(id, writtenKeys);
      if (recordUndo) {
        this.undos.push({ sheetId: id, before, after });
        if (this.undos.length > MAX_UNDO) this.undos.shift();
        this.redos = [];
      }
      const pending = this._pendingCount();
      this._emitSync({
        status: this.failedQueue.length ? 'error' : pending > 0 ? 'syncing' : 'synced',
        pending,
        error: this.failedQueue.length ? this.syncState.error : '',
        lastSyncedAt: Date.now(),
      });
      return { ...this._statusPayload(), cells: optimisticCells };
    } catch (err) {
      for (const item of after) inflightSet.delete(item.key);
      if (isPermissionOrValidationError(err)) {
        for (const item of before) {
          if (item.prevCell) sheet.cells[item.key] = item.prevCell;
          else delete sheet.cells[item.key];
        }
        const pending = this._pendingCount();
        this._emitSync({
          status: this.failedQueue.length ? 'error' : 'synced',
          pending,
          error: String(err?.message || err),
        });
        throw err;
      }
      // Transient network / rate-limit error: keep optimistic edit and queue for retry.
      this.failedQueue.push({
        sheetId: id, sheetTitle: tab.name, changes: apiPayload,
        bases: new Map(before.map(({ key, value }) => [key, value])),
      });
      if (recordUndo) {
        this.undos.push({ sheetId: id, before, after });
        if (this.undos.length > MAX_UNDO) this.undos.shift();
        this.redos = [];
      }
      this._emitSync({
        status: 'error',
        pending: this._pendingCount(),
        error: String(err?.message || err),
      });
      return { ...this._statusPayload(), cells: optimisticCells };
    }
  }

  async _stageCellEdits(id, sheet, changes, recordUndo) {
    if (this.meta.readOnly || sheet.protected) throw Error('Google Sheet đang ở chế độ chỉ đọc.');
    const current = this.drafts.get(id);
    const grid = gridShape(sheet);
    if (current && !sameGridValue(current.grid, grid)) {
      throw Error('Hàng, cột hoặc vùng gộp của sheet đã thay đổi. Hãy kiểm tra bản nháp trước khi sửa tiếp.');
    }
    const staged = new Map(current?.changes);
    const before = [];
    const after = [];
    for (const { r, c, value } of changes) {
      if (!Number.isInteger(r) || !Number.isInteger(c) || r < 1 || c < 1 || r > grid.rows || c > grid.cols) {
        throw Error('Vị trí nằm ngoài lưới Google Sheet.');
      }
      const key = addr(r, c);
      const previous = staged.get(key);
      const oldValue = previous?.value ?? cellValue(sheet.cells[key]);
      const base = previous ? previous.base : oldValue;
      const incoming = String(value ?? '');
      before.push({ r, c, value: oldValue });
      after.push({ r, c, value: incoming });
      if (incoming === base) staged.delete(key);
      else staged.set(key, { r, c, value: incoming, base });
    }
    const next = new Map(this.drafts);
    if (staged.size) next.set(id, { grid, changes: staged });
    else next.delete(id);
    await this._storeDrafts(next);

    const cells = {};
    for (const change of after) {
      const key = addr(change.r, change.c);
      cells[key] = applyCellValue(sheet, change);
      this._bumpCellEpoch(id, key);
    }
    if (recordUndo) {
      this.undos.push({ sheetId: id, before, after });
      if (this.undos.length > MAX_UNDO) this.undos.shift();
      this.redos = [];
    }
    this._draftStatus();
    return { ...this._statusPayload(), cells };
  }

  async _flushDrafts() {
    this.structureBusy = true;
    this.structureVersion++;
    this._emitSync({ status: 'syncing', pending: this._pendingCount(), error: '' });
    const conflicts = [];
    try {
      const fresh = await this.api.gsheetOpen(this.url);
      const targets = [];
      // Check every sheet before the first write so an outdated layout cannot shift a draft.
      for (const [id, draft] of this.drafts) {
        const tab = fresh.sheets.find(sheet => sheet.id === id);
        if (!tab) throw Error('Không tìm thấy một sheet có bản nháp. Hãy kiểm tra các tab trên Google Sheet.');
        const remote = await this.api.gsheetReadSheet(fresh.spreadsheetId, tab.id, tab.name);
        if (!sameGridValue(draft.grid, gridShape(remote))) {
          throw Error('Hàng, cột hoặc vùng gộp của “' + tab.name + '” đã thay đổi. Bản nháp vẫn được lưu trên máy.');
        }
        const matching = new Map();
        const changes = [];
        for (const [address, change] of draft.changes) {
          const remoteCell = remote.cells[address] ?? null;
          const current = cellValue(remoteCell);
          if (current === change.value) {
            matching.set(address, remoteCell);
          } else if (current === change.base) {
            changes.push(change);
          } else {
            conflicts.push({ sheetId: id, sheetName: tab.name, address, base: change.base, local: change.value, remote: current, remoteCell });
          }
        }
        targets.push({ tab, matching, changes });
      }
      for (const { tab, matching, changes } of targets) {
        if (matching.size) await this._retireDraftCells(tab.id, matching);
        for (let start = 0; start < changes.length; start += DRAFT_BATCH_SIZE) {
          const batch = changes.slice(start, start + DRAFT_BATCH_SIZE).map(({ r, c, value }) => ({ r, c, value }));
          const response = await this.api.gsheetUpdateCells(fresh.spreadsheetId, tab.name, batch);
          const sheet = this.sheets.get(tab.id);
          const saved = new Map();
          for (const { r, c } of batch) {
            const key = addr(r, c);
            const local = sheet?.cells[key];
            const cell = response?.[key];
            saved.set(key, cell && (local || cell.raw || cell.text) ? { style: {}, ...local, ...cell } : local ?? null);
          }
          await this._retireDraftCells(tab.id, saved);
        }
      }
    } catch (error) {
      this._emitSync({ status: 'error', pending: this._pendingCount(), error: String(error?.message || error) });
      throw error;
    } finally {
      this.structureBusy = false;
    }
    if (conflicts.length) throw Error(this._reportDraftConflicts(conflicts));
    this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now() });
    return true;
  }

  async _retireDraftCells(id, cells) {
    const draft = this.drafts.get(id);
    const remaining = new Map(draft.changes);
    for (const key of cells.keys()) remaining.delete(key);
    const next = new Map(this.drafts);
    if (remaining.size) next.set(id, { ...draft, changes: remaining });
    else next.delete(id);
    await this._storeDrafts(next);

    const sheet = this.sheets.get(id);
    for (const [key, cell] of cells) {
      this._bumpCellEpoch(id, key);
      if (!sheet) continue;
      if (cell) sheet.cells[key] = cell;
      else delete sheet.cells[key];
    }
    if (sheet) this.onRemoteUpdate(id, Object.fromEntries(cells));
    this._emitSync({ pending: this._pendingCount() });
  }

  async resolveDraftConflict(conflict, keepDraft) {
    if (this.structureBusy || this.activeEdits) throw Error('Google Sheet đang được cập nhật.');
    const [current, ...remaining] = this.syncState.conflicts;
    if (!current || current !== conflict) throw Error('Thông tin xung đột đã thay đổi. Hãy đồng bộ lại Google Sheet.');
    const { sheetId, address, remote, remoteCell } = current;
    this.structureBusy = true;
    this.structureVersion++;
    try {
      if (keepDraft) {
        const draft = this.drafts.get(sheetId);
        const changes = new Map(draft.changes);
        changes.set(address, { ...changes.get(address), base: remote });
        await this._storeDrafts(new Map(this.drafts).set(sheetId, { ...draft, changes }));
      } else {
        await this._retireDraftCells(sheetId, new Map([[address, remoteCell]]));
      }
      // History for the resolved cell used a baseline from before the conflict.
      const otherCell = ({ r, c }) => addr(r, c) !== address;
      const trimHistory = entries => entries.map(entry => entry.sheetId !== sheetId || entry.grid
        ? entry
        : { ...entry, before: entry.before.filter(otherCell), after: entry.after.filter(otherCell) })
        .filter(entry => entry.after.length);
      this.undos = trimHistory(this.undos);
      this.redos = trimHistory(this.redos);
      if (remaining.length) this._reportDraftConflicts(remaining);
      else this._draftStatus();
    } finally {
      this.structureBusy = false;
    }
  }

  async retryFailed() {
    if (this.metadataUncertain) throw Error('Hãy tải lại Google Sheet trước khi đồng bộ.');
    if (this.structureBusy || this.activeEdits) throw Error('Google Sheet đang được cập nhật.');
    if (this.drafts.size) return this._flushDrafts();
    if (!this.failedQueue.length) {
      this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now() });
      return true;
    }
    this._emitSync({ status: 'syncing', pending: this._pendingCount(), error: '' });
    while (this.failedQueue.length) {
      const job = this.failedQueue[0];
      const inflightSet = this.inFlight.get(job.sheetId) || new Set();
      this.inFlight.set(job.sheetId, inflightSet);
      for (const ch of job.changes) inflightSet.add(addr(ch.r, ch.c));
      try {
        const updated = await this.api.gsheetUpdateCells(this.meta.spreadsheetId, job.sheetTitle, job.changes);
        const sheet = this.sheets.get(job.sheetId);
        const patch = {};
        for (const ch of job.changes) {
          const key = addr(ch.r, ch.c);
          inflightSet.delete(key);
          this._bumpCellEpoch(job.sheetId, key);
          const srv = updated?.[key];
          if (sheet && srv) {
            const style = sheet.cells[key]?.style || {};
            sheet.cells[key] = { ...sheet.cells[key], raw: srv.raw, text: srv.text, formula: !!srv.formula, style };
            patch[key] = sheet.cells[key];
          }
        }
        this.failedQueue.shift();
        if (Object.keys(patch).length) this.onRemoteUpdate(job.sheetId, patch);
      } catch (err) {
        for (const ch of job.changes) inflightSet.delete(addr(ch.r, ch.c));
        if (isPermissionOrValidationError(err)) {
          this.failedQueue.shift();
          this._trimSheets();
        }
        this._emitSync({
          status: this.failedQueue.length ? 'error' : 'synced',
          pending: this._pendingCount(),
          error: String(err?.message || err),
        });
        throw err;
      }
    }
    this._trimSheets();
    this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now() });
    return true;
  }

  async pollNow() {
    if (this.closed || this.polling || this.structureBusy || this.metadataUncertain || !this.meta || !this.activeSheetId || (this._usesDrafts() && this.activeEdits)) return false;
    const pollSheetId = this.activeSheetId;
    const sheet = this.sheets.get(pollSheetId);
    if (!sheet) return false;
    const tab = this._sheetMeta(pollSheetId);
    const pollStartEpoch = this.writeEpoch;
    const structureVersion = this.structureVersion;
    this.polling = true;
    this.pollSheetId = pollSheetId;
    try {
      const remote = await this.api.gsheetReadSheet(this.meta.spreadsheetId, tab.id, tab.name);
      if (this.closed || structureVersion !== this.structureVersion || pollSheetId !== this.activeSheetId || sheet !== this.sheets.get(pollSheetId) || (this._usesDrafts() && this.activeEdits)) return false;
      const inflightSet = this.inFlight.get(pollSheetId);
      const draftChanges = this.drafts.get(pollSheetId)?.changes;
      const failedKeys = new Set();
      for (const job of this.failedQueue) {
        if (job.sheetId === pollSheetId) {
          for (const ch of job.changes) failedKeys.add(addr(ch.r, ch.c));
        }
      }
      const editing = this.getEditingCell?.();
      const editingAddr = editing && editing.sheetId === pollSheetId ? editing.address : null;

      const structureChanged =
        (sheet.gridRows ?? sheet.maxRow) !== (remote.gridRows ?? remote.maxRow) ||
        (sheet.gridCols ?? sheet.maxCol) !== (remote.gridCols ?? remote.maxCol) ||
        !sameGridValue(sheet.merges, remote.merges);
      // A moved grid cannot be overlaid with a draft or queued write at its old coordinates.
      // Let that edit finish before installing the new geometry and cancelling old history.
      if (structureChanged && (editingAddr || inflightSet?.size || draftChanges?.size || failedKeys.size || this.writeEpoch !== pollStartEpoch)) return false;

      const patch = {};
      const { cells, ...metadata } = remote;
      const localCells = sheet.cells;
      const isEditing = key => key === editingAddr || inflightSet?.has(key) || draftChanges?.has(key) || failedKeys.has(key) || this.cellsWrittenDuringPoll.has(key);
      let cellsChanged = false;
      for (const key in localCells) {
        if (Object.hasOwn(cells, key) || isEditing(key)) continue;
        delete localCells[key];
        patch[key] = null;
        cellsChanged = true;
      }
      for (const key in cells) {
        if (sameCell(localCells[key], cells[key]) || isEditing(key)) continue;
        localCells[key] = cells[key];
        patch[key] = cells[key];
        cellsChanged = true;
      }

      const changed = cellsChanged || Object.entries(metadata).some(([key, value]) => !sameGridValue(sheet[key], value));
      if (changed) {
        if (structureChanged) {
          this.undos = [];
          this.redos = [];
        }
        // Pending value writes hold the existing cells map. Reuse it while giving the
        // view a new snapshot so it can compare row/column geometry with the previous one.
        const updated = { ...metadata, cells: sheet.cells };
        this.sheets.set(pollSheetId, updated);
        tab.color = updated.color;
        this.onRemoteUpdate(pollSheetId, patch, updated, this._statusPayload());
      }
      if (!this._pendingCount()) {
        const lastSyncedAt = Date.now();
        if (this.syncState.status === 'synced' && !this.syncState.pending && !this.syncState.error) {
          this.syncState = { ...this.syncState, lastSyncedAt };
        } else {
          this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt });
        }
      }
      return changed;
    } catch (err) {
      if (!this.closed && structureVersion === this.structureVersion && pollSheetId === this.activeSheetId) {
        this._emitSync({
          status: 'error',
          pending: this._pendingCount(),
          error: String(err?.message || err),
        });
      }
      return false;
    } finally {
      this.polling = false;
      this.pollSheetId = null;
      this.cellsWrittenDuringPoll.clear();
    }
  }

  undo() {
    return this._replayHistory(false);
  }

  redo() {
    return this._replayHistory(true);
  }

  async _replayHistory(redo) {
    if (this.metadataUncertain) throw Error('Hãy tải lại Google Sheet trước khi thao tác.');
    if (this.structureBusy || this.activeEdits) throw Error('Google Sheet đang được cập nhật.');
    const source = redo ? this.redos : this.undos;
    const destination = redo ? this.undos : this.redos;
    const entry = source[source.length - 1];
    if (!entry) return this._statusPayload();
    const changes = redo ? entry.after : entry.before;
    if (entry.grid) {
      await this._updateGrid(entry.sheetId, () => ({ operations: changes }), { replay: true });
    } else {
      await this._applyEdit(entry.sheetId, changes.map(({ r, c, value }) => ({ r, c, value })), { recordUndo: false });
    }
    source.pop();
    destination.push(entry);
    return this._statusPayload();
  }

  rows(id, options) {
    return this._updateGrid(id, sheet => dimensionPlan(sheet, 'rows', options), { structural: true });
  }

  cols(id, options) {
    return this._updateGrid(id, sheet => dimensionPlan(sheet, 'cols', options), { structural: true });
  }

  merge(id, range, mode = 'merge') {
    return this._updateGrid(id, sheet => mergePlan(sheet, range, mode), { structural: true });
  }

  layout(id, options) {
    return this._updateGrid(id, sheet => layoutPlan(sheet, options));
  }

  async _updateGrid(id, plan, { structural = false, replay = false } = {}) {
    if (this.metadataUncertain) throw Error('Hãy tải lại Google Sheet trước khi thao tác.');
    if (this.structureBusy) throw Error('Google Sheet đang được cập nhật.');
    if (this.activeEdits || this._realtimePendingCount() || (structural && this.drafts.size)) throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi thao tác.');
    const tab = this._sheetMeta(id);
    const bookId = this.meta.spreadsheetId;
    this.structureBusy = true;
    this.structureVersion++;
    try {
      const sheet = this.sheets.get(id) ?? await this.api.gsheetReadSheet(bookId, id, tab.name);
      if (this.meta.readOnly || sheet.protected) throw Error('Google Sheet đang ở chế độ chỉ đọc.');
      const { operations, inverse } = plan(sheet);
      if (!operations.length) return this._statusPayload();
      this._emitSync({ status: 'syncing', pending: 1 + this._pendingCount(), error: '' });
      try {
        await this.api.gsheetGridUpdate(bookId, id, operations);
      } catch (err) {
        if (!String(err?.message || err).startsWith('OUTCOME_UNKNOWN:')) throw err;
        this.metadataUncertain = true;
        throw Error('Chưa xác định Google đã áp dụng thao tác chưa. Hãy tải lại Google Sheet để kiểm tra trước khi thử lại.');
      }
      if (structural) {
        // Formulas on other tabs can move with a row or column, and undo keys are absolute.
        this.sheets.clear();
      }
      if (!replay) {
        this.redos = [];
        if (inverse) {
          this.undos.push({ sheetId: id, grid: true, before: inverse, after: operations });
          if (this.undos.length > MAX_UNDO) this.undos.shift();
        } else {
          this.undos = [];
        }
      }
      try {
        const updated = await this.api.gsheetReadSheet(bookId, id, tab.name);
        this._applySavedDraft(id, updated);
        this.sheets.set(id, updated);
      } catch (err) {
        this.metadataUncertain = true;
        throw Error('Google đã áp dụng thao tác. Hãy tải lại Google Sheet để xem dữ liệu mới. ' + String(err?.message || err));
      }
      this._emitSync({ status: this.drafts.size ? 'draft' : 'synced', pending: this._pendingCount(), error: '', lastSyncedAt: Date.now() });
      return this._statusPayload();
    } catch (err) {
      this._emitSync({ status: 'error', pending: this._pendingCount(), error: String(err?.message || err), metadataUncertain: this.metadataUncertain });
      throw err;
    } finally {
      this.structureVersion++;
      this.structureBusy = false;
      this._trimSheets(id);
    }
  }

  async sheetAction(id, action, value) {
    if (!this.meta) throw Error('Chưa mở Google Sheet.');
    if (this.metadataUncertain) throw Error('Hãy tải lại Google Sheet trước khi thao tác sheet.');
    if (this.structureBusy) throw Error('Danh sách sheet đang được cập nhật.');
    if (this.activeEdits || this._pendingCount()) throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi thao tác sheet.');
    const tab = this._sheetMeta(id);
    const oldTabs = this.meta.sheets.map(s => ({ ...s }));
    const oldIndex = oldTabs.findIndex(s => s.id === id);
    if (!['rename', 'clone', 'move', 'color', 'delete'].includes(action)) throw Error('Thao tác sheet không hợp lệ.');
    if (action === 'move' && (!Number.isInteger(value) || value < 0 || value >= oldTabs.length)) throw Error('Vị trí sheet không hợp lệ.');
    if (action === 'delete' && oldTabs.length < 2) throw Error('Phải giữ lại ít nhất một sheet hiển thị.');
    if (['rename', 'clone'].includes(action)) {
      value = String(value ?? '').trim();
      if (!value || oldTabs.some(s => (action === 'clone' || s.id !== id) && s.name.toLowerCase() === value.toLowerCase())) throw Error('Tên sheet không hợp lệ hoặc đã tồn tại.');
    }
    if (action === 'color' && value && !/^#[0-9a-f]{6}$/i.test(value)) throw Error('Màu tab không hợp lệ.');
    if ((action === 'rename' && value === tab.name) || (action === 'move' && value === oldIndex)) return this._statusPayload();

    this.structureBusy = true;
    this.structureVersion++;
    this._emitSync({ status: 'syncing', pending: 1, error: '' });
    try {
      let result;
      try {
        result = await this.api.gsheetSheetAction(this.meta.spreadsheetId, id, action, value ?? null, action === 'move' ? oldTabs[value].id : null);
      } catch (err) {
        if (isPermissionOrValidationError(err)) throw err;
        this.metadataUncertain = true;
        throw Error('Không xác định được kết quả thao tác sheet: ' + String(err?.message || err) + '. Hãy tải lại Google Sheet để kiểm tra trước khi thử lại.');
      }
      const tabs = oldTabs.map(s => ({ ...s }));
      const affected = tabs[oldIndex];
      if (action === 'rename') affected.name = value;
      if (action === 'color') affected.color = value || '';
      if (action === 'move') tabs.splice(value, 0, tabs.splice(oldIndex, 1)[0]);
      if (action === 'delete') tabs.splice(oldIndex, 1);
      if (action === 'clone') {
        if (!result?.newSheetId) {
          this.metadataUncertain = true;
          throw Error('Đã gửi yêu cầu nhân bản nhưng không nhận được mã sheet mới. Hãy tải lại để kiểm tra.');
        }
        tabs.splice(oldIndex + 1, 0, { ...affected, id: String(result.newSheetId), name: value });
      }
      this.meta = { ...this.meta, sheets: tabs };
      if (action === 'clone') this.activeSheetId = String(result.newSheetId);
      else if (action === 'delete' && this.activeSheetId === id) this.activeSheetId = tabs[Math.min(oldIndex, tabs.length - 1)].id;

      // Structural changes can update formula references on other sheets. Reload their cells on demand.
      if (action === 'rename' || action === 'delete') {
        this.sheets.clear();
        this.undos = [];
        this.redos = [];
      } else if (action === 'color' && this.sheets.has(id)) {
        this.sheets.get(id).color = value || '';
      }
      if (action === 'delete') {
        this.inFlight.delete(id);
      }
      let warning = '';
      try {
        const fresh = await this.api.gsheetOpen(this.url);
        if (!fresh.sheets.some(s => s.id === this.activeSheetId)) throw Error('Thiếu sheet vừa cập nhật.');
        this.meta = fresh;
      } catch (_) {
        warning = 'Đã thực hiện thao tác; không tải lại được danh sách sheet. Hãy tải lại để kiểm tra.';
        this.metadataUncertain = true;
      }
      this._emitSync({ status: warning ? 'error' : 'synced', pending: 0, error: warning, lastSyncedAt: Date.now(), metadataUncertain: this.metadataUncertain });
      return this._statusPayload();
    } catch (err) {
      this._emitSync({ status: 'error', pending: 0, error: String(err?.message || err), metadataUncertain: this.metadataUncertain });
      throw err;
    } finally {
      this.structureBusy = false;
    }
  }

  async markSaved() {
    return this._statusPayload();
  }

  async exportBytes() {
    throw Error('Chế độ Google Sheet tự động đồng bộ trực tiếp, không xuất file cục bộ.');
  }

  close() {
    this.closed = true;
    this._stopPolling();
    this.sheets.clear();
    this.cellsWrittenDuringPoll.clear();
  }
}
