import { addr } from './grid-model.js';
import { dimensionPlan, formatPlan, layoutPlan, mergePlan } from './gsheet-grid.js';

const MAX_UNDO = 100;

// Rust serializes several grid maps in arbitrary key order.
function sameGridValue(a, b) {
  if (a === b) return true;
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
  if (Array.isArray(a) !== Array.isArray(b)) return false;
  const keys = Object.keys(a);
  return keys.length === Object.keys(b).length && keys.every(key => Object.hasOwn(b, key) && sameGridValue(a[key], b[key]));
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

export class GoogleSheetClient {
  constructor(api, options = {}) {
    this.api = api;
    this.pollMs = options.pollMs ?? 4000;
    this.onSyncState = options.onSyncState || (() => {});
    this.onRemoteUpdate = options.onRemoteUpdate || (() => {});
    this.getEditingCell = options.getEditingCell || (() => null);
    this.isDocumentHidden = options.isDocumentHidden || (() => typeof document !== 'undefined' && document.hidden);

    this.liveSync = true;
    this.url = '';
    this.meta = null;
    this.activeSheetId = '';
    this.sheets = new Map();
    this.inFlight = new Map();
    this.writeEpoch = 0;
    this.cellWriteEpoch = new Map();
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
    this.syncState = { status: 'synced', pending: 0, error: '', lastSyncedAt: 0, metadataUncertain: false };
  }

  _emitSync(patch = {}) {
    this.syncState = { ...this.syncState, ...patch };
    this.onSyncState(this.syncState);
  }

  _pendingCount() {
    let count = this.failedQueue.reduce((sum, item) => sum + item.changes.length, 0);
    for (const set of this.inFlight.values()) count += set.size;
    return count;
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
    let map = this.cellWriteEpoch.get(sheetId);
    if (!map) {
      map = new Map();
      this.cellWriteEpoch.set(sheetId, map);
    }
    map.set(key, this.writeEpoch);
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
    this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now(), metadataUncertain: false });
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
    if (!this.activeSheetId) this.activeSheetId = id;
    if (this.sheets.has(id)) return this.sheets.get(id);
    if (this.structureBusy) throw Error('Google Sheet đang được cập nhật. Hãy thử lại.');
    const tab = this._sheetMeta(id);
    const version = this.structureVersion;
    const loaded = await this.api.gsheetReadSheet(this.meta.spreadsheetId, tab.id, tab.name);
    if (version !== this.structureVersion) {
      if (this.structureBusy) throw Error('Danh sách sheet đang được cập nhật. Hãy thử lại.');
      return this.sheet(id);
    }
    this.sheets.set(id, loaded);
    return loaded;
  }

  async reload() {
    if (!this.url) throw Error('Chưa mở Google Sheet để tải lại.');
    if (this.structureBusy || this.activeEdits || this._pendingCount()) throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi tải lại.');
    const prevId = this.activeSheetId;
    this.structureBusy = true;
    this.structureVersion++;
    try {
      const meta = await this.api.gsheetOpen(this.url);
      const targetId = meta.sheets.some(s => s.id === prevId) ? prevId : meta.active;
      const tab = meta.sheets.find(s => s.id === targetId);
      if (!tab) throw Error('Không tìm thấy sheet để tải lại.');
      const loaded = await this.api.gsheetReadSheet(meta.spreadsheetId, tab.id, tab.name);
      this.meta = meta;
      // A refresh may reveal a collaborator's inserted/deleted rows or columns.
      // History records use absolute coordinates from the previous snapshot.
      this.undos = [];
      this.redos = [];
      this.sheets.clear();
      this.sheets.set(targetId, loaded);
      this.activeSheetId = targetId;
      this.metadataUncertain = false;
      this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now(), metadataUncertain: false });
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
    this.activeEdits++;
    try {
      return await this._applyEditInner(id, changes, { recordUndo });
    } finally {
      this.activeEdits--;
    }
  }

  async _applyEditInner(id, changes, { recordUndo }) {
    if (!changes?.length) return { ...this._statusPayload(), cells: {} };
    const sheet = await this.sheet(id);
    const tab = this._sheetMeta(id);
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
      const cleanRaw = stripLeadingQuote(incoming);
      const prevApiValue = prevCell
        ? (!prevCell.formula && /^[=']/.test(prevCell.raw) ? "'" + prevCell.raw : prevCell.raw)
        : '';

      before.push({ r: ch.r, c: ch.c, key, prevCell, value: prevApiValue });
      after.push({ r: ch.r, c: ch.c, key, value: incoming, isFormula });
      apiPayload.push({ r: ch.r, c: ch.c, value: encodeValueForApi(incoming, true) });

      if (cleanRaw === '') {
        if (prevCell && (Object.keys(prevCell.style || {}).length || prevCell.enteredFormat)) {
          sheet.cells[key] = { ...prevCell, raw: '', text: '', formula: false };
          optimisticCells[key] = sheet.cells[key];
        } else {
          delete sheet.cells[key];
          optimisticCells[key] = null;
        }
      } else {
        sheet.cells[key] = {
          ...prevCell,
          raw: cleanRaw,
          text: cleanRaw,
          formula: isFormula,
          style: prevCell?.style || {},
        };
        optimisticCells[key] = sheet.cells[key];
      }
      sheet.maxRow = Math.max(sheet.maxRow, ch.r);
      sheet.maxCol = Math.max(sheet.maxCol, ch.c);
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
      this.failedQueue.push({ sheetId: id, sheetTitle: tab.name, changes: apiPayload });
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

  async retryFailed() {
    if (this.metadataUncertain) throw Error('Hãy tải lại Google Sheet trước khi đồng bộ.');
    if (this.structureBusy) throw Error('Danh sách sheet đang được cập nhật.');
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
        }
        this._emitSync({
          status: this.failedQueue.length ? 'error' : 'synced',
          pending: this._pendingCount(),
          error: String(err?.message || err),
        });
        throw err;
      }
    }
    this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now() });
    return true;
  }

  async pollNow() {
    if (this.closed || this.polling || this.structureBusy || this.metadataUncertain || !this.meta || !this.activeSheetId) return false;
    const pollSheetId = this.activeSheetId;
    const sheet = this.sheets.get(pollSheetId);
    if (!sheet) return false;
    const tab = this._sheetMeta(pollSheetId);
    const pollStartEpoch = this.writeEpoch;
    const structureVersion = this.structureVersion;
    this.polling = true;
    try {
      const remote = await this.api.gsheetReadSheet(this.meta.spreadsheetId, tab.id, tab.name);
      if (this.closed || structureVersion !== this.structureVersion || pollSheetId !== this.activeSheetId || sheet !== this.sheets.get(pollSheetId)) return false;
      const inflightSet = this.inFlight.get(pollSheetId) || new Set();
      const cellEpochs = this.cellWriteEpoch.get(pollSheetId);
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
      if (structureChanged && (editingAddr || inflightSet.size || failedKeys.size || this.writeEpoch !== pollStartEpoch)) return false;

      const patch = {};
      const { cells, ...metadata } = remote;
      const allKeys = new Set([...Object.keys(sheet.cells), ...Object.keys(cells)]);
      for (const key of allKeys) {
        if (inflightSet.has(key) || failedKeys.has(key) || key === editingAddr) continue;
        if (cellEpochs && (cellEpochs.get(key) || 0) > pollStartEpoch) continue;
        const next = cells[key];
        if (sameGridValue(sheet.cells[key], next)) continue;
        if (next) sheet.cells[key] = next;
        else delete sheet.cells[key];
        patch[key] = next ?? null;
      }

      const changed = Object.keys(patch).length > 0 || Object.entries(metadata).some(([key, value]) => !sameGridValue(sheet[key], value));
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
        this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now() });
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
    if (this.activeEdits || this._pendingCount()) throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi thao tác.');
    const tab = this._sheetMeta(id);
    const bookId = this.meta.spreadsheetId;
    this.structureBusy = true;
    this.structureVersion++;
    try {
      const sheet = this.sheets.get(id) ?? await this.api.gsheetReadSheet(bookId, id, tab.name);
      if (this.meta.readOnly || sheet.protected) throw Error('Google Sheet đang ở chế độ chỉ đọc.');
      const { operations, inverse } = plan(sheet);
      if (!operations.length) return this._statusPayload();
      this._emitSync({ status: 'syncing', pending: 1, error: '' });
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
        this.cellWriteEpoch.clear();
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
        this.sheets.set(id, updated);
      } catch (err) {
        this.metadataUncertain = true;
        throw Error('Google đã áp dụng thao tác. Hãy tải lại Google Sheet để xem dữ liệu mới. ' + String(err?.message || err));
      }
      this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now() });
      return this._statusPayload();
    } catch (err) {
      this._emitSync({ status: 'error', pending: 0, error: String(err?.message || err), metadataUncertain: this.metadataUncertain });
      throw err;
    } finally {
      this.structureVersion++;
      this.structureBusy = false;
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
        this.cellWriteEpoch.delete(id);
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
  }
}
