import { addr, position } from './grid-model.js';

const UNSUPPORTED_MSG = 'Chế độ Google Sheet chỉ hỗ trợ sửa nội dung ô, không hỗ trợ thao tác định dạng hoặc cấu trúc bảng.';
const MAX_UNDO = 100;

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
    this.timer = null;
    this.syncState = { status: 'synced', pending: 0, error: '', lastSyncedAt: 0 };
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
    this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now() });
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
      structLocked: true,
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
    const tab = this._sheetMeta(id);
    const loaded = await this.api.gsheetReadSheet(this.meta.spreadsheetId, tab.id, tab.name);
    this.sheets.set(id, loaded);
    return loaded;
  }

  async reload() {
    if (!this.url) throw Error('Chưa mở Google Sheet để tải lại.');
    const prevId = this.activeSheetId;
    this.meta = await this.api.gsheetOpen(this.url);
    this.sheets.clear();
    const targetId = this.meta.sheets.some(s => s.id === prevId) ? prevId : this.meta.active;
    this.activeSheetId = targetId;
    const loaded = await this.sheet(targetId);
    this._emitSync({ status: this.failedQueue.length ? 'error' : 'synced', pending: this._pendingCount(), error: '', lastSyncedAt: Date.now() });
    return { info: await this.info(), sheet: loaded };
  }

  async edit(id, changes) {
    return this._applyEdit(id, changes, { recordUndo: true });
  }

  async editMany(batches) {
    let last = null;
    for (const batch of batches || []) {
      last = await this._applyEdit(batch.sheetId || batch.id, batch.changes || [], { recordUndo: true });
    }
    return last || this._statusPayload();
  }

  async _applyEdit(id, changes, { recordUndo }) {
    if (!changes?.length) return { ...this._statusPayload(), cells: {} };
    if (changes.some(ch => ch.format && ch.value === undefined)) {
      throw Error(UNSUPPORTED_MSG);
    }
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
        if (prevCell?.style && Object.keys(prevCell.style).length) {
          sheet.cells[key] = { raw: '', text: '', formula: false, style: prevCell.style };
          optimisticCells[key] = sheet.cells[key];
        } else {
          delete sheet.cells[key];
          optimisticCells[key] = null;
        }
      } else {
        sheet.cells[key] = {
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
          if (srv.raw === '' && srv.text === '' && !Object.keys(style).length) {
            delete sheet.cells[item.key];
            optimisticCells[item.key] = null;
          } else {
            sheet.cells[item.key] = { raw: srv.raw, text: srv.text, formula, style };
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
            sheet.cells[key] = { raw: srv.raw, text: srv.text, formula: !!srv.formula, style };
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
    if (this.closed || this.polling || !this.meta || !this.activeSheetId) return false;
    const pollSheetId = this.activeSheetId;
    const sheet = this.sheets.get(pollSheetId);
    if (!sheet) return false;
    const tab = this._sheetMeta(pollSheetId);
    const pollStartEpoch = this.writeEpoch;
    this.polling = true;
    try {
      const remote = await this.api.gsheetPollSheet(this.meta.spreadsheetId, tab.name);
      if (this.closed || pollSheetId !== this.activeSheetId) return false;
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

      const patch = {};
      const allKeys = new Set([...Object.keys(sheet.cells), ...Object.keys(remote || {})]);
      for (const key of allKeys) {
        if (inflightSet.has(key) || failedKeys.has(key) || key === editingAddr) continue;
        if (cellEpochs && (cellEpochs.get(key) || 0) > pollStartEpoch) continue;
        const localCell = sheet.cells[key];
        const remoteCell = remote?.[key];
        if (!remoteCell) {
          if (localCell && (localCell.raw !== '' || localCell.text !== '')) {
            if (localCell.style && Object.keys(localCell.style).length) {
              sheet.cells[key] = { raw: '', text: '', formula: false, style: localCell.style };
              patch[key] = sheet.cells[key];
            } else {
              delete sheet.cells[key];
              patch[key] = null;
            }
          }
        } else if (
          !localCell ||
          localCell.raw !== remoteCell.raw ||
          localCell.text !== remoteCell.text ||
          !!localCell.formula !== !!remoteCell.formula
        ) {
          const p = position(key);
          if (p) {
            sheet.maxRow = Math.max(sheet.maxRow, p.r);
            sheet.maxCol = Math.max(sheet.maxCol, p.c);
          }
          sheet.cells[key] = {
            raw: remoteCell.raw,
            text: remoteCell.text,
            formula: !!remoteCell.formula,
            style: localCell?.style || {},
          };
          patch[key] = sheet.cells[key];
        }
      }

      if (Object.keys(patch).length) {
        this.onRemoteUpdate(pollSheetId, patch);
      }
      if (!this.failedQueue.length && !inflightSet.size) {
        this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now() });
      }
      return Object.keys(patch).length > 0;
    } catch (err) {
      if (!this.closed) {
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

  async undo() {
    const entry = this.undos.pop();
    if (!entry) return this._statusPayload();
    await this._applyEdit(
      entry.sheetId,
      entry.before.map(b => ({ r: b.r, c: b.c, value: b.value })),
      { recordUndo: false }
    );
    this.redos.push(entry);
    return this._statusPayload();
  }

  async redo() {
    const entry = this.redos.pop();
    if (!entry) return this._statusPayload();
    await this._applyEdit(
      entry.sheetId,
      entry.after.map(a => ({ r: a.r, c: a.c, value: a.value })),
      { recordUndo: false }
    );
    this.undos.push(entry);
    return this._statusPayload();
  }

  async rows() {
    throw Error(UNSUPPORTED_MSG);
  }

  async layout() {
    throw Error(UNSUPPORTED_MSG);
  }

  async sheetAction() {
    throw Error(UNSUPPORTED_MSG);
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
