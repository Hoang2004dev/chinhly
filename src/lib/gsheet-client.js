import { addr } from './grid-model.js';
import { runCatalogBatch } from './catalog-batch.js';
import { planTabRestore, planTabSort } from './sheet-tab-sort.js';
import { createTabOrderBackups } from './tab-order-backups.js';
import {
  applyOptimisticGrid,
  canApplyOptimisticGrid,
  commentPlan,
  dimensionPlan,
  formatPlan,
  layoutPlan,
  mergePlan,
  notePlan,
} from './gsheet-grid.js';

const MAX_UNDO = 100;
const MAX_CACHED_SHEETS = 12;
const DRIVE_RETRY_MS = 30_000;
const READ_BURST = 4;
const MAX_READ_SLOWDOWN = 4;
const SLOWDOWN_RESET_MS = 120_000;

function sameTabOrder(actual, expected) {
  return Array.isArray(actual) && actual.length === expected.length &&
    expected.every((tab, i) => tab.id === actual[i]?.id && tab.name === actual[i].name);
}

// Rust serializes several grid maps in arbitrary key order.
function sameGridValue(a, b) {
  if (a === b) return true;
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
  if (Array.isArray(a)) {
    if (!Array.isArray(b) || a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) {
      if (!sameGridValue(a[i], b[i])) return false;
    }
    return true;
  }
  if (Array.isArray(b)) return false;
  let countA = 0;
  for (const key in a) {
    if (!Object.hasOwn(a, key)) continue;
    countA++;
    if (!Object.hasOwn(b, key) || !sameGridValue(a[key], b[key])) return false;
  }
  let countB = 0;
  for (const key in b) {
    if (Object.hasOwn(b, key)) countB++;
  }
  return countA === countB;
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

// Values are sent as USER_ENTERED: without the quote Google turns text such as "1-2" or "007" into a date or number.
function cellApiValue(cell) {
  if (!cell) return '';
  return !cell.formula && cell.raw && (cell.textValue || /^[=']/.test(cell.raw)) ? "'" + cell.raw : cell.raw;
}

export class GoogleSheetClient {
  constructor(api, options = {}) {
    this.api = api;
    this.pollMs = options.pollMs ?? 1200;
    this.fastPollMs = options.fastPollMs ?? Math.max(this.pollMs, 1800);
    this.idlePollMs = options.idlePollMs ?? Math.max(this.pollMs * 3, 4000);
    this.idleAfterMs = options.idleAfterMs ?? 60000;
    this.fullPollEvery = options.fullPollEvery ?? 8;
    this.tabPollEvery = options.tabPollEvery ?? 3;
    this.fastFallbackEvery = options.fastFallbackEvery ?? 2;
    this.writeDebounceMs = options.writeDebounceMs ?? 0;
    // Google allows 60 Sheets reads per minute per account, and every machine sharing a service
    // account draws from the same 60. Background reads therefore spend a small budget: isolated
    // changes sync at once, sustained editing settles at one read per readRefillMs. 0 = no limit.
    this.readRefillMs = options.readRefillMs ?? 0;
    this.tabCheckGapMs = options.tabCheckGapMs ?? 0;
    this.prefetchTabs = options.prefetchTabs ?? false;
    this.prefetchDelayMs = options.prefetchDelayMs ?? 600;
    this.now = options.now || (() => Date.now());
    this.onSyncState = options.onSyncState || (() => {});
    this.onRemoteUpdate = options.onRemoteUpdate || (() => {});
    this.getEditingCell = options.getEditingCell || (() => null);
    this.isDocumentHidden = options.isDocumentHidden || (() => typeof document !== 'undefined' && document.hidden);
    this.tabOrderBackups = options.tabOrderBackups || createTabOrderBackups();
    this.shouldDeferPoll = options.shouldDeferPoll || (() => false);
    this._pollFailures = 0;
    this._backoffUntil = 0;
    this._readTokens = READ_BURST;
    this._readTokensAt = this.now();
    this._readSlowdown = 1;
    this._rateLimitedAt = 0;
    this._tabsDue = false;
    this._tabsCheckedAt = -Infinity;
    this._fullRefreshDue = false;
    this._recoverAttempt = 0;
    this._nextRecoverAt = 0;
    this._retryAttempt = 0;
    this._nextRetryAt = 0;
    this._retryPromise = null;

    this.liveSync = true;
    this.url = '';
    this.meta = null;
    this.activeSheetId = '';
    this.sheets = new Map();
    this._sheetRevisions = new Map();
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
    this._pollTick = 0;
    this._revisionSkipCount = 0;
    this._scheduledDelay = 0;
    this._driveAvailable = typeof this.api.gsheetCheckRevision === 'function';
    this._driveRetryAt = 0;
    this.lastRevision = null;
    this.lastActivityAt = this.now();
    this._writeBuffers = new Map();
    this._writeTimer = null;
    this._flushChain = Promise.resolve();
    this._gridChain = Promise.resolve();
    this._gridInFlightCount = 0;
    this._prefetchTimer = null;
    this._prefetching = false;
    this.syncState = { status: 'synced', pending: 0, error: '', lastSyncedAt: 0, metadataUncertain: false };
  }

  _emitSync(patch = {}) {
    const prev = this.syncState;
    const next = { ...prev, ...patch };
    const uiChanged =
      prev.status !== next.status ||
      prev.pending !== next.pending ||
      prev.error !== next.error ||
      prev.metadataUncertain !== next.metadataUncertain ||
      prev.lastSyncedAt === 0;
    this.syncState = next;
    if (uiChanged) {
      this.onSyncState(this.syncState);
    }
  }

  _pendingCount() {
    let count = this.failedQueue.reduce((sum, item) => sum + item.changes.length, 0);
    for (const set of this.inFlight.values()) count += set.size;
    for (const buf of this._writeBuffers.values()) count += buf.size;
    count += this._gridInFlightCount;
    return count;
  }

  _hasActiveBackgroundWrites() {
    if (this._writeBuffers.size > 0 || this._gridInFlightCount > 0) return true;
    for (const set of this.inFlight.values()) {
      if (set.size > 0) return true;
    }
    return false;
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
      const changed = this.activeSheetId !== id;
      this.activeSheetId = id;
      if (changed) {
        if (this.sheets.has(id) && (this.lastRevision !== null ? this._sheetRevisions.get(id) !== this.lastRevision : !this._driveAvailable)) {
          this._fullRefreshDue = true;
        }
        this.notifyActivity();
        this._schedulePrefetch();
      }
    }
  }

  getSyncState() {
    return { ...this.syncState };
  }

  _isIdle() {
    return this.now() - this.lastActivityAt >= this.idleAfterMs;
  }

  _nextPollDelay() {
    if (this.pollMs <= 0) return 0;
    const base = this._baseDelay();
    // Jitter keeps machines that hit the shared limit together from retrying together.
    return this.now() < this._backoffUntil ? Math.max(base, 10000 + Math.random() * 5000) : base;
  }

  _refillReads() {
    const now = this.now();
    if (this._readSlowdown > 1 && now - this._rateLimitedAt >= SLOWDOWN_RESET_MS) this._readSlowdown = 1;
    const gained = (now - this._readTokensAt) / (this.readRefillMs * this._readSlowdown);
    this._readTokens = Math.min(READ_BURST, this._readTokens + Math.max(0, gained));
    this._readTokensAt = now;
  }

  _canReadInBackground() {
    if (this.readRefillMs <= 0) return true;
    this._refillReads();
    return this._readTokens >= 1;
  }

  _spendRead() {
    if (this.readRefillMs <= 0) return;
    this._refillReads();
    this._readTokens = Math.max(0, this._readTokens - 1);
  }

  _noteWriteRateLimit() {
    this._refillReads();
    const now = this.now();
    this._backoffUntil = Math.max(this._backoffUntil, now + 30000);
    this._rateLimitedAt = now;
    this._readSlowdown = Math.min(MAX_READ_SLOWDOWN, this._readSlowdown * 2);
  }

  // Transient poll failures stay silent until they repeat; rate limits slow polling down.
  _notePollFailure(err) {
    this._pollFailures += 1;
    if (String(err?.message || err).startsWith('RATE_LIMIT')) {
      this._refillReads();
      this._backoffUntil = this.now() + 30000;
      this._rateLimitedAt = this.now();
      this._readSlowdown = Math.min(MAX_READ_SLOWDOWN, this._readSlowdown * 2);
    }
    return this._pollFailures >= 3 || isPermissionOrValidationError(err);
  }

  _notePollSuccess() {
    this._pollFailures = 0;
    if (this.syncState.status === 'error' && !this.failedQueue.length && !this.syncState.metadataUncertain) {
      this._emitSync({ status: 'synced', pending: this._pendingCount(), error: '', lastSyncedAt: Date.now() });
    }
  }

  // Re-send queued writes automatically with exponential backoff (2s, 4s ... 30s).
  async _autoRetryFailed() {
    if (this._retryPromise || this.activeEdits || !this.failedQueue.length || this.closed || this.structureBusy || this.metadataUncertain) return;
    if (this.now() < this._nextRetryAt) return;
    try {
      await this.retryFailed();
    } catch (_) {
      this._retryAttempt += 1;
      this._nextRetryAt = this.now() + Math.min(30000, 2000 * 2 ** Math.min(this._retryAttempt, 4));
    }
  }

  // Reload by itself after an unconfirmed operation instead of leaving the sheet locked until F5.
  async _autoRecover() {
    if (!this.metadataUncertain || this.closed || this.structureBusy || this.polling || this.activeEdits ||
        this._pendingCount() || this.shouldDeferPoll()) return;
    // Wait first: the unconfirmed request may still be running at Google.
    if (!this._nextRecoverAt) this._nextRecoverAt = this.now() + 3000;
    if (this.now() < this._nextRecoverAt) return;
    try {
      const { sheet } = await this.reload({ background: true });
      if (this.closed) return;
      this.onRemoteUpdate(this.activeSheetId, {}, sheet, this._statusPayload(), this.meta.sheets.map(s => ({ ...s })));
    } catch (_) {
      this._recoverAttempt += 1;
      this._nextRecoverAt = this.now() + Math.min(30000, 3000 * 2 ** Math.min(this._recoverAttempt, 4));
    }
  }

  _canProbeDrive() {
    return this._driveAvailable && this.now() >= this._driveRetryAt;
  }

  _baseDelay() {
    if (this.pollMs <= 0) return 0;
    if (this._isIdle()) return this.idlePollMs;
    if (!this._canProbeDrive() && typeof this.api.gsheetFastPoll === 'function') {
      return this.fastPollMs;
    }
    return this.pollMs;
  }

  notifyActivity() {
    this.lastActivityAt = this.now();
    if (this.closed || this.pollMs <= 0 || !this.timer) return;
    const target = this._nextPollDelay();
    if (target < this._scheduledDelay) {
      this._schedulePolling();
    }
  }

  onWindowFocus() {
    this.lastActivityAt = this.now();
    if (this.closed || this.pollMs <= 0 || !this.meta || this.isDocumentHidden()) return Promise.resolve(false);
    this._stopPolling();
    this._nextRetryAt = 0;
    return this._autoRecover()
      .then(() => this._autoRetryFailed())
      .then(() => this.pollSmart({ bypassRevision: true }))
      .catch(() => false)
      .finally(() => {
        if (!this.closed) this._schedulePolling();
      });
  }

  _schedulePolling() {
    this._stopPolling();
    const delay = this._nextPollDelay();
    if (delay > 0 && !this.closed) {
      this._scheduledDelay = delay;
      this.timer = setTimeout(() => {
        this.timer = null;
        if (this.closed) return;
        const run = this.isDocumentHidden() ? Promise.resolve(false) : this._autoRecover().then(() => this._autoRetryFailed()).then(() => this.pollSmart()).catch(() => false);
        run.finally(() => {
          if (!this.closed && !this.timer) this._schedulePolling();
        });
      }, delay);
    }
  }

  _startPolling() {
    this._schedulePolling();
  }

  _stopPolling() {
    if (this.timer) {
      clearTimeout(this.timer);
      this.timer = null;
    }
    this._scheduledDelay = 0;
  }

  _clearTimers() {
    this._stopPolling();
    if (this._writeTimer) {
      clearTimeout(this._writeTimer);
      this._writeTimer = null;
    }
    if (this._prefetchTimer) {
      clearTimeout(this._prefetchTimer);
      this._prefetchTimer = null;
    }
  }

  _hasPendingForSheet(id) {
    if (this._writeBuffers.get(id)?.size) return true;
    if (this.inFlight.get(id)?.size) return true;
    return this.failedQueue.some(job => job.sheetId === id);
  }

  _cacheSheet(id, data, revision = undefined) {
    if (this.sheets.has(id)) {
      this.sheets.delete(id);
    }
    this.sheets.set(id, data);
    if (revision !== undefined) {
      if (revision === null) this._sheetRevisions.delete(id);
      else this._sheetRevisions.set(id, revision);
    }
    if (this.sheets.size > MAX_CACHED_SHEETS) {
      for (const key of this.sheets.keys()) {
        if (this.sheets.size <= MAX_CACHED_SHEETS) break;
        if (key === this.activeSheetId || key === id || this._hasPendingForSheet(key)) continue;
        this.sheets.delete(key);
        this._sheetRevisions.delete(key);
      }
    }
  }

  _schedulePrefetch() {
    if (!this.prefetchTabs || this.closed || !this.meta || this.meta.sheets.length < 2) return;
    if (this._prefetchTimer) clearTimeout(this._prefetchTimer);
    this._prefetchTimer = setTimeout(() => {
      this._prefetchTimer = null;
      this._runPrefetch().catch(() => {});
    }, this.prefetchDelayMs);
  }

  async _runPrefetch() {
    if (!this.prefetchTabs || this.closed || this._prefetching || this.structureBusy || this.polling ||
        this._hasActiveBackgroundWrites() || this.isDocumentHidden() || this.now() < this._backoffUntil ||
        !this._canReadInBackground()) {
      return;
    }
    const tabs = this.meta?.sheets || [];
    const idx = tabs.findIndex(s => s.id === this.activeSheetId);
    if (idx < 0) return;
    const candidates = [tabs[idx + 1], tabs[idx - 1]].filter(t => t && !this.sheets.has(t.id));
    if (!candidates.length) return;
    this._prefetching = true;
    const version = this.structureVersion;
    try {
      for (const tab of candidates) {
        if (this.closed || version !== this.structureVersion || this.structureBusy ||
            this._hasActiveBackgroundWrites() || this.isDocumentHidden() ||
            this.now() < this._backoffUntil || !this._canReadInBackground()) break;
        if (this.sheets.has(tab.id)) continue;
        const fetchedAtRev = this.lastRevision;
        this._spendRead();
        const loaded = await this.api.gsheetReadSheet(this.meta.spreadsheetId, tab.id, tab.name);
        if (!this.closed && version === this.structureVersion && !this.sheets.has(tab.id)) {
          this._cacheSheet(tab.id, loaded, fetchedAtRev);
        }
      }
    } catch (_) {
      // Prefetch is strictly best-effort and never surfaces errors.
    } finally {
      this._prefetching = false;
    }
  }

  _scheduleWriteFlush() {
    if (this._writeTimer) clearTimeout(this._writeTimer);
    this._writeTimer = setTimeout(() => {
      this._writeTimer = null;
      this._triggerFlush().catch(() => {});
    }, this.writeDebounceMs);
  }

  _triggerFlush() {
    this._flushChain = this._flushChain.then(() => this._flushWriteBuffers()).catch(() => {});
    return this._flushChain;
  }

  async flushWrites() {
    if (this._writeTimer) {
      clearTimeout(this._writeTimer);
      this._writeTimer = null;
    }
    if (this._writeBuffers.size > 0) {
      await this._triggerFlush();
    } else {
      await this._flushChain;
    }
    await this._gridChain;
  }

  async _flushWriteBuffers() {
    if (this.closed || !this._writeBuffers.size || !this.meta) return;
    const batches = [];
    for (const [sheetId, buf] of this._writeBuffers.entries()) {
      if (buf.size > 0) {
        batches.push([sheetId, [...buf.values()]]);
      }
    }
    this._writeBuffers.clear();

    for (const [sheetId, entries] of batches) {
      if (this.closed || !this.meta) return;
      const tab = this.meta.sheets?.find(s => s.id === sheetId);
      if (!tab) continue;
      const sheet = this.sheets.get(sheetId);
      const inflightSet = this.inFlight.get(sheetId) || new Set();
      this.inFlight.set(sheetId, inflightSet);
      const apiPayload = [];
      for (const item of entries) {
        inflightSet.add(item.key);
        apiPayload.push({ r: item.r, c: item.c, value: encodeValueForApi(item.value, true) });
      }
      this._emitSync({ status: 'syncing', pending: this._pendingCount(), error: '' });

      try {
        const updated = await this.api.gsheetUpdateCells(this.meta.spreadsheetId, tab.name, apiPayload);
        const writtenKeys = [];
        const serverPatch = {};
        const cellEpochs = this.cellWriteEpoch.get(sheetId);
        for (const item of entries) {
          inflightSet.delete(item.key);
          writtenKeys.push(item.key);
          const currentEpoch = cellEpochs?.get(item.key) || 0;
          if (currentEpoch !== item.epoch) continue;
          this._bumpCellEpoch(sheetId, item.key);
          const srv = updated?.[item.key];
          if (sheet && srv) {
            const existing = sheet.cells[item.key];
            const style = existing?.style || {};
            const formula = srv.formula ?? item.isFormula;
            if (
              srv.raw === ''
              && srv.text === ''
              && !Object.keys(style).length
              && !existing?.enteredFormat
              && !existing?.note
              && !existing?.comments?.length
            ) {
              if (existing !== undefined) {
                delete sheet.cells[item.key];
                serverPatch[item.key] = null;
              }
            } else if (!existing || existing.raw !== srv.raw || existing.text !== srv.text || !!existing.formula !== !!formula) {
              sheet.cells[item.key] = { ...existing, raw: srv.raw, text: srv.text, formula, style };
              serverPatch[item.key] = sheet.cells[item.key];
            }
          }
        }
        this._supersedeFailed(sheetId, writtenKeys);
        if (Object.keys(serverPatch).length > 0 && !this.closed) {
          this.onRemoteUpdate(sheetId, serverPatch, null, this._statusPayload());
        }
        const pending = this._pendingCount();
        this._emitSync({
          status: this.failedQueue.length ? 'error' : pending > 0 ? 'syncing' : 'synced',
          pending,
          error: this.failedQueue.length ? this.syncState.error : '',
          lastSyncedAt: Date.now(),
        });
      } catch (err) {
        for (const item of entries) inflightSet.delete(item.key);
        if (isPermissionOrValidationError(err)) {
          const revertPatch = {};
          const cellEpochs = this.cellWriteEpoch.get(sheetId);
          for (const item of entries) {
            if ((cellEpochs?.get(item.key) || 0) !== item.epoch) continue;
            if (sheet) {
              if (item.prevCell) {
                sheet.cells[item.key] = item.prevCell;
                revertPatch[item.key] = item.prevCell;
              } else {
                delete sheet.cells[item.key];
                revertPatch[item.key] = null;
              }
            }
          }
          if (Object.keys(revertPatch).length > 0 && !this.closed) {
            this.onRemoteUpdate(sheetId, revertPatch, null, this._statusPayload());
          }
          const pending = this._pendingCount();
          this._emitSync({
            status: 'error',
            pending,
            error: String(err?.message || err),
          });
        } else {
          if (String(err?.message || err).startsWith('RATE_LIMIT')) {
            this._noteWriteRateLimit();
          }
          this._supersedeFailed(sheetId, entries.map(item => item.key));
          this.failedQueue.push({ sheetId, sheetTitle: tab.name, changes: apiPayload });
          this._emitSync({
            status: 'error',
            pending: this._pendingCount(),
            error: String(err?.message || err),
          });
        }
      }
    }
  }

  async open(url) {
    this._clearTimers();
    this.url = String(url || '').trim();
    this.meta = await this.api.gsheetOpen(this.url);
    this.activeSheetId = this.meta.active;
    this.sheets.clear();
    this._sheetRevisions.clear();
    this.inFlight.clear();
    this._writeBuffers.clear();
    this.failedQueue = [];
    this.undos = [];
    this.redos = [];
    this.metadataUncertain = false;
    this._pollTick = 0;
    this._revisionSkipCount = 0;
    this._driveAvailable = typeof this.api.gsheetCheckRevision === 'function';
    this._driveRetryAt = 0;
    this.lastRevision = null;
    this.lastActivityAt = this.now();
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
    const fetchedAtRev = this.lastRevision;
    const rawLoaded = await this.api.gsheetReadSheet(this.meta.spreadsheetId, tab.id, tab.name);
    if (version !== this.structureVersion) {
      if (this.structureBusy) throw Error('Danh sách sheet đang được cập nhật. Hãy thử lại.');
      return this.sheet(id);
    }
    this._cacheSheet(id, rawLoaded, fetchedAtRev);
    if (id === this.activeSheetId) this._schedulePrefetch();
    return rawLoaded;
  }

  async reload({ background = false } = {}) {
    if (!this.url) throw Error('Chưa mở Google Sheet để tải lại.');
    if (this.writeDebounceMs > 0) await this.flushWrites();
    if (this.structureBusy || this.activeEdits || this._pendingCount()) throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi tải lại.');
    const prevId = this.activeSheetId;
    this.structureBusy = true;
    this.structureVersion++;
    try {
      const meta = await this.api.gsheetOpen(this.url);
      const targetId = meta.sheets.some(s => s.id === prevId) ? prevId : meta.active;
      // Never switch the user to another tab, or replace the grid under an open editor, on our own.
      if (background && targetId !== prevId) throw Error('Sheet đang mở không còn trên Google Sheet.');
      const tab = meta.sheets.find(s => s.id === targetId);
      if (!tab) throw Error('Không tìm thấy sheet để tải lại.');
      const loaded = await this.api.gsheetReadSheet(meta.spreadsheetId, tab.id, tab.name);
      if (background && (this.closed || this.activeSheetId !== prevId || this.shouldDeferPoll())) throw Error('Đang chỉnh sửa.');
      this.meta = meta;
      // A refresh may reveal a collaborator's inserted/deleted rows or columns.
      // History records use absolute coordinates from the previous snapshot.
      this.undos = [];
      this.redos = [];
      this.sheets.clear();
      this._sheetRevisions.clear();
      this.sheets.set(targetId, loaded);
      this.activeSheetId = targetId;
      this.metadataUncertain = false;
      this._fullRefreshDue = false;
      this._recoverAttempt = 0;
      this._nextRecoverAt = 0;
      this.lastRevision = null;
      this._revisionSkipCount = 0;
      if (!background) this.lastActivityAt = this.now();
      this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now(), metadataUncertain: false });
      return { info: await this.info(), sheet: loaded };
    } finally {
      this.structureBusy = false;
    }
  }

  // Chuẩn hóa nhiều tab (kể cả tab ẩn) theo thứ tự. Khi áp dụng: tạm dừng đồng bộ/nhập liệu,
  // mỗi tab một lần ghi nguyên tử, cuối cùng tải lại tab đang mở một lần duy nhất.
  async formatCatalogTabs(tabs, { apply = false, options = {}, onProgress, isCancelled, sleep } = {}) {
    if (!this.meta) throw Error('Chưa mở Google Sheet.');
    if (typeof this.api.gsheetFormatCatalog !== 'function') throw Error('Phiên bản này chưa hỗ trợ chuẩn hóa Google Sheet.');
    const spreadsheetId = this.meta.spreadsheetId;
    const call = tab => this.api.gsheetFormatCatalog(spreadsheetId, tab.id, tab.name, options, apply);
    const callMany = typeof this.api.gsheetFormatCatalogs === 'function'
      ? group => this.api.gsheetFormatCatalogs(spreadsheetId, group.map(({ id, name }) => ({ id, name })), options, apply)
      : null;
    const batch = { tabs, call, callMany, apply, onProgress, isCancelled };
    if (sleep) batch.sleep = sleep;
    if (!apply) return { results: await runCatalogBatch(batch) };
    if (this.writeDebounceMs > 0) await this.flushWrites();
    if (this.structureBusy || this.activeEdits || this._pendingCount()) throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi chuẩn hóa.');
    this.structureBusy = true;
    this.structureVersion++;
    let results = [];
    try {
      this._emitSync({ status: 'syncing', pending: 1, error: '' });
      results = await runCatalogBatch(batch);
      if (results.some(r => r.code === 'OUTCOME_UNKNOWN')) this.metadataUncertain = true;
      if (!results.some(r => r.status === 'ok' || r.code === 'OUTCOME_UNKNOWN')) {
        this._emitSync({ status: 'synced', pending: 0, error: '' });
        return { results };
      }
      this.undos = [];
      this.redos = [];
      this.sheets.clear();
      this.cellWriteEpoch.clear();
      const activeId = this.activeSheetId;
      try {
        const meta = await this.api.gsheetOpen(this.url);
        const targetId = meta.sheets.some(s => s.id === activeId) ? activeId : meta.active;
        const tab = meta.sheets.find(s => s.id === targetId);
        const loaded = await this.api.gsheetReadSheet(meta.spreadsheetId, tab.id, tab.name);
        this.meta = meta;
        this.activeSheetId = targetId;
        this._cacheSheet(targetId, loaded);
        this.lastRevision = null;
        if (!this.metadataUncertain) this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now(), metadataUncertain: false });
        else this._emitSync({ status: 'error', pending: 0, error: 'Hãy tải lại Google Sheet để kiểm tra tab cuối cùng.', metadataUncertain: true });
        return { results, info: await this.info(), sheet: loaded };
      } catch (err) {
        this.metadataUncertain = true;
        this._emitSync({ status: 'error', pending: 0, error: 'Đã chuẩn hóa nhưng chưa tải lại được dữ liệu. Hãy tải lại Google Sheet.', metadataUncertain: true });
        return { results };
      }
    } catch (err) {
      this._emitSync({ status: 'error', pending: 0, error: String(err?.message || err), metadataUncertain: this.metadataUncertain });
      throw err;
    } finally {
      this.structureVersion++;
      this.structureBusy = false;
    }
  }

  // Chuẩn hóa toàn bộ tab mục lục theo mẫu 01-01. apply=false chỉ trả về báo cáo kiểm tra.
  async formatCatalog(id, { apply = false, options = {} } = {}) {
    if (!this.meta) throw Error('Chưa mở Google Sheet.');
    if (typeof this.api.gsheetFormatCatalog !== 'function') throw Error('Phiên bản này chưa hỗ trợ chuẩn hóa Google Sheet.');
    const tab = this._sheetMeta(id);
    if (!apply) return this.api.gsheetFormatCatalog(this.meta.spreadsheetId, tab.id, tab.name, options, false);
    if (this.writeDebounceMs > 0) await this.flushWrites();
    if (this.structureBusy || this.activeEdits || this._pendingCount()) throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi chuẩn hóa sheet.');
    this.structureBusy = true;
    this.structureVersion++;
    try {
      this._emitSync({ status: 'syncing', pending: 1, error: '' });
      let report;
      try {
        report = await this.api.gsheetFormatCatalog(this.meta.spreadsheetId, tab.id, tab.name, options, true);
      } catch (err) {
        if (String(err?.message || err).startsWith('OUTCOME_UNKNOWN:')) this.metadataUncertain = true;
        throw err;
      }
      // Rows may have been deleted and the grid trimmed: absolute undo keys and cached tabs are stale.
      this.undos = [];
      this.redos = [];
      this.sheets.clear();
      this.cellWriteEpoch.clear();
      let loaded;
      try {
        const meta = await this.api.gsheetOpen(this.url);
        loaded = await this.api.gsheetReadSheet(meta.spreadsheetId, tab.id, tab.name);
        this.meta = meta;
      } catch (err) {
        this.metadataUncertain = true;
        throw Error('Google đã chuẩn hóa sheet. Hãy tải lại Google Sheet để xem dữ liệu mới. ' + String(err?.message || err));
      }
      this._cacheSheet(id, loaded);
      this.lastRevision = null;
      this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now(), metadataUncertain: false });
      return { report, info: await this.info(), sheet: loaded };
    } catch (err) {
      this._emitSync({ status: 'error', pending: 0, error: String(err?.message || err), metadataUncertain: this.metadataUncertain });
      throw err;
    } finally {
      this.structureVersion++;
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
    this.notifyActivity();
    if (this.writeDebounceMs > 0) {
      return this._applyEditOptimistic(id, changes, { recordUndo });
    }
    this.activeEdits++;
    try {
      // An older retry owns the queue and may still write the same cell on the server.
      // Let it settle before applying the newer value, even if it fails again.
      if (this._retryPromise) await this._retryPromise.catch(() => {});
      return await this._applyEditInner(id, changes, { recordUndo });
    } finally {
      this.activeEdits--;
    }
  }

  async _applyEditOptimistic(id, changes, { recordUndo }) {
    if (!changes?.length) return { ...this._statusPayload(), cells: {} };
    const sheet = await this.sheet(id);
    this._sheetMeta(id);
    let buf = this._writeBuffers.get(id);
    if (!buf) {
      buf = new Map();
      this._writeBuffers.set(id, buf);
    }

    const before = [];
    const after = [];
    const optimisticCells = {};

    for (const ch of changes) {
      const key = addr(ch.r, ch.c);
      const prevCell = sheet.cells[key] ? structuredClone(sheet.cells[key]) : null;
      const incoming = String(ch.value ?? '');
      const isFormula = incoming.startsWith('=') && incoming.length > 1;
      const cleanRaw = stripLeadingQuote(incoming);
      const prevApiValue = cellApiValue(prevCell);

      before.push({ r: ch.r, c: ch.c, key, prevCell, value: prevApiValue });
      after.push({ r: ch.r, c: ch.c, key, value: incoming, isFormula });

      if (cleanRaw === '') {
        if (prevCell && (Object.keys(prevCell.style || {}).length || prevCell.enteredFormat || prevCell.note || prevCell.comments?.length)) {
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
        if (incoming.startsWith("'")) sheet.cells[key].textValue = true;
        else delete sheet.cells[key].textValue;
        optimisticCells[key] = sheet.cells[key];
      }
      sheet.maxRow = Math.max(sheet.maxRow, ch.r);
      sheet.maxCol = Math.max(sheet.maxCol, ch.c);
      this._bumpCellEpoch(id, key);
      const existingQueued = buf.get(key);
      buf.set(key, {
        r: ch.r,
        c: ch.c,
        key,
        value: incoming,
        isFormula,
        prevCell: existingQueued ? existingQueued.prevCell : prevCell,
        epoch: this.writeEpoch,
      });
    }

    if (recordUndo) {
      this.undos.push({ sheetId: id, before, after });
      if (this.undos.length > MAX_UNDO) this.undos.shift();
      this.redos = [];
    }

    this._emitSync({ status: 'syncing', pending: this._pendingCount(), error: '' });
    this._scheduleWriteFlush();
    return { ...this._statusPayload(), cells: optimisticCells };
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
      const prevApiValue = cellApiValue(prevCell);

      before.push({ r: ch.r, c: ch.c, key, prevCell, value: prevApiValue });
      after.push({ r: ch.r, c: ch.c, key, value: incoming, isFormula });
      apiPayload.push({ r: ch.r, c: ch.c, value: encodeValueForApi(incoming, true) });

      if (cleanRaw === '') {
        if (prevCell && (Object.keys(prevCell.style || {}).length || prevCell.enteredFormat || prevCell.note || prevCell.comments?.length)) {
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
        if (incoming.startsWith("'")) sheet.cells[key].textValue = true;
        else delete sheet.cells[key].textValue;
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
          if (srv.raw === '' && srv.text === '' && !Object.keys(style).length && !sheet.cells[item.key]?.enteredFormat && !sheet.cells[item.key]?.note && !sheet.cells[item.key]?.comments?.length) {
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
          status: 'error',
          pending,
          error: String(err?.message || err),
        });
        throw err;
      }
      // Transient network / rate-limit error: keep optimistic edit and queue for retry.
      if (String(err?.message || err).startsWith('RATE_LIMIT')) {
        this._noteWriteRateLimit();
      }
      this._supersedeFailed(id, after.map(item => item.key));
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
    if (this._retryPromise) return this._retryPromise;
    if (this.metadataUncertain) throw Error('Hãy tải lại Google Sheet trước khi đồng bộ.');
    if (this.structureBusy || this.activeEdits) throw Error('Google Sheet đang được cập nhật.');
    if (this.writeDebounceMs > 0) await this.flushWrites();
    if (this.closed) return false;
    if (this.metadataUncertain) throw Error('Hãy tải lại Google Sheet trước khi đồng bộ.');
    if (this.structureBusy || this.activeEdits) throw Error('Google Sheet đang được cập nhật.');
    // Manual save and the timer must never both consume the head of failedQueue.
    if (this._retryPromise) return this._retryPromise;
    if (!this.failedQueue.length) return true;
    // Share the flush chain: a newer edit of the same cell must reach Google after the old value.
    const run = this._flushChain.then(() => this._drainFailed());
    this._flushChain = run.catch(() => {});
    this._retryPromise = run.finally(() => { this._retryPromise = null; });
    return this._retryPromise;
  }

  async _drainFailed() {
    this._emitSync({ status: 'syncing', pending: this._pendingCount(), error: '' });
    while (this.failedQueue.length) {
      const job = this.failedQueue[0];
      const currentTitle = this.meta?.sheets?.find(s => s.id === job.sheetId)?.name || job.sheetTitle;
      const inflightSet = this.inFlight.get(job.sheetId) || new Set();
      this.inFlight.set(job.sheetId, inflightSet);
      for (const ch of job.changes) inflightSet.add(addr(ch.r, ch.c));
      try {
        const updated = await this.api.gsheetUpdateCells(this.meta.spreadsheetId, currentTitle, job.changes);
        const sheet = this.sheets.get(job.sheetId);
        const patch = {};
        for (const ch of job.changes) {
          const key = addr(ch.r, ch.c);
          inflightSet.delete(key);
          // Edited again while the retry was running: keep the newer value.
          if (this._writeBuffers.get(job.sheetId)?.has(key)) continue;
          this._bumpCellEpoch(job.sheetId, key);
          const srv = updated?.[key];
          if (sheet && srv) {
            const existing = sheet.cells[key];
            const style = existing?.style || {};
            if (
              srv.raw === ''
              && srv.text === ''
              && !Object.keys(style).length
              && !existing?.enteredFormat
              && !existing?.note
              && !existing?.comments?.length
            ) {
              if (existing !== undefined) {
                delete sheet.cells[key];
                patch[key] = null;
              }
            } else {
              sheet.cells[key] = { ...existing, raw: srv.raw, text: srv.text, formula: !!srv.formula, style };
              patch[key] = sheet.cells[key];
            }
          }
        }
        this.failedQueue = this.failedQueue.filter(item => item !== job);
        if (Object.keys(patch).length) this.onRemoteUpdate(job.sheetId, patch);
      } catch (err) {
        for (const ch of job.changes) inflightSet.delete(addr(ch.r, ch.c));
        if (isPermissionOrValidationError(err)) {
          this.failedQueue = this.failedQueue.filter(item => item !== job);
        } else if (String(err?.message || err).startsWith('RATE_LIMIT')) {
          this._noteWriteRateLimit();
        }
        this._emitSync({
          status: 'error',
          pending: this._pendingCount(),
          error: String(err?.message || err),
        });
        throw err;
      }
    }
    this._retryAttempt = 0;
    this._nextRetryAt = 0;
    const pending = this._pendingCount();
    this._emitSync({ status: pending ? 'syncing' : 'synced', pending, error: '', lastSyncedAt: Date.now() });
    return true;
  }

  _canPollSmart() {
    return !this.closed && !this.polling && !this.structureBusy && !this.metadataUncertain &&
      this.meta && this.activeSheetId && !this.shouldDeferPoll() && !this.activeEdits &&
      !this._retryPromise && !this._pendingCount();
  }

  async pollSmart({ forceFull = false, bypassRevision = false } = {}) {
    if (!this._canPollSmart()) return false;
    const pollSheetId = this.activeSheetId;
    if (!this.sheets.get(pollSheetId)) return false;
    if (this._fullRefreshDue) forceFull = true;

    if (this._canProbeDrive() && !forceFull) {
      let revision, probeError;
      const structureVersion = this.structureVersion;
      this.polling = true;
      try {
        revision = await this.api.gsheetCheckRevision(this.meta.spreadsheetId);
      } catch (err) {
        probeError = String(err?.message || err);
      } finally {
        this.polling = false;
      }

      if (structureVersion !== this.structureVersion || pollSheetId !== this.activeSheetId || !this._canPollSmart()) {
        return false;
      }

      if (probeError !== undefined) {
        if (!probeError.startsWith('NETWORK:')) {
          if (this._notePollFailure(probeError)) {
            this._emitSync({ status: 'error', pending: this._pendingCount(), error: probeError });
          }
          return false;
        }
        // Drive is optional. Poll Sheets directly until the next revision probe.
        this._driveRetryAt = this.now() + DRIVE_RETRY_MS;
        this._revisionSkipCount = 0;
      } else if (revision === null || revision === undefined) {
        this._driveAvailable = false;
        this._revisionSkipCount = 0;
      } else if (!this._driveRetryAt && this.lastRevision !== null && revision === this.lastRevision) {
        this._notePollSuccess();
        const canFastFallback = typeof this.api.gsheetFastPoll === 'function'
          && (bypassRevision || (this.fastFallbackEvery > 0 && (this._isIdle() || this._revisionSkipCount + 1 >= this.fastFallbackEvery)));
        if (canFastFallback && (bypassRevision || this._canReadInBackground())) {
          this._revisionSkipCount = 0;
          const result = await this._pollSheet({ fast: true, forceTabCheck: false });
          return result.changed;
        }
        this._revisionSkipCount += 1;
        if (!this._pendingCount()) {
          this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now() });
        }
        return false;
      } else {
        // Out of budget: leave lastRevision untouched so the next poll still sees this change.
        if (!bypassRevision && !this._canReadInBackground()) return false;
        this._revisionSkipCount = 0;
        const result = await this._pollSheet({ fast: false, forceTabCheck: this.lastRevision !== null });
        if (!result.deferred && !result.failed) {
          // Resume revision gating only after a full refresh, even if the revision didn't change.
          this._driveRetryAt = 0;
          this.lastRevision = revision;
          this._sheetRevisions.set(pollSheetId, revision);
        }
        return result.changed;
      }
    }

    if (!bypassRevision && !this._canReadInBackground()) return false;
    const canFast = !forceFull
      && typeof this.api.gsheetFastPoll === 'function'
      && this.fullPollEvery > 1
      && ((this._pollTick + 1) % this.fullPollEvery !== 0);
    const result = await this._pollSheet({ fast: canFast, forceTabCheck: false });
    return result.changed;
  }

  async pollNow() {
    const result = await this._pollSheet({ fast: false, forceTabCheck: false });
    return result.changed;
  }

  // Re-read tab names/colours after a change made outside the grid (e.g. In 2 mặt).
  async refreshTabs() {
    this._tabsCheckedAt = -Infinity;
    const result = await this._pollSheet({ fast: false, forceTabCheck: true });
    return result.changed;
  }

  async _pollSheet({ fast = false, forceTabCheck = false } = {}) {
    if (this.closed || this.polling || this.structureBusy || this.metadataUncertain || !this.meta || !this.activeSheetId) {
      return { changed: false, deferred: false, failed: false };
    }
    const pollSheetId = this.activeSheetId;
    const sheet = this.sheets.get(pollSheetId);
    if (!sheet) return { changed: false, deferred: false, failed: false };
    const tab = this._sheetMeta(pollSheetId);
    const pollStartEpoch = this.writeEpoch;
    const structureVersion = this.structureVersion;
    this.polling = true;
    this._spendRead();
    try {
      const remote = fast
        ? await this.api.gsheetFastPoll(this.meta.spreadsheetId, tab.id, tab.name)
        : await this.api.gsheetReadSheet(this.meta.spreadsheetId, tab.id, tab.name);
      if (this.closed || structureVersion !== this.structureVersion || pollSheetId !== this.activeSheetId ||
          sheet !== this.sheets.get(pollSheetId) || this.shouldDeferPoll()) {
        return { changed: false, deferred: true, failed: false };
      }
      const inflightSet = this.inFlight.get(pollSheetId) || new Set();
      const bufferedMap = this._writeBuffers.get(pollSheetId);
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
      if (structureChanged && (editingAddr || inflightSet.size || bufferedMap?.size || failedKeys.size || this.writeEpoch !== pollStartEpoch)) {
        return { changed: false, deferred: true, failed: false };
      }

      const patch = {};
      const { cells, ...metadata } = remote;
      // Compare the two maps without allocating a union of every cell on each poll.
      for (const key in cells) {
        if (!Object.hasOwn(cells, key) || Object.hasOwn(sheet.cells, key)) continue;
        if (inflightSet.has(key) || bufferedMap?.has(key) || failedKeys.has(key) || key === editingAddr) continue;
        if (cellEpochs && (cellEpochs.get(key) || 0) > pollStartEpoch) continue;
        sheet.cells[key] = patch[key] = cells[key];
      }
      for (const key in sheet.cells) {
        if (!Object.hasOwn(sheet.cells, key)) continue;
        if (inflightSet.has(key) || bufferedMap?.has(key) || failedKeys.has(key) || key === editingAddr) continue;
        if (cellEpochs && (cellEpochs.get(key) || 0) > pollStartEpoch) continue;
        const prev = sheet.cells[key];
        const nextRaw = cells[key];
        if (!fast) {
          if (sameGridValue(prev, nextRaw)) continue;
          if (nextRaw) sheet.cells[key] = nextRaw;
          else delete sheet.cells[key];
          patch[key] = nextRaw ?? null;
          continue;
        }
        if (nextRaw) {
          if (prev.raw === nextRaw.raw && prev.text === nextRaw.text &&
              !!prev.formula === !!nextRaw.formula && !!prev.dateValue === !!nextRaw.dateValue && !!prev.textValue === !!nextRaw.textValue && prev.note === nextRaw.note) continue;
          const candidate = { ...prev, raw: nextRaw.raw, text: nextRaw.text, formula: !!nextRaw.formula };
          if (nextRaw.dateValue) candidate.dateValue = true;
          else delete candidate.dateValue;
          if (nextRaw.textValue) candidate.textValue = true;
          else delete candidate.textValue;
          if (nextRaw.note === undefined) delete candidate.note;
          else candidate.note = nextRaw.note;
          sheet.cells[key] = candidate;
          patch[key] = candidate;
        } else if (prev) {
          const hasRich = !!(Object.keys(prev.style || {}).length || Object.keys(prev.enteredFormat || {}).length || prev.comments?.length);
          if (hasRich) {
            if (prev.raw === '' && prev.text === '' && !prev.formula && prev.note === undefined) continue;
            const cleared = { ...prev, raw: '', text: '', formula: false };
            delete cleared.note;
            sheet.cells[key] = cleared;
            patch[key] = cleared;
          } else {
            delete sheet.cells[key];
            patch[key] = null;
          }
        }
      }

      let sheetChanged;
      const keepExpandedBounds = !structureChanged && (
        this.writeEpoch !== pollStartEpoch || inflightSet.size > 0 || (bufferedMap?.size || 0) > 0 || failedKeys.size > 0
      );
      if (fast) {
        const fastMeta = {
          gridRows: remote.gridRows,
          gridCols: remote.gridCols,
          maxRow: keepExpandedBounds ? Math.max(remote.maxRow ?? 0, sheet.maxRow ?? 0) : remote.maxRow,
          maxCol: keepExpandedBounds ? Math.max(remote.maxCol ?? 0, sheet.maxCol ?? 0) : remote.maxCol,
          merges: remote.merges,
          color: remote.color,
        };
        const metaChanged = Object.entries(fastMeta).some(([key, value]) => value !== undefined && !sameGridValue(sheet[key], value));
        sheetChanged = Object.keys(patch).length > 0 || metaChanged;
        if (sheetChanged) {
          if (structureChanged) {
            this.undos = [];
            this.redos = [];
          }
          const updated = { ...sheet, ...fastMeta, cells: sheet.cells };
          this.sheets.set(pollSheetId, updated);
          if (updated.color !== undefined) tab.color = updated.color;
        }
      } else {
        const mergedMetadata = keepExpandedBounds
          ? {
              ...metadata,
              maxRow: Math.max(metadata.maxRow ?? 0, sheet.maxRow ?? 0),
              maxCol: Math.max(metadata.maxCol ?? 0, sheet.maxCol ?? 0),
            }
          : metadata;
        sheetChanged = Object.keys(patch).length > 0 || Object.entries(mergedMetadata).some(([key, value]) => !sameGridValue(sheet[key], value));
        if (sheetChanged) {
          if (structureChanged) {
            this.undos = [];
            this.redos = [];
          }
          // Pending value writes hold the existing cells map. Reuse it while giving the
          // view a new snapshot so it can compare row/column geometry with the previous one.
          const updated = { ...mergedMetadata, cells: sheet.cells };
          this.sheets.set(pollSheetId, updated);
          tab.color = updated.color;
        }
      }

      this._pollTick += 1;
      let tabsChanged = false;
      if (forceTabCheck || (this.tabPollEvery > 0 && this._pollTick % this.tabPollEvery === 0)) this._tabsDue = true;
      const shouldCheckTabs = this._tabsDue && this.now() - this._tabsCheckedAt >= this.tabCheckGapMs;
      if (shouldCheckTabs && typeof this.api.gsheetOpen === 'function') {
        this._tabsCheckedAt = this.now();
        try {
          const fresh = await this.api.gsheetOpen(this.url);
          this._tabsDue = false;
          if (
            !this.closed &&
            !this.structureBusy &&
            structureVersion === this.structureVersion &&
            pollSheetId === this.activeSheetId &&
            Array.isArray(fresh?.sheets) &&
            fresh.sheets.length > 0 &&
            fresh.sheets.some(s => s.id === pollSheetId)
          ) {
            const nextTabs = fresh.sheets.map(s => ({ id: String(s.id), name: String(s.name || ''), color: String(s.color || '') }));
            if (!sameGridValue(this.meta.sheets, nextTabs)) {
              this.meta = { ...this.meta, sheets: nextTabs };
              tabsChanged = true;
              const validIds = new Set(nextTabs.map(s => s.id));
              for (const cachedId of this.sheets.keys()) {
                if (!validIds.has(cachedId)) this.sheets.delete(cachedId);
              }
            }
          }
        } catch (_) {
          // Keep active-sheet sync intact if full tab metadata refresh fails transiently.
        }
      }

      if (sheetChanged || tabsChanged) {
        const updated = this.sheets.get(pollSheetId);
        this.onRemoteUpdate(
          pollSheetId,
          sheetChanged ? patch : null,
          sheetChanged ? updated : null,
          this._statusPayload(),
          tabsChanged ? this.meta.sheets.map(s => ({ ...s })) : null,
        );
      }
      if (!this._pendingCount()) {
        this._emitSync({ status: 'synced', pending: 0, error: '', lastSyncedAt: Date.now() });
      }
      if (!fast) {
        this._fullRefreshDue = false;
        if (this.lastRevision !== null) this._sheetRevisions.set(pollSheetId, this.lastRevision);
      }
      this._notePollSuccess();
      return { changed: sheetChanged || tabsChanged, deferred: false, failed: false };
    } catch (err) {
      if (!this.closed && structureVersion === this.structureVersion && pollSheetId === this.activeSheetId && this._notePollFailure(err)) {
        this._emitSync({
          status: 'error',
          pending: this._pendingCount(),
          error: String(err?.message || err),
        });
      }
      return { changed: false, deferred: false, failed: true };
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
    if (this.writeDebounceMs > 0) await this.flushWrites();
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

  note(id, change) {
    return this._updateGrid(id, sheet => notePlan(sheet, change));
  }

  comment(id, op) {
    return this._updateGrid(id, sheet => commentPlan(sheet, op), { undoable: false });
  }

  // Tô/bỏ màu một ô và cập nhật comment của ô đó trong cùng một batchUpdate.
  async markCell(id, change, comments) {
    if (this.writeDebounceMs > 0) await this.flushWrites();
    const plan = sheet => {
      const { operations: format, inverse } = formatPlan(sheet, [change]);
      const extra = comments.flatMap(op => commentPlan(sheet, op).operations);
      // Comment không hoàn tác được nên lịch sử chỉ giữ phần màu.
      return { operations: [...format, ...extra], inverse, preview: format, history: format };
    };
    try {
      return { ...await this._updateGrid(id, plan), commentError: this._commentError || '' };
    } catch (err) {
      if (!isPermissionOrValidationError(err) || String(err?.message || err).startsWith('AUTH:')) throw err;
      // Google từ chối cả nhóm và chưa áp dụng gì. Vẫn tô màu, rồi báo riêng lỗi comment.
      return { ...await this.edit(id, [change]), commentError: String(err?.message || err) };
    }
  }

  async _updateGrid(id, plan, { structural = false, replay = false, undoable = true } = {}) {
    if (this.metadataUncertain) throw Error('Hãy tải lại Google Sheet trước khi thao tác.');
    if (this.structureBusy) throw Error('Google Sheet đang được cập nhật.');
    if (this.writeDebounceMs > 0 && structural) {
      await this.flushWrites();
    }
    if (this.activeEdits || (structural && this._pendingCount()) || (!structural && (this.failedQueue.length > 0 || (this.writeDebounceMs <= 0 && this._pendingCount())))) {
      throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi thao tác.');
    }
    this.notifyActivity();
    const tab = this._sheetMeta(id);
    const bookId = this.meta.spreadsheetId;
    const sheet = this.sheets.get(id) ?? await this.api.gsheetReadSheet(bookId, id, tab.name);
    if (this.meta.readOnly || sheet.protected) throw Error('Google Sheet đang ở chế độ chỉ đọc.');
    const { operations, inverse, preview = null, history = operations } = plan(sheet);
    this._commentError = '';
    if (!operations.length) return this._statusPayload();

    const optimistic = !structural && canApplyOptimisticGrid(operations);
    if (optimistic) {
      const applied = applyOptimisticGrid(sheet, operations);
      if (applied.dimensionsChanged) {
        this._cacheSheet(id, applied.sheet);
      }
      for (const key of applied.changedKeys) {
        this._bumpCellEpoch(id, key);
      }
      let pushedUndo = null;
      if (!replay && undoable) {
        this.redos = [];
        if (inverse) {
          pushedUndo = { sheetId: id, grid: true, before: inverse, after: operations };
          this.undos.push(pushedUndo);
          if (this.undos.length > MAX_UNDO) this.undos.shift();
        } else {
          this.undos = [];
        }
      }

      const sendGrid = async () => {
        let released = false;
        const releaseInFlight = () => {
          if (released) return;
          released = true;
          this._gridInFlightCount = Math.max(0, this._gridInFlightCount - 1);
        };
        try {
          await this.api.gsheetGridUpdate(bookId, id, operations);
          releaseInFlight();
        } catch (err) {
          releaseInFlight();
          if (String(err?.message || err).startsWith('RATE_LIMIT')) {
            this._noteWriteRateLimit();
          }
          if (String(err?.message || err).startsWith('OUTCOME_UNKNOWN:')) {
            // Formats, sizes and notes never move cells, so editing stays safe. Locking here also
            // deadlocked with queued cell writes: retry demanded a reload and reload demanded a retry.
            this._fullRefreshDue = true;
            this.lastRevision = null;
            const uncertainErr = Error('Mất kết nối khi lưu định dạng. Ứng dụng sẽ tự đọc lại Google Sheet; hãy kiểm tra định dạng vừa đổi.');
            this._emitSync({ status: 'error', pending: this._pendingCount(), error: uncertainErr.message });
            throw uncertainErr;
          }
          if (pushedUndo && this.undos[this.undos.length - 1] === pushedUndo) {
            this.undos.pop();
          }
          const current = this.sheets.get(id);
          if (current) {
            const reverted = applied.rollback(current);
            if (reverted.sheet) this._cacheSheet(id, reverted.sheet);
            if (!this.closed && (reverted.sheet || Object.keys(reverted.patch).length)) {
              this.onRemoteUpdate(id, reverted.patch, reverted.sheet, this._statusPayload());
            }
          }
          this._emitSync({ status: 'error', pending: this._pendingCount(), error: String(err?.message || err), metadataUncertain: this.metadataUncertain });
          throw err;
        }
      };

      if (this.writeDebounceMs > 0) {
        this._gridInFlightCount += 1;
        this._emitSync({ status: 'syncing', pending: this._pendingCount(), error: '' });
        this._gridChain = this._gridChain
          .then(async () => {
            await sendGrid();
            const pending = this._pendingCount();
            if (!this.closed && !this.metadataUncertain) {
              this._emitSync({
                status: this.failedQueue.length ? 'error' : pending > 0 ? 'syncing' : 'synced',
                pending,
                error: this.failedQueue.length ? this.syncState.error : '',
                lastSyncedAt: Date.now(),
              });
            }
          })
          .catch(() => {});
        return {
          ...this._statusPayload(),
          ...(applied.dimensionsChanged ? {} : { cells: applied.patch }),
        };
      }

      this._gridInFlightCount += 1;
      this._emitSync({ status: 'syncing', pending: this._pendingCount(), error: '' });
      await sendGrid();
      const pending = this._pendingCount();
      this._emitSync({
        status: this.failedQueue.length ? 'error' : pending > 0 ? 'syncing' : 'synced',
        pending,
        error: this.failedQueue.length ? this.syncState.error : '',
        lastSyncedAt: Date.now(),
      });
      return {
        ...this._statusPayload(),
        ...(applied.dimensionsChanged ? {} : { cells: applied.patch }),
      };
    }

    // Non-optimistic ops (autofit, comments, markCell) read back the entire sheet after writing.
    // Flush debounced cell/format writes first so readback cannot overwrite them with older values.
    if (this.writeDebounceMs > 0 && !structural) {
      await this.flushWrites();
      if (this.metadataUncertain) throw Error('Hãy tải lại Google Sheet trước khi thao tác.');
      if (this.structureBusy) throw Error('Google Sheet đang được cập nhật.');
      if (this.activeEdits || this._pendingCount()) {
        throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi thao tác.');
      }
    }

    this.structureBusy = true;
    this.structureVersion++;
    // Hiện màu ngay, không chờ Google trả lời; bị từ chối thì trả lại như cũ.
    const shown = preview && applyOptimisticGrid(sheet, preview);
    if (shown) this.onRemoteUpdate(id, shown.patch, null, this._statusPayload());
    try {
      this._emitSync({ status: 'syncing', pending: 1, error: '' });
      try {
        await this.api.gsheetGridUpdate(bookId, id, operations);
      } catch (err) {
        const text = String(err?.message || err);
        const commentError = text.startsWith('COMMENT_FAILED:') ? text.slice(15).trim() : '';
        // Riêng comment bị từ chối thì màu trong cùng yêu cầu vẫn đã được áp dụng.
        if (preview && commentError) this._commentError = commentError;
        else {
          if (shown) this.onRemoteUpdate(id, shown.rollback(sheet).patch, null, this._statusPayload());
          if (commentError) throw Error(commentError);
          if (!text.startsWith('OUTCOME_UNKNOWN:')) throw err;
          this.metadataUncertain = true;
          throw Error('Chưa xác định Google đã áp dụng thao tác chưa. Hãy tải lại Google Sheet để kiểm tra trước khi thử lại.');
        }
      }
      if (structural) {
        // Formulas on other tabs can move with a row or column, and undo keys are absolute.
        this.sheets.clear();
        this.cellWriteEpoch.clear();
      }
      if (!replay && undoable) {
        this.redos = [];
        if (inverse) {
          this.undos.push({ sheetId: id, grid: true, before: inverse, after: history });
          if (this.undos.length > MAX_UNDO) this.undos.shift();
        } else {
          this.undos = [];
        }
      }
      try {
        const updated = await this.api.gsheetReadSheet(bookId, id, tab.name);
        this._cacheSheet(id, updated);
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
    if (this.writeDebounceMs > 0) await this.flushWrites();
    if (this.structureBusy) throw Error('Danh sách sheet đang được cập nhật.');
    if (this.activeEdits || this._pendingCount()) throw Error('Còn nội dung ô chưa đồng bộ. Hãy đồng bộ thành công trước khi thao tác sheet.');
    this.notifyActivity();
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
      } catch (err) {
        warning = 'Đã thực hiện thao tác; không tải lại được danh sách sheet. Hãy tải lại để kiểm tra. Chi tiết: ' + String(err?.message || err);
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

  _assertCatalogReady() {
    if (this.closed || !this.meta || this.metadataUncertain)
      throw Error('Hãy tải lại Google Sheet trước khi xử lý hồ sơ.');
    if (this.structureBusy || this.activeEdits || this._retryPromise || this._pendingCount())
      throw Error('Hãy đồng bộ xong các ô đang chờ trước khi xử lý hồ sơ.');
  }

  previewTabSort() {
    return this.withCatalogBatch(({tabs}) => ({
      spreadsheetId: this.meta.spreadsheetId, ...planTabSort(tabs)
    }));
  }

  // Time of the last sort whose previous order can be restored, or null.
  tabSortBackupAt() {
    return (this.meta && this.tabOrderBackups.load(this.meta.spreadsheetId)?.at) || null;
  }

  previewTabRestore() {
    return this.withCatalogBatch(({tabs}) => {
      const spreadsheetId = this.meta.spreadsheetId;
      const backup = this.tabOrderBackups.load(spreadsheetId);
      if (!backup) throw Error('Chưa có thứ tự cũ để khôi phục cho bảng này trên máy.');
      return {spreadsheetId, restoreAt: backup.at, ...planTabRestore(tabs, backup.ids)};
    });
  }

  async applyTabSort(report) {
    if (this.writeDebounceMs > 0) await this.flushWrites();
    this._assertCatalogReady();
    if (this.meta.readOnly) throw Error('Google Sheet đang ở chế độ chỉ đọc.');
    const id = this.meta.spreadsheetId;
    if (report?.spreadsheetId !== id || !Array.isArray(report.before))
      throw Error('Bản xem trước không thuộc bảng đang mở.');
    const backup = this.tabOrderBackups.load(id);
    if (report.restoreAt && backup?.at !== report.restoreAt)
      throw Error('Thứ tự đã lưu không còn khớp. Hãy đọc lại danh sách.');
    const {before, after, changed} = report.restoreAt
      ? planTabRestore(report.before, backup.ids) : planTabSort(report.before);
    if (!sameTabOrder(report.after, after) || !before.some(t => t.id === this.activeSheetId))
      throw Error('Danh sách tab không còn khớp. Hãy đọc lại danh sách.');
    if (!changed) return 0;

    // Saved before sending, so a lost response still leaves a way back.
    this.tabOrderBackups.save(id, {at: Math.max(Date.now(), (backup?.at || 0) + 1), ids: before.map(t => t.id)});
    await this._updateCatalogTabs(async () => {
      // Rust checks the preview against Google immediately before the batch,
      // then reads back the complete order, including hidden tabs.
      const fresh = await this.api.gsheetSortTabs(id, before.map(({id, name}) => ({id, name})), after.map(t => t.id));
      if (fresh?.spreadsheetId !== id || !sameTabOrder(fresh.sheets, after))
        throw Error('OUTCOME_UNKNOWN: Chưa xác minh được thứ tự tab. Hãy tải lại Google Sheet (F5).');
      return fresh;
    }).catch(err => {
      if (!this.metadataUncertain) this.tabOrderBackups.save(id, backup);
      throw err;
    });
    return changed;
  }

  async setTabColors(items, targetColor) {
    if (!this.meta) throw Error('Chưa mở Google Sheet.');
    if (this.writeDebounceMs > 0) await this.flushWrites();
    this._assertCatalogReady();
    if (this.meta.readOnly) throw Error('Google Sheet đang ở chế độ chỉ đọc.');
    const target = String(targetColor || '').trim().toUpperCase();
    if (target && !/^#[\dA-F]{6}$/.test(target)) throw Error('Màu tab không hợp lệ.');
    const id = this.meta.spreadsheetId;
    let out;
    await this._updateCatalogTabs(async () => {
      out = await this.api.gsheetBatchTabColors(id, items, target);
      try {
        const fresh = await this.api.gsheetOpen(this.url);
        if (fresh?.spreadsheetId === id && fresh.sheets?.some(t => t.id === this.activeSheetId)) {
          return fresh;
        }
      } catch {
        // Fallback: keep optimistic updated colors when follow-up metadata fetch fails transiently.
      }
      const updatedNames = new Set(out?.updated || []);
      return {
        ...this.meta,
        sheets: this.meta.sheets.map(s => (updatedNames.has(s.name) ? { ...s, color: target } : s)),
      };
    });
    return out;
  }

  async createIssueReport(key, report) {
    if (this.writeDebounceMs > 0) await this.flushWrites();
    this._assertCatalogReady();
    if (this.meta.readOnly) throw Error('Google Sheet đang ở chế độ chỉ đọc.');
    const book = this.meta.spreadsheetId;
    if (key !== 'google:' + book) throw Error('Kết quả quét không thuộc bảng đang mở.');
    let created;
    await this._updateCatalogTabs(async () => {
      const {id, name, info} = await this.api.gsheetCreateIssueReport(book, report) || {};
      if (info?.spreadsheetId !== book || !id || !name ||
          !info.sheets?.some(t => t.id === id && t.name === name) ||
          !info.sheets.some(t => t.id === this.activeSheetId)) {
        throw Error('OUTCOME_UNKNOWN: Chưa xác minh được tab Report. Hãy tải lại Google Sheet (F5) để kiểm tra.');
      }
      created = {id, name};
      return info;
    });
    return created;
  }

  // Neither creating a report nor sorting tabs changes the source cells.
  // Refresh the tab list without discarding cell history or changing selection.
  async _updateCatalogTabs(write) {
    this.structureBusy = true;
    this.structureVersion++;
    this._emitSync({status:'syncing', pending:1, error:''});
    try {
      const fresh = await write();
      this.meta = fresh;
      this.lastRevision = null;
      const byId = new Map(fresh.sheets.map(t => [t.id, t]));
      for (const [key, grid] of this.sheets) {
        const tab = byId.get(key);
        if (!tab) this.sheets.delete(key);
        else {
          grid.name = tab.name;
          grid.color = tab.color;
        }
      }
      this._emitSync({status:'synced', pending:0, error:'', lastSyncedAt:Date.now()});
    } catch (err) {
      const raw = String(err?.message || err);
      this.metadataUncertain = raw.startsWith('OUTCOME_UNKNOWN:');
      const error = raw.replace(/^(STALE_TABS|OUTCOME_UNKNOWN):\s*/, '');
      this._emitSync({status:'error', pending:0, error, metadataUncertain:this.metadataUncertain});
      throw Error(error);
    } finally {
      this.structureVersion++;
      this.structureBusy = false;
    }
  }

  // Catalog tools read live ranges independently of the full-grid
  // cache. Exclude polling, transient retries and normal edits during each pass.
  // Chỉ đọc, không khóa thao tác sửa đang diễn ra.
  readHighlights(tabs) { return this.api.gsheetReadHighlights(this.meta.spreadsheetId, tabs); }

  async withCatalogBatch(run, allowReadOnly = false) {
    if (this.writeDebounceMs > 0) await this.flushWrites();
    this._assertCatalogReady();
    const id = this.meta.spreadsheetId, touched = new Set();
    this.structureBusy = true;
    this.structureVersion++;
    let result, live;
    try {
      live = await this.api.gsheetOpen(this.url);
      if (this.closed || live.spreadsheetId !== id || !live.sheets.some(t => t.id === this.activeSheetId))
        throw Error('Danh sách tab đã thay đổi. Hãy tải lại Google Sheet.');
      const readOnly = !!(live.readOnly || this.meta.readOnly);
      if (readOnly && !allowReadOnly) throw Error('Google Sheet đang ở chế độ chỉ đọc.');
      const submit = (batches, send) => {
        if (readOnly) throw Error('Google Sheet đang ở chế độ chỉ đọc.');
        if (this.closed) throw Error('Đã đóng bảng tính.');
        for (const batch of batches) touched.add(batch.id);
        this._emitSync({status:'syncing', pending:1, error:''});
        return send();
      };
      result = await run({
        liveSync: true,
        readOnly,
        tabs: live.sheets,
        readSerials: tabs => this.api.gsheetReadSerials(id, tabs),
        writeSerials: (batches, restore) => submit(batches, () => this.api.gsheetWriteSerials(id, batches, restore)),
        readHighlights: tabs => this.api.gsheetReadHighlights(id, tabs),
        writeHighlights: batches => submit(batches, () => this.api.gsheetWriteHighlights(id, batches))
      });
      return result;
    } finally {
      try {
        if (touched.size && !this.closed) {
          // Even when the write response was lost, never reuse a stale grid or
          // allow an older Ctrl+Z to overwrite the newly updated cells.
          this.undos = this.undos.filter(item => !touched.has(item.sheetId));
          this.redos = [];
          this.lastRevision = null;
          const names = new Map(live.sheets.map(t => [t.id, t.name]));
          for (const tab of this.meta.sheets) {
            if (names.get(tab.id) !== tab.name && tab.id !== this.activeSheetId) this.sheets.delete(tab.id);
          }
          this.meta = live;
          for (const tabId of touched) this.sheets.delete(tabId);
          const active = this.activeSheetId;
          if (touched.has(active) || this.sheets.get(active)?.name !== names.get(active)) {
            try {
              const tab = this._sheetMeta(active);
              this.sheets.set(active, await this.api.gsheetReadSheet(id, active, tab.name));
            } catch (e) {
              this.metadataUncertain = true;
              if (result) result.message = [result.message, 'Hãy tải lại Google Sheet (F5) để cập nhật tab đang mở.'].filter(Boolean).join(' ');
            }
          }
          const problem = result?.rows.find(r => touched.has(r.id) && r.status !== 'applied');
          const error = this.metadataUncertain ? 'Hãy tải lại Google Sheet (F5).' :
            !result ? 'Hãy kiểm tra kết quả xử lý hồ sơ.' : problem?.reason || '';
          this._emitSync({status:error ? 'error' : 'synced', pending:0, error,
            metadataUncertain:this.metadataUncertain, lastSyncedAt:Date.now()});
        }
      } finally {
        this.structureVersion++;
        this.structureBusy = false;
      }
    }
  }

  async exportBytes() {
    throw Error('Chế độ Google Sheet tự động đồng bộ trực tiếp, không xuất file cục bộ.');
  }

  close() {
    this.closed = true;
    this._clearTimers();
  }
}
