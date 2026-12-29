import { addr, position, LIMIT } from '../grid-model.js';
import { validateFormat } from '../workbook-styles.js';
import { buildXlsxFromSheets } from './xlsx-export.js';
import {reorderVisibleSheets, planSheetMoves} from '../sheet-sort.js';
import {catalogFormatPlan} from '../catalog-format-plan.js';
import {buildSttRenumberChanges} from '../catalog-audit.js';
import {createSheetsRecovery, listSheetsRecovery} from './sheets-recovery.js';
import { moveAxisIndex } from '../interaction.js';
import {
  gsheetOpen,
  gsheetReadSheet,
  gsheetRefreshMeta,
  gsheetSave,
  gsheetFormatCatalogMany,
  gsheetRenumberSttMany,
  gsheetSetColumnsVisibleMany,
  gsheetSetTabColorsMany,
  gsheetClose,
  gsheetRememberTab,
  gsheetListComments,
  gsheetAddComment,
  gsheetReplyComment,
  gsheetDeleteComment
} from '../files.js';

const MAX_ROWS = 100000;
const MAX_COLS = 512;
const invalidText = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udfff]/u;

const inside = (r, c, m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2;
const intersects = (a, b) => a.r1 <= b.r2 && a.r2 >= b.r1 && a.c1 <= b.c2 && a.c2 >= b.c1;

function normalizeCellInput(input) {
  const v = String(input ?? '').replace(/\r\n?/g, '\n');
  if (v.length > 32767 || invalidText.test(v)) {
    throw Error('Nội dung có ký tự không hợp lệ hoặc vượt giới hạn 32.767 ký tự/ô.');
  }
  const formula = v.startsWith('=') && v.length > 1;
  if (formula && v.length > 8193) {
    throw Error('Công thức vượt 8.192 ký tự.');
  }
  const shown = v.startsWith("'") ? v.slice(1) : v;
  return { raw: v, text: shown, formula };
}

function normalizeNoteInput(input) {
  const v = String(input ?? '').replace(/\r\n?/g, '\n');
  if (v.length > 32767 || invalidText.test(v)) {
    throw Error('Ghi chú có ký tự không hợp lệ hoặc vượt giới hạn 32.767 ký tự.');
  }
  return v;
}

function cloneSheetData(data) {
  const cells = Object.create(null);
  for (const [k, v] of Object.entries(data.cells || {})) {
    const entry = {
      text: v.text ?? '',
      raw: v.raw ?? '',
      formula: Boolean(v.formula),
      style: v.style ? { ...v.style } : {}
    };
    if (v.note) entry.note = String(v.note);
    cells[k] = entry;
  }
  const widths = { ...(data.widths || {}) };
  const rawWidths = { ...(data.rawWidths || {}) };
  for (const [ck, w] of Object.entries(widths)) {
    const px = Number(w);
    if (Number.isFinite(px) && px > 0) rawWidths[ck] = px;
  }
  return {
    maxRow: Math.max(1, data.maxRow || 1),
    maxCol: Math.max(1, data.maxCol || 1),
    cells,
    widths,
    rawWidths,
    heights: { ...(data.heights || {}) },
    merges: (data.merges || []).map(m => ({ ...m })),
    protected: Boolean(data.protected)
  };
}

function defaultApi() {
  return {
    open: gsheetOpen,
    readSheet: gsheetReadSheet,
    refreshMeta: gsheetRefreshMeta,
    save: gsheetSave,
    formatCatalogMany: gsheetFormatCatalogMany,
    renumberSttMany: gsheetRenumberSttMany,
    setColumnsVisibleMany: gsheetSetColumnsVisibleMany,
    setTabColorsMany: gsheetSetTabColorsMany,
    close: gsheetClose,
    rememberTab: gsheetRememberTab,
    listComments: gsheetListComments,
    addComment: gsheetAddComment,
    replyComment: gsheetReplyComment,
    deleteComment: gsheetDeleteComment
  };
}

function isRateLimitError(err) {
  const msg = String(err?.message ?? err ?? '');
  return /\b429\b|vượt giới hạn tần suất|Quota exceeded|Too Many Requests/i.test(msg);
}

async function withRateLimitRetry(fn, delays = [1500, 3500, 7000]) {
  let attempt = 0;
  while (true) {
    try {
      return await fn();
    } catch (err) {
      if (!isRateLimitError(err) || attempt >= delays.length) throw err;
      const ms = delays[attempt++];
      if (ms > 0) await new Promise(resolve => setTimeout(resolve, ms));
    }
  }
}

function applyCatalogStyleSnapshot(sheetData, plan, lastRow, options = false) {
  const opts = typeof options === 'boolean' ? { blackText: options } : (options || {});
  const blackText = opts.blackText === true;
  const whiteBackground = opts.whiteBackground === true;
  const clearNotes = opts.clearNotes === true;
  const extraCols = opts.extraCols === 'hide' || opts.extraCols === 'show' ? opts.extraCols : '';
  for (let r = 1; r <= lastRow; r++) {
    for (let c = 1; c <= 7; c++) {
      const key = addr(r, c);
      const old = sheetData.cells[key] || { text: '', raw: '', formula: false, style: {} };
      const nextStyle = { ...old.style, ...(r <= 4 ? plan.header : plan.body), wrap: true };
      if (blackText) nextStyle.color = '#000000';
      if (whiteBackground) delete nextStyle.fill;
      const cleared = clearNotes && r >= 5 && c === 7;
      sheetData.cells[key] = {
        ...old,
        ...(cleared ? { text: '', raw: '', formula: false } : {}),
        style: nextStyle
      };
    }
  }
  for (let c = 1; c <= 7; c++) sheetData.widths[c] = plan.widths[c - 1];
  if (extraCols && sheetData.maxCol >= 8) {
    const show = extraCols === 'show';
    for (let c = 8; c <= sheetData.maxCol; c++) {
      if (show) {
        if (sheetData.widths[c] === 0) {
          sheetData.widths[c] = sheetData.rawWidths?.[c] || (c === 8 ? 96 : 75);
        }
      } else {
        const cur = sheetData.widths[c];
        if (Number.isFinite(cur) && cur > 0) {
          sheetData.rawWidths = { ...(sheetData.rawWidths || {}), [c]: cur };
        }
        sheetData.widths[c] = 0;
      }
    }
  }
  for (const m of plan.merges || []) {
    if (!sheetData.merges.some(x => x.r1 === m.r1 && x.c1 === m.c1 && x.r2 === m.r2 && x.c2 === m.c2)) {
      sheetData.merges.push({ ...m });
    }
    if (m.r1 <= 3 && sheetData.heights) delete sheetData.heights[m.r1];
  }
}

/**
 * SheetProvider implementation backed by Google Sheets API v4 via Rust IPC.
 * Loads tabs lazily on demand, supports full undo/redo in lockstep with pending API operations,
 * and saves atomically via spreadsheets.batchUpdate.
 */
export class GoogleSheetProvider {
  constructor(api = defaultApi()) {
    this.id = 'google-sheets';
    this.kind = 'google';
    this.capabilities = Object.freeze({
      saveLocal: false,
      saveCopy: true,
      undo: true,
      structuralEdit: true,
      merge: true,
      remoteSync: true
    });
    this.api = api;
    this.sessionId = '';
    this.spreadsheetId = '';
    this.title = '';
    this.url = '';
    this.sheets = [];
    this.active = '';
    this.undos = [];
    this.redos = [];
    this.pendingOps = [];
    this.version = 0;
    this.saved = 0;
    this.clock = 0;
    this.tempSeq = 1;
    this.exported = null;
    this.recovery = null;
    this.recoveryWarning = '';
    this.saveInFlight = false;
    this.uncertainSave = false;
  }

  async open(source) {
    const meta =
      source && typeof source === 'object' && source.sessionId && Array.isArray(source.sheets)
        ? source
        : typeof source === 'string'
          ? await this.api.open(source, null)
          : await this.api.open(source?.urlOrId || source?.spreadsheetId || '', source?.gid ?? null);

    this.sessionId = meta.sessionId;
    this.spreadsheetId = meta.spreadsheetId;
    this.title = meta.title || 'Google Sheets';
    if (typeof window !== 'undefined') {
      try {
        const storage = window.localStorage;
        this.previousRecovery = listSheetsRecovery(storage, this.spreadsheetId);
        this.recovery = createSheetsRecovery(storage, this.spreadsheetId, this.title, crypto.randomUUID());
      } catch (error) {
        throw Error('Không thể truy cập bộ nhớ khôi phục trên máy: ' + (error?.message || error));
      }
    }
    this.url = meta.url || `https://docs.google.com/spreadsheets/d/${meta.spreadsheetId}/edit`;
    this.sheets = (meta.sheets || []).map(s => ({
      id: s.id || `gid:${s.gid}`,
      remoteId: s.id || `gid:${s.gid}`,
      gid: Number.isInteger(s.gid) ? s.gid : null,
      name: s.name || 'Sheet',
      color: s.color || '',
      visible: s.visible !== false,
      loaded: false,
      data: null
    }));
    const visible = this.sheets.filter(s => s.visible);
    if (!visible.length) {
      throw Error('Bảng tính Google Sheets không có tab hiển thị nào.');
    }
    const preferred =
      meta.activeGid !== undefined && meta.activeGid !== null
        ? visible.find(s => s.gid === meta.activeGid)
        : null;
    this.active = (preferred || visible[0]).id;
    this.undos = [];
    this.redos = [];
    this.pendingOps = [];
    this.version = 0;
    this.saved = 0;
    this.clock = 0;
    this.exported = null;
    return this.info();
  }

  status() {
    return {
      dirty: this.version !== this.saved,
      canUndo: this.undos.length > 0,
      canRedo: this.redos.length > 0
    };
  }

  hasPendingSort() {
    return this.pendingOps.some(op => Boolean(op._sortGuard));
  }

  info() {
    return {
      ...this.status(),
      active: this.active,
      readOnly: false,
      structLocked: false,
      sheets: this.sheets
        .filter(s => s.visible)
        .map(s => ({
          id: s.id,
          name: s.name,
          color: s.color || ''
        }))
    };
  }

  async printTabs() {
    if(!this.sessionId)throw Error('Phiên Google Sheets đã đóng.');
    if(this.pendingOps.length)throw Error('Hãy đồng bộ các thay đổi Google Sheets trước khi in.');
    const sheets=await this.api.refreshMeta(this.sessionId);
    if(this.pendingOps.length)throw Error('Bảng vừa thay đổi. Hãy đồng bộ rồi thử lại.');
    return sheets.map(s=>({id:s.id||`gid:${s.gid}`,name:s.name,color:s.color||'',visible:s.visible!==false,gid:s.gid}));
  }

  _getEntry(id) {
    const entry = this.sheets.find(s => s.id === id && s.visible);
    if (!entry) throw Error('Không tìm thấy sheet đã chọn.');
    return entry;
  }

  async _ensureLoaded(entry) {
    if (entry.loaded && entry.data) return entry.data;
    if (entry.gid === null || entry.gid === undefined) {
      entry.data = cloneSheetData({ maxRow: 1, maxCol: 1, cells: {}, widths: {}, heights: {}, merges: [] });
      entry.loaded = true;
      return entry.data;
    }
    const grid = await this.api.readSheet(this.sessionId, entry.gid);
    const widths = {};
    for (const [k, v] of Object.entries(grid.widths || {})) widths[Number(k)] = Number(v);
    const heights = {};
    for (const [k, v] of Object.entries(grid.heights || {})) heights[Number(k)] = Number(v);
    entry.data = cloneSheetData({
      maxRow: Math.max(1, grid.maxRow || 1),
      maxCol: Math.max(1, grid.maxCol || 1),
      cells: grid.cells || {},
      widths,
      heights,
      merges: grid.merges || [],
      protected: Boolean(grid.protected)
    });
    if (grid.color && !entry.color) entry.color = grid.color;
    entry.loaded = true;
    return entry.data;
  }

  async sheet(id) {
    const entry = this._getEntry(id);
    const data = await this._ensureLoaded(entry);
    if (this.sessionId && entry.gid !== null && this.api.rememberTab) {
      Promise.resolve(this.api.rememberTab(this.spreadsheetId, entry.gid)).catch(() => {});
    }
    const view = cloneSheetData(data);
    return {
      id: entry.id,
      name: entry.name,
      color: entry.color || '',
      maxRow: view.maxRow,
      maxCol: view.maxCol,
      cells: view.cells,
      widths: view.widths,
      heights: view.heights,
      merges: view.merges,
      protected: view.protected
    };
  }

  _txn(forward, backward, ops, reverseOps = null) {
    if (this.uncertainSave) throw Error('Kết quả lần lưu trước chưa rõ. Hãy mở lại bảng và đối chiếu bản khôi phục trước khi sửa tiếp.');
    let baseLen = 0;
    let flushed = false;
    const apply = () => {
      const nextOps = [...this.pendingOps, ...(ops || []).map(op => structuredClone(op))];
      this._saveRecoveryOps(nextOps);
      forward();
      baseLen = this.pendingOps.length;
      flushed = false;
      if (ops && ops.length) {
        this.pendingOps.push(...ops.map(op => structuredClone(op)));
      }
    };
    const revert = () => {
      const nextOps = !flushed && baseLen <= this.pendingOps.length
        ? this.pendingOps.slice(0, baseLen)
        : [...this.pendingOps, ...(reverseOps || []).map(op => structuredClone(op))];
      this._saveRecoveryOps(nextOps);
      backward();
      if (!flushed && baseLen <= this.pendingOps.length) {
        this.pendingOps.length = baseLen;
      } else if (reverseOps && reverseOps.length) {
        this.pendingOps.push(...reverseOps.map(op => structuredClone(op)));
      }
    };
    const markFlushed = () => {
      flushed = true;
    };
    const act = { apply, revert, markFlushed, hasReverse: Boolean(reverseOps?.length), before: this.version, after: ++this.clock };
    act.apply();
    this.version = act.after;
    this.undos.push(act);
    this.redos = [];
    if (this.undos.length > 120) {
      // Keep pendingOps intact even if undo history trims oldest undo step.
      this.undos.shift();
    }
  }

  undo() {
    if (this.uncertainSave) throw Error('Kết quả lần lưu trước chưa rõ. Hãy mở lại bảng và đối chiếu bản khôi phục.');
    if (this.saveInFlight) throw Error('Đang đồng bộ, hãy đợi trước khi hoàn tác.');
    const act = this.undos.pop();
    if (act) {
      try { act.revert(); } catch (error) { this.undos.push(act); throw error; }
      this.version = act.before;
      this.redos.push(act);
    }
    return this.status();
  }

  redo() {
    if (this.uncertainSave) throw Error('Kết quả lần lưu trước chưa rõ. Hãy mở lại bảng và đối chiếu bản khôi phục.');
    if (this.saveInFlight) throw Error('Đang đồng bộ, hãy đợi trước khi làm lại.');
    const act = this.redos.pop();
    if (act) {
      try { act.apply(); } catch (error) { this.redos.push(act); throw error; }
      this.version = act.after;
      this.undos.push(act);
    }
    return this.status();
  }

  _saveRecoveryOps(ops, state) {
    if (!this.recovery) return;
    try { this.recovery.setOps(ops, state); }
    catch (error) { throw Error('Không thể lưu bản khôi phục trên máy; hãy kiểm tra dung lượng: ' + (error?.message || error)); }
  }

  saveRecoveryDraft(draft) {
    if (!this.recovery) return;
    try { this.recovery.setDraft(draft); }
    catch (error) { throw Error('Không thể lưu nội dung đang nhập trên máy: ' + (error?.message || error)); }
  }

  async _prepareEditBatch(id, changes) {
    const entry = this._getEntry(id);
    const data = await this._ensureLoaded(entry);
    if (data.protected) throw Error('Sheet đang được bảo vệ, chỉ được xem.');
    if (!Array.isArray(changes) || changes.length > LIMIT) {
      throw Error('Mỗi lần sửa tối đa 50.000 ô.');
    }

    const beforeCells = new Map();
    const afterCells = new Map();
    const patches = new Map();
    const oldMaxRow = data.maxRow;
    const oldMaxCol = data.maxCol;
    let nextMaxRow = oldMaxRow;
    let nextMaxCol = oldMaxCol;

    for (const change of changes) {
      let { r, c } = change;
      if (!Number.isInteger(r) || !Number.isInteger(c) || r < 1 || c < 1 || r > MAX_ROWS || c > MAX_COLS) {
        throw Error('Địa chỉ ô nằm ngoài phạm vi hỗ trợ.');
      }
      const merged = data.merges.find(m => inside(r, c, m));
      if (merged) {
        r = merged.r1;
        c = merged.c1;
      }
      const key = addr(r, c);
      if (!beforeCells.has(key)) {
        const orig = data.cells[key];
        beforeCells.set(key, orig ? { ...orig, style: { ...(orig.style || {}) } } : undefined);
      }
      const base = afterCells.has(key)
        ? afterCells.get(key)
        : data.cells[key]
          ? { ...data.cells[key], style: { ...(data.cells[key].style || {}) } }
          : { text: '', raw: '', formula: false, style: {} };

      const existingPatch = patches.get(key) || { r, c, hasValue: false, value: '', formula: false, format: null, hasNote: false, note: '' };
      let touched = false;

      if ('value' in change) {
        const parsed = normalizeCellInput(change.value);
        if (base.raw !== parsed.raw || base.formula !== parsed.formula) {
          base.raw = parsed.raw;
          base.text = parsed.text;
          base.formula = parsed.formula;
          existingPatch.hasValue = true;
          existingPatch.value = parsed.raw;
          existingPatch.formula = parsed.formula;
          touched = true;
        }
      }
      if ('note' in change) {
        const nextNote = normalizeNoteInput(change.note);
        const curNote = base.note || '';
        if (curNote !== nextNote) {
          if (nextNote) base.note = nextNote;
          else delete base.note;
          existingPatch.hasNote = true;
          existingPatch.note = nextNote;
          touched = true;
        }
      }
      if (change.format) {
        validateFormat(change.format);
        base.style = { ...base.style, ...change.format };
        if (change.format.fill === '') delete base.style.fill;
        existingPatch.format = { ...(existingPatch.format || {}), ...change.format };
        touched = true;
      }

      if (touched) {
        const isEmpty = !base.raw && !base.text && !base.note && (!base.style || !Object.keys(base.style).length);
        afterCells.set(key, isEmpty ? undefined : base);
        patches.set(key, existingPatch);
        nextMaxRow = Math.max(nextMaxRow, r);
        nextMaxCol = Math.max(nextMaxCol, c);
      }
    }

    const beforePatches = [];
    for (const [k, orig] of beforeCells) {
      const p = position(k);
      const fwd = patches.get(k);
      if (!p || !fwd) continue;
      const rev = { r: p.r, c: p.c, hasValue: false, value: '', formula: false, format: null, hasNote: false, note: '' };
      if (fwd.hasValue) {
        rev.hasValue = true;
        rev.value = orig?.raw ?? '';
        rev.formula = Boolean(orig?.formula);
      }
      if (fwd.hasNote) {
        rev.hasNote = true;
        rev.note = orig?.note ?? '';
      }
      if (fwd.format) {
        const revFmt = {};
        for (const fk of Object.keys(fwd.format)) {
          revFmt[fk] = orig?.style?.[fk] ?? (fk === 'bold' || fk === 'italic' || fk === 'underline' || fk === 'wrap' ? false : '');
        }
        rev.format = revFmt;
      }
      beforePatches.push(rev);
    }

    return {
      entry,
      data,
      beforeCells,
      afterCells,
      oldMaxRow,
      oldMaxCol,
      nextMaxRow,
      nextMaxCol,
      patchList: [...patches.values()],
      reversePatchList: beforePatches
    };
  }

  async edit(id, changes) {
    const prep = await this._prepareEditBatch(id, changes);
    if (!prep.patchList.length) {
      return { ...this.status(), cells: {} };
    }
    this._txn(
      () => {
        for (const [k, v] of prep.afterCells) {
          if (v === undefined) delete prep.data.cells[k];
          else prep.data.cells[k] = { ...v, style: { ...v.style } };
        }
        prep.data.maxRow = prep.nextMaxRow;
        prep.data.maxCol = prep.nextMaxCol;
      },
      () => {
        for (const [k, v] of prep.beforeCells) {
          if (v === undefined) delete prep.data.cells[k];
          else prep.data.cells[k] = { ...v, style: { ...v.style } };
        }
        prep.data.maxRow = prep.oldMaxRow;
        prep.data.maxCol = prep.oldMaxCol;
      },
      [{ op: 'updateCells', sheetId: prep.entry.remoteId, cells: prep.patchList }],
      [{ op: 'updateCells', sheetId: prep.entry.remoteId, cells: prep.reversePatchList }]
    );

    const outCells = {};
    for (const [k, v] of prep.afterCells) {
      outCells[k] = v ? { ...v, style: { ...v.style } } : undefined;
    }
    return { ...this.status(), cells: outCells };
  }

  async editMany(batches) {
    if (!Array.isArray(batches) || batches.reduce((n, b) => n + (b.changes?.length || 0), 0) > LIMIT) {
      throw Error('Mỗi lần sửa tối đa 50.000 ô.');
    }
    if (new Set(batches.map(b => b.id)).size !== batches.length) {
      throw Error('Yêu cầu sửa chứa sheet trùng.');
    }
    const prepared = [];
    for (const b of batches) {
      const p = await this._prepareEditBatch(b.id, b.changes);
      if (p.patchList.length) prepared.push(p);
    }
    if (prepared.length) {
      this._txn(
        () => {
          for (const p of prepared) {
            for (const [k, v] of p.afterCells) {
              if (v === undefined) delete p.data.cells[k];
              else p.data.cells[k] = { ...v, style: { ...v.style } };
            }
            p.data.maxRow = p.nextMaxRow;
            p.data.maxCol = p.nextMaxCol;
          }
        },
        () => {
          for (const p of prepared) {
            for (const [k, v] of p.beforeCells) {
              if (v === undefined) delete p.data.cells[k];
              else p.data.cells[k] = { ...v, style: { ...v.style } };
            }
            p.data.maxRow = p.oldMaxRow;
            p.data.maxCol = p.oldMaxCol;
          }
        },
        prepared.map(p => ({ op: 'updateCells', sheetId: p.entry.remoteId, cells: p.patchList })),
        prepared.map(p => ({ op: 'updateCells', sheetId: p.entry.remoteId, cells: p.reversePatchList }))
      );
    }
    return this.status();
  }

  async rows(id, { action, start, count, templateRow, dest }) {
    const entry = this._getEntry(id);
    const data = await this._ensureLoaded(entry);
    if (data.protected) throw Error('Sheet đang được bảo vệ.');
    if (action === 'move') {
      if (!Number.isInteger(start) || !Number.isInteger(count) || !Number.isInteger(dest) ||
          start < 1 || count < 1 || start + count - 1 > data.maxRow || dest < 1 || dest > data.maxRow + 1) {
        throw Error('Khoảng hàng di chuyển không hợp lệ.');
      }
      const end = start + count - 1;
      if (dest >= start && dest <= start + count) return this.status();
      if (data.merges.some(m => (m.r1 < start && m.r2 >= start) || (m.r1 <= end && m.r2 > end) || (m.r1 < dest && m.r2 >= dest))) {
        throw Error('Không thể di chuyển hàng vì có ô gộp cắt ngang vị trí nguồn hoặc đích.');
      }
      const beforeSnap = cloneSheetData(data);
      const next = cloneSheetData(data);
      const winLo = Math.min(start, dest), winHi = Math.max(end, dest - 1);
      const newCells = Object.create(null);
      for (const [ref, cell] of Object.entries(next.cells)) {
        const p = position(ref);
        if (!p) continue;
        const nr = p.r >= winLo && p.r <= winHi ? moveAxisIndex(p.r, start, count, dest) : p.r;
        newCells[addr(nr, p.c)] = cell;
      }
      const newHeights = {};
      for (const [rk, hv] of Object.entries(next.heights)) {
        const r = Number(rk);
        const nr = r >= winLo && r <= winHi ? moveAxisIndex(r, start, count, dest) : r;
        newHeights[nr] = hv;
      }
      next.merges = next.merges.map(m => {
        if (m.r2 < winLo || m.r1 > winHi) return m;
        const nr1 = moveAxisIndex(m.r1, start, count, dest);
        const nr2 = moveAxisIndex(m.r2, start, count, dest);
        return { r1: Math.min(nr1, nr2), r2: Math.max(nr1, nr2), c1: m.c1, c2: m.c2 };
      });
      next.cells = newCells;
      next.heights = newHeights;
      const fwdOp = { op: 'moveDimension', sheetId: entry.remoteId, dimension: 'ROWS', startIndex: start - 1, endIndex: end, destinationIndex: dest - 1 };
      const revStart = dest > end ? dest - count - 1 : dest - 1;
      const revDest = dest > end ? start - 1 : start - 1 + count;
      const revOp = { op: 'moveDimension', sheetId: entry.remoteId, dimension: 'ROWS', startIndex: revStart, endIndex: revStart + count, destinationIndex: revDest };
      this._txn(
        () => { entry.data = cloneSheetData(next); },
        () => { entry.data = cloneSheetData(beforeSnap); },
        [fwdOp],
        [revOp]
      );
      return this.status();
    }
    if (!['insert', 'delete'].includes(action) || !Number.isInteger(start) || start < 1 || !Number.isInteger(count) || count < 1) {
      throw Error('Tham số thao tác hàng không hợp lệ.');
    }
    if (action === 'insert' && data.maxRow + count > MAX_ROWS) {
      throw Error('Số hàng vượt giới hạn 100.000.');
    }
    if (action === 'delete' && count >= data.maxRow && start === 1) {
      // Google Sheets requires keeping at least 1 row; if deleting all rows, clear and leave 1 empty row.
    }

    const beforeSnap = cloneSheetData(data);
    const next = cloneSheetData(data);
    const newCells = Object.create(null);

    if (action === 'insert') {
      for (const [ref, cell] of Object.entries(next.cells)) {
        const p = position(ref);
        if (!p) continue;
        const nr = p.r >= start ? p.r + count : p.r;
        newCells[addr(nr, p.c)] = cell;
      }
      // Copy blank cell formatting from templateRow if present.
      const tpl = Number.isInteger(templateRow) && templateRow >= 1 ? templateRow : start;
      for (let c = 1; c <= next.maxCol; c++) {
        const src = beforeSnap.cells[addr(tpl, c)];
        if (src?.style && Object.keys(src.style).length) {
          for (let dr = 0; dr < count; dr++) {
            const targetRef = addr(start + dr, c);
            if (!newCells[targetRef]) {
              newCells[targetRef] = { text: '', raw: '', formula: false, style: { ...src.style } };
            }
          }
        }
      }
      const newHeights = {};
      for (const [rk, hv] of Object.entries(next.heights)) {
        const r = Number(rk);
        newHeights[r >= start ? r + count : r] = hv;
      }
      next.merges = next.merges.map(m => ({
        r1: m.r1 >= start ? m.r1 + count : m.r1,
        r2: m.r2 >= start ? m.r2 + count : m.r2,
        c1: m.c1,
        c2: m.c2
      }));
      next.cells = newCells;
      next.heights = newHeights;
      next.maxRow = next.maxRow + count;
    } else {
      const end = start + count - 1;
      for (const [ref, cell] of Object.entries(next.cells)) {
        const p = position(ref);
        if (!p) continue;
        if (p.r >= start && p.r <= end) continue;
        const nr = p.r > end ? p.r - count : p.r;
        newCells[addr(nr, p.c)] = cell;
      }
      const newHeights = {};
      for (const [rk, hv] of Object.entries(next.heights)) {
        const r = Number(rk);
        if (r >= start && r <= end) continue;
        newHeights[r > end ? r - count : r] = hv;
      }
      const shiftedMerges = [];
      for (const m of next.merges) {
        if (m.r1 >= start && m.r2 <= end) continue;
        const r1 = m.r1 > end ? m.r1 - count : m.r1 >= start ? start : m.r1;
        const r2 = m.r2 > end ? m.r2 - count : m.r2 >= start ? start - 1 : m.r2;
        if (r2 >= r1 && (r2 > r1 || m.c2 > m.c1)) {
          shiftedMerges.push({ r1, r2, c1: m.c1, c2: m.c2 });
        }
      }
      next.cells = newCells;
      next.heights = newHeights;
      next.merges = shiftedMerges;
      next.maxRow = Math.max(1, next.maxRow - count);
    }

    const op =
      action === 'insert'
        ? {
            op: 'insertDimension',
            sheetId: entry.remoteId,
            dimension: 'ROWS',
            startIndex: start - 1,
            count,
            inheritFromBefore: Number.isInteger(templateRow) && templateRow < start
          }
        : {
            op: 'deleteDimension',
            sheetId: entry.remoteId,
            dimension: 'ROWS',
            startIndex: start - 1,
            count
          };

    this._txn(
      () => { entry.data = cloneSheetData(next); },
      () => { entry.data = cloneSheetData(beforeSnap); },
      [op]
    );
    return this.status();
  }

  async cols(id, { action, start, count, templateCol, dest }) {
    const entry = this._getEntry(id);
    const data = await this._ensureLoaded(entry);
    if (data.protected) throw Error('Sheet đang được bảo vệ.');
    if (action === 'move') {
      if (!Number.isInteger(start) || !Number.isInteger(count) || !Number.isInteger(dest) ||
          start < 1 || count < 1 || start + count - 1 > data.maxCol || dest < 1 || dest > data.maxCol + 1) {
        throw Error('Khoảng cột di chuyển không hợp lệ.');
      }
      const end = start + count - 1;
      if (dest >= start && dest <= start + count) return this.status();
      if (data.merges.some(m => (m.c1 < start && m.c2 >= start) || (m.c1 <= end && m.c2 > end) || (m.c1 < dest && m.c2 >= dest))) {
        throw Error('Không thể di chuyển cột vì có ô gộp cắt ngang vị trí nguồn hoặc đích.');
      }
      const beforeSnap = cloneSheetData(data);
      const next = cloneSheetData(data);
      const winLo = Math.min(start, dest), winHi = Math.max(end, dest - 1);
      const newCells = Object.create(null);
      for (const [ref, cell] of Object.entries(next.cells)) {
        const p = position(ref);
        if (!p) continue;
        const nc = p.c >= winLo && p.c <= winHi ? moveAxisIndex(p.c, start, count, dest) : p.c;
        newCells[addr(p.r, nc)] = cell;
      }
      const newWidths = {};
      for (const [ck, wv] of Object.entries(next.widths)) {
        const c = Number(ck);
        const nc = c >= winLo && c <= winHi ? moveAxisIndex(c, start, count, dest) : c;
        newWidths[nc] = wv;
      }
      const newRawWidths = {};
      for (const [ck, wv] of Object.entries(next.rawWidths || {})) {
        const c = Number(ck);
        const nc = c >= winLo && c <= winHi ? moveAxisIndex(c, start, count, dest) : c;
        newRawWidths[nc] = wv;
      }
      next.merges = next.merges.map(m => {
        if (m.c2 < winLo || m.c1 > winHi) return m;
        const nc1 = moveAxisIndex(m.c1, start, count, dest);
        const nc2 = moveAxisIndex(m.c2, start, count, dest);
        return { r1: m.r1, r2: m.r2, c1: Math.min(nc1, nc2), c2: Math.max(nc1, nc2) };
      });
      next.cells = newCells;
      next.widths = newWidths;
      next.rawWidths = newRawWidths;
      const fwdOp = { op: 'moveDimension', sheetId: entry.remoteId, dimension: 'COLUMNS', startIndex: start - 1, endIndex: end, destinationIndex: dest - 1 };
      const revStart = dest > end ? dest - count - 1 : dest - 1;
      const revDest = dest > end ? start - 1 : start - 1 + count;
      const revOp = { op: 'moveDimension', sheetId: entry.remoteId, dimension: 'COLUMNS', startIndex: revStart, endIndex: revStart + count, destinationIndex: revDest };
      this._txn(
        () => { entry.data = cloneSheetData(next); },
        () => { entry.data = cloneSheetData(beforeSnap); },
        [fwdOp],
        [revOp]
      );
      return this.status();
    }
    if (!['insert', 'delete'].includes(action) || !Number.isInteger(start) || start < 1 || !Number.isInteger(count) || count < 1) {
      throw Error('Tham số thao tác cột không hợp lệ.');
    }
    if (action === 'insert' && data.maxCol + count > MAX_COLS) {
      throw Error('Số cột vượt giới hạn 512.');
    }

    const beforeSnap = cloneSheetData(data);
    const next = cloneSheetData(data);
    const newCells = Object.create(null);

    if (action === 'insert') {
      for (const [ref, cell] of Object.entries(next.cells)) {
        const p = position(ref);
        if (!p) continue;
        const nc = p.c >= start ? p.c + count : p.c;
        newCells[addr(p.r, nc)] = cell;
      }
      const newWidths = {};
      for (const [ck, wv] of Object.entries(next.widths)) {
        const c = Number(ck);
        newWidths[c >= start ? c + count : c] = wv;
      }
      const tpl = Number.isInteger(templateCol) && templateCol >= 1 ? templateCol : start;
      if (beforeSnap.widths[tpl] !== undefined) {
        for (let dc = 0; dc < count; dc++) newWidths[start + dc] = beforeSnap.widths[tpl];
      }
      next.merges = next.merges.map(m => ({
        r1: m.r1,
        r2: m.r2,
        c1: m.c1 >= start ? m.c1 + count : m.c1,
        c2: m.c2 >= start ? m.c2 + count : m.c2
      }));
      next.cells = newCells;
      next.widths = newWidths;
      next.maxCol = next.maxCol + count;
    } else {
      const end = start + count - 1;
      for (const [ref, cell] of Object.entries(next.cells)) {
        const p = position(ref);
        if (!p) continue;
        if (p.c >= start && p.c <= end) continue;
        const nc = p.c > end ? p.c - count : p.c;
        newCells[addr(p.r, nc)] = cell;
      }
      const newWidths = {};
      for (const [ck, wv] of Object.entries(next.widths)) {
        const c = Number(ck);
        if (c >= start && c <= end) continue;
        newWidths[c > end ? c - count : c] = wv;
      }
      const shiftedMerges = [];
      for (const m of next.merges) {
        if (m.c1 >= start && m.c2 <= end) continue;
        const c1 = m.c1 > end ? m.c1 - count : m.c1 >= start ? start : m.c1;
        const c2 = m.c2 > end ? m.c2 - count : m.c2 >= start ? start - 1 : m.c2;
        if (c2 >= c1 && (m.r2 > m.r1 || c2 > c1)) {
          shiftedMerges.push({ r1: m.r1, r2: m.r2, c1, c2 });
        }
      }
      next.cells = newCells;
      next.widths = newWidths;
      next.merges = shiftedMerges;
      next.maxCol = Math.max(1, next.maxCol - count);
    }

    const op =
      action === 'insert'
        ? {
            op: 'insertDimension',
            sheetId: entry.remoteId,
            dimension: 'COLUMNS',
            startIndex: start - 1,
            count,
            inheritFromBefore: Number.isInteger(templateCol) && templateCol < start
          }
        : {
            op: 'deleteDimension',
            sheetId: entry.remoteId,
            dimension: 'COLUMNS',
            startIndex: start - 1,
            count
          };

    this._txn(
      () => { entry.data = cloneSheetData(next); },
      () => { entry.data = cloneSheetData(beforeSnap); },
      [op]
    );
    return this.status();
  }

  async merge(id, range, mode = 'merge') {
    const entry = this._getEntry(id);
    const data = await this._ensureLoaded(entry);
    if (data.protected) throw Error('Sheet đang được bảo vệ.');
    if (!['merge', 'unmerge'].includes(mode)) throw Error('Thao tác gộp ô không hợp lệ.');
    if (
      !range ||
      ![range.r1, range.c1, range.r2, range.c2].every(Number.isInteger) ||
      range.r1 < 1 ||
      range.c1 < 1 ||
      range.r1 > range.r2 ||
      range.c1 > range.c2 ||
      range.r2 > data.maxRow ||
      range.c2 > data.maxCol
    ) {
      throw Error('Vùng gộp ô không hợp lệ.');
    }

    if (mode === 'unmerge') {
      const removed = data.merges.filter(m => intersects(range, m));
      if (!removed.length) return this.status();
      const remaining = data.merges.filter(m => !intersects(range, m));
      const oldMerges = data.merges.map(m => ({ ...m }));
      this._txn(
        () => { data.merges = remaining.map(m => ({ ...m })); },
        () => { data.merges = oldMerges.map(m => ({ ...m })); },
        removed.map(m => ({
          op: 'unmergeCells',
          sheetId: entry.remoteId,
          r1: m.r1,
          c1: m.c1,
          r2: m.r2,
          c2: m.c2
        }))
      );
      return this.status();
    }

    let { r1, c1, r2, c2 } = range;
    let expanded;
    do {
      expanded = false;
      for (const m of data.merges) {
        if (intersects({ r1, c1, r2, c2 }, m)) {
          if (m.r1 < r1 || m.c1 < c1 || m.r2 > r2 || m.c2 > c2) {
            r1 = Math.min(r1, m.r1);
            c1 = Math.min(c1, m.c1);
            r2 = Math.max(r2, m.r2);
            c2 = Math.max(c2, m.c2);
            expanded = true;
          }
        }
      }
    } while (expanded);

    if (r1 === r2 && c1 === c2) return this.status();
    const box = { r1, c1, r2, c2 };
    if (data.merges.some(m => m.r1 === r1 && m.c1 === c1 && m.r2 === r2 && m.c2 === c2)) {
      return this.status();
    }
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > LIMIT) {
      throw Error('Mỗi lần sửa tối đa 50.000 ô.');
    }

    const beforeSnap = cloneSheetData(data);
    const next = cloneSheetData(data);
    const anchorKey = addr(r1, c1);
    const anchorCell = next.cells[anchorKey] || { text: '', raw: '', formula: false, style: {} };
    let anchorVal = anchorCell.raw;
    const cellPatches = [];

    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        if (r === r1 && c === c1) continue;
        const k = addr(r, c);
        const cur = next.cells[k];
        if (!cur || (!cur.raw && !cur.text)) continue;
        if (!anchorVal && !cur.formula) {
          anchorVal = cur.raw || cur.text;
          const parsed = normalizeCellInput(anchorVal);
          next.cells[anchorKey] = {
            ...anchorCell,
            raw: parsed.raw,
            text: parsed.text,
            formula: parsed.formula,
            style: { ...(anchorCell.style || {}) }
          };
          cellPatches.push({
            r: r1,
            c: c1,
            hasValue: true,
            value: parsed.raw,
            formula: parsed.formula,
            format: null
          });
        }
        cur.raw = '';
        cur.text = '';
        cur.formula = false;
        if (!cur.style || !Object.keys(cur.style).length) delete next.cells[k];
        cellPatches.push({ r, c, hasValue: true, value: '', formula: false, format: null });
      }
    }

    const overlapping = data.merges.filter(m => intersects(box, m));
    next.merges = [...data.merges.filter(m => !intersects(box, m)), box];

    const ops = [];
    for (const m of overlapping) {
      ops.push({ op: 'unmergeCells', sheetId: entry.remoteId, r1: m.r1, c1: m.c1, r2: m.r2, c2: m.c2 });
    }
    if (cellPatches.length) {
      ops.push({ op: 'updateCells', sheetId: entry.remoteId, cells: cellPatches });
    }
    ops.push({ op: 'mergeCells', sheetId: entry.remoteId, r1, c1, r2, c2 });

    this._txn(
      () => { entry.data = cloneSheetData(next); },
      () => { entry.data = cloneSheetData(beforeSnap); },
      ops
    );
    return this.status();
  }

  async formatCatalog(id, rows = {}, options = {}) {
    if (this.pendingOps.length) throw Error('Hãy đồng bộ các thay đổi Google Sheets trước khi định dạng mục lục.');
    const refreshed = await this.refreshSheetFromRemote(id);
    if (refreshed.skipped || this.pendingOps.length) throw Error('Không thể kiểm tra phiên bản Google Sheets mới nhất. Hãy đồng bộ và thử lại.');
    const entry = this._getEntry(id);
    const data = await this._ensureLoaded(entry);
    if (data.protected) throw Error('Sheet đang được bảo vệ, chỉ được xem.');
    if (data.maxCol < 7 || data.maxRow < 4) throw Error('Trang tính cần có ít nhất 7 cột và 4 hàng.');
    const opts = typeof options === 'boolean' ? { blackText: options } : (options || {});
    const plan = catalogFormatPlan({ ...data, name: entry.name }, { explicit: true });
    if (plan.lastRow > data.maxRow || plan.lastRow * 7 > LIMIT) throw Error('Vùng định dạng vượt giới hạn 50.000 ô.');
    if (data.merges.some(m => m.c1 <= 7 && m.c2 > 7 && m.r1 <= plan.lastRow))
      throw Error('Vùng gộp giao với cột H trở đi; không thể định dạng A–G mà bảo toàn cột H.');
    const before = cloneSheetData(data), after = cloneSheetData(data);
    applyCatalogStyleSnapshot(after, plan, plan.lastRow, opts);
    for (const [index, value] of Object.entries(rows)) {
      const n = Number(index);
      if (!Number.isInteger(n) || n < 4 || n > plan.lastRow || !Number.isFinite(value) || value < 1 || value > 545)
        throw Error('Chiều cao hàng không hợp lệ.');
      after.heights[n] = value;
    }
    const mergeRows = plan.merges.map(m => m.r1);
    const op = { op: 'formatCatalog', sheetId: entry.remoteId, lastRow: plan.lastRow };
    if (mergeRows.length) op.mergeRows = mergeRows;
    if (opts.blackText === true) op.blackText = true;
    if (opts.whiteBackground === true) op.whiteBackground = true;
    if (opts.clearNotes === true) op.clearNotes = true;
    if (opts.extraCols === 'hide' || opts.extraCols === 'show') op.extraCols = opts.extraCols;
    const put = snapshot => Object.assign(data, cloneSheetData(snapshot));
    this._txn(() => put(after), () => put(before), [op]);
    return {
      ...this.status(),
      warnings: [...plan.warnings, 'Sau khi đồng bộ lên Google Sheets, thao tác này không thể hoàn tác trong ứng dụng.']
    };
  }

  async formatCatalogMany(ids = [], onProgress = null, { retryDelays = [1500, 3500, 7000], blackText = false, whiteBackground = false, clearNotes = false, extraCols = '' } = {}) {
    if (!this.sessionId) throw Error('Phiên Google Sheets đã đóng.');
    if (this.pendingOps.length) throw Error('Hãy đồng bộ các thay đổi Google Sheets trước khi định dạng mục lục.');
    const list = Array.isArray(ids) ? ids : [];
    if (!list.length) return { ...this.status(), formattedCount: 0, warnings: [] };
    const formatOpts = {
      blackText: blackText === true,
      whiteBackground: whiteBackground === true,
      clearNotes: clearNotes === true,
      extraCols: extraCols === 'hide' || extraCols === 'show' ? extraCols : ''
    };

    if (typeof this.api.formatCatalogMany === 'function') {
      const visibleIds = [];
      const seen = new Set();
      for (const id of list) {
        if (seen.has(id)) continue;
        seen.add(id);
        const entry = this.sheets.find(s => s.id === id && s.visible);
        if (entry && entry.gid !== null && entry.gid !== undefined) visibleIds.push(entry.id);
      }
      if (!visibleIds.length) return { ...this.status(), formattedCount: 0, warnings: [] };

      onProgress?.({ phase: 'save', current: visibleIds.length, total: visibleIds.length, name: `${visibleIds.length} tab` });
      const hasExtraOpts = formatOpts.whiteBackground || formatOpts.clearNotes || !!formatOpts.extraCols;
      const batchRes = await this.api.formatCatalogMany(
        this.sessionId,
        visibleIds,
        hasExtraOpts ? formatOpts : formatOpts.blackText
      );
      const formattedList = Array.isArray(batchRes?.formattedSheets) ? batchRes.formattedSheets : [];
      const warnings = Array.isArray(batchRes?.warnings) ? [...batchRes.warnings] : [];
      let formattedCount = Number(batchRes?.formattedCount ?? formattedList.length);

      for (const item of formattedList) {
        const entry = this.sheets.find(s => s.id === item.id);
        if (!entry || !entry.loaded || !entry.data) continue;
        const plan = catalogFormatPlan({ ...entry.data, name: entry.name }, { explicit: true });
        const lastRow = Math.max(4, Number(item.lastRow) || plan.lastRow);
        applyCatalogStyleSnapshot(entry.data, plan, lastRow, formatOpts);
      }
      if (formattedCount > 0) {
        this.version = ++this.clock;
        this.saved = this.version;
        this.exported = this.version;
        this.undos = [];
        this.redos = [];
      }
      return { ...this.status(), formattedCount, warnings };
    }

    if (formatOpts.blackText || formatOpts.whiteBackground || formatOpts.clearNotes || formatOpts.extraCols) {
      throw Error('Phiên bản kết nối này chưa hỗ trợ tùy chọn định dạng nâng cao hàng loạt.');
    }
    if (typeof this.api.refreshMeta === 'function') {
      const remoteMeta = await this.api.refreshMeta(this.sessionId).catch(() => null);
      if (Array.isArray(remoteMeta) && remoteMeta.length) {
        const prevById = new Map(this.sheets.map(s => [s.id, s]));
        this.sheets = remoteMeta.map(s => {
          const sid = s.id || `gid:${s.gid}`;
          const prev = prevById.get(sid);
          return {
            id: sid,
            remoteId: sid,
            gid: Number.isInteger(s.gid) ? s.gid : prev?.gid ?? null,
            name: s.name || prev?.name || 'Sheet',
            color: s.color || '',
            visible: s.visible !== false,
            loaded: prev?.loaded ?? false,
            data: prev?.data ?? null
          };
        });
      }
    }

    const warnings = [];
    const staged = [];
    for (let i = 0; i < list.length; i++) {
      const id = list[i];
      const entry = this.sheets.find(s => s.id === id && s.visible);
      if (!entry || entry.gid === null || entry.gid === undefined) continue;
      onProgress?.({ phase: 'read', current: i + 1, total: list.length, name: entry.name });

      const grid = await withRateLimitRetry(() => this.api.readSheet(this.sessionId, entry.gid), retryDelays);
      const widths = {};
      for (const [k, v] of Object.entries(grid.widths || {})) widths[Number(k)] = Number(v);
      const heights = {};
      for (const [k, v] of Object.entries(grid.heights || {})) heights[Number(k)] = Number(v);
      const data = cloneSheetData({
        maxRow: Math.max(1, grid.maxRow || 1),
        maxCol: Math.max(1, grid.maxCol || 1),
        cells: grid.cells || {},
        widths,
        heights,
        merges: grid.merges || [],
        protected: Boolean(grid.protected)
      });
      entry.data = data;
      entry.loaded = true;

      if (data.protected) {
        warnings.push(`${entry.name}: đang được bảo vệ, bỏ qua.`);
        continue;
      }
      if (data.maxCol < 7 || data.maxRow < 4) {
        warnings.push(`${entry.name}: cần ít nhất 7 cột và 4 hàng, bỏ qua.`);
        continue;
      }
      const plan = catalogFormatPlan({ ...data, name: entry.name }, { explicit: true });
      if (plan.lastRow > data.maxRow || plan.lastRow * 7 > LIMIT) {
        warnings.push(`${entry.name}: vùng định dạng vượt giới hạn 50.000 ô, bỏ qua.`);
        continue;
      }
      if (data.merges.some(m => m.c1 <= 7 && m.c2 > 7 && m.r1 <= plan.lastRow)) {
        warnings.push(`${entry.name}: có vùng gộp giao cột H, bỏ qua.`);
        continue;
      }

      for (const w of plan.warnings) warnings.push(`${entry.name}: ${w}`);
      const after = cloneSheetData(data);
      applyCatalogStyleSnapshot(after, plan, plan.lastRow, blackText === true);
      const mergeRows = plan.merges.map(m => m.r1);
      const op = { op: 'formatCatalog', sheetId: entry.remoteId, lastRow: plan.lastRow };
      if (mergeRows.length) op.mergeRows = mergeRows;
      if (blackText === true) op.blackText = true;
      staged.push({
        entry,
        after,
        op
      });
    }

    let formattedCount = 0;
    const batchSize = 15;
    for (let i = 0; i < staged.length; i += batchSize) {
      const chunk = staged.slice(i, i + batchSize);
      onProgress?.({ phase: 'save', current: Math.min(staged.length, i + chunk.length), total: staged.length, name: chunk[chunk.length - 1].entry.name });
      await withRateLimitRetry(() => this.api.save(this.sessionId, chunk.map(x => x.op)), retryDelays);
      for (const item of chunk) {
        item.entry.data = item.after;
        formattedCount++;
      }
    }

    if (formattedCount > 0) {
      this.version = ++this.clock;
      this.saved = this.version;
      this.exported = this.version;
      this.undos = [];
      this.redos = [];
    }
    return { ...this.status(), formattedCount, warnings };
  }

  async renumberSttMany(ids = [], onProgress = null, { retryDelays = [1500, 3500, 7000] } = {}) {
    if (!this.sessionId) throw Error('Phiên Google Sheets đã đóng.');
    if (this.pendingOps.length) throw Error('Hãy đồng bộ các thay đổi Google Sheets trước khi đánh lại STT.');
    const list = Array.isArray(ids) ? ids : [];
    if (!list.length) return { ...this.status(), updatedSheetCount: 0, updatedCellCount: 0, warnings: [] };

    if (typeof this.api.renumberSttMany === 'function') {
      const visibleIds = [];
      const seen = new Set();
      for (const id of list) {
        if (seen.has(id)) continue;
        seen.add(id);
        const entry = this.sheets.find(s => s.id === id && s.visible);
        if (entry && entry.gid !== null && entry.gid !== undefined) visibleIds.push(entry.id);
      }
      if (!visibleIds.length) return { ...this.status(), updatedSheetCount: 0, updatedCellCount: 0, warnings: [] };

      onProgress?.({ phase: 'save', current: visibleIds.length, total: visibleIds.length, name: `${visibleIds.length} tab` });
      const batchRes = await this.api.renumberSttMany(this.sessionId, visibleIds);
      const updatedList = Array.isArray(batchRes?.updatedSheets) ? batchRes.updatedSheets : [];
      const warnings = Array.isArray(batchRes?.warnings) ? [...batchRes.warnings] : [];

      for (const item of updatedList) {
        const entry = this.sheets.find(s => s.id === item.id);
        if (!entry || !entry.loaded || !entry.data) continue;
        for (const ch of item.changes || []) {
          const key = addr(ch.r, ch.c);
          const old = entry.data.cells[key] || { text: '', raw: '', formula: false, style: {} };
          entry.data.cells[key] = { ...old, text: String(ch.value), raw: String(ch.value), formula: false };
        }
      }
      const updatedCellCount = Number(batchRes?.updatedCellCount ?? 0);
      const updatedSheetCount = Number(batchRes?.updatedSheetCount ?? updatedList.length);
      if (updatedCellCount > 0) {
        this.version = ++this.clock;
        this.saved = this.version;
        this.exported = this.version;
        this.undos = [];
        this.redos = [];
      }
      return { ...this.status(), updatedSheetCount, updatedCellCount, warnings };
    }

    const warnings = [];
    const patches = [];
    const ops = [];
    for (let i = 0; i < list.length; i++) {
      const id = list[i];
      const entry = this.sheets.find(s => s.id === id && s.visible);
      if (!entry || entry.gid === null || entry.gid === undefined) continue;
      onProgress?.({ phase: 'read', current: i + 1, total: list.length, name: entry.name });
      const grid = await withRateLimitRetry(() => this.api.readSheet(this.sessionId, entry.gid), retryDelays);
      const data = cloneSheetData({
        maxRow: Math.max(1, grid.maxRow || 1),
        maxCol: Math.max(1, grid.maxCol || 1),
        cells: grid.cells || {},
        widths: grid.widths || {},
        heights: grid.heights || {},
        merges: grid.merges || [],
        protected: Boolean(grid.protected)
      });
      entry.data = data;
      entry.loaded = true;
      if (data.protected) {
        warnings.push(`${entry.name}: đang được bảo vệ, bỏ qua.`);
        continue;
      }
      const changes = buildSttRenumberChanges({ ...data, name: entry.name });
      if (!changes.length) continue;
      patches.push({ entry, changes });
      ops.push({
        op: 'updateCells',
        sheetId: entry.remoteId,
        cells: changes.map(ch => ({ r: ch.r, c: ch.c, hasValue: true, value: String(ch.value), formula: false }))
      });
    }

    let updatedCellCount = 0;
    for (let i = 0; i < ops.length; i += 20) {
      const chunkOps = ops.slice(i, i + 20);
      const chunkPatches = patches.slice(i, i + 20);
      onProgress?.({ phase: 'save', current: Math.min(ops.length, i + chunkOps.length), total: ops.length, name: chunkPatches[chunkPatches.length - 1].entry.name });
      await withRateLimitRetry(() => this.api.save(this.sessionId, chunkOps), retryDelays);
      for (const { entry, changes } of chunkPatches) {
        for (const ch of changes) {
          const key = addr(ch.r, ch.c);
          const old = entry.data.cells[key] || { text: '', raw: '', formula: false, style: {} };
          entry.data.cells[key] = { ...old, text: String(ch.value), raw: String(ch.value), formula: false };
          updatedCellCount++;
        }
      }
    }
    if (updatedCellCount > 0) {
      this.version = ++this.clock;
      this.saved = this.version;
      this.exported = this.version;
      this.undos = [];
      this.redos = [];
    }
    return { ...this.status(), updatedSheetCount: patches.length, updatedCellCount, warnings };
  }

  async setColumnsVisibleMany(ids = [], cols = [], visible = true, onProgress = null, { retryDelays = [1500, 3500, 7000] } = {}) {
    if (!this.sessionId) throw Error('Phiên Google Sheets đã đóng.');
    if (this.pendingOps.length) throw Error('Hãy đồng bộ các thay đổi Google Sheets trước khi ẩn/hiện cột hàng loạt.');
    const list = Array.isArray(ids) ? ids : [];
    const colList = [...new Set((Array.isArray(cols) ? cols : []).map(Number).filter(c => Number.isInteger(c) && c >= 1 && c <= MAX_COLS))];
    if (!list.length || !colList.length) {
      return { ...this.status(), updatedSheetCount: 0, updatedColumnCount: 0, updatedSheets: [], warnings: [] };
    }

    const show = Boolean(visible);
    const defaultColPx = c => (c === 7 ? 70 : c === 8 ? 100 : 75);
    const visibleIds = [];
    const seen = new Set();
    for (const id of list) {
      if (seen.has(id)) continue;
      seen.add(id);
      const entry = this.sheets.find(s => s.id === id && s.visible);
      if (entry && entry.gid !== null && entry.gid !== undefined) visibleIds.push(entry.id);
    }
    if (!visibleIds.length) {
      return { ...this.status(), updatedSheetCount: 0, updatedColumnCount: 0, updatedSheets: [], warnings: [] };
    }

    if (typeof this.api.setColumnsVisibleMany === 'function') {
      onProgress?.({ phase: 'save', current: visibleIds.length, total: visibleIds.length, name: `${visibleIds.length} tab` });
      const batchRes = await this.api.setColumnsVisibleMany(this.sessionId, visibleIds, colList, show);
      const updatedSheets = Array.isArray(batchRes?.updatedSheets) ? batchRes.updatedSheets : [];
      const warnings = Array.isArray(batchRes?.warnings) ? [...batchRes.warnings] : [];
      const updatedSheetCount = Number(batchRes?.updatedSheetCount ?? updatedSheets.length);
      const updatedColumnCount = Number(batchRes?.updatedColumnCount ?? 0);

      for (const sid of updatedSheets) {
        const entry = this.sheets.find(s => s.id === sid);
        if (!entry || !entry.loaded || !entry.data) continue;
        if (!entry.data.rawWidths) entry.data.rawWidths = {};
        for (const c of colList) {
          const cur = entry.data.widths[c];
          if (show) {
            if (cur === 0 || cur === undefined) {
              entry.data.widths[c] = entry.data.rawWidths[c] || defaultColPx(c);
            }
          } else {
            if (Number.isFinite(cur) && cur > 0) entry.data.rawWidths[c] = cur;
            entry.data.widths[c] = 0;
          }
        }
      }
      if (updatedColumnCount > 0) {
        this.version = ++this.clock;
        this.saved = this.version;
        this.exported = this.version;
        this.undos = [];
        this.redos = [];
      }
      return { ...this.status(), updatedSheetCount, updatedColumnCount, updatedSheets, warnings };
    }

    const warnings = [];
    const ops = [];
    const applied = [];
    let updatedColumnCount = 0;
    for (let i = 0; i < visibleIds.length; i++) {
      const entry = this.sheets.find(s => s.id === visibleIds[i]);
      if (!entry) continue;
      onProgress?.({ phase: 'read', current: i + 1, total: visibleIds.length, name: entry.name });
      const data = await this._ensureLoaded(entry);
      if (data.protected) {
        warnings.push(`${entry.name}: đang được bảo vệ, bỏ qua.`);
        continue;
      }
      if (!data.rawWidths) data.rawWidths = {};
      const changes = [];
      for (const c of colList) {
        if (c > data.maxCol) continue;
        const cur = data.widths[c];
        if (show) {
          if (cur !== 0) continue;
          const px = data.rawWidths[c] || defaultColPx(c);
          changes.push({ c, px });
          ops.push({ op: 'updateDimensionSize', sheetId: entry.remoteId, dimension: 'COLUMNS', index: c - 1, pixelSize: px });
        } else {
          if (cur === 0) continue;
          if (Number.isFinite(cur) && cur > 0) data.rawWidths[c] = cur;
          changes.push({ c, px: 0 });
          ops.push({ op: 'updateDimensionSize', sheetId: entry.remoteId, dimension: 'COLUMNS', index: c - 1, pixelSize: 0 });
        }
      }
      if (changes.length) {
        updatedColumnCount += changes.length;
        applied.push({ entry, changes });
      }
    }
    if (ops.length) {
      onProgress?.({ phase: 'save', current: applied.length, total: applied.length, name: `${applied.length} tab` });
      await withRateLimitRetry(() => this.api.save(this.sessionId, ops), retryDelays);
      for (const item of applied) {
        for (const ch of item.changes) item.entry.data.widths[ch.c] = ch.px;
      }
      this.version = ++this.clock;
      this.saved = this.version;
      this.exported = this.version;
      this.undos = [];
      this.redos = [];
    }
    return {
      ...this.status(),
      updatedSheetCount: applied.length,
      updatedColumnCount,
      updatedSheets: applied.map(x => x.entry.id),
      warnings
    };
  }

  async setTabColorsMany(ids = [], color = '') {
    if (!this.sessionId) throw Error('Phiên Google Sheets đã đóng.');
    const norm = String(color || '').trim();
    if (norm && !/^#[\da-f]{6}$/i.test(norm)) throw Error('Màu tab không hợp lệ.');
    const targetColor = norm ? norm.toUpperCase() : '';
    const list = [...new Set((Array.isArray(ids) ? ids : []).filter(id => this.sheets.some(s => s.id === id)))];
    if (!list.length) return { ...this.status(), updatedIds: [], unchangedIds: [] };

    let res;
    if (typeof this.api.setTabColorsMany === 'function') {
      res = await this.api.setTabColorsMany(this.sessionId, list, targetColor);
    } else {
      const updatedIds = [];
      const unchangedIds = [];
      const ops = [];
      for (const id of list) {
        const s = this.sheets.find(x => x.id === id);
        if (!s) continue;
        if (String(s.color || '').toUpperCase() === targetColor) {
          unchangedIds.push(id);
          continue;
        }
        ops.push({ op: 'updateSheetProps', sheetId: s.remoteId, color: targetColor });
        updatedIds.push(id);
      }
      if (ops.length) {
        await this.api.save(this.sessionId, ops);
      }
      res = { updatedIds, unchangedIds };
    }

    const updatedSet = new Set(res?.updatedIds || []);
    if (updatedSet.size) {
      this.sheets = this.sheets.map(s => {
        if (!updatedSet.has(s.id)) return s;
        if (s.data) s.data.color = targetColor;
        return { ...s, color: targetColor };
      });
    }
    return { ...this.status(), updatedIds: res?.updatedIds || [], unchangedIds: res?.unchangedIds || [] };
  }

  async layout(id, options = {}) {
    const entry = this._getEntry(id);
    const data = await this._ensureLoaded(entry);
    if (data.protected) throw Error('Sheet đang được bảo vệ.');

    const beforeRows = [];
    const afterRows = [];
    const beforeCols = [];
    const afterCols = [];
    const ops = [];

    for (const [i, v] of Object.entries(options.rows || {})) {
      const n = Number(i);
      const px = Math.round(Number(v));
      if (!Number.isInteger(n) || n < 1 || n > data.maxRow || !Number.isFinite(px) || px < 1 || px > 545) {
        throw Error('Kích thước hàng không hợp lệ.');
      }
      beforeRows.push([n, data.heights[n]]);
      afterRows.push([n, px]);
      ops.push({ op: 'updateDimensionSize', sheetId: entry.remoteId, dimension: 'ROWS', index: n - 1, pixelSize: px });
    }

    for (const [i, v] of Object.entries(options.cols || {})) {
      const n = Number(i);
      const px = Math.round(Number(v));
      if (!Number.isInteger(n) || n < 1 || n > data.maxCol || !Number.isFinite(px) || px < 1 || px > 1785) {
        throw Error('Kích thước cột không hợp lệ.');
      }
      beforeCols.push([n, data.widths[n]]);
      afterCols.push([n, px]);
      ops.push({ op: 'updateDimensionSize', sheetId: entry.remoteId, dimension: 'COLUMNS', index: n - 1, pixelSize: px });
    }

    if (ops.length) {
      this._txn(
        () => {
          for (const [n, px] of afterRows) data.heights[n] = px;
          for (const [n, px] of afterCols) data.widths[n] = px;
        },
        () => {
          for (const [n, prev] of beforeRows) {
            if (prev === undefined) delete data.heights[n];
            else data.heights[n] = prev;
          }
          for (const [n, prev] of beforeCols) {
            if (prev === undefined) delete data.widths[n];
            else data.widths[n] = prev;
          }
        },
        ops
      );
    }
    return this.status();
  }

  async sheetAction(id, action, value) {
    const entry = this._getEntry(id);

    if (action === 'color') {
      if (value && !/^#[\da-f]{6}$/i.test(value)) throw Error('Màu tab không hợp lệ.');
      const nextColor = value || '';
      if (nextColor === entry.color) return this.status();
      const oldColor = entry.color;
      this._txn(
        () => { entry.color = nextColor; },
        () => { entry.color = oldColor; },
        [{ op: 'updateSheetProps', sheetId: entry.remoteId, color: nextColor }]
      );
      return this.status();
    }

    const oldSheets = [...this.sheets];
    const oldActive = this.active;

    if (action === 'sort') {
      if (this.pendingOps.length) throw Error('Hãy lưu các thay đổi Google Sheets trước khi sắp xếp tab.');
      if (typeof this.api.refreshMeta !== 'function') throw Error('Không thể kiểm tra thứ tự Google Sheets. Hãy mở lại bảng.');
      const nextSheets = reorderVisibleSheets(oldSheets, value);
      if (nextSheets.every((item, index) => item === oldSheets[index])) return this.status();
      const signature = list => list.map(s => [s.remoteId || s.id || `gid:${s.gid}`, s.name, s.visible !== false]);
      const forward = planSheetMoves(oldSheets, nextSheets).map(move => ({op:'updateSheetProps',...move}));
      const reverse = planSheetMoves(nextSheets, oldSheets).map(move => ({op:'updateSheetProps',...move}));
      forward[0]._sortGuard = signature(oldSheets);
      reverse[0]._sortGuard = signature(nextSheets);
      this._txn(() => { this.sheets = [...nextSheets]; }, () => { this.sheets = [...oldSheets]; }, forward, reverse);
      return this.status();
    }

    if (action === 'rename') {
      const newName = String(value ?? '').trim();
      if (!newName || newName.length > 100 || /[\x00-\x1f]/.test(newName)) {
        throw Error('Tên tab không hợp lệ (1–100 ký tự).');
      }
      if (this.sheets.some(s => s !== entry && s.name.toLowerCase() === newName.toLowerCase())) {
        throw Error('Tên tab đã tồn tại trên bảng tính này.');
      }
      if (newName === entry.name) return this.status();
      const oldName = entry.name;
      this._txn(
        () => { entry.name = newName; },
        () => { entry.name = oldName; },
        [{ op: 'updateSheetProps', sheetId: entry.remoteId, name: newName }]
      );
      return this.status();
    }

    if (action === 'move') {
      const visible = this.sheets.filter(s => s.visible);
      if (!Number.isInteger(value) || value < 0 || value >= visible.length) {
        throw Error('Vị trí sheet không hợp lệ.');
      }
      if (visible[value] === entry) return this.status();
      const nextList = [...this.sheets];
      const targetAllIdx = nextList.indexOf(visible[value]);
      nextList.splice(nextList.indexOf(entry), 1);
      nextList.splice(targetAllIdx, 0, entry);
      const finalIdx = nextList.indexOf(entry);
      this._txn(
        () => { this.sheets = [...nextList]; },
        () => { this.sheets = [...oldSheets]; },
        [{ op: 'updateSheetProps', sheetId: entry.remoteId, index: finalIdx }]
      );
      return this.status();
    }

    if (action === 'clone') {
      const newName = String(value ?? '').trim();
      if (!newName || newName.length > 100 || /[\x00-\x1f]/.test(newName)) {
        throw Error('Tên tab nhân bản không hợp lệ.');
      }
      if (this.sheets.some(s => s.name.toLowerCase() === newName.toLowerCase())) {
        throw Error('Tên tab nhân bản đã tồn tại.');
      }
      const srcData = await this._ensureLoaded(entry);
      const tempId = `temp:${this.tempSeq++}`;
      const insertAt = this.sheets.indexOf(entry) + 1;
      const clonedEntry = {
        id: tempId,
        remoteId: tempId,
        gid: null,
        name: newName,
        color: entry.color,
        visible: true,
        loaded: true,
        data: cloneSheetData(srcData)
      };
      const nextList = [...this.sheets];
      nextList.splice(insertAt, 0, clonedEntry);
      this._txn(
        () => {
          this.sheets = [...nextList];
          this.active = tempId;
        },
        () => {
          this.sheets = [...oldSheets];
          this.active = oldActive;
        },
        [
          {
            op: 'duplicateSheet',
            tempId,
            sourceSheetId: entry.remoteId,
            insertIndex: insertAt,
            newName
          }
        ]
      );
      return this.status();
    }

    if (action === 'delete') {
      const visible = this.sheets.filter(s => s.visible);
      if (visible.length <= 1) throw Error('Phải giữ lại ít nhất một tab hiển thị.');
      const nextList = this.sheets.filter(s => s !== entry);
      let nextActive = this.active;
      if (nextActive === id) {
        const idx = visible.indexOf(entry);
        nextActive = (visible[idx + 1] || visible[idx - 1]).id;
      }
      this._txn(
        () => {
          this.sheets = [...nextList];
          this.active = nextActive;
        },
        () => {
          this.sheets = [...oldSheets];
          this.active = oldActive;
        },
        [{ op: 'deleteSheet', sheetId: entry.remoteId }]
      );
      return this.status();
    }

    throw Error('Thao tác sheet không hợp lệ.');
  }

  async saveRemote() {
    if (this.saveInFlight) throw Error('Đang có một lần lưu Google Sheets.');
    if (!this.pendingOps.length) {
      this.exported = this.version;
      return { spreadsheetId: this.spreadsheetId, title: this.title, appliedRequests: 0 };
    }
    const batchLen = this.pendingOps.length;
    const queued = this.pendingOps.slice(0, batchLen);
    const guarded = queued.find(op => op._sortGuard);
    if (guarded) {
      const meta = await this.api.refreshMeta(this.sessionId);
      const actual = meta.map(s => [s.id || `gid:${s.gid}`, s.name, s.visible !== false]);
      if (JSON.stringify(actual) !== JSON.stringify(guarded._sortGuard)) {
        const error = Error('Thứ tự hoặc tên tab trên Google Sheets đã thay đổi. Hãy hoàn tác sắp xếp và tải lại bảng.');
        error.code = 'STALE_SORT';
        throw error;
      }
    }
    if (this.uncertainSave) throw Error('Kết quả lần lưu trước chưa rõ. Hãy mở lại bảng và đối chiếu bản khôi phục trước khi nhập lại.');
    const ops = queued.map(({_sortGuard, ...op}) => op);
    this._saveRecoveryOps(this.pendingOps, 'sending');
    let result;
    this.saveInFlight = true;
    try { result = await this.api.save(this.sessionId, ops); }
    catch (error) {
      this.uncertainSave = true;
      throw Error('Không xác định được kết quả lưu Google Sheets. Dữ liệu được giữ trên máy; mở lại bảng để đối chiếu bản khôi phục. Chi tiết: ' + (error?.message || error));
    } finally { this.saveInFlight = false; }
    if (result?.newGids) {
      for (const [tempId, realGid] of Object.entries(result.newGids)) {
        const realId = `gid:${realGid}`;
        const match = this.sheets.find(s => s.remoteId === tempId || s.id === tempId);
        if (match) {
          match.gid = Number(realGid);
          match.remoteId = realId;
        }
        // Rewrite any ops queued while saveRemote was in flight that still referenced tempId.
        for (let i = batchLen; i < this.pendingOps.length; i++) {
          const op = this.pendingOps[i];
          if (op.sheetId === tempId) op.sheetId = realId;
          if (op.sourceSheetId === tempId) op.sourceSheetId = realId;
        }
      }
    }
    this.pendingOps.splice(0, batchLen);
    try { this._saveRecoveryOps(this.pendingOps, 'pending'); }
    catch (error) { this.recoveryWarning = error.message; }
    if (!this.pendingOps.length) {
      this.exported = this.version;
    }
    return result;
  }

  loadedSheetIds() {
    return this.sheets.filter(s => s.visible && s.loaded && s.data).map(s => s.id);
  }

  async flushRemote() {
    const result = await this.saveRemote();
    // Mark flushed undo entries so post-flush Undo emits reverse ops instead of truncating empty pendingOps.
    for (const act of this.undos) act.markFlushed?.();
    // Drop non-reversible structural ops from undo stack once committed to remote.
    if (!this.pendingOps.length) {
      let cut = 0;
      for (let i = 0; i < this.undos.length; i++) {
        if (!this.undos[i].hasReverse) cut = i + 1;
      }
      if (cut > 0) this.undos.splice(0, cut);
      this.saved = this.version;
      this.exported = this.version;
    }
    return { ...this.status(), result, remaining: this.pendingOps.length };
  }

  async refreshSheetFromRemote(id) {
    if (!this.sessionId || this.pendingOps.length > 0) {
      return { changed: false, skipped: true };
    }
    const entry = this._getEntry(id);
    if (entry.gid === null || entry.gid === undefined) {
      return { changed: false, skipped: true };
    }
    const [grid, remoteMeta] = await Promise.all([
      this.api.readSheet(this.sessionId, entry.gid),
      typeof this.api.refreshMeta === 'function'
        ? this.api.refreshMeta(this.sessionId).catch(() => null)
        : Promise.resolve(null)
    ]);
    // Abort apply if user edited or closed session while the network fetch was in flight.
    if (!this.sessionId || this.pendingOps.length > 0) {
      return { changed: false, skipped: true };
    }
    let tabsChanged = false;
    if (Array.isArray(remoteMeta) && remoteMeta.length) {
      const prevSig = JSON.stringify(
        this.sheets.map(s => [s.id, s.name, s.color || '', s.visible])
      );
      const prevById = new Map(this.sheets.map(s => [s.id, s]));
      const nextSheets = remoteMeta.map(s => {
        const sid = s.id || `gid:${s.gid}`;
        const prev = prevById.get(sid);
        return {
          id: sid,
          remoteId: sid,
          gid: Number.isInteger(s.gid) ? s.gid : prev?.gid ?? null,
          name: s.name || prev?.name || 'Sheet',
          color: s.color || '',
          visible: s.visible !== false,
          loaded: prev?.loaded ?? false,
          data: prev?.data ?? null
        };
      });
      const nextSig = JSON.stringify(
        nextSheets.map(s => [s.id, s.name, s.color || '', s.visible])
      );
      if (nextSig !== prevSig) {
        tabsChanged = true;
        this.sheets = nextSheets;
        if (!this.sheets.some(s => s.id === this.active && s.visible)) {
          const first = this.sheets.find(s => s.visible) || this.sheets[0];
          if (first) this.active = first.id;
        }
      }
    }
    const currentEntry = this.sheets.find(s => s.id === id) || entry;
    const widths = {};
    for (const [k, v] of Object.entries(grid.widths || {})) widths[Number(k)] = Number(v);
    const heights = {};
    for (const [k, v] of Object.entries(grid.heights || {})) heights[Number(k)] = Number(v);
    const nextData = cloneSheetData({
      maxRow: Math.max(1, grid.maxRow || 1),
      maxCol: Math.max(1, grid.maxCol || 1),
      cells: grid.cells || {},
      widths,
      heights,
      merges: grid.merges || [],
      protected: Boolean(grid.protected)
    });
    const nextName = grid.name || currentEntry.name;
    const nextColor = Array.isArray(remoteMeta) && remoteMeta.length
      ? (currentEntry.color ?? '')
      : (grid.color ?? currentEntry.color ?? '');
    // The native response uses maps whose key order is not guaranteed. A new
    // iteration order must not look like an edit and trigger a grid redraw.
    const ordered = value => Object.keys(value || {}).sort().map(key => [key, value[key]]);
    const sig = (d, n, c) =>
      JSON.stringify([n, c, d?.maxRow, d?.maxCol, d?.protected, ordered(d?.widths), ordered(d?.heights), d?.merges, ordered(d?.cells)]);
    const gridChanged =
      !currentEntry.loaded ||
      !currentEntry.data ||
      sig(currentEntry.data, currentEntry.name, currentEntry.color || '') !==
        sig(nextData, nextName, nextColor);
    if (!gridChanged && !tabsChanged) {
      return { changed: false, skipped: false };
    }
    if (gridChanged) {
      currentEntry.data = nextData;
      currentEntry.name = nextName;
      currentEntry.color = nextColor;
      currentEntry.loaded = true;
    }
    return {
      changed: true,
      gridChanged,
      tabsChanged,
      skipped: false,
      sheet: gridChanged ? await this.sheet(id) : null,
      info: this.info()
    };
  }

  async exportBytes(currentSheet) {
    const visible = this.sheets.filter(s => s.visible);
    const toExport = [];
    if (visible.length <= 25) {
      for (const s of visible) {
        await this._ensureLoaded(s);
        toExport.push({ id: s.id, name: s.name, color: s.color, ...s.data });
      }
    } else {
      for (const s of visible) {
        if (s.id === currentSheet && !s.loaded) await this._ensureLoaded(s);
        if (s.loaded && s.data) {
          toExport.push({ id: s.id, name: s.name, color: s.color, ...s.data });
        }
      }
    }
    const bytes = await buildXlsxFromSheets(toExport, currentSheet);
    this.exported = this.version;
    return bytes;
  }

  markSaved(keepHistory = false) {
    if (this.exported !== this.version) {
      throw Error('Bảng tính đã được sửa tiếp sau khi lưu.');
    }
    this.saved = this.version;
    if (!keepHistory) {
      this.undos = [];
      this.redos = [];
    }
    return this.status();
  }

  async listComments() {
    if (!this.sessionId || typeof this.api.listComments !== 'function') return [];
    return this.api.listComments(this.sessionId);
  }

  async addComment({ content, sheet = '', cell = '', quoted = '' }) {
    if (!this.sessionId || typeof this.api.addComment !== 'function') {
      throw Error('Phiên Google Sheets chưa sẵn sàng để thêm nhận xét.');
    }
    return this.api.addComment(this.sessionId, content, sheet, cell, quoted);
  }

  async replyComment({ commentId, content = '', action = '' }) {
    if (!this.sessionId || typeof this.api.replyComment !== 'function') {
      throw Error('Phiên Google Sheets chưa sẵn sàng để trả lời nhận xét.');
    }
    return this.api.replyComment(this.sessionId, commentId, content, action);
  }

  async deleteComment(commentId) {
    if (!this.sessionId || typeof this.api.deleteComment !== 'function') {
      throw Error('Phiên Google Sheets chưa sẵn sàng để xóa nhận xét.');
    }
    return this.api.deleteComment(this.sessionId, commentId);
  }

  close() {
    const sid = this.sessionId;
    this.sessionId = '';
    if (sid && this.api.close) {
      Promise.resolve(this.api.close(sid)).catch(() => {});
    }
  }
}

export function createGoogleSheetProvider(api) {
  return new GoogleSheetProvider(api);
}
