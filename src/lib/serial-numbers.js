import { serialBackups } from './serial-backups.js';
import { createCatalogTask, fingerprint, isCatalogTab, outcome, tabRef } from './catalog-batch.js';
import { tabColorKey } from './tab-color-filter.js';

const FIRST = 5, MAX_ROW = 100000;

function scopeSettings({ scope = 'all', fromId, toId, tabColors = null, tabIds } = {}) {
  if (!['current', 'range', 'all', 'tabs'].includes(scope)) throw Error('Phạm vi quét không hợp lệ.');
  if (tabColors !== null && (!Array.isArray(tabColors) || !tabColors.length ||
      tabColors.some(c => c !== '' && !/^#[0-9A-F]{6}$/.test(c))))
    throw Error('Hãy chọn ít nhất một màu tab hợp lệ.');
  const selection = { scope, tabColors: tabColors && [...new Set(tabColors)] };
  if (scope === 'range') return { ...selection, fromId, toId };
  if (scope === 'tabs') {
    if (!Array.isArray(tabIds) || !tabIds.length) throw Error('Hãy chọn ít nhất một tab.');
    return { ...selection, tabIds: [...new Set(tabIds)] };
  }
  return selection;
}

function matchesTab(tab, options) {
  if (options.scope === 'current') return true;
  if (options.scope === 'tabs') return options.tabIds.includes(tab.id);
  if (options.tabColors !== null) {
    return isCatalogTab(tab) && options.tabColors.includes(tabColorKey(tab.color));
  }
  return true;
}

function serialValue(cell) {
  if (cell?.locked || cell?.formula) return undefined;
  const raw = String(cell?.raw ?? '');
  if (cell?.numeric) {
    const n = Number(raw);
    // Dates can be stored as integers, too. Plain digits and zero padding
    // are safe; dates, currency and other labels need manual review.
    const display = String(cell.text ?? raw).trim();
    if (!raw.trim() || !Number.isSafeInteger(n) || !/^\d+$/.test(display) || Number(display) !== n)
      return undefined;
    return n;
  }
  if (!/^\s*\d*\s*$/.test(raw) || raw.length > 32767) return undefined;
  return raw === '' ? null : raw;
}

function tabIssue(sheet) {
  if (!/^\d/.test(sheet.name)) return 'Tên tab không bắt đầu bằng số.';
  if (sheet.protected) return 'Tab hoặc vùng đánh số được bảo vệ.';
  if (sheet.truncated) return 'Dữ liệu vượt phạm vi có thể kiểm tra.';
  if (!sheet.cells || !sheet.signature || !Array.isArray(sheet.merges))
    throw Error(sheet.error || 'Không đọc đủ dữ liệu để kiểm tra STT.');
  return '';
}

export async function planSerials(sheet, skipBlanks = false, backup = null) {
  const issue = tabIssue(sheet);
  if (issue) return outcome(sheet, 'skipped', issue);
  const dataRows = new Set();
  let lastRow = 0;
  for (const key in sheet.cells) {
    if (!/^[B-H]\d+$/.test(key) || !String(sheet.cells[key]?.text ?? '').trim()) continue;
    const r = Number(key.slice(1));
    if (r < FIRST) continue;
    if (r > MAX_ROW) return outcome(sheet, 'skipped', 'Có dữ liệu sau dòng 100.000.');
    dataRows.add(r);
    lastRow = Math.max(lastRow, r);
  }
  if (!lastRow) return outcome(sheet, 'empty', 'Không có dữ liệu B–H từ dòng 5.');
  const base = { ...tabRef(sheet), lastRow, blankCount: lastRow - FIRST + 1 - dataRows.size };
  const skip = reason => ({...base, status:'skipped', reason, changes:[]});
  const changed = () => ({...base, status:'changed', reason:'Dữ liệu đã thay đổi. Hãy kiểm tra lại tab.', changes:[]});
  const merged = sheet.merges.find(m => m.c1 === 1 && m.r2 >= FIRST && m.r1 <= lastRow);
  if (merged) return skip('Có ô gộp ở cột A, dòng ' + merged.r1 + '.');

  const values = [], changes = [];
  let next = 0;
  for (let r = FIRST; r <= lastRow; r++) {
    if (skipBlanks && !dataRows.has(r)) continue;
    const before = serialValue(sheet.cells['A' + r]);
    if (before === undefined) return skip('A' + r + ' có công thức, bị khóa hoặc chứa dữ liệu khác STT.');
    values.push([r, before]);
    next++;
    // A correct number stored as text does not need rewriting.
    if (String(before) !== String(next)) changes.push({r, c:1, value:next, before});
  }
  const beforeHash = await fingerprint(sheet, values);
  if (backup) {
    if (beforeHash === backup.beforeHash) return {...base, status:'correct', reason:'Đang ở trạng thái trước khi đánh số.', changes:[]};
    if (beforeHash !== backup.afterHash || !backup.changes?.length) return changed();
    const previous = new Map(backup.changes.map(ch => [ch.r, ch]));
    const inverse = [];
    for (const pair of values) {
      const [r, current] = pair;
      const ch = previous.get(r);
      if (!ch) continue;
      if (ch.c !== 1 || ch.value !== current || !Number.isSafeInteger(current) ||
          !(ch.before === null || Number.isSafeInteger(ch.before) ||
            (typeof ch.before === 'string' && /^\s*\d*\s*$/.test(ch.before)))) return changed();
      inverse.push({r, c:1, before:current, value:ch.before});
      pair[1] = ch.before;
    }
    if (inverse.length !== backup.changes.length || await fingerprint(sheet, values) !== backup.beforeHash) return changed();
    return {...base, status:'ready', reason:'', beforeHash, afterHash:backup.beforeHash, changes:inverse};
  }
  if (!changes.length) return {...base, status:'correct', reason:'STT đã đúng.', beforeHash, changes:[]};
  let i = 0;
  for (const pair of values) {
    if (pair[0] === changes[i]?.r) pair[1] = changes[i++].value;
  }
  const afterHash = await fingerprint(sheet, values);
  return {...base, status:'ready', reason:'', beforeHash, afterHash, changes};
}

export function createSerialTask(book, key, storage = serialBackups, activeSheetId = null) {
  return createCatalogTask(book, key, {
    label: 'STT', storage: storage || serialBackups,
    get activeSheetId() { return typeof activeSheetId === 'function' ? activeSheetId() : activeSheetId; },
    settings: (options, backup) => backup
      ? { scope: 'all', tabColors: null, skipBlanks: !!backup.skipBlanks }
      : { ...scopeSettings(options), skipBlanks: !!options?.skipBlanks },
    acceptTab: matchesTab,
    plan: (sheet, settings, original) => planSerials(sheet, settings.skipBlanks, original),
    read: (source, tabs) => source.readSerials(tabs),
    write: (source, batches, restore) => source.writeSerials(batches, restore),
    serialize: ({ r, value }) => ({ r, c: 1, value })
  });
}
