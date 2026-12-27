import { createCatalogTask, fingerprint, isCatalogTab, outcome, tabRef, tabsForScope, MAX_TABS } from './catalog-batch.js';
import { buildIssueReport } from './issue-report.js';
import { tabColorKey } from './tab-color-filter.js';
import { checkAttachmentValue, checkDetailed } from './catalog-detailed.js';

const FIRST = 5;
export const DOC_TYPES = Object.freeze({
  van_ban_di: 'Văn bản đi',
  tu_phap_ho_tich: 'Tư pháp hộ tịch'
});
export const QUICK_COLUMNS = Object.freeze(['A','B','C','F']);
export const CIVIL_QUICK_COLUMNS = Object.freeze(['A','B','C','F','H']);
const VBD_ALL_COLUMNS = Object.freeze(['A','B','C','D','E','F','G']);
const CIVIL_ALL_COLUMNS = Object.freeze(['A','B','C','D','E','F','G','H']);
export function allowedColumns(docType = 'van_ban_di', detailed = false) {
  if (docType === 'tu_phap_ho_tich') return detailed ? CIVIL_ALL_COLUMNS : CIVIL_QUICK_COLUMNS;
  return detailed ? VBD_ALL_COLUMNS : QUICK_COLUMNS;
}
const RED = '#EA3323';
const display = cell => String(cell?.text ?? '');
const normalizedDigits = digits => digits.replace(/^0+(?=\d)/, '');

function scopeSettings({scope = 'all', fromId, toId, tabColors = null, tabIds}) {
  if (!['current', 'range', 'all', 'tabs'].includes(scope)) throw Error('Phạm vi quét không hợp lệ.');
  if (tabColors !== null && (!Array.isArray(tabColors) || !tabColors.length ||
      tabColors.some(c => c !== '' && !/^#[0-9A-F]{6}$/.test(c))))
    throw Error('Hãy chọn ít nhất một màu tab hợp lệ.');
  const selection = {scope, tabColors:tabColors && [...new Set(tabColors)]};
  if (scope === 'range') return {...selection, fromId, toId};
  if (scope === 'tabs') {
    if (!Array.isArray(tabIds) || !tabIds.length) throw Error('Hãy chọn ít nhất một sheet.');
    return {...selection, tabIds:[...new Set(tabIds)]};
  }
  return selection;
}

function settings(options = {}) {
  const mode = options.mode ?? 'check';
  if (mode !== 'check' && mode !== 'clear') throw Error('Chế độ kiểm tra không hợp lệ.');
  const detailed = mode === 'check' && options.detailed === true;
  const docType = options.docType ?? (detailed ? 'tu_phap_ho_tich' : 'van_ban_di');
  if (!Object.hasOwn(DOC_TYPES, docType)) throw Error('Loại hồ sơ kiểm tra không hợp lệ.');
  const allowed = mode === 'clear'
    ? (docType === 'tu_phap_ho_tich' ? CIVIL_QUICK_COLUMNS : QUICK_COLUMNS)
    : allowedColumns(docType, detailed);
  const {columns = allowed} = options;
  if (!Array.isArray(columns) || !columns.length) throw Error('Hãy chọn ít nhất một cột để kiểm tra.');
  if (!columns.every(c => allowed.includes(c))) throw Error('Cột kiểm tra không hợp lệ trong chế độ này.');
  return {...scopeSettings(options), columns:[...new Set(columns)], mode, detailed, docType};
}

const matchesTab = (tab, options) => (options.scope === 'current' || isCatalogTab(tab)) &&
  (options.scope !== 'tabs' || options.tabIds.includes(tab.id)) &&
  (options.tabColors === null || options.tabColors.includes(tabColorKey(tab.color)));

// The STT always refers to the position of the record, even after an earlier mistake.
function checkSerial(rows, flag) {
  for (const [index, row] of rows.entries()) {
    const text = row.A.trim(), expected = String(index + 1);
    if (!text) flag(row, 'A', 'Thiếu STT. Cần ghi ' + expected + '.');
    else if (!/^\d+$/.test(text) || normalizedDigits(text) !== expected)
      flag(row, 'A', 'STT phải là ' + expected + ' theo thứ tự hồ sơ.');
  }
}

function checkSymbols(rows, flag) {
  // Compare the leading number and any attached letter suffix independently of slash symbols.
  // Avoid Number coercion so even very long identifiers compare exactly.
  const first = new Map();
  let previous;
  for (const row of rows) {
    const text = row.B.trim();
    if (!text) {
      flag(row, 'B', 'Thiếu số, ký hiệu.');
      continue;
    }
    const parts = text.split('/').map(part => part.trim());
    const match = /^(\d+)([a-z]?)$/i.exec(parts[0]);
    if (!match || parts.some(part => !part)) {
      flag(row, 'B', 'Cần ghi số hoặc số/ký hiệu, ví dụ 123 hoặc 123/QĐ.');
      continue;
    }
    const number = normalizedDigits(match[1]);
    const identity = number + match[2].toLowerCase();
    const original = first.get(identity);
    if (original) {
      if (!original.duplicate) {
        flag(original.row, 'B', 'Trùng số ' + identity + ' với B' + row.r + '.');
        original.duplicate = true;
      }
      flag(row, 'B', 'Trùng số ' + identity + ' với B' + original.row.r + '.');
    } else {
      first.set(identity, {row, duplicate:false});
      if (previous && (number.length < previous.number.length ||
          (number.length === previous.number.length && number < previous.number))) {
        flag(row, 'B', 'Số ' + number + ' nhỏ hơn ' + previous.number + ' ở B' + previous.r + '.');
      }
    }
    previous = {number, r:row.r};
  }
}

function dateError(text, wrongFormat) {
  if (!text.trim()) return 'Thiếu ngày tháng.';
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(text);
  if (!m || wrongFormat) return 'Cần ghi ngày/tháng/năm, ví dụ 2/12/2022 hoặc 05/09/2024.';
  const day = Number(m[1]), month = Number(m[2]), year = Number(m[3]);
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  const days = [0,31,leap ? 29 : 28,31,30,31,30,31,31,30,31,30,31];
  if (!year || !days[month] || day < 1 || day > days[month])
    return 'Ngày không tồn tại trên lịch.';
}

function checkDates(rows, flag) {
  for (const row of rows) {
    const reason = dateError(row.C, row.wrongDateFormat);
    if (reason) flag(row, 'C', reason);
  }
}

function checkFolios(rows, flag) {
  let previous = null;
  for (const row of rows) {
    const text = row.F.trim();
    const match = /^(\d+)(?:\s*[-–—]\s*(\d+))?$/.exec(text);
    if (!match) {
      if (!text && previous)
        flag(previous.row, 'F', `F${row.r} trống nên chưa thể xác định tờ cuối của hồ sơ này.`);
      flag(row, 'F', text ? 'Cần ghi một số tờ hoặc một khoảng, ví dụ 1 hoặc 1-2.' : 'Thiếu số tờ.');
      previous = null;
      continue;
    }
    const start = BigInt(match[1]), end = BigInt(match[2] ?? match[1]);
    if (start < 1n || end < start) {
      flag(row, 'F', 'Số tờ phải lớn hơn 0 và số cuối không được nhỏ hơn số đầu.');
      previous = null;
      continue;
    }
    if (previous && start !== previous.end + 1n) {
      const expected = previous.end + 1n;
      if (start < expected) {
        flag(row, 'F', `Số tờ trùng hoặc lùi so với F${previous.row.r}. Cần bắt đầu từ tờ ${expected}.`);
      } else {
        const missing = start === expected + 1n ? expected : `${expected}-${start - 1n}`;
        flag(row, 'F', `Khuyết tờ ${missing} sau F${previous.row.r}.`);
      }
    }
    previous = {end, row};
  }
}

function checkAttachmentsQuick(rows, flag) {
  for (const row of rows) checkAttachmentValue(row, flag, { detailed: false });
}

const checks = {A:checkSerial, B:checkSymbols, C:checkDates, F:checkFolios, H:checkAttachmentsQuick};

// Verify all reported backgrounds, including the ones that must stay unchanged.
function highlightHash(sheet, issues, paint) {
  return fingerprint(sheet, issues.map(issue => [issue.address,
    issue.blocked && issue.blocked !== 'red' ? issue.blocked
      : paint?.(issue) ? RED : issue.fill]));
}

function selectHighlights({selection, onlyBlank = false}) {
  // A tab and address together identify an issue, even across result pages.
  // Snapshot the sets before the first read so they cannot change mid-write.
  if (selection !== undefined && !(selection instanceof Map))
    throw Error('Danh sách ô đã chọn không hợp lệ.');
  const chosen = selection && new Map();
  if (selection) {
    for (const [id, addresses] of selection) {
      if (!(addresses instanceof Set)) throw Error('Danh sách ô đã chọn không hợp lệ.');
      chosen.set(id, new Set(addresses));
    }
  }
  return async plan => {
    if (plan.status !== 'ready') return plan;
    const addresses = chosen?.get(plan.id);
    const paint = issue => !issue.blocked && (!onlyBlank || issue.blank) &&
      (!chosen || addresses?.has(issue.address));
    const changes = plan.changes.filter(paint);
    if (changes.length === plan.changes.length) return plan;
    if (!changes.length) return {...plan, changes, status:'unselected'};
    return {...plan, changes, afterHash:await highlightHash(plan, plan.issues, paint)};
  };
}

export async function planHighlights(sheet, options = {}) {
  const {columns, detailed, docType} = settings(options);
  const hasH = docType === 'tu_phap_ho_tich';
  const fillableCols = hasH ? CIVIL_QUICK_COLUMNS : QUICK_COLUMNS;
  const skip = reason => outcome(sheet,'skipped',reason);
  if (!/^\d/.test(sheet.name)) return skip('Tên tab không bắt đầu bằng số.');
  if (sheet.truncated) return skip('Dữ liệu vượt phạm vi kiểm tra.');
  if (!sheet.signature || !sheet.cells || !Array.isArray(sheet.merges))
    throw Error(sheet.error || 'Không đọc đủ dữ liệu để kiểm tra.');
  const {cells} = sheet;
  const lastColRe = hasH ? /^[B-H]\d+$/ : /^[B-G]\d+$/;
  let last = 0;
  for (const address in cells) {
    if (lastColRe.test(address) && Number(address.slice(1)) >= FIRST && display(cells[address]).trim())
      last = Math.max(last, Number(address.slice(1)));
  }
  if (last > 100000) return skip('Có dữ liệu sau dòng 100.000.');
  const maxMaskCol = hasH ? 8 : 7;
  const merged = new Uint8Array(last + 1);
  for (const m of sheet.merges) {
    let mask = 0;
    for (let c = m.c1; c <= Math.min(maxMaskCol,m.c2); c++) mask |= 1 << (c-1);
    if (mask) for (let r = Math.max(FIRST,m.r1); r <= Math.min(last,m.r2); r++) merged[r] |= mask;
  }
  // Do not let the selected columns change the set of records being reviewed.
  // A pre-numbered empty tail never extends the data. Detailed scans also
  // report gaps within the data, once per row, and skip merged headings.
  const dataCols = hasH ? ['B','C','D','E','F','H'] : ['B','C','D','E','F'];
  const rows = [];
  const issuesByAddress = new Map();
  for (let r = FIRST; r <= last; r++) {
    const A = display(cells['A'+r]);
    const data = dataCols.some(col =>
      !(merged[r] & (1 << (col.charCodeAt(0)-65))) && display(cells[col+r]).trim());
    if (detailed && !data) {
      if (merged[r]) continue;
      const G = display(cells['G'+r]);
      if (G.trim()) {
        if (columns.includes('G')) flag({r,G}, 'G', 'Dòng chỉ có ghi chú, cần đối chiếu vị trí.', true);
      } else if (columns.includes('A')) {
        flag({r,A}, 'A', A.trim() ? 'Dòng chỉ có STT, cần đối chiếu hồ sơ.' : 'Dòng trống giữa các hồ sơ.', true);
      }
      continue;
    }
    if (!detailed && !data && !/^\d+$/.test(A.trim())) continue;
    const row = {r,A,B:display(cells['B'+r]),C:display(cells['C'+r]),F:display(cells['F'+r]),wrongDateFormat:cells['C'+r]?.wrongDateFormat};
    if (hasH) row.H = display(cells['H'+r]);
    if (detailed) for (const col of (hasH ? 'DEGH' : 'DEG')) row[col] = display(cells[col+r]);
    rows.push(row);
  }
  if (!rows.length && !issuesByAddress.size) return outcome(sheet,'empty','Không có dòng hồ sơ từ dòng 5.');

  function flag(row, kind, reason, review = false, suggestion) {
    const r = row.r, c = kind.charCodeAt(0)-64, address = kind + r;
    const existing = issuesByAddress.get(address);
    if (existing) {
      existing.reason += ' ' + reason;
      if (suggestion) existing.suggestion = suggestion;
      return;
    }
    const fill = String(cells[address]?.fill || '').toUpperCase();
    const blocked = review || r < FIRST || !fillableCols.includes(kind) ? 'review'
      : c > sheet.maxCol ? 'missing'
      : (merged[r] & (1 << (c-1))) ? 'merged'
      : sheet.protected || cells[address]?.locked ? 'locked'
      : fill === RED || (detailed && fill === '#FF0000') ? 'red'
      : detailed && fill && fill !== '#FFFFFF' ? 'colored' : '';
    const text = row[kind];
    const blank = !text.trim();
    const sample = blank ? '(trống)' : text.length > 120 ? text.slice(0,117)+'…' : text;
    const issue = {r,c,address,kind,sample,reason,blocked,blank,fill};
    if (suggestion) issue.suggestion = suggestion;
    if (!blank && text.length > 120) issue.fullValue = text;
    issuesByAddress.set(address, issue);
  }
  if (detailed) checkDetailed(sheet, rows, columns, flag, issuesByAddress, {checkSerial, dateError}, docType);
  else for (const column of columns) checks[column](rows,flag);
  const issues = [...issuesByAddress.values()].sort((a,b) => a.r-b.r || a.c-b.c);
  const changes = issues.filter(issue => !issue.blocked);
  const red = issues.filter(issue => issue.blocked === 'red').length;
  const blocked = issues.length - changes.length - red;
  const reason = [blocked && (blocked + (detailed ? ' ô chỉ đối chiếu hoặc được giữ màu.' : ' ô gộp, bị khóa hoặc ngoài bảng.')),
    red && (red + ' ô đã có nền đỏ.')].filter(Boolean).join(' ');
  // Keep already-red issues in the audit, but never rewrite their backgrounds.
  const beforeHash = await highlightHash(sheet,issues);
  const base = {...tabRef(sheet),signature:sheet.signature,issues,changes,beforeHash,reason};
  if (!issues.length) return {...base,status:'correct',reason:'Không phát hiện lỗi.'};
  if (!changes.length) return {...base,status:'review'};
  return {...base,status:'ready',afterHash:await highlightHash(sheet,issues,issue => !issue.blocked)};
}

const clearHash = (sheet, changes, cleared = false) => fingerprint(sheet,
  changes.map(({address}) => [address, cleared ? '' : String(sheet.cells?.[address]?.fill || '').toUpperCase()]));

export async function planClearHighlights(sheet, options = {}) {
  const {columns} = settings({...options, mode:'clear'});
  if (!/^\d/.test(sheet.name)) return outcome(sheet,'skipped','Tên tab không bắt đầu bằng số.');
  if (sheet.truncated) return outcome(sheet,'skipped','Dữ liệu vượt phạm vi kiểm tra.');
  if (!sheet.signature || !sheet.cells || !Array.isArray(sheet.merges))
    throw Error(sheet.error || 'Không đọc đủ dữ liệu để kiểm tra.');
  const issues = [];
  for (const [address, cell] of Object.entries(sheet.cells)) {
    const match = /^([ABCFH])(\d+)$/.exec(address);
    if (!match || !columns.includes(match[1]) || Number(match[2]) < FIRST ||
        String(cell.fill || '').toUpperCase() !== RED) continue;
    const r = Number(match[2]), c = match[1].charCodeAt(0)-64;
    const merged = sheet.merges.some(m => m.r1 <= r && m.r2 >= r && m.c1 <= c && m.c2 >= c);
    const blocked = c > sheet.maxCol ? 'missing' : merged ? 'merged' : sheet.protected || cell.locked ? 'locked' : '';
    const text = display(cell);
    issues.push({r,c,address,kind:match[1],sample:text.trim() ? text.slice(0,120) : '(trống)',
      reason:'Đang có nền đỏ #EA3323.', blocked, blank:!text.trim(),fill:RED});
  }
  issues.sort((a,b) => a.r-b.r || a.c-b.c);
  const changes = issues.filter(issue => !issue.blocked);
  const base = {...tabRef(sheet),signature:sheet.signature,issues,changes,
    beforeHash:await clearHash(sheet,changes), afterHash:await clearHash(sheet,changes,true),
    reason:issues.length > changes.length ? (issues.length-changes.length)+' ô gộp, bị khóa hoặc ngoài bảng.' : ''};
  return {...base,status:changes.length ? 'ready' : issues.length ? 'review' : 'correct'};
}

function selectClears({selection}) {
  if (selection !== undefined && !(selection instanceof Map)) throw Error('Danh sách ô đã chọn không hợp lệ.');
  const selected = selection && new Map([...selection].map(([id, addresses]) => {
    if (!(addresses instanceof Set)) throw Error('Danh sách ô đã chọn không hợp lệ.');
    return [id, new Set(addresses)];
  }));
  return async plan => {
    if (plan.status !== 'ready') return plan;
    const changes = plan.changes.filter(issue => !selected || selected.get(plan.id)?.has(issue.address));
    if (!changes.length) return {...plan, changes, status:'unselected'};
    const snapshot = {...plan,cells:Object.fromEntries(plan.issues.map(issue => [issue.address,{fill:issue.fill}]))};
    return {...plan,changes,beforeHash:await clearHash(snapshot,changes),afterHash:await clearHash(snapshot,changes,true)};
  };
}

export function createHighlightTask(book, key, activeSheetId) {
  const task = createCatalogTask(book,key,{
    label:'kiểm tra lỗi hồ sơ', settings, plan:planHighlights, select:selectHighlights, acceptTab:matchesTab,
    get activeSheetId() { return typeof activeSheetId === 'function' ? activeSheetId() : activeSheetId; },
    allowReadOnlyScan:true,
    read:(source,tabs,settings) => source.readHighlights(settings.detailed
      ? tabs.map(tab => ({...tab,detailed:true})) : tabs),
    write:(source,batches) => source.writeHighlights(batches),
    serialize:({r,c}) => ({r,c})
  });
  const clearTask = createCatalogTask(book,key,{
    label:'bỏ nền đỏ', settings, plan:planClearHighlights, select:selectClears, acceptTab:matchesTab,
    get activeSheetId() { return typeof activeSheetId === 'function' ? activeSheetId() : activeSheetId; },
    read:(source,tabs) => source.readHighlights(tabs),
    write:(source,batches) => source.writeHighlights(batches.map(batch => ({...batch,clear:true}))),
    serialize:({r,c}) => ({r,c}),
    verify:async (sheet, row) => (await clearHash(sheet,row.changes)) === row.afterHash
  });
  const combined = {
    ...task,
    async clearAll(options = {}) {
      if (!book.liveSync) throw Error('Bỏ nền toàn tab hiện chỉ hỗ trợ Google Sheets.');
      const {isCancelled = () => false, onProgress} = options;
      const selection = scopeSettings(options);
      return book.withCatalogBatch(async source => {
        const active = typeof activeSheetId === 'function' ? activeSheetId() : activeSheetId;
        const scoped = tabsForScope(source.tabs, selection, active);
        const tabs = scoped.filter(tab => matchesTab(tab, selection));
        if (!tabs.length) throw Error('Không có tab phù hợp với phạm vi và màu đã chọn.');
        const rows = [];
        for (let i = 0; i < tabs.length; i += MAX_TABS) {
          if (isCancelled()) break;
          const group = tabs.slice(i, i + MAX_TABS);
          onProgress?.({current:rows.length, total:tabs.length, name:group[0].name});
          try {
            await source.writeHighlights(group.map(tab => ({id:tab.id, changes:[], clear:true, whole_sheet:true})));
            rows.push(...group.map(tab => ({...tab, status:'applied', changes:[]})));
            onProgress?.({current:rows.length, total:tabs.length, name:group.at(-1).name});
          } catch (err) {
            const reason = String(err?.message || err);
            rows.push(...group.map(tab => ({...tab, status:'unknown', changes:[], reason})));
            break;
          }
        }
        const done = rows.filter(row => row.status === 'applied').length;
        const failed = rows.filter(row => row.status === 'unknown');
        return {rows, mode:'clearAll', message: failed.length
          ? `Đã bỏ nền ${done}/${tabs.length} tab. Chưa xác định kết quả của ${failed.length} tab: ${failed.map(tab => tab.name).join(', ')}. ${failed[0].reason} Hãy kiểm tra các tab này trước khi thử lại.`
          : `Đã bỏ nền ${done}/${tabs.length} tab${isCancelled() ? ' (đã dừng)' : ''}.`};
      });
    },
    async scan(options = {}) { return options.mode === 'clear' ? clearTask.scan(options) : task.scan(options); },
    async refresh(report, ids) { return (report.mode === 'clear' ? clearTask : task).refresh(report, ids); },
    async apply(report, options) { return report.mode === 'clear' ? clearTask.apply(report,options) : task.apply(report,options); }
  };
  if (!book.liveSync) return combined;

  // Applying a selection replaces the displayed results. Keep the original
  // scan so a report always covers the same findings, before or after filling.
  let snapshot = null;
  const pendingRefresh = new Set();
  return {
    ...combined,
    async scan(options) {
      snapshot = null;
      pendingRefresh.clear();
      const scannedAt = new Date().toISOString();
      const scan = await combined.scan(options);
      if (!scan.cancelled && options?.mode !== 'clear') snapshot = {...scan, scannedAt};
      return scan;
    },
    async refresh(report, ids) {
      if (!snapshot || report.mode === 'clear') return combined.refresh(report, ids);
      // Sau lỗi đọc, chờ kiểm tra lại đủ các sheet đã sửa rồi mới cho tạo Report.
      for (const id of ids) pendingRefresh.add(id);
      const next = await combined.refresh(report, ids);
      const fresh = new Map(next.rows.filter(row => ids.includes(row.id)).map(row => [row.id, row]));
      for (const id of fresh.keys()) pendingRefresh.delete(id);
      snapshot = {...snapshot, rows:snapshot.rows.map(row => fresh.get(row.id) || row)};
      return next;
    },
    async createReport() {
      if (!snapshot) throw Error('Hãy quét lỗi trước khi tạo tab Report.');
      if (snapshot.readOnly) throw Error('Google Sheet đang ở chế độ chỉ đọc.');
      if (pendingRefresh.size) throw Error('Hãy kiểm tra lại các sheet đã sửa trước khi tạo tab Report.');
      return book.createIssueReport(key, buildIssueReport(snapshot));
    }
  };
}
