import { createCatalogTask, fingerprint, outcome, tabRef } from './catalog-batch.js';

const FIRST = 5;
const COLUMNS = ['A','B','C','F'];
const RED = '#EA3323';
const display = cell => String(cell?.text ?? '');
const normalizedDigits = digits => digits.replace(/^0+(?=\d)/, '');

function settings({scope = 'all', columns = COLUMNS} = {}) {
  if (!Array.isArray(columns) || !columns.length) throw Error('Hãy chọn ít nhất một cột để kiểm tra.');
  if (!columns.every(c => COLUMNS.includes(c))) throw Error('Chỉ có thể kiểm tra cột A, B, C và F.');
  if (scope !== 'current' && scope !== 'all') throw Error('Phạm vi quét không hợp lệ.');
  return {scope, columns:[...new Set(columns)]};
}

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
  // Match by the leading number, independently of suffix and zero padding.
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
    if (!/^\d+$/.test(parts[0]) || parts.some(part => !part)) {
      flag(row, 'B', 'Cần ghi số hoặc số/ký hiệu, ví dụ 123 hoặc 123/QĐ.');
      continue;
    }
    const number = normalizedDigits(parts[0]);
    const original = first.get(number);
    if (original) {
      if (!original.duplicate) {
        flag(original.row, 'B', 'Trùng số ' + number + ' với B' + row.r + '.');
        original.duplicate = true;
      }
      flag(row, 'B', 'Trùng số ' + number + ' với B' + original.row.r + '.');
    } else {
      first.set(number, {row, duplicate:false});
      if (previous && (number.length < previous.number.length ||
          (number.length === previous.number.length && number < previous.number))) {
        flag(row, 'B', 'Số ' + number + ' nhỏ hơn ' + previous.number + ' ở B' + previous.r + '.');
      }
    }
    previous = {number, r:row.r};
  }
}

function checkDates(rows, flag) {
  for (const row of rows) {
    if (!row.C.trim()) {
      flag(row, 'C', 'Thiếu ngày tháng.');
      continue;
    }
    const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(row.C);
    if (!m || row.wrongDateFormat) {
      flag(row, 'C', 'Cần đúng định dạng dd/mm/yyyy, ví dụ 05/09/2024.');
      continue;
    }
    const day = Number(m[1]), month = Number(m[2]), year = Number(m[3]);
    const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
    const days = [0,31,leap ? 29 : 28,31,30,31,30,31,31,30,31,30,31];
    if (!year || !days[month] || day < 1 || day > days[month])
      flag(row, 'C', 'Ngày không tồn tại trên lịch.');
  }
}

function checkFolios(rows, flag) {
  let previous = null;
  for (const row of rows) {
    const text = row.F.trim();
    const match = /^(\d+)(?:\s*[-–—]\s*(\d+))?$/.exec(text);
    if (!match) {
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
        flag(row, 'F', `Số tờ trùng hoặc lùi so với F${previous.r}. Cần bắt đầu từ tờ ${expected}.`);
      } else {
        const missing = start === expected + 1n ? expected : `${expected}-${start - 1n}`;
        flag(row, 'F', `Khuyết tờ ${missing} sau F${previous.r}.`);
      }
    }
    previous = {end, r:row.r};
  }
}

const checks = {A:checkSerial, B:checkSymbols, C:checkDates, F:checkFolios};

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
  const {columns} = settings(options);
  const skip = reason => outcome(sheet,'skipped',reason);
  if (!/^\d/.test(sheet.name)) return skip('Tên tab không bắt đầu bằng số.');
  if (sheet.truncated) return skip('Dữ liệu vượt phạm vi kiểm tra.');
  if (!sheet.signature || !sheet.cells || !Array.isArray(sheet.merges))
    throw Error(sheet.error || 'Không đọc đủ dữ liệu để kiểm tra.');
  const {cells} = sheet;
  let last = 0;
  for (const address in cells) {
    if (/^[B-H]\d+$/.test(address) && display(cells[address]).trim())
      last = Math.max(last, Number(address.slice(1)));
  }
  if (last > 100000) return skip('Có dữ liệu sau dòng 100.000.');
  const merged = new Uint8Array(last + 1);
  for (const m of sheet.merges) {
    let mask = 0;
    for (let c = m.c1; c <= Math.min(8,m.c2); c++) mask |= 1 << (c-1);
    if (mask) for (let r = Math.max(FIRST,m.r1); r <= Math.min(last,m.r2); r++) merged[r] |= mask;
  }
  // Do not let the selected columns change the set of records being reviewed.
  // Ignore separator rows, merged section titles and a pre-numbered empty tail.
  const rows = [];
  for (let r = FIRST; r <= last; r++) {
    const A = display(cells['A'+r]);
    if (!/^\d+$/.test(A.trim()) && !['B','C','D','E','F','H'].some(col =>
        !(merged[r] & (1 << (col.charCodeAt(0)-65))) && display(cells[col+r]).trim())) continue;
    rows.push({r,A,B:display(cells['B'+r]),C:display(cells['C'+r]),F:display(cells['F'+r]),wrongDateFormat:cells['C'+r]?.wrongDateFormat});
  }
  if (!rows.length) return outcome(sheet,'empty','Không có dòng hồ sơ từ dòng 5.');

  const issuesByAddress = new Map();
  function flag(row, kind, reason) {
    const r = row.r, c = kind.charCodeAt(0)-64, address = kind + r;
    const existing = issuesByAddress.get(address);
    if (existing) {
      existing.reason += ' ' + reason;
      return;
    }
    const fill = String(cells[address]?.fill || '').toUpperCase();
    const blocked = c > sheet.maxCol ? 'missing'
      : (merged[r] & (1 << (c-1))) ? 'merged'
      : sheet.protected || cells[address]?.locked ? 'locked'
      : fill === RED ? 'red' : '';
    const text = row[kind];
    const blank = !text.trim();
    const sample = blank ? '(trống)' : text.length > 120 ? text.slice(0,117)+'…' : text;
    issuesByAddress.set(address,{r,c,address,kind,sample,reason,blocked,blank,fill});
  }
  for (const column of columns) checks[column](rows,flag);
  const issues = [...issuesByAddress.values()].sort((a,b) => a.r-b.r || a.c-b.c);
  const changes = issues.filter(issue => !issue.blocked);
  const red = issues.filter(issue => issue.blocked === 'red').length;
  const blocked = issues.length - changes.length - red;
  const reason = [blocked && (blocked + ' ô gộp, bị khóa hoặc ngoài bảng.'),
    red && (red + ' ô đã có nền đỏ.')].filter(Boolean).join(' ');
  // Keep already-red issues in the audit, but never rewrite their backgrounds.
  const beforeHash = await highlightHash(sheet,issues);
  const base = {...tabRef(sheet),signature:sheet.signature,issues,changes,beforeHash,reason};
  if (!issues.length) return {...base,status:'correct',reason:'Không phát hiện lỗi.'};
  if (!changes.length) return {...base,status:'review'};
  return {...base,status:'ready',afterHash:await highlightHash(sheet,issues,issue => !issue.blocked)};
}

export function createHighlightTask(book, key, activeSheetId) {
  return createCatalogTask(book,key,{
    label:'kiểm tra lỗi hồ sơ', settings, plan:planHighlights, select:selectHighlights,
    get activeSheetId() { return typeof activeSheetId === 'function' ? activeSheetId() : activeSheetId; },
    read:(source,tabs) => source.readHighlights(tabs),
    write:(source,batches) => source.writeHighlights(batches),
    serialize:({r,c}) => ({r,c})
  });
}
