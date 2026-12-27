// Logic của màn hình "Kiểm tra lỗi hồ sơ": lọc, chọn và theo dõi lỗi đã sửa.
export const KINDS = Object.freeze({
  A: ['STT', 'Bắt đầu từ 1, mỗi hồ sơ tiếp theo tăng 1.'],
  B: ['Số, ký hiệu', 'Không trống, không trùng, không lùi số. Ví dụ 441, 441a, 123/QĐ.'],
  C: ['Ngày tháng', 'Ngày có thật, ghi ngày/tháng/năm. Ví dụ 2/12/2022.'],
  D: ['Trích yếu', 'Loại văn bản, chính tả, mẫu hộ tịch, họ tên và trích yếu trùng.'],
  E: ['Cơ quan', 'Tên cơ quan, viết tắt UBND và địa danh.'],
  F: ['Tờ số', 'Một tờ (3) hoặc một khoảng (4-6), không nhảy, không trùng tờ.'],
  G: ['Ghi chú', 'Lý do cho ô đỏ và các lỗi phát hiện ở B, C, F.'],
  H: ['Hồ sơ kèm theo', 'Tách bằng dấu phẩy, không trùng mã số (tờ số chỉ 1 tờ có thể để trống). Ví dụ 1, 2, 3, GSK, Tờ khai.'],
});
export const DETAIL_HINTS = {
  A: 'STT, công thức, dòng trống giữa các hồ sơ và năm ở A3.',
  B: 'Số phụ, trùng, lùi, nhảy số theo từng dãy ký hiệu, phụ lục.',
  C: 'Ngày có thật, thiếu ngày tháng, lệch năm so với A3 hoặc năm chủ đạo.',
  F: 'Tờ đầu, khoảng tờ, khuyết, trùng, số vọt cao và nghi nhầm 7/8.',
  H: 'Tiêu đề H4 “Hồ sơ kèm theo”, ô trống (khi nhiều hơn 1 tờ), trùng mã số, dấu phẩy và BHYT.'
};
export const BLOCKED = Object.freeze({ review: 'Cần đối chiếu', colored: 'Đã có màu nền', red: 'Đã có nền đỏ', locked: 'Ô bị khóa', merged: 'Ô gộp', missing: 'Ngoài bảng' });
const PROBLEMS = ['error', 'skipped', 'changed', 'unknown', 'cancelled'];

const fold = s => String(s ?? '').toLocaleLowerCase('vi').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');

/** Các ô tô/bỏ màu được của một sheet. */
export const fillable = row => (row.status === 'ready' ? row.changes : []);
export const problemRows = rows => rows.filter(r => PROBLEMS.includes(r.status));

export function kindCounts(rows) {
  const count = { all: 0, A: 0, B: 0, C: 0, F: 0, blank: 0 };
  for (const row of rows) for (const issue of row.issues || []) {
    count.all++;
    count[issue.kind] = (count[issue.kind] || 0) + 1;
    if (issue.blocked === 'review') count.review = (count.review || 0) + 1;
    if (issue.blank) count.blank++;
  }
  return count;
}

/** [{ row, issues }] – chỉ gồm sheet còn lỗi khớp bộ lọc. */
export function filterIssues(rows, { kind = 'all', query = '' } = {}) {
  const q = fold(query.trim());
  const out = [];
  for (const row of rows) {
    const whole = !q || fold(row.name).includes(q);
    const issues = (row.issues || []).filter(i => (kind === 'all' || (kind === 'blank' ? i.blank : kind === 'review' ? i.blocked === 'review' : i.kind === kind))
      && (whole || fold(`${i.address} ${i.fullValue ?? i.sample} ${i.reason} ${i.suggestion || ''}`).includes(q)));
    if (issues.length) out.push({ row, issues });
  }
  return out;
}

export function selectAll(rows) {
  const next = new Map();
  for (const row of rows) {
    const cells = fillable(row);
    if (cells.length) next.set(row.id, new Set(cells.map(i => i.address)));
  }
  return next;
}

/** Bật/tắt các lỗi trong nhóm đang hiện, giữ nguyên lựa chọn khác. */
export function setSelected(selection, groups, on) {
  const next = new Map(selection);
  for (const { row, issues } of groups) {
    const allowed = new Set(fillable(row).map(i => i.address));
    const picked = new Set(next.get(row.id));
    for (const { address } of issues) if (on && allowed.has(address)) picked.add(address); else picked.delete(address);
    if (picked.size) next.set(row.id, picked); else next.delete(row.id);
  }
  return next;
}

export function countSelected(selection, groups) {
  let total = 0, chosen = 0;
  for (const { row, issues } of groups) {
    const allowed = new Set(fillable(row).map(i => i.address)), picked = selection.get(row.id);
    for (const { address } of issues) if (allowed.has(address)) { total++; if (picked?.has(address)) chosen++; }
  }
  return { total, chosen };
}

/** Sau khi kiểm tra lại một sheet: giữ các ô đã bỏ tích, chọn sẵn lỗi mới phát sinh. */
export function mergeSelection(selection, before, after) {
  const known = new Set((before.issues || []).map(i => i.address)), picked = selection.get(before.id);
  const keep = fillable(after).filter(i => picked?.has(i.address) || !known.has(i.address)).map(i => i.address);
  const next = new Map(selection);
  if (keep.length) next.set(after.id, new Set(keep)); else next.delete(after.id);
  return next;
}

// Retain empty sheets as navigation anchors after the last matching cell is fixed.
export function reviewRows(rows, groups) {
  const matching = new Map(groups.map(({row, issues}) => [row.id, issues]));
  return rows.map(row => ({...row, issues: matching.get(row.id) || []}));
}

/** Lỗi kế tiếp hoặc trước đó, tự sang sheet khác. Trả về null khi đã hết. */
export function stepIssue(rows, current, dir) {
  const index = rows.findIndex(row => row.id === current?.id);
  if (index < 0) {
    const row = rows.find(row => row.issues?.length);
    return row ? {row, issue: row.issues[0]} : null;
  }
  const issues = rows[index].issues || [];
  const at = issues.findIndex(issue => issue.address === current.address);
  const order = issue => issue.r - current.r || issue.c - current.c;
  const next = at >= 0 ? issues[at + dir] : dir > 0
    ? issues.find(issue => order(issue) > 0)
    : issues.findLast(issue => order(issue) < 0);
  if (next) return {row: rows[index], issue: next};
  for (let i = index + dir; i >= 0 && i < rows.length; i += dir) {
    const row = rows[i];
    if (row.issues?.length) return {row, issue: row.issues.at(dir > 0 ? 0 : -1)};
  }
  return null;
}

/** Nội dung các cột được kiểm tra; đổi nghĩa là cần kiểm tra lại sheet. */
export function auditSignature(model) {
  if (!model?.cells) return '';
  const parts = [model.maxRow, model.cells.A3?.text, model.cells.H4?.text];
  for (let r = 5; r <= Math.min(model.maxRow, 100000); r++) {
    for (const c of 'ABCDEFGH') {
      const cell = model.cells[c + r];
      if (cell?.text || cell?.formula || cell?.style?.fill) parts.push(c + r + '=' + (cell.text ?? '') + '|' + (cell.style?.fill || '') + '|' + (cell.formula || ''));
    }
  }
  return parts.join('\n');
}

const clean = s => String(s ?? '').replace(/[\t\r\n]+/g, ' ');
/** Danh sách dán được thẳng vào Excel hoặc tin nhắn. */
export function issueText(groups) {
  return ['Sheet\tÔ\tCột\tGiá trị\tLỗi', ...groups.flatMap(({ row, issues }) =>
    issues.map(i => [row.name, i.address, KINDS[i.kind][0], i.fullValue ?? i.sample, i.suggestion ? i.reason + ' Gợi ý: ' + i.suggestion : i.reason].map(clean).join('\t')))].join('\n');
}
