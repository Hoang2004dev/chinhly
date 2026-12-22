// Logic của màn hình "Kiểm tra lỗi hồ sơ": lọc, chọn và theo dõi lỗi đã sửa.
export const KINDS = Object.freeze({
  A: ['STT', 'Bắt đầu từ 1, mỗi hồ sơ tiếp theo tăng 1.'],
  B: ['Số, ký hiệu', 'Không trống, không trùng, không lùi số. Ví dụ 441, 441a, 123/QĐ.'],
  C: ['Ngày tháng', 'Ngày có thật, ghi ngày/tháng/năm. Ví dụ 2/12/2022.'],
  F: ['Tờ số', 'Một tờ (3) hoặc một khoảng (4-6), không nhảy, không trùng tờ.'],
});
export const BLOCKED = Object.freeze({ red: 'Đã có nền đỏ', locked: 'Ô bị khóa', merged: 'Ô gộp', missing: 'Ngoài bảng' });
const PROBLEMS = ['error', 'skipped', 'changed', 'unknown', 'cancelled'];

const fold = s => String(s ?? '').toLocaleLowerCase('vi').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');

/** Các ô tô/bỏ màu được của một sheet. */
export const fillable = row => (row.status === 'ready' ? row.changes : []);
export const problemRows = rows => rows.filter(r => PROBLEMS.includes(r.status));

export function kindCounts(rows) {
  const count = { all: 0, A: 0, B: 0, C: 0, F: 0, blank: 0 };
  for (const row of rows) for (const issue of row.issues || []) {
    count.all++;
    count[issue.kind]++;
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
    const issues = (row.issues || []).filter(i => (kind === 'all' || (kind === 'blank' ? i.blank : i.kind === kind))
      && (whole || fold(`${i.address} ${i.sample} ${i.reason}`).includes(q)));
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

/** Lỗi kế tiếp hoặc trước đó, tự sang sheet khác. Trả về null khi đã hết. */
export function stepIssue(rows, current, dir) {
  const list = rows.flatMap(row => (row.issues || []).map(issue => ({ row, issue })));
  if (!list.length) return null;
  const at = list.findIndex(x => x.row.id === current?.id && x.issue.address === current.address);
  if (at >= 0) return list[at + dir] || null;
  // Lỗi đang xem đã được sửa: tìm tiếp từ đúng vị trí cũ trong sheet.
  const index = rows.findIndex(r => r.id === current?.id);
  if (index < 0) return list[0];
  const order = x => rows.indexOf(x.row) - index || x.issue.r - current.r || x.issue.c - current.c;
  return dir > 0 ? list.find(x => order(x) > 0) || null : list.findLast(x => order(x) < 0) || null;
}

/** Nội dung các cột được kiểm tra; đổi nghĩa là cần kiểm tra lại sheet. */
export function auditSignature(model) {
  if (!model?.cells) return '';
  const parts = [model.maxRow];
  for (let r = 5; r <= Math.min(model.maxRow, 100000); r++) {
    for (const c of 'ABCDEFGH') {
      const cell = model.cells[c + r];
      if (cell?.text || cell?.style?.fill) parts.push(c + r + '=' + (cell.text ?? '') + '|' + (cell.style?.fill || ''));
    }
  }
  return parts.join('\n');
}

const clean = s => String(s ?? '').replace(/[\t\r\n]+/g, ' ');
/** Danh sách dán được thẳng vào Excel hoặc tin nhắn. */
export function issueText(groups) {
  return ['Sheet\tÔ\tCột\tGiá trị\tLỗi', ...groups.flatMap(({ row, issues }) =>
    issues.map(i => [row.name, i.address, KINDS[i.kind][0], i.fullValue ?? i.sample, i.reason].map(clean).join('\t')))].join('\n');
}
