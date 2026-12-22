/** Logic thuần cho SelectMenu, tách khỏi DOM để kiểm thử trực tiếp. */

export const SEARCH_THRESHOLD = 10;

/** Bỏ dấu và hoa/thường để gõ "muc luc" vẫn tìm thấy "Mục lục". */
export function foldText(text) {
  return String(text ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[đĐ]/g, 'd').toLowerCase();
}

export function filterOptions(options, query) {
  const q = foldText(query).trim();
  return q ? options.filter(o => foldText(o.label).includes(q)) : options;
}

/** Mục chọn được kế tiếp theo hướng delta, bỏ qua mục bị khóa; giữ nguyên nếu đã hết. */
export function stepOption(options, index, delta) {
  for (let i = index + delta; i >= 0 && i < options.length; i += delta) if (!options[i].disabled) return i;
  return index;
}

/** Gõ chữ khi danh sách không có ô tìm kiếm: nhảy tới mục kế tiếp bắt đầu bằng chuỗi đã gõ. */
export function typeaheadOption(options, index, text) {
  const q = foldText(text);
  if (!q) return index;
  // Gõ thêm ký tự thì vẫn xét mục hiện tại; ký tự đầu tiên thì chuyển sang mục sau.
  const start = q.length > 1 ? Math.max(index, 0) : index + 1;
  for (let n = 0; n < options.length; n++) {
    const i = (start + n) % options.length;
    if (!options[i].disabled && foldText(options[i].label).startsWith(q)) return i;
  }
  return index;
}
