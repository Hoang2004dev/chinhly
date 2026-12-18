// Văn bản hiển thị cho tính năng "Chuẩn hóa định dạng mục lục" (mẫu 01-01).
export const CATALOG_COLUMN_WIDTHS = Object.freeze([46, 140, 100, 310, 110, 75, 70]);

const list = (items, max = 12) =>
  items.length > max ? items.slice(0, max).join(', ') + '…' : items.join(', ');

export function catalogFormatSummary(r) {
  const lines = [];
  const cols = r.columnCount === 8 ? 'A–H' : 'A–G';
  lines.push(r.dataRows > 0
    ? `• Bảng ${cols}: ${r.dataRows} dòng dữ liệu (hàng 5–${r.lastRow}).`
    : `• Bảng ${cols}: chưa có dòng dữ liệu.`);
  lines.push('• Hàng 1–4 in đậm; toàn bảng Times New Roman 15, căn giữa, ngắt dòng, viền mảnh đen từ hàng 4.');
  lines.push(`• Độ rộng cột A–G: ${CATALOG_COLUMN_WIDTHS.join(' / ')} px; cột từ B khóa dạng chữ (@).`);
  if (r.mergedTitleRows?.length) lines.push(`• Gộp tiêu đề hàng ${r.mergedTitleRows.join(', ')} (A:${r.columnCount === 8 ? 'H' : 'G'}).`);
  if (r.unmerged) lines.push(`• Bỏ ${r.unmerged} vùng gộp sai vị trí trong bảng.`);
  if (r.fixedCount) lines.push(`• Ghi lại ${r.fixedCount} ô thành chữ (chống lỗi ngày/số serial): ${list(r.fixedCells || [])}${r.fixedCount > (r.fixedCells?.length || 0) ? '…' : ''}.`);
  if (r.removedRows?.length) lines.push(`• Xóa ${r.removedRows.length} hàng trống giữa bảng: ${list(r.removedRows)}.`);
  if (r.trimmedRows || r.trimmedCols) lines.push(`• Cắt bỏ ${r.trimmedRows || 0} hàng và ${r.trimmedCols || 0} cột trống ngoài bảng.`);
  lines.push('• Tự giãn chiều cao hàng theo nội dung.');
  if (r.warnings?.length) {
    lines.push('', 'Lưu ý:');
    for (const w of r.warnings.slice(0, 6)) lines.push('– ' + w);
    if (r.warnings.length > 6) lines.push(`– … và ${r.warnings.length - 6} lưu ý khác.`);
  }
  return lines.join('\n');
}

export function catalogFormatDone(r) {
  const parts = [`Đã chuẩn hóa sheet ${r.sheetTitle}`];
  if (r.fixedCount) parts.push(`${r.fixedCount} ô chuyển về chữ`);
  if (r.removedRows?.length) parts.push(`xóa ${r.removedRows.length} hàng trống`);
  if (r.trimmedRows || r.trimmedCols) parts.push(`cắt ${r.trimmedRows || 0} hàng/${r.trimmedCols || 0} cột thừa`);
  return parts.join(' · ');
}
