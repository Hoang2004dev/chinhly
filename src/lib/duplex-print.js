// In sheet hai mặt: lọc tab theo màu, xuất PDF từng tab theo thứ tự sheet,
// ghép thành một PDF và chèn trang trắng sau mỗi hồ sơ lẻ trang để hồ sơ kế tiếp
// luôn bắt đầu ở mặt trước của tờ giấy mới.

export const DUPLEX_COLORS = Object.freeze({
  red: Object.freeze(['#EA3323', '#FF0000']),
  white: Object.freeze(['', '#FFFFFF']),
  green: Object.freeze(['#00FF00', '#34A853', '#00B050', '#008000']),
});

export const DUPLEX_FILTERS = Object.freeze([
  { value: 'red', label: 'Đỏ', fullLabel: 'Sheet màu đỏ', dot: '#dc2626' },
  { value: 'all', label: 'Tất cả', fullLabel: 'Tất cả sheet', dot: null },
  { value: 'white', label: 'Trắng', fullLabel: 'Sheet màu trắng', dot: '#ffffff' },
  { value: 'green', label: 'Xanh', fullLabel: 'Sheet màu xanh', dot: '#16a34a' },
  { value: 'other', label: 'Khác', fullLabel: 'Các màu khác', dot: '#eab308' },
]);

export const DUPLEX_SPEED_MODES = Object.freeze([
  { value: 4, label: 'Nhanh', hint: '4 luồng song song' },
  { value: 2, label: 'Vừa', hint: '2 luồng song song' },
  { value: 1, label: 'An toàn', hint: '1 luồng tuần tự' },
]);

export const DUPLEX_CONCURRENCY = 4;
export const DUPLEX_STAGGER_MS = 120;
export const DUPLEX_PAUSE_MS = 0;

function isRateLimitError(err) {
  const msg = String(err?.message || err || '').toLowerCase();
  return msg.includes('429') || msg.includes('giới hạn tốc độ') || msg.includes('rate limit');
}

export function formatEta(ms) {
  if (!Number.isFinite(ms) || ms <= 0) return '';
  const totalSec = Math.max(1, Math.round(ms / 1000));
  if (totalSec < 60) return `~${totalSec} giây`;
  const min = Math.floor(totalSec / 60);
  const sec = totalSec % 60;
  return sec > 0 ? `~${min} phút ${sec} giây` : `~${min} phút`;
}

/**
 * Xuất PDF nhiều sheet song song có kiểm soát, giữ đúng thứ tự sheet,
 * tự hạ luồng nếu gặp giới hạn tốc độ (429) từ Google và hỗ trợ dừng giữa chừng.
 */
export async function exportDuplexBatch(selected, exportOne, options = {}) {
  const {
    concurrency = DUPLEX_CONCURRENCY,
    staggerMs = DUPLEX_STAGGER_MS,
    rateLimitPauseMs = 2500,
    isCancelled = () => false,
    onProgress = () => {},
    sleep = ms => new Promise(r => setTimeout(r, ms)),
  } = options;

  const total = selected.length;
  if (!total) return [];

  const parts = new Array(total);
  const maxWorkers = Math.max(1, Math.min(Number(concurrency) || 1, total));
  let activeLimit = maxWorkers;
  let activeCount = 0;
  let nextIndex = 0;
  let doneCount = 0;
  let throttled = false;
  let fatalError = null;
  let cooldownUntil = 0;
  const startedAt = Date.now();

  async function runOne(idx) {
    const tab = selected[idx];
    let retriedAfterThrottle = false;
    while (true) {
      if (isCancelled()) throw Error('Đã dừng theo yêu cầu.');
      const wait = cooldownUntil - Date.now();
      if (wait > 0) await sleep(wait);
      if (isCancelled()) throw Error('Đã dừng theo yêu cầu.');
      try {
        const bytes = await exportOne(tab, idx);
        parts[idx] = { name: tab.name, bytes };
        doneCount++;
        const elapsedMs = Date.now() - startedAt;
        const avgMs = elapsedMs / doneCount;
        const etaMs = doneCount < total ? avgMs * (total - doneCount) : 0;
        onProgress({ done: doneCount, total, tab, elapsedMs, etaMs, throttled });
        return;
      } catch (err) {
        if (!retriedAfterThrottle && isRateLimitError(err) && !isCancelled()) {
          retriedAfterThrottle = true;
          throttled = true;
          activeLimit = 1;
          cooldownUntil = Math.max(cooldownUntil, Date.now() + rateLimitPauseMs);
          onProgress({ done: doneCount, total, tab, elapsedMs: Date.now() - startedAt, etaMs: 0, throttled: true });
          continue;
        }
        throw err;
      }
    }
  }

  async function worker(workerId) {
    if (workerId > 0 && staggerMs > 0) {
      await sleep(workerId * staggerMs);
    }
    while (true) {
      if (fatalError || isCancelled()) return;
      while (activeCount >= activeLimit) {
        if (fatalError || isCancelled()) return;
        await sleep(50);
      }
      if (nextIndex >= total) return;
      const idx = nextIndex++;
      activeCount++;
      try {
        await runOne(idx);
      } catch (err) {
        if (!fatalError) fatalError = err;
        return;
      } finally {
        activeCount--;
      }
    }
  }

  await Promise.all(Array.from({ length: maxWorkers }, (_, i) => worker(i)));
  if (isCancelled()) throw Error('Đã dừng theo yêu cầu.');
  if (fatalError) throw fatalError;
  return parts;
}

export function normalizeColor(color) {
  return String(color || '').trim().toUpperCase();
}

export function colorType(color) {
  const c = normalizeColor(color);
  if (DUPLEX_COLORS.red.includes(c)) return 'red';
  if (DUPLEX_COLORS.white.includes(c)) return 'white';
  if (DUPLEX_COLORS.green.includes(c)) return 'green';
  return 'other';
}

/** Chỉ in sheet có tên bắt đầu bằng số (số hộp - số hồ sơ). */
export function isPrintableName(name) {
  return /^\d/.test(String(name ?? ''));
}

/** Giữ đúng thứ tự sheet, gồm cả sheet ẩn; gắn loại màu cho từng tab. */
export function printableTabs(tabs) {
  return (tabs || [])
    .filter(t => isPrintableName(t.name))
    .map(t => ({ ...t, color: normalizeColor(t.color), colorType: colorType(t.color) }));
}

export function countByColor(tabs) {
  const count = { all: tabs.length, red: 0, white: 0, green: 0, other: 0 };
  for (const t of tabs) count[t.colorType]++;
  return count;
}

export function filterTabs(tabs, filter = 'red', query = '') {
  const q = String(query).trim().toLowerCase();
  return tabs.filter(t => (filter === 'all' || t.colorType === filter) && (!q || t.name.toLowerCase().includes(q)));
}

/** Kiểm tra tên/vị trí sheet chưa đổi giữa lúc chọn và lúc xuất. */
export function verifySelection(selected, freshTabs) {
  const byId = new Map(freshTabs.map(t => [t.id, t]));
  for (const tab of selected) {
    const now = byId.get(tab.id);
    if (!now) throw Error('Không tìm thấy sheet: ' + tab.name + '. Hãy tải lại danh sách.');
    if (now.name !== tab.name) throw Error('Tên sheet đã thay đổi: ' + tab.name + '. Hãy tải lại danh sách.');
    if (!isPrintableName(now.name)) throw Error('Sheet không bắt đầu bằng số: ' + now.name);
  }
  return selected.map(tab => ({ ...tab, ...printableTabs([byId.get(tab.id)])[0] }));
}

/**
 * Ghép PDF theo thứ tự; hồ sơ lẻ trang được chèn 1 trang trắng cùng khổ trang cuối.
 * parts: [{ name, bytes }]. Trả về bytes PDF và thống kê từng hồ sơ.
 */
export async function mergeDuplex(parts, PDFDocument, onPart = () => {}) {
  const out = await PDFDocument.create();
  const entries = [];
  let originalPages = 0, blankPages = 0;
  for (const part of parts) {
    const src = await PDFDocument.load(part.bytes);
    const pages = src.getPageCount();
    if (!pages) throw Error('Sheet không có trang PDF: ' + part.name);
    if (out.getPageCount() % 2 !== 0) throw Error('Sai vị trí bắt đầu hồ sơ: ' + part.name);
    for (const page of await out.copyPages(src, src.getPageIndices())) out.addPage(page);
    originalPages += pages;
    const blank = pages % 2 !== 0;
    if (blank) {
      const { width, height } = src.getPage(pages - 1).getSize();
      out.addPage([width, height]);
      blankPages++;
    }
    const entry = { name: part.name, pages, blank };
    entries.push(entry);
    onPart(entry);
  }
  const totalPages = out.getPageCount();
  if (entries.length !== parts.length || totalPages !== originalPages + blankPages || totalPages % 2 !== 0) {
    throw Error('Kết quả không khớp số lượng hồ sơ.');
  }
  return { bytes: await out.save(), entries, originalPages, blankPages, totalPages, sheets: totalPages / 2 };
}

export function duplexLogLine(entry) {
  return `${entry.name} | ${entry.pages} trang | ${entry.blank ? 'Thêm 1 trang trắng' : 'Không cần thêm trang trắng'}`;
}

/** Giải nén buffer nhị phân [count:u32LE]([len:u32LE][bytes])... từ Rust local_excel_pdf. */
export function unpackPdfParts(buffer, names) {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  if (bytes.byteLength < 4) throw Error('Dữ liệu PDF trả về không hợp lệ.');
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const count = view.getUint32(0, true);
  if (count !== names.length) {
    throw Error(`Số lượng PDF trả về (${count}) không khớp số sheet đã chọn (${names.length}).`);
  }
  const parts = [];
  let offset = 4;
  for (let i = 0; i < count; i++) {
    if (offset + 4 > bytes.byteLength) throw Error('Dữ liệu PDF trả về bị cắt cụt.');
    const len = view.getUint32(offset, true);
    offset += 4;
    if (offset + len > bytes.byteLength) throw Error('Dữ liệu PDF trả về bị thiếu trang.');
    parts.push({ name: names[i], bytes: bytes.subarray(offset, offset + len) });
    offset += len;
  }
  return parts;
}

export function duplexFileName(bookName, count) {
  return `IN_2_MAT - ${bookName} - ${count} HO SO.pdf`;
}

export function duplexSummary({ selected, merged, colors, nonRed = 0, redLeft }) {
  const lines = [
    'HOÀN TẤT XUẤT PDF!',
    '',
    `Số hồ sơ đã chọn: ${selected}`,
    `Số hồ sơ đã xuất: ${merged.entries.length}`,
    `Số trang gốc: ${merged.originalPages}`,
    `Trang trắng đã chèn: ${merged.blankPages}`,
    `Tổng số trang PDF: ${merged.totalPages}`,
    `Số tờ giấy in hai mặt: ${merged.sheets}`,
  ];
  if (colors) {
    lines.push(`Số sheet đỏ đã chuyển trắng: ${colors.cleared.length}`);
    lines.push(`Số sheet giữ nguyên màu: ${colors.kept.length + nonRed}`);
    if (colors.skipped.length) lines.push(`Bỏ qua (đổi tên/xóa): ${colors.skipped.length}`);
  }
  if (redLeft !== undefined) lines.push(`Số sheet đỏ còn lại theo danh sách: ${redLeft}`);
  return lines.join('\n');
}
