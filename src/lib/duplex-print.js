// In sheet hai mặt: lọc tab theo màu, xuất PDF từng tab theo thứ tự sheet,
// ghép thành một PDF và chèn trang trắng sau mỗi hồ sơ lẻ trang để hồ sơ kế tiếp
// luôn bắt đầu ở mặt trước của tờ giấy mới.

/** Nhóm màu tab, theo thứ tự hiển thị. */
export const DUPLEX_FILTERS = Object.freeze([
  { value: 'all', label: 'Tất cả', dot: null },
  { value: 'red', label: 'Đỏ', dot: '#dc2626' },
  { value: 'orange', label: 'Cam', dot: '#f97316' },
  { value: 'yellow', label: 'Vàng', dot: '#facc15' },
  { value: 'green', label: 'Xanh lá', dot: '#16a34a' },
  { value: 'blue', label: 'Xanh dương', dot: '#2563eb' },
  { value: 'purple', label: 'Tím', dot: '#7e22ce' },
  { value: 'pink', label: 'Hồng', dot: '#ec4899' },
  { value: 'gray', label: 'Xám', dot: '#9ca3af' },
  { value: 'black', label: 'Đen', dot: '#000000' },
  { value: 'white', label: 'Trắng / không màu', dot: '#ffffff' },
  { value: 'other', label: 'Khác', dot: 'transparent' },
]);

export const DUPLEX_SPEED_MODES = Object.freeze([
  { value: 4, label: 'Nhanh', hint: 'Phù hợp với hầu hết máy' },
  { value: 2, label: 'Vừa', hint: 'Nhẹ máy hơn' },
  { value: 1, label: 'An toàn', hint: 'Xuất từng sheet; dùng khi máy yếu hoặc Google báo quá tải' },
]);

export const DUPLEX_CONCURRENCY = 4;
export const DUPLEX_STAGGER_MS = 120;
export const DUPLEX_PAUSE_MS = 0;
export const DUPLEX_STOPPED = 'Đã dừng theo yêu cầu.';
const RATE_LIMIT_RETRIES = 3;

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
 * cache (Map id -> bytes) giữ PDF đã xuất để lần thử lại chỉ xuất phần còn thiếu.
 */
export async function exportDuplexBatch(selected, exportOne, options = {}) {
  const {
    concurrency = DUPLEX_CONCURRENCY,
    staggerMs = DUPLEX_STAGGER_MS,
    rateLimitPauseMs = 2500,
    cache = new Map(),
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
  let exportedNow = 0;
  const startedAt = Date.now();

  async function runOne(idx) {
    const tab = selected[idx];
    if (cache.has(tab.id)) {
      parts[idx] = { name: tab.name, bytes: cache.get(tab.id) };
      doneCount++;
      onProgress({ done: doneCount, total, tab, elapsedMs: Date.now() - startedAt, etaMs: 0, throttled });
      return;
    }
    let throttleTries = 0;
    while (true) {
      // Chờ theo nhịp ngắn để nút Dừng phản hồi ngay; sheet khác đã lỗi hẳn thì không thử tiếp.
      for (let wait; (wait = cooldownUntil - Date.now()) > 0 && !isCancelled() && !fatalError;) await sleep(Math.min(500, wait));
      if (fatalError) return;
      if (isCancelled()) throw Error(DUPLEX_STOPPED);
      try {
        const bytes = await exportOne(tab, idx);
        parts[idx] = { name: tab.name, bytes };
        cache.set(tab.id, bytes);
        doneCount++;
        exportedNow++;
        const elapsedMs = Date.now() - startedAt;
        const avgMs = elapsedMs / exportedNow;
        const etaMs = doneCount < total ? avgMs * (total - doneCount) : 0;
        onProgress({ done: doneCount, total, tab, elapsedMs, etaMs, throttled });
        return;
      } catch (err) {
        if (throttleTries < RATE_LIMIT_RETRIES && isRateLimitError(err) && !isCancelled()) {
          throttleTries++;
          throttled = true;
          activeLimit = 1;
          cooldownUntil = Math.max(cooldownUntil, Date.now() + rateLimitPauseMs * throttleTries);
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
  if (isCancelled()) throw Error(DUPLEX_STOPPED);
  if (fatalError) throw fatalError;
  return parts;
}

export function normalizeColor(color) {
  return String(color || '').trim().toUpperCase();
}

/** Xếp mã màu bất kỳ vào một nhóm trong DUPLEX_FILTERS theo sắc độ. */
export function colorType(color) {
  const c = normalizeColor(color);
  if (!c || c === '#FFFFFF') return 'white';
  const match = /^#([\dA-F]{2})([\dA-F]{2})([\dA-F]{2})$/.exec(c);
  if (!match) return 'other';
  const [r, g, b] = match.slice(1).map(n => parseInt(n, 16));
  const max = Math.max(r, g, b), diff = max - Math.min(r, g, b);
  if (max <= 30) return 'black';
  if (diff <= 15) return 'gray';
  const sector = max === r ? ((g - b) / diff + 6) % 6 : max === g ? (b - r) / diff + 2 : (r - g) / diff + 4;
  const hue = sector * 60;
  // Đỏ rất nhạt nhìn ra màu hồng.
  if (hue < 15 || hue >= 345) return max + max - diff >= 380 ? 'pink' : 'red';
  if (hue < 42) return 'orange';
  if (hue < 68) return 'yellow';
  if (hue < 165) return 'green';
  if (hue < 255) return 'blue';
  return hue < 290 ? 'purple' : 'pink';
}

/** Chỉ in sheet có tên bắt đầu bằng số (số hộp - số hồ sơ). */
export function isPrintableName(name) {
  return /^\d/.test(String(name ?? ''));
}

/** Giữ đúng thứ tự sheet, gồm cả sheet ẩn; gắn loại màu cho từng tab. */
export function printableTabs(tabs, { includeNonNumeric = false } = {}) {
  return (tabs || [])
    .filter(t => includeNonNumeric || isPrintableName(t.name))
    .map(t => ({ ...t, color: normalizeColor(t.color), colorType: colorType(t.color) }));
}

export function countByColor(tabs) {
  const count = Object.fromEntries(DUPLEX_FILTERS.map(f => [f.value, 0]));
  count.all = tabs.length;
  for (const t of tabs) count[t.colorType]++;
  return count;
}

export function filterTabs(tabs, filter = 'red', query = '') {
  const q = String(query).trim().toLowerCase();
  return tabs.filter(t => (filter === 'all' || t.colorType === filter) && (!q || t.name.toLowerCase().includes(q)));
}

/** Bỏ các sheet thuộc nhóm màu người dùng không muốn in. */
export function excludeColors(tabs, excluded) {
  return tabs.filter(t => !excluded.has(t.colorType));
}

/** Kiểm tra tên/vị trí sheet chưa đổi giữa lúc chọn và lúc xuất. */
export function verifySelection(selected, freshTabs, { includeNonNumeric = false } = {}) {
  const byId = new Map(freshTabs.map(t => [t.id, t]));
  for (const tab of selected) {
    const now = byId.get(tab.id);
    if (!now) throw Error('Không tìm thấy sheet: ' + tab.name + '. Hãy tải lại danh sách.');
    if (now.name !== tab.name) throw Error('Tên sheet đã thay đổi: ' + tab.name + '. Hãy tải lại danh sách.');
    if (!includeNonNumeric && !isPrintableName(now.name)) throw Error('Sheet không bắt đầu bằng số: ' + now.name);
  }
  return selected.map(tab => ({ ...tab, ...printableTabs([byId.get(tab.id)], { includeNonNumeric })[0] }));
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
    // Chờ onPart để giao diện kịp vẽ và nhận lệnh Dừng giữa các hồ sơ.
    await onPart(entry);
  }
  const totalPages = out.getPageCount();
  if (entries.length !== parts.length || totalPages !== originalPages + blankPages || totalPages % 2 !== 0) {
    throw Error('Kết quả không khớp số lượng hồ sơ.');
  }
  return { bytes: await out.save(), entries, originalPages, blankPages, totalPages, sheets: totalPages / 2 };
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

/** Ghi chú sau khi lưu PDF, chỉ gồm điều người dùng cần biết. colors = null: không đổi màu. */
export function duplexColorNotes(colors, { local = false } = {}) {
  if (!colors) return [];
  const notes = [];
  if (colors.cleared.length) {
    notes.push(`Đã bỏ màu đỏ của ${colors.cleared.length} sheet.` + (local ? ' Nhấn Ctrl+S để lưu thay đổi này vào tệp Excel.' : ''));
  }
  if (colors.kept.length) notes.push(`Giữ nguyên màu vì sheet đã được đổi màu trong lúc xuất: ${colors.kept.join(', ')}.`);
  if (colors.skipped.length) notes.push(`Không đổi màu vì sheet đã đổi tên hoặc bị xóa: ${colors.skipped.join(', ')}.`);
  return notes;
}
