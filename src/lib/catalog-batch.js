// Chuẩn hóa nhiều tab mục lục liên tiếp ("từ tab … đến tab …") trên Google Sheets.
// Chạy tuần tự, giãn nhịp theo quota Sheets API (~60 yêu cầu đọc và 60 ghi/phút/người dùng),
// tự chờ rồi thử lại khi Google báo vượt giới hạn, cho phép dừng giữa chừng.

export const PREVIEW_PACE_MS = 1100;   // 1 lần đọc / tab
export const APPLY_PACE_MS = 1200;     // 1 đọc + 1 ghi nguyên tử / tab
export const RATE_LIMIT_WAITS = Object.freeze([20000, 40000, 60000]);
export const NETWORK_RETRY_WAITS = Object.freeze([4000, 10000]);

const CODES = ['NOT_CATALOG', 'RATE_LIMIT', 'NETWORK', 'PERMISSION', 'AUTH', 'OUTCOME_UNKNOWN'];

export function cleanError(err) {
  const text = String(err?.message || err || 'Lỗi không xác định').trim();
  for (const code of CODES) {
    if (text.startsWith(code + ':')) return { code, message: text.slice(code.length + 1).trim() };
  }
  return { code: 'ERROR', message: text };
}

/** Các tab nằm giữa hai tab (gồm cả hai đầu), giữ thứ tự sheet; tự đảo nếu chọn ngược. */
export function tabsInRange(tabs, fromId, toId, { digitsOnly = true, skipHidden = false } = {}) {
  let a = tabs.findIndex(t => t.id === fromId);
  let b = tabs.findIndex(t => t.id === toId);
  if (a < 0 || b < 0) return [];
  if (a > b) [a, b] = [b, a];
  return tabs.slice(a, b + 1).filter(t => (!digitsOnly || /^\d/.test(t.name)) && (!skipHidden || !t.hidden));
}

export function estimateSeconds(count, apply) {
  const perTab = (apply ? APPLY_PACE_MS + 1500 : PREVIEW_PACE_MS + 600) / 1000;
  return Math.max(1, Math.round(count * perTab));
}

export function formatDuration(seconds) {
  const s = Math.max(0, Math.round(seconds));
  return s < 60 ? `${s} giây` : `${Math.floor(s / 60)} phút ${String(s % 60).padStart(2, '0')} giây`;
}

/**
 * call(tab) trả về báo cáo của Rust (`CatalogFormatReport`).
 * Kết quả: [{ tab, status: 'ok'|'skipped'|'error'|'cancelled', report?, code?, message? }]
 */
export async function runCatalogBatch({
  tabs, call, apply = false, paceMs = apply ? APPLY_PACE_MS : PREVIEW_PACE_MS,
  sleep = ms => new Promise(r => setTimeout(r, ms)), isCancelled = () => false, onProgress = () => {},
}) {
  const results = [];
  let stopReason = '';
  const waitFor = async ms => {
    // Chờ theo từng nhịp ngắn để nút Dừng phản hồi ngay.
    for (let left = ms; left > 0 && !isCancelled(); left -= 500) await sleep(Math.min(500, left));
  };
  for (let i = 0; i < tabs.length; i++) {
    const tab = tabs[i];
    if (isCancelled() || stopReason) {
      results.push({ tab, status: 'cancelled', message: stopReason || 'Đã dừng theo yêu cầu.' });
      continue;
    }
    onProgress({ phase: 'run', index: i, total: tabs.length, tab });
    let rateTries = 0, netTries = 0, result;
    while (!result) {
      try {
        result = { tab, status: 'ok', report: await call(tab) };
      } catch (err) {
        const { code, message } = cleanError(err);
        if (code === 'RATE_LIMIT' && rateTries < RATE_LIMIT_WAITS.length && !isCancelled()) {
          const ms = RATE_LIMIT_WAITS[rateTries++];
          onProgress({ phase: 'wait', index: i, total: tabs.length, tab, waitMs: ms });
          await waitFor(ms);
          if (!isCancelled()) continue;
        }
        // Đọc lỗi mạng thì thử lại; ghi lỗi mạng đã thành OUTCOME_UNKNOWN ở Rust nên không lặp lại.
        if (code === 'NETWORK' && netTries < NETWORK_RETRY_WAITS.length && !isCancelled()) {
          const ms = NETWORK_RETRY_WAITS[netTries++];
          onProgress({ phase: 'wait', index: i, total: tabs.length, tab, waitMs: ms });
          await waitFor(ms);
          if (!isCancelled()) continue;
        }
        result = { tab, status: code === 'NOT_CATALOG' ? 'skipped' : 'error', code, message };
        if (code === 'OUTCOME_UNKNOWN') stopReason = 'Đã dừng: chưa rõ Google đã áp dụng tab trước hay chưa.';
        else if (code === 'AUTH' || (code === 'PERMISSION' && /không có quyền truy cập/i.test(message))) stopReason = 'Đã dừng do lỗi quyền truy cập Google Sheet.';
        else if (code === 'RATE_LIMIT') stopReason = 'Đã dừng: Google vẫn giới hạn tốc độ sau nhiều lần chờ.';
      }
    }
    results.push(result);
    onProgress({ phase: 'done', index: i, total: tabs.length, tab, result });
    if (i < tabs.length - 1 && !isCancelled() && !stopReason) await waitFor(paceMs);
  }
  return results;
}

export function batchCounts(results) {
  const count = { ok: 0, skipped: 0, error: 0, cancelled: 0, fixed: 0, removed: 0, warnings: 0 };
  for (const r of results) {
    count[r.status]++;
    if (r.report) {
      count.fixed += r.report.fixedCount || 0;
      count.removed += r.report.removedRows?.length || 0;
      count.warnings += r.report.warnings?.length || 0;
    }
  }
  return count;
}

export function batchSummary(results, apply) {
  const c = batchCounts(results);
  const head = apply ? `Đã chuẩn hóa ${c.ok}/${results.length} sheet` : `Kiểm tra xong: ${c.ok}/${results.length} sheet hợp lệ`;
  const parts = [head];
  if (c.fixed) parts.push(`${c.fixed} ô chuyển về chữ`);
  if (c.removed) parts.push(`${c.removed} hàng trống`);
  if (c.skipped) parts.push(`${c.skipped} sheet sai mẫu (bỏ qua)`);
  if (c.error) parts.push(`${c.error} lỗi`);
  if (c.cancelled) parts.push(`${c.cancelled} chưa chạy`);
  return parts.join(' · ');
}
