// Comment nhanh đi kèm nút “Đánh dấu”: tô màu thì thêm comment, bỏ màu thì xóa hoặc Resolve.
import { applyReviewerPrefix } from './cell-comments.js';

const MAX_TEXT = 200, MAX_USED = 30;
export const QUICK_COMMENT_PRESETS = Object.freeze(['❌', '⚠️', '❓', 'Kiểm tra lại', '❌ Sai', '⚠️ Thiếu']
  .map(value => Object.freeze({ value, label: value })));
export const QUICK_COMMENT_CLEAR = Object.freeze([
  Object.freeze({ value: 'delete', label: 'Xóa' }),
  Object.freeze({ value: 'resolve', label: 'Resolve' }),
]);

const clean = text => String(text ?? '').replace(/\s+/g, ' ').trim().slice(0, MAX_TEXT).trim();

/** used: các nội dung từng cấu hình, để bỏ dấu vẫn nhận ra comment nhanh tạo trước khi đổi chữ. */
export function normalizeQuickComment(value) {
  const text = clean(value?.text) || 'Kiểm tra lại';
  const old = Array.isArray(value?.used) ? value.used.filter(t => typeof t === 'string').map(clean).filter(Boolean) : [];
  return {
    on: value?.on === true,
    text,
    clear: value?.clear === 'resolve' ? 'resolve' : 'delete',
    used: [...new Set([text, ...old])].slice(0, MAX_USED),
  };
}

/** Comment có đúng là nội dung nhanh hay không, bỏ qua tên người kiểm tra “[Lan] ” ở đầu. */
export function isQuickText(content, texts) {
  const body = clean(content);
  return texts.includes(body) || texts.includes(body.replace(/^\[[^\]]+\]\s+/, ''));
}

/** Các thao tác bình luận Google cần chạy sau khi ô được đánh dấu (marked) hoặc bỏ dấu. */
export function planQuickComment(cell, { r, c }, marked, settings, reviewerName = '') {
  // Chỉ đụng vào comment do app tạo, không động đến comment người khác viết.
  const mine = (cell?.comments || []).filter(t => t.headPost?.author?.me);
  if (marked) {
    const same = mine.filter(t => isQuickText(t.headPost.content, [settings.text]));
    if (same.some(t => t.status !== 'RESOLVED')) return [];
    if (same.length) return [{ kind: 'reopen', commentId: same.at(-1).commentId }];
    return [{ kind: 'insert', r, c, content: applyReviewerPrefix(settings.text, reviewerName) }];
  }
  return mine
    .filter(t => t.status !== 'RESOLVED' && isQuickText(t.headPost.content, settings.used))
    .map(t => {
      // Đã có người trả lời thì chỉ Resolve để không mất nội dung trao đổi.
      const discussed = t.replies?.some(p => !p.deleted && String(p.content || '').trim());
      return { kind: settings.clear === 'resolve' || discussed ? 'resolve' : 'delete', commentId: t.commentId };
    });
}
