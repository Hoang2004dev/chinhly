import { position } from './grid-model.js';

function foldText(s) {
  return String(s || '')
    .toLocaleLowerCase('vi')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd');
}

/** Return true when a cell fill color is a red/coral highlight used to flag issues. */
export function isRedCellColor(hex) {
  const match = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(String(hex || '').trim());
  if (!match) return false;
  const r = parseInt(match[1], 16);
  const g = parseInt(match[2], 16);
  const b = parseInt(match[3], 16);
  return r >= 150 && r - Math.max(g, b) >= 35;
}

/** Return display author label for a CommentThread post. */
export function commentAuthorName(post) {
  const a = post?.author;
  if (!a) return 'Người dùng';
  if (a.displayName) return a.me ? `${a.displayName} (App)` : a.displayName;
  if (a.me) return 'App (Service Account)';
  return a.anonymous ? 'Ẩn danh' : 'Người dùng';
}

/** Format ISO timestamp concisely for comment cards. */
export function formatCommentTime(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return '';
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  const mo = String(d.getMonth() + 1).padStart(2, '0');
  return `${hh}:${mm} ${dd}/${mo}`;
}

/** Prepend reviewer name tag if configured and not already prefixed. */
export function applyReviewerPrefix(text, reviewerName) {
  const body = String(text ?? '');
  const who = String(reviewerName ?? '').trim();
  if (!who || !body.trim()) return body;
  const tag = `[${who}]`;
  if (body.trimStart().startsWith(tag)) return body;
  return `${tag} ${body}`;
}

const EMPTY_COMMENT_SUMMARY = Object.freeze({
  threads: Object.freeze([]),
  note: '',
  openCount: 0,
  resolvedCount: 0,
  totalCount: 0,
  hasAny: false,
  hasOpen: false,
  onlyResolved: false,
  primaryAuthor: '',
  primaryText: '',
  primaryReplyCount: 0,
  primaryTime: '',
});

/** Summarize comment threads + optional legacy note on a cell. */
export function cellCommentSummary(cell) {
  const hasThreads = Array.isArray(cell?.comments) && cell.comments.length > 0;
  const note = typeof cell?.note === 'string' && cell.note.trim() ? cell.note : '';
  if (!hasThreads && !note) return EMPTY_COMMENT_SUMMARY;
  const threads = hasThreads ? cell.comments : [];
  const openThreads = threads.filter((t) => t?.status !== 'RESOLVED');
  const resolvedThreads = threads.filter((t) => t?.status === 'RESOLVED');
  const openCount = openThreads.length + (note ? 1 : 0);
  const resolvedCount = resolvedThreads.length;
  const totalCount = threads.length + (note ? 1 : 0);
  const primary = openThreads[0] || threads[0] || null;
  return {
    threads,
    note,
    openCount,
    resolvedCount,
    totalCount,
    hasAny: totalCount > 0,
    hasOpen: openCount > 0,
    onlyResolved: totalCount > 0 && openCount === 0,
    primaryAuthor: primary ? commentAuthorName(primary.headPost) : '',
    primaryText: primary ? primary.headPost?.content || '' : note,
    primaryReplyCount: primary?.replies?.length || 0,
    primaryTime: primary ? formatCommentTime(primary.headPost?.createTime) : '',
  };
}

/** Toolbar counters don't need to build, sort or format the list of comments. */
export function countSheetComments(model) {
  const cells = model?.cells || {};
  let total = 0, open = 0;
  for (const key in cells) {
    if (!Object.hasOwn(cells, key)) continue;
    const cell = cells[key];
    const note = typeof cell?.note === 'string' && cell.note.trim();
    const threads = Array.isArray(cell?.comments) ? cell.comments : [];
    if ((!note && !threads.length) || !position(key)) continue;
    total++;
    if (note || threads.some(t => t?.status !== 'RESOLVED')) open++;
  }
  return {total, open};
}

/** Collect and filter all cell comments/notes on a sheet, sorted top-to-bottom, left-to-right. */
export function collectSheetComments(model, query = '', filter = 'all') {
  const cells = model?.cells;
  if (!cells || typeof cells !== 'object') return [];
  const items = [];
  for (const [address, value] of Object.entries(cells)) {
    if (!value?.comments?.length && !(typeof value?.note === 'string' && value.note.trim())) continue;
    const summary = cellCommentSummary(value);
    if (!summary.hasAny) continue;
    const p = position(address);
    if (!p) continue;
    const fill = value?.style?.fill || '';
    items.push({
      address,
      r: p.r,
      c: p.c,
      text: String(value?.text ?? ''),
      fill,
      isRedFill: isRedCellColor(fill),
      ...summary,
      // Keep `.note` as preview text fallback for compatibility with jump/status summaries.
      preview: summary.primaryText || summary.note,
    });
  }
  items.sort((a, b) => a.r - b.r || a.c - b.c);

  const byFilter =
    filter === 'open'
      ? items.filter((item) => item.hasOpen)
      : filter === 'resolved'
        ? items.filter((item) => item.resolvedCount > 0)
        : filter === 'red'
          ? items.filter((item) => item.isRedFill)
          : items;

  const q = foldText(query).trim();
  if (!q) return byFilter;
  const terms = q.split(/\s+/).filter(Boolean);
  return byFilter.filter((item) => {
    const threadText = item.threads
      .map((t) => [
        commentAuthorName(t.headPost),
        t.headPost?.content || '',
        ...(t.replies || []).map((rep) => `${commentAuthorName(rep)} ${rep.content || ''}`),
      ].join(' '))
      .join(' ');
    const hay = foldText(`${item.address} ${item.text} ${item.note} ${threadText}`);
    return terms.every((t) => hay.includes(t));
  });
}
