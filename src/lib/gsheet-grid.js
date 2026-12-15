import { LIMIT, addr, expandMergedRange, intersectMerges, mergeIndex } from './grid-model.js';

function gridSize(sheet, axis) {
  return axis === 'rows' ? sheet.gridRows ?? sheet.maxRow : sheet.gridCols ?? sheet.maxCol;
}

function checkIndex(n, max) {
  if (!Number.isSafeInteger(n) || n < 1 || n > max) throw Error('Vị trí nằm ngoài lưới Google Sheet.');
}

// repeatCell can cover rectangles, including an entire multi-row selection in one request.
// Split around gaps so unrelated cells in a noncontiguous selection keep their format.
function formatOperations(points) {
  const operations = [], previous = new Map();
  let run;
  function finishRun() {
    if (!run) return;
    const { format, signature, r, c1, c2 } = run;
    const key = c1 + ':' + c2 + ':' + signature;
    const priorRange = previous.get(key);
    if (priorRange?.r2 === r - 1) {
      priorRange.r2 = r;
    } else {
      const range = { r1: r, r2: r, c1, c2 };
      operations.push({ kind: 'format', range, format });
      previous.set(key, range);
    }
  }
  for (const { r, c, format } of points) {
    const signature = JSON.stringify(format);
    if (run && run.r === r && run.c2 + 1 === c && run.signature === signature) {
      run.c2 = c;
    } else {
      finishRun();
      run = { r, c1: c, c2: c, format, signature };
    }
  }
  finishRun();
  return operations;
}

export function formatPlan(sheet, changes) {
  if (changes.length > LIMIT) throw Error('Mỗi thao tác tối đa 50.000 ô.');
  const cells = new Map();
  for (const { r, c, format, value } of changes) {
    checkIndex(r, gridSize(sheet, 'rows'));
    checkIndex(c, gridSize(sheet, 'cols'));
    if (value !== undefined || !format || !Object.keys(format).length) {
      throw Error('Hãy gửi thay đổi nội dung và thay đổi định dạng Google Sheet thành các thao tác riêng.');
    }
    const key = addr(r, c);
    cells.set(key, { r, c, format: { ...cells.get(key)?.format, ...format } });
  }
  const after = [...cells.values()].sort((a, b) => a.r - b.r || a.c - b.c);
  const before = after.map(({ r, c, format }) => {
    const entered = sheet.cells[addr(r, c)]?.enteredFormat;
    const previous = {};
    for (const field of Object.keys(format)) {
      const key = field === 'wrap' ? 'wrapMode' : field;
      previous[key] = entered?.[key] ?? null;
    }
    return { r, c, format: previous };
  });
  return { operations: formatOperations(after), inverse: formatOperations(before) };
}

function groupedDimensions(axis, sizes, kind) {
  const operations = [];
  for (const [index, pixels] of [...sizes].sort(([a], [b]) => a - b)) {
    const last = operations[operations.length - 1];
    if (last && last.start + last.count === index && last.pixels === pixels) {
      last.count++;
    } else {
      const op = { kind, axis, start: index, count: 1 };
      if (kind === 'resize') op.pixels = pixels;
      operations.push(op);
    }
  }
  return operations;
}

export function layoutPlan(sheet, options) {
  const operations = [], inverse = [];
  let reversible = true;
  for (const axis of ['rows', 'cols']) {
    const sizes = new Map(), automatic = new Map(), before = new Map();
    const stored = axis === 'rows' ? sheet.pixelHeights ?? sheet.heights : sheet.pixelWidths ?? sheet.widths;
    function remember(index) {
      checkIndex(index, gridSize(sheet, axis));
      const size = stored?.[index];
      if (size > 0) before.set(index, size);
      else reversible = false;
    }
    for (const [key, value] of Object.entries(options?.[axis] ?? {})) {
      const index = Number(key);
      remember(index);
      if (!Number.isFinite(value) || value < 1) throw Error('Kích thước hàng/cột không hợp lệ.');
      sizes.set(index, Math.round(value));
    }
    if (axis === 'rows') {
      for (const index of options?.autoRows ?? []) {
        remember(index);
        automatic.set(index, undefined);
      }
    }
    operations.push(...groupedDimensions(axis, sizes, 'resize'), ...groupedDimensions(axis, automatic, 'autofit'));
    inverse.push(...groupedDimensions(axis, before, 'resize'));
  }
  if (!operations.length) throw Error('Chưa chọn hàng hoặc cột Google Sheet để chỉnh kích thước.');
  return { operations, inverse: reversible ? inverse : null };
}

export function dimensionPlan(sheet, axis, options) {
  const size = gridSize(sheet, axis);
  const { action, start, count } = options ?? {};
  checkIndex(count, size);
  if (action === 'delete') {
    checkIndex(start, size - count + 1);
    if (count === size) throw Error('Google Sheet phải có ít nhất một hàng và một cột.');
    return { operations: [{ kind: 'delete', axis, start, count }] };
  }
  if (action !== 'insert') throw Error('Thao tác hàng/cột Google Sheet không hợp lệ.');
  checkIndex(start, size + 1);
  if (start === size + 1) return { operations: [{ kind: 'append', axis, count }] };

  const template = axis === 'rows' ? options.templateRow : options.templateCol;
  const inheritBefore = start > 1 && template < start;
  const operations = [];
  // insertDimension requires endIndex within the current grid even for insertion.
  let remaining = count, available = size - start + 1;
  while (remaining > 0) {
    const length = Math.min(available, remaining);
    operations.push({ kind: 'insert', axis, start, count: length, inheritBefore });
    available += length;
    remaining -= length;
  }
  return { operations };
}

export function mergePlan(sheet, range, mode) {
  if (!['merge', 'unmerge'].includes(mode)) throw Error('Thao tác gộp ô không hợp lệ.');
  const rows = gridSize(sheet, 'rows'), cols = gridSize(sheet, 'cols');
  checkIndex(range?.r1, rows);
  checkIndex(range?.r2, rows);
  checkIndex(range?.c1, cols);
  checkIndex(range?.c2, cols);
  if (range.r1 > range.r2 || range.c1 > range.c2) throw Error('Vùng gộp ô không hợp lệ.');
  const index = mergeIndex(sheet.merges);
  const box = mode === 'merge' ? expandMergedRange(range, index, rows, cols) : range;
  const { r1, r2, c1, c2 } = box;
  const merges = intersectMerges(index, r1, r2, c1, c2);
  const operations = merges.map(range => ({ kind: 'unmerge', range }));
  if (mode === 'merge') {
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > LIMIT) throw Error('Mỗi thao tác tối đa 50.000 ô.');
    if ((r1 === r2 && c1 === c2) || merges.some(m => m.r1 === r1 && m.r2 === r2 && m.c1 === c1 && m.c2 === c2)) {
      return { operations: [] };
    }
    operations.push({ kind: 'merge', range: box });
  }
  return { operations };
}

export function notePlan(sheet, { r, c, note } = {}) {
  checkIndex(r, gridSize(sheet, 'rows'));
  checkIndex(c, gridSize(sheet, 'cols'));
  const raw = note == null ? '' : String(note);
  const next = raw.trim() ? raw : null;
  const prev = sheet.cells[addr(r, c)]?.note ?? null;
  if (prev === next) return { operations: [], inverse: null };
  const range = { r1: r, r2: r, c1: c, c2: c };
  return {
    operations: [{ kind: 'note', range, note: next }],
    inverse: [{ kind: 'note', range, note: prev }],
  };
}

export function commentPlan(sheet, op = {}) {
  const kind = op?.kind;
  if (kind === 'insert') {
    checkIndex(op.r, gridSize(sheet, 'rows'));
    checkIndex(op.c, gridSize(sheet, 'cols'));
    const content = String(op.content ?? '').trim();
    if (!content) throw Error('Nội dung cmt không được để trống.');
    return { operations: [{ kind: 'insertcomment', r: op.r, c: op.c, content: String(op.content) }], inverse: null };
  }
  if (kind === 'reply') {
    const content = String(op.content ?? '').trim();
    if (!op.commentId || !content) throw Error('Thiếu mã bình luận hoặc nội dung trả lời.');
    return { operations: [{ kind: 'addcommentreply', commentId: String(op.commentId), content: String(op.content) }], inverse: null };
  }
  if (kind === 'resolve' || kind === 'reopen') {
    if (!op.commentId) throw Error('Thiếu mã bình luận.');
    const content = String(op.content ?? '').trim() ? String(op.content) : null;
    return {
      operations: [{ kind: 'addcommentreply', commentId: String(op.commentId), action: kind === 'resolve' ? 'RESOLVE' : 'REOPEN', ...(content ? { content } : {}) }],
      inverse: null,
    };
  }
  if (kind === 'update') {
    const content = String(op.content ?? '').trim();
    if (!op.commentId || !op.postId || !content) throw Error('Thiếu thông tin sửa bình luận.');
    return { operations: [{ kind: 'updatecommentpost', commentId: String(op.commentId), postId: String(op.postId), content: String(op.content) }], inverse: null };
  }
  if (kind === 'delete') {
    if (!op.commentId) throw Error('Thiếu mã bình luận cần xóa.');
    return { operations: [{ kind: 'deletecomment', commentId: String(op.commentId) }], inverse: null };
  }
  if (kind === 'deleteReply') {
    if (!op.commentId || !op.postId) throw Error('Thiếu mã bình luận hoặc phản hồi cần xóa.');
    return { operations: [{ kind: 'deletecommentreply', commentId: String(op.commentId), postId: String(op.postId) }], inverse: null };
  }
  throw Error('Thao tác bình luận không hợp lệ.');
}
