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

function groupedHidden(axis, indices, hidden) {
  const sorted = [...new Set(indices)].sort((a, b) => a - b);
  const operations = [];
  for (const index of sorted) {
    const last = operations[operations.length - 1];
    if (last && last.start + last.count === index) {
      last.count++;
    } else {
      operations.push({ kind: 'hidden', axis, start: index, count: 1, hidden });
    }
  }
  return operations;
}

export function layoutPlan(sheet, options) {
  const operations = [], inverse = [];
  let reversible = true;
  let hasVisibilityRequest = false;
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
    const autoList = axis === 'rows' ? options?.autoRows : options?.autoCols;
    for (const index of autoList ?? []) {
      remember(index);
      automatic.set(index, undefined);
    }
    operations.push(...groupedDimensions(axis, sizes, 'resize'), ...groupedDimensions(axis, automatic, 'autofit'));
    inverse.push(...groupedDimensions(axis, before, 'resize'));
  }
  const colMax = gridSize(sheet, 'cols');
  if (Array.isArray(options?.hideCols)) {
    hasVisibilityRequest = true;
    const target = [...new Set(options.hideCols.map(Number))];
    for (const index of target) checkIndex(index, colMax);
    const toHide = target.filter(index => sheet.widths?.[index] !== 0);
    if (toHide.length) {
      const hiddenSet = new Set(toHide);
      let visible = 0;
      for (let c = 1; c <= colMax; c++) {
        if (sheet.widths?.[c] !== 0 && !hiddenSet.has(c)) visible++;
      }
      if (visible < 1) throw Error('Phải giữ lại ít nhất một cột hiển thị.');
      operations.push(...groupedHidden('cols', toHide, true));
      inverse.push(...groupedHidden('cols', toHide, false));
    }
  }
  if (Array.isArray(options?.showCols)) {
    hasVisibilityRequest = true;
    const target = [...new Set(options.showCols.map(Number))];
    for (const index of target) checkIndex(index, colMax);
    const toShow = target.filter(index => sheet.widths?.[index] === 0);
    if (toShow.length) {
      operations.push(...groupedHidden('cols', toShow, false));
      inverse.push(...groupedHidden('cols', toShow, true));
    }
  }
  if (!operations.length) {
    if (hasVisibilityRequest) return { operations: [], inverse: null };
    throw Error('Chưa chọn hàng hoặc cột Google Sheet để chỉnh kích thước.');
  }
  return { operations, inverse: reversible ? inverse : null };
}

export function dimensionPlan(sheet, axis, options) {
  const size = gridSize(sheet, axis);
  const { action, start, count, dest } = options ?? {};
  checkIndex(count, size);
  if (action === 'move') {
    checkIndex(start, size - count + 1);
    checkIndex(dest, size + 1);
    if (dest >= start && dest <= start + count) return { operations: [] };
    const end = start + count - 1;
    for (const m of sheet.merges || []) {
      const lo = axis === 'cols' ? m.c1 : m.r1;
      const hi = axis === 'cols' ? m.c2 : m.r2;
      const splitsSource = (lo < start && hi >= start) || (lo <= end && hi > end);
      const splitsDest = lo < dest && hi >= dest;
      if (splitsSource || splitsDest) {
        throw Error(axis === 'cols'
          ? 'Không thể di chuyển cột vì có ô gộp cắt ngang vị trí nguồn hoặc đích.'
          : 'Không thể di chuyển hàng vì có ô gộp cắt ngang vị trí nguồn hoặc đích.');
      }
    }
    return { operations: [{ kind: 'move', axis, start, count, dest }] };
  }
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

function isEmptyCell(cell) {
  return !cell.raw
    && !cell.text
    && !cell.note
    && !cell.comments?.length
    && !Object.keys(cell.style || {}).length
    && !Object.keys(cell.enteredFormat || {}).length;
}

export function canApplyOptimisticGrid(operations) {
  return Array.isArray(operations)
    && operations.length > 0
    && operations.every(op => op.kind === 'format' || op.kind === 'resize' || op.kind === 'hidden' || op.kind === 'note');
}

// Applies format, resize, and note operations directly to the local sheet snapshot so the UI
// updates in <16ms without waiting for a full sheet reload. Returns a rollback function on error.
export function applyOptimisticGrid(sheet, operations) {
  const prevCells = new Map();
  const formatKeys = new Set();
  const noteKeys = new Set();
  const patch = {};
  const changedKeys = [];
  let prevWidths = null, prevPixelWidths = null, prevHeights = null, prevPixelHeights = null;
  let dimensionsChanged = false;

  function saveCell(key) {
    if (!prevCells.has(key)) {
      prevCells.set(key, sheet.cells[key] ? structuredClone(sheet.cells[key]) : null);
    }
  }

  for (const op of operations) {
    if (op.kind === 'format') {
      const { r1, r2, c1, c2 } = op.range;
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          const key = addr(r, c);
          saveCell(key);
          formatKeys.add(key);
          const prev = sheet.cells[key];
          const nextStyle = { ...(prev?.style || {}) };
          const nextEntered = { ...(prev?.enteredFormat || {}) };
          for (const [rawField, val] of Object.entries(op.format || {})) {
            if (rawField === 'wrap' || rawField === 'wrapMode') {
              const mode = rawField === 'wrap'
                ? (val === true ? 'wrap' : val === false ? 'clip' : null)
                : (val || null);
              if (!mode) {
                delete nextEntered.wrapMode;
                if (sheet.defaultStyle?.wrapMode !== undefined) {
                  nextStyle.wrapMode = sheet.defaultStyle.wrapMode;
                  nextStyle.wrap = sheet.defaultStyle.wrapMode === 'wrap';
                } else {
                  delete nextStyle.wrapMode;
                  delete nextStyle.wrap;
                }
              } else {
                nextEntered.wrapMode = mode;
                nextStyle.wrapMode = mode;
                nextStyle.wrap = mode === 'wrap';
              }
              continue;
            }
            if (val === null || val === undefined || val === '') {
              delete nextEntered[rawField];
              if (sheet.defaultStyle?.[rawField] !== undefined) {
                nextStyle[rawField] = sheet.defaultStyle[rawField];
              } else {
                delete nextStyle[rawField];
              }
            } else {
              nextEntered[rawField] = val;
              nextStyle[rawField] = val;
            }
          }
          const candidate = {
            raw: '',
            text: '',
            formula: false,
            ...prev,
            style: nextStyle,
            enteredFormat: nextEntered,
          };
          if (isEmptyCell(candidate)) {
            delete sheet.cells[key];
            patch[key] = null;
          } else {
            sheet.cells[key] = candidate;
            patch[key] = candidate;
          }
          changedKeys.push(key);
        }
      }
    } else if (op.kind === 'note') {
      const { r1, r2, c1, c2 } = op.range;
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          const key = addr(r, c);
          saveCell(key);
          noteKeys.add(key);
          const prev = sheet.cells[key];
          if (op.note) {
            sheet.cells[key] = { raw: '', text: '', formula: false, style: {}, ...prev, note: op.note };
            patch[key] = sheet.cells[key];
          } else if (prev) {
            const copy = { ...prev };
            delete copy.note;
            if (isEmptyCell(copy)) {
              delete sheet.cells[key];
              patch[key] = null;
            } else {
              sheet.cells[key] = copy;
              patch[key] = copy;
            }
          }
          changedKeys.push(key);
        }
      }
    } else if (op.kind === 'resize') {
      dimensionsChanged = true;
      if (op.axis === 'cols') {
        if (!prevWidths) {
          prevWidths = { ...(sheet.widths || {}) };
          prevPixelWidths = sheet.pixelWidths ? { ...sheet.pixelWidths } : null;
          sheet.widths = { ...(sheet.widths || {}) };
          sheet.pixelWidths = { ...(sheet.pixelWidths || sheet.widths) };
        }
        for (let i = op.start; i < op.start + op.count; i++) {
          sheet.widths[i] = op.pixels;
          sheet.pixelWidths[i] = op.pixels;
        }
      } else if (op.axis === 'rows') {
        if (!prevHeights) {
          prevHeights = { ...(sheet.heights || {}) };
          prevPixelHeights = sheet.pixelHeights ? { ...sheet.pixelHeights } : null;
          sheet.heights = { ...(sheet.heights || {}) };
          sheet.pixelHeights = { ...(sheet.pixelHeights || sheet.heights) };
        }
        for (let i = op.start; i < op.start + op.count; i++) {
          sheet.heights[i] = op.pixels;
          sheet.pixelHeights[i] = op.pixels;
        }
      }
    } else if (op.kind === 'hidden') {
      dimensionsChanged = true;
      if (op.axis === 'cols') {
        if (!prevWidths) {
          prevWidths = { ...(sheet.widths || {}) };
          prevPixelWidths = sheet.pixelWidths ? { ...sheet.pixelWidths } : null;
          sheet.widths = { ...(sheet.widths || {}) };
          sheet.pixelWidths = { ...(sheet.pixelWidths || sheet.widths) };
        }
        for (let i = op.start; i < op.start + op.count; i++) {
          if (op.hidden) {
            if (sheet.widths[i] > 0 && !sheet.pixelWidths[i]) sheet.pixelWidths[i] = sheet.widths[i];
            sheet.widths[i] = 0;
          } else {
            sheet.widths[i] = sheet.pixelWidths?.[i] || sheet.defaultColWidth || 100;
          }
        }
      } else if (op.axis === 'rows') {
        if (!prevHeights) {
          prevHeights = { ...(sheet.heights || {}) };
          prevPixelHeights = sheet.pixelHeights ? { ...sheet.pixelHeights } : null;
          sheet.heights = { ...(sheet.heights || {}) };
          sheet.pixelHeights = { ...(sheet.pixelHeights || sheet.heights) };
        }
        for (let i = op.start; i < op.start + op.count; i++) {
          if (op.hidden) {
            if (sheet.heights[i] > 0 && !sheet.pixelHeights[i]) sheet.pixelHeights[i] = sheet.heights[i];
            sheet.heights[i] = 0;
          } else {
            sheet.heights[i] = sheet.pixelHeights?.[i] || sheet.defaultRowHeight || 21;
          }
        }
      }
    }
  }

  const nextSheet = dimensionsChanged ? { ...sheet } : sheet;

  function rollback(currentSheet) {
    const revertPatch = {};
    for (const [key, prev] of prevCells.entries()) {
      const cur = currentSheet.cells[key];
      const next = cur
        ? { ...cur }
        : { raw: '', text: '', formula: false, style: {} };
      if (formatKeys.has(key)) {
        next.style = prev?.style ? structuredClone(prev.style) : {};
        if (prev?.enteredFormat && Object.keys(prev.enteredFormat).length) {
          next.enteredFormat = structuredClone(prev.enteredFormat);
        } else {
          delete next.enteredFormat;
        }
      }
      if (noteKeys.has(key)) {
        if (prev?.note !== undefined) next.note = prev.note;
        else delete next.note;
      }
      if (isEmptyCell(next)) {
        if (cur !== undefined) {
          delete currentSheet.cells[key];
          revertPatch[key] = null;
        }
      } else {
        currentSheet.cells[key] = next;
        revertPatch[key] = next;
      }
    }
    if (prevWidths) {
      currentSheet.widths = prevWidths;
      if (prevPixelWidths) currentSheet.pixelWidths = prevPixelWidths;
      else delete currentSheet.pixelWidths;
    }
    if (prevHeights) {
      currentSheet.heights = prevHeights;
      if (prevPixelHeights) currentSheet.pixelHeights = prevPixelHeights;
      else delete currentSheet.pixelHeights;
    }
    return {
      patch: revertPatch,
      sheet: dimensionsChanged ? { ...currentSheet } : null,
    };
  }

  return { sheet: nextSheet, patch, changedKeys, dimensionsChanged, rollback };
}
