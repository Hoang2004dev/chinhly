export const WIDTHS = [55, 140, 115, 470, 120, 95, 105];
export const DEFAULT_FORM_DELETE_FROM = 'K';
export const DEFAULT_FORM_HIDE_FROM = 'H';
export const FONT_SIZE = 15;
export const HEADERS = [
  'STT',
  'Số, ký hiệu văn bản',
  'Ngày tháng văn bản',
  'Tên loại và trích yếu nội dung văn bản',
  'Tác giả văn bản',
  'Tờ số/ Trang số',
  'Ghi chú',
];
export const REPORT = 'CHINH_FORM_IN_BAO_CAO';
export const AUDIT_REPORT_TAB = 'BAO_CAO_KIEM_TRA';
export const REPORT_TABS = new Set([REPORT, AUDIT_REPORT_TAB]);
export const BLACK = { red: 0, green: 0, blue: 0 };
export const RED = { red: 1, green: 0, blue: 0 };
export const PURPLE = { red: 0.502, green: 0, blue: 0.502 };
export const YELLOW = { red: 1, green: 1, blue: 0 };

export function recordName(name) {
  return /^\s*\d+[a-z]?(?:\s*[-–—]\s*\d+(?:[.,_]\d+)?|[.,_]\d+)?(?=$|\s|\(|-|_|\.pdf$)/i.test(String(name || ''));
}

export function compareNatural(a, b) {
  const ta = String(a ?? '').split(/(\d+)/);
  const tb = String(b ?? '').split(/(\d+)/);
  const len = Math.max(ta.length, tb.length);
  for (let i = 0; i < len; i++) {
    if (i >= ta.length) return -1;
    if (i >= tb.length) return 1;
    const xa = ta[i];
    const xb = tb[i];
    const da = /^\d+$/.test(xa);
    const db = /^\d+$/.test(xb);
    if (da !== db) return da ? -1 : 1;
    if (da) {
      const na = Number(xa);
      const nb = Number(xb);
      if (na !== nb) return na - nb;
    } else {
      const la = xa.toLowerCase();
      const lb = xb.toLowerCase();
      if (la < lb) return -1;
      if (la > lb) return 1;
    }
  }
  return 0;
}

export function norm(value) {
  const s = String(value ?? '').normalize('NFD').toLowerCase().replaceAll('đ', 'd');
  return s.replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]+/g, ' ').trim();
}

export function headerMatch(rows) {
  const expected = new Set(HEADERS.map(norm));
  const scores = rows.map(row => {
    const seen = new Set((row || []).slice(0, 7).map(norm));
    let n = 0;
    for (const item of seen) {
      if (expected.has(item)) n++;
    }
    return n;
  });
  const best = scores.length ? Math.max(...scores) : 0;
  const winners = best ? scores.flatMap((n, i) => (n === best ? [i] : [])) : [];
  if (winners.length !== 1) {
    throw Error(
      winners.length
        ? 'Tiêu đề mơ hồ: ' + winners.slice(0, 20).map(i => i + 1).join(', ')
        : 'Không tìm thấy tiêu đề A:G',
    );
  }
  return [winners[0], best];
}

export function cell(rows, r, c) {
  return r >= 0 && r < rows.length && c >= 0 && c < (rows[r]?.length || 0) ? rows[r][c] : '';
}

export function has(v) {
  return v !== null && v !== undefined && (typeof v !== 'string' || Boolean(v.trim()));
}

export function rowHas(row, start = 0, stop = undefined) {
  return (row || []).slice(start, stop).some(has);
}

export function columnIndex(letters) {
  let number = 0;
  for (const letter of String(letters).toUpperCase()) {
    number = number * 26 + letter.charCodeAt(0) - 64;
  }
  return number - 1;
}

export function colToLetters(colZeroBased) {
  let n = colZeroBased + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function parseCell(text) {
  const m = /^\$?([A-Z]{1,3})\$?([1-9]\d*)$/.exec(String(text || '').trim().toUpperCase());
  if (!m) throw Error('Nhập ô hợp lệ, ví dụ E5');
  const r = Number(m[2]);
  if (r > 10000000) throw Error('Ô ngoài giới hạn');
  return [r - 1, columnIndex(m[1])];
}

export function formColumns(options = {}) {
  let defaultDelete;
  let defaultHide;
  if ('delete_cols' in options) {
    defaultDelete = options.delete_cols ? 'H' : '';
    defaultHide = '';
  } else {
    defaultDelete = DEFAULT_FORM_DELETE_FROM;
    defaultHide = DEFAULT_FORM_HIDE_FROM;
  }
  const deleteFrom = options.delete_from ?? defaultDelete;
  const hideFrom = options.hide_from ?? defaultHide;
  const columns = [];
  for (const [label, value] of [['Xóa cột', deleteFrom], ['Ẩn cột', hideFrom]]) {
    const column = String(value ?? '').trim().toUpperCase();
    if (column && (!/^[A-Z]{1,3}$/.test(column) || columnIndex(column) < WIDTHS.length)) {
      throw Error(`${label} cần mốc từ H đến ZZZ hoặc để trống.`);
    }
    columns.push(column);
  }
  return columns;
}

export function folio(v) {
  const s = String(v ?? '').trim().replace(/[–—−‑‒]/g, '-');
  const m = /^(\d+)\s*([a-z]?)(?:\s*[-/]\s*(\d+)\s*([a-z]?))?$/i.exec(s);
  if (!m) return null;
  const a = Number(m[1]);
  const b = Number(m[3] || m[1]);
  const sa = m[2].toLowerCase();
  const sb = (m[4] || '').toLowerCase();
  if (Math.min(a, b) < 1) return null;
  return [a, b, sa, m[3] !== undefined, a > b || (a === b && m[3] !== undefined && sa > sb)];
}

export function year(v) {
  const m = /(?<!\d)((?:18|19|20)\d{2})(?!\d)/.exec(String(v ?? ''));
  return m ? m[1] : '';
}

export function rng(i, r0, r1, c0, c1) {
  return { sheetId: i, startRowIndex: r0, endRowIndex: r1, startColumnIndex: c0, endColumnIndex: c1 };
}

export function* consecutiveRows(rows) {
  let block = [];
  for (const row of rows) {
    if (block.length && row !== block[block.length - 1] + 1) {
      yield block;
      block = [];
    }
    block.push(row);
  }
  if (block.length) yield block;
}

export function props(i, fields, kw = {}) {
  return { updateSheetProperties: { properties: { sheetId: i, ...kw }, fields } };
}

export function fmt(area, style, fields = null) {
  return {
    repeatCell: {
      range: area,
      cell: { userEnteredFormat: style },
      fields: fields === null ? 'userEnteredFormat' : fields.map(x => 'userEnteredFormat.' + x).join(','),
    },
  };
}

export function val(area, value) {
  return {
    repeatCell: {
      range: area,
      cell: {
        userEnteredValue: typeof value === 'number' && Number.isInteger(value)
          ? { numberValue: value }
          : { stringValue: String(value) },
      },
      fields: 'userEnteredValue',
    },
  };
}

export function dim(i, axis, a, b, size = null) {
  const area = { sheetId: i, dimension: axis, startIndex: a, endIndex: b };
  if (size === null) return { deleteDimension: { range: area } };
  return { updateDimensionProperties: { range: area, properties: { pixelSize: size }, fields: 'pixelSize' } };
}

export function unfreeze(i) {
  return props(i, 'gridProperties.frozenRowCount,gridProperties.frozenColumnCount', {
    gridProperties: { frozenRowCount: 0, frozenColumnCount: 0 },
  });
}

export function colorTab(i, color) {
  return props(i, 'tabColorStyle', { tabColorStyle: { rgbColor: color } });
}

export function intersects(m, r0, r1, c0, c1) {
  return (m.startRowIndex || 0) < r1 && m.endRowIndex > r0 && (m.startColumnIndex || 0) < c1 && m.endColumnIndex > c0;
}

export function sortRequests(tabs, descending = false, recordsOnly = true, ids = null) {
  const idSet = ids ? new Set(ids) : null;
  const current = [...tabs].sort((a, b) => (a.index || 0) - (b.index || 0));
  const target = [...current];
  const slots = [];
  for (let i = 0; i < current.length; i++) {
    const p = current[i];
    if ((!idSet || idSet.has(p.sheetId)) && (!recordsOnly || recordName(p.title))) {
      slots.push(i);
    }
  }
  const sorted = slots
    .map(i => current[i])
    .sort((a, b) => (descending ? -1 : 1) * compareNatural(a.title, b.title));
  for (let idx = 0; idx < slots.length; idx++) {
    target[slots[idx]] = sorted[idx];
  }
  const curIds = current.map(p => p.sheetId);
  const requests = [];
  for (let i = 0; i < target.length; i++) {
    const p = target[i];
    const j = curIds.indexOf(p.sheetId);
    if (j !== i) {
      requests.push(props(p.sheetId, 'index', { index: i }));
      curIds.splice(i, 0, curIds.splice(j, 1)[0]);
    }
  }
  return [requests, target.map(p => p.title)];
}

export function makePlan(id, name, detail, requests = [], status = 'OK', issues = []) {
  return { id, name, detail, requests, status, issues };
}

function sameJson(a, b) {
  return JSON.stringify(a) === JSON.stringify(b);
}

export function blackTextOverride(textFormat) {
  const style = textFormat.foregroundColorStyle;
  const rgb = style !== undefined ? style?.rgbColor : textFormat.foregroundColor;
  if (sameJson(rgb, BLACK) && !('link' in textFormat)) return textFormat;
  if (style === undefined && rgb === undefined && !('link' in textFormat)) return textFormat;
  const updated = { ...textFormat, foregroundColorStyle: { rgbColor: BLACK } };
  delete updated.foregroundColor;
  return updated;
}

export function blackTextOverrides(sheetId, styles = {}) {
  const requests = [];
  const rules = styles.conditionalFormats || [];
  for (let index = 0; index < rules.length; index++) {
    const rule = rules[index];
    const current = rule?.booleanRule?.format?.textFormat || {};
    const updated = blackTextOverride(current);
    if (!sameJson(updated, current)) {
      const replacement = structuredClone(rule);
      replacement.booleanRule.format.textFormat = updated;
      requests.push({ updateConditionalFormatRule: { index, rule: replacement } });
    }
  }
  for (const grid of styles.data || []) {
    const row0 = grid.startRow || 0;
    const col0 = grid.startColumn || 0;
    const rowData = grid.rowData || [];
    for (let rOff = 0; rOff < rowData.length; rOff++) {
      const groups = [];
      const rowValues = rowData[rOff]?.values || [];
      for (let cOff = 0; cOff < rowValues.length; cOff++) {
        const runs = rowValues[cOff]?.textFormatRuns || [];
        const updated = runs.map(run =>
          'format' in run ? { ...run, format: blackTextOverride(run.format) } : run,
        );
        if (sameJson(updated, runs)) continue;
        if (!groups.length || groups[groups.length - 1][0] + groups[groups.length - 1][1].length !== col0 + cOff) {
          groups.push([col0 + cOff, []]);
        }
        groups[groups.length - 1][1].push({ values: [{ textFormatRuns: updated }] });
      }
      for (const [col, rows] of groups) {
        requests.push({
          updateCells: {
            start: { sheetId, rowIndex: row0 + rOff, columnIndex: col },
            rows,
            fields: 'textFormatRuns',
          },
        });
      }
    }
  }
  return requests;
}

export function planForm(p, raw, shown, options = {}, template = null, textStyles = null) {
  const i = p.sheetId;
  const name = p.title;
  const g = p.gridProperties;
  const mr = g.rowCount;
  const mc = g.columnCount;
  const skip = msg => makePlan(i, name, msg, [], 'BỎ QUA');
  if (mc < 7) return skip('Không đủ 7 cột');
  if (template && i === template.id) return skip('Bảo vệ sheet mẫu');
  let h;
  let score;
  try {
    [h, score] = headerMatch(shown);
  } catch (e) {
    return skip(String(e?.message || e));
  }
  const remove = Math.max(0, h - 3);
  const insert = Math.max(0, 3 - h);
  if (remove && raw.slice(0, remove).some(r => rowHas(r))) {
    return skip('Hàng đầu cần xóa có dữ liệu; không tự xóa');
  }
  let last = 0;
  for (let j = raw.length - 1; j >= 0; j--) {
    if (rowHas(raw[j])) {
      last = j + 1;
      break;
    }
  }
  last = Math.max(h + 1, last || h + 1);
  const cut = options.trim && mr - last >= 3 ? last : mr;
  const [deleteFrom, hideFrom] = formColumns(options);
  const finalCols = deleteFrom ? Math.min(mc, columnIndex(deleteFrom)) : mc;
  const hideStart = hideFrom ? Math.min(finalCols, columnIndex(hideFrom)) : finalCols;

  const req = [unfreeze(i)];
  for (const m of p.merges || []) {
    const r0 = m.startRowIndex || 0;
    const r1 = m.endRowIndex;
    const c0 = m.startColumnIndex || 0;
    const c1 = m.endColumnIndex;
    const touchesTitle = intersects(m, remove, h, 0, 7);
    const touchesLabels = intersects(m, h, h + 1, 0, 7);
    if (touchesTitle || (touchesLabels && r1 === h + 1)) {
      req.push({ unmergeCells: { range: rng(i, r0, r1, c0, c1) } });
      continue;
    }
    if ((r0 < cut && cut < r1) || (finalCols < mc && c0 < finalCols && finalCols < c1) || (r0 < remove && remove < r1)) {
      return skip('Ô gộp giao ranh giới xóa; chỉnh tay');
    }
    if (touchesLabels) {
      return skip('Ô gộp hàng nhãn kéo xuống vùng dữ liệu; chỉnh tay');
    }
  }

  if (!template && textStyles) {
    req.push(...blackTextOverrides(i, textStyles));
  }
  if (cut < mr) req.push(dim(i, 'ROWS', cut, mr));
  if (remove) req.push(dim(i, 'ROWS', 0, remove));
  for (let k = 0; k < insert; k++) {
    req.push({
      insertDimension: {
        range: { sheetId: i, dimension: 'ROWS', startIndex: 0, endIndex: 1 },
        inheritFromBefore: false,
      },
    });
  }
  if (finalCols < mc) req.push(dim(i, 'COLUMNS', finalCols, mc));
  if (hideStart < finalCols) {
    req.push({
      updateDimensionProperties: {
        range: { sheetId: i, dimension: 'COLUMNS', startIndex: hideStart, endIndex: finalCols },
        properties: { hiddenByUser: true },
        fields: 'hiddenByUser',
      },
    });
  }

  const end = 4 + Math.max(0, last - h - 1);
  const top = rng(i, 0, 3, 0, 7);
  req.push({ repeatCell: { range: top, cell: {}, fields: 'userEnteredValue' } });
  const active = [];
  for (let j = h + 1; j < last; j++) {
    if (rowHas(j < raw.length ? raw[j] : [], 1, finalCols)) active.push(j);
  }
  let yr = '';
  for (const j of active) {
    const found = year(cell(shown, j, 2));
    if (found) {
      yr = found;
      break;
    }
  }
  const topLines = ['MỤC LỤC VĂN BẢN, TÀI LIỆU', 'Số, ký hiệu hồ sơ: ' + name, 'Năm: ' + (yr || '[không rõ]')];
  topLines.forEach((v, j) => req.push(val(rng(i, j, j + 1, 0, 1), v)));
  req.push({ mergeCells: { range: top, mergeType: 'MERGE_ROWS' } });

  if (template) {
    const styleFields = [
      'backgroundColorStyle', 'backgroundColor', 'borders', 'padding',
      'horizontalAlignment', 'verticalAlignment', 'wrapStrategy', 'textFormat', 'textRotation',
    ];
    const styleOf = (area, source) => {
      const picked = {};
      for (const k of styleFields) {
        if (k in source) picked[k] = source[k];
      }
      return fmt(area, picked, styleFields);
    };
    for (let r = 0; r < 3; r++) req.push(styleOf(rng(i, r, r + 1, 0, 7), template.formats[r][0]));
    for (let c = 0; c < 7; c++) {
      req.push(styleOf(rng(i, 3, 4, c, c + 1), template.formats[3][c]));
      if (end > 4) req.push(styleOf(rng(i, 4, end, c, c + 1), template.formats[4][c]));
    }
  }

  const textFormat = { fontFamily: 'Times New Roman', fontSize: FONT_SIZE };
  const fontFields = ['textFormat.fontFamily', 'textFormat.fontSize'];
  req.push(fmt(rng(i, 0, end, 0, 7), {
    textFormat,
    horizontalAlignment: 'CENTER',
    verticalAlignment: 'MIDDLE',
    wrapStrategy: 'WRAP',
  }, [...fontFields, 'horizontalAlignment', 'verticalAlignment', 'wrapStrategy']));

  const usedCols = Math.min(finalCols, Math.max(7, ...raw.map(r => r.length)));
  if (usedCols > 7) {
    req.push(fmt(rng(i, 0, end, 7, usedCols), { textFormat }, fontFields));
  }
  if (!template) {
    req.push(fmt(rng(i, 0, 4, 0, 7), { textFormat: { bold: true } }, ['textFormat.bold']));
    if (end > 4) req.push(fmt(rng(i, 4, end, 0, 7), { textFormat: { bold: false } }, ['textFormat.bold']));
    const border = { style: 'SOLID', color: { red: 0, green: 0, blue: 0 } };
    const none = { style: 'NONE' };
    for (const [area, b] of [[top, none], [rng(i, 3, end, 0, 7), border]]) {
      req.push({
        updateBorders: {
          range: area,
          top: b,
          bottom: b,
          left: b,
          right: b,
          innerHorizontal: b,
          innerVertical: b,
        },
      });
    }
    req.push(fmt(rng(i, 0, end, 0, 7), {}, ['backgroundColor', 'backgroundColorStyle']));
  }

  const widths = options.widths || WIDTHS;
  widths.forEach((w, c) => req.push(dim(i, 'COLUMNS', c, c + 1, w)));
  req.push(dim(i, 'ROWS', 0, 3, 28));

  let stt = 0;
  let changed = 0;
  let filled = 0;
  let reverse = 0;
  let nxt = null;
  for (let idx = active.length - 1; idx >= 0; idx--) {
    const j = active[idx];
    const dest = 4 + j - h - 1;
    const text = String(cell(shown, j, 5)).trim();
    const f = folio(text);
    if (f) {
      const [a, , suffix, isRange, rev] = f;
      if (rev) {
        reverse++;
        req.push(fmt(rng(i, dest, dest + 1, 5, 6), { backgroundColorStyle: { rgbColor: YELLOW } }, ['backgroundColorStyle']));
      } else if (!isRange && !suffix && !String(cell(raw, j, 5)).startsWith('=')) {
        let out = String(a).padStart(2, '0');
        if (nxt && !nxt[4] && !nxt[2] && nxt[0] - 1 > a) {
          out += '-' + String(nxt[0] - 1).padStart(2, '0');
        }
        if (out !== text) {
          req.push(val(rng(i, dest, dest + 1, 5, 6), out));
          filled++;
        }
      }
    }
    if (text) nxt = f;
  }
  for (const j of active) {
    stt++;
    const dest = 4 + j - h - 1;
    if (!String(cell(raw, j, 0)).startsWith('=') && String(cell(shown, j, 0)).trim() !== String(stt)) {
      req.push(val(rng(i, dest, dest + 1, 0, 1), stt));
      changed++;
    }
  }
  if (reverse) req.push(colorTab(i, RED));
  if (!template) {
    const black = { foregroundColor: BLACK, foregroundColorStyle: { rgbColor: BLACK } };
    req.push(fmt({ sheetId: i }, { textFormat: black }, ['textFormat.foregroundColor', 'textFormat.foregroundColorStyle']));
  }
  req.push({ autoResizeDimensions: { dimensions: { sheetId: i, dimension: 'ROWS', startIndex: 3, endIndex: end } } });
  const deleted = finalCols < mc ? `${mc - finalCols} cột từ ${deleteFrom}` : '0 cột';
  const hidden = hideStart < finalCols ? `${finalCols - hideStart} cột từ ${hideFrom}` : '0 cột';
  return makePlan(
    i,
    name,
    `Tiêu đề hàng ${h + 1} (${score}/7); STT ${changed}; F tính ${filled}; F đảo ${reverse}; năm ${yr || '?'}; xóa đầu ${remove}, đuôi ${mr - cut}; xóa ${deleted}; ẩn ${hidden}`,
    req,
  );
}

export function planFill(p, raw, options) {
  const i = p.sheetId;
  const name = p.title;
  const [r, c] = parseCell(options.cell);
  let last = 0;
  for (let j = raw.length - 1; j >= 0; j--) {
    if (rowHas(raw[j])) {
      last = j + 1;
      break;
    }
  }
  if (c >= p.gridProperties.columnCount || r >= last) {
    return makePlan(i, name, 'Vùng đích không tồn tại / không có dữ liệu', [], 'BỎ QUA');
  }
  if ((p.merges || []).some(m => intersects(m, r, last, c, c + 1))) {
    return makePlan(i, name, 'Vùng đích giao ô gộp', [], 'BỎ QUA');
  }
  return makePlan(i, name, `${options.cell}: ${last - r} ô`, [val(rng(i, r, last, c, c + 1), options.text)]);
}

export function cellInGrid(p, row, column) {
  return row < p.gridProperties.rowCount && column < p.gridProperties.columnCount;
}

export function* columnCells(grid, firstRow, column) {
  const rows = grid?.rowData || [];
  if (rows.length && ((grid.startRow || 0) !== firstRow || (grid.startColumn || 0) !== column)) {
    throw Error('API trả sai vùng cột cần đọc');
  }
  for (let idx = 0; idx < rows.length; idx++) {
    const cells = rows[idx]?.values || [];
    if (cells.length) yield [firstRow + idx, cells[0]];
  }
}

export function planClearColumn(p, grid, options) {
  const sheetId = p.sheetId;
  const name = p.title;
  const address = options.cell;
  const [firstRow, column] = parseCell(address);
  if (!cellInGrid(p, firstRow, column)) {
    return makePlan(sheetId, name, `Ô bắt đầu ${address} nằm ngoài tab`, [], 'BỎ QUA');
  }
  const keepKhuyet = Boolean(options.keep_khuyet);
  const ranges = [];
  let cleared = 0;
  let kept = 0;
  for (const [row, data] of columnCells(grid, firstRow, column)) {
    const entered = data.userEnteredValue;
    if (!entered) continue;
    if (keepKhuyet) {
      const text = (data.effectiveValue || entered).stringValue || '';
      if (/^khuyết\b/i.test(text.trimStart().normalize('NFC'))) {
        kept++;
        continue;
      }
    }
    cleared++;
    if (ranges.length && ranges[ranges.length - 1][1] === row) {
      ranges[ranges.length - 1][1] = row + 1;
    } else {
      ranges.push([row, row + 1]);
    }
  }
  const requests = ranges.map(([start, end]) => ({
    updateCells: { range: rng(sheetId, start, end, column, column + 1), fields: 'userEnteredValue' },
  }));
  let detail = `Từ ${address} trở xuống, xóa ${cleared} ô`;
  if (keepKhuyet) detail += `, giữ ${kept} ô bắt đầu bằng “khuyết”`;
  return makePlan(sheetId, name, detail, requests);
}

const EPOCH_MS = Date.UTC(1899, 11, 30);

export function attachmentCodeUpdate(data) {
  const entered = data.userEnteredValue || {};
  let text;
  if ('numberValue' in entered) {
    const number = entered.numberValue;
    const kind = data.effectiveFormat?.numberFormat?.type || 'NUMBER';
    if (kind === 'DATE' || kind === 'DATE_TIME') {
      const match = /^0?([1-9])\s*([,/.-])\s*0?([1-9])\s*\2\s*(?:20)?0([0-9])$/.exec(
        String(data.formattedValue || '').trim(),
      );
      if (match) {
        const first = Number(match[1]);
        const second = Number(match[3]);
        const last = Number(match[4]);
        for (const [month, day] of [[first, second], [second, first]]) {
          const d = new Date(Date.UTC(2000 + last, month - 1, day));
          if (d.getUTCFullYear() === 2000 + last && d.getUTCMonth() === month - 1 && d.getUTCDate() === day) {
            const serial = Math.round((d.getTime() - EPOCH_MS) / 86400000);
            if (serial === number) return `${first}, ${second}, ${last}`;
          }
        }
      }
      return null;
    }
    if (kind !== 'NUMBER' || !Number.isInteger(number) || number < 10) return null;
    text = String(Math.trunc(number));
  } else if ('stringValue' in entered) {
    text = entered.stringValue;
  } else {
    return null;
  }

  const parts = String(text).normalize('NFC').split(',').map(part => part.trim());
  if (
    parts.length === 3 &&
    parts.slice(0, 2).every(p => /^0?[1-9]$/.test(p)) &&
    /^(?:19|20)[0-9]{2}$/.test(parts[2])
  ) {
    if (!parts[2].startsWith('200')) return null;
    return `${Number(parts[0])}, ${Number(parts[1])}, ${parts[2].slice(-1)}`;
  }

  const codes = [];
  const tokenRegex = /[0-9]+(?:[a-z](?![^\W\d_]))?|[^0-9]+/gu;
  for (const part of parts) {
    const matches = part.match(tokenRegex) || [];
    for (const rawTok of matches) {
      const token = rawTok.trim();
      if (!token) continue;
      if (!/^\d/.test(token) && !token.split(/\s+/).every(w => /^\p{L}+$/u.test(w))) {
        return null;
      }
      codes.push(token);
    }
  }
  if (!codes.length || (sameJson(codes, parts) && !/,\S/.test(text))) return null;
  return codes.join(', ');
}

export function* blankColumnRanges(grid, firstRow, column, endRow) {
  let start = firstRow;
  for (const [row, data] of columnCells(grid, firstRow, column)) {
    if (row >= endRow) break;
    const value = data.userEnteredValue || data.effectiveValue || {};
    if (Object.values(value).some(has)) {
      if (start < row) yield [start, row];
      start = row + 1;
    }
  }
  if (start < endRow) yield [start, endRow];
}

export function planAttachmentCodes(p, grid, options, raw = []) {
  const sheetId = p.sheetId;
  const name = p.title;
  const address = options.cell;
  const [firstRow, column] = parseCell(address);
  if (!cellInGrid(p, firstRow, column)) {
    return makePlan(sheetId, name, `Ô bắt đầu ${address} nằm ngoài tab`, [], 'BỎ QUA');
  }
  const requests = [];
  let changed = 0;
  let previous = null;
  let rows = null;
  for (const [row, data] of columnCells(grid, firstRow, column)) {
    const replacement = attachmentCodeUpdate(data);
    if (replacement === null) continue;
    if (previous !== row - 1) {
      rows = [];
      requests.push({
        updateCells: {
          start: { sheetId, rowIndex: row, columnIndex: column },
          rows,
          fields: 'userEnteredValue',
        },
      });
    }
    rows.push({ values: [{ userEnteredValue: { stringValue: replacement } }] });
    changed++;
    previous = row;
  }
  let detail = `Từ ${address} trở xuống, chuẩn hóa ${changed} ô`;
  if (options.highlight_blanks) {
    let endRow = firstRow;
    for (let r = raw.length - 1; r >= firstRow; r--) {
      if (rowHas(raw[r])) {
        endRow = r + 1;
        break;
      }
    }
    let blanks = 0;
    for (const [start, end] of blankColumnRanges(grid, firstRow, column, endRow)) {
      requests.push(fmt(rng(sheetId, start, end, column, column + 1), { backgroundColorStyle: { rgbColor: RED } }, ['backgroundColorStyle']));
      blanks += end - start;
    }
    detail += `, tô đỏ ${blanks} ô trống`;
  }
  return makePlan(sheetId, name, detail, requests);
}
