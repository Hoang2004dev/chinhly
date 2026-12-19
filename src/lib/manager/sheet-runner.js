import {
  REPORT_TABS,
  cellInGrid,
  colToLetters,
  columnIndex,
  consecutiveRows,
  fmt,
  headerMatch,
  makePlan,
  parseCell,
  planAttachmentCodes,
  planClearColumn,
  planFill,
  planForm,
  RED,
  rowHas,
  sortRequests,
  unfreeze,
} from './sheet-ops.js';
import { planFolios } from './folio-tools.js';
import { planAuthors, planDates, planEllipsis, planSymbolNumbers } from './record-checks.js';
import { lastRow, sequenceRequest } from './project-tools.js';
import { collectAuditIssues, writeAuditReportTab } from './report-sheet.js';

const utf8Encoder = new TextEncoder();
const jsonBytes = value => utf8Encoder.encode(JSON.stringify(value)).length;

export class StoppedError extends Error {
  constructor() {
    super('Đã dừng thao tác.');
    this.name = 'StoppedError';
  }
}

function isRateLimit(err) {
  const msg = String(err?.message || err || '');
  return msg.startsWith('RATE_LIMIT:') || /rate\s*limit|quota|resource_exhausted|\b429\b/i.test(msg);
}

function isTransientRead(err) {
  const msg = String(err?.message || err || '');
  return isRateLimit(err) || /NETWORK:|\((500|502|503|504)\)/.test(msg);
}

function isSafeRetryableWriteError(err) {
  const msg = String(err?.message || err || '');
  if (msg.startsWith('OUTCOME_UNKNOWN:') || msg.startsWith('NETWORK:')) return false;
  return isRateLimit(err) || msg.startsWith('PERMISSION:') || /Không tìm thấy Google Sheet|\((400|403|404)\)/.test(msg);
}

export class SheetRunner {
  constructor(api, sid, signal, log, progress) {
    this.api = api;
    this.sid = sid;
    this.signal = signal;
    this.log = log || (() => {});
    this.progress = progress || (() => {});
    this.readAt = 0;
    this.writeAt = 0;
    this.locale = '';
  }

  check() {
    if (this.signal?.aborted) throw new StoppedError();
  }

  async waitMs(ms) {
    if (ms <= 0) return;
    const step = 100;
    let remaining = ms;
    while (remaining > 0) {
      this.check();
      const chunk = Math.min(step, remaining);
      await new Promise(resolve => setTimeout(resolve, chunk));
      remaining -= chunk;
    }
    this.check();
  }

  async read(fn) {
    for (let attempt = 0; attempt < 5; attempt++) {
      this.check();
      const elapsed = Date.now() - this.readAt;
      await this.waitMs(1150 - elapsed);
      this.readAt = Date.now();
      try {
        return await fn();
      } catch (e) {
        if (!isTransientRead(e) || attempt === 4) throw e;
        const quota = isRateLimit(e);
        this.log(quota ? 'API đọc bận; tự thử lại sau 65 giây.' : 'API đọc lỗi tạm thời; thử lại.');
        await this.waitMs(quota ? 65000 : (2 ** attempt) * 1000);
      }
    }
  }

  async write(requests) {
    if (!requests.length) return;
    for (let attempt = 0; attempt < 5; attempt++) {
      this.check();
      const elapsed = Date.now() - this.writeAt;
      await this.waitMs(2200 - elapsed);
      this.writeAt = Date.now();
      try {
        return await this.api.batchUpdate(this.sid, requests);
      } catch (e) {
        if (!isRateLimit(e) || attempt === 4) throw e;
        this.log('Quota ghi API: chờ 65 giây rồi tiếp tục.');
        await this.waitMs(65000);
      }
    }
  }

  async meta() {
    const data = await this.read(() => this.api.metadata(this.sid));
    if (data.properties?.locale) {
      this.locale = String(data.properties.locale);
    }
    const map = new Map();
    for (const s of data.sheets || []) {
      const p = s.properties;
      map.set(p.sheetId, { ...p, merges: s.merges || [] });
    }
    return map;
  }

  static quote(p) {
    return "'" + String(p.title).replaceAll("'", "''") + "'";
  }

  async values(tabs, render) {
    if (!tabs.length) return new Map();
    const ranges = tabs.map(p => SheetRunner.quote(p));
    const response = await this.read(() => this.api.valuesGet(this.sid, ranges, render));
    const data = response.valueRanges || [];
    if (data.length !== tabs.length) {
      throw Error('API trả sai số vùng; dừng để tránh nhầm sheet');
    }
    const out = new Map();
    tabs.forEach((p, idx) => out.set(p.sheetId, data[idx]?.values || []));
    return out;
  }

  async pairedColumns(tabs, indexes, firstRow) {
    const expected = [];
    for (const p of tabs) {
      for (const col of indexes) {
        expected.push([p.sheetId, col]);
      }
    }
    if (!expected.length) return new Map();
    const filters = expected.map(([gid, col]) => ({
      gridRange: {
        sheetId: gid,
        startRowIndex: firstRow - 1,
        startColumnIndex: col,
        endColumnIndex: col + 1,
      },
    }));
    const result = await this.read(() => this.api.valuesFilter(this.sid, filters, 'COLUMNS', 'FORMATTED_VALUE'));
    const data = new Map();
    for (const match of result.valueRanges || []) {
      const values = match.valueRange?.values?.[0] || [];
      for (const target of match.dataFilters || []) {
        const grid = target.gridRange || {};
        data.set(`${grid.sheetId || 0}:${grid.startColumnIndex || 0}`, values);
      }
    }
    if (data.size !== expected.length || expected.some(([gid, col]) => !data.has(`${gid}:${col}`))) {
      throw Error('API trả thiếu hoặc sai cột cần đối chiếu.');
    }
    return data;
  }

  async columnData(tabs, address, fields) {
    if (!tabs.length) return new Map();
    const clean = String(address).trim().toUpperCase().replaceAll('$', '');
    const col = clean.replace(/\d+$/, '');
    const ranges = tabs.map(p => `${SheetRunner.quote(p)}!${clean}:${col}`);
    const response = await this.read(() =>
      this.api.gridGet(this.sid, ranges, `sheets(properties(sheetId),data(startRow,startColumn,rowData(values(${fields}))))`),
    );
    const grids = new Map();
    for (const s of response.sheets || []) {
      grids.set(s.properties.sheetId, (s.data || [{}])[0] || {});
    }
    if (grids.size !== tabs.length || tabs.some(p => !grids.has(p.sheetId))) {
      throw Error('API trả sai danh sách tab khi đọc dữ liệu cột');
    }
    return grids;
  }

  async formTextStyles(tabs, raw) {
    const ranges = new Map();
    for (const tab of tabs) {
      const sheetId = tab.sheetId;
      const rows = raw.get(sheetId) || [];
      const width = rows.reduce((m, r) => Math.max(m, r.length), 0);
      if (width) {
        ranges.set(sheetId, `${SheetRunner.quote(tab)}!A1:${colToLetters(width - 1)}${rows.length}`);
      }
    }
    if (!ranges.size) return new Map();
    const response = await this.read(() =>
      this.api.gridGet(
        this.sid,
        [...ranges.values()],
        'sheets(properties(sheetId),conditionalFormats,data(startRow,startColumn,rowData(values(textFormatRuns))))',
      ),
    );
    const styles = new Map();
    for (const s of response.sheets || []) {
      styles.set(s.properties.sheetId, s);
    }
    if (styles.size !== ranges.size || [...ranges.keys()].some(id => !styles.has(id))) {
      throw Error('API trả sai danh sách tab khi đọc màu chữ');
    }
    return styles;
  }

  async template(p) {
    if ((p.sheetType || 'GRID') !== 'GRID' || p.gridProperties.columnCount < 7) {
      throw Error('Sheet mẫu không hợp lệ');
    }
    const i = p.sheetId;
    const shown = (await this.values([p], 'FORMATTED_VALUE')).get(i) || [];
    const [h] = headerMatch(shown);
    if (h < 3) throw Error('Mẫu cần 3 dòng trên tiêu đề');
    let body = h + 1;
    for (let r = h + 1; r < shown.length; r++) {
      if (rowHas(shown[r])) {
        body = r;
        break;
      }
    }
    if (body >= p.gridProperties.rowCount) throw Error('Mẫu thiếu dòng thân');
    const q = SheetRunner.quote(p) + '!';
    const data = await this.read(() =>
      this.api.gridGet(
        this.sid,
        [`${q}A${h - 2}:G${h + 1}`, `${q}A${body + 1}:G${body + 1}`],
        'sheets(properties(sheetId),data(startRow,rowData(values(userEnteredFormat))))',
      ),
    );
    const rows = new Map();
    for (const s of data.sheets || []) {
      if (s.properties.sheetId !== i) continue;
      for (const grid of s.data || []) {
        const startRow = grid.startRow || 0;
        (grid.rowData || []).forEach((r, k) => rows.set(startRow + k, r.values || []));
      }
    }
    return {
      id: i,
      formats: [h - 3, h - 2, h - 1, h, body].map(r => {
        const cells = rows.get(r) || [];
        return Array.from({ length: 7 }, (_, k) => (k < cells.length ? cells[k].userEnteredFormat || {} : {}));
      }),
    };
  }

  async findDuplicates(ids, columns, firstRow) {
    const indexes = columns.map(columnIndex);
    const groups = new Map();
    const skipped = [];
    const meta = await this.meta();
    for (let offset = 0; offset < ids.length; offset += 10) {
      this.check();
      const chunk = ids.slice(offset, offset + 10);
      const tabs = [];
      for (const gid of chunk) {
        const tab = meta.get(gid);
        if (!tab || (tab.sheetType || 'GRID') !== 'GRID' || REPORT_TABS.has(tab.title)) {
          skipped.push([tab ? tab.title : String(gid), 'Tab đã mất, là báo cáo hoặc không phải lưới.']);
        } else if (!cellInGrid(tab, firstRow - 1, Math.max(...indexes))) {
          skipped.push([tab.title, 'Cột hoặc hàng bắt đầu nằm ngoài tab.']);
        } else {
          tabs.push(tab);
        }
      }
      if (tabs.length) {
        const data = await this.pairedColumns(tabs, indexes, firstRow);
        for (const tab of tabs) {
          this.check();
          const gid = tab.sheetId;
          const left = data.get(`${gid}:${indexes[0]}`) || [];
          const right = data.get(`${gid}:${indexes[1]}`) || [];
          const len = Math.max(left.length, right.length);
          for (let idx = 0; idx < len; idx++) {
            const first = String(left[idx] ?? '');
            const second = String(right[idx] ?? '');
            if (first.trim() || second.trim()) {
              const key = JSON.stringify([
                first.normalize('NFC').toLowerCase(),
                second.normalize('NFC').toLowerCase(),
              ]);
              if (!groups.has(key)) groups.set(key, []);
              groups.get(key).push([gid, tab.title, firstRow + idx, first, second]);
            }
          }
        }
      }
      const done = offset + chunk.length;
      this.progress(done, ids.length, `Đối chiếu trùng thừa ${done}/${ids.length} tab`);
    }
    this.check();
    return [[...groups.values()].filter(g => g.length > 1), skipped];
  }

  async highlightRows(rowsByTab, column = null) {
    const ranges = [];
    for (const [gid, rows] of rowsByTab.entries()) {
      const sorted = [...new Set(rows)].sort((a, b) => a - b);
      for (const block of consecutiveRows(sorted)) {
        const area = { sheetId: gid, startRowIndex: block[0] - 1, endRowIndex: block[block.length - 1] };
        if (column !== null) {
          area.startColumnIndex = column;
          area.endColumnIndex = column + 1;
        }
        ranges.push(area);
      }
    }
    let written = 0;
    const total = [...rowsByTab.values()].reduce((sum, list) => sum + list.length, 0);
    const unit = column === null ? 'dòng' : 'ô';
    for (let offset = 0; offset < ranges.length; offset += 1200) {
      const batch = ranges.slice(offset, offset + 1200);
      const requests = batch.map(area => fmt(area, { backgroundColorStyle: { rgbColor: RED } }, ['backgroundColorStyle']));
      try {
        await this.write(requests);
      } catch (e) {
        if (e instanceof StoppedError) break;
        throw Error(`Đã xác nhận tô đỏ ${written}/${total} ${unit}. Lỗi khi ghi lô tiếp theo: ${e.message || e}`);
      }
      written += batch.reduce((s, a) => s + (a.endRowIndex - a.startRowIndex), 0);
      this.progress(written, total, `Đã tô đỏ ${written}/${total} ${unit}`);
    }
    return written;
  }

  async run(job, saveCheckpoint, preview = false) {
    const save = () => {
      if (!preview && saveCheckpoint) saveCheckpoint(job);
    };
    const recordResult = (p, state = null) => {
      const entry = { name: p.name, status: state || p.status, detail: p.detail };
      if (p.issues?.length) entry.issues = p.issues;
      job.results[String(p.id)] = entry;
      this.log(`${entry.status} | ${p.name} | ${p.detail}`);
    };
    if (job.pending?.length) {
      throw Error('Lượt trước chưa xác nhận ghi. Kiểm tra Google Sheets trước khi tạo lượt mới; không tự chạy lại.');
    }
    if (!preview) save();
    const mode = job.mode;
    const opt = job.options || {};
    const ids = job.ids || [];
    const total = ids.length;

    try {
      const meta = await this.meta();
      const columnStart = ['clear', 'attachment_codes', 'folios', 'symbols', 'dates'].includes(mode)
        ? parseCell(opt.cell)
        : null;
      const tpl = mode === 'form' && opt.template !== undefined && opt.template !== null
        ? await this.template(meta.get(opt.template))
        : null;

      if (mode === 'sort') {
        const [req, names] = sortRequests([...meta.values()], Boolean(opt.descending), opt.records_only ?? true, ids);
        this.log('Thứ tự mới: ' + names.join(', '));
        this.log(`${req.length} thao tác di chuyển.`);
        if (req.length > 1200 || jsonBytes(req) > 1800000) {
          throw Error('Quá nhiều thao tác sắp xếp cho một lô an toàn.');
        }
        if (!preview && req.length) {
          job.pending = ['sort'];
          save();
          try {
            await this.write(req);
          } catch (e) {
            if (e instanceof StoppedError || isSafeRetryableWriteError(e)) {
              job.pending = [];
              save();
            }
            throw e;
          }
          job.pending = [];
        }
        job.index = total;
        for (const id of ids) {
          const tab = meta.get(id);
          if (tab) {
            job.results[String(id)] = {
              name: tab.title,
              status: preview ? 'DỰ KIẾN' : 'OK',
              detail: 'Sắp xếp thứ tự tab',
            };
          }
        }
        save();
        this.progress(total, total, `${total}/${total} tab`);
        return job;
      }

      const commit = async plans => {
        this.check();
        const pending = plans.filter(p => p.requests.length);
        if (pending.length && !preview) {
          job.pending = pending.map(p => p.id);
          save();
          try {
            await this.write(pending.flatMap(p => p.requests));
          } catch (e) {
            if (e instanceof StoppedError) {
              job.pending = [];
              save();
              throw e;
            }
            if (!isSafeRetryableWriteError(e)) {
              throw Error(`Không xác nhận được ghi API; kiểm tra các ID pending trong checkpoint. ${e.message || e}`);
            }
            job.pending = [];
            save();
            if (isRateLimit(e)) throw e;
            if (plans.length > 1) {
              const middle = Math.floor(plans.length / 2);
              await commit(plans.slice(0, middle));
              await commit(plans.slice(middle));
              return;
            }
            plans[0].status = 'LỖI';
            plans[0].detail = String(e.message || e);
          }
        }
        for (const p of plans) {
          recordResult(p, preview && p.status === 'OK' ? 'DỰ KIẾN' : null);
        }
        job.index += plans.length;
        job.pending = [];
        save();
        this.progress(job.index, total, `${job.index}/${total} tab`);
      };

      while (job.index < total) {
        this.check();
        const start = job.index;
        const chunk = ids.slice(start, start + Math.min(10, opt.batch || 100));
        const tabs = chunk
          .map(i => meta.get(i))
          .filter(t => t && (t.sheetType || 'GRID') === 'GRID' && !REPORT_TABS.has(t.title));
        let raw = ['form', 'fill', 'renumber'].includes(mode) ? await this.values(tabs, 'FORMULA') : new Map();
        let shown = ['form', 'ellipsis'].includes(mode) ? await this.values(tabs, 'FORMATTED_VALUE') : new Map();
        const formStyles = mode === 'form' && !tpl ? await this.formTextStyles(tabs, raw) : new Map();

        let columnGrids = new Map();
        if (columnStart !== null) {
          const targets = tabs.filter(p => cellInGrid(p, columnStart[0], columnStart[1]));
          let fields = 'userEnteredValue';
          if (['folios', 'symbols', 'dates'].includes(mode)) {
            raw = await this.values(targets, 'FORMULA');
            fields += ',effectiveValue,formattedValue,effectiveFormat(numberFormat(type))';
          } else if (mode === 'attachment_codes') {
            fields += ',formattedValue,effectiveFormat(numberFormat(type))';
            if (opt.highlight_blanks) {
              raw = await this.values(targets, 'FORMULA');
              fields += ',effectiveValue';
            }
          } else if (opt.keep_khuyet) {
            fields += ',effectiveValue';
          }
          columnGrids = await this.columnData(targets, opt.cell, fields);
        }

        let activeColumnChecks = [];
        let hasEllipsisCheck = false;
        const auditGrids = new Map();
        if (mode === 'audit') {
          const checks = opt.checks || {};
          const planners = [
            ['symbols', 'Số, ký hiệu', planSymbolNumbers],
            ['dates', 'Ngày tháng', planDates],
            ['folios', 'Số tờ', planFolios],
            ['attachment_codes', 'Mã kèm theo', planAttachmentCodes],
            ['authors', 'Tác giả khác xã', planAuthors],
          ];
          activeColumnChecks = planners.filter(([k]) => k in checks).map(([k, label, fn]) => [k, label, fn, checks[k]]);
          hasEllipsisCheck = 'ellipsis' in checks;
          if (activeColumnChecks.length) {
            raw = await this.values(tabs, 'FORMULA');
          }
          if (hasEllipsisCheck) {
            shown = await this.values(tabs, 'FORMATTED_VALUE');
          }
          const fields = 'userEnteredValue,effectiveValue,formattedValue,effectiveFormat(numberFormat(type))';
          for (const [key, , , cfg] of activeColumnChecks) {
            const cStart = parseCell(cfg.cell);
            const targets = tabs.filter(p => cellInGrid(p, cStart[0], cStart[1]));
            auditGrids.set(key, await this.columnData(targets, cfg.cell, fields));
          }
        }

        let plans = [];
        let count = 0;
        let size = 0;
        for (const i of chunk) {
          const p = meta.get(i);
          const name = p ? p.title : String(i);
          let plan;
          try {
            if (!p || !tabs.includes(p)) {
              plan = makePlan(i, name, 'Tab mất/không phải lưới/báo cáo', [], 'BỎ QUA');
            } else if (mode === 'audit') {
              if (!activeColumnChecks.length && !hasEllipsisCheck) {
                plan = makePlan(i, name, 'Chờ kiểm tra trùng thừa', []);
              } else {
                const requests = [];
                const issues = [];
                const details = [];
                const statuses = [];
                for (const [key, label, fn, cfg] of activeColumnChecks) {
                  const sub = fn(p, auditGrids.get(key)?.get(i) || {}, cfg, raw.get(i) || []);
                  statuses.push(sub.status);
                  details.push(`${label}: ${sub.detail}`);
                  requests.push(...sub.requests);
                  for (const issue of sub.issues || []) {
                    issues.push({ ...issue, category: label });
                  }
                }
                if (hasEllipsisCheck) {
                  const sub = planEllipsis(p, shown.get(i) || [], opt.checks.ellipsis);
                  statuses.push(sub.status);
                  details.push(`Ký tự 3 chấm: ${sub.detail}`);
                  requests.push(...sub.requests);
                  for (const issue of sub.issues || []) {
                    issues.push({ ...issue, category: 'Ký tự 3 chấm' });
                  }
                }
                const st = statuses.every(s => s === 'BỎ QUA') ? 'BỎ QUA' : 'OK';
                plan = makePlan(i, name, details.join(' | '), requests, st, issues);
              }
            } else if (mode === 'ellipsis') {
              const sub = planEllipsis(p, shown.get(i) || [], opt);
              const tagged = (sub.issues || []).map(issue => ({ ...issue, category: 'Ký tự 3 chấm' }));
              plan = makePlan(i, name, sub.detail, sub.requests, sub.status, tagged);
            } else if (mode === 'form') {
              plan = planForm(p, raw.get(i) || [], shown.get(i) || [], opt, tpl, formStyles.get(i));
            } else if (mode === 'fill') {
              plan = planFill(p, raw.get(i) || [], opt);
            } else if (mode === 'clear') {
              plan = planClearColumn(p, columnGrids.get(i) || {}, opt);
            } else if (mode === 'attachment_codes') {
              plan = planAttachmentCodes(p, columnGrids.get(i) || {}, opt, raw.get(i) || []);
            } else if (mode === 'folios') {
              plan = planFolios(p, columnGrids.get(i) || {}, opt, raw.get(i) || []);
            } else if (mode === 'symbols') {
              plan = planSymbolNumbers(p, columnGrids.get(i) || {}, opt, raw.get(i) || []);
            } else if (mode === 'dates') {
              plan = planDates(p, columnGrids.get(i) || {}, opt, raw.get(i) || []);
            } else if (mode === 'renumber') {
              const startAddress = opt.cell || 'A5';
              const rows = raw.get(i) || [];
              const req = sequenceRequest(p, rows, startAddress);
              if (req) {
                const [sr, sc] = parseCell(startAddress);
                const countRows = lastRow(rows, sc) - sr;
                plan = makePlan(i, name, `Đánh lại STT từ ${startAddress}: ${countRows} dòng`, [req]);
              } else {
                plan = makePlan(i, name, `Không có dòng dữ liệu từ ${startAddress}`, []);
              }
            } else if (mode === 'unfreeze') {
              plan = makePlan(i, name, 'Bỏ cố định hàng/cột', [unfreeze(i)]);
            } else {
              throw Error('Chế độ không hợp lệ');
            }
          } catch (e) {
            plan = makePlan(i, name, String(e?.message || e), [], 'LỖI');
          }

          const n = plan.requests.length;
          const b = jsonBytes(plan.requests);
          if ((n > 1200 || b > 1800000) && !(preview && ['folios', 'symbols', 'dates', 'ellipsis', 'audit'].includes(mode))) {
            plan = makePlan(i, name, 'Lô một tab quá lớn; không chia thao tác cấu trúc giữa các request', [], 'LỖI', plan.issues);
          }
          const pn = plan.requests.length;
          const pb = jsonBytes(plan.requests);
          if (plans.length && (count + pn > 1200 || size + pb > 1800000)) {
            await commit(plans);
            plans = [];
            count = 0;
            size = 0;
          }
          plans.push(plan);
          count += pn;
          size += pb;
        }
        if (plans.length) await commit(plans);
      }

      if (['audit', 'ellipsis'].includes(mode) && job.index === total) {
        if (mode === 'audit' && opt.checks?.duplicates) {
          const dup = opt.checks.duplicates;
          const [groups, dupSkipped] = await this.findDuplicates(ids, dup.columns, dup.first_row);
          job.duplicateGroups = groups;
          job.duplicateSkipped = dupSkipped;
          if (!preview && groups.length) {
            const rowsByTab = new Map();
            for (const group of groups) {
              for (const [gid, , row] of group) {
                if (!rowsByTab.has(gid)) rowsByTab.set(gid, []);
                rowsByTab.get(gid).push(row);
              }
            }
            await this.highlightRows(rowsByTab, null);
          }
          this.log(`Trùng thừa: ${groups.length} nhóm trùng.`);
        }
        if (!preview && (mode !== 'audit' || opt.publish_report !== false)) {
          const written = await writeAuditReportTab(this, job);
          job.reportSheetId = written.reportSheetId;
          job.reportTabItems = written.items;
        } else {
          job.reportSheetId = null;
          job.reportTabItems = collectAuditIssues(job).map((item, idx) => ({ ...item, stt: idx + 1 }));
        }
        save();
      }
      return job;
    } catch (e) {
      if (e instanceof StoppedError) {
        this.log('Đã dừng an toàn. Có thể tiếp tục từ checkpoint.');
        return job;
      }
      throw e;
    } finally {
      save();
    }
  }
}
