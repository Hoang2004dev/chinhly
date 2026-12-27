// Chuẩn hóa nhiều tab mục lục liên tiếp ("từ tab … đến tab …") trên Google Sheets.
// Google Sheets: gộp nhiều tab vào 1 yêu cầu đọc + 1 yêu cầu ghi.
// Chạy tuần tự, giãn nhịp theo quota Sheets API (~60 yêu cầu đọc và 60 ghi/phút/người dùng),
// tự chờ rồi thử lại khi Google báo vượt giới hạn, cho phép dừng giữa chừng.

export const PREVIEW_PACE_MS = 1100;   // 1 lần đọc / tab
export const APPLY_PACE_MS = 1200;     // 1 đọc + 1 ghi nguyên tử / tab
export const CATALOG_GROUP_SIZE = 10;
export const RATE_LIMIT_WAITS = Object.freeze([20000, 40000, 60000]);
export const NETWORK_RETRY_WAITS = Object.freeze([4000, 10000]);

const CODES = ['NOT_CATALOG', 'RATE_LIMIT', 'NETWORK', 'PERMISSION', 'AUTH', 'OUTCOME_UNKNOWN', 'DUPLICATE'];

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

export function isCatalogTab(tab) {
  return !tab.hidden && /^\d/.test(tab.name);
}

export function tabsForScope(tabs, {scope, fromId, toId}, activeSheetId) {
  if (scope === 'current') return tabs.filter(tab => tab.id === activeSheetId);
  if (scope !== 'range') return tabs;
  // Check both endpoints before applying the color filter. A missing tab must never widen the range.
  const range = tabsInRange(tabs.filter(isCatalogTab), fromId, toId);
  if (!range.length) throw Error('Hãy chọn lại tab đầu và tab cuối trong danh sách tab hiển thị có tên bắt đầu bằng số.');
  return range;
}

/** Tệp cục bộ không phải giãn nhịp theo quota Google. */
export function estimateSeconds(count, apply, local = false) {
  if (local) return Math.max(1, Math.round(count * 0.15));
  // Mỗi nhóm một lượt gọi, cộng thời gian đọc/ghi dữ liệu của từng tab.
  const perGroup = (apply ? APPLY_PACE_MS + 1200 : PREVIEW_PACE_MS + 500) / 1000;
  return Math.max(1, Math.round(Math.ceil(count / CATALOG_GROUP_SIZE) * perGroup + count * 0.3));
}

export function formatDuration(seconds) {
  const s = Math.max(0, Math.round(seconds));
  return s < 60 ? `${s} giây` : `${Math.floor(s / 60)} phút ${String(s % 60).padStart(2, '0')} giây`;
}

/**
 * call(tab) trả về báo cáo của Rust (`CatalogFormatReport`).
 * callMany(tabs) (tùy chọn) xử lý cả nhóm trong một yêu cầu, trả [{ id, report?, error? }].
 * Nhóm lỗi mà chắc chắn chưa ghi gì thì chạy lại từng tab để biết tab nào hỏng.
 * Kết quả: [{ tab, status: 'ok'|'skipped'|'error'|'cancelled', report?, code?, message? }]
 */
export async function runCatalogBatch({
  tabs, call, callMany = null, groupSize = CATALOG_GROUP_SIZE, apply = false, paceMs = apply ? APPLY_PACE_MS : PREVIEW_PACE_MS,
  sleep = ms => new Promise(r => setTimeout(r, ms)), isCancelled = () => false, onProgress = () => {},
}) {
  const results = [], total = tabs.length;
  let stopReason = '';
  const waitFor = async ms => {
    // Chờ theo từng nhịp ngắn để nút Dừng phản hồi ngay.
    for (let left = ms; left > 0 && !isCancelled(); left -= 500) await sleep(Math.min(500, left));
  };
  const attempt = async (run, index) => {
    const tab = tabs[index];
    for (let rateTries = 0, netTries = 0; ;) {
      try {
        return { value: await run() };
      } catch (err) {
        const { code, message } = cleanError(err);
        let ms = 0;
        if (code === 'RATE_LIMIT' && rateTries < RATE_LIMIT_WAITS.length) ms = RATE_LIMIT_WAITS[rateTries++];
        // Đọc lỗi mạng thì thử lại; ghi lỗi mạng đã thành OUTCOME_UNKNOWN ở Rust nên không lặp lại.
        if (code === 'NETWORK' && netTries < NETWORK_RETRY_WAITS.length) ms = NETWORK_RETRY_WAITS[netTries++];
        if (ms && !isCancelled()) {
          onProgress({ phase: 'wait', index, total, tab, waitMs: ms });
          await waitFor(ms);
          if (!isCancelled()) continue;
        }
        return { code, message };
      }
    }
  };
  const stopFor = ({ code, message }) => {
    if (code === 'OUTCOME_UNKNOWN') return 'Đã dừng: chưa rõ Google đã áp dụng tab trước hay chưa.';
    if (code === 'AUTH' || (code === 'PERMISSION' && /không có quyền truy cập/i.test(message))) return 'Đã dừng do lỗi quyền truy cập Google Sheet.';
    return code === 'RATE_LIMIT' ? 'Đã dừng: Google vẫn giới hạn tốc độ sau nhiều lần chờ.' : '';
  };
  const failed = (tab, { code, message }) => ({ tab, status: code === 'NOT_CATALOG' ? 'skipped' : 'error', code, message });
  const finish = result => {
    results.push(result);
    onProgress({ phase: 'done', index: results.length - 1, total, tab: result.tab, result });
  };
  const pause = async () => { if (results.length < total && !isCancelled() && !stopReason) await waitFor(paceMs); };

  while (results.length < total) {
    const start = results.length;
    if (isCancelled() || stopReason) {
      results.push({ tab: tabs[start], status: 'cancelled', message: stopReason || 'Đã dừng theo yêu cầu.' });
      continue;
    }
    const group = tabs.slice(start, start + (callMany ? groupSize : 1));
    onProgress({ phase: 'run', index: start, total, tab: group[0] });
    if (group.length > 1) {
      const out = await attempt(() => callMany(group), start);
      if (out.value) {
        const byId = new Map(out.value.map(item => [item.id, item]));
        for (const tab of group) {
          const item = byId.get(tab.id);
          finish(item?.report ? { tab, status: 'ok', report: item.report }
            : failed(tab, cleanError(item?.error || 'Không nhận được kết quả của sheet này.')));
        }
        await pause();
        continue;
      }
      // Lỗi quyền có thể chỉ do một tab bị khóa, nên vẫn thử từng tab.
      stopReason = out.code === 'PERMISSION' ? '' : stopFor(out);
      if (stopReason) {
        for (const tab of group) finish(failed(tab, out));
        continue;
      }
      await waitFor(paceMs);
    }
    for (const [i, tab] of group.entries()) {
      if (isCancelled() || stopReason) break;
      if (i) onProgress({ phase: 'run', index: start + i, total, tab });
      const out = await attempt(() => call(tab), start + i);
      if (out.value) finish({ tab, status: 'ok', report: out.value });
      else { stopReason = stopFor(out); finish(failed(tab, out)); }
      await pause();
    }
  }
  return results;
}

export function batchCounts(results) {
  const count = { ok: 0, skipped: 0, error: 0, cancelled: 0, fixed: 0, removed: 0, notes: 0, warnings: 0 };
  for (const r of results) {
    count[r.status]++;
    if (r.report) {
      count.fixed += r.report.fixedCount || 0;
      count.removed += r.report.removedRows?.length || 0;
      count.notes += r.report.clearedNotes || 0;
      count.warnings += r.report.warnings?.length || 0;
    }
  }
  return count;
}

export const MAX_TABS = 20;
export const MAX_READ_TABS = 40;
export const READ_CONCURRENCY = 4;
export const MAX_WRITE = 50000;
const errorMessage = e => String(e?.message || e);
export const tabRef = ({id, name}) => ({id, name});
export const outcome = (tab, status, reason) => ({
  ...tabRef(tab), status, reason, changes: [], lastRow: 0, blankCount: 0
});

export async function fingerprint(sheet, values) {
  // Include the editable fields separately to verify the expected post-write state.
  const data = JSON.stringify([sheet.id, sheet.name, sheet.signature, values]);
  const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(data));
  return Array.from(new Uint8Array(digest), b => b.toString(16).padStart(2, '0')).join('');
}

function* groups(rows, limit = Infinity, maxTabs = MAX_TABS) {
  let batch = [], count = 0;
  for (const row of rows) {
    const size = row.changes?.length || 0;
    if (batch.length && (batch.length === maxTabs || count + size > limit)) {
      yield batch;
      batch = [];
      count = 0;
    }
    batch.push(row);
    count += size;
  }
  if (batch.length) yield batch;
}

// A bad tab should not prevent independent tabs from being checked. Never
// split/replay a write, nor fan out authentication, network or quota errors.
async function readGroup(source, tabs, stopped) {
  try {
    const data = await source.read(tabs.map(tabRef));
    if (data.length !== tabs.length) throw Error('Số tab trả về không khớp yêu cầu.');
    const byId = new Map(data.map(s => [s.id, s]));
    return tabs.map(tab => {
      const model = byId.get(tab.id);
      return model?.name === tab.name ? model : {...tabRef(tab), error:'Tab đã đổi tên hoặc bị xóa.'};
    });
  } catch (e) {
    const error = errorMessage(e);
    if (tabs.length === 1 || stopped() || /^(AUTH|NETWORK|RATE_LIMIT|PERMISSION):/.test(error)) {
      return tabs.map(tab => ({...tabRef(tab), error}));
    }
    const mid = Math.floor(tabs.length / 2);
    const left = await readGroup(source, tabs.slice(0, mid), stopped);
    if (stopped()) return left;
    return left.concat(await readGroup(source, tabs.slice(mid), stopped));
  }
}

async function previewGroup(source, tabs, originals, stopped, snapshots = null) {
  const data = await readGroup(source, tabs, stopped);
  return Promise.all(data.map(async sheet => {
    if (sheet.error) return outcome(sheet, 'error', sheet.error);
    if (snapshots) snapshots.set(sheet.id, sheet);
    try {
      const plan = await source.plan(sheet, originals?.get(sheet.id));
      // For tools with checkboxes the limit applies to the selected cells only.
      if (source.liveSync && !source.select && plan.changes.length > MAX_WRITE)
        return outcome(sheet, 'skipped', 'Tab có hơn 50.000 ô cần sửa trong một lượt.');
      return plan;
    } catch (e) {
      return outcome(sheet, 'error', errorMessage(e));
    }
  }));
}

const yieldUI = () => new Promise(resolve => setTimeout(resolve, 0));
const never = () => false;
const connectionFailure = row => row.status === 'error' && /^(NETWORK|RATE_LIMIT|AUTH):/.test(row.reason);
function progress(options, current, total, name) {
  options.onProgress?.({current, total, name});
}

async function preview(source, options, backup, snapshots = null) {
  const stopped = options.isCancelled || never;
  const originals = backup ? new Map(backup.rows.map(row => [row.id, row])) : null;
  const scoped = tabsForScope(source.tabs, source.settings, source.activeSheetId);
  const tabs = backup ? backup.rows : source.acceptTab ? scoped.filter(t => source.acceptTab(t,source.settings)) : scoped;
  if (!tabs.length) throw Error('Không có tab phù hợp với phạm vi và màu đã chọn.');
  const available = new Map(source.tabs.map(t => [t.id, t.name]));
  const isEligible = tab => /^\d/.test(tab.name) && available.get(tab.id) === tab.name;
  // Filter eligible tabs before batching so every API request packs up to MAX_READ_TABS valid tabs.
  const eligible = tabs.filter(isEligible);
  const batches = [...groups(eligible, Infinity, MAX_READ_TABS)];
  const results = new Map();
  let doneCount = tabs.length - eligible.length;

  if (batches.length && !stopped()) {
    // Run the first batch alone to verify auth/quota and warm HTTP/2 before fanning out.
    const first = batches[0];
    progress(options, Math.min(doneCount, tabs.length), tabs.length, first[0].name);
    const firstPlans = await previewGroup(source, first, originals, stopped, snapshots);
    const firstFail = firstPlans.find(connectionFailure);
    if (firstFail && !stopped()) throw Error(firstFail.reason);
    for (const p of firstPlans) results.set(p.id, p);
    doneCount += first.length;
    progress(options, Math.min(doneCount, tabs.length), tabs.length, first.at(-1).name);
    await yieldUI();
  }

  if (batches.length > 1 && !stopped()) {
    const concurrency = source.liveSync ? Math.min(READ_CONCURRENCY, batches.length - 1) : 1;
    let cursor = 1, fatalError = '';
    const worker = async () => {
      while (!stopped() && !fatalError) {
        const idx = cursor++;
        if (idx >= batches.length) break;
        const group = batches[idx];
        progress(options, Math.min(doneCount, tabs.length), tabs.length, group[0].name);
        const plans = await previewGroup(source, group, originals, () => stopped() || !!fatalError, snapshots);
        const failed = plans.find(connectionFailure);
        if (failed && !stopped()) {
          if (!fatalError) fatalError = failed.reason;
          break;
        }
        for (const p of plans) results.set(p.id, p);
        doneCount += group.length;
        progress(options, Math.min(doneCount, tabs.length), tabs.length, group.at(-1).name);
        if (concurrency === 1) await yieldUI();
      }
    };
    await Promise.all(Array.from({ length: concurrency }, worker));
    if (fatalError && !stopped()) throw Error(fatalError);
  }

  const rows = [];
  for (const tab of tabs) {
    if (stopped() && !results.has(tab.id) && isEligible(tab)) break;
    rows.push(results.get(tab.id) || outcome(tab, 'skipped', backup ? 'Tab đã đổi tên, bị ẩn hoặc bị xóa.' : 'Tên tab không bắt đầu bằng số.'));
  }
  const report = {rows, ...source.settings, restore:!!backup, createdAt:backup?.createdAt, cancelled:stopped()};
  if (source.settings.scope === 'range') {
    report.fromName = scoped[0].name;
    report.toName = scoped.at(-1).name;
  }
  return report;
}

async function applyPlans(source, report, prior, key, storage, options) {
  const stopped = options.isCancelled || never;
  const originals = prior && new Map(prior.rows.map(row => [row.id,row]));
  // Restrict both the preview and the fresh read to the same user choices.
  // Only the fresh read ever supplies coordinates for the write.
  const select = source.select?.(options);
  if (select) {
    const rows = [];
    for (const row of report.rows) {
      const selected = await select(row);
      if (source.liveSync && selected.changes.length > MAX_WRITE)
        throw Error('Tab ' + row.name + ' vượt giới hạn 50.000 ô. Hãy chọn ít ô hơn.');
      rows.push(selected);
    }
    report = {...report, rows};
  }
  const targets = report.rows.filter(t => t.status === 'ready');
  // A tab may have moved out of the range since preview. A current-tab preview stays on its original tab.
  const scoped = source.settings.scope === 'range' ? tabsForScope(source.tabs, source.settings) : source.tabs;
  const available = new Map(scoped.filter(t => !source.acceptTab || source.acceptTab(t,source.settings)).map(t => [t.id,t.name]));
  const results = new Map();
  const backup = {key, createdAt:new Date().toISOString(), skipBlanks:report.skipBlanks, rows:[]};
  const finish = (row, status, reason) => results.set(row.id, {...row, status, reason});
  let halt = false, message = '', previous = null;
  async function discardUnsent(batch) {
    if (!storage || report.restore) return;
    backup.rows.length -= batch.length;
    try {
      await storage.save(key, backup.rows.length ? backup : previous);
    } catch (e) {
      halt = true;
      message = 'Không thể cập nhật bản sao lưu sau khi ngừng ghi. ' + errorMessage(e);
    }
  }
  async function writeAndCheck(batch) {
    if (!batch.length || stopped()) return;
    if (storage && !report.restore) {
      // Persist only work about to be sent, including an in-flight batch whose
      // response might be lost. Restore requires an exact post-write fingerprint.
      try {
        if (!backup.rows.length) previous = await storage.load(key);
        if (stopped()) return;
        backup.rows.push(...batch);
        await storage.save(key, backup);
      } catch (e) {
        message = 'Không thể sao lưu STT. Đã dừng trước khi ghi lô này. ' + errorMessage(e);
        for (const row of batch) finish(row, 'error', message);
        halt = true;
        return;
      }
      if (stopped()) return discardUnsent(batch);
    }
    const payload = batch.map(({id,changes}) => ({id, changes:changes.map(source.serialize)}));
    let writeError = '';
    try {
      await source.write(payload, report.restore);
    } catch (e) {
      writeError = errorMessage(e);
      if (!source.liveSync || /^(PERMISSION|AUTH|RATE_LIMIT):/.test(writeError)) {
        await discardUnsent(batch);
        for (const row of batch) finish(row, 'error', writeError);
        if (/^(AUTH|RATE_LIMIT):/.test(writeError)) halt = true;
        return;
      }
      // A lost response does not prove the write failed. Read once, never resend.
    }
    for (const group of groups(batch)) {
      const checked = source.verify ? await readGroup(source, group, never) : await previewGroup(source, group, null, never);
      for (const [i, row] of group.entries()) {
        const actual = checked[i];
        const verified = source.verify && !actual?.error ? await source.verify(actual, row) : actual?.beforeHash === row.afterHash;
        if (verified) {
          finish(row, 'applied', ['Đã đọc lại và xác nhận.',row.reason].filter(Boolean).join(' '));
        } else {
          const reason = actual?.status === 'error' ? actual.reason : 'Dữ liệu đọc lại không khớp.';
          finish(row, 'unknown', [writeError,reason,'Hãy kiểm tra tab này.'].filter(Boolean).join(' '));
          halt = true;
        }
      }
    }
  }

  // Online writes have independent checkpoints. Local changes go into one
  // worker transaction so Ctrl+Z undoes the whole run.
  const local = [];
  for (const batch of groups(targets, source.liveSync ? MAX_WRITE : Infinity)) {
    if (halt || stopped()) break;
    progress(options, results.size + local.length, targets.length, batch[0].name);
    const candidates = batch.filter(t => available.get(t.id) === t.name);
    const fresh = candidates.length ? await previewGroup(source, candidates, originals, stopped) : [];
    if (stopped()) break;
    if (fresh.some(connectionFailure)) halt = true;
    const plans = new Map(fresh.map(p => [p.id,p]));
    const accepted = [];
    for (const row of batch) {
      const plan = plans.get(row.id);
      const current = plan && select ? await select(plan) : plan;
      if (current?.status === 'error') finish(row, 'error', current.reason);
      else if (current?.status !== 'ready' || current.beforeHash !== row.beforeHash ||
          current.afterHash !== row.afterHash) finish(row, 'changed', 'Tab đã thay đổi sau khi xem trước.');
      else accepted.push(current);
    }
    if (halt) break;
    if (source.liveSync) await writeAndCheck(accepted);
    else local.push(...accepted);
    progress(options, results.size + local.length, targets.length, batch.at(-1).name);
    await yieldUI();
  }
  if (!source.liveSync && local.length && !halt && !stopped()) {
    progress(options, results.size, targets.length, 'Ghi và kiểm tra kết quả');
    await writeAndCheck(local);
  }
  if (halt && !message) message = 'Đã dừng các lô tiếp theo. Hãy kiểm tra những tab được báo lỗi.';
  for (const row of targets) if (!results.has(row.id)) finish(row, 'cancelled', 'Chưa ghi.');
  progress(options, targets.length, targets.length, '');
  return {...report, rows:report.rows.map(t => results.get(t.id) || t), message, cancelled:stopped()};
}

// Both catalog tools use the same preview, exclusion, cancellation and
// readback checks. Only the serial tool persists a reversible value backup.
export function createCatalogTask(book, key, tool) {
  const {storage, label} = tool;
  let last = null, lastSnapshots = null, prior = null, busy = false, settings;
  async function run(fn, allowReadOnly = false) {
    if (busy) throw Error('Đang xử lý ' + label + '.');
    if (!key) throw Error('Không xác định được bảng. Hãy mở lại tệp.');
    busy = true;
    const execute = (provider, tabs, readOnly) => fn({
      readOnly: !!readOnly,
      tabs, liveSync:!!book.liveSync, activeSheetId:tool.activeSheetId,
      get settings() { return settings; },
      read:group => tool.read(provider, group, settings),
      write:(batch, restore) => tool.write(provider, batch, restore),
      plan:(sheet, original) => tool.plan(readOnly ? {...sheet, protected:true} : sheet, settings, original),
      acceptTab:tool.acceptTab,
      verify:tool.verify,
      select:tool.select,
      serialize:tool.serialize
    });
    try {
      if (book.liveSync) return await book.withCatalogBatch(source => execute(source, source.tabs, source.readOnly), allowReadOnly);
      const info = await book.info();
      if (info.readOnly && !allowReadOnly) throw Error('Tệp Excel đang ở chế độ chỉ đọc.');
      return await execute(book, info.sheets, info.readOnly);
    } finally { busy = false; }
  }
  function scan(options = {}, restore = false) {
    return run(async source => {
      last = null;
      lastSnapshots = null;
      prior = restore ? await storage.load(key) : null;
      if (restore && (prior?.key !== key || !prior.rows?.length))
        throw Error('Chưa có bản sao lưu STT cho bảng này trên máy.');
      settings = tool.settings(options, prior);
      const snapshots = restore ? null : new Map();
      const report = await preview(source, options, prior, snapshots);
      if (source.readOnly) report.readOnly = true;
      if (!report.cancelled) {
        last = report;
        lastSnapshots = snapshots;
      }
      return report;
    }, tool.allowReadOnlyScan);
  }
  // Tính lại phương án trên bản chụp vừa đọc (ví dụ bật/tắt bỏ dòng trống) mà không cần tải lại từ Google.
  // Khi bấm áp dụng, apply vẫn đọc tươi từ Google và đối chiếu vân tay như bình thường.
  async function replan(options = {}) {
    if (busy) throw Error('Đang xử lý ' + label + '.');
    if (!last || !lastSnapshots || last.restore) return scan(options);
    busy = true;
    try {
      const nextSettings = tool.settings({...settings, ...options}, null);
      const readOnly = !!last.readOnly;
      const rows = await Promise.all(last.rows.map(async row => {
        const sheet = lastSnapshots.get(row.id);
        if (!sheet) return row;
        try {
          const plan = await tool.plan(readOnly ? {...sheet, protected:true} : sheet, nextSettings, null);
          if (book.liveSync && !tool.select && plan.changes.length > MAX_WRITE)
            return outcome(sheet, 'skipped', 'Tab có hơn 50.000 ô cần sửa trong một lượt.');
          return plan;
        } catch (e) {
          return outcome(sheet, 'error', errorMessage(e));
        }
      }));
      settings = nextSettings;
      const next = {...last, ...nextSettings, rows};
      last = next;
      return next;
    } finally { busy = false; }
  }
  // Kiểm tra lại vài tab sau khi người dùng sửa. Chỉ đọc và không khóa bảng;
  // khi ghi, apply vẫn đọc lại và so dấu vân tay như bình thường.
  async function refresh(report, ids) {
    if (busy || !settings) throw Error('Đang xử lý ' + label + '.');
    const tabs = report.rows.filter(row => ids.includes(row.id)).map(tabRef);
    const using = settings;
    busy = true;
    try {
      const plans = new Map();
      for (const group of groups(tabs, Infinity, MAX_READ_TABS)) {
        const sheets = await tool.read(book, group, using);
        for (const tab of group) {
          const sheet = sheets.find(s => s.id === tab.id);
          if (sheet?.name !== tab.name) throw Error('Tab đã đổi tên hoặc bị xóa.');
          plans.set(tab.id, await tool.plan(report.readOnly ? {...sheet, protected:true} : sheet, using));
        }
      }
      const next = {...report, rows:report.rows.map(row => plans.get(row.id) || row)};
      if (last === report) last = next;
      return next;
    } finally { busy = false; }
  }
  return {
    refresh,
    replan,
    scan: options => scan(options),
    ...(storage ? {restorePreview: options => scan(options, true)} : {}),
    apply(report, options = {}) {
      return run(async source => {
        if (report?.readOnly) throw Error('Kết quả quét chỉ đọc. Hãy quét lại trước khi ghi.');
        if (!last || report !== last || report.cancelled || report.restore !== !!prior)
          throw Error('Hãy quét lại trước khi ghi.');
        last = null;
        lastSnapshots = null;
        const execute = async () => {
          if (prior && (await storage.load(key))?.createdAt !== prior.createdAt)
            throw Error('Bản sao lưu đã thay đổi. Hãy xem lại trước khi khôi phục.');
          return applyPlans(source, report, prior, key, storage, options);
        };
        const locks = globalThis.navigator?.locks;
        if (!locks) return execute();
        return locks.request('doi-chieu.catalog.' + key, {ifAvailable:true}, lock => {
          if (!lock) throw Error('Một cửa sổ khác đang xử lý bảng này.');
          return execute();
        });
      });
    }
  };
}
