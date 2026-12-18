<script>
  import { catalogFormatSummary } from './catalog-format.js';
  import { tabsInRange, estimateSeconds, formatDuration, batchSummary, batchCounts, cleanError } from './catalog-batch.js';

  export let spreadsheetId = '';
  /** { gsheetPrintTabs } */
  export let api = {};
  export let currentSheetId = '';
  /** (tabs, { apply, options, onProgress, isCancelled }) => Promise<{ results }> */
  export let run = async () => ({ results: [] });

  let dialog, tabs = [], loading = false, loadError = '';
  let scope = 'range', fromName = '', toName = '';
  let digitsOnly = true, skipHidden = false;
  let removeEmptyRows = true, trimGrid = true, whiteBackground = false;
  let phase = 'idle'; // idle | preview | previewed | apply | applied
  let results = new Map(), previewKey = '', cancelled = false;
  let progress = 0, current = '', waitNote = '', startedAt = 0, eta = '', summary = '', summaryError = false;
  let expanded = '';

  $: byName = new Map(tabs.map(t => [t.name, t]));
  $: fromTab = byName.get(fromName.trim());
  $: toTab = byName.get(toName.trim());
  $: currentTab = tabs.find(t => t.id === currentSheetId);
  $: target = scope === 'current'
    ? (currentTab ? [currentTab] : [])
    : (fromTab && toTab ? tabsInRange(tabs, fromTab.id, toTab.id, { digitsOnly, skipHidden }) : []);
  $: options = { removeEmptyRows, trimGrid, whiteBackground };
  $: key = JSON.stringify([target.map(t => t.id), options]);
  $: if (previewKey && key !== previewKey && (phase === 'previewed' || phase === 'applied')) resetPreview();
  $: busy = phase === 'preview' || phase === 'apply';
  $: okTabs = target.filter(t => results.get(t.id)?.status === 'ok');
  $: counts = batchCounts([...results.values()]);

  export async function show() {
    if (!dialog?.open) dialog?.showModal();
    if (busy) return;
    await loadTabs();
    if (currentTab) {
      if (!byName.has(fromName)) fromName = currentTab.name;
      if (!byName.has(toName)) toName = currentTab.name;
    }
  }

  function close() { if (!busy) dialog?.close(); }

  async function loadTabs() {
    loading = true; loadError = '';
    try {
      tabs = (await api.gsheetPrintTabs(spreadsheetId)).tabs || [];
    } catch (e) {
      loadError = cleanError(e).message;
    } finally {
      loading = false;
    }
  }

  function resetPreview() {
    results = new Map(); previewKey = ''; phase = 'idle'; summary = ''; progress = 0; expanded = '';
  }

  function pick(which, tab) {
    if (!tab) return;
    if (which === 'from') fromName = tab.name; else toName = tab.name;
  }

  async function execute(apply) {
    const list = apply ? okTabs : target;
    if (!list.length || busy) return;
    cancelled = false; summary = ''; summaryError = false; progress = 0; waitNote = ''; current = '';
    startedAt = Date.now();
    eta = formatDuration(estimateSeconds(list.length, apply));
    if (!apply) results = new Map();
    phase = apply ? 'apply' : 'preview';
    const keyAtStart = key;
    try {
      const out = await run(list, {
        apply,
        options,
        isCancelled: () => cancelled,
        onProgress: ev => {
          current = ev.tab?.name || '';
          if (ev.phase === 'wait') { waitNote = `Google đang giới hạn tốc độ – tự chờ ${Math.round(ev.waitMs / 1000)} giây rồi chạy tiếp…`; return; }
          waitNote = '';
          if (ev.phase === 'done') {
            results.set(ev.tab.id, apply ? { ...ev.result, applied: ev.result.status === 'ok' } : ev.result);
            results = results;
            progress = Math.round(((ev.index + 1) / ev.total) * 100);
            const elapsed = (Date.now() - startedAt) / 1000;
            eta = formatDuration((elapsed / (ev.index + 1)) * (ev.total - ev.index - 1));
          }
        },
      });
      for (const r of out.results || []) results.set(r.tab.id, apply ? { ...r, applied: r.status === 'ok' } : r);
      results = results;
      summary = batchSummary(out.results || [], apply);
      summaryError = (out.results || []).some(r => r.status === 'error');
      previewKey = keyAtStart;
      phase = apply ? 'applied' : 'previewed';
    } catch (e) {
      summary = 'Lỗi: ' + cleanError(e).message;
      summaryError = true;
      phase = 'idle';
    } finally {
      waitNote = ''; current = '';
    }
  }

  function statusLabel(r) {
    if (!r) return busy ? '…' : '';
    if (r.applied) return 'Đã chuẩn hóa';
    return { ok: 'Hợp lệ', skipped: 'Sai mẫu', error: 'Lỗi', cancelled: 'Chưa chạy' }[r.status] || r.status;
  }
</script>

<dialog bind:this={dialog} class="cf" aria-label="Chuẩn hóa mục lục nhiều sheet" on:cancel|preventDefault={close}>
  <header>
    <div class="head-title">
      <span class="title-ico" aria-hidden="true">
        <svg width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round">
          <path d="M2.5 4h11M2.5 8h7.5M2.5 12h5.5" />
          <path d="m11 10.5 1.5 1.5 2.5-3" />
        </svg>
      </span>
      <h2>Chuẩn hóa mục lục – Mẫu 01-01</h2>
    </div>
    <button type="button" class="x" aria-label="Đóng" title="Đóng" on:click={close} disabled={busy}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true">
        <path d="M4 4l8 8M12 4l-8 8" />
      </svg>
    </button>
  </header>

  <fieldset disabled={busy}>
    <div class="scope">
      <label><input type="radio" bind:group={scope} value="current" /> Sheet đang mở{currentTab ? ` (${currentTab.name})` : ''}</label>
      <label><input type="radio" bind:group={scope} value="range" /> Từ tab … đến tab …</label>
    </div>

    {#if scope === 'range'}
      <div class="range">
        <label class="pick">
          <span>Từ tab</span>
          <input list="cf-tabs" bind:value={fromName} placeholder="Gõ tên tab, vd 12-01" class:bad={fromName && !fromTab} />
          <span class="quick">
            <button type="button" on:click={() => pick('from', tabs[0])}>Đầu</button>
            <button type="button" on:click={() => pick('from', currentTab)}>Đang mở</button>
          </span>
        </label>
        <label class="pick">
          <span>Đến tab</span>
          <input list="cf-tabs" bind:value={toName} placeholder="Gõ tên tab, vd 12-40" class:bad={toName && !toTab} />
          <span class="quick">
            <button type="button" on:click={() => pick('to', currentTab)}>Đang mở</button>
            <button type="button" on:click={() => pick('to', tabs[tabs.length - 1])}>Cuối</button>
          </span>
        </label>
        <datalist id="cf-tabs">
          {#each tabs as t (t.id)}<option value={t.name}>{t.hidden ? '(ẩn)' : ''}</option>{/each}
        </datalist>
      </div>
      <div class="filters">
        <label><input type="checkbox" bind:checked={digitsOnly} /> Chỉ sheet tên bắt đầu bằng số</label>
        <label><input type="checkbox" bind:checked={skipHidden} /> Bỏ qua sheet ẩn</label>
        <button type="button" class="link" on:click={loadTabs} disabled={loading}>{loading ? 'Đang tải…' : 'Tải lại danh sách tab'}</button>
      </div>
    {/if}

    <div class="filters opts">
      <label><input type="checkbox" bind:checked={removeEmptyRows} /> Xóa hàng trống giữa bảng</label>
      <label><input type="checkbox" bind:checked={trimGrid} /> Cắt hàng/cột thừa</label>
      <label title="Xóa cả màu đỏ đánh dấu lỗi"><input type="checkbox" bind:checked={whiteBackground} /> Nền trắng toàn bảng</label>
    </div>
  </fieldset>

  {#if loadError}<div class="err">Không tải được danh sách tab: {loadError}</div>{/if}

  <div class="meta">
    <b>{target.length}</b> sheet trong phạm vi
    {#if target.length}· ước tính {formatDuration(estimateSeconds(target.length, false))} kiểm tra + {formatDuration(estimateSeconds(target.length, true))} chuẩn hóa{/if}
  </div>

  <div class="table" role="table" aria-label="Kết quả theo sheet">
    <div class="tr th" role="row">
      <span role="columnheader">Sheet</span><span role="columnheader">Dòng</span><span role="columnheader">Ô sửa</span>
      <span role="columnheader">Hàng xóa</span><span role="columnheader">Lưu ý</span><span role="columnheader">Trạng thái</span>
    </div>
    {#each target as t (t.id)}
      {@const r = results.get(t.id)}
      <div class="tr" role="row" class:active={current === t.name}
        on:click={() => (expanded = expanded === t.id ? '' : t.id)} on:keydown={e => e.key === 'Enter' && (expanded = expanded === t.id ? '' : t.id)} tabindex="0">
        <span role="cell" class="name">{t.name}{#if t.hidden}<small> (ẩn)</small>{/if}</span>
        <span role="cell">{r?.report ? r.report.dataRows : ''}</span>
        <span role="cell">{r?.report ? r.report.fixedCount : ''}</span>
        <span role="cell">{r?.report ? r.report.removedRows.length : ''}</span>
        <span role="cell">{r?.report?.warnings?.length || ''}</span>
        <span role="cell"><i class="chip {r?.applied ? 'done' : r?.status || ''}">{current === t.name ? (phase === 'apply' ? 'Đang ghi…' : 'Đang đọc…') : statusLabel(r)}</i></span>
      </div>
      {#if expanded === t.id && r}
        <div class="detail">{r.report ? catalogFormatSummary(r.report) : r.message}</div>
      {/if}
    {:else}
      <div class="none">{loading ? 'Đang tải danh sách tab…' : 'Chọn tab bắt đầu và tab kết thúc.'}</div>
    {/each}
  </div>

  {#if busy || progress}
    <progress value={progress} max="100"></progress>
    <div class="live">
      {#if busy}{phase === 'apply' ? 'Đang chuẩn hóa' : 'Đang kiểm tra'} {current} · còn khoảng {eta}{/if}
      {#if waitNote}<div class="wait">{waitNote}</div>{/if}
    </div>
  {/if}
  {#if summary}<div class="summary" class:error={summaryError}>{summary}</div>{/if}

  <footer>
    {#if busy}
      <button type="button" class="stop" on:click={() => (cancelled = true)} disabled={cancelled}>{cancelled ? 'Đang dừng sau tab hiện tại…' : 'Dừng'}</button>
    {:else}
      <button type="button" on:click={close}>Đóng</button>
      <button type="button" on:click={() => execute(false)} disabled={!target.length}>1. Kiểm tra {target.length} sheet</button>
      <button type="button" class="main" on:click={() => execute(true)} disabled={phase !== 'previewed' || !okTabs.length}>
        2. Chuẩn hóa {okTabs.length} sheet hợp lệ
      </button>
    {/if}
  </footer>
  {#if phase === 'previewed' && counts.skipped}
    <p class="hint">Sheet sai mẫu (A4 không phải “STT”) sẽ được bỏ qua, không bị sửa.</p>
  {/if}
</dialog>

<style>
  .cf{width:min(820px,95vw);max-height:94vh;padding:16px 18px;border:1px solid #b8c7d5;border-radius:12px;box-shadow:0 24px 60px #0f172a42;color:#1e293b;font:13px/1.45 "Segoe UI",system-ui,-apple-system,sans-serif;box-sizing:border-box}
  .cf::backdrop{background:#0f172a66}
  header{display:flex;align-items:center;justify-content:space-between;gap:10px;padding-bottom:10px;margin-bottom:10px;border-bottom:1px solid #e2e8f0}
  .head-title{display:flex;align-items:center;gap:8px}
  .title-ico{display:inline-flex;align-items:center;justify-content:center;width:26px;height:26px;border-radius:7px;background:#e6f4ea;color:#15803d}
  h2{margin:0;font-size:16px;font-weight:700;color:#0f172a}
  .x{display:inline-flex;align-items:center;justify-content:center;width:28px;height:28px;padding:0;border:0;border-radius:6px;background:transparent;cursor:pointer;color:#64748b}
  .x:hover:enabled{background:#e2e8f0;color:#0f172a}
  fieldset{border:0;margin:0;padding:0}
  .scope{display:flex;gap:18px;margin-bottom:8px;font-weight:600}
  .range{display:grid;grid-template-columns:1fr 1fr;gap:10px}
  .pick{display:flex;flex-direction:column;gap:4px;font-weight:600}
  .pick input{padding:7px 9px;border:1px solid #bbb;border-radius:5px;font:inherit;font-weight:400}
  .pick input.bad{border-color:#d93025;background:#fff6f5}
  .quick{display:flex;gap:5px}
  .quick button,.link{border:0;border-radius:4px;padding:3px 8px;background:#e8f0fe;color:#174ea6;cursor:pointer;font:inherit;font-size:12px;font-weight:400}
  .filters{display:flex;flex-wrap:wrap;gap:6px 16px;align-items:center;margin:8px 0 2px}
  .opts{padding-top:6px;border-top:1px dashed #dde3e8}
  .meta{margin:8px 0 6px;color:#3c4a57}
  .err{color:#c5221f;margin:6px 0}
  .table{max-height:300px;overflow:auto;border:1px solid #d5dce2;border-radius:6px}
  .tr{display:grid;grid-template-columns:minmax(120px,1.6fr) 60px 60px 70px 60px 120px;gap:6px;align-items:center;padding:5px 9px;border-bottom:1px solid #eef1f4;cursor:pointer}
  .tr:hover{background:#f6faf8}.tr.active{background:#fff8e1}
  .th{position:sticky;top:0;background:#f8f9fa;font-weight:700;cursor:default;z-index:1}
  .name{font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.name small{color:#888;font-weight:400}
  .chip{font-style:normal;font-size:11.5px;padding:1px 7px;border-radius:999px;background:#eef1f4;color:#465d71}
  .chip.ok{background:#e6f4ea;color:#137333}.chip.done{background:#137333;color:#fff}
  .chip.skipped{background:#fef7e0;color:#9a6700}.chip.error{background:#fce8e6;color:#c5221f}.chip.cancelled{background:#eef1f4;color:#5f6368}
  .detail{padding:6px 12px 8px 22px;white-space:pre-line;font-size:12px;line-height:1.5;color:#34495e;background:#fafbfc;border-bottom:1px solid #eef1f4}
  .none{padding:24px;text-align:center;color:#5f6368}
  progress{width:100%;height:14px;margin-top:10px;accent-color:#188038}
  .live{min-height:18px;margin-top:4px;color:#3c4a57}.wait{color:#9a6700;font-weight:600}
  .summary{margin-top:8px;font-weight:700;color:#137333}.summary.error{color:#c5221f}
  footer{display:flex;justify-content:flex-end;gap:8px;margin-top:12px}
  footer button{border:1px solid #cbd5de;border-radius:6px;padding:8px 14px;background:#fff;cursor:pointer;font:inherit}
  footer .main{background:#188038;border-color:#188038;color:#fff;font-weight:700}
  footer .stop{background:#fce8e6;border-color:#f4c7c3;color:#c5221f;font-weight:700}
  button:disabled{opacity:.5;cursor:default}
  .hint{margin:6px 0 0;font-size:12px;color:#9a6700;text-align:right}
</style>
