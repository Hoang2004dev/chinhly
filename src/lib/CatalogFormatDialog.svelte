<script>
  import { tick } from 'svelte';
  import './ui/tool-dialog.css';
  import SelectMenu from './ui/SelectMenu.svelte';
  import {
    CATALOG_FORMAT_DEFAULTS, CATALOG_STANDARD, catalogFormatBrief, catalogFormatChanges,
    eligibleTabs, groupCounts, loadCatalogFormatOptions, resultGroup, sameCatalogFormatOptions,
    saveCatalogFormatOptions, toggleTab
  } from './catalog-format.js';
  import { summarizeSheetColors } from './sheet-done.js';
  import { tabsInRange, estimateSeconds, formatDuration, batchCounts, cleanError } from './catalog-batch.js';

  /** Mã Google Sheet hoặc mã tệp Excel cục bộ đang mở. */
  export let spreadsheetId = '';
  export let liveSync = true;
  /** { gsheetPrintTabs } */
  export let api = {};
  export let currentSheetId = '';
  /** (tabs, { apply, options, onProgress, isCancelled }) => Promise<{ results, info? }> */
  export let run = async () => ({ results: [] });
  /** Mở một sheet trong khung Excel để người dùng tự sửa. */
  export let onopensheet = () => {};
  /** Format nhanh ngay sheet đang mở theo cấu hình hiện tại. */
  export let onquickformat = null;

  const STEPS = [['select', 'Chọn sheet'], ['review', 'Xem trước'], ['done', 'Kết quả']];
  const FILTERS = [['all', 'Tất cả'], ['ready', 'Sẵn sàng'], ['warn', 'Có lưu ý'], ['skipped', 'Sai mẫu'], ['error', 'Lỗi'], ['pending', 'Chưa kiểm tra']];
  const DONE_FILTERS = { ready: 'Đã xong', warn: 'Đã xong, có lưu ý', pending: 'Chưa chạy' };
  const LABELS = { ready: 'Sẵn sàng', warn: 'Có lưu ý', skipped: 'Sai mẫu', error: 'Lỗi', pending: 'Chưa kiểm tra' };

  let dialog, heading, listBox;
  let tabs = [], loadedId = '', loading = false, loadError = '';
  let step = 'select', busy = ''; // busy: '' | 'check' | 'apply'
  let resume = false;

  // Bước 1
  let chosen = new Set(), anchor = '', query = '', digitsOnly = true, skipHidden = false, colorFilter = 'all';
  let fromId = '', toId = '';
  const initialOptions = loadCatalogFormatOptions();
  let removeEmptyRows = initialOptions.removeEmptyRows, trimGrid = initialOptions.trimGrid;
  let blackText = initialOptions.blackText, whiteBackground = initialOptions.whiteBackground;
  let hideExtraCols = initialOptions.hideExtraCols, showExtraCols = initialOptions.showExtraCols;
  let clearNotes = initialOptions.clearNotes;
  let savedOptions = { ...initialOptions }, configNotice = '';

  // Bước 2–3
  let batch = [], checks = new Map(), applied = new Map(), excluded = new Set();
  let filter = 'all', expanded = '', message = '';
  let cancelled = false, progress = { done: 0, total: 0 }, current = '', waitNote = '', eta = '';

  $: currentTab = tabs.find(t => t.id === currentSheetId);
  $: baseEligible = eligibleTabs(tabs, { digitsOnly, skipHidden });
  $: colorStats = summarizeSheetColors(baseEligible);
  $: if (colorFilter.startsWith('color:') && !colorStats.colors.some(c => c.key === colorFilter.slice(6))) colorFilter = 'all';
  $: activeTabColors = colorFilter === 'all' ? null
    : colorFilter === 'uncolored' ? ['']
      : colorFilter === 'colored' ? colorStats.colors.map(c => c.key)
        : [colorFilter.slice(6)];
  $: eligible = eligibleTabs(baseEligible, { digitsOnly: false, tabColors: activeTabColors });
  $: tabOptions = eligible.map(t => ({ value: t.id, label: t.name, dot: t.color }));
  $: visible = eligibleTabs(eligible, { digitsOnly: false, query });
  $: target = eligible.filter(t => chosen.has(t.id));
  $: allVisibleChosen = visible.length > 0 && visible.every(t => chosen.has(t.id));
  $: rangeTabs = eligibleTabs(tabsInRange(tabs, fromId, toId, { digitsOnly, skipHidden }), { digitsOnly: false, tabColors: activeTabColors });
  $: options = { removeEmptyRows, trimGrid, blackText, whiteBackground, hideExtraCols, showExtraCols, clearNotes };
  $: optionsDirty = !sameCatalogFormatOptions(options, savedOptions);
  $: optionsIsDefault = sameCatalogFormatOptions(options, CATALOG_FORMAT_DEFAULTS);
  $: colorAction = blackText ? 'đổi chữ sang màu đen' : 'giữ màu chữ hiện có';

  $: results = step === 'done' ? applied : checks;
  $: counts = groupCounts(batch, results);
  $: if (filter !== 'all' && !counts[filter]) filter = 'all';
  $: rows = filter === 'all' ? batch : batch.filter(t => resultGroup(results.get(t.id)) === filter);
  $: okTabs = batch.filter(t => checks.get(t.id)?.status === 'ok' && !excluded.has(t.id));
  $: redo = batch.filter(t => ['error', 'pending'].includes(resultGroup(results.get(t.id))));
  $: totals = batchCounts(okTabs.map(t => checks.get(t.id)));
  $: doneCounts = batchCounts([...applied.values()]);

  export async function show() {
    if (!dialog?.open) dialog?.showModal();
    if (busy) return;
    const keep = resume && loadedId === spreadsheetId;
    resume = false;
    if (!keep) reset();
    await loadTabs();
    if (keep) reconcile();
    else if (!chosen.size) pickCurrent();
  }

  function applyOptionValues(src) {
    removeEmptyRows = src.removeEmptyRows;
    trimGrid = src.trimGrid;
    blackText = src.blackText;
    whiteBackground = src.whiteBackground;
    hideExtraCols = src.hideExtraCols;
    showExtraCols = src.showExtraCols;
    clearNotes = src.clearNotes;
  }

  function saveConfig(notice = 'Đã lưu cấu hình cho Format nhanh (Ctrl+Alt+F).') {
    savedOptions = saveCatalogFormatOptions(options);
    applyOptionValues(savedOptions);
    configNotice = notice;
  }

  function resetConfigDefaults() {
    savedOptions = saveCatalogFormatOptions(CATALOG_FORMAT_DEFAULTS);
    applyOptionValues(savedOptions);
    configNotice = 'Đã khôi phục cấu hình mặc định cho Ctrl+Alt+F.';
  }

  function runQuickFromDialog() {
    if (!currentTab || busy || !onquickformat) return;
    const saved = saveCatalogFormatOptions(options);
    savedOptions = saved;
    applyOptionValues(saved);
    configNotice = '';
    dialog?.close();
    onquickformat(saved);
  }

  function reset() {
    if (loadedId !== spreadsheetId) tabs = [];
    step = 'select'; chosen = new Set(); anchor = ''; query = ''; fromId = ''; toId = ''; colorFilter = 'all';
    savedOptions = loadCatalogFormatOptions();
    applyOptionValues(savedOptions);
    configNotice = '';
    clearResults();
  }

  function clearResults() {
    batch = []; checks = new Map(); applied = new Map(); excluded = new Set();
    filter = 'all'; expanded = ''; message = '';
  }

  function close() { if (!busy) dialog?.close(); }

  async function loadTabs() {
    const id = spreadsheetId;
    loading = true; loadError = '';
    try {
      const list = (await api.gsheetPrintTabs(id)).tabs || [];
      if (id === spreadsheetId) { tabs = list; loadedId = id; }
    } catch (e) {
      loadError = cleanError(e).message;
    } finally {
      loading = false;
    }
    await tick();
  }

  // Tab có thể đã đổi tên hoặc bị xóa trong lúc người dùng rời hộp thoại để sửa sheet.
  function reconcile() {
    const byId = new Map(tabs.map(t => [t.id, t]));
    for (const old of batch) if (byId.get(old.id)?.name !== old.name) checks.delete(old.id);
    batch = batch.filter(t => byId.has(t.id)).map(t => byId.get(t.id));
    checks = checks;
    if (!batch.length) step = 'select';
  }

  function pickCurrent() {
    if (!currentTab) return;
    if (!/^\d/.test(currentTab.name)) digitsOnly = false;
    if (currentTab.hidden) skipHidden = false;
    query = '';
    colorFilter = 'all';
    chosen = new Set([currentTab.id]);
    anchor = currentTab.id;
  }

  function toggle(e, tab) {
    chosen = toggleTab(chosen, visible, tab.id, e.currentTarget.checked, { shift: e.shiftKey, anchor });
    anchor = tab.id;
  }

  function toggleVisible() {
    const next = new Set(chosen);
    for (const t of visible) if (allVisibleChosen) next.delete(t.id); else next.add(t.id);
    chosen = next;
  }

  function toggleExcluded(id) {
    const next = new Set(excluded);
    if (!next.delete(id)) next.add(id);
    excluded = next;
  }

  async function goTo(next) {
    step = next; filter = 'all'; expanded = '';
    await tick();
    heading?.focus();
  }

  function back() { clearResults(); goTo('select'); }

  function openSheet(tab) {
    // Sheet sắp được sửa tay nên kết quả kiểm tra cũ không còn đúng.
    if (step === 'done') {
      batch = batch.filter(t => applied.get(t.id)?.status !== 'ok');
      checks = new Map(); applied = new Map();
    } else { checks.delete(tab.id); checks = checks; }
    step = 'review'; filter = 'all'; expanded = ''; message = '';
    resume = true;
    dialog.close();
    onopensheet(tab.id);
  }

  async function execute(list, apply) {
    if (!list.length || busy) return;
    busy = apply ? 'apply' : 'check';
    cancelled = false; message = ''; waitNote = ''; current = '';
    progress = { done: 0, total: list.length };
    eta = formatDuration(estimateSeconds(list.length, apply, !liveSync));
    const startedAt = Date.now();
    const store = result => {
      if (apply) { applied.set(result.tab.id, result); applied = applied; }
      else { checks.set(result.tab.id, result); checks = checks; }
    };
    try {
      const out = await run(list, {
        apply,
        options,
        isCancelled: () => cancelled,
        onProgress: ev => {
          current = ev.tab?.id || '';
          if (ev.phase === 'wait') {
            waitNote = ev.waitMs ? `Google đang bận – tự chờ ${Math.round(ev.waitMs / 1000)} giây rồi chạy tiếp.` : '';
            return;
          }
          waitNote = '';
          if (ev.phase === 'run') { scrollToCurrent(); return; }
          store(ev.result);
          current = '';
          const done = ev.index + 1;
          progress = { done, total: ev.total };
          eta = formatDuration(((Date.now() - startedAt) / 1000 / done) * (ev.total - done));
        },
      });
      for (const r of out.results || []) store(r);
      if (apply) {
        if ((out.results || []).some(r => r.status === 'ok') && !out.info)
          message = liveSync
            ? 'Đã ghi lên Google nhưng chưa tải lại được dữ liệu. Hãy tải lại Google Sheet trước khi sửa tiếp.'
            : 'Đã chuẩn hóa nhưng chưa hiển thị lại được sheet đang mở. Hãy chuyển sang sheet khác rồi quay lại.';
        batch = list;
        await goTo('done');
      }
    } catch (e) {
      message = cleanError(e).message;
      // Lỗi sau khi đã ghi một phần: vẫn phải cho biết sheet nào đã đổi.
      if (apply && applied.size) {
        batch = list;
        await goTo('done');
      }
    } finally {
      busy = ''; waitNote = ''; current = '';
    }
  }

  async function scrollToCurrent() {
    await tick();
    listBox?.querySelector('.row.running')?.scrollIntoView({ block: 'nearest' });
  }

  async function startCheck() {
    const list = target;
    savedOptions = saveCatalogFormatOptions(options);
    configNotice = '';
    clearResults();
    batch = list;
    await goTo('review');
    await execute(list, false);
  }

  async function recheck() {
    const list = redo;
    if (step === 'done') { clearResults(); batch = list; await goTo('review'); }
    await execute(list, false);
  }
</script>

<dialog bind:this={dialog} class="tool-dialog" aria-labelledby="cf-title" on:cancel|preventDefault={close}>
  <div class="head">
    <h2 id="cf-title" tabindex="-1" bind:this={heading}>Chuẩn hóa mục lục</h2>
    <ol class="steps">
      {#each STEPS as [id, label], i}
        <li class:on={step === id} aria-current={step === id ? 'step' : undefined}><b>{i + 1}</b>{label}</li>
      {/each}
    </ol>
    <button type="button" class="x" aria-label="Đóng" title={busy ? 'Hãy bấm Dừng trước khi đóng' : 'Đóng'} on:click={close} disabled={!!busy}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M4 4l8 8M12 4l-8 8" /></svg>
    </button>
  </div>

  <div class="body">
    {#if step === 'select'}
      <p class="lead">Chọn các sheet cần đưa về mẫu 01-01. Bước tiếp theo chỉ kiểm tra, chưa sửa gì.</p>

      <div class="bar">
        <input type="search" bind:value={query} placeholder="Tìm tên sheet…" aria-label="Tìm tên sheet" />
        <button type="button" on:click={pickCurrent} disabled={!currentTab}>Chỉ sheet đang mở</button>
        <button type="button" on:click={toggleVisible} disabled={!visible.length}>{allVisibleChosen ? 'Bỏ chọn' : 'Chọn'} tất cả ({visible.length})</button>
      </div>

      <div class="bar range">
        <label>Từ
          <SelectMenu bind:value={fromId} options={tabOptions} ariaLabel="Từ sheet" placeholder="Sheet đầu…" width="170px" />
        </label>
        <label>đến
          <SelectMenu bind:value={toId} options={tabOptions} ariaLabel="Đến sheet" placeholder="Sheet cuối…" width="170px" />
        </label>
        <button type="button" on:click={() => (chosen = new Set(rangeTabs.map(t => t.id)))} disabled={!rangeTabs.length}>Chọn dãy này{rangeTabs.length ? ` (${rangeTabs.length})` : ''}</button>
      </div>

      {#if colorStats.total > 0}
        <div class="color-filter-bar" role="group" aria-label="Lọc sheet theo màu tab">
          <span class="cf-label">Màu tab:</span>
          <button type="button" class="cf-chip" class:active={colorFilter === 'all'} on:click={() => (colorFilter = 'all')}>Tất cả <small>{colorStats.total}</small></button>
          {#if colorStats.uncoloredCount > 0}
            <button type="button" class="cf-chip" class:active={colorFilter === 'uncolored'} on:click={() => (colorFilter = colorFilter === 'uncolored' ? 'all' : 'uncolored')}>
              <span class="cf-dot empty" aria-hidden="true"></span>Chưa có màu <small>{colorStats.uncoloredCount}</small>
            </button>
          {/if}
          {#each colorStats.colors as c (c.key)}
            {@const fv = 'color:' + c.key}
            <button type="button" class="cf-chip" class:active={colorFilter === fv} title={`${c.name} (${c.color}) · ${c.count} sheet`}
              on:click={() => (colorFilter = colorFilter === fv ? 'all' : fv)}>
              <span class="cf-dot" style:background={c.color} aria-hidden="true"></span>{c.name} <small>{c.count}</small>
            </button>
          {/each}
        </div>
      {/if}

      {#if loadError}
        <div class="note error" role="alert">Không tải được danh sách sheet: {loadError} <button type="button" on:click={loadTabs}>Thử lại</button></div>
      {/if}

      <div class="list pick" role="group" aria-label="Danh sách sheet">
        {#each visible as t (t.id)}
          <label class="tab" class:sel={chosen.has(t.id)}>
            <input type="checkbox" checked={chosen.has(t.id)} on:click={e => toggle(e, t)} />
            <i class="dot" style:background={t.color || 'transparent'}></i>
            <span class="name" title={t.name}>{t.name}</span>
            {#if t.id === currentSheetId}<small>đang mở</small>{:else if t.hidden}<small>ẩn</small>{/if}
          </label>
        {:else}
          <div class="none">{loading ? 'Đang tải danh sách sheet…' : query ? 'Không có sheet nào khớp từ khóa.' : colorFilter !== 'all' ? 'Không có sheet nào khớp bộ lọc màu tab hiện tại.' : 'Không có sheet nào có tên bắt đầu bằng số.'}</div>
        {/each}
      </div>
      <div class="bar small">
        <label><input type="checkbox" bind:checked={digitsOnly} /> Chỉ hiện sheet có tên bắt đầu bằng số</label>
        <label><input type="checkbox" bind:checked={skipHidden} /> Bỏ qua sheet ẩn</label>
        <span class="tip">Giữ Shift khi bấm để chọn cả dãy.</span>
      </div>

      <fieldset class="opts" style="grid-template-columns:repeat(auto-fit,minmax(260px,1fr))">
        <legend>Tùy chọn (dùng chung cho Chuẩn hóa &amp; Format nhanh Ctrl+Alt+F)</legend>
        <label><input type="checkbox" bind:checked={removeEmptyRows} on:change={() => (configNotice = '')} /><span>Xóa hàng trống giữa bảng<small>Gồm cả hàng chỉ có số thứ tự mà không có nội dung.</small></span></label>
        <label><input type="checkbox" bind:checked={trimGrid} on:change={() => (configNotice = '')} /><span>Cắt hàng, cột thừa ngoài bảng<small>Phần có dữ liệu luôn được giữ lại.</small></span></label>
        <label><input type="checkbox" bind:checked={hideExtraCols} on:change={() => { if (hideExtraCols) showExtraCols = false; configNotice = ''; }} /><span>Ẩn cột H trở đi<small>Dữ liệu vẫn được giữ.</small></span></label>
        <label><input type="checkbox" bind:checked={showExtraCols} on:change={() => { if (showExtraCols) hideExtraCols = false; configNotice = ''; }} /><span>Hiện lại cột H trở đi<small>Mở các cột đang ẩn. Không tích ô ẩn hay hiện thì giữ nguyên.</small></span></label>
        <label><input type="checkbox" bind:checked={blackText} on:change={() => (configNotice = '')} /><span>Đổi màu chữ thành màu đen<small>Áp dụng cho tiêu đề, số thứ tự và nội dung.</small></span></label>
        <label><input type="checkbox" bind:checked={whiteBackground} on:change={() => (configNotice = '')} /><span>Đổi nền toàn bảng thành trắng<small>Xóa cả màu đỏ đang đánh dấu lỗi.</small></span></label>
        <label><input type="checkbox" bind:checked={clearNotes} on:change={() => (configNotice = '')} /><span>Xóa hết nội dung cột Ghi chú<small>Cột G từ hàng 5, giữ tiêu đề. Hàng chỉ có ghi chú sẽ thành hàng trống.</small></span></label>
        <div class="opts-bar">
          <span class="opts-status" class:dirty={optionsDirty} role="status">
            {#if configNotice}{configNotice}
            {:else if optionsDirty}Có thay đổi chưa lưu cho Ctrl+Alt+F.
            {:else}Đang dùng cấu hình đã lưu cho Format nhanh (Ctrl+Alt+F).{/if}
          </span>
          <div class="opts-actions">
            <button type="button" on:click={resetConfigDefaults} disabled={optionsIsDefault && !optionsDirty}>Mặc định</button>
            <button type="button" class:save-ready={optionsDirty} on:click={() => saveConfig()}>Lưu cấu hình</button>
          </div>
        </div>
      </fieldset>
      <details>
        <summary>Mẫu 01-01 gồm những định dạng nào?</summary>
        <ul>{#each CATALOG_STANDARD as line}<li>{line}</li>{/each}</ul>
      </details>
    {:else}
      {#if busy}
        <div class="run" role="status">
          <div><b>{busy === 'apply' ? 'Đang chuẩn hóa' : 'Đang kiểm tra'} {progress.done}/{progress.total} sheet</b> · còn khoảng {eta}</div>
          <progress value={progress.done} max={progress.total || 1} aria-label="Tiến độ"></progress>
          {#if waitNote}<div class="wait">{waitNote}</div>{/if}
        </div>
      {:else if step === 'review'}
        <p class="lead" role="status">
          {#if okTabs.length}
            Sẽ chuẩn hóa <b>{okTabs.length}/{batch.length}</b> sheet, {colorAction}{#if totals.fixed}, sửa <b>{totals.fixed}</b> ô về chữ{/if}{#if totals.notes}, xóa <b>{totals.notes}</b> ghi chú{/if}{#if totals.removed}, xóa <b>{totals.removed}</b> hàng trống{/if}. Bỏ tích sheet không muốn sửa.
          {:else}
            Chưa có sheet nào sẵn sàng để chuẩn hóa.
          {/if}
        </p>
      {:else}
        <p class="lead" role="status">Đã chuẩn hóa <b>{doneCounts.ok}/{batch.length}</b> sheet{#if doneCounts.ok}, {colorAction}{/if}{#if doneCounts.fixed}, sửa <b>{doneCounts.fixed}</b> ô về chữ{/if}{#if doneCounts.notes}, xóa <b>{doneCounts.notes}</b> ghi chú{/if}{#if doneCounts.removed}, xóa <b>{doneCounts.removed}</b> hàng trống{/if}.{#if !liveSync && doneCounts.ok} Nhấn Ctrl+S / ⌘S để lưu vào tệp Excel.{/if}</p>
      {/if}

      {#if message}<div class="note error" role="alert">{message}</div>{/if}

      <div class="filters" role="group" aria-label="Lọc kết quả">
        {#each FILTERS as [id, label]}
          {#if id === 'all' || counts[id]}
            <button type="button" class:on={filter === id} aria-pressed={filter === id} on:click={() => (filter = id)}>{(step === 'done' && DONE_FILTERS[id]) || label} {counts[id]}</button>
          {/if}
        {/each}
      </div>

      <div class="list" bind:this={listBox}>
        {#each rows as t (t.id)}
          {@const r = results.get(t.id)}
          {@const group = resultGroup(r)}
          {@const running = current === t.id}
          {@const changes = r?.report ? catalogFormatChanges(r.report) : []}
          {@const warnings = r?.report?.warnings || []}
          <div class="row" class:running class:off={step === 'review' && excluded.has(t.id)}>
            {#if step === 'review'}
              <input type="checkbox" aria-label={'Chuẩn hóa sheet ' + t.name} checked={r?.status === 'ok' && !excluded.has(t.id)} disabled={!!busy || r?.status !== 'ok'} on:change={() => toggleExcluded(t.id)} />
            {/if}
            <span class="name" title={t.name}>{t.name}{#if t.hidden}<small>ẩn</small>{/if}</span>
            <span class="what">{r?.report ? catalogFormatBrief(r.report) : r?.message || ''}</span>
            <span class="chip {running ? 'running' : step === 'done' && r?.status === 'ok' ? 'done' : group}">
              {running ? (busy === 'apply' ? 'Đang ghi…' : 'Đang đọc…') : step === 'done' && r?.status === 'ok' ? 'Đã xong' : step === 'done' && group === 'pending' ? 'Chưa chạy' : busy && !r ? 'Đang chờ' : LABELS[group]}
            </span>
            {#if changes.length || warnings.length}
              <button type="button" class="link" aria-expanded={expanded === t.id} on:click={() => (expanded = expanded === t.id ? '' : t.id)}>{expanded === t.id ? 'Thu gọn' : 'Chi tiết'}</button>
            {:else if !busy && !t.hidden && (group === 'skipped' || group === 'error')}
              <button type="button" class="link" title="Đóng hộp thoại và mở sheet này để sửa" on:click={() => openSheet(t)}>Mở sheet</button>
            {:else}<span></span>{/if}
            {#if expanded === t.id && (changes.length || warnings.length)}
              <div class="detail">
                {#if warnings.length}<b>Lưu ý</b><ul class="warnings">{#each warnings as w}<li>{w}</li>{/each}</ul>{/if}
                {#if changes.length}<b>Thay đổi</b><ul>{#each changes as c}<li>{c}</li>{/each}</ul>{/if}
                {#if !busy && !t.hidden && step === 'review'}<button type="button" on:click={() => openSheet(t)}>Mở sheet để xem</button>{/if}
              </div>
            {/if}
          </div>
        {/each}
      </div>

      {#if step === 'review' && !busy}
        {#if counts.skipped}<div class="note">Sheet sai mẫu sẽ không bị sửa. Hàng 4 phải là tiêu đề cột và ô A4 phải là “STT”. Bấm “Mở sheet” để sửa, rồi bấm “Chuẩn hóa” trên thanh công cụ để quay lại đây.</div>{/if}
        {#if okTabs.length && !liveSync}<div class="note">Tệp trên máy chưa đổi cho đến khi bạn nhấn Ctrl+S / ⌘S. Trước khi lưu, một lần Ctrl+Z / ⌘Z sẽ hoàn tác cả lượt chuẩn hóa.</div>
        {:else if okTabs.length}<div class="note warn">Thay đổi được ghi thẳng lên Google Sheet và <b>không hoàn tác được bằng Ctrl+Z</b>, kể cả các thao tác trước đó. Muốn quay lại, dùng Tệp → Nhật ký phiên bản trên Google Sheet.</div>{/if}
      {/if}
    {/if}
  </div>

  <div class="foot">
    {#if busy}
      <span class="grow">Dừng sẽ có hiệu lực sau sheet đang chạy.</span>
      <button type="button" class="stop" on:click={() => (cancelled = true)} disabled={cancelled}>{cancelled ? 'Đang dừng…' : 'Dừng'}</button>
    {:else if step === 'select'}
      <span class="grow" role="status">{target.length ? `Đã chọn ${target.length} sheet · kiểm tra khoảng ${formatDuration(estimateSeconds(target.length, false, !liveSync))}` : 'Chưa chọn sheet nào'}</span>
      <button type="button" on:click={close}>Hủy</button>
      {#if onquickformat}
        <button type="button" on:click={runQuickFromDialog} disabled={!currentTab || loading} title="Lưu cấu hình hiện tại và chuẩn hóa ngay sheet đang mở (Ctrl+Alt+F)">Format nhanh sheet này</button>
      {/if}
      <button type="button" class="main" on:click={startCheck} disabled={!target.length || loading}>Kiểm tra {target.length || ''} sheet</button>
    {:else if step === 'review'}
      <button type="button" on:click={back}>Quay lại</button>
      <span class="grow"></span>
      {#if redo.length}<button type="button" on:click={recheck} disabled={loading}>Kiểm tra {redo.length} sheet còn lại</button>{/if}
      <button type="button" class="main" on:click={() => execute(okTabs, true)} disabled={!okTabs.length || loading}>Chuẩn hóa {okTabs.length || ''} sheet</button>
    {:else}
      <button type="button" on:click={back}>Chọn sheet khác</button>
      <span class="grow"></span>
      {#if redo.length}<button type="button" on:click={recheck}>Kiểm tra lại {redo.length} sheet chưa xong</button>{/if}
      <button type="button" class="main" on:click={close}>Xong</button>
    {/if}
  </div>
</dialog>

<style>
  .color-filter-bar {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 5px;
    margin: 2px 0;
  }
  .cf-label {
    font-size: var(--fs);
    font-weight: 600;
    color: var(--ui-muted, #52667a);
    margin-right: 2px;
  }
  .cf-chip {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    height: 25px;
    padding: 0 9px;
    border: 1px solid var(--ui-border-strong, #cdd4de);
    border-radius: 999px;
    background: var(--ui-surface, #fff);
    color: var(--ui-text, #213444);
    font-size: var(--fs-small);
    cursor: pointer;
    white-space: nowrap;
  }
  .cf-chip:hover {
    background: var(--ui-hover, #e8ecf1);
  }
  .cf-chip small {
    color: var(--ui-muted, #52667a);
    font-variant-numeric: tabular-nums;
  }
  .cf-chip.active {
    background: var(--ui-accent-soft, #e6f4ec);
    border-color: var(--ui-accent, #107c41);
    color: var(--ui-accent-hover, #0d6635);
    font-weight: 600;
  }
  .cf-chip.active small {
    color: var(--ui-accent-hover, #0d6635);
  }
  .cf-dot {
    flex: none;
    width: 9px;
    height: 9px;
    border-radius: 50%;
    border: 1px solid #00000026;
    box-sizing: border-box;
  }
  .cf-dot.empty {
    background: transparent;
    border: 1.5px dashed #8a99a8;
  }
  .opts-bar {
    grid-column: 1 / -1;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    flex-wrap: wrap;
    margin-top: 4px;
    padding-top: 8px;
    border-top: 1px solid var(--ui-border, #e1e5eb);
  }
  .opts-status {
    font-size: var(--fs-small);
    color: var(--ui-muted, #52667a);
  }
  .opts-status.dirty {
    color: var(--ui-warm, #b45309);
    font-weight: 600;
  }
  .opts-actions {
    display: flex;
    align-items: center;
    gap: 6px;
  }
  .opts-actions button {
    height: 26px;
    padding: 0 10px;
    font-size: var(--fs-small);
  }
  .opts-actions button.save-ready {
    border-color: var(--ui-accent, #107c41);
    background: var(--ui-accent-soft, #e6f4ec);
    color: var(--ui-accent-hover, #0d6635);
    font-weight: 600;
  }
</style>
