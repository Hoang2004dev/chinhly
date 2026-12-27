<script>
  import { tick } from 'svelte';
  import '../ui/tool-dialog.css';
  import ColorMenu from '../ColorMenu.svelte';
  import SelectMenu from '../ui/SelectMenu.svelte';
  import { tabsInRange, cleanError } from '../catalog-batch.js';
  import { toggleTab } from '../catalog-format.js';
  import { tabColorKey, tabColorName } from '../tab-color-filter.js';
  import {
    QUICK_TAB_COLORS,
    defaultTargetForSource,
    filterTabsBySource,
    formatBatchTabColorResult,
    planTabColorUpdate,
    sameStoredTabColor,
    summarizeSourceColors,
    targetColorLabel,
  } from '../batch-tab-colors.js';

  export let spreadsheetId = '';
  export let fileName = '';
  export let liveSync = true;
  export let readOnly = false;
  export let disabledReason = '';
  /** () => Promise<Array<{ id, name, color, hidden }>> */
  export let loadTabList = async () => [];
  /** (items, targetColor) => Promise<{ updated, unchanged, kept, skipped }> */
  export let applyColors = async () => ({ updated: [], unchanged: [], kept: [], skipped: [] });

  let dialog, heading;
  let tabs = [], loading = false, busy = false, loadError = '', applyError = '';
  let resultNotes = [], resultKind = 'ok';

  let mode = 'quick'; // 'quick' | 'manual'
  let includeHidden = false;
  let groupByFamily = false;

  // Quick mode state
  let quickSource = 'all';
  let quickExcluded = new Set();
  let quickQuery = '';
  let quickAnchor = '';

  // Manual mode state
  let manualFilter = 'all';
  let manualQuery = '';
  let manualChosen = new Set();
  let manualAnchor = '';
  let fromId = '', toId = '';

  // Shared target color state
  let targetColor = '#000000';
  let showFullPalette = false;

  $: hiddenCount = tabs.filter((t) => t.hidden).length;
  $: scopedTabs = includeHidden ? tabs : tabs.filter((t) => !t.hidden);
  $: summary = summarizeSourceColors(scopedTabs);
  $: if (!summary.hasMultipleShades && groupByFamily) groupByFamily = false;

  // Giữ nguồn đang chọn hợp lệ sau khi tải lại danh sách hoặc đổi tùy chọn.
  $: if (scopedTabs.length > 0 && !isSourceAvailable(quickSource, summary, groupByFamily)) {
    quickSource = pickBestQuickSource(summary, groupByFamily);
    quickExcluded = new Set();
  }

  $: quickMatchedAll = filterTabsBySource(scopedTabs, quickSource);
  $: quickShown = filterTabsBySource(scopedTabs, quickSource, quickQuery);
  $: quickSelectedIds = new Set(
    quickMatchedAll.filter((t) => !quickExcluded.has(t.id)).map((t) => t.id)
  );
  $: allQuickShownSelected =
    quickShown.length > 0 && quickShown.every((t) => !quickExcluded.has(t.id));

  // Manual mode computed lists
  $: if (!isSourceAvailable(manualFilter, summary, false)) manualFilter = 'all';
  $: manualFiltered = filterTabsBySource(scopedTabs, manualFilter);
  $: manualShown = filterTabsBySource(scopedTabs, manualFilter, manualQuery);
  $: manualTabOptions = manualFiltered.map((t) => ({ value: t.id, label: t.name, dot: tabColorKey(t.color) }));
  $: manualRangeTabs = filterTabsBySource(
    tabsInRange(scopedTabs, fromId, toId, { digitsOnly: false, skipHidden: false }),
    manualFilter
  );
  $: allManualShownChosen =
    manualShown.length > 0 && manualShown.every((t) => manualChosen.has(t.id));
  $: manualOutsideCount =
    [...manualChosen].filter((id) => scopedTabs.some((t) => t.id === id)).length -
    manualShown.filter((t) => manualChosen.has(t.id)).length;

  $: activeSelectedIds = mode === 'quick' ? quickSelectedIds : manualChosen;
  $: plan = planTabColorUpdate(scopedTabs, activeSelectedIds, targetColor);
  $: blockedReason = disabledReason || (readOnly ? 'Bảng tính đang ở chế độ chỉ đọc.' : '');

  function isSourceAvailable(src, stats, byFamily) {
    if (src === 'all') return true;
    if (src === 'uncolored') return stats.uncoloredCount > 0;
    if (src === 'colored') return stats.coloredCount > 0;
    if (src.startsWith('color:')) {
      const hex = src.slice(6);
      return !byFamily && stats.exact.some((c) => c.key === hex);
    }
    if (src.startsWith('family:')) {
      const fam = src.slice(7);
      return byFamily && stats.families.some((f) => f.family === fam);
    }
    return false;
  }

  function pickBestQuickSource(stats, byFamily) {
    if (byFamily && stats.families.length) return 'family:' + stats.families[0].family;
    if (!byFamily && stats.exact.length) return 'color:' + stats.exact[0].key;
    if (stats.uncoloredCount > 0) return 'uncolored';
    return 'all';
  }

  function sourceLabel(src, stats) {
    if (src === 'all') return `Tất cả tab (${stats.total})`;
    if (src === 'uncolored') return `Không màu (${stats.uncoloredCount})`;
    if (src === 'colored') return `Mọi tab có màu (${stats.coloredCount})`;
    if (src.startsWith('color:')) {
      const c = stats.exact.find((x) => x.key === src.slice(6));
      return c ? `${c.name} ${c.key} (${c.count})` : src.slice(6);
    }
    if (src.startsWith('family:')) {
      const f = stats.families.find((x) => x.family === src.slice(7));
      return f ? `${f.label} (${f.count})` : src.slice(7);
    }
    return 'Tất cả';
  }

  function sourceDot(src, stats) {
    if (src.startsWith('color:')) return src.slice(6);
    if (src.startsWith('family:')) return stats.families.find((x) => x.family === src.slice(7))?.dot || '';
    return '';
  }

  export async function show(options = {}) {
    if (!dialog?.open) dialog?.showModal();
    if (busy) return;
    mode = options.mode === 'manual' ? 'manual' : 'quick';
    resultNotes = [];
    applyError = '';
    showFullPalette = false;
    quickQuery = '';
    manualQuery = '';
    quickExcluded = new Set();
    manualChosen = new Set();
    fromId = '';
    toId = '';
    groupByFamily = false;

    await loadTabs();
    const initialFilter = options.initialFilter || '';
    if (initialFilter && isSourceAvailable(initialFilter, summary, false)) {
      quickSource = initialFilter;
      manualFilter = initialFilter;
    } else {
      quickSource = pickBestQuickSource(summary, false);
      manualFilter = 'all';
    }
    targetColor = defaultTargetForSource(quickSource);
    await tick();
    heading?.focus();
  }

  async function loadTabs() {
    const id = spreadsheetId;
    loading = true;
    loadError = '';
    try {
      const list = await loadTabList();
      if (id !== spreadsheetId) return;
      tabs = Array.isArray(list) ? list : [];
      const validIds = new Set(tabs.map((t) => t.id));
      quickExcluded = new Set([...quickExcluded].filter((x) => validIds.has(x)));
      manualChosen = new Set([...manualChosen].filter((x) => validIds.has(x)));
    } catch (e) {
      loadError = cleanError(e).message;
    } finally {
      loading = false;
    }
  }

  function selectQuickSource(src) {
    quickSource = src;
    quickExcluded = new Set();
    quickAnchor = '';
    resultNotes = [];
    applyError = '';
    // Nếu màu đích đang trùng đúng màu nguồn vừa chọn thì tự gợi ý màu đích khác.
    if (src.startsWith('color:') && src.slice(6) === targetColor) {
      targetColor = defaultTargetForSource(src);
    } else if (src === 'uncolored' && !targetColor) {
      targetColor = '#000000';
    }
  }

  function toggleGroupByFamily() {
    groupByFamily = !groupByFamily;
    quickSource = pickBestQuickSource(summary, groupByFamily);
    quickExcluded = new Set();
    quickAnchor = '';
  }

  function toggleQuickTab(e, tab) {
    const include = e.currentTarget.checked;
    const nextIncluded = toggleTab(quickSelectedIds, quickShown, tab.id, include, {
      shift: e.shiftKey,
      anchor: quickAnchor,
    });
    quickExcluded = new Set(
      quickMatchedAll.filter((t) => !nextIncluded.has(t.id)).map((t) => t.id)
    );
    quickAnchor = tab.id;
  }

  function toggleAllQuickShown() {
    const next = new Set(quickExcluded);
    for (const t of quickShown) {
      if (allQuickShownSelected) next.add(t.id);
      else next.delete(t.id);
    }
    quickExcluded = next;
  }

  function toggleManualTab(e, tab) {
    manualChosen = toggleTab(manualChosen, manualShown, tab.id, e.currentTarget.checked, {
      shift: e.shiftKey,
      anchor: manualAnchor,
    });
    manualAnchor = tab.id;
  }

  function toggleAllManualShown() {
    const next = new Set(manualChosen);
    for (const t of manualShown) {
      if (allManualShownChosen) next.delete(t.id);
      else next.add(t.id);
    }
    manualChosen = next;
  }

  function applyManualRange(select) {
    if (!manualRangeTabs.length) return;
    const next = new Set(manualChosen);
    for (const t of manualRangeTabs) {
      if (select) next.add(t.id);
      else next.delete(t.id);
    }
    manualChosen = next;
  }

  function refineInManual() {
    manualChosen = new Set(quickSelectedIds);
    manualFilter = quickSource.startsWith('family:') ? 'all' : quickSource;
    manualQuery = '';
    mode = 'manual';
  }

  function pickTargetColor(hex) {
    targetColor = hex ? String(hex).trim().toUpperCase() : '';
    resultNotes = [];
    applyError = '';
  }

  async function apply() {
    if (busy || loading || blockedReason || !plan.items.length) return;
    busy = true;
    applyError = '';
    resultNotes = [];
    const target = plan.targetColor;
    const items = plan.items;
    try {
      const res = await applyColors(items, target);
      resultNotes = formatBatchTabColorResult(res, target, { local: !liveSync });
      resultKind = res?.kept?.length || res?.skipped?.length ? 'warn' : 'ok';
      await loadTabs();
      quickExcluded = new Set();
      if (mode === 'manual') {
        manualChosen = new Set();
      }
    } catch (e) {
      applyError = cleanError(e).message;
    } finally {
      busy = false;
    }
  }

  function close() {
    if (busy) return;
    dialog?.close();
  }
</script>

<dialog bind:this={dialog} class="tool-dialog batch-color-dialog" aria-labelledby="btc-title" on:cancel|preventDefault={close}>
  <div class="head">
    <h2 id="btc-title" tabindex="-1" bind:this={heading}>Đổi màu tab hàng loạt</h2>
    <span class="source-badge" class:live={liveSync}>{liveSync ? 'Google Sheets' : 'Excel cục bộ'}</span>
    {#if fileName}<span class="file-name" title={fileName}>{fileName}</span>{/if}
    <button type="button" class="x" aria-label="Đóng" on:click={close} disabled={busy}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M4 4l8 8M12 4l-8 8" /></svg>
    </button>
  </div>

  <div class="body">
    <div class="mode-bar">
      <div class="mode-switch" role="tablist" aria-label="Chế độ đổi màu tab">
        <button type="button" role="tab" aria-selected={mode === 'quick'} class:on={mode === 'quick'} disabled={busy} on:click={() => (mode = 'quick')}>
          Đổi nhanh theo màu
        </button>
        <button type="button" role="tab" aria-selected={mode === 'manual'} class:on={mode === 'manual'} disabled={busy} on:click={() => (mode = 'manual')}>
          Chọn tab đồng loạt
        </button>
      </div>
      <div class="mode-tools">
        {#if hiddenCount > 0}
          <label class="inline-check">
            <input type="checkbox" bind:checked={includeHidden} disabled={busy} />
            Gồm tab ẩn ({hiddenCount})
          </label>
        {/if}
        <button type="button" on:click={loadTabs} disabled={loading || busy}>{loading ? 'Đang tải…' : 'Tải lại'}</button>
      </div>
    </div>

    {#if blockedReason}
      <div class="note warn" role="alert">{blockedReason}</div>
    {/if}
    {#if loadError}
      <div class="note error" role="alert">Không tải được danh sách tab: {loadError}</div>
    {/if}
    {#if applyError}
      <div class="note error" role="alert">{applyError}</div>
    {/if}
    {#if resultNotes.length}
      <div class="note" class:ok={resultKind === 'ok'} class:warn={resultKind === 'warn'} role="status">
        {#each resultNotes as line}<div>{line}</div>{/each}
      </div>
    {/if}

    {#if mode === 'quick'}
      <div class="section-head">
        <strong>1. Chọn màu hiện tại cần đổi</strong>
        {#if summary.hasMultipleShades}
          <label class="inline-check">
            <input type="checkbox" checked={groupByFamily} on:change={toggleGroupByFamily} disabled={busy} />
            Gộp sắc độ gần giống
          </label>
        {/if}
      </div>

      <div class="filters source-chips" role="group" aria-label="Chọn màu nguồn">
        {#if groupByFamily}
          {#each summary.families as f (f.family)}
            {@const key = 'family:' + f.family}
            <button
              type="button"
              class:on={quickSource === key}
              aria-pressed={quickSource === key}
              title={f.shades.join(', ')}
              disabled={busy}
              on:click={() => selectQuickSource(key)}
            >
              <i class="dot" style:background={f.dot}></i>
              {f.label} <small>{f.count}</small>
            </button>
          {/each}
        {:else}
          {#each summary.exact as c (c.key)}
            {@const key = 'color:' + c.key}
            <button
              type="button"
              class:on={quickSource === key}
              aria-pressed={quickSource === key}
              title={`${c.name} (${c.key}) · ${c.count} tab`}
              disabled={busy}
              on:click={() => selectQuickSource(key)}
            >
              <i class="dot" style:background={c.color}></i>
              {c.name} <small>{c.count}</small>
            </button>
          {/each}
        {/if}
        {#if summary.uncoloredCount > 0}
          <button type="button" class:on={quickSource === 'uncolored'} aria-pressed={quickSource === 'uncolored'} disabled={busy} on:click={() => selectQuickSource('uncolored')}>
            <i class="dot empty"></i>
            Không màu <small>{summary.uncoloredCount}</small>
          </button>
        {/if}
        {#if summary.coloredCount > 0 && summary.exact.length > 1}
          <button type="button" class:on={quickSource === 'colored'} aria-pressed={quickSource === 'colored'} disabled={busy} on:click={() => selectQuickSource('colored')}>
            Mọi tab có màu <small>{summary.coloredCount}</small>
          </button>
        {/if}
        <button type="button" class:on={quickSource === 'all'} aria-pressed={quickSource === 'all'} disabled={busy} on:click={() => selectQuickSource('all')}>
          Tất cả tab <small>{summary.total}</small>
        </button>
      </div>

      <div class="mapping-strip" aria-live="polite">
        <span class="map-pill">
          {#if sourceDot(quickSource, summary)}
            <i class="dot" style:background={sourceDot(quickSource, summary)}></i>
          {:else if quickSource === 'uncolored'}
            <i class="dot empty"></i>
          {/if}
          <span>{sourceLabel(quickSource, summary)}</span>
        </span>
        <svg class="map-arrow" width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M3 8h10M9.5 4.5L13 8l-3.5 3.5" />
        </svg>
        <span class="map-pill target-pill">
          <i class="dot" class:empty={!targetColor} style:background={targetColor || 'transparent'}></i>
          <span>{targetColorLabel(targetColor)}</span>
        </span>
        <span class="map-meta">
          {plan.toChange.length}/{quickMatchedAll.length} tab sẽ đổi
        </span>
        <button type="button" class="link-btn" disabled={busy || !quickMatchedAll.length} on:click={refineInManual}>
          Chọn thêm màu khác…
        </button>
      </div>

      <div class="bar compact-bar">
        <input type="search" bind:value={quickQuery} placeholder="Lọc nhanh tên tab trong nhóm…" aria-label="Tìm tab trong nhóm màu" disabled={busy} />
        <button type="button" on:click={toggleAllQuickShown} disabled={busy || !quickShown.length}>
          {allQuickShownSelected ? 'Bỏ chọn' : 'Chọn'} tất cả ({quickShown.length})
        </button>
      </div>

      <div class="list pick" role="group" aria-label="Các tab sẽ đổi màu">
        {#each quickShown as t (t.id)}
          {@const checked = !quickExcluded.has(t.id)}
          {@const curKey = tabColorKey(t.color)}
          <label class="tab" class:sel={checked} title={`${t.name}${curKey ? ' · ' + tabColorName(curKey) + ' ' + curKey : ' · Không màu'}`}>
            <input type="checkbox" {checked} disabled={busy} on:click={(e) => toggleQuickTab(e, t)} />
            <i class="dot" class:empty={!curKey} style:background={curKey || 'transparent'}></i>
            {#if checked && !sameStoredTabColor(t.color, targetColor)}
              <span class="mini-arrow" aria-hidden="true">›</span>
              <i class="dot" class:empty={!targetColor} style:background={targetColor || 'transparent'}></i>
            {/if}
            <span class="name">{t.name}{#if t.hidden}<small>(ẩn)</small>{/if}</span>
          </label>
        {:else}
          <div class="none">{loading ? 'Đang tải danh sách tab…' : 'Không có tab nào khớp bộ lọc.'}</div>
        {/each}
      </div>
    {:else}
      <div class="filters" role="group" aria-label="Lọc danh sách tab theo màu">
        <button type="button" class:on={manualFilter === 'all'} aria-pressed={manualFilter === 'all'} on:click={() => (manualFilter = 'all')}>
          Tất cả <small>{summary.total}</small>
        </button>
        {#if summary.uncoloredCount > 0}
          <button type="button" class:on={manualFilter === 'uncolored'} aria-pressed={manualFilter === 'uncolored'} on:click={() => (manualFilter = 'uncolored')}>
            <i class="dot empty"></i>Không màu <small>{summary.uncoloredCount}</small>
          </button>
        {/if}
        {#if summary.coloredCount > 0}
          <button type="button" class:on={manualFilter === 'colored'} aria-pressed={manualFilter === 'colored'} on:click={() => (manualFilter = 'colored')}>
            Có màu <small>{summary.coloredCount}</small>
          </button>
        {/if}
        {#each summary.exact as c (c.key)}
          {@const key = 'color:' + c.key}
          <button type="button" class:on={manualFilter === key} aria-pressed={manualFilter === key} title={`${c.name} (${c.key})`} on:click={() => (manualFilter = manualFilter === key ? 'all' : key)}>
            <i class="dot" style:background={c.color}></i>{c.name} <small>{c.count}</small>
          </button>
        {/each}
      </div>

      <div class="bar">
        <input type="search" bind:value={manualQuery} placeholder="Tìm tên tab…" aria-label="Tìm tên tab" disabled={busy} />
        <button type="button" on:click={toggleAllManualShown} disabled={busy || !manualShown.length}>
          {allManualShownChosen ? 'Bỏ chọn' : 'Chọn'} đang hiện ({manualShown.length})
        </button>
        {#if manualOutsideCount > 0}
          <button type="button" on:click={() => (manualChosen = new Set())} disabled={busy}>
            Bỏ chọn hết ({manualChosen.size})
          </button>
        {/if}
      </div>

      {#if manualTabOptions.length > 1}
        <div class="bar range">
          <label>
            <span>Từ tab</span>
            <SelectMenu bind:value={fromId} options={manualTabOptions} placeholder="Chọn tab đầu" size="sm" width="160px" ariaLabel="Tab bắt đầu khoảng chọn" disabled={busy} />
          </label>
          <label>
            <span>đến</span>
            <SelectMenu bind:value={toId} options={manualTabOptions} placeholder="Chọn tab cuối" size="sm" width="160px" ariaLabel="Tab kết thúc khoảng chọn" disabled={busy} />
          </label>
          <button type="button" disabled={busy || !manualRangeTabs.length} on:click={() => applyManualRange(true)}>
            Chọn khoảng ({manualRangeTabs.length})
          </button>
          {#if manualRangeTabs.length > 0 && manualRangeTabs.some((t) => manualChosen.has(t.id))}
            <button type="button" disabled={busy} on:click={() => applyManualRange(false)}>Bỏ khoảng</button>
          {/if}
          <span class="tip">Giữ Shift để chọn nhanh cả dãy</span>
        </div>
      {/if}

      <div class="list pick" role="group" aria-label="Danh sách tab để chọn đổi màu">
        {#each manualShown as t (t.id)}
          {@const checked = manualChosen.has(t.id)}
          {@const curKey = tabColorKey(t.color)}
          <label class="tab" class:sel={checked} title={`${t.name}${curKey ? ' · ' + tabColorName(curKey) + ' ' + curKey : ' · Không màu'}`}>
            <input type="checkbox" {checked} disabled={busy} on:click={(e) => toggleManualTab(e, t)} />
            <i class="dot" class:empty={!curKey} style:background={curKey || 'transparent'}></i>
            <span class="name">{t.name}{#if t.hidden}<small>(ẩn)</small>{/if}</span>
          </label>
        {:else}
          <div class="none">{loading ? 'Đang tải danh sách tab…' : 'Không tìm thấy tab phù hợp.'}</div>
        {/each}
      </div>
    {/if}

    <section class="target-panel" aria-label="Chọn màu tab mới">
      <div class="target-head">
        <strong>{mode === 'quick' ? '2. Chọn màu mới' : 'Màu mới áp dụng'}</strong>
        <span class="target-current">
          <i class="dot" class:empty={!targetColor} style:background={targetColor || 'transparent'}></i>
          {targetColorLabel(targetColor)}
        </span>
        <div class="target-extras">
          <label class="custom-color">
            <span>Màu khác</span>
            <input
              type="color"
              value={targetColor || '#00B050'}
              disabled={busy}
              aria-label="Chọn mã màu tùy chọn"
              on:input={(e) => pickTargetColor(e.currentTarget.value)}
            />
          </label>
          <button type="button" class="palette-toggle" aria-expanded={showFullPalette} disabled={busy} on:click={() => (showFullPalette = !showFullPalette)}>
            {showFullPalette ? 'Ẩn bảng màu' : 'Bảng màu…'}
          </button>
        </div>
      </div>

      <div class="quick-swatches" role="group" aria-label="Các màu nhanh">
        {#each QUICK_TAB_COLORS as preset (preset.hex || 'clear')}
          <button
            type="button"
            class="preset-btn"
            class:active={targetColor === preset.hex}
            aria-pressed={targetColor === preset.hex}
            disabled={busy}
            on:click={() => pickTargetColor(preset.hex)}
          >
            <i class="dot" class:empty={!preset.hex} style:background={preset.hex || 'transparent'}></i>
            <span>{preset.label}</span>
          </button>
        {/each}
      </div>

      {#if showFullPalette}
        <div class="palette-wrap">
          <ColorMenu
            embedded
            showReset={false}
            activeColor={targetColor}
            disabled={busy}
            ariaLabel="Bảng màu tab đầy đủ"
            onpick={(hex) => pickTargetColor(hex)}
          />
        </div>
      {/if}
    </section>
  </div>

  <div class="foot">
    <span class="grow">
      {#if busy}
        Đang đổi màu {plan.toChange.length} tab{liveSync ? ' trên Google Sheets' : ''}…
      {:else if !plan.selected.length}
        Chưa chọn tab nào.
      {:else if !plan.toChange.length}
        Cả {plan.selected.length} tab đã chọn đều đang ở đúng màu này.
      {:else}
        <strong>{plan.toChange.length}</strong> tab sẽ đổi màu{#if plan.alreadyTarget.length} ({plan.alreadyTarget.length} tab đã trùng màu, giữ nguyên){/if}.
      {/if}
    </span>
    <button type="button" on:click={close} disabled={busy}>Đóng</button>
    <button
      type="button"
      class="main"
      disabled={busy || loading || !!blockedReason || !plan.toChange.length}
      on:click={apply}
    >
      {busy ? 'Đang áp dụng…' : targetColor ? `Đổi màu (${plan.toChange.length} tab)` : `Bỏ màu (${plan.toChange.length} tab)`}
    </button>
  </div>
</dialog>

<style>
  .batch-color-dialog { width: min(820px, 95vw); height: min(740px, 92vh); }
  .source-badge {
    padding: 2px 8px;
    border-radius: 99px;
    font-size: var(--fs-small);
    font-weight: 600;
    background: var(--ui-hover);
    color: var(--ui-muted);
    white-space: nowrap;
  }
  .source-badge.live { background: var(--ui-success-soft); color: var(--ui-success); }
  .file-name {
    min-width: 0;
    margin-right: auto;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    font-size: var(--fs);
    color: var(--ui-muted);
  }
  .head .x { margin-left: auto; }
  .file-name + .x { margin-left: 0; }

  .mode-bar {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }
  .mode-switch {
    display: inline-flex;
    padding: 2px;
    gap: 2px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 7px;
    background: var(--ui-ribbon);
  }
  .mode-switch button {
    min-height: 28px;
    padding: 0 12px;
    border: 1px solid transparent;
    border-radius: 5px;
    background: transparent;
    color: var(--ui-muted);
    font-weight: 500;
  }
  .mode-switch button.on {
    background: var(--ui-surface);
    border-color: var(--ui-border-strong);
    color: var(--ui-text);
    font-weight: 600;
  }
  .mode-tools { display: flex; align-items: center; gap: 10px; }
  .inline-check {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    font-size: var(--fs);
    color: var(--ui-muted);
    cursor: pointer;
    user-select: none;
  }
  .inline-check input { margin: 0; accent-color: var(--ui-accent); }

  .section-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }
  .section-head strong { font-size: var(--fs); color: var(--ui-text); }

  .filters button { display: inline-flex; align-items: center; gap: 5px; }
  .dot.empty {
    background: transparent !important;
    box-shadow: none;
    border: 1.5px dashed var(--ui-muted);
    box-sizing: border-box;
  }
  .mini-arrow { color: var(--ui-muted); font-size: var(--fs-small); line-height: 1; flex: none; }

  .mapping-strip {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 8px;
    padding: 7px 10px;
    border: 1px solid var(--ui-border);
    border-radius: 8px;
    background: var(--ui-ribbon);
    font-size: var(--fs);
  }
  .map-pill {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 2px 9px;
    border-radius: 99px;
    background: var(--ui-surface);
    border: 1px solid var(--ui-border-strong);
    font-weight: 600;
  }
  .map-arrow { color: var(--ui-accent); flex: none; }
  .map-meta { color: var(--ui-muted); font-variant-numeric: tabular-nums; }
  .link-btn {
    margin-left: auto;
    border: 0;
    background: transparent;
    color: var(--ui-accent);
    padding: 2px 4px;
    font-weight: 600;
  }
  .link-btn:hover:enabled { text-decoration: underline; background: transparent; border: 0; }

  .compact-bar { gap: 6px; }
  .note.ok { background: var(--ui-success-soft); color: var(--ui-success); font-weight: 500; }

  .target-panel {
    display: flex;
    flex-direction: column;
    gap: 8px;
    padding: 10px 12px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 8px;
    background: var(--ui-ribbon);
  }
  .target-head {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 8px;
  }
  .target-current {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 2px 8px;
    border-radius: 99px;
    background: var(--ui-surface);
    border: 1px solid var(--ui-border);
    font-size: var(--fs-small);
    font-weight: 600;
  }
  .target-extras {
    margin-left: auto;
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .custom-color {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-size: var(--fs-small);
    color: var(--ui-muted);
    cursor: pointer;
  }
  .custom-color input[type='color'] {
    width: 30px;
    height: 24px;
    padding: 1px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 4px;
    background: var(--ui-surface);
    cursor: pointer;
  }
  .palette-toggle { min-height: 26px; padding: 0 10px; font-size: var(--fs-small); }

  .quick-swatches {
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
  }
  .preset-btn {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    min-height: 28px;
    padding: 3px 10px;
    border-radius: 6px;
    background: var(--ui-surface);
    font-size: var(--fs);
  }
  .preset-btn.active {
    background: var(--ui-accent-soft);
    border-color: var(--ui-accent);
    color: var(--ui-accent-hover);
    font-weight: 600;
  }

  .palette-wrap {
    padding: 8px;
    border-radius: 6px;
    background: var(--ui-surface);
    border: 1px solid var(--ui-border);
    max-width: 280px;
  }
</style>
