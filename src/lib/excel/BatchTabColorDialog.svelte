<script>
  import { tick } from 'svelte';
  import ColorMenu from '../ColorMenu.svelte';
  import { isCatalogCodeTab } from '../catalog-format-plan.js';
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

  export let open = false;
  export let fileName = '';
  export let liveSync = false;
  export let readOnly = false;
  export let disabledReason = '';
  export let sheets = [];
  export let onapply = async () => ({ updatedIds: [], unchangedIds: [] });
  export let onclose = () => {};

  let dialog;
  let tabs = [];
  let busy = false;
  let error = '';
  let resultNotes = [];
  let resultKind = 'ok';

  let mode = 'quick';
  let includeHidden = false;
  let groupByFamily = false;
  let codeOnly = false;

  let quickSource = 'all';
  let quickExcluded = new Set();
  let quickQuery = '';

  let manualFilter = 'all';
  let manualQuery = '';
  let manualChosen = new Set();
  let fromId = '';
  let toId = '';

  let targetColor = '#000000';
  let showFullPalette = false;

  $: if (dialog) {
    if (open && !dialog.open) {
      tabs = (sheets || []).map((s) => ({
        id: s.id,
        name: s.name,
        color: s.color || '',
        hidden: s.visible === false,
      }));
      error = '';
      resultNotes = [];
      showFullPalette = false;
      const stats = summarizeSourceColors(tabs);
      quickSource = pickBestQuickSource(stats, false);
      quickExcluded = new Set();
      targetColor = defaultTargetForSource(quickSource);
      if (!manualChosen.size && tabs.length) {
        manualChosen = new Set();
      }
      fromId = tabs[0]?.id || '';
      toId = tabs.at(-1)?.id || '';
      dialog.showModal();
    } else if (!open && dialog.open) {
      dialog.close();
    }
  }

  $: scopedTabs = tabs.filter(
    (t) => (includeHidden || !t.hidden) && (!codeOnly || isCatalogCodeTab(t.name))
  );
  $: summary = summarizeSourceColors(scopedTabs);
  $: if (!summary.hasMultipleShades && groupByFamily) groupByFamily = false;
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

  $: if (!isSourceAvailable(manualFilter, summary, false)) manualFilter = 'all';
  $: manualFiltered = filterTabsBySource(scopedTabs, manualFilter);
  $: manualShown = filterTabsBySource(scopedTabs, manualFilter, manualQuery);
  $: allManualShownChosen =
    manualShown.length > 0 && manualShown.every((t) => manualChosen.has(t.id));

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

  function selectQuickSource(src) {
    quickSource = src;
    quickExcluded = new Set();
    resultNotes = [];
    error = '';
    const suggested = defaultTargetForSource(src);
    if (sameStoredTabColor(targetColor, '')) {
      targetColor = suggested;
    } else if (src.startsWith('color:') && sameStoredTabColor(targetColor, src.slice(6))) {
      targetColor = suggested;
    }
  }

  function toggleQuickTab(id, checked) {
    const next = new Set(quickExcluded);
    if (checked) next.delete(id);
    else next.add(id);
    quickExcluded = next;
  }

  function setAllQuickShown(checked) {
    const next = new Set(quickExcluded);
    for (const t of quickShown) {
      if (checked) next.delete(t.id);
      else next.add(t.id);
    }
    quickExcluded = next;
  }

  function toggleManualTab(id, checked) {
    const next = new Set(manualChosen);
    if (checked) next.add(id);
    else next.delete(id);
    manualChosen = next;
  }

  function setAllManualShown(checked) {
    const next = new Set(manualChosen);
    for (const t of manualShown) {
      if (checked) next.add(t.id);
      else next.delete(t.id);
    }
    manualChosen = next;
  }

  function chooseRange() {
    const a = scopedTabs.findIndex((t) => t.id === fromId);
    const b = scopedTabs.findIndex((t) => t.id === toId);
    if (a < 0 || b < 0) return;
    const next = new Set(manualChosen);
    for (const t of scopedTabs.slice(Math.min(a, b), Math.max(a, b) + 1)) {
      if (filterTabsBySource([t], manualFilter).length) next.add(t.id);
    }
    manualChosen = next;
  }

  async function apply() {
    if (busy || blockedReason || !plan.toChange.length) return;
    busy = true;
    error = '';
    resultNotes = [];
    try {
      const targetIds = plan.toChange.map((t) => t.id);
      const res = await onapply(targetIds, plan.targetColor);
      const updatedSet = new Set(res?.updatedIds || []);
      tabs = tabs.map((t) => (updatedSet.has(t.id) ? { ...t, color: plan.targetColor } : t));
      resultNotes = formatBatchTabColorResult(res, plan.targetColor, { local: !liveSync });
      resultKind = 'ok';
      await tick();
    } catch (err) {
      error = String(err?.message || err);
      resultKind = 'err';
    } finally {
      busy = false;
    }
  }
</script>

<dialog
  bind:this={dialog}
  class="batch-color-dialog tool-dialog"
  aria-labelledby="batch-color-title"
  on:cancel={(e) => {
    e.preventDefault();
    if (!busy) onclose();
  }}
>
  <header class="dlg-head">
    <div>
      <h2 id="batch-color-title">Đổi màu tab hàng loạt</h2>
      <p class="dlg-sub">{fileName || 'Bảng tính'} · {scopedTabs.length} tab trong phạm vi</p>
    </div>
    <button type="button" class="close-x" disabled={busy} aria-label="Đóng" on:click={onclose}>✕</button>
  </header>

  <div class="top-controls">
    <div class="mode-tabs" role="tablist" aria-label="Chế độ chọn tab">
      <button type="button" role="tab" aria-selected={mode === 'quick'} class:active={mode === 'quick'} disabled={busy} on:click={() => (mode = 'quick')}>
        Đổi nhanh theo màu nguồn
      </button>
      <button type="button" role="tab" aria-selected={mode === 'manual'} class:active={mode === 'manual'} disabled={busy} on:click={() => (mode = 'manual')}>
        Chọn thủ công &amp; theo khoảng
      </button>
    </div>
    <div class="scope-flags">
      <label class="chk"><input type="checkbox" bind:checked={codeOnly} disabled={busy} /> Chỉ tab có mã</label>
      {#if summary.hasMultipleShades && mode === 'quick'}
        <label class="chk"><input type="checkbox" bind:checked={groupByFamily} disabled={busy} /> Gộp theo nhóm màu</label>
      {/if}
    </div>
  </div>

  {#if mode === 'quick'}
    <section class="panel" aria-label="Chọn màu nguồn">
      <div class="section-label">1. Chọn các tab đang có màu:</div>
      <div class="source-chips">
        <button type="button" class="chip" class:active={quickSource === 'all'} disabled={busy} on:click={() => selectQuickSource('all')}>
          Tất cả ({summary.total})
        </button>
        {#if summary.uncoloredCount > 0}
          <button type="button" class="chip" class:active={quickSource === 'uncolored'} disabled={busy} on:click={() => selectQuickSource('uncolored')}>
            <span class="dot empty"></span> Không màu ({summary.uncoloredCount})
          </button>
        {/if}
        {#if summary.coloredCount > 0}
          <button type="button" class="chip" class:active={quickSource === 'colored'} disabled={busy} on:click={() => selectQuickSource('colored')}>
            Tất cả tab có màu ({summary.coloredCount})
          </button>
        {/if}
        {#if groupByFamily}
          {#each summary.families as f (f.family)}
            <button type="button" class="chip" class:active={quickSource === 'family:' + f.family} disabled={busy} on:click={() => selectQuickSource('family:' + f.family)}>
              <span class="dot" style:background={f.dot}></span> {f.label} ({f.count})
            </button>
          {/each}
        {:else}
          {#each summary.exact as c (c.key)}
            <button type="button" class="chip" class:active={quickSource === 'color:' + c.key} disabled={busy} on:click={() => selectQuickSource('color:' + c.key)}>
              <span class="dot" style:background={c.color}></span> {c.name} ({c.count})
            </button>
          {/each}
        {/if}
      </div>

      <div class="list-bar">
        <input class="search" type="search" bind:value={quickQuery} placeholder="Lọc nhanh tên tab…" aria-label="Lọc tab" disabled={busy} />
        <button type="button" disabled={busy || !quickShown.length} on:click={() => setAllQuickShown(!allQuickShownSelected)}>
          {allQuickShownSelected ? 'Bỏ chọn đang hiện' : 'Chọn tất cả đang hiện'}
        </button>
        <span class="count-info">Đang chọn {quickSelectedIds.size}/{quickMatchedAll.length} tab</span>
      </div>

      <div class="tab-grid">
        {#each quickShown as t (t.id)}
          <label class="tab-pill">
            <input type="checkbox" checked={!quickExcluded.has(t.id)} disabled={busy} on:change={(e) => toggleQuickTab(t.id, e.currentTarget.checked)} />
            <span class="dot" class:empty={!tabColorKey(t.color)} style:background={tabColorKey(t.color) || 'transparent'}></span>
            <span class="name" title={t.name}>{t.name}</span>
          </label>
        {:else}
          <p class="empty-msg">Không có tab nào khớp bộ lọc.</p>
        {/each}
      </div>
    </section>
  {:else}
    <section class="panel" aria-label="Chọn tab thủ công">
      <div class="range-bar">
        <label>Từ <select bind:value={fromId} disabled={busy}>{#each scopedTabs as t}<option value={t.id}>{t.name}</option>{/each}</select></label>
        <label>đến <select bind:value={toId} disabled={busy}>{#each scopedTabs as t}<option value={t.id}>{t.name}</option>{/each}</select></label>
        <button type="button" disabled={busy || !scopedTabs.length} on:click={chooseRange}>Chọn khoảng</button>
        <select aria-label="Lọc theo màu hiện tại" bind:value={manualFilter} disabled={busy}>
          <option value="all">Tất cả màu ({summary.total})</option>
          <option value="uncolored">Không màu ({summary.uncoloredCount})</option>
          <option value="colored">Có màu ({summary.coloredCount})</option>
          {#each summary.exact as c}<option value={'color:' + c.key}>{c.name} ({c.count})</option>{/each}
        </select>
      </div>
      <div class="list-bar">
        <input class="search" type="search" bind:value={manualQuery} placeholder="Tìm tên tab…" aria-label="Tìm tab thủ công" disabled={busy} />
        <button type="button" disabled={busy || !manualShown.length} on:click={() => setAllManualShown(!allManualShownChosen)}>
          {allManualShownChosen ? 'Bỏ chọn kết quả' : 'Chọn kết quả'}
        </button>
        <button type="button" disabled={busy || !manualChosen.size} on:click={() => (manualChosen = new Set())}>Bỏ chọn hết</button>
        <span class="count-info">Đã chọn {manualChosen.size} tab</span>
      </div>
      <div class="tab-grid">
        {#each manualShown as t (t.id)}
          <label class="tab-pill">
            <input type="checkbox" checked={manualChosen.has(t.id)} disabled={busy} on:change={(e) => toggleManualTab(t.id, e.currentTarget.checked)} />
            <span class="dot" class:empty={!tabColorKey(t.color)} style:background={tabColorKey(t.color) || 'transparent'}></span>
            <span class="name" title={t.name}>{t.name}</span>
          </label>
        {:else}
          <p class="empty-msg">Không có tab nào khớp bộ lọc.</p>
        {/each}
      </div>
    </section>
  {/if}

  <section class="panel target-panel" aria-label="Chọn màu đích">
    <div class="section-label">
      2. Đổi sang màu: <strong>{targetColorLabel(targetColor)}</strong>
      <div class="palette-wrap">
        <button type="button" class="mini" disabled={busy} on:click={() => (showFullPalette = !showFullPalette)}>
          {showFullPalette ? 'Ẩn bảng màu' : 'Màu khác…'}
        </button>
        {#if showFullPalette}
          <div class="palette-pop">
            <ColorMenu
              activeColor={targetColor}
              alignRight={true}
              ariaLabel="Chọn màu tab tùy chỉnh"
              resetLabel="Bỏ màu (Không màu)"
              resetColor=""
              onpick={(hex) => {
                targetColor = hex || '';
                showFullPalette = false;
              }}
            />
          </div>
        {/if}
      </div>
    </div>
    <div class="quick-colors">
      {#each QUICK_TAB_COLORS as item (item.hex)}
        {@const active = sameStoredTabColor(targetColor, item.hex)}
        <button type="button" class="target-chip" class:active disabled={busy} on:click={() => (targetColor = item.hex)}>
          <span class="dot" class:empty={!item.hex} style:background={item.hex || 'transparent'}></span>
          <span>{item.label}</span>
        </button>
      {/each}
    </div>
  </section>

  <div class="summary-strip" role="status">
    {#if blockedReason}
      <span class="warn">{blockedReason}</span>
    {:else if !plan.selected.length}
      <span>Chưa chọn tab nào.</span>
    {:else if !plan.toChange.length}
      <span>Cả {plan.selected.length} tab đã ở sẵn màu {targetColorLabel(plan.targetColor)}.</span>
    {:else}
      <span>
        Sẽ cập nhật <strong>{plan.toChange.length}</strong> tab → <strong>{targetColorLabel(plan.targetColor)}</strong>
        {#if plan.alreadyTarget.length} ({plan.alreadyTarget.length} tab đã đúng màu được giữ nguyên){/if}.
      </span>
    {/if}
  </div>

  {#if error}<p class="alert err" role="alert">{error}</p>{/if}
  {#if resultNotes.length}
    <div class="alert ok" role="status">
      {#each resultNotes as line}<div>{line}</div>{/each}
    </div>
  {/if}

  <footer class="dlg-foot">
    <button type="button" disabled={busy} on:click={onclose}>Đóng</button>
    <button type="button" class="primary" disabled={busy || !!blockedReason || !plan.toChange.length} on:click={apply}>
      {busy ? 'Đang đổi màu…' : `Áp dụng (${plan.toChange.length} tab)`}
    </button>
  </footer>
</dialog>

<style>
  .batch-color-dialog {
    width: min(760px, 95vw);
    max-height: 90vh;
    padding: 16px 18px;
    border-radius: 10px;
    border: 1px solid var(--ui-border-strong, #b8c7d5);
    background: var(--ui-surface, #fff);
    color: var(--ui-text, #1e293b);
    overflow: auto;
    font: 13px/1.4 "Segoe UI", system-ui, sans-serif;
  }
  .dlg-head { display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; margin-bottom: 10px; }
  .dlg-head h2 { margin: 0; font-size: 17px; }
  .dlg-sub { margin: 2px 0 0; font-size: 12px; color: var(--ui-muted, #64748b); }
  .close-x { min-width: 28px; height: 28px; padding: 0; border-color: transparent; background: transparent; }
  .top-controls { display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; margin-bottom: 10px; }
  .mode-tabs { display: inline-flex; gap: 4px; background: var(--ui-ribbon, #f1f5f9); padding: 3px; border-radius: 7px; border: 1px solid var(--ui-border, #dce4ee); }
  .mode-tabs button { border: 0; background: transparent; border-radius: 5px; height: 26px; padding: 0 10px; font-weight: 600; color: var(--ui-muted, #475569); }
  .mode-tabs button.active { background: var(--ui-surface, #fff); color: var(--ui-accent, #0b5ed7); box-shadow: 0 1px 2px rgba(0, 0, 0, .08); }
  .scope-flags { display: flex; gap: 12px; align-items: center; flex-wrap: wrap; font-size: 12px; }
  .chk { display: inline-flex; align-items: center; gap: 5px; cursor: pointer; }
  .panel { border: 1px solid var(--ui-border, #dce4ee); border-radius: 8px; padding: 10px 12px; margin-bottom: 10px; background: var(--ui-ribbon, #f8fafc); }
  .section-label { display: flex; align-items: center; justify-content: space-between; gap: 8px; font-weight: 600; font-size: 12.5px; margin-bottom: 8px; }
  .source-chips, .quick-colors { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 8px; }
  .chip, .target-chip { display: inline-flex; align-items: center; gap: 6px; height: 27px; padding: 0 10px; border-radius: 999px; font-size: 12px; background: var(--ui-surface, #fff); border: 1px solid var(--ui-border-strong, #cbd5e1); }
  .chip.active, .target-chip.active { background: var(--ui-accent-soft, #e6f1fe); border-color: var(--ui-accent, #0b5ed7); color: var(--ui-accent, #0b5ed7); font-weight: 600; }
  .dot { width: 10px; height: 10px; border-radius: 3px; border: 1px solid rgba(0, 0, 0, .25); flex: none; }
  .dot.empty { background: repeating-linear-gradient(-45deg, transparent, transparent 2px, #cbd5e1 2px, #cbd5e1 3px) !important; }
  .list-bar, .range-bar { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; margin-bottom: 8px; }
  .range-bar label { display: inline-flex; align-items: center; gap: 5px; font-size: 12px; }
  .range-bar select { max-width: 150px; height: 27px; }
  .search { flex: 1; min-width: 160px; height: 27px; padding: 0 8px; }
  .count-info { margin-left: auto; font-size: 12px; color: var(--ui-muted, #64748b); font-weight: 600; }
  .tab-grid { max-height: 185px; overflow: auto; display: grid; grid-template-columns: repeat(auto-fill, minmax(140px, 1fr)); gap: 5px; padding: 6px; border: 1px solid var(--ui-border, #dce4ee); border-radius: 6px; background: var(--ui-surface, #fff); }
  .tab-pill { display: flex; align-items: center; gap: 5px; padding: 4px 6px; border-radius: 5px; border: 1px solid var(--ui-border, #e2e8f0); font-size: 12px; cursor: pointer; min-width: 0; }
  .tab-pill .name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .empty-msg { grid-column: 1 / -1; margin: 8px; text-align: center; color: var(--ui-muted, #64748b); }
  .palette-wrap { position: relative; }
  .palette-pop { position: relative; z-index: 30; }
  .mini { height: 24px; padding: 0 8px; font-size: 11.5px; }
  .summary-strip { padding: 7px 10px; border-radius: 6px; background: var(--ui-accent-soft, #eff6ff); border: 1px solid var(--ui-accent-line, #bfdbfe); font-size: 12.5px; margin-bottom: 8px; }
  .summary-strip .warn { color: var(--ui-danger, #b42318); font-weight: 600; }
  .alert { padding: 8px 10px; border-radius: 6px; font-size: 12.5px; margin: 8px 0 0; }
  .alert.err { background: var(--ui-danger-soft, #fef2f2); color: var(--ui-danger, #b42318); border: 1px solid #fecaca; }
  .alert.ok { background: var(--ui-success-soft, #ecfdf3); color: var(--ui-success, #166534); border: 1px solid #abefc6; }
  .dlg-foot { display: flex; justify-content: flex-end; gap: 8px; margin-top: 12px; }
</style>
