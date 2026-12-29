<script>
  import { tick } from 'svelte';
  import {
    stripPdfExt,
    formatPdfSize,
    formatPdfProgress,
    indexPdfEntries,
    stepPdfEntry
  } from './pdf-folder.js';

  export let folderName = '';
  export let entries = [];
  export let activeId = '';
  export let loadingId = '';
  export let disabled = false;
  export let autoMatchSheet = true;
  export let hasExcel = false;
  export let sheets = [];
  export let isLiveSheet = false;
  export let onopenfolder = () => {};
  export let onrefresh = () => {};
  export let onselect = () => {};
  export let ontoggleautomatch = () => {};
  export let ontoggledone = () => {};

  let strip;
  let lastReveal = '';
  let finder;
  let searchInput;
  let query = '';
  let statusFilter = 'all';
  let pickedIndex = 0;

  $: activeIndex = entries.findIndex((e) => e.id === activeId);
  $: activeEntry = activeIndex >= 0 ? entries[activeIndex] : null;
  $: index = indexPdfEntries(entries, sheets);
  $: activeStatus = index.statuses.get(activeEntry);
  $: doneCount = index.doneCount;
  $: filtered = index.filter(query, statusFilter);
  $: if (pickedIndex >= filtered.length) pickedIndex = Math.max(0, filtered.length - 1);
  $: reveal(activeId, entries);

  async function reveal(id, list) {
    await tick();
    if (id !== activeId || list !== entries || !strip || !id) return;
    const signature = `${id}:${list.length}`;
    if (signature === lastReveal) return;
    lastReveal = signature;
    const tab = strip.querySelector('[aria-selected="true"]');
    if (!tab) return;
    const left = tab.offsetLeft;
    const right = left + tab.offsetWidth;
    if (left < strip.scrollLeft) strip.scrollLeft = left;
    else if (right > strip.scrollLeft + strip.clientWidth) strip.scrollLeft = right - strip.clientWidth;
  }

  function wheel(node) {
    const handle = (e) => {
      if (e.ctrlKey || e.metaKey || e.altKey || node.scrollWidth <= node.clientWidth) return;
      const amount = Math.abs(e.deltaX) > Math.abs(e.deltaY) ? e.deltaX : e.deltaY;
      if (!amount) return;
      e.preventDefault();
      e.stopPropagation();
      node.scrollLeft += amount * (e.deltaMode === 1 ? 24 : e.deltaMode === 2 ? node.clientWidth : 1);
    };
    node.addEventListener('wheel', handle, { passive: false });
    return { destroy: () => node.removeEventListener('wheel', handle) };
  }

  function step(delta) {
    if (disabled) return;
    const target = stepPdfEntry(entries, activeId, delta);
    if (target) onselect(target);
  }

  function navigateTabs(e) {
    if (disabled || e.isComposing || e.ctrlKey || e.metaKey || e.altKey || e.shiftKey) return;
    const tabs = [...strip.querySelectorAll('[role="tab"]')];
    const index = tabs.indexOf(e.target);
    if (index < 0) return;
    const next = {
      ArrowLeft: Math.max(0, index - 1),
      ArrowRight: Math.min(tabs.length - 1, index + 1),
      Home: 0,
      End: tabs.length - 1
    }[e.key];
    if (next === undefined) return;
    e.preventDefault();
    e.stopPropagation();
    tabs[next]?.focus({ preventScroll: true });
    tabs[next]?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }

  export async function openFinder(initialQuery = '') {
    if (!entries.length || disabled) return;
    query = typeof initialQuery === 'string' ? initialQuery : '';
    statusFilter = 'all';
    pickedIndex = query ? 0 : Math.max(0, activeIndex);
    if (finder && !finder.open) finder.showModal();
    await tick();
    searchInput?.focus();
    searchInput?.select?.();
  }

  function closeFinder() {
    if (finder?.open) finder.close();
  }

  function pickFromFinder(entry) {
    closeFinder();
    if (entry) onselect(entry);
  }

  function finderKey(e) {
    if (e.key === 'Escape') {
      e.preventDefault();
      closeFinder();
      return;
    }
    if (!filtered.length) return;
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      pickedIndex = (pickedIndex + 1) % filtered.length;
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      pickedIndex = (pickedIndex - 1 + filtered.length) % filtered.length;
    } else if (e.key === 'Enter') {
      e.preventDefault();
      pickFromFinder(filtered[pickedIndex] || filtered[0]);
    }
  }
</script>

<div class="pdf-folder-bar">
  {#if !folderName}
    <button
      type="button"
      class="folder-btn pick-empty"
      {disabled}
      title="Chọn một thư mục chứa nhiều file PDF để liệt kê thành tab ở thanh dưới"
      on:click={onopenfolder}
    >
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <path d="M2 4.5A1.5 1.5 0 0 1 3.5 3h3l1.4 1.5h4.6A1.5 1.5 0 0 1 14 6v6a1.5 1.5 0 0 1-1.5 1.5h-9A1.5 1.5 0 0 1 2 12z" />
      </svg>
      <span>Thư mục PDF</span>
    </button>
  {:else}
    <button
      type="button"
      class="icon-btn"
      {disabled}
      aria-label="Đổi thư mục PDF"
      title={'Đổi thư mục PDF (đang mở: ' + folderName + ')'}
      on:click={onopenfolder}
    >
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <path d="M2 4.5A1.5 1.5 0 0 1 3.5 3h3l1.4 1.5h4.6A1.5 1.5 0 0 1 14 6v6a1.5 1.5 0 0 1-1.5 1.5h-9A1.5 1.5 0 0 1 2 12z" />
      </svg>
    </button>
    <button
      type="button"
      class="counter-btn"
      disabled={disabled || !entries.length}
      title={'Thư mục “' + folderName + '” · Đã xong ' + doneCount + '/' + entries.length + ' · Nhấp để tìm nhanh và lọc tiến độ'}
      on:click={openFinder}
    >
      {doneCount > 0 ? doneCount + '/' + entries.length + ' xong' : entries.length + ' PDF'}
    </button>
    <button
      type="button"
      class="icon-btn"
      {disabled}
      aria-label="Làm mới danh sách PDF"
      title={'Làm mới danh sách PDF trong thư mục “' + folderName + '”'}
      on:click={onrefresh}
    >
      <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <path d="M13 8a5 5 0 1 1-1.35-3.42" />
        <path d="M13 2.5V5.6H9.9" />
      </svg>
    </button>
    <button
      type="button"
      class="nav-btn"
      aria-label="File PDF trước"
      title="File PDF trước trong thư mục"
      disabled={disabled || !entries.length || activeIndex === 0}
      on:click={() => step(-1)}
    >‹</button>

    {#if entries.length}
      <div
        class="pdf-tabs"
        role="tablist"
        aria-label={'Danh sách PDF trong ' + folderName}
        tabindex="-1"
        bind:this={strip}
        use:wheel
        on:keydown={navigateTabs}
      >
        {#each entries as entry, idx (entry.id)}
          {@const active = entry.id === activeId}
          {@const loading = entry.id === loadingId}
          {@const st = index.statuses.get(entry)}
          {@const prog = formatPdfProgress(entry.progress, st.sheetDone)}
          <button
            type="button"
            class="pdf-tab"
            class:current={active}
            class:loading
            class:done={st.done}
            class:sheet-done={st.sheetDone}
            role="tab"
            aria-selected={active}
            tabindex={active || (activeIndex < 0 && idx === 0) ? 0 : -1}
            {disabled}
            title={entry.name + (entry.size ? ' · ' + formatPdfSize(entry.size) : '') + (prog ? ' · ' + prog : '') + (st.sheetDone ? ' (tab “' + st.matchedSheet.name + '” trên ' + (isLiveSheet ? 'Google Sheet' : 'Excel') + ' màu đen)' : '') + (active ? ' (đang mở)' : ' · Nhấp để tải') + (st.sheetDone && !st.localDone ? '' : ' · Chuột phải để đánh dấu xong')}
            on:click={() => onselect(entry)}
            on:contextmenu|preventDefault={() => {
              if (!disabled) ontoggledone(entry);
            }}
          >
            {#if st.done}<span class="done-mark" aria-hidden="true">✓</span>{:else if entry.progress?.lastPage > 1}<span class="seen-dot" aria-hidden="true"></span>{/if}
            <span class="tab-name">{stripPdfExt(entry.name)}</span>
            {#if loading}<span class="loading-dot" aria-hidden="true">…</span>{/if}
          </button>
        {/each}
      </div>
    {:else}
      <span class="empty-folder" title={'Không có file .pdf trực tiếp trong thư mục ' + folderName}>
        Thư mục “{folderName}” chưa có file PDF
      </span>
    {/if}

    <button
      type="button"
      class="nav-btn"
      aria-label="File PDF sau"
      title="File PDF sau trong thư mục"
      disabled={disabled || !entries.length || (activeIndex >= 0 && activeIndex >= entries.length - 1)}
      on:click={() => step(1)}
    >›</button>
    {#if activeEntry}
      <button
        type="button"
        class="done-btn"
        class:is-done={!!activeStatus?.done}
        class:is-sheet-done={!!activeStatus?.sheetDone && !activeStatus?.localDone}
        aria-pressed={!!activeStatus?.done}
        {disabled}
        title={activeStatus?.sheetDone && !activeStatus?.localDone
          ? 'Tab “' + activeStatus.matchedSheet.name + '” trên ' + (isLiveSheet ? 'Google Sheet' : 'Excel') + ' đang màu đen (đã xong)'
          : activeStatus?.done
            ? 'Bỏ đánh dấu đã xong cho file PDF đang mở'
            : 'Đánh dấu file PDF đang mở là đã xong'}
        on:click={() => ontoggledone(activeEntry)}
      >✓ {activeStatus?.sheetDone && !activeStatus?.localDone ? 'Tab đen' : activeStatus?.done ? 'Đã xong' : 'Xong'}</button>
    {/if}
    <button
      type="button"
      class="match-btn"
      class:is-on={autoMatchSheet}
      aria-pressed={autoMatchSheet}
      {disabled}
      title={autoMatchSheet
        ? (hasExcel ? 'Đang bật tự khớp hai chiều: chọn PDF tự chuyển sheet Excel và chọn tab Excel tự mở PDF khớp trong thư mục (bấm để tắt)' : 'Đang bật tự khớp hai chiều giữa tab sheet và file PDF trong thư mục (áp dụng khi mở Excel)')
        : 'Bật tự khớp hai chiều: chọn tab Excel tự mở PDF khớp trong thư mục và ngược lại'}
      on:click={ontoggleautomatch}
    >Khớp sheet</button>
  {/if}
</div>

<dialog
  class="pdf-finder"
  bind:this={finder}
  aria-label="Tìm file PDF trong thư mục"
  on:cancel={(e) => {
    e.preventDefault();
    closeFinder();
  }}
  on:keydown={finderKey}
>
  <div class="finder-head">
    <h3>Thư mục: {folderName}</h3>
    <span>{doneCount}/{entries.length} xong · hiện {filtered.length}</span>
  </div>
  <div class="finder-filters" role="group" aria-label="Lọc theo tiến độ">
    <button type="button" class:active={statusFilter === 'all'} on:click={() => { statusFilter = 'all'; pickedIndex = 0; }}>Tất cả ({entries.length})</button>
    <button type="button" class:active={statusFilter === 'pending'} on:click={() => { statusFilter = 'pending'; pickedIndex = 0; }}>Chưa xong ({entries.length - doneCount})</button>
    <button type="button" class:active={statusFilter === 'done'} on:click={() => { statusFilter = 'done'; pickedIndex = 0; }}>Đã xong ({doneCount})</button>
  </div>
  <input
    class="finder-search"
    type="search"
    placeholder="Nhập tên file PDF để lọc nhanh…"
    aria-label="Tìm tên file PDF"
    bind:this={searchInput}
    bind:value={query}
    on:input={() => (pickedIndex = 0)}
  />
  <div class="finder-list">
    {#each filtered as entry, i (entry.id)}
      {@const st = index.statuses.get(entry)}
      {@const prog = formatPdfProgress(entry.progress, st.sheetDone)}
      <div
        class="finder-row"
        class:picked={pickedIndex === i}
        class:active={entry.id === activeId}
        class:done={st.done}
        class:sheet-done={st.sheetDone}
      >
        <button
          type="button"
          class="finder-pick"
          on:mouseenter={() => (pickedIndex = i)}
          on:click={() => pickFromFinder(entry)}
        >
          <span class="finder-name">{entry.name}</span>
          <span class="finder-meta">
            {#if prog}<em class:done-pill={st.done} class:sheet-done-pill={st.sheetDone && !st.localDone}>{prog}</em>{/if}
            {#if entry.id === activeId}<em>Đang mở</em>{/if}
            {formatPdfSize(entry.size)}
          </span>
        </button>
        <button
          type="button"
          class="finder-done-btn"
          class:is-done={st.done}
          class:is-sheet-done={st.sheetDone && !st.localDone}
          aria-pressed={st.done}
          title={st.sheetDone && !st.localDone ? 'Đã xong theo tab đen “' + st.matchedSheet.name + '”' : st.done ? 'Bỏ đánh dấu đã xong' : 'Đánh dấu đã xong'}
          on:click={() => ontoggledone(entry)}
        >{st.done ? '✓' : '○'}</button>
      </div>
    {:else}
      <p class="finder-empty">Không có file PDF phù hợp.</p>
    {/each}
  </div>
  <div class="finder-actions">
    <button type="button" on:click={closeFinder}>Đóng</button>
  </div>
</dialog>

<style>
  .pdf-folder-bar {
    display: flex;
    align-items: center;
    gap: 4px;
    flex: 1 1 0;
    min-width: 0;
  }
  button {
    font: inherit;
    color: inherit;
    box-sizing: border-box;
    cursor: pointer;
    white-space: nowrap;
  }
  .folder-btn,
  .icon-btn,
  .counter-btn,
  .nav-btn,
  .done-btn,
  .match-btn {
    flex: none;
    height: 26px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 4px;
    background: var(--ui-surface);
    border: 1px solid var(--ui-border-strong);
    border-radius: 4px;
    padding: 0 7px;
  }
  .done-btn,
  .match-btn {
    font-size: var(--fs-small);
    color: var(--ui-muted);
  }
  .done-btn.is-done {
    background: var(--ui-success-soft);
    border-color: var(--ui-border-strong);
    color: var(--ui-success);
    font-weight: 600;
  }
  .done-btn.is-sheet-done {
    background: var(--ui-hover);
    border-color: var(--ui-border-strong);
    color: var(--ui-text);
  }
  .match-btn.is-on {
    background: var(--ui-accent-soft);
    border-color: var(--ui-accent-line);
    color: var(--ui-accent);
    font-weight: 600;
  }
  .icon-btn {
    width: 26px;
    padding: 0;
    color: var(--ui-muted);
  }
  .nav-btn {
    width: 22px;
    padding: 0;
    font-size: var(--fs);
  }
  .counter-btn {
    font-size: var(--fs-small);
    font-weight: 600;
    color: var(--ui-accent);
    font-variant-numeric: tabular-nums;
  }
  .folder-btn.pick-empty {
    color: var(--ui-accent);
    padding: 0 9px;
  }
  .folder-btn:hover:enabled,
  .icon-btn:hover:enabled,
  .counter-btn:hover:enabled,
  .nav-btn:hover:enabled,
  .done-btn:hover:enabled,
  .match-btn:hover:enabled {
    background: var(--ui-hover);
    border-color: var(--ui-accent-line);
  }
  button:disabled {
    opacity: 0.45;
    cursor: default;
  }
  .pdf-tabs {
    display: flex;
    align-items: center;
    gap: 2px;
    flex: 1 1 0;
    min-width: 0;
    overflow-x: auto;
    overflow-y: hidden;
    scrollbar-width: thin;
    scrollbar-color: var(--ui-border-strong) transparent;
    overscroll-behavior-x: contain;
    padding: 1px 2px;
  }
  .pdf-tabs::-webkit-scrollbar {
    height: 4px;
  }
  .pdf-tabs::-webkit-scrollbar-thumb {
    background: var(--ui-border-strong);
  }
  .pdf-tabs::-webkit-scrollbar-track {
    background: transparent;
  }
  .pdf-tab {
    flex: 0 0 auto;
    display: inline-flex;
    align-items: center;
    gap: 4px;
    min-width: 44px;
    max-width: 175px;
    height: 26px;
    padding: 0 9px;
    border: 0;
    border-bottom: 2px solid transparent;
    border-radius: 4px 4px 0 0;
    background: transparent;
    color: var(--ui-muted);
    user-select: none;
  }
  .pdf-tab:not(.current):hover:enabled {
    background: var(--ui-hover);
  }
  .pdf-tab.current {
    background: var(--ui-accent-soft);
    color: var(--ui-accent);
    border-bottom-color: var(--ui-accent);
    font-weight: 600;
  }
  .pdf-tab.done:not(.current) {
    color: var(--ui-success);
    border-bottom-color: #7cc09b;
  }
  .pdf-tab.sheet-done:not(.current) {
    background: var(--ui-hover);
    color: var(--ui-text);
    border-bottom-color: var(--ui-text);
  }
  .pdf-tab.current.sheet-done {
    border-bottom-color: var(--ui-text);
  }
  .done-mark {
    flex: none;
    font-size: var(--fs-small);
    font-weight: 700;
    color: var(--ui-success);
  }
  .pdf-tab.sheet-done .done-mark {
    color: var(--ui-text);
  }
  .seen-dot {
    flex: none;
    width: 6px;
    height: 6px;
    border-radius: 50%;
    background: #3583c1;
  }
  .pdf-tab.loading {
    background: var(--ui-warm-soft);
    color: var(--ui-warm);
    border-bottom-color: #c88d25;
  }
  .pdf-tab:focus-visible {
    outline: 2px solid var(--ui-focus);
    outline-offset: -2px;
  }
  .tab-name {
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .loading-dot {
    flex: none;
    font-weight: 700;
  }
  .empty-folder {
    flex: 1 1 0;
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    font-size: var(--fs);
    color: var(--ui-muted);
    padding: 0 4px;
  }
  .pdf-finder {
    width: min(460px, 92vw);
    max-height: 78dvh;
    padding: 14px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 8px;
    box-shadow: 0 12px 32px #1c283e2b;
  }
  .finder-head {
    display: flex;
    align-items: baseline;
    justify-content: space-between;
    gap: 10px;
    margin-bottom: 8px;
  }
  .finder-head h3 {
    margin: 0;
    font-size: var(--fs-head);
    color: var(--ui-text);
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .finder-head span {
    flex: none;
    font-size: var(--fs);
    color: var(--ui-muted);
    font-variant-numeric: tabular-nums;
  }
  .finder-search {
    width: 100%;
    height: 32px;
    padding: 0 10px;
    box-sizing: border-box;
    margin-bottom: 8px;
  }
  .finder-list {
    display: flex;
    flex-direction: column;
    gap: 2px;
    max-height: 48dvh;
    overflow: auto;
    border: 1px solid var(--ui-border);
    border-radius: 5px;
    padding: 4px;
    background: var(--ui-ribbon);
  }
  .finder-filters {
    display: flex;
    gap: 6px;
    margin-bottom: 8px;
  }
  .finder-filters button {
    padding: 3px 9px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 999px;
    background: var(--ui-surface);
    font-size: var(--fs-small);
    color: var(--ui-muted);
  }
  .finder-filters button.active {
    background: var(--ui-accent-soft);
    border-color: var(--ui-accent-line);
    color: var(--ui-accent-hover);
    font-weight: 600;
  }
  .finder-row {
    display: flex;
    align-items: center;
    gap: 4px;
    border-radius: 4px;
  }
  .finder-row.picked {
    background: var(--ui-accent-soft);
    color: var(--ui-accent-hover);
  }
  .finder-row.active .finder-name {
    font-weight: 650;
  }
  .finder-row.done .finder-name {
    color: var(--ui-success);
  }
  .finder-row.sheet-done .finder-name {
    color: var(--ui-text);
  }
  .finder-pick {
    flex: 1 1 0;
    min-width: 0;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    text-align: left;
    padding: 6px 8px;
    border: 0;
    border-radius: 4px;
    background: transparent;
  }
  .finder-done-btn {
    flex: none;
    width: 24px;
    height: 24px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 4px;
    background: var(--ui-surface);
    color: var(--ui-muted);
    font-size: var(--fs);
    line-height: 1;
    padding: 0;
  }
  .finder-done-btn.is-done {
    background: var(--ui-success-soft);
    border-color: var(--ui-border-strong);
    color: var(--ui-success);
    font-weight: 700;
  }
  .finder-done-btn.is-sheet-done {
    background: var(--ui-hover);
    border-color: var(--ui-border-strong);
    color: var(--ui-text);
  }
  .finder-meta em.done-pill {
    background: var(--ui-success-soft);
    color: var(--ui-success);
  }
  .finder-meta em.sheet-done-pill {
    background: var(--ui-hover);
    color: var(--ui-text);
  }
  .finder-name {
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .finder-meta {
    flex: none;
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-size: var(--fs-small);
    color: var(--ui-muted);
    font-variant-numeric: tabular-nums;
  }
  .finder-meta em {
    font-style: normal;
    padding: 1px 6px;
    border-radius: 10px;
    background: var(--ui-accent-soft);
    color: var(--ui-accent-hover);
    font-weight: 600;
  }
  .finder-empty {
    margin: 12px;
    text-align: center;
    color: var(--ui-muted);
    font-size: var(--fs);
  }
  .finder-actions {
    display: flex;
    justify-content: flex-end;
    margin-top: 10px;
  }
</style>
