<script>
  import { onMount, tick } from 'svelte';
  import {
    stripPdfExt,
    formatPdfSize,
    matchPdfEntries,
    stepPdfEntry,
    PDF_MARK_STORAGE_KEY,
    PDF_MARKS,
    PDF_MARK_LIST,
    normalizePdfMarks,
    getPdfMark,
    setPdfMark,
    clearFolderPdfMarks,
    countFolderPdfMarks
  } from './pdf-folder.js';
  import { clampMenuPosition } from '../ui/popover.js';

  export let folderName = '';
  export let entries = [];
  export let activeId = '';
  export let loadingId = '';
  export let disabled = false;
  export let syncWithSheet = false;
  export let fileKeys = { pdfFilePrev: 'Alt+Shift+PageUp', pdfFileNext: 'Alt+Shift+PageDown', pdfFileMark: 'Alt+M' };
  export let onopenfolder = () => {};
  export let onrefresh = () => {};
  export let onselect = () => {};
  export let onsynctoggle = () => {};
  export let onmarkchange = () => {};

  const fmtKey = (k) => String(k || '').replace('Mod', 'Ctrl');

  let strip;
  let lastReveal = '';
  let finder;
  let searchInput;
  let query = '';
  let pickedIndex = 0;
  let finderFilter = 'all'; // 'all' | 'unmarked' | 'marked'
  let pdfMarks = {};
  let tabMenu = null; // { entry, x, y }

  function loadMarks() {
    try {
      const raw = localStorage.getItem(PDF_MARK_STORAGE_KEY);
      if (raw) pdfMarks = normalizePdfMarks(JSON.parse(raw));
    } catch {}
  }

  function persistMarks(next) {
    pdfMarks = next;
    try {
      localStorage.setItem(PDF_MARK_STORAGE_KEY, JSON.stringify(next));
    } catch {}
  }

  onMount(loadMarks);

  $: activeIndex = entries.findIndex((e) => e.id === activeId);
  $: activeEntry = activeIndex >= 0 ? entries[activeIndex] : null;
  $: activeMark = activeEntry ? getPdfMark(pdfMarks, folderName, activeEntry.name) : '';
  $: markedCount = countFolderPdfMarks(pdfMarks, folderName, entries);
  $: queryMatched = matchPdfEntries(entries, query);
  $: filtered =
    finderFilter === 'marked'
      ? queryMatched.filter((e) => !!getPdfMark(pdfMarks, folderName, e.name))
      : finderFilter === 'unmarked'
        ? queryMatched.filter((e) => !getPdfMark(pdfMarks, folderName, e.name))
        : queryMatched;
  $: if (pickedIndex >= filtered.length) pickedIndex = Math.max(0, filtered.length - 1);
  $: reveal(activeId, entries);
  $: if (!folderName) tabMenu = null;

  function applyMark(entry, markId = 'done', toggleSame = true, notify = true) {
    if (!entry?.name || !folderName) return null;
    const next = setPdfMark(pdfMarks, folderName, entry.name, markId, toggleSame);
    persistMarks(next);
    tabMenu = null;
    const after = getPdfMark(next, folderName, entry.name);
    const info = { entry, name: stripPdfExt(entry.name), fileName: entry.name, folder: folderName, mark: after, marked: !!after };
    if (notify) onmarkchange(info);
    return info;
  }

  export function toggleActiveMark() {
    if (disabled || !activeEntry) return null;
    return applyMark(activeEntry, 'done', true, true);
  }

  export function ensureActiveMarked(markId = 'done') {
    if (disabled || !activeEntry || activeMark) return null;
    return applyMark(activeEntry, markId, false, false);
  }

  export function clearAllSavedMarks() {
    persistMarks({});
    tabMenu = null;
  }

  function clearAllMarks() {
    if (!folderName) return;
    persistMarks(clearFolderPdfMarks(pdfMarks, folderName));
    tabMenu = null;
  }

  function openTabMenu(e, entry) {
    if (disabled || !entry) return;
    e.preventDefault();
    const cur = getPdfMark(pdfMarks, folderName, entry.name);
    const h = 165 + (cur ? 30 : 0) + (markedCount > 0 ? 34 : 0);
    const pos = clampMenuPosition(e.clientX, e.clientY - h, 210, h, window.innerWidth, window.innerHeight, 6);
    tabMenu = { entry, ...pos };
  }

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

  export async function openFinder() {
    if (!entries.length || disabled) return;
    query = '';
    finderFilter = 'all';
    pickedIndex = Math.max(0, activeIndex);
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

<svelte:window
  on:pointerdown={(e) => {
    if (tabMenu && !e.target.closest('.pdf-tab-menu')) tabMenu = null;
  }}
  on:keydown={(e) => {
    if (e.key === 'Escape' && tabMenu) {
      tabMenu = null;
      e.stopPropagation();
    }
  }}
  on:blur={() => (tabMenu = null)}
/>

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
      title={'Thư mục “' + folderName + '” · Tìm nhanh trong ' + entries.length + ' file PDF (Ctrl+Shift+G)'}
      on:click={openFinder}
    >
      {activeIndex >= 0 ? `${activeIndex + 1}/` : ''}{entries.length} PDF
    </button>
    <button
      type="button"
      class="sync-btn"
      class:sync-on={syncWithSheet}
      aria-pressed={syncWithSheet}
      disabled={disabled || !entries.length}
      title={syncWithSheet
        ? 'Đang tự động chuyển sang file PDF cùng tên khi đổi tab Excel / Google Sheets (nhấp để tắt)'
        : 'Tự động chuyển sang file PDF cùng tên khi đổi tab Excel / Google Sheets'}
      on:click={onsynctoggle}
    >
      Theo sheet
    </button>
    <button
      type="button"
      class="mark-btn"
      class:mark-on={!!activeMark}
      aria-pressed={!!activeMark}
      disabled={disabled || !activeEntry}
      title={activeEntry
        ? (activeMark
            ? `Đã đánh dấu “${stripPdfExt(activeEntry.name)}” (${PDF_MARKS[activeMark].label}) · Nhấp hoặc ${fmtKey(fileKeys.pdfFileMark || 'Alt+M')} để bỏ · Chuột phải lên tab để chọn màu`
            : `Đánh dấu đã kiểm tra xong “${stripPdfExt(activeEntry.name)}” (${fmtKey(fileKeys.pdfFileMark || 'Alt+M')}) · Chuột phải lên tab để chọn màu`)
        : 'Chọn một file PDF để đánh dấu đã kiểm tra (' + fmtKey(fileKeys.pdfFileMark || 'Alt+M') + ')'}
      on:click={() => applyMark(activeEntry, 'done', true)}
    >
      <span class="mark-check" aria-hidden="true">✓</span>
      {#if markedCount > 0}
        <span class="mark-count">{markedCount}</span>
      {/if}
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
      title={'File PDF trước trong thư mục (' + fmtKey(fileKeys.pdfFilePrev) + ')'}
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
          {@const markId = getPdfMark(pdfMarks, folderName, entry.name)}
          {@const markInfo = markId ? PDF_MARKS[markId] : null}
          <button
            type="button"
            class="pdf-tab"
            class:current={active}
            class:loading
            class:mark-done={markId === 'done'}
            class:mark-warn={markId === 'warn'}
            class:mark-error={markId === 'error'}
            class:mark-info={markId === 'info'}
            role="tab"
            aria-selected={active}
            tabindex={active || (activeIndex < 0 && idx === 0) ? 0 : -1}
            {disabled}
            title={entry.name +
              (entry.size ? ' · ' + formatPdfSize(entry.size) : '') +
              (markInfo ? ' · ' + markInfo.label : '') +
              (active ? ' (đang mở)' : ' · Nhấp để tải') +
              ' · Chuột phải để đánh dấu'}
            on:click={() => onselect(entry)}
            on:contextmenu={(e) => openTabMenu(e, entry)}
          >
            {#if markInfo}<span class="tab-mark" style:color={markInfo.color} aria-hidden="true">{markInfo.badge}</span>{/if}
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
      title={'File PDF sau trong thư mục (' + fmtKey(fileKeys.pdfFileNext) + ')'}
      disabled={disabled || !entries.length || (activeIndex >= 0 && activeIndex >= entries.length - 1)}
      on:click={() => step(1)}
    >›</button>
  {/if}
</div>

{#if tabMenu}
  {@const curMark = getPdfMark(pdfMarks, folderName, tabMenu.entry.name)}
  <div
    class="pdf-tab-menu"
    role="menu"
    aria-label={'Đánh dấu ' + stripPdfExt(tabMenu.entry.name)}
    style:left={tabMenu.x + 'px'}
    style:top={tabMenu.y + 'px'}
  >
    <div class="tab-menu-head" title={tabMenu.entry.name}>{stripPdfExt(tabMenu.entry.name)}</div>
    {#each PDF_MARK_LIST as m (m.id)}
      <button
        type="button"
        role="menuitemradio"
        aria-checked={curMark === m.id}
        on:click={() => applyMark(tabMenu.entry, m.id, true)}
      >
        <span class="menu-dot" style:background={m.color}>{m.badge}</span>
        <span class="menu-text">{m.label}</span>
        {#if curMark === m.id}<span class="menu-check">✓</span>{/if}
      </button>
    {/each}
    {#if curMark}
      <hr />
      <button type="button" role="menuitem" on:click={() => applyMark(tabMenu.entry, '', false)}>
        <span class="menu-text">Bỏ đánh dấu tab này</span>
      </button>
    {/if}
    {#if markedCount > 0}
      <hr />
      <button type="button" class="danger" role="menuitem" on:click={clearAllMarks}>
        <span class="menu-text">Bỏ đánh dấu tất cả ({markedCount})</span>
      </button>
    {/if}
  </div>
{/if}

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
    <span>{filtered.length}/{entries.length} file · Đã đánh dấu {markedCount}</span>
  </div>
  <div class="finder-filters" role="group" aria-label="Lọc trạng thái đánh dấu">
    <button type="button" class:active={finderFilter === 'all'} on:click={() => { finderFilter = 'all'; pickedIndex = 0; }}>
      Tất cả ({entries.length})
    </button>
    <button type="button" class:active={finderFilter === 'unmarked'} on:click={() => { finderFilter = 'unmarked'; pickedIndex = 0; }}>
      Chưa đánh dấu ({entries.length - markedCount})
    </button>
    <button type="button" class:active={finderFilter === 'marked'} on:click={() => { finderFilter = 'marked'; pickedIndex = 0; }}>
      Đã đánh dấu ({markedCount})
    </button>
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
      {@const markId = getPdfMark(pdfMarks, folderName, entry.name)}
      {@const markInfo = markId ? PDF_MARKS[markId] : null}
      <div class="finder-item" role="presentation" class:picked={pickedIndex === i} class:active={entry.id === activeId} on:mouseenter={() => (pickedIndex = i)}>
        <button
          type="button"
          class="finder-mark-toggle"
          class:marked={!!markInfo}
          style:color={markInfo?.color || ''}
          title={markInfo ? `${markInfo.label} · Nhấp để bỏ đánh dấu` : 'Đánh dấu đã xong'}
          aria-label={'Đánh dấu ' + entry.name}
          on:click|stopPropagation={() => applyMark(entry, 'done', true)}
        >{markInfo ? markInfo.badge : '○'}</button>
        <button
          type="button"
          class="finder-row"
          on:click={() => pickFromFinder(entry)}
        >
          <span class="finder-name">{entry.name}</span>
          <span class="finder-meta">
            {#if markInfo}<span class="finder-mark-pill" style:color={markInfo.color}>{markInfo.label}</span>{/if}
            {#if entry.id === activeId}<em>Đang mở</em>{/if}
            {formatPdfSize(entry.size)}
          </span>
        </button>
      </div>
    {:else}
      <p class="finder-empty">Không tìm thấy file PDF phù hợp.</p>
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
    font: 12px "Segoe UI", system-ui, sans-serif;
    color: inherit;
    box-sizing: border-box;
    cursor: pointer;
    white-space: nowrap;
  }
  .folder-btn,
  .icon-btn,
  .counter-btn,
  .sync-btn,
  .mark-btn,
  .nav-btn {
    flex: none;
    height: 26px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 4px;
    background: #fff;
    border: 1px solid #cbd5de;
    border-radius: 4px;
    padding: 0 7px;
  }
  .mark-btn {
    font-size: 11.5px;
    color: #466070;
    padding: 0 7px;
    font-variant-numeric: tabular-nums;
  }
  .mark-btn.mark-on {
    background: #dff3e8;
    border-color: #74b895;
    color: #15623f;
    font-weight: 700;
  }
  .mark-check {
    font-weight: 700;
  }
  .mark-count {
    font-size: 11px;
    font-weight: 600;
  }
  .icon-btn {
    width: 26px;
    padding: 0;
    color: #36566f;
  }
  .nav-btn {
    width: 22px;
    padding: 0;
    font-size: 13px;
  }
  .counter-btn {
    font-size: 11px;
    font-weight: 600;
    color: #24577c;
    font-variant-numeric: tabular-nums;
  }
  .sync-btn {
    font-size: 11px;
    color: #466070;
    padding: 0 7px;
  }
  .sync-btn.sync-on {
    background: #dff0e6;
    border-color: #7eb297;
    color: #1c5a44;
    font-weight: 600;
  }
  .folder-btn.pick-empty {
    color: #24577c;
    padding: 0 9px;
  }
  .folder-btn:hover:enabled,
  .icon-btn:hover:enabled,
  .counter-btn:hover:enabled,
  .sync-btn:hover:enabled,
  .mark-btn:hover:enabled,
  .nav-btn:hover:enabled {
    background: #e6f0f7;
    border-color: #8aa8bf;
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
    scrollbar-color: #c5ccd2 transparent;
    overscroll-behavior-x: contain;
    padding: 1px 2px;
  }
  .pdf-tabs::-webkit-scrollbar {
    height: 4px;
  }
  .pdf-tabs::-webkit-scrollbar-thumb {
    background: #c5ccd2;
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
    color: #3c4043;
    user-select: none;
  }
  .pdf-tab:not(.current):hover:enabled {
    background: #e8edf1;
  }
  .pdf-tab.current {
    background: #e2effa;
    color: #165685;
    border-bottom-color: #1f74b0;
    font-weight: 600;
  }
  .pdf-tab.mark-done {
    background: #e6f6ee;
    color: #155c3b;
    border-bottom-color: #20995d;
  }
  .pdf-tab.mark-done.current {
    background: #d2f0e0;
    border-bottom-color: #147a47;
  }
  .pdf-tab.mark-warn {
    background: #fef5d8;
    color: #7c4408;
    border-bottom-color: #d97706;
  }
  .pdf-tab.mark-warn.current {
    background: #fde9ad;
  }
  .pdf-tab.mark-error {
    background: #fde8e8;
    color: #991b1b;
    border-bottom-color: #dc2626;
  }
  .pdf-tab.mark-error.current {
    background: #fbd0d0;
  }
  .pdf-tab.mark-info {
    background: #e6effe;
    color: #1e40af;
    border-bottom-color: #2563eb;
  }
  .pdf-tab.mark-info.current {
    background: #cfe0fd;
  }
  .tab-mark {
    flex: none;
    font-size: 11px;
    font-weight: 800;
    line-height: 1;
  }
  .pdf-tab-menu {
    position: fixed;
    z-index: 80;
    min-width: 196px;
    padding: 4px;
    background: #fff;
    border: 1px solid #bbcbd8;
    border-radius: 7px;
    box-shadow: 0 8px 26px #1c283e29;
    display: grid;
    gap: 2px;
  }
  .tab-menu-head {
    font-size: 11px;
    font-weight: 650;
    color: #52667a;
    padding: 4px 8px 3px;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    max-width: 210px;
  }
  .pdf-tab-menu button {
    display: flex;
    align-items: center;
    gap: 8px;
    height: 27px;
    border: 0;
    border-radius: 5px;
    padding: 0 8px;
    text-align: left;
    background: transparent;
    font-size: 12.5px;
  }
  .pdf-tab-menu button:hover {
    background: #e6f0f7;
  }
  .pdf-tab-menu button.danger {
    color: #a6261b;
  }
  .pdf-tab-menu button.danger:hover {
    background: #fdf1f0;
  }
  .pdf-tab-menu hr {
    border: 0;
    border-top: 1px solid #e3eaef;
    margin: 2px 2px;
  }
  .menu-dot {
    width: 16px;
    height: 16px;
    border-radius: 50%;
    color: #fff;
    font-size: 10px;
    font-weight: 700;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    flex: none;
  }
  .menu-text {
    flex: 1;
  }
  .menu-check {
    color: #1d7a4c;
    font-weight: 700;
  }
  .pdf-tab.loading {
    background: #fff6dc;
    color: #85561c;
    border-bottom-color: #c88d25;
  }
  .pdf-tab:focus-visible {
    outline: 2px solid #2177a6;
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
    font-size: 12px;
    color: #6b7d8c;
    padding: 0 4px;
  }
  .pdf-finder {
    width: min(460px, 92vw);
    max-height: 78dvh;
    padding: 14px;
    border: 1px solid #c3d0db;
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
    font-size: 15px;
    color: #1f4766;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .finder-head span {
    flex: none;
    font-size: 12px;
    color: #5e7282;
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
    border: 1px solid #dfe6ec;
    border-radius: 5px;
    padding: 4px;
    background: #fbfcfd;
  }
  .finder-filters {
    display: flex;
    gap: 4px;
    margin-bottom: 8px;
    flex-wrap: wrap;
  }
  .finder-filters button {
    font-size: 11.5px;
    padding: 3px 8px;
    border: 1px solid #cbd5de;
    border-radius: 4px;
    background: #fff;
    color: #466070;
  }
  .finder-filters button.active {
    background: #e2effa;
    border-color: #84b4d8;
    color: #165685;
    font-weight: 600;
  }
  .finder-item {
    display: flex;
    align-items: center;
    gap: 2px;
    border-radius: 4px;
  }
  .finder-item.picked {
    background: #e2effa;
    color: #165685;
  }
  .finder-item.active .finder-name {
    font-weight: 650;
  }
  .finder-mark-toggle {
    flex: none;
    width: 24px;
    height: 24px;
    border: 0;
    border-radius: 4px;
    background: transparent;
    color: #8b9dac;
    font-size: 13px;
    font-weight: 700;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    padding: 0;
  }
  .finder-mark-toggle:hover {
    background: #d5e6f3;
  }
  .finder-mark-pill {
    font-size: 11px;
    font-weight: 600;
  }
  .finder-row {
    flex: 1;
    min-width: 0;
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    text-align: left;
    padding: 6px 8px 6px 4px;
    border: 0;
    border-radius: 4px;
    background: transparent;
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
    font-size: 11px;
    color: #5d7080;
    font-variant-numeric: tabular-nums;
  }
  .finder-meta em {
    font-style: normal;
    padding: 1px 6px;
    border-radius: 10px;
    background: #d7ebf9;
    color: #165685;
    font-weight: 600;
  }
  .finder-empty {
    margin: 12px;
    text-align: center;
    color: #6b7d8c;
    font-size: 12.5px;
  }
  .finder-actions {
    display: flex;
    justify-content: flex-end;
    margin-top: 10px;
  }
</style>
