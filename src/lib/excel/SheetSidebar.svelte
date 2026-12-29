<script>
  import { countDoneSheets, filterSheetTabs, isSheetDone, summarizeSheetColors } from '../sheet-done.js';
  import { tabColorLabel } from '../tab-color-filter.js';
  import { sheetMatches } from '../grid-model.js';

  export let open = true;
  export let sheets = [];
  export let activeId = '';
  export let commentCounts = {};
  export let disabled = false;
  export let pdfPage = 0;
  export let pdfTotal = 0;
  export let onselect = () => {};
  export let ondblclick = () => {};
  export let onmenu = () => {};
  export let onaction = () => {};
  export let onclose = () => {};

  let query = '';
  let filter = 'all';

  $: totalCount = sheets.length;
  $: doneCount = countDoneSheets(sheets);
  $: pct = totalCount > 0 ? Math.round((doneCount / totalCount) * 100) : 0;
  $: colorSummary = summarizeSheetColors(sheets);
  $: colorBuckets = colorSummary.colors || [];
  $: if (filter.startsWith('color:') && !colorBuckets.some(b => `color:${b.key}` === filter)) {
    filter = 'all';
  }
  $: visibleSheets = filterSheetTabs(sheets, query, filter, sheetMatches);

  function handleSearchKey(e) {
    if (e.key === 'Enter' && visibleSheets.length) {
      e.preventDefault();
      onselect(visibleSheets[0].id);
    } else if (e.key === 'Escape' && query) {
      e.preventDefault();
      query = '';
    }
  }
</script>

{#if open}
  <aside class="sheet-sidebar" aria-label="Bảng điều hướng sheet">
    <header class="sb-head">
      <div class="sb-title">
        <span>Sheet ({totalCount})</span>
        {#if totalCount > 0}
          <span class="sb-done-pill" title="Số sheet đã đánh dấu xong">{doneCount}/{totalCount}</span>
        {/if}
      </div>
      <button
        type="button"
        class="sb-close"
        title="Thu gọn thanh sheet (Ctrl+Shift+B)"
        aria-label="Thu gọn thanh sheet"
        on:click={onclose}
      >×</button>
    </header>

    <div class="sb-search-wrap">
      <input
        type="search"
        class="sb-search"
        placeholder="Tìm tên sheet..."
        bind:value={query}
        on:keydown={handleSearchKey}
      />
      {#if query}
        <button type="button" class="sb-clear" title="Xóa tìm kiếm" aria-label="Xóa tìm kiếm" on:click={() => (query = '')}>×</button>
      {/if}
    </div>

    <div class="sb-filters" role="group" aria-label="Lọc sheet">
      <button type="button" class="sb-chip" class:active={filter === 'all'} on:click={() => (filter = 'all')}>Tất cả</button>
      <button type="button" class="sb-chip" class:active={filter === 'pending'} on:click={() => (filter = 'pending')}>Chưa xong</button>
      <button type="button" class="sb-chip" class:active={filter === 'done'} on:click={() => (filter = 'done')}>Đã xong</button>
      {#each colorBuckets as b (b.key)}
        <button
          type="button"
          class="sb-chip sb-color-chip"
          class:active={filter === `color:${b.key}`}
          title={`${tabColorLabel(b.key)} (${b.count})`}
          on:click={() => (filter = filter === `color:${b.key}` ? 'all' : `color:${b.key}`)}
        >
          {#if b.color}
            <span class="sb-swatch" style={`background:${b.color}`} aria-hidden="true"></span>
          {/if}
          <span>{b.count}</span>
        </button>
      {/each}
    </div>

    <div class="sb-list" role="listbox" aria-label="Danh sách sheet">
      {#if !sheets.length}
        <p class="sb-empty">Chưa mở bảng tính nào.</p>
      {:else if !visibleSheets.length}
        <p class="sb-empty">Không có sheet khớp bộ lọc.</p>
      {:else}
        {#each visibleSheets as sheet (sheet.id)}
          {@const done = isSheetDone(sheet)}
          {@const comments = commentCounts[sheet.id] || 0}
          <button
            type="button"
            role="option"
            aria-selected={sheet.id === activeId}
            class="sb-row"
            class:active={sheet.id === activeId}
            class:done
            {disabled}
            title={`${sheet.name}${done ? ' · Đã xong' : ''}${comments ? ` · ${comments} nhận xét` : ''} · Nhấp đúp để đổi trạng thái xong`}
            on:click={() => onselect(sheet.id)}
            on:dblclick|preventDefault={() => {
              if (!disabled) ondblclick(sheet.id);
            }}
            on:contextmenu|preventDefault={() => onmenu(sheet.id)}
          >
            <span
              class="sb-dot"
              class:is-done={done}
              style={sheet.color ? `background:${sheet.color};border-color:${sheet.color}` : ''}
              aria-hidden="true"
            ></span>
            <span class="sb-name">{sheet.name}</span>
            {#if comments}
              <span class="sb-badge" title={`${comments} nhận xét chưa giải quyết`}>{comments}</span>
            {/if}
          </button>
        {/each}
      {/if}
    </div>

    <footer class="sb-foot">
      <div class="sb-progress">
        <div class="sb-progress-row">
          <span>Tiến độ rà soát</span>
          <strong>{doneCount}/{totalCount} ({pct}%)</strong>
        </div>
        <div class="sb-bar" role="progressbar" aria-valuenow={pct} aria-valuemin="0" aria-valuemax="100">
          <div class="sb-bar-fill" style={`width:${pct}%`}></div>
        </div>
        {#if pdfTotal > 0}
          <div class="sb-pdf-stat">PDF: trang {pdfPage}/{pdfTotal}</div>
        {/if}
      </div>
      <div class="sb-actions">
        <button type="button" disabled={disabled || !totalCount} on:click={() => onaction('audit')}>Rà soát</button>
        <button type="button" disabled={disabled || !totalCount} on:click={() => onaction('batchColor')}>Màu tab</button>
        <button type="button" disabled={disabled || !totalCount} on:click={() => onaction('format')}>Format</button>
      </div>
    </footer>
  </aside>
{/if}

<style>
  .sheet-sidebar {
    width: 232px;
    flex: 0 0 232px;
    display: flex;
    flex-direction: column;
    min-height: 0;
    background: var(--ui-surface, #f8fafc);
    border-right: 1px solid var(--ui-border, #d8e1ea);
    color: var(--ui-text, #1f2d3d);
    user-select: none;
  }

  .sb-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 8px 10px 6px;
    border-bottom: 1px solid var(--ui-border-soft, #e5ecf2);
  }

  .sb-title {
    display: flex;
    align-items: center;
    gap: 6px;
    font-size: 12px;
    font-weight: 700;
    letter-spacing: 0.01em;
    color: var(--ui-text, #1f2d3d);
  }

  .sb-done-pill {
    padding: 1px 6px;
    border-radius: 999px;
    background: var(--ui-accent-soft, #e6f4ea);
    color: var(--ui-accent-strong, #137333);
    font-size: 11px;
    font-weight: 700;
  }

  .sb-close {
    width: 24px;
    height: 24px;
    padding: 0;
    border: 0;
    border-radius: 5px;
    background: transparent;
    color: var(--ui-text-muted, #5c6f82);
    font-size: 16px;
    line-height: 1;
    cursor: pointer;
  }

  .sb-close:hover {
    background: var(--ui-hover, #e7eef5);
    color: var(--ui-text, #1f2d3d);
  }

  .sb-search-wrap {
    position: relative;
    padding: 8px 8px 4px;
  }

  .sb-search {
    width: 100%;
    height: 28px;
    padding: 0 24px 0 9px;
    border: 1px solid var(--ui-border, #cfd9e3);
    border-radius: 6px;
    background: var(--ui-surface-elevated, #fff);
    color: var(--ui-text, #1f2d3d);
    font-size: 12px;
    box-sizing: border-box;
  }

  .sb-search:focus {
    outline: 2px solid #2177a6;
    outline-offset: -1px;
  }

  .sb-clear {
    position: absolute;
    right: 11px;
    top: 11px;
    width: 20px;
    height: 22px;
    padding: 0;
    border: 0;
    background: transparent;
    color: var(--ui-text-muted, #64748b);
    cursor: pointer;
  }

  .sb-filters {
    display: flex;
    flex-wrap: wrap;
    gap: 4px;
    padding: 4px 8px 6px;
    border-bottom: 1px solid var(--ui-border-soft, #e5ecf2);
  }

  .sb-chip {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    height: 22px;
    padding: 0 7px;
    border: 1px solid var(--ui-border, #d2dce6);
    border-radius: 999px;
    background: var(--ui-surface-elevated, #fff);
    color: var(--ui-text-muted, #475569);
    font-size: 11px;
    cursor: pointer;
  }

  .sb-chip.active {
    background: #1d4ed8;
    border-color: #1d4ed8;
    color: #fff;
    font-weight: 600;
  }

  .sb-swatch {
    width: 8px;
    height: 8px;
    border-radius: 999px;
    box-shadow: inset 0 0 0 1px rgba(0, 0, 0, 0.2);
  }

  .sb-list {
    flex: 1 1 0;
    min-height: 0;
    overflow-y: auto;
    padding: 6px;
    display: flex;
    flex-direction: column;
    gap: 2px;
  }

  .sb-empty {
    margin: 18px 8px;
    text-align: center;
    font-size: 12px;
    color: var(--ui-text-muted, #64748b);
  }

  .sb-row {
    display: flex;
    align-items: center;
    gap: 7px;
    width: 100%;
    min-height: 28px;
    padding: 4px 8px;
    border: 1px solid transparent;
    border-radius: 6px;
    background: transparent;
    color: var(--ui-text, #1e293b);
    font-size: 12.5px;
    text-align: left;
    cursor: pointer;
    box-sizing: border-box;
  }

  .sb-row:hover:not(:disabled) {
    background: var(--ui-hover, #e8f0f7);
  }

  .sb-row.active {
    background: var(--ui-accent-soft, #e6f4ea);
    border-color: rgba(19, 115, 51, 0.28);
    color: var(--ui-accent-strong, #137333);
    font-weight: 600;
  }

  .sb-dot {
    width: 8px;
    height: 8px;
    border-radius: 999px;
    border: 1.5px solid #94a3b8;
    background: transparent;
    flex: none;
  }

  .sb-dot.is-done {
    box-shadow: inset 0 0 0 1px rgba(255, 255, 255, 0.35);
  }

  .sb-name {
    flex: 1 1 0;
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }

  .sb-badge {
    flex: none;
    padding: 1px 5px;
    border-radius: 999px;
    background: #fff0cc;
    color: #854d00;
    font-size: 10.5px;
    font-weight: 700;
  }

  .sb-foot {
    padding: 8px;
    border-top: 1px solid var(--ui-border, #d8e1ea);
    background: var(--ui-surface-elevated, #fff);
    display: grid;
    gap: 8px;
  }

  .sb-progress {
    display: grid;
    gap: 4px;
  }

  .sb-progress-row {
    display: flex;
    justify-content: space-between;
    font-size: 11px;
    color: var(--ui-text-muted, #475569);
  }

  .sb-bar {
    height: 5px;
    border-radius: 999px;
    background: var(--ui-border-soft, #e2e8f0);
    overflow: hidden;
  }

  .sb-bar-fill {
    height: 100%;
    border-radius: 999px;
    background: #16a34a;
    transition: width 0.2s ease;
  }

  .sb-pdf-stat {
    font-size: 11px;
    color: var(--ui-text-muted, #64748b);
  }

  .sb-actions {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 4px;
  }

  .sb-actions button {
    height: 26px;
    padding: 0 6px;
    border: 1px solid var(--ui-border, #cfd9e3);
    border-radius: 5px;
    background: var(--ui-surface, #f8fafc);
    color: var(--ui-text, #1f2d3d);
    font-size: 11px;
    font-weight: 600;
    cursor: pointer;
  }

  .sb-actions button:hover:not(:disabled) {
    background: var(--ui-hover, #e8f0f7);
    border-color: #93b4d0;
  }

  .sb-actions button:disabled {
    opacity: 0.45;
    cursor: default;
  }
</style>
