<script>
  import { letters } from '../grid-model.js';

  export let axisMenu = null;
  export let region = { r1: 1, c1: 1, r2: 1, c2: 1 };
  export let colReason = '';
  export let rowReason = '';
  export let rowError = '';
  export let status = '';
  export let working = false;
  export let hasNote = false;
  export let cellAddr = '';
  export let canAnnotate = true;
  export let editDisabled = false;
  export let canHideCols = false;
  export let adjacentHidden = [];
  export let allHidden = [];
  export let canMovePrev = false;
  export let canMoveNext = false;
  export let onaction = () => {};
  export let onhidecols = () => {};
  export let onshowcols = () => {};
  export let onmoveaxis = () => {};
  export let oncomment = () => {};
  export let onnote = () => {};
  export let ondeletenote = () => {};

  function formatCols(cols) {
    if (!cols?.length) return '';
    if (cols.length === 1) return letters(cols[0]);
    if (cols.length <= 3) return cols.map(letters).join(', ');
    return `${letters(cols[0])}–${letters(cols[cols.length - 1])}`;
  }

  $: isCol = axisMenu?.kind === 'col';
  $: isCell = axisMenu?.cell === true;
  $: axisReason = isCol ? colReason : rowReason;
</script>

{#if axisMenu}
  <div
    class="row-menu"
    role="menu"
    aria-label={isCell ? 'Thao tác ô' : isCol ? 'Thao tác cột' : 'Thao tác hàng'}
    style:left={axisMenu.x + 'px'}
    style:top={axisMenu.y + 'px'}
  >
    {#if isCell}
      <div class="row-menu-head">Ô {cellAddr}</div>
      <button
        type="button"
        role="menuitem"
        disabled={!canAnnotate || working}
        on:click={oncomment}
      >
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M2.5 3.5A1 1 0 0 1 3.5 2.5H12.5A1 1 0 0 1 13.5 3.5V10.5A1 1 0 0 1 12.5 11.5H6L3 14V11.5H3.5A1 1 0 0 1 2.5 10.5Z" />
          <path d="M8 5V9M6 7H10" />
        </svg>
        <span class="menu-label">Nhận xét</span>
        <kbd>Ctrl+Alt+M</kbd>
      </button>
      <button
        type="button"
        role="menuitem"
        disabled={!canAnnotate || working}
        on:click={onnote}
      >
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M3 2.5H13V10.2L10.2 13.5H3Z" />
          <path d="M10 13.5V10.5H13M5.5 6H10.5M5.5 8.5H8.5" />
        </svg>
        <span class="menu-label">{hasNote ? 'Sửa ghi chú' : 'Chèn ghi chú'}</span>
        <kbd>Shift+F2</kbd>
      </button>
      {#if hasNote}
        <button
          type="button"
          class="danger"
          role="menuitem"
          disabled={!canAnnotate || working}
          on:click={ondeletenote}
        >
          <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M4.5 4.5L11.5 11.5M11.5 4.5L4.5 11.5" />
          </svg>
          <span class="menu-label">Xóa ghi chú</span>
        </button>
      {/if}
      <hr />
    {/if}
    <div class="row-menu-head">
      {#if isCol}
        {colReason
          ? 'Thao tác cột'
          : region.c1 === region.c2
            ? 'Cột ' + letters(region.c1)
            : 'Các cột ' + letters(region.c1) + '–' + letters(region.c2)}
      {:else}
        {rowReason
          ? 'Thao tác hàng'
          : region.r1 === region.r2
            ? 'Hàng ' + region.r1
            : 'Các hàng ' + region.r1 + '–' + region.r2}
      {/if}
    </div>
    <button
      type="button"
      role="menuitem"
      disabled={!!axisReason || working}
      on:click={() => onaction(axisMenu.kind, 'before')}
    >
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        {#if isCol}
          <rect x="9" y="2.5" width="4.5" height="11" rx="0.5" />
          <line x1="4.5" y1="2.5" x2="4.5" y2="7.5" />
          <path d="M2 11.5H7M4.5 9V14" />
        {:else}
          <rect x="2.5" y="9" width="11" height="4.5" rx="0.5" />
          <line x1="2.5" y1="4.5" x2="7.5" y2="4.5" />
          <path d="M11.5 2V7M9 4.5H14" />
        {/if}
      </svg>
      <span>{isCol ? 'Chèn cột bên trái' : 'Chèn hàng phía trên'}</span>
    </button>
    <button
      type="button"
      role="menuitem"
      disabled={!!axisReason || working}
      on:click={() => onaction(axisMenu.kind, 'after')}
    >
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        {#if isCol}
          <rect x="2.5" y="2.5" width="4.5" height="11" rx="0.5" />
          <line x1="11.5" y1="2.5" x2="11.5" y2="7.5" />
          <path d="M9 11.5H14M11.5 9V14" />
        {:else}
          <rect x="2.5" y="2.5" width="11" height="4.5" rx="0.5" />
          <line x1="2.5" y1="11.5" x2="7.5" y2="11.5" />
          <path d="M11.5 9V14M9 11.5H14" />
        {/if}
      </svg>
      <span>{isCol ? 'Chèn cột bên phải' : 'Chèn hàng phía dưới'}</span>
    </button>
    {#if isCol}
      <hr />
      <button
        type="button"
        role="menuitem"
        disabled={editDisabled || working || !canHideCols}
        on:click={() => {
          const cols = [];
          for (let c = region.c1; c <= region.c2; c++) cols.push(c);
          onhidecols(cols);
        }}
      >
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true">
          <path d="M2 8s2.2-4 6-4 6 4 6 4-2.2 4-6 4-6-4-6-4Z" />
          <path d="M3 13L13 3" />
        </svg>
        <span>Ẩn cột {region.c1 === region.c2 ? letters(region.c1) : `${letters(region.c1)}–${letters(region.c2)}`}</span>
      </button>
      {#if adjacentHidden.length}
        <button
          type="button"
          role="menuitem"
          disabled={editDisabled || working}
          on:click={() => onshowcols(adjacentHidden)}
        >
          <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true">
            <path d="M2 8s2.2-4 6-4 6 4 6 4-2.2 4-6 4-6-4-6-4Z" />
            <circle cx="8" cy="8" r="1.8" />
          </svg>
          <span>Hiện cột {formatCols(adjacentHidden)}</span>
        </button>
      {/if}
      {#if allHidden.length && allHidden.length > adjacentHidden.length}
        <button
          type="button"
          role="menuitem"
          disabled={editDisabled || working}
          on:click={() => onshowcols(allHidden)}
        >
          <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true">
            <path d="M2 8s2.2-4 6-4 6 4 6 4-2.2 4-6 4-6-4-6-4Z" />
            <circle cx="8" cy="8" r="1.8" />
          </svg>
          <span>Hiện tất cả cột ẩn ({allHidden.length})</span>
        </button>
      {/if}
    {/if}
    <hr />
    <button
      type="button"
      role="menuitem"
      disabled={!!axisReason || working || !canMovePrev}
      on:click={() => onmoveaxis(axisMenu.kind, -1)}
    >
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        {#if isCol}
          <path d="M10 3L5 8l5 5" />
        {:else}
          <path d="M3 10l5-5 5 5" />
        {/if}
      </svg>
      <span>{isCol ? 'Di chuyển sang trái' : 'Di chuyển lên trên'}</span>
    </button>
    <button
      type="button"
      role="menuitem"
      disabled={!!axisReason || working || !canMoveNext}
      on:click={() => onmoveaxis(axisMenu.kind, 1)}
    >
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        {#if isCol}
          <path d="M6 3l5 5-5 5" />
        {:else}
          <path d="M3 6l5 5 5-5" />
        {/if}
      </svg>
      <span>{isCol ? 'Di chuyển sang phải' : 'Di chuyển xuống dưới'}</span>
    </button>
    <button
      type="button"
      role="menuitem"
      disabled={!!axisReason || working || (!canMovePrev && !canMoveNext)}
      on:click={() => onmoveaxis(axisMenu.kind, 'prompt')}
    >
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <path d="M5 3v10M5 3L3 5M5 3l2 2M11 3v10M11 13l-2-2M11 13l2-2" />
      </svg>
      <span>{isCol ? 'Di chuyển tới cột…' : 'Di chuyển tới hàng…'}</span>
    </button>
    <hr />
    <button
      type="button"
      class="danger"
      role="menuitem"
      disabled={!!axisReason || working}
      on:click={() => onaction(axisMenu.kind, 'delete')}
    >
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        {#if isCol}
          <rect x="5.5" y="2" width="5" height="8.5" rx="0.5" />
          <path d="M6.3 12L9.7 14.6M9.7 12L6.3 14.6" />
        {:else}
          <rect x="2" y="5.5" width="8.5" height="5" rx="0.5" />
          <path d="M12 6.3L14.6 9.7M14.6 6.3L12 9.7" />
        {/if}
      </svg>
      <span>{isCol ? 'Xóa cột đã chọn' : 'Xóa hàng đã chọn'}</span>
    </button>
    {#if rowError}
      <p class="row-menu-note err" role="alert">{rowError}</p>
    {:else if axisReason || working}
      <p class="row-menu-note" role="status">{axisReason || status}</p>
    {/if}
  </div>
{/if}

<style>
  .row-menu {
    position: fixed;
    z-index: 40;
    min-width: 210px;
    max-width: 260px;
    padding: 4px;
    background: #fff;
    border: 1px solid #bbcbd8;
    border-radius: 7px;
    box-shadow: 0 8px 26px #1c283e29;
    display: grid;
    gap: 2px;
  }

  .row-menu-head {
    font-size: 11px;
    font-weight: 600;
    color: #52667a;
    padding: 4px 8px 3px;
  }

  .row-menu button {
    display: flex;
    align-items: center;
    gap: 8px;
    height: 28px;
    border: 0;
    border-radius: 5px;
    padding: 0 8px;
    text-align: left;
    font-size: 12.5px;
    background: transparent;
  }

  .menu-label {
    flex: 1;
  }

  .row-menu kbd {
    font: 11px system-ui, sans-serif;
    color: #6c8092;
  }

  .row-menu button:hover:not(:disabled) {
    background: #e6f0f7;
  }

  .row-menu button.danger:not(:disabled) {
    color: #a1281d;
  }

  .row-menu button.danger:hover:not(:disabled) {
    background: #fdf1f0;
  }

  .row-menu hr {
    border: 0;
    border-top: 1px solid #e3eaef;
    margin: 3px 2px;
  }

  .row-menu-note {
    margin: 3px 6px 4px;
    font-size: 11.5px;
    color: #5a6e7f;
    white-space: normal;
    line-height: 1.35;
  }

  .row-menu-note.err {
    color: #91291a;
  }
</style>
