<script>
  import { letters } from '../grid-model.js';

  export let axisMenu = null;
  export let region = { r1: 1, c1: 1, r2: 1, c2: 1 };
  export let colReason = '';
  export let rowReason = '';
  export let rowError = '';
  export let status = '';
  export let working = false;
  export let onaction = () => {};

  $: isCol = axisMenu?.kind === 'col';
  $: axisReason = isCol ? colReason : rowReason;
</script>

{#if axisMenu}
  <div
    class="row-menu"
    role="menu"
    aria-label={isCol ? 'Thao tác cột' : 'Thao tác hàng'}
    style:left={axisMenu.x + 'px'}
    style:top={axisMenu.y + 'px'}
  >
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
    background: var(--bg-elevated);
    color: var(--text-primary);
    border: 1px solid var(--border-menu);
    border-radius: 7px;
    box-shadow: var(--shadow-menu);
    display: grid;
    gap: 2px;
  }

  .row-menu-head {
    font-size: 11px;
    font-weight: 600;
    color: var(--text-muted);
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

  .row-menu button:hover:not(:disabled) {
    background: var(--bg-hover-strong);
  }

  .row-menu button.danger:not(:disabled) {
    color: var(--danger-text);
  }

  .row-menu button.danger:hover:not(:disabled) {
    background: var(--danger-hover-bg);
  }

  .row-menu hr {
    border: 0;
    border-top: 1px solid var(--border-divider);
    margin: 3px 2px;
  }

  .row-menu-note {
    margin: 3px 6px 4px;
    font-size: 11.5px;
    color: var(--text-muted);
    white-space: normal;
    line-height: 1.35;
  }

  .row-menu-note.err {
    color: var(--danger-text);
  }
</style>
