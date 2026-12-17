<script>
  import { letters } from '../grid-model.js';
  import { shouldAlignRight } from '../ui/popover.js';

  export let column = 0;
  export let selectedColumns = [];
  export let maxCol = 8;
  export let open = false;
  export let containerSelector = '.pdf-pane';
  export let onopen = () => {};
  export let onchange = () => {};

  let wrapEl;
  let alignRight = false;

  $: colChoices = Array.from({ length: Math.min(512, Math.max(8, maxCol)) }, (_, i) => i + 1);
  $: pickedCols = Array.isArray(selectedColumns) ? selectedColumns : [];
  $: pickedSet = new Set(column === -2 ? pickedCols : []);
  $: summary = formatSummary(column, pickedCols);

  function formatSummary(col, list) {
    if (col === -1) return 'A:H';
    if (col === -2) {
      if (!list.length) return 'Chưa chọn';
      return list.length <= 4
        ? list.map(letters).join(', ')
        : list.slice(0, 3).map(letters).join(', ') + ' +' + (list.length - 3);
    }
    return col === 0 ? 'Tự động' : letters(col);
  }

  function toggleMenu() {
    if (open) {
      open = false;
      return;
    }
    onopen();
    alignRight = shouldAlignRight(wrapEl, containerSelector, 230);
    open = true;
  }

  function toggleColumn(colIndex) {
    const base = column === -2 ? pickedCols : column > 0 ? [column] : [];
    const next = base.includes(colIndex)
      ? base.filter((x) => x !== colIndex)
      : [...base, colIndex].sort((a, b) => a - b);
    onchange({ column: -2, columns: next });
  }
</script>

<svelte:window
  on:pointerdown={(e) => {
    if (open && wrapEl && !wrapEl.contains(e.target)) open = false;
  }}
  on:keydown={(e) => {
    if (e.key === 'Escape' && open) {
      open = false;
      e.stopPropagation();
    }
  }}
  on:blur={() => {
    open = false;
  }}
/>

<div class="col-picker-wrap" bind:this={wrapEl}>
  <button
    type="button"
    class="col-trigger"
    class:pressed={open}
    aria-label="Cột chữ nổi"
    aria-expanded={open}
    aria-haspopup="dialog"
    title={column === -2 && pickedCols.length
      ? 'Các cột đã chọn: ' + pickedCols.map(letters).join(', ')
      : 'Chọn vùng cột Excel cần dò'}
    on:click={toggleMenu}
  >
    <span>Cột: <b>{summary}</b></span>
    <span class="caret" aria-hidden="true">{open ? '▴' : '▾'}</span>
  </button>

  {#if open}
    <div class="col-menu" class:align-right={alignRight} role="dialog" aria-label="Chọn cột chữ nổi">
      <button
        type="button"
        class="col-opt"
        aria-pressed={column === -1}
        on:click={() => {
          onchange({ column: -1 });
          open = false;
        }}
      >
        <span>Cả hàng A:H</span>
        <span>{column === -1 ? '✓' : ''}</span>
      </button>
      <hr />
      <div class="col-multi-head">
        <button
          type="button"
          class="col-opt"
          aria-pressed={column === -2}
          on:click={() =>
            onchange({
              column: -2,
              columns: pickedCols.length ? pickedCols : column > 0 ? [column] : []
            })}
        >
          <span>Chọn nhiều cột</span>
          <span>{column === -2 ? '✓' : ''}</span>
        </button>
        {#if column === -2 && pickedCols.length}
          <button
            type="button"
            class="col-clear"
            on:click={() => onchange({ column: -2, columns: [] })}
          >Bỏ chọn</button>
        {/if}
      </div>
      <div class="col-grid" role="group" aria-label="Danh sách cột">
        {#each colChoices as c}
          {@const checked = column === -2 && pickedSet.has(c)}
          <label
            class="col-check"
            class:active={checked}
            title={'Cột ' + letters(c) + (c === 8 ? ' · Mã kèm theo' : c === 4 ? ' · Trích yếu' : '')}
          >
            <input type="checkbox" {checked} on:change={() => toggleColumn(c)} />
            <span>{letters(c)}</span>
          </label>
        {/each}
      </div>
    </div>
  {/if}
</div>

<style>
  .col-picker-wrap {
    position: relative;
    display: inline-flex;
    align-items: center;
  }

  .col-trigger {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    height: 26px;
    padding: 0 8px;
    font-size: 12px;
  }

  .col-trigger.pressed {
    background: var(--green-soft-bg);
    border-color: var(--green-soft-border);
    color: var(--green-soft-text);
    font-weight: 600;
  }

  .col-trigger b {
    font-weight: 600;
    color: var(--text-primary);
  }

  .col-trigger .caret {
    font-size: 10px;
    opacity: 0.75;
  }

  .col-menu {
    position: absolute;
    top: calc(100% + 5px);
    left: 0;
    z-index: 26;
    display: grid;
    gap: 6px;
    width: 228px;
    padding: 7px;
    background: var(--bg-elevated);
    color: var(--text-primary);
    border: 1px solid var(--border-menu);
    border-radius: 7px;
    box-shadow: var(--shadow-menu);
  }

  .col-menu.align-right {
    left: auto;
    right: 0;
  }

  .col-menu hr {
    margin: 0;
  }

  .col-menu button.col-opt {
    display: flex;
    align-items: center;
    justify-content: space-between;
    width: 100%;
    height: 26px;
    padding: 0 8px;
    border: 0;
    border-radius: 4px;
    text-align: left;
    font-size: 12px;
    background: transparent;
  }

  .col-menu button.col-opt:hover {
    background: var(--bg-hover);
  }

  .col-menu button.col-opt[aria-pressed='true'] {
    background: var(--green-soft-bg);
    color: var(--green-soft-text);
    font-weight: 600;
  }

  .col-multi-head {
    display: flex;
    align-items: center;
    gap: 4px;
  }

  .col-multi-head .col-opt {
    flex: 1;
  }

  .col-menu button.col-clear {
    height: 24px;
    padding: 0 6px;
    border: 0;
    font-size: 11px;
    color: var(--text-muted);
    background: transparent;
  }

  .col-grid {
    display: grid;
    grid-template-columns: repeat(4, minmax(0, 1fr));
    gap: 4px;
    max-height: 190px;
    overflow: auto;
    padding-top: 2px;
  }

  .col-menu label.col-check {
    display: flex;
    align-items: center;
    gap: 4px;
    height: 25px;
    padding: 0 6px;
    border: 1px solid var(--border-control);
    border-radius: 4px;
    background: var(--bg-elevated);
    cursor: pointer;
    font-size: 12px;
    color: var(--text-primary);
    user-select: none;
  }

  .col-menu label.col-check:hover {
    background: var(--bg-hover);
    border-color: var(--border-hover);
  }

  .col-menu label.col-check.active {
    background: var(--green-soft-bg);
    border-color: var(--green-soft-border);
    color: var(--green-soft-text);
    font-weight: 600;
  }

  .col-menu label.col-check input {
    width: auto;
    margin: 0;
    accent-color: var(--green-solid);
    cursor: pointer;
  }
</style>
