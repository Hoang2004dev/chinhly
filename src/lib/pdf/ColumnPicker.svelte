<script>
  import { letters } from '../grid-model.js';
  import ToolPopover from '../ui/ToolPopover.svelte';

  export let column = 0;
  export let selectedColumns = [];
  export let maxCol = 8;
  /** Tên cột đọc từ hàng tiêu đề, theo thứ tự A, B, C… */
  export let headings = [];
  export let open = false;
  export let onopen = () => {};
  export let onchange = () => {};

  const CONTENT = [2, 3, 4, 5, 6];

  $: colChoices = Array.from({ length: Math.min(512, Math.max(8, maxCol)) }, (_, i) => i + 1);
  $: pickedCols = Array.isArray(selectedColumns) ? selectedColumns : [];
  $: activeCols = column === -2 ? pickedCols : column === -1 ? Array.from({ length: Math.min(8, maxCol) }, (_, i) => i + 1) : column > 0 ? [column] : [];
  $: pickedSet = new Set(activeCols);
  $: isContent = column === -2 && pickedCols.join() === CONTENT.join();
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

  function toggleColumn(colIndex) {
    const base = activeCols;
    const next = base.includes(colIndex)
      ? base.filter((x) => x !== colIndex)
      : [...base, colIndex].sort((a, b) => a - b);
    pickAll(next);
  }

  function pickAll(columns) {
    onchange({ column: -2, columns });
  }
</script>

<ToolPopover
  boxed
  text={'Cột: ' + summary}
  caret
  label="Chọn cột chữ nổi"
  title={column === -2 && pickedCols.length
    ? 'Các cột đã chọn: ' + pickedCols.map(letters).join(', ')
    : 'Chọn vùng cột Excel cần dò'}
  bind:open
  {onopen}
>
    <div class="col-menu">
      <div class="col-quick" role="group" aria-label="Chọn nhanh">
        <button type="button" aria-pressed={isContent} title="Số ký hiệu, ngày tháng, trích yếu, tác giả, tờ số" on:click={() => pickAll(CONTENT)}>Nội dung B–F</button>
        <button type="button" aria-pressed={column === -1} on:click={() => onchange({ column: -1 })}>Cả hàng A–H</button>
        <button type="button" aria-pressed={column === 0} title="Tự lấy cột đánh dấu cuối bảng" on:click={() => onchange({ column: 0 })}>Tự động</button>
      </div>
      <div class="col-list" role="group" aria-label="Danh sách cột">
        {#each colChoices as c}
          {@const checked = pickedSet.has(c)}
          <label class="col-check" class:active={checked} title={'Cột ' + letters(c) + (headings[c - 1] ? ' · ' + headings[c - 1] : '')}>
            <input type="checkbox" {checked} on:change={() => toggleColumn(c)} />
            <b>{letters(c)}</b>
            <span>{headings[c - 1] || ''}</span>
          </label>
        {/each}
      </div>
    </div>
</ToolPopover>

<style>
  .col-menu {
    display: grid;
    gap: 6px;
    width: min(288px, 80vw);
    padding: 7px;
  }

  .col-quick {
    display: flex;
    flex-wrap: wrap;
    gap: 4px;
  }

  .col-quick button {
    flex: 1 1 auto;
    height: 26px;
    padding: 0 7px;
    font-size: var(--fs);
  }

  .col-quick button[aria-pressed='true'] {
    background: var(--ui-accent-soft);
    border-color: var(--ui-accent-line);
    color: var(--ui-accent-hover);
    font-weight: 600;
  }

  .col-list {
    display: grid;
    gap: 2px;
    max-height: 250px;
    overflow: auto;
  }

  .col-list b {
    flex: none;
    width: 20px;
    text-align: center;
  }

  .col-list span {
    flex: 1;
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }

  .col-menu label.col-check {
    display: flex;
    align-items: center;
    gap: 4px;
    height: 25px;
    padding: 0 6px;
    border: 1px solid transparent;
    border-radius: 4px;
    background: var(--ui-surface);
    cursor: pointer;
    font-size: var(--fs);
    color: var(--ui-text);
    user-select: none;
  }

  .col-menu label.col-check:hover {
    background: var(--ui-hover);
    border-color: var(--ui-accent-line);
  }

  .col-menu label.col-check.active {
    background: var(--ui-accent-soft);
    border-color: var(--ui-accent-line);
    color: var(--ui-accent-hover);
    font-weight: 600;
  }

  .col-menu label.col-check input {
    width: auto;
    margin: 0;
    accent-color: var(--ui-accent-hover);
    cursor: pointer;
  }
</style>
