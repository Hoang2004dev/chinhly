<script>
  import { tick } from 'svelte';
  import { isCatalogCodeTabName, sortCatalogSheetIds } from '../sheet-sort.js';

  export let open = false;
  export let sheets = [];
  export let isGoogle = false;
  export let onapply = async () => {};
  export let onclose = () => {};

  let dialog;
  let direction = 'asc';
  let textPlacement = 'start';
  let sortTextTabs = false;
  let manualMode = false;
  let draftIds = [];
  let filterText = '';
  let applying = false;
  let errorText = '';
  let draggingId = '';
  let dragOverId = '';
  let wasOpen = false;

  $: visibleSheets = (Array.isArray(sheets) ? sheets : []).filter(s => s && s.visible !== false && s.worksheet !== false);
  $: hiddenCount = (Array.isArray(sheets) ? sheets.length : 0) - visibleSheets.length;
  $: originalIds = visibleSheets.map(s => s.id);
  $: sheetById = new Map(visibleSheets.map((s, idx) => [s.id, { ...s, origPos: idx + 1, isCode: isCatalogCodeTabName(s.name) }]));
  $: textCount = visibleSheets.filter(s => !isCatalogCodeTabName(s.name)).length;
  $: codeCount = visibleSheets.length - textCount;
  $: changedCount = draftIds.reduce((acc, id, idx) => acc + (id !== originalIds[idx] ? 1 : 0), 0);
  $: needle = filterText.trim().toLowerCase();
  $: visibleDraftRows = draftIds
    .map((id, idx) => {
      const meta = sheetById.get(id);
      return meta ? { ...meta, nextPos: idx + 1, listIndex: idx } : null;
    })
    .filter(row => row && (!needle || row.name.toLowerCase().includes(needle)));

  $: if (dialog) {
    if (open && !wasOpen) {
      wasOpen = true;
      errorText = '';
      filterText = '';
      manualMode = false;
      direction = 'asc';
      textPlacement = 'start';
      sortTextTabs = false;
      recomputePreset();
      if (!dialog.open) dialog.showModal();
      tick().then(() => dialog?.focus?.());
    } else if (!open && wasOpen) {
      wasOpen = false;
      if (dialog.open) dialog.close();
    }
  }

  function recomputePreset() {
    manualMode = false;
    draftIds = sortCatalogSheetIds(visibleSheets, { direction, textPlacement, sortTextTabs });
  }

  function chooseDirection(next) {
    direction = next;
    recomputePreset();
  }

  function chooseTextPlacement(next) {
    textPlacement = next;
    recomputePreset();
  }

  function resetToOriginal() {
    manualMode = true;
    draftIds = [...originalIds];
    errorText = '';
  }

  function moveIndex(fromIdx, toIdx) {
    if (fromIdx < 0 || fromIdx >= draftIds.length || toIdx < 0 || toIdx >= draftIds.length || fromIdx === toIdx) return;
    const next = [...draftIds];
    const [picked] = next.splice(fromIdx, 1);
    next.splice(toIdx, 0, picked);
    draftIds = next;
    manualMode = true;
  }

  function handleDragStart(e, id) {
    if (applying) return;
    draggingId = id;
    if (e.dataTransfer) {
      e.dataTransfer.effectAllowed = 'move';
      e.dataTransfer.setData('text/plain', id);
    }
  }

  function handleDragOver(e, id) {
    if (!draggingId || draggingId === id || applying) return;
    e.preventDefault();
    dragOverId = id;
  }

  function handleDrop(e, targetId) {
    e.preventDefault();
    const srcId = draggingId || e.dataTransfer?.getData('text/plain');
    draggingId = '';
    dragOverId = '';
    if (!srcId || srcId === targetId || applying) return;
    const fromIdx = draftIds.indexOf(srcId);
    const toIdx = draftIds.indexOf(targetId);
    moveIndex(fromIdx, toIdx);
  }

  function handleDragEnd() {
    draggingId = '';
    dragOverId = '';
  }

  async function submitApply() {
    if (applying || changedCount === 0) return;
    applying = true;
    errorText = '';
    try {
      await onapply([...draftIds], { direction: manualMode ? 'custom' : direction, textPlacement });
      onclose();
    } catch (e) {
      errorText = String(e?.message || e);
    } finally {
      applying = false;
    }
  }
</script>

<dialog
  bind:this={dialog}
  class="sort-dialog"
  aria-labelledby="sheet-sort-title"
  on:cancel={e => { e.preventDefault(); if (!applying) onclose(); }}
>
  <div class="dlg-head">
    <div>
      <h2 id="sheet-sort-title">Sắp xếp tab nâng cao</h2>
      <p class="sub-info">
        {visibleSheets.length} tab hiển thị ({textCount} tab chữ · {codeCount} tab mã){hiddenCount > 0 ? ` · ${hiddenCount} tab ẩn giữ nguyên khe gốc` : ''}
      </p>
    </div>
    <button type="button" class="close-x" disabled={applying} aria-label="Đóng" on:click={onclose}>✕</button>
  </div>

  <div class="controls-grid">
    <fieldset class="ctrl-box" disabled={applying}>
      <legend>Thứ tự sắp xếp</legend>
      <div class="btn-group">
        <button type="button" class:selected={!manualMode && direction === 'asc'} on:click={() => chooseDirection('asc')}>
          Tăng dần (chuẩn mã)
        </button>
        <button type="button" class:selected={!manualMode && direction === 'desc'} on:click={() => chooseDirection('desc')}>
          Giảm dần (Z → A)
        </button>
        <button type="button" class:selected={!manualMode && direction === 'reverse'} on:click={() => chooseDirection('reverse')}>
          Đảo ngược hiện tại
        </button>
      </div>
      {#if manualMode}
        <div class="manual-badge">Đang ở chế độ chỉnh tay thứ tự xem trước</div>
      {/if}
    </fieldset>

    <fieldset class="ctrl-box" disabled={applying}>
      <legend>Tab chữ (DANH MỤC, Tổng hợp…)</legend>
      <div class="btn-group">
        <button type="button" class:selected={textPlacement === 'start'} on:click={() => chooseTextPlacement('start')}>
          Giữ ở đầu
        </button>
        <button type="button" class:selected={textPlacement === 'end'} on:click={() => chooseTextPlacement('end')}>
          Đẩy xuống cuối
        </button>
        <button type="button" class:selected={textPlacement === 'mixed'} on:click={() => chooseTextPlacement('mixed')}>
          Xếp chung tất cả
        </button>
      </div>
      {#if textPlacement !== 'mixed' && !manualMode && direction !== 'reverse' && textCount > 1}
        <label class="text-sort-opt">
          <input type="checkbox" bind:checked={sortTextTabs} on:change={recomputePreset} />
          <span>Sắp xếp A → Z trong nhóm tab chữ</span>
        </label>
      {/if}
    </fieldset>
  </div>

  <div class="preview-toolbar">
    <input
      type="search"
      class="filter-input"
      placeholder="Lọc nhanh tên tab trong xem trước…"
      bind:value={filterText}
      disabled={applying}
    />
    <span class="diff-summary" class:has-changes={changedCount > 0}>
      {changedCount > 0 ? `${changedCount} tab đổi vị trí` : 'Chưa có thay đổi vị trí'}
    </span>
    <button type="button" class="mini" disabled={applying || changedCount === 0} on:click={resetToOriginal}>
      Khôi phục thứ tự đang mở
    </button>
  </div>

  <div class="preview-list" role="list" aria-label="Xem trước thứ tự tab (có thể kéo thả hoặc bấm nút di chuyển)">
    {#each visibleDraftRows as row (row.id)}
      <div
        class="preview-row"
        class:moved={row.origPos !== row.nextPos}
        class:drag-over={dragOverId === row.id}
        role="listitem"
        draggable={!applying}
        on:dragstart={e => handleDragStart(e, row.id)}
        on:dragover={e => handleDragOver(e, row.id)}
        on:drop={e => handleDrop(e, row.id)}
        on:dragend={handleDragEnd}
      >
        <span class="drag-grip" aria-hidden="true" title="Kéo để đổi vị trí">⋮⋮</span>
        <span class="pos-num">#{row.nextPos}</span>
        <span class="kind-pill" class:is-text={!row.isCode}>{row.isCode ? 'Mã' : 'Chữ'}</span>
        <strong class="tab-title" title={row.name}>{row.name}</strong>
        {#if row.origPos !== row.nextPos}
          <span class="move-delta" title={`Vị trí cũ #${row.origPos} → mới #${row.nextPos}`}>#{row.origPos} → #{row.nextPos}</span>
        {/if}
        <div class="row-actions">
          <button type="button" class="mini" disabled={applying || row.listIndex === 0} title="Đưa lên đầu" on:click={() => moveIndex(row.listIndex, 0)}>⤒</button>
          <button type="button" class="mini" disabled={applying || row.listIndex === 0} title="Lên 1 vị trí" on:click={() => moveIndex(row.listIndex, row.listIndex - 1)}>↑</button>
          <button type="button" class="mini" disabled={applying || row.listIndex === draftIds.length - 1} title="Xuống 1 vị trí" on:click={() => moveIndex(row.listIndex, row.listIndex + 1)}>↓</button>
          <button type="button" class="mini" disabled={applying || row.listIndex === draftIds.length - 1} title="Đưa xuống cuối" on:click={() => moveIndex(row.listIndex, draftIds.length - 1)}>⤓</button>
        </div>
      </div>
    {:else}
      <div class="empty-note">Không tìm thấy tab khớp bộ lọc.</div>
    {/each}
  </div>

  {#if errorText}<p class="err-box" role="alert">{errorText}</p>{/if}

  <div class="dlg-foot">
    <span class="foot-hint">
      {isGoogle ? 'Đồng bộ lên Google Sheets trong 1 bước an toàn.' : 'Hỗ trợ Ctrl+Z hoàn tác, Ctrl+S để lưu.'}
    </span>
    <div class="foot-btns">
      <button type="button" disabled={applying} on:click={onclose}>Hủy</button>
      <button type="button" class="primary" disabled={applying || changedCount === 0} on:click={submitApply}>
        {applying ? 'Đang sắp xếp…' : `Áp dụng thứ tự (${changedCount} tab đổi)`}
      </button>
    </div>
  </div>
</dialog>

<style>
  .sort-dialog {
    width: min(740px, 95vw);
    max-width: 95vw;
    max-height: 90dvh;
    display: flex;
    flex-direction: column;
    gap: 10px;
    padding: 16px 18px;
  }
  .dlg-head {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 10px;
  }
  .dlg-head h2 {
    margin: 0;
    font-size: 17px;
    color: #1f3b2e;
  }
  .sub-info {
    margin: 2px 0 0;
    font-size: 12px;
    color: #546978;
  }
  .close-x {
    min-width: 28px;
    height: 28px;
    padding: 0;
    border-color: transparent;
    background: transparent;
    font-size: 15px;
  }
  .controls-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(290px, 1fr));
    gap: 10px;
  }
  .ctrl-box {
    border: 1px solid #d7e1e7;
    border-radius: 6px;
    padding: 7px 10px 9px;
    margin: 0;
  }
  .ctrl-box legend {
    font-size: 11.5px;
    font-weight: 600;
    color: #3f5768;
    padding: 0 5px;
  }
  .btn-group {
    display: flex;
    flex-wrap: wrap;
    gap: 5px;
  }
  .btn-group button {
    font-size: 12px;
    padding: 4px 9px;
    border-radius: 5px;
  }
  .btn-group button.selected {
    background: #dff0e6;
    border-color: #7fb098;
    color: #184f3b;
    font-weight: 650;
  }
  .manual-badge {
    margin-top: 6px;
    font-size: 11.5px;
    color: #1e5784;
    font-weight: 600;
  }
  .text-sort-opt {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    margin-top: 7px;
    font-size: 12px;
    cursor: pointer;
  }
  .preview-toolbar {
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
  }
  .filter-input {
    flex: 1;
    min-width: 180px;
    height: 29px;
    padding: 3px 9px;
    font-size: 12.5px;
  }
  .diff-summary {
    font-size: 12px;
    color: #607482;
  }
  .diff-summary.has-changes {
    color: #1b5c43;
    font-weight: 650;
  }
  .mini {
    font-size: 11.5px;
    padding: 2px 7px;
    height: 25px;
  }
  .preview-list {
    flex: 1;
    min-height: 180px;
    max-height: 44dvh;
    overflow: auto;
    border: 1px solid #d7e1e7;
    border-radius: 6px;
    background: #fbfcfd;
  }
  .preview-row {
    display: flex;
    align-items: center;
    gap: 7px;
    padding: 5px 9px;
    border-bottom: 1px solid #ebf0f3;
    font-size: 12.5px;
  }
  .preview-row:last-child {
    border-bottom: 0;
  }
  .preview-row.moved {
    background: #f3f9f5;
  }
  .preview-row.drag-over {
    border-top: 2px solid #2b7a5b;
    background: #e6f4ec;
  }
  .drag-grip {
    cursor: grab;
    color: #889aa7;
    font-size: 13px;
    user-select: none;
  }
  .pos-num {
    width: 34px;
    flex: none;
    color: #5c7180;
    font-variant-numeric: tabular-nums;
    font-size: 11.5px;
  }
  .kind-pill {
    flex: none;
    font-size: 10.5px;
    padding: 1px 6px;
    border-radius: 999px;
    background: #e6f0f7;
    color: #1d5177;
    font-weight: 600;
  }
  .kind-pill.is-text {
    background: #fef3c7;
    color: #92400e;
  }
  .tab-title {
    flex: 1;
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    font-weight: 600;
  }
  .move-delta {
    flex: none;
    font-size: 11px;
    color: #1e6248;
    background: #dff0e6;
    padding: 1px 6px;
    border-radius: 4px;
    font-variant-numeric: tabular-nums;
  }
  .row-actions {
    display: flex;
    gap: 3px;
    flex: none;
  }
  .row-actions .mini {
    min-width: 24px;
    padding: 0 4px;
    height: 23px;
  }
  .empty-note {
    padding: 20px;
    text-align: center;
    color: #6a7d8b;
    font-size: 12.5px;
  }
  .err-box {
    margin: 0;
    padding: 7px 10px;
    border-radius: 5px;
    background: #fef2f2;
    border: 1px solid #fecaca;
    color: #b42318;
    font-size: 12.5px;
  }
  .dlg-foot {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding-top: 8px;
    border-top: 1px solid #e1e9ee;
  }
  .foot-hint {
    font-size: 11.5px;
    color: #607482;
  }
  .foot-btns {
    display: flex;
    gap: 8px;
  }
</style>
