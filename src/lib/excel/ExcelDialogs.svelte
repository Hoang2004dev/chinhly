<script>
  import SelectMenu from '../ui/SelectMenu.svelte';
  import { tick } from 'svelte';
  import ColorMenu from '../ColorMenu.svelte';
  import { isSheetDone } from '../sheet-done.js';

  const FIND_SCOPES = [
    { value: 'sheet', label: 'Sheet hiện tại' },
    { value: 'selection', label: 'Vùng đã chọn' },
    { value: 'all', label: 'Toàn bộ Excel' },
  ];

  export let modal = '';
  export let working = false;
  export let info = { sheets: [] };
  export let sheetOptions = [];
  export let doneSheetCount = 0;
  export let sheetStatusFilter = 'all';
  export let matchSheet = 0;
  export let query = '';
  export let replacement = '';
  export let scope = 'sheet';
  export let matchCase = false;
  export let whole = false;
  export let findInfo = '';

  export let menuSheet = null;
  export let tabForm = '';
  export let tabValue = '';
  export let tabError = '';
  export let tabReason = '';

  export let askLabel = '';
  export let askKind = 'text';
  export let askDetail = '';
  export let askValue = '';

  export let oncloselookup = () => {};
  export let onlookupkey = () => {};
  export let onselectsheet = () => {};
  export let onselecttabform = () => {};
  export let onsubmittab = () => {};
  export let oncleartabcolor = () => {};
  export let ontogglesheetdone = () => {};
  export let onbacktab = () => {};
  export let oninvalidate = () => {};
  export let onsearch = () => {};
  export let onresolveask = () => {};

  let lookup;
  let asker;
  let lookupInput;
  let tabInput;
  let askInput;

  export function isLookupOpen() {
    return !!lookup?.open;
  }

  export async function showLookup(focusSearch = false) {
    if (lookup && !lookup.open) lookup.showModal();
    if (focusSearch) {
      await tick();
      lookupInput?.focus();
    }
  }

  export function closeLookupDialog() {
    if (lookup?.open) lookup.close();
  }

  export function focusTabInput() {
    tick().then(() => {
      tabInput?.focus();
      tabInput?.select?.();
    });
  }

  export function showAsker() {
    if (asker && !asker.open) asker.showModal();
    tick().then(() => {
      askInput?.focus();
      askInput?.select?.();
    });
  }

  export function closeAsker() {
    if (asker?.open) asker.close();
  }

  function handleLookupKey(e) {
    onlookupkey(e, e.target === lookupInput);
  }
</script>

<dialog
  bind:this={lookup}
  class:find-dialog={modal === 'find' || modal === 'replace'}
  class:tab-color-dialog={modal === 'tab' && tabForm === 'color'}
  on:cancel={(e) => {
    e.preventDefault();
    if (!working) oncloselookup();
  }}
  on:keydown={handleLookupKey}
  aria-label="Công cụ Excel"
>
  {#if modal === 'sheets'}
    <div class="sheet-head">
      <h3>Tìm và đến sheet</h3>
      {#if doneSheetCount > 0}<span class="sheet-progress">{doneSheetCount}/{info.sheets.length} xong</span>{/if}
    </div>
    <div class="sheet-filters" role="group" aria-label="Lọc tab theo trạng thái">
      <button type="button" class:active={sheetStatusFilter === 'all'} on:click={() => { sheetStatusFilter = 'all'; matchSheet = 0; }}>Tất cả ({info.sheets.length})</button>
      <button type="button" class:active={sheetStatusFilter === 'pending'} on:click={() => { sheetStatusFilter = 'pending'; matchSheet = 0; }}>Chưa xong ({info.sheets.length - doneSheetCount})</button>
      <button type="button" class:active={sheetStatusFilter === 'done'} on:click={() => { sheetStatusFilter = 'done'; matchSheet = 0; }}>Đã xong ({doneSheetCount})</button>
    </div>
    <input
      class="search"
      placeholder="Nhập tên sheet…"
      aria-label="Tìm tên sheet"
      bind:this={lookupInput}
      bind:value={query}
      on:input={() => (matchSheet = 0)}
    />
    <div class="sheetlist">
      {#each sheetOptions as s, i (s.id)}
        {@const done = isSheetDone(s)}
        <button class:picked={matchSheet === i} class:done on:click={() => onselectsheet(s.id)}>
          <span class="sheet-row-name">
            {#if s.color}<span class="sheet-color-dot" style:background={s.color} aria-hidden="true"></span>{/if}
            <span>{s.name}</span>
          </span>
          {#if done}<em class="sheet-done-pill">✓ Đã xong</em>{/if}
        </button>
      {:else}
        <p>Không tìm thấy sheet.</p>
      {/each}
    </div>
  {:else if modal === 'tab' && menuSheet}
    <div class="sheet-head">
      <h3>Sheet {menuSheet.name}</h3>
      {#if isSheetDone(menuSheet)}<em class="sheet-done-pill">✓ Đã xong</em>{/if}
    </div>
    {#if !tabForm}
      <div class="menu-items">
        <button disabled={working || !!tabReason} on:click={ontogglesheetdone}>{isSheetDone(menuSheet) ? 'Bỏ đánh dấu xong (bỏ màu đen)' : 'Đánh dấu xong (tô đen)'}</button>
        {#each [['rename', 'Đổi tên'], ['clone', 'Nhân bản'], ['move', 'Di chuyển'], ['color', 'Đổi màu tab'], ['delete', 'Xóa sheet']] as act}
          <button disabled={working || !!tabReason} on:click={() => onselecttabform(act[0])}>{act[1]}</button>
        {/each}
      </div>
    {:else}
      <form class="tab-form" on:submit|preventDefault={onsubmittab}>
        {#if tabForm === 'rename' || tabForm === 'clone'}
          <label>
            {tabForm === 'rename' ? 'Tên sheet mới' : 'Tên bản sao'}
            <input bind:this={tabInput} bind:value={tabValue} class="search" maxlength="31" required disabled={working} />
          </label>
        {:else if tabForm === 'move'}
          <label>
            Vị trí mới (1–{info.sheets.length})
            <input
              bind:this={tabInput}
              bind:value={tabValue}
              class="search"
              type="number"
              min="1"
              max={info.sheets.length}
              step="1"
              required
              disabled={working}
            />
          </label>
        {:else if tabForm === 'color'}
          <ColorMenu embedded showReset={false} activeColor={tabValue} disabled={working} ariaLabel="Chọn màu tab sheet" onpick={(hex) => (tabValue = hex)} />
          <label class="toolrow">
            Màu tùy chọn
            <input
              type="color"
              value={tabValue || '#00b050'}
              on:input={(e) => (tabValue = e.currentTarget.value)}
              disabled={working}
            />
          </label>
          <button type="button" class="clear-tab-color" disabled={working} on:click={oncleartabcolor}>Bỏ màu tab</button>
        {:else}
          <p>Xóa sheet <strong>{menuSheet.name}</strong> khỏi workbook?</p>
          {#if info.liveSync}<p>Sheet sẽ bị xóa trực tiếp trên Google Sheet.</p>{/if}
        {/if}
        <div class="tab-actions" class:tab-color-actions={tabForm === 'color'}>
          <button type="button" disabled={working} on:click={onbacktab}>Quay lại</button>
          <button type="submit" disabled={working || !!tabReason}>{tabForm === 'delete' ? 'Xóa sheet' : 'Áp dụng'}</button>
        </div>
      </form>
    {/if}
    {#if tabError || tabReason}
      <p class="row-error" role="alert">{tabError || tabReason}</p>
    {:else if working}
      <p role="status">Đang cập nhật sheet…</p>
    {/if}
  {:else if modal === 'find' || modal === 'replace'}
    <div class="find-heading">
      <h3>{modal === 'replace' ? 'Tìm và thay thế' : 'Tìm trong bảng Excel'}</h3>
      <p>Tìm văn bản và giá trị trong bảng tính.</p>
    </div>
    <form class="find-form" on:submit|preventDefault={() => onsearch('next')}>
      <label class="find-field">
        <span>Tìm nội dung</span>
        <input class="find-input" placeholder="Nhập nội dung cần tìm…" bind:this={lookupInput} bind:value={query} on:input={oninvalidate} />
      </label>
      {#if modal === 'replace'}
        <label class="find-field">
          <span>Thay bằng</span>
          <input class="find-input" placeholder="Để trống nếu muốn xóa nội dung tìm được" bind:value={replacement} />
        </label>
      {/if}
      <label class="find-field">
        <span>Phạm vi tìm kiếm</span>
        <SelectMenu bind:value={scope} options={FIND_SCOPES} ariaLabel="Phạm vi tìm kiếm" width="100%" onchange={() => oninvalidate()} />
      </label>
      <div class="find-options">
        <label><input type="checkbox" bind:checked={matchCase} on:change={oninvalidate} /> Phân biệt hoa/thường</label>
        <label><input type="checkbox" bind:checked={whole} on:change={oninvalidate} /> Khớp toàn bộ ô</label>
      </div>
      <div class="find-actions">
        <button type="button" disabled={working || !query} on:click={() => onsearch('prev')}>← Trước</button>
        <button class="find-primary" type="submit" disabled={working || !query}>Tìm tiếp →</button>
        {#if modal === 'replace'}
          <button type="button" disabled={working || !query || info.readOnly} on:click={() => onsearch('one')}>Thay ô này</button>
          <button type="button" disabled={working || !query || info.readOnly} on:click={() => onsearch('all')}>Thay tất cả</button>
        {/if}
      </div>
    </form>
    <p class="find-status" role="status" aria-live="polite">
      {working ? 'Đang xử lý…' : findInfo || 'Bỏ qua ô công thức. Nhấn Enter để tìm tiếp.'}
    </p>
  {/if}
  {#if modal !== 'tab' || !tabForm}
    <footer><button disabled={working} on:click={oncloselookup}>Đóng</button></footer>
  {/if}
</dialog>

<dialog
  bind:this={asker}
  on:cancel={(e) => {
    e.preventDefault();
    onresolveask(false);
  }}
  aria-label="Xác nhận thao tác Excel"
>
  <h3>{askLabel}</h3>
  {#if askDetail}
    <p class="ask-detail">{askDetail}</p>
  {/if}
  <form on:submit|preventDefault={() => onresolveask(true)}>
    {#if askKind === 'text'}
      <input class="search" aria-label={askLabel} bind:this={askInput} bind:value={askValue} />
    {/if}
    <footer>
      <button type="button" on:click={() => onresolveask(false)}>Hủy</button>
      <button type="submit">Đồng ý</button>
    </footer>
  </form>
</dialog>

<style>
  button,
  input {
    font: inherit;
    color: inherit;
    box-sizing: border-box;
  }

  button,
  .search {
    min-width: 0;
    background: #fff;
    border: 1px solid #cbd5de;
    border-radius: 4px;
    padding: 3px 7px;
    height: 27px;
  }

  button {
    cursor: pointer;
    white-space: nowrap;
  }

  button:hover:not(:disabled),
  .picked {
    background: #e6f0f7;
    border-color: #8aa8bf;
  }

  button:disabled {
    opacity: 0.5;
    cursor: default;
  }

  .row-error {
    color: #91291a;
    max-width: 42ch;
    white-space: normal;
  }

  .tab-form {
    display: block;
  }

  .tab-actions {
    display: flex;
    gap: 6px;
    flex-wrap: wrap;
  }

  .tab-actions {
    align-items: center;
    justify-content: flex-end;
    margin-top: 12px;
  }

  .clear-tab-color {
    width: 100%;
  }

  .tab-color-actions > button {
    flex: 1 1 0;
  }

  .toolrow {
    display: flex;
    align-items: center;
    gap: 8px;
    margin: 10px 0;
  }

  dialog {
    width: min(430px, 90vw);
    box-sizing: border-box;
    padding: 18px;
    border: 1px solid #bbcbd8;
    border-radius: 9px;
    color: #23364a;
    background: #fff;
    box-shadow: 0 12px 55px #23364a33;
    font: 13px system-ui, sans-serif;
  }

  dialog::backdrop {
    background: #1c283e33;
  }

  dialog.tab-color-dialog {
    width: min(285px, 90vw);
    max-width: min(285px, 90vw);
    max-height: 90vh;
    overflow: auto;
  }

  dialog.tab-color-dialog .tab-form {
    display: flex;
    flex-direction: column;
    align-items: stretch;
    margin: 0;
  }

  dialog.tab-color-dialog .tab-actions {
    width: 100%;
  }

  dialog.tab-color-dialog h3 {
    overflow-wrap: anywhere;
  }

  dialog h3 {
    margin: 0 0 13px;
    font-size: 16px;
  }

  .ask-detail {
    margin: -4px 0 12px;
    max-width: 560px;
    max-height: 52vh;
    overflow: auto;
    white-space: pre-line;
    overflow-wrap: anywhere;
    font-size: 12.5px;
    line-height: 1.5;
    color: #34495e;
  }

  .search {
    width: 100%;
    margin: 4px 0 10px;
  }

  .sheetlist {
    display: flex;
    flex-direction: column;
    max-height: 45vh;
    overflow: auto;
  }

  .sheet-head {
    display: flex;
    align-items: baseline;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 10px;
  }

  .sheet-head h3 {
    margin: 0;
  }

  .sheet-progress {
    font-size: 12px;
    color: #5e7282;
    font-variant-numeric: tabular-nums;
    white-space: nowrap;
  }

  .sheet-filters {
    display: flex;
    gap: 6px;
    margin-bottom: 8px;
  }

  .sheet-filters button {
    height: auto;
    padding: 3px 9px;
    border-radius: 999px;
    font-size: 11.5px;
    color: #465b6c;
  }

  .sheet-filters button.active {
    background: #e2effa;
    border-color: #8fbbe0;
    color: #165685;
    font-weight: 600;
  }

  .sheetlist button {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    text-align: left;
    border: 0;
  }

  .sheetlist button.done {
    color: #27303a;
  }

  .sheet-row-name {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
  }

  .sheet-color-dot {
    flex: none;
    width: 8px;
    height: 8px;
    border-radius: 50%;
    border: 1px solid #94a3b8;
  }

  .sheet-done-pill {
    flex: none;
    font-style: normal;
    font-size: 11px;
    font-weight: 600;
    padding: 1px 6px;
    border-radius: 10px;
    background: #e5e7eb;
    color: #111827;
  }

  .menu-items {
    display: grid;
    gap: 4px;
  }

  .menu-items > button {
    text-align: left;
  }

  footer {
    display: flex;
    justify-content: flex-end;
    gap: 6px;
    margin-top: 15px;
    background: transparent;
    border: 0;
    padding: 0;
  }

  dialog.find-dialog {
    width: min(580px, 92vw);
    max-width: 92vw;
    max-height: 90vh;
    overflow: auto;
    padding: 22px 24px;
    border-radius: 12px;
  }

  .find-heading h3 {
    font-size: 19px;
    margin: 0 0 4px;
    color: #233e52;
  }

  .find-heading p {
    margin: 0;
    color: #647585;
    font-size: 12px;
  }

  .find-form {
    display: grid;
    grid-template-columns: minmax(0, 1fr);
    gap: 13px;
    margin-top: 20px;
  }

  .find-field {
    display: grid;
    grid-template-columns: 1fr;
    gap: 5px;
    min-width: 0;
    font-weight: 600;
    color: #344c5e;
  }

  .find-field input {
    width: 100%;
    min-width: 0;
    min-height: 36px;
    padding: 7px 10px;
    border-radius: 6px;
    font-weight: 400;
    background: #fff;
  }

  .find-options {
    display: flex;
    flex-wrap: wrap;
    gap: 8px 20px;
    padding: 10px 12px;
    background: #f5f8fa;
    border: 1px solid #e1e8ed;
    border-radius: 7px;
  }

  .find-options label {
    display: flex;
    align-items: center;
    gap: 6px;
    cursor: pointer;
    line-height: 1.4;
  }

  .find-options input {
    margin: 0;
    accent-color: #286d57;
  }

  .find-actions {
    display: grid;
    grid-template-columns: repeat(2, minmax(0, 1fr));
    gap: 8px;
  }

  .find-actions button {
    min-height: 35px;
    border-radius: 6px;
    padding: 6px 10px;
    white-space: normal;
  }

  .find-actions .find-primary {
    background: #286d57;
    color: #fff;
    border-color: #286d57;
    font-weight: 600;
  }

  .find-actions .find-primary:hover:enabled {
    background: #215a49;
    border-color: #215a49;
  }

  .find-status {
    min-height: 38px;
    margin: 14px 0 0;
    padding: 10px 12px;
    background: #f0f5f6;
    border-radius: 6px;
    color: #455f70;
    overflow-wrap: anywhere;
    font-size: 12px;
  }

  .find-dialog footer {
    padding: 12px 0 0;
    border-top: 1px solid #e2e8ed;
    margin-top: 15px;
  }

  .find-dialog footer button {
    min-width: 88px;
    min-height: 33px;
    border-radius: 6px;
  }

  @media (max-width: 360px) {
    dialog.find-dialog {
      padding: 15px;
    }

    .find-actions {
      grid-template-columns: 1fr;
    }
  }
</style>
