<script>
  import { tick } from 'svelte';
  import ColorMenu from '../ColorMenu.svelte';

  export let modal = '';
  export let working = false;
  export let info = { sheets: [] };
  export let sheetOptions = [];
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
  export let askValue = '';

  export let oncloselookup = () => {};
  export let onlookupkey = () => {};
  export let onselectsheet = () => {};
  export let onselecttabform = () => {};
  export let onsubmittab = () => {};
  export let oncleartabcolor = () => {};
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
    <h3>Tìm và đến sheet</h3>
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
        <button class:picked={matchSheet === i} on:click={() => onselectsheet(s.id)}>{s.name}</button>
      {:else}
        <p>Không tìm thấy sheet.</p>
      {/each}
    </div>
  {:else if modal === 'tab' && menuSheet}
    <h3>Sheet {menuSheet.name}</h3>
    {#if !tabForm}
      <div class="menu-items">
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
        <select bind:value={scope} on:change={oninvalidate}>
          <option value="sheet">Sheet hiện tại</option>
          <option value="selection">Vùng đã chọn</option>
          <option value="all">Toàn bộ Excel</option>
        </select>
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
  input,
  select {
    font: inherit;
    color: inherit;
    box-sizing: border-box;
  }

  button,
  select,
  .search {
    min-width: 0;
    background: var(--bg-elevated);
    border: 1px solid var(--border-control);
    border-radius: 4px;
    padding: 3px 7px;
    height: 27px;
  }

  select,
  .search {
    background: var(--bg-input);
  }

  button {
    cursor: pointer;
    white-space: nowrap;
  }

  button:hover:not(:disabled),
  .picked {
    background: var(--bg-hover-strong);
    border-color: var(--border-hover-strong);
  }

  button:disabled {
    opacity: 0.5;
    cursor: default;
  }

  .row-error {
    color: var(--danger-text);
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
    border: 1px solid var(--border-menu);
    border-radius: 9px;
    color: var(--text-primary);
    background: var(--bg-elevated);
    box-shadow: var(--shadow-dialog);
    font: 13px system-ui, sans-serif;
  }

  dialog::backdrop {
    background: var(--backdrop);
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

  .sheetlist button {
    text-align: left;
    border: 0;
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
    color: var(--text-strong);
  }

  .find-heading p {
    margin: 0;
    color: var(--text-muted);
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
    color: var(--text-secondary);
  }

  .find-field input,
  .find-field select {
    width: 100%;
    min-width: 0;
    min-height: 36px;
    padding: 7px 10px;
    border-radius: 6px;
    font-weight: 400;
    background: var(--bg-input);
    border: 1px solid var(--border-control);
  }

  .find-options {
    display: flex;
    flex-wrap: wrap;
    gap: 8px 20px;
    padding: 10px 12px;
    background: var(--bg-find-options);
    border: 1px solid var(--border-subtle);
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
    accent-color: var(--green-solid);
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
    background: var(--green-solid);
    color: var(--primary-text);
    border-color: var(--green-solid);
    font-weight: 600;
  }

  .find-actions .find-primary:hover:enabled {
    background: var(--green-solid-hover);
    border-color: var(--green-solid-hover);
  }

  .find-status {
    min-height: 38px;
    margin: 14px 0 0;
    padding: 10px 12px;
    background: var(--bg-muted-box);
    border-radius: 6px;
    color: var(--text-secondary);
    overflow-wrap: anywhere;
    font-size: 12px;
  }

  .find-dialog footer {
    padding: 12px 0 0;
    border-top: 1px solid var(--border-divider);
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
