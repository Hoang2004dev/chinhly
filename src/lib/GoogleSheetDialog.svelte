<script>
  import { tick } from 'svelte';
  import { googleAuthStatus, googleSaveServiceAccountConfig } from './gsheet-api.js';
  import { loadSheetLinks, removeSheetLink, saveSheetLink } from './gsheet-url.js';

  export let onopen = async () => {};
  export let onchanged = () => {};

  let dialog, urlInput, configInput;
  let links = [], editingLink = null, removingUrl = '';
  let auth = null, authRequest = 0, authError = '';
  let savingConfig = false, openingUrl = '';
  let error = '', notice = '', configText = '', editingConfig = false;
  $: working = savingConfig || !!openingUrl;

  export async function open() {
    if (dialog.open) return;
    error = ''; notice = ''; authError = '';
    editingLink = null; removingUrl = ''; auth = null;
    links = [];
    try { links = loadSheetLinks(localStorage); }
    catch { error = 'Không đọc được danh sách liên kết trên máy.'; }
    dialog.showModal();

    const request = ++authRequest;
    try {
      const status = await googleAuthStatus();
      if (request === authRequest) auth = status;
    } catch (e) {
      if (request !== authRequest) return;
      auth = { signedIn: false };
      authError = String(e?.message || e);
    }
  }

  function clearConfigInput() {
    configText = '';
    editingConfig = false;
    authError = '';
  }

  function close() {
    if (!working && dialog.open) dialog.close();
  }

  async function editLink(item = null) {
    error = ''; notice = ''; removingUrl = '';
    editingLink = { name: item?.name ?? '', url: item?.url ?? '', originalUrl: item?.url ?? '' };
    await tick();
    urlInput?.focus();
  }

  async function saveLink(event) {
    error = ''; notice = '';
    const openAfterSaving = event.submitter?.value === 'open';
    const updating = !!editingLink.originalUrl;
    try {
      const saved = saveSheetLink(localStorage, editingLink, editingLink.originalUrl);
      links = saved.links;
      editingLink = null;
      notice = updating ? 'Đã cập nhật liên kết.' : 'Đã thêm liên kết.';
      onchanged();
      if (openAfterSaving) await openLink(saved.link);
    } catch (e) {
      error = String(e?.message || e);
    }
  }

  function deleteLink(url) {
    error = ''; notice = '';
    try {
      links = removeSheetLink(localStorage, url);
      if (editingLink?.originalUrl === url) editingLink = null;
      removingUrl = '';
      notice = 'Đã xóa liên kết khỏi danh sách.';
      onchanged();
    } catch (e) {
      error = String(e?.message || e);
    }
  }

  async function showConfig() {
    authError = '';
    editingConfig = true;
    await tick();
    configInput?.focus();
  }

  async function saveConfig() {
    authError = '';
    savingConfig = true;
    try {
      auth = await googleSaveServiceAccountConfig(configText);
      clearConfigInput();
      notice = 'Đã lưu cấu hình tài khoản dịch vụ.';
      onchanged();
    } catch (e) {
      authError = String(e?.message || e);
    } finally {
      savingConfig = false;
    }
  }

  async function openLink(link) {
    if (working || !auth?.signedIn) return;
    error = ''; removingUrl = '';
    openingUrl = link.url;
    try {
      if (await onopen(link.url) !== false) dialog.close();
    } catch (e) {
      error = String(e?.message || e);
    } finally {
      openingUrl = '';
    }
  }
</script>

<dialog bind:this={dialog} class="gsheet-dialog" aria-labelledby="gsheet-heading" on:cancel|preventDefault={close} on:close={clearConfigInput}>
  <h2 id="gsheet-heading">Google Sheet</h2>

  <div class="list-heading">
    <h3>Liên kết đã lưu</h3>
    <button class="primary" type="button" disabled={working || !!editingLink} on:click={() => editLink()}>Thêm liên kết</button>
  </div>

  {#if editingLink}
    <form class="link-form" on:submit|preventDefault={saveLink}>
      <strong>{editingLink.originalUrl ? 'Sửa liên kết' : 'Thêm liên kết'}</strong>
      <label for="gsheet-name-input">Tên hiển thị (tùy chọn)</label>
      <input id="gsheet-name-input" type="text" bind:value={editingLink.name} disabled={working} />
      <label for="gsheet-url-input">Đường link hoặc mã Google Sheet</label>
      <input id="gsheet-url-input" bind:this={urlInput} type="text" bind:value={editingLink.url} disabled={working} required
        placeholder="https://docs.google.com/spreadsheets/d/…" spellcheck="false" autocomplete="off" />
      <div class="actions">
        <button class="primary" type="submit" disabled={working || !editingLink.url.trim()}>Lưu liên kết</button>
        {#if auth?.signedIn}
          <button type="submit" value="open" disabled={working || !editingLink.url.trim()}>Lưu và mở</button>
        {/if}
        <button type="button" disabled={working} on:click={() => { editingLink = null; error = ''; }}>Hủy</button>
      </div>
    </form>
  {/if}

  {#if links.length}
    <ul class="link-list">
      {#each links as item (item.url)}
        <li>
          <div class="link-details">
            <strong title={item.name}>{item.name}</strong>
            <small title={item.url}>{item.url}</small>
          </div>
          <div class="actions">
            <button type="button" aria-label={'Mở ' + item.name} disabled={working || !!editingLink || !auth?.signedIn} on:click={() => openLink(item)}>
              {openingUrl === item.url ? 'Đang mở…' : 'Mở'}
            </button>
            <button type="button" aria-label={'Sửa ' + item.name} disabled={working || !!editingLink} on:click={() => editLink(item)}>Sửa</button>
            <button type="button" aria-label={'Xóa ' + item.name} disabled={working || !!editingLink} on:click={() => { removingUrl = item.url; error = ''; notice = ''; }}>Xóa</button>
          </div>
          {#if removingUrl === item.url}
            <div class="confirm-remove">
              <span>Xóa liên kết “{item.name}” khỏi danh sách?</span>
              <div class="actions">
                <button class="remove" type="button" disabled={working} on:click={() => deleteLink(item.url)}>Xóa liên kết</button>
                <button type="button" disabled={working} on:click={() => removingUrl = ''}>Hủy</button>
              </div>
            </div>
          {/if}
        </li>
      {/each}
    </ul>
  {:else if !editingLink}
    <p class="empty-links">Chưa có liên kết đã lưu.</p>
  {/if}

  {#if notice}<p class="notice" role="status">{notice}</p>{/if}
  {#if error}<p class="err" role="alert">{error}</p>{/if}

  <div class="account-box">
    <div class="account-info">
      <strong>Tài khoản dịch vụ Google Sheets</strong>
      {#if !auth}
        <small>Đang kiểm tra cấu hình…</small>
      {:else if auth.signedIn}
        <small class="notice">{auth.email || 'Đã cấu hình tài khoản dịch vụ'}</small>
        <small>Chia sẻ bảng tính với tài khoản này để mở và chỉnh sửa.</small>
      {:else}
        <small>Cần cấu hình tài khoản dịch vụ để mở bảng tính.</small>
      {/if}
    </div>
    {#if auth && !editingConfig}
      <button type="button" disabled={working} on:click={showConfig}>{auth.signedIn ? 'Thay cấu hình' : 'Cấu hình'}</button>
    {/if}
  </div>

  {#if editingConfig}
    <form class="config-form" on:submit|preventDefault={saveConfig}>
      <label for="service-account-json">Cấu hình JSON service account</label>
      <textarea id="service-account-json" bind:this={configInput} bind:value={configText} disabled={working} rows="8" spellcheck="false" autocomplete="off"></textarea>
      <small>Cấu hình được lưu trong tệp google-sheet.json trên máy này.</small>
      <div class="actions">
        <button class="primary" type="submit" disabled={working || !configText.trim()}>{savingConfig ? 'Đang lưu…' : 'Lưu cấu hình'}</button>
        <button type="button" disabled={working} on:click={clearConfigInput}>Hủy</button>
      </div>
    </form>
  {/if}
  {#if authError}<p class="err" role="alert">{authError}</p>{/if}

  <div class="dialog-buttons">
    <button type="button" disabled={working} on:click={close}>Đóng</button>
  </div>
</dialog>

<style>
  .gsheet-dialog { box-sizing: border-box; width: min(620px, 92vw); max-width: 92vw; max-height: 90dvh; overflow: auto; }
  .list-heading, .account-box { display: flex; align-items: center; justify-content: space-between; gap: 10px; flex-wrap: wrap; }
  .list-heading h3 { margin: 0; font-size: 14px; }
  .account-box, .link-form { padding: 10px 12px; background: var(--bg-account-box); border: 1px solid var(--border-account); border-radius: 6px; margin-top: 12px; }
  .account-info, .config-form, .link-form { display: flex; flex-direction: column; gap: 6px; min-width: 0; }
  .account-info small, .config-form small { color: var(--text-muted); overflow-wrap: anywhere; }
  .link-form input, .config-form textarea { box-sizing: border-box; width: 100%; padding: 7px 9px; background: var(--bg-input); border: 1px solid var(--border-control); border-radius: 4px; }
  .config-form { margin-top: 10px; }
  .config-form textarea { resize: vertical; font-family: monospace; }
  .config-form label, .link-form label { font-weight: 600; font-size: 13px; }
  .actions { display: flex; gap: 6px; flex-wrap: wrap; }
  .link-list { display: grid; margin: 10px 0 0; padding: 0; list-style: none; border: 1px solid var(--border-subtle); border-radius: 6px; }
  .link-list li { display: grid; grid-template-columns: minmax(0, 1fr) auto; align-items: center; gap: 8px; padding: 8px 10px; }
  .link-list li + li { border-top: 1px solid var(--border-divider); }
  .link-details { min-width: 0; }
  .link-details > * { display: block; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .link-details small, .empty-links { color: var(--text-muted); }
  .empty-links { font-size: 13px; }
  .confirm-remove { grid-column: 1 / -1; display: flex; align-items: center; gap: 8px; flex-wrap: wrap; font-size: 13px; overflow-wrap: anywhere; }
  .remove, .err { color: var(--danger-text); }
  .notice { color: var(--green-pill-text); }
  p.notice, p.err { font-size: 12px; margin: 6px 0; overflow-wrap: anywhere; }
  @media (max-width: 450px) {
    .link-list li { grid-template-columns: minmax(0, 1fr); }
  }
</style>
