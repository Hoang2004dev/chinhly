<script>
  import { tick } from 'svelte';
  import './ui/tool-dialog.css';
  import { cleanError } from './catalog-batch.js';
  import { googleAuthStatus, googleOAuthCancel, googleOAuthSignIn, googleOAuthSignOut, googleSaveServiceAccountConfig } from './gsheet-api.js';
  import {
    filterRecentSheets, formatOpenedAt, loadRecentSheets, parseGoogleSheetUrl, removeRecentSheet, saveRecentSheets, togglePinnedSheet
  } from './gsheet-url.js';

  export let onopen = async () => {};
  export let onstatus = () => {};
  /** Mã bảng đang mở trong khung Excel, để đánh dấu trong danh sách. */
  export let currentId = '';

  let dialog, urlInput, searchInput, listBox;
  let auth = { configured: false, signedIn: false, email: null, mode: null, oauthConfigured: false };
  let url = '';
  let recent = [], query = '';
  let removed = null; // { name, list }: danh sách trước khi xóa, để hoàn tác
  let working = false;
  let signingIn = false;
  let openingId = '';
  let copied = '';
  let error = '', denied = false;
  let notice = '';
  let configText = '';
  let editingConfig = false;

  $: found = filterRecentSheets(recent, query);
  $: groups = [
    ['Đã ghim', found.filter(item => item.pinned)],
    ['Gần đây', found.filter(item => !item.pinned)],
  ].filter(([, items]) => items.length);
  $: names = recent.reduce((count, item) => count.set(item.name, (count.get(item.name) || 0) + 1), new Map());

  export async function open(initialUrl = '') {
    clearMessages();
    configText = '';
    editingConfig = false;
    query = '';
    removed = null;
    url = initialUrl || '';
    recent = loadRecentSheets();
    if (!dialog.open) dialog.showModal();
    working = true;
    try {
      auth = await googleAuthStatus();
    } catch (e) {
      auth = { configured: false, signedIn: false, email: null, mode: null, oauthConfigured: false };
      error = cleanError(e).message;
    } finally {
      working = false;
      editingConfig = !auth.signedIn && !auth.oauthConfigured;
      await tick();
      if (auth.signedIn) urlInput?.select();
    }
  }

  function clearMessages() { error = ''; denied = false; notice = ''; }

  function clearConfigInput() {
    configText = '';
    editingConfig = false;
  }

  function close() {
    if (!working && dialog?.open) dialog.close();
  }

  async function signInGoogle() {
    if (working) return;
    clearMessages();
    working = true;
    signingIn = true;
    try {
      auth = await googleOAuthSignIn();
      clearConfigInput();
      notice = auth.email ? `Đã đăng nhập Google: ${auth.email}` : 'Đã đăng nhập Google thành công.';
      onstatus(notice);
    } catch (e) {
      error = cleanError(e).message;
    } finally {
      working = false;
      signingIn = false;
    }
    await tick();
    if (!error) urlInput?.focus();
  }

  // Người dùng có thể đã đóng trình duyệt: không bắt chờ hết thời gian đăng nhập.
  function cancelSignIn() { googleOAuthCancel().catch(e => { error = cleanError(e).message; }); }

  async function signOutGoogle() {
    if (working) return;
    clearMessages();
    working = true;
    try {
      auth = await googleOAuthSignOut();
      notice = 'Đã đăng xuất tài khoản Google.';
      onstatus(notice);
    } catch (e) {
      error = cleanError(e).message;
    } finally {
      working = false;
    }
  }

  async function saveConfig() {
    if (working || !configText.trim()) return;
    clearMessages();
    working = true;
    try {
      auth = await googleSaveServiceAccountConfig(configText);
      clearConfigInput();
      notice = 'Đã lưu cấu hình tài khoản dịch vụ.';
      onstatus(notice);
    } catch (e) {
      error = cleanError(e).message;
    } finally {
      working = false;
    }
    await tick();
    if (!error) urlInput?.focus();
  }

  async function submitUrl(targetUrl = url) {
    if (working) return;
    clearMessages();
    let target;
    try {
      target = parseGoogleSheetUrl(targetUrl);
    } catch (e) {
      error = cleanError(e).message;
      return;
    }
    if (!auth.signedIn) {
      error = auth.oauthConfigured
        ? 'Hãy đăng nhập bằng Google (hoặc cấu hình Service Account) trước khi mở Sheet.'
        : 'Chưa cấu hình tài khoản dịch vụ Google Sheets. Xem HUONG_DAN_GOOGLE_SHEET.txt.';
      return;
    }
    working = true;
    openingId = target.spreadsheetId;
    try {
      const opened = await onopen(targetUrl.trim());
      if (opened !== false) dialog.close();
    } catch (e) {
      const { code, message } = cleanError(e);
      error = message;
      denied = code === 'PERMISSION';
    } finally {
      working = false;
      openingId = '';
    }
  }

  async function copy(text, key) {
    try {
      await navigator.clipboard.writeText(text);
      copied = key;
      setTimeout(() => { if (copied === key) copied = ''; }, 2000);
    } catch {
      clearMessages();
      error = 'Không sao chép được vào bộ nhớ tạm.';
    }
  }

  async function pin(id) {
    recent = togglePinnedSheet(localStorage, id);
    removed = null;
    // Dòng chuyển sang nhóm khác nên cần đưa tiêu điểm theo.
    await tick();
    listBox?.querySelector(`[data-id="${id}"] .pin`)?.focus();
  }

  async function remove(item) {
    removed = { name: item.name, list: recent };
    recent = removeRecentSheet(localStorage, item.spreadsheetId);
    await tick();
    searchInput?.focus();
  }

  function undoRemove() {
    recent = saveRecentSheets(localStorage, removed.list);
    removed = null;
  }

  function moveFocus(e) {
    if (e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return;
    const items = [...(listBox?.querySelectorAll('.open:enabled') || [])];
    if (!items.length) return;
    e.preventDefault();
    const at = items.indexOf(document.activeElement?.closest('.item')?.querySelector('.open'));
    const next = at + (e.key === 'ArrowDown' ? 1 : -1);
    if (next < 0) searchInput?.focus();
    else items[Math.min(next, items.length - 1)].focus();
  }
</script>

<dialog bind:this={dialog} class="tool-dialog gsheet-dialog" aria-labelledby="gs-title" on:cancel|preventDefault={close} on:close={clearConfigInput}>
  <div class="head">
    <h2 id="gs-title">Mở Google Sheet trực tiếp</h2>
    <span class="grow"></span>
    <button type="button" class="x" aria-label="Đóng" title="Đóng" disabled={working} on:click={close}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M4 4l8 8M12 4l-8 8" /></svg>
    </button>
  </div>

  <div class="body">
    <form class="url-form" on:submit|preventDefault={() => submitUrl(url)}>
      <label for="gsheet-url-input">Đường link Google Sheet</label>
      <div class="url-row">
        <input
          id="gsheet-url-input"
          bind:this={urlInput}
          type="text"
          autocomplete="off"
          spellcheck="false"
          placeholder="Dán link https://docs.google.com/spreadsheets/d/…"
          bind:value={url}
          disabled={working}
        />
        <button type="submit" class="go" disabled={working || !auth.signedIn || !url.trim()}>{openingId ? 'Đang mở…' : 'Mở Sheet'}</button>
      </div>
      <small>Nội dung ô và Chữ nổi được đồng bộ hai chiều với Google Sheet.</small>
    </form>

    {#if error}
      <div class="note error" role="alert">
        {error}
        {#if denied && auth.email}
          {#if auth.mode === 'oauth'}
            <div class="fix">Tài khoản Google <b>{auth.email}</b> chưa có quyền chỉnh sửa bảng tính này. Hãy cấp quyền hoặc đăng nhập tài khoản khác.</div>
          {:else}
            <div class="fix">Hãy chia sẻ bảng tính với <b>{auth.email}</b> quyền Người chỉnh sửa rồi mở lại.
              <button type="button" on:click={() => copy(auth.email, 'fix')}>{copied === 'fix' ? 'Đã sao chép' : 'Sao chép email'}</button></div>
          {/if}
        {/if}
      </div>
    {/if}
    {#if notice}<div class="note" role="status">{notice}</div>{/if}

    <div class="account">
      {#if auth.signedIn && auth.mode === 'oauth'}
        <span class="who"><small>Đang đăng nhập bằng Google:</small><b title={auth.email}>{auth.email || 'Đã đăng nhập'}</b></span>
        <button type="button" disabled={working} on:click={signOutGoogle}>Đăng xuất</button>
      {:else if auth.signedIn}
        <span class="who"><small>Chia sẻ bảng tính với tài khoản dịch vụ này để mở và sửa:</small><b title={auth.email}>{auth.email || 'Đã cấu hình'}</b></span>
        {#if auth.email}<button type="button" on:click={() => copy(auth.email, 'email')}>{copied === 'email' ? 'Đã sao chép' : 'Sao chép email'}</button>{/if}
        {#if auth.oauthConfigured}<button type="button" class="google-btn" disabled={working} on:click={signInGoogle}>{signingIn ? 'Đang mở trình duyệt…' : 'Đăng nhập Google'}</button>{/if}
        {#if signingIn}<button type="button" on:click={cancelSignIn}>Hủy đăng nhập</button>{/if}
        {#if !editingConfig}<button type="button" disabled={working} on:click={() => { editingConfig = true; clearMessages(); }}>Thay cấu hình</button>{/if}
      {:else if auth.oauthConfigured}
        <span class="who"><b>Đăng nhập Google để mở và sửa bảng tính</b><small>Trình duyệt sẽ mở để bạn chọn tài khoản Google.</small></span>
        <button type="button" class="google-btn" disabled={working} on:click={signInGoogle}>{signingIn ? 'Đang mở trình duyệt…' : 'Đăng nhập bằng Google'}</button>
        {#if signingIn}<button type="button" on:click={cancelSignIn}>Hủy đăng nhập</button>{/if}
        <button type="button" disabled={working} on:click={() => { editingConfig = !editingConfig; clearMessages(); }}>{editingConfig ? 'Ẩn Service Account' : 'Dùng Service Account'}</button>
      {:else}
        <span class="who"><b>{working ? 'Đang kiểm tra tài khoản dịch vụ…' : 'Chưa cấu hình tài khoản dịch vụ'}</b>{#if !working}<small>Dán cấu hình JSON service account bên dưới để kết nối Google Sheets.</small>{/if}</span>
      {/if}
    </div>

    {#if editingConfig}
      <form class="config-form" on:submit|preventDefault={saveConfig}>
        <label for="service-account-json">Cấu hình JSON service account</label>
        <textarea id="service-account-json" bind:value={configText} disabled={working} rows="7" spellcheck="false" autocomplete="off" placeholder={'{\n  "type": "service_account",\n  "project_id": "…",\n  "private_key": "…",\n  "client_email": "…"\n}'}></textarea>
        <small>Dán toàn bộ nội dung tệp khóa. Cấu hình được lưu trong tệp google-sheet.json trên máy này.</small>
        <div class="bar">
          <button class="go" type="submit" disabled={working || !configText.trim()}>{working ? 'Đang lưu…' : 'Lưu cấu hình'}</button>
          {#if auth.signedIn}<button type="button" disabled={working} on:click={clearConfigInput}>Hủy</button>{/if}
        </div>
      </form>
    {/if}

    <!-- svelte-ignore a11y_no_static_element_interactions -->
    <div class="recent" on:keydown={moveFocus}>
      <div class="bar">
        <h3>Mở gần đây <small>({query.trim() ? `${found.length}/${recent.length}` : recent.length})</small></h3>
        <input type="search" bind:this={searchInput} bind:value={query} placeholder="Tìm theo tên bảng…" aria-label="Tìm trong danh sách mở gần đây" disabled={!recent.length} />
      </div>
      <div class="list" bind:this={listBox}>
        {#each groups as [label, items] (label)}
          <section aria-label={label}>
            <h4>{label}</h4>
            {#each items as item (item.spreadsheetId)}
              {@const id = item.spreadsheetId}
              <div class="item" class:current={id === currentId} data-id={id}>
                <button type="button" class="open" disabled={working || !auth.signedIn} title={item.name + '\n' + item.url} on:click={() => submitUrl(item.url)}>
                  <span class="title">{item.name}</span>
                  <small>{openingId === id ? 'Đang mở…' : formatOpenedAt(item.updatedAt)}{names.get(item.name) > 1 ? ` · mã …${id.slice(-6)}` : ''}</small>
                </button>
                {#if id === currentId}<span class="chip ready">Đang mở</span>{/if}
                <button type="button" class="icon pin" class:on={item.pinned} disabled={working} aria-pressed={!!item.pinned} aria-label={'Ghim ' + item.name} title={item.pinned ? 'Bỏ ghim' : 'Ghim lên đầu'} on:click={() => pin(id)}>
                  <svg width="15" height="15" viewBox="0 0 16 16" fill={item.pinned ? 'currentColor' : 'none'} stroke="currentColor" stroke-width="1.4" stroke-linejoin="round" stroke-linecap="round" aria-hidden="true"><path d="M5.5 2h5l-.7 4.2L12 8.5V10H4V8.5l2.2-2.3zM8 10v4.2" /></svg>
                </button>
                <button type="button" class="icon" aria-label={'Sao chép link ' + item.name} title={copied === id ? 'Đã sao chép' : 'Sao chép link'} on:click={() => copy(item.url, id)}>
                  {#if copied === id}
                    <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="#188038" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 8.5l3.2 3.2L13 5" /></svg>
                  {:else}
                    <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round" aria-hidden="true"><rect x="5.5" y="5.5" width="8" height="8" rx="1.5" /><path d="M10.5 5.5V4A1.5 1.5 0 0 0 9 2.5H4A1.5 1.5 0 0 0 2.5 4v5A1.5 1.5 0 0 0 4 10.5h1.5" /></svg>
                  {/if}
                </button>
                <button type="button" class="icon" disabled={working} aria-label={'Xóa khỏi danh sách ' + item.name} title="Xóa khỏi danh sách (không xóa bảng trên Google)" on:click={() => remove(item)}>
                  <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true"><path d="M4 4l8 8M12 4l-8 8" /></svg>
                </button>
              </div>
            {/each}
          </section>
        {:else}
          <div class="none">{recent.length ? 'Không có bảng nào khớp từ khóa.' : 'Chưa có bảng nào. Dán link ở trên để mở bảng đầu tiên.'}</div>
        {/each}
      </div>
    </div>
  </div>

  <div class="foot">
    <span class="grow undo" role="status">{#if removed}<span>Đã xóa “{removed.name}” khỏi danh sách.</span> <button type="button" disabled={working} on:click={undoRemove}>Hoàn tác</button>{/if}</span>
    <button type="button" disabled={working} on:click={close}>Đóng</button>
  </div>
</dialog>

<style>
  .gsheet-dialog { width: min(660px, 95vw); }
  .gsheet-dialog form { display: flex; flex-direction: column; justify-content: flex-start; gap: 6px; margin: 0; }
  .gsheet-dialog label, h3 { font-weight: 600; font-size: var(--fs); }
  .url-row { display: flex; gap: 8px; }
  .url-row input { flex: 1; min-width: 0; padding: 7px 10px; border-radius: 6px; }
  .go, .google-btn { padding: 6px 14px; border-radius: 6px; background: var(--ui-action); border-color: var(--ui-action); color: #fff; font-weight: 600; }
  .go:hover:enabled, .google-btn:hover:enabled { background: var(--ui-action-hover); border-color: var(--ui-action-hover); }
  .note { overflow-wrap: anywhere; }
  .fix { margin-top: 6px; }
  .account { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; padding: 8px 11px; border: 1px solid var(--ui-border); border-radius: 8px; background: var(--ui-ribbon); }
  .who { flex: 1; min-width: 200px; display: flex; flex-direction: column; }
  .who b { font-size: var(--fs); overflow-wrap: anywhere; }
  .config-form textarea { width: 100%; box-sizing: border-box; resize: vertical; padding: 7px 9px; border-radius: 6px; font-family: var(--mono-font); font-size: var(--fs-mono); }
  .body > .recent { flex: 1 0 220px; min-height: 0; display: flex; flex-direction: column; gap: 8px; }
  h3 { margin: 0; }
  .list { flex: 1 1 0; min-height: 0; overflow: auto; border: 1px solid var(--ui-border); border-radius: 8px; }
  h4 { position: sticky; top: 0; z-index: 1; margin: 0; padding: 5px 12px; background: var(--ui-ribbon); color: var(--ui-muted); font-size: var(--fs-small); font-weight: 600; }
  .item { display: flex; align-items: center; gap: 2px; padding-right: 6px; border-bottom: 1px solid var(--ui-border); }
  .item:hover, .item:focus-within { background: var(--ui-hover); }
  .item.current { background: var(--ui-success-soft); }
  .open { flex: 1; min-width: 0; display: flex; flex-direction: column; align-items: flex-start; gap: 1px; padding: 7px 12px; border: 0; background: transparent; text-align: left; }
  .open:hover:enabled, .open:active:enabled { background: transparent; }
  .open:focus-visible { outline-offset: -2px; }
  .title { max-width: 100%; overflow: hidden; text-overflow: ellipsis; font-weight: 600; }
  .icon { display: inline-flex; align-items: center; justify-content: center; flex: none; width: 30px; height: 30px; padding: 0; border: 0; border-radius: 6px; background: transparent; color: var(--ui-muted); }
  .icon:hover:enabled { background: var(--ui-hover); color: var(--ui-text); }
  .icon.on { color: var(--ui-accent); }
  .undo { display: flex; align-items: center; gap: 8px; min-width: 0; }
  .undo span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
</style>
