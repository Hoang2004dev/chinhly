<script>
  import { tick } from 'svelte';
  import { googleAuthStatus, googleSaveServiceAccountConfig } from './gsheet-api.js';
  import { loadRecentSheets, parseGoogleSheetUrl } from './gsheet-url.js';

  export let onopen = async () => {};
  export let onstatus = () => {};

  let dialog, urlInput;
  let auth = { configured: false, signedIn: false, email: null };
  let url = '';
  let recent = [];
  let working = false;
  let error = '';
  let notice = '';
  let configText = '';
  let editingConfig = false;

  export async function open(initialUrl = '') {
    error = '';
    notice = '';
    configText = '';
    editingConfig = false;
    url = initialUrl || '';
    recent = loadRecentSheets();
    if (!dialog.open) dialog.showModal();
    working = true;
    try {
      auth = await googleAuthStatus();
    } catch (e) {
      auth = { configured: false, signedIn: false, email: null };
      error = String(e?.message || e);
    } finally {
      working = false;
      editingConfig = !auth.signedIn;
      await tick();
      if (auth.signedIn) urlInput?.focus();
    }
  }

  function clearConfigInput() {
    configText = '';
    editingConfig = false;
  }

  function close() {
    if (!working && dialog?.open) dialog.close();
  }

  async function saveConfig() {
    if (working || !configText.trim()) return;
    error = '';
    notice = '';
    working = true;
    try {
      auth = await googleSaveServiceAccountConfig(configText);
      clearConfigInput();
      notice = 'Đã lưu cấu hình tài khoản dịch vụ.';
      onstatus(notice);
      await tick();
      urlInput?.focus();
    } catch (e) {
      error = String(e?.message || e);
    } finally {
      working = false;
    }
  }

  async function submitUrl(targetUrl = url) {
    if (working) return;
    error = '';
    notice = '';
    try {
      parseGoogleSheetUrl(targetUrl);
    } catch (e) {
      error = String(e?.message || e);
      return;
    }
    if (!auth.signedIn) {
      error = 'Chưa cấu hình tài khoản dịch vụ Google Sheets. Xem HUONG_DAN_GOOGLE_SHEET.txt.';
      return;
    }
    working = true;
    try {
      const opened = await onopen(targetUrl.trim());
      if (opened !== false) dialog.close();
    } catch (e) {
      error = String(e?.message || e);
    } finally {
      working = false;
    }
  }
</script>

<dialog bind:this={dialog} class="gsheet-dialog" aria-label="Mở Google Sheet trực tiếp" on:cancel|preventDefault={close} on:close={clearConfigInput}>
  <h2>Mở Google Sheet trực tiếp</h2>

  <div class="account-box">
    <div class="account-info">
      <strong>Tài khoản dịch vụ Google Sheets</strong>
      {#if auth.signedIn}
        <span class="badge ok">Đã cấu hình{auth.email ? ' · ' + auth.email : ''}</span>
        <small>Hãy chia sẻ bảng tính với tài khoản dịch vụ này để mở và chỉnh sửa.</small>
      {:else}
        <span class="badge warn">Chưa cấu hình tài khoản dịch vụ</span>
        <small>Dán cấu hình JSON service account để kết nối Google Sheets.</small>
      {/if}
    </div>
    {#if auth.signedIn && !editingConfig}
      <button type="button" disabled={working} on:click={() => { editingConfig = true; error = ''; notice = ''; }}>Thay cấu hình</button>
    {/if}
  </div>

  {#if editingConfig}
    <form class="config-form" on:submit|preventDefault={saveConfig}>
      <label for="service-account-json">Cấu hình JSON service account</label>
      <textarea id="service-account-json" bind:value={configText} disabled={working} rows="13" spellcheck="false" autocomplete="off" placeholder={'{\n  "type": "service_account",\n  "project_id": "",\n  "private_key_id": "",\n  "private_key": "",\n  "client_email": "",\n  "client_id": "",\n  "auth_uri": "",\n  "token_uri": "",\n  "auth_provider_x509_cert_url": "",\n  "client_x509_cert_url": "",\n  "universe_domain": ""\n}'}></textarea>
      <small>Cấu hình được lưu trong tệp google-sheet.json trên máy này.</small>
      <div class="config-actions">
        <button class="primary" type="submit" disabled={working || !configText.trim()}>{working ? 'Đang lưu…' : 'Lưu cấu hình'}</button>
        {#if auth.signedIn}<button type="button" disabled={working} on:click={clearConfigInput}>Hủy</button>{/if}
      </div>
    </form>
  {/if}

  <form class="url-form" on:submit|preventDefault={() => submitUrl(url)}>
    <label for="gsheet-url-input">Đường link Google Sheet</label>
    <div class="url-row">
      <input
        id="gsheet-url-input"
        bind:this={urlInput}
        type="text"
        placeholder="https://docs.google.com/spreadsheets/d/..."
        bind:value={url}
        disabled={working}
      />
      <button type="submit" class="primary" disabled={working || !auth.signedIn || !url.trim()}>
        {working ? 'Đang mở…' : 'Mở Sheet'}
      </button>
    </div>
    <small>Mọi thay đổi nội dung ô và Chữ nổi sẽ tự động đồng bộ realtime hai chiều lên Google Sheet.</small>
  </form>

  {#if recent.length}
    <div class="recent-box">
      <strong>Mở gần đây</strong>
      <div class="recent-list">
        {#each recent as item (item.spreadsheetId)}
          <button
            class="recent-item"
            disabled={working || !auth.signedIn}
            title={item.url}
            on:click={() => submitUrl(item.url)}
          >
            <span>{item.name}</span>
            <small>{item.spreadsheetId.slice(0, 18)}…</small>
          </button>
        {/each}
      </div>
    </div>
  {/if}

  {#if notice}<p class="notice" role="status">{notice}</p>{/if}
  {#if error}<p class="err" role="alert">{error}</p>{/if}

  <div class="dialog-buttons">
    <button disabled={working} on:click={close}>Đóng</button>
  </div>
</dialog>

<style>
  .gsheet-dialog { width: min(560px, 92vw); max-height: 90dvh; overflow: auto; }
  .account-box { display: flex; align-items: center; justify-content: space-between; gap: 10px; padding: 10px 12px; background: #f3f7f5; border: 1px solid #d1dfd8; border-radius: 6px; margin-bottom: 12px; flex-wrap: wrap; }
  .account-info { display: flex; flex-direction: column; gap: 3px; }
  .badge { font-size: 12px; }
  .badge.ok { color: #1e6b46; }
  .badge.warn { color: #8c5a18; }
  .config-form { display: flex; flex-direction: column; gap: 6px; margin-bottom: 12px; }
  .config-form label { font-weight: 600; font-size: 13px; }
  .config-form textarea { width: 100%; box-sizing: border-box; resize: vertical; padding: 7px 9px; border: 1px solid #bccad3; border-radius: 4px; font-family: Consolas, monospace; }
  .config-form small { color: #637784; font-size: 12px; }
  .config-actions { display: flex; gap: 6px; }
  .url-form { display: flex; flex-direction: column; gap: 6px; margin-bottom: 12px; }
  .url-form label { font-weight: 600; font-size: 13px; }
  .url-row { display: flex; gap: 6px; }
  .url-row input { flex: 1; min-width: 0; padding: 7px 9px; border: 1px solid #bccad3; border-radius: 4px; }
  .url-form small { color: #637784; font-size: 12px; }
  .recent-box { display: flex; flex-direction: column; gap: 6px; margin-bottom: 10px; }
  .recent-box strong { font-size: 12px; color: #4c606d; }
  .recent-list { display: flex; flex-direction: column; gap: 4px; }
  .recent-item { display: flex; justify-content: space-between; align-items: center; gap: 10px; text-align: left; padding: 6px 9px; font-size: 12px; }
  .recent-item small { color: #718491; font-family: Consolas, monospace; }
  .notice { color: #1e6b46; font-size: 12px; margin: 6px 0; }
  .err { color: #a82424; font-size: 12px; margin: 6px 0; overflow-wrap: anywhere; }
</style>
