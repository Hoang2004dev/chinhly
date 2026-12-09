<script>
  import { tick } from 'svelte';
  import {
    googleAuthStatus,
    googleSaveOAuthConfig,
    googleSignIn,
    googleSignOut,
  } from './gsheet-api.js';
  import { loadRecentSheets, parseGoogleSheetUrl } from './gsheet-url.js';

  export let onopen = async () => {};
  export let onstatus = () => {};

  let dialog, urlInput;
  let auth = { configured: false, signedIn: false, email: null };
  let url = '';
  let configText = '';
  let configSecret = '';
  let showConfig = false;
  let recent = [];
  let working = false;
  let error = '';
  let notice = '';

  export async function open(initialUrl = '') {
    error = '';
    notice = '';
    url = initialUrl || '';
    recent = loadRecentSheets();
    if (!dialog.open) dialog.showModal();
    working = true;
    try {
      auth = await googleAuthStatus();
      showConfig = !auth.configured;
    } catch (e) {
      error = String(e?.message || e);
      showConfig = true;
    } finally {
      working = false;
      await tick();
      if (auth.signedIn) urlInput?.focus();
    }
  }

  function close() {
    if (!working && dialog?.open) dialog.close();
  }

  async function saveConfig() {
    if (working) return;
    error = '';
    notice = '';
    working = true;
    try {
      auth = await googleSaveOAuthConfig(configText, configSecret.trim() || null);
      configText = '';
      configSecret = '';
      showConfig = false;
      notice = 'Đã lưu cấu hình Google Cloud. Bạn có thể bấm Đăng nhập Google.';
    } catch (e) {
      error = String(e?.message || e);
    } finally {
      working = false;
    }
  }

  async function signIn() {
    if (working) return;
    error = '';
    notice = 'Đang mở trình duyệt để đăng nhập Google…';
    working = true;
    try {
      auth = await googleSignIn();
      notice = 'Đã đăng nhập Google' + (auth.email ? ': ' + auth.email : '.');
      onstatus(notice);
      await tick();
      urlInput?.focus();
    } catch (e) {
      error = String(e?.message || e);
      notice = '';
    } finally {
      working = false;
    }
  }

  async function signOut() {
    if (working) return;
    error = '';
    notice = '';
    working = true;
    try {
      auth = await googleSignOut();
      notice = 'Đã đăng xuất tài khoản Google.';
      onstatus(notice);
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
      error = 'Hãy đăng nhập tài khoản Google trước khi mở link.';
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

<dialog bind:this={dialog} class="gsheet-dialog" aria-label="Mở Google Sheet trực tiếp" on:cancel|preventDefault={close}>
  <h2>Mở Google Sheet trực tiếp</h2>

  <div class="account-box">
    <div class="account-info">
      <strong>Tài khoản Google</strong>
      {#if auth.signedIn}
        <span class="badge ok">Đã đăng nhập{auth.email ? ' · ' + auth.email : ''}</span>
      {:else if auth.configured}
        <span class="badge warn">Chưa đăng nhập</span>
      {:else}
        <span class="badge warn">Chưa cấu hình Google Cloud</span>
      {/if}
    </div>
    <div class="account-actions">
      {#if auth.signedIn}
        <button disabled={working} on:click={signOut}>Đăng xuất</button>
      {:else}
        <button class="primary" disabled={working || !auth.configured} on:click={signIn}>Đăng nhập Google</button>
      {/if}
      <button disabled={working} on:click={() => (showConfig = !showConfig)}>
        {showConfig ? 'Ẩn cấu hình' : 'Cấu hình…'}
      </button>
    </div>
  </div>

  {#if showConfig}
    <div class="config-box">
      <p>Dán nguyên nội dung file JSON OAuth Desktop tải từ Google Cloud Console (xem <code>HUONG_DAN_GOOGLE_SHEET.txt</code>), hoặc nhập Client ID và Client Secret:</p>
      <textarea
        rows="4"
        aria-label="JSON cấu hình Google Cloud hoặc Client ID"
        placeholder={'{"installed":{"client_id":"...","client_secret":"..."}}'}
        bind:value={configText}
        disabled={working}
      ></textarea>
      <input
        type="password"
        aria-label="Client Secret (nếu nhập tay Client ID)"
        placeholder="Client Secret (bỏ trống nếu đã dán file JSON ở trên)"
        bind:value={configSecret}
        disabled={working}
      />
      <div class="row-end">
        <button class="primary" disabled={working || !configText.trim()} on:click={saveConfig}>Lưu cấu hình</button>
      </div>
    </div>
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
  .account-actions { display: flex; gap: 6px; align-items: center; }
  .badge { font-size: 12px; }
  .badge.ok { color: #1e6b46; }
  .badge.warn { color: #8c5a18; }
  .config-box { display: flex; flex-direction: column; gap: 8px; padding: 10px 12px; background: #fbfcfd; border: 1px solid #d5dfe5; border-radius: 6px; margin-bottom: 12px; }
  .config-box p { margin: 0; font-size: 12px; color: #4a5d6a; line-height: 1.45; }
  .config-box textarea, .config-box input { width: 100%; box-sizing: border-box; font-family: Consolas, monospace; font-size: 12px; padding: 6px 8px; border: 1px solid #c3d0d8; border-radius: 4px; }
  .row-end { display: flex; justify-content: flex-end; }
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
