<script>
  import { tick } from 'svelte';
  import {cancelableOpen} from './cancelable-open.js';
  import {
    gsheetAuthStatus,
    gsheetSelectServiceAccount,
    gsheetRecentList,
    gsheetListTargetTabs
  } from './files.js';
  import {
    classifyFiles
  } from './excel-upload.js';
  import {
    suggestPushTabName,
    extractSpreadsheetIdFromInput,
    loadSavedPushLinks,
    upsertSavedPushLink,
    removeSavedPushLink,
    selectCodeTabIds
  } from './sheet-push.js';

  export let hasWorkbook = false;
  export let activeSourceKind = '';
  export let currentGoogleUrl = '';
  export let currentGoogleTitle = '';
  export let activeSheetName = '';
  export let activeSheetId = '';
  export let sheetCount = 0;
  export let sheets = [];
  export let folderEntries = [];
  export let activeFolderEntryId = '';
  export let workbookName = '';
  export let onopen = async () => {};
  export let onpush = async () => {};
  export let onmessage = () => {};

  let dialog;
  let urlInput;
  let targetInput;
  let mode = 'open';
  let auth = { configured: false, clientEmail: '', projectId: '', fileName: '', source: '', warning: '' };
  let recent = [];
  let savedLinks = [];
  let openUrl = '';
  let pushUrl = '';
  let pushLabelDraft = '';
  let saveLinkOpen = false;
  let pushScope = 'active';
  let pushTabName = '';
  let selectedSheetIds = [];
  let selectedFolderIds = [];
  let overwrite = false;
  let catalogFormat = false;
  let busy = false;
  let openingController=null, openCanCancel=false, openProgress='';
  let pushProgressText = '';
  let issue = '';
  let notice = '';
  let copiedEmail = false;
  let copiedLink = false;
  let lastPushResult = null;
  let recentQuery = '';
  let targetTabsState = { urlKey: '', title: '', tabs: null, loading: false, error: '' };
  const RECENT_PIN_KEY = 'doi-chieu.pinnedRecentSheets.v1';
  let pinnedRecentIds = loadPinnedRecentIds();

  function loadPinnedRecentIds() {
    try {
      const raw = JSON.parse(localStorage.getItem(RECENT_PIN_KEY) || '[]');
      return Array.isArray(raw) ? raw.filter(Boolean) : [];
    } catch { return []; }
  }
  function togglePinRecent(id) {
    pinnedRecentIds = pinnedRecentIds.includes(id)
      ? pinnedRecentIds.filter(x => x !== id)
      : [id, ...pinnedRecentIds];
    try { localStorage.setItem(RECENT_PIN_KEY, JSON.stringify(pinnedRecentIds)); } catch {}
  }

  $: visibleSheets = (Array.isArray(sheets) ? sheets : []).filter(s => s && s.visible !== false);
  $: canPush = hasWorkbook || (Array.isArray(folderEntries) && folderEntries.length > 0);
  $: selectedSheetSet = new Set(selectedSheetIds);
  $: selectedFolderSet = new Set(selectedFolderIds);
  $: filteredRecent = (() => {
    const q = String(recentQuery || '').trim().toLocaleLowerCase('vi');
    const pinSet = new Set(pinnedRecentIds);
    const list = recent.filter(item =>
      !q ||
      String(item.title || '').toLocaleLowerCase('vi').includes(q) ||
      String(item.spreadsheetId || '').toLowerCase().includes(q)
    );
    return [...list].sort((a, b) => Number(pinSet.has(b.spreadsheetId)) - Number(pinSet.has(a.spreadsheetId)));
  })();
  $: pushTargetId = extractSpreadsheetIdFromInput(pushUrl) || String(pushUrl || '').trim();
  $: matchingTargetTabs = targetTabsState.urlKey && targetTabsState.urlKey === pushTargetId ? targetTabsState.tabs : null;
  $: sheetStatusById = new Map(
    classifyFiles(
      visibleSheets.map(s => ({ id: s.id, name: s.name, tabName: s.name, checkExt: false })),
      matchingTargetTabs
    ).map(x => [x.id, x])
  );
  $: folderStatusById = new Map(
    classifyFiles(
      (folderEntries || []).map(e => ({ id: e.id, name: e.name })),
      matchingTargetTabs
    ).map(x => [x.id, x])
  );

  export async function showDialog(initialMode = 'open') {
    mode = initialMode === 'push' && canPush ? 'push' : 'open';
    issue = '';
    notice = '';
    pushProgressText = '';
    lastPushResult = null;
    copiedEmail = false;
    copiedLink = false;
    saveLinkOpen = false;
    pushLabelDraft = '';
    pushScope = hasWorkbook ? 'active' : 'folder';
    pushTabName = suggestPushTabName(workbookName, activeSheetName, sheetCount);
    const codeIds = selectCodeTabIds(visibleSheets);
    selectedSheetIds = codeIds.length
      ? codeIds
      : activeSheetId
        ? [activeSheetId]
        : visibleSheets.slice(0, 1).map(s => s.id);
    selectedFolderIds = activeFolderEntryId
      ? [activeFolderEntryId]
      : (folderEntries || []).slice(0, 1).map(e => e.id);
    savedLinks = loadSavedPushLinks();
    if (currentGoogleUrl && !openUrl) openUrl = currentGoogleUrl;
    if (currentGoogleUrl && !pushUrl) pushUrl = currentGoogleUrl;
    if (!dialog.open) dialog.showModal();
    await refreshMeta();
    await tick();
    if (mode === 'open') {
      urlInput?.focus();
      urlInput?.select();
    } else {
      targetInput?.focus();
      targetInput?.select();
    }
  }

  async function refreshMeta() {
    try {
      const [st, list] = await Promise.all([
        gsheetAuthStatus(),
        gsheetRecentList().catch(() => [])
      ]);
      auth = st || auth;
      recent = Array.isArray(list) ? list : [];
      if (!pushUrl && recent.length) {
        pushUrl = recent[0].url || recent[0].spreadsheetId;
      }
    } catch (e) {
      issue = String(e?.message || e);
    }
  }

  async function pickServiceAccount() {
    if (busy) return;
    busy = true;
    issue = '';
    notice = '';
    try {
      const next = await gsheetSelectServiceAccount();
      if (next) {
        auth = next;
        notice = 'Đã cập nhật Service Account: ' + next.clientEmail;
        onmessage(notice);
      }
    } catch (e) {
      issue = String(e?.message || e);
    } finally {
      busy = false;
    }
  }

  async function copyText(text, kind) {
    if (!text) return;
    try {
      await navigator.clipboard.writeText(text);
      if (kind === 'email') {
        copiedEmail = true;
        setTimeout(() => { copiedEmail = false; }, 1800);
      } else {
        copiedLink = true;
        setTimeout(() => { copiedLink = false; }, 1800);
      }
    } catch {
      notice = text;
    }
  }

  async function submitOpen(target = openUrl) {
    const link = String(target || '').trim();
    if (!link) {
      issue = 'Hãy dán liên kết hoặc mã ID bảng tính Google Sheets.';
      return;
    }
    if (!auth.configured) {
      issue = 'Chưa có tệp khóa Service Account (.json). Hãy bấm “Chọn file JSON…” ở khung phía trên.';
      return;
    }
    busy = true;
    issue = '';
    notice = '';
    const controller=new AbortController();
    openingController=controller;openCanCancel=true;openProgress='Đang chuẩn bị mở Google Sheets…';
    try {
      const opened=await cancelableOpen(controller.signal,()=>onopen(link,{
        signal:controller.signal,
        onProgress:text=>{if(!controller.signal.aborted)openProgress=text;},
        onReady:()=>{openCanCancel=false;openProgress='Đang hiển thị bảng…';}
      }));
      if(opened!==false)dialog.close();
    } catch (e) {
      if(controller.signal.aborted)notice='Đã hủy mở Google Sheets. Bạn có thể thử lại hoặc đóng cửa sổ này.';
      else issue = String(e?.message || e);
    } finally {
      if(openingController===controller){openingController=null;openCanCancel=false;openProgress='';}
      busy = false;
    }
  }

  function toggleChoice(list, id) {
    return list.includes(id) ? list.filter(x => x !== id) : [...list, id];
  }

  async function pastePushUrl() {
    if (busy) return;
    try {
      const clip = (await navigator.clipboard.readText()).trim();
      if (clip) {
        pushUrl = clip;
        issue = '';
      }
    } catch {
      targetInput?.focus();
    }
  }

  function confirmSaveLink() {
    const clean = String(pushUrl || '').trim();
    if (!clean) {
      issue = 'Hãy dán liên kết Google Sheets trước khi lưu.';
      return;
    }
    const recentMatch = recent.find(r => r.spreadsheetId === extractSpreadsheetIdFromInput(clean));
    const label = String(pushLabelDraft || '').trim() || recentMatch?.title || '';
    savedLinks = upsertSavedPushLink({ url: clean, label });
    saveLinkOpen = false;
    pushLabelDraft = '';
    notice = 'Đã lưu link Sheet hay dùng.';
  }

  function removePinnedLink(idOrUrl) {
    savedLinks = removeSavedPushLink(idOrUrl);
  }

  async function checkTargetTabs() {
    const link = String(pushUrl || '').trim();
    if (!link) {
      issue = 'Hãy nhập hoặc dán link Google Sheets đích trước khi kiểm tra tab.';
      return;
    }
    if (!auth.configured) {
      issue = 'Chưa có tệp khóa Service Account (.json).';
      return;
    }
    const urlKey = extractSpreadsheetIdFromInput(link) || link;
    targetTabsState = { urlKey, title: '', tabs: null, loading: true, error: '' };
    issue = '';
    try {
      const res = await gsheetListTargetTabs(link);
      targetTabsState = {
        urlKey,
        title: res.title || '',
        tabs: Array.isArray(res.tabs) ? res.tabs : [],
        loading: false,
        error: ''
      };
      notice = `Đã đọc nhanh ${res.tabs?.length || 0} tab trên “${res.title || urlKey}”.`;
    } catch (e) {
      targetTabsState = { urlKey, title: '', tabs: null, loading: false, error: String(e?.message || e) };
      issue = targetTabsState.error;
    }
  }

  async function submitPush() {
    const link = String(pushUrl || '').trim();
    if (!link) {
      issue = 'Hãy nhập liên kết hoặc chọn bảng tính Google Sheets đích.';
      return;
    }
    if (!auth.configured) {
      issue = 'Chưa có tệp khóa Service Account (.json). Hãy bấm “Chọn file JSON…” ở khung phía trên.';
      return;
    }
    if (pushScope === 'active' && !String(pushTabName || '').trim()) {
      issue = 'Hãy nhập tên tab đích trên Google Sheets.';
      return;
    }
    if (pushScope === 'selected' && !selectedSheetIds.length) {
      issue = 'Hãy chọn ít nhất 1 sheet để đẩy lên Google Sheets.';
      return;
    }
    if (pushScope === 'folder' && !selectedFolderIds.length) {
      issue = 'Hãy chọn ít nhất 1 file Excel trong thư mục để đẩy lên Google Sheets.';
      return;
    }
    busy = true;
    issue = '';
    notice = '';
    pushProgressText = '';
    lastPushResult = null;
    try {
      const res = await onpush({
        targetUrlOrId: link,
        scope: pushScope,
        tabName: String(pushTabName || '').trim(),
        selectedIds: selectedSheetIds,
        folderEntryIds: selectedFolderIds,
        overwrite,
        catalogFormat,
        onProgress: p => {
          pushProgressText = p?.phase === 'read'
            ? `Đang đọc file ${p.current}/${p.total} (${p.name})…`
            : `Đang đẩy ${p.current}/${p.total} (${p.name})…`;
        }
      });
      if (res) {
        lastPushResult = res;
        notice = `Đã đẩy ${res.pushedTabs.length} tab (${res.pushedTabs.slice(0, 6).join(', ')}${res.pushedTabs.length > 6 ? `, +${res.pushedTabs.length - 6}` : ''}) lên “${res.spreadsheetTitle}”.`;
        recent = await gsheetRecentList().catch(() => recent);
      }
    } catch (e) {
      issue = String(e?.message || e);
    } finally {
      pushProgressText = '';
      busy = false;
    }
  }
</script>

<dialog bind:this={dialog} class="gsheets-dialog" aria-labelledby="gsheets-dialog-title" on:cancel={e=>{if(busy){e.preventDefault();if(openingController&&openCanCancel)openingController.abort();}}}>
  <div class="dlg-head">
    <h2 id="gsheets-dialog-title">Google Sheets</h2>
    <button type="button" class="close-x" disabled={busy} aria-label="Đóng hộp thoại" on:click={() => dialog.close()}>✕</button>
  </div>

  <section class="sa-box" class:sa-missing={!auth.configured} aria-label="Tài khoản Service Account">
    <div class="sa-info">
      <div class="sa-title">
        <span class="dot" class:ok={auth.configured}></span>
        <strong>{auth.configured ? 'Service Account đã sẵn sàng' : 'Chưa cấu hình Service Account JSON'}</strong>
        {#if auth.fileName}<span class="sa-file">({auth.fileName})</span>{/if}
      </div>
      {#if auth.configured}
        <div class="sa-email-row">
          <code title="Chia sẻ bảng tính Google Sheets cho địa chỉ này">{auth.clientEmail}</code>
          <button type="button" class="mini" on:click={() => copyText(auth.clientEmail, 'email')}>
            {copiedEmail ? '✓ Đã chép' : 'Sao chép email'}
          </button>
        </div>
        <small>Chia sẻ bảng tính Google Sheets cho email trên với quyền <b>Người chỉnh sửa</b> để xem, sửa và lưu trực tiếp.</small>
      {:else}
        <small>Chọn tệp khóa <code>.json</code> của Google Cloud Service Account để kết nối trực tiếp không cần đăng nhập trình duyệt.</small>
      {/if}
      {#if auth.warning}<small class="warn-text">{auth.warning}</small>{/if}
    </div>
    <button type="button" disabled={busy} on:click={pickServiceAccount}>
      {auth.configured ? 'Đổi file JSON…' : 'Chọn file JSON…'}
    </button>
  </section>

  <div class="mode-tabs" role="tablist" aria-label="Chế độ thao tác Google Sheets">
    <button
      type="button"
      role="tab"
      aria-selected={mode === 'open'}
      class:active={mode === 'open'}
      disabled={busy}
      on:click={() => { mode = 'open'; issue = ''; notice = ''; }}>
      Mở &amp; Sửa Google Sheets
    </button>
    <button
      type="button"
      role="tab"
      aria-selected={mode === 'push'}
      class:active={mode === 'push'}
      disabled={busy || !canPush}
      title={canPush ? 'Đẩy dữ liệu sheet hoặc file Excel lên link Google Sheets đích' : 'Mở một file Excel, thư mục Excel hoặc Google Sheets trước khi đẩy'}
      on:click={() => { mode = 'push'; issue = ''; notice = ''; }}>
      Đẩy lên link Sheet
    </button>
  </div>

  {#if mode === 'open'}
    <form class="panel" on:submit|preventDefault={() => submitOpen(openUrl)}>
      <label class="field-label" for="gsheet-open-url">Liên kết hoặc mã ID bảng tính Google Sheets</label>
      <div class="url-row">
        <input
          id="gsheet-open-url"
          bind:this={urlInput}
          bind:value={openUrl}
          disabled={busy}
          placeholder="https://docs.google.com/spreadsheets/d/.../edit#gid=..."
          autocomplete="off"
        />
        <button type="submit" class="primary" disabled={busy}>
          {busy ? 'Đang mở…' : 'Mở bảng tính'}
        </button>
        {#if openingController}
          <button type="button" disabled={!openCanCancel} on:click={()=>openingController?.abort()}>Hủy mở</button>
        {/if}
      </div>
      {#if openProgress}<p class="hint" role="status">{openProgress}</p>{/if}
      <small class="hint">Nếu liên kết có <code>#gid=...</code>, ứng dụng sẽ tự động mở đúng tab đó. Sửa ô trên bảng hoặc bằng <b>Chữ nổi</b> rồi nhấn <kbd>Ctrl+S</kbd> để lưu trực tiếp lên Google Sheets.</small>

      {#if activeSourceKind === 'google' && currentGoogleUrl}
        <div class="current-banner">
          <span>Đang mở: <strong>{currentGoogleTitle || 'Google Sheets'}</strong></span>
          <button type="button" class="mini" on:click={() => copyText(currentGoogleUrl, 'link')}>
            {copiedLink ? '✓ Đã chép link' : 'Chép link tab đang xem'}
          </button>
        </div>
      {/if}

      {#if recent.length}
        <div class="recent-section">
          <div class="recent-head">
            <span class="recent-title">Bảng tính Google Sheets gần đây ({recent.length})</span>
            <input type="search" class="recent-search" bind:value={recentQuery} placeholder="Tìm theo tên hoặc ID…" aria-label="Tìm bảng tính gần đây" />
          </div>
          <div class="recent-list">
            {#each filteredRecent as item (item.spreadsheetId)}
              {@const pinned = pinnedRecentIds.includes(item.spreadsheetId)}
              <div class="recent-item" class:pinned>
                <button type="button" class="mini pin-btn" class:pinned title={pinned ? 'Bỏ ghim' : 'Ghim lên đầu'} aria-pressed={pinned} on:click={() => togglePinRecent(item.spreadsheetId)}>★</button>
                <div class="recent-meta">
                  <strong title={item.title}>{item.title || item.spreadsheetId}</strong>
                  <small title={item.url}>{item.spreadsheetId}{item.gid !== null && item.gid !== undefined ? ` · gid=${item.gid}` : ''}</small>
                </div>
                <button type="button" class="mini" disabled={busy} title="Sao chép link" on:click={() => copyText(item.url || item.spreadsheetId, 'link')}>Chép</button>
                <button type="button" disabled={busy} on:click={() => { openUrl = item.url || item.spreadsheetId; submitOpen(openUrl); }}>
                  Mở
                </button>
              </div>
            {:else}
              <p class="hint" style="padding:8px 10px;margin:0">Không có bảng tính khớp từ khóa.</p>
            {/each}
          </div>
        </div>
      {/if}
    </form>
  {:else}
    <form class="panel" on:submit|preventDefault={submitPush}>
      {#if hasWorkbook}
        <p class="source-note">Nguồn đang mở: <strong>{workbookName || 'Bảng tính'}</strong> ({sheetCount} sheet · đang xem tab <strong>{activeSheetName}</strong>)</p>
      {:else}
        <p class="source-note">Thư mục Excel đang mở có <strong>{folderEntries.length}</strong> tệp sẵn sàng đẩy lên Google Sheets.</p>
      {/if}

      <div class="field-head">
        <label class="field-label" for="gsheet-push-url">Liên kết hoặc mã ID Google Sheets đích</label>
        <div class="url-mini-actions">
          <button type="button" class="mini" disabled={busy || targetTabsState.loading || !pushUrl} on:click={checkTargetTabs} title="Đọc nhanh tên tab trên bảng tính đích để kiểm tra trùng trước khi đẩy">
            {targetTabsState.loading ? 'Đang kiểm tra…' : 'Kiểm tra tab đích'}
          </button>
          <button type="button" class="mini" disabled={busy} on:click={pastePushUrl} title="Dán link từ bộ nhớ tạm">Dán link</button>
          {#if pushUrl}
            <button type="button" class="mini" disabled={busy} on:click={() => { pushUrl = ''; targetInput?.focus(); }} title="Xóa để nhập link khác">Xóa</button>
            <button type="button" class="mini" disabled={busy} on:click={() => { saveLinkOpen = !saveLinkOpen; pushLabelDraft = ''; }} title="Lưu link này để dùng lại nhanh">+ Lưu link</button>
          {/if}
        </div>
      </div>
      <input
        id="gsheet-push-url"
        bind:this={targetInput}
        bind:value={pushUrl}
        disabled={busy}
        placeholder="https://docs.google.com/spreadsheets/d/..."
        autocomplete="off"
      />
      {#if saveLinkOpen}
        <div class="pin-link-bar">
          <input
            type="text"
            bind:value={pushLabelDraft}
            maxlength="40"
            placeholder="Tên gợi nhớ cho link (vd: Long Bình, Rà soát T12…)"
            disabled={busy}
          />
          <button type="button" class="mini primary" disabled={busy} on:click={confirmSaveLink}>Lưu</button>
          <button type="button" class="mini" disabled={busy} on:click={() => { saveLinkOpen = false; }}>Hủy</button>
        </div>
      {/if}

      {#if savedLinks.length}
        <div class="chips-block">
          <span class="chips-label">Link đã lưu:</span>
          <div class="quick-chips" aria-label="Link Sheet đã lưu">
            {#each savedLinks as item (item.id)}
              <span class="chip-wrap">
                <button
                  type="button"
                  class="chip chip-saved"
                  class:selected={pushUrl.includes(item.id) || pushUrl.trim() === item.url}
                  disabled={busy}
                  title={item.url}
                  on:click={() => { pushUrl = item.url; }}>
                  ★ {item.label}
                </button>
                <button
                  type="button"
                  class="chip-del"
                  disabled={busy}
                  aria-label={'Bỏ lưu ' + item.label}
                  on:click={() => removePinnedLink(item.id)}>×</button>
              </span>
            {/each}
          </div>
        </div>
      {/if}

      {#if recent.length}
        <div class="chips-block">
          <span class="chips-label">Gần đây:</span>
          <div class="quick-chips" aria-label="Chọn nhanh bảng đích gần đây">
            {#each recent.slice(0, 5) as item (item.spreadsheetId)}
              <button
                type="button"
                class="chip"
                class:selected={pushUrl.includes(item.spreadsheetId)}
                disabled={busy}
                on:click={() => { pushUrl = item.url || item.spreadsheetId; }}>
                {item.title || item.spreadsheetId.slice(0, 12)}
              </button>
            {/each}
          </div>
        </div>
      {/if}

      <fieldset class="scope-group" disabled={busy}>
        <legend>Phạm vi đẩy</legend>
        {#if hasWorkbook}
          <label class="radio-row">
            <input type="radio" bind:group={pushScope} value="active" />
            <span>Chỉ sheet đang xem (<strong>{activeSheetName}</strong>)</span>
          </label>
          {#if pushScope === 'active'}
            <div class="sub-field">
              <label for="gsheet-push-tabname">Tên tab tạo/cập nhật trên Google Sheets:</label>
              <input id="gsheet-push-tabname" bind:value={pushTabName} maxlength="100" required />
            </div>
          {/if}
          {#if visibleSheets.length > 1}
            <label class="radio-row">
              <input type="radio" bind:group={pushScope} value="selected" />
              <span>Chọn các sheet cụ thể ({selectedSheetIds.length}/{visibleSheets.length} tab)</span>
            </label>
            {#if pushScope === 'selected'}
              <div class="picker-box">
                <div class="picker-actions">
                  <button type="button" class="mini" on:click={() => { selectedSheetIds = visibleSheets.map(s => s.id); }}>Chọn tất cả</button>
                  <button type="button" class="mini" on:click={() => { selectedSheetIds = selectCodeTabIds(visibleSheets); }}>Chỉ tab có mã</button>
                  <button type="button" class="mini" on:click={() => { selectedSheetIds = []; }}>Bỏ chọn</button>
                </div>
                <div class="picker-list">
                  {#each visibleSheets as s (s.id)}
                    {@const st = sheetStatusById.get(s.id)}
                    <label class="picker-item" title={st?.reason || s.name}>
                      <input type="checkbox" checked={selectedSheetSet.has(s.id)} on:change={() => { selectedSheetIds = toggleChoice(selectedSheetIds, s.id); }} />
                      <span>{s.name}</span>
                      {#if st && st.status !== 'unknown'}
                        <em class="tab-badge" class:exists={st.status === 'exists'} class:new={st.status === 'new'} class:bad={st.status === 'invalid' || st.status === 'repeat'}>
                          {st.status === 'new' ? 'Mới' : st.status === 'exists' ? 'Đã có' : 'Lỗi'}
                        </em>
                      {/if}
                    </label>
                  {/each}
                </div>
              </div>
            {/if}
            <label class="radio-row">
              <input type="radio" bind:group={pushScope} value="all" />
              <span>Toàn bộ các sheet đang mở ({visibleSheets.length} tab, giữ nguyên tên từng tab)</span>
            </label>
          {/if}
        {/if}

        {#if folderEntries.length > 0}
          <label class="radio-row">
            <input type="radio" bind:group={pushScope} value="folder" />
            <span>Chọn file Excel trong thư mục đang mở ({selectedFolderIds.length}/{folderEntries.length} file)</span>
          </label>
          {#if pushScope === 'folder'}
            <div class="picker-box">
              <div class="picker-actions">
                <button type="button" class="mini" on:click={() => { selectedFolderIds = folderEntries.map(e => e.id); }}>Chọn tất cả</button>
                <button type="button" class="mini" on:click={() => { selectedFolderIds = []; }}>Bỏ chọn</button>
              </div>
              <div class="picker-list">
                {#each folderEntries as entry (entry.id)}
                  {@const st = folderStatusById.get(entry.id)}
                  <label class="picker-item" title={st?.reason || entry.name}>
                    <input type="checkbox" checked={selectedFolderSet.has(entry.id)} on:change={() => { selectedFolderIds = toggleChoice(selectedFolderIds, entry.id); }} />
                    <span>{entry.name}</span>
                    {#if st && st.status !== 'unknown'}
                      <em class="tab-badge" class:exists={st.status === 'exists'} class:new={st.status === 'new'} class:bad={st.status === 'invalid' || st.status === 'repeat'}>
                        {st.status === 'new' ? 'Mới' : st.status === 'exists' ? 'Đã có' : st.status === 'repeat' ? 'Trùng' : 'Lỗi'}
                      </em>
                    {/if}
                  </label>
                {/each}
              </div>
            </div>
          {/if}
        {/if}
      </fieldset>

      <div class="checks">
        <label class="check-row">
          <input type="checkbox" bind:checked={overwrite} disabled={busy} />
          <span>Ghi đè nếu tab cùng tên đã tồn tại trên bảng tính đích</span>
        </label>
        <label class="check-row">
          <input type="checkbox" bind:checked={catalogFormat} disabled={busy} />
          <span>Áp dụng định dạng chuẩn mục lục (cột A–G chuẩn px, Times New Roman 15, kẻ khung từ hàng 4, ẩn cột H)</span>
        </label>
      </div>

      <div class="push-actions">
        {#if pushProgressText}<span class="progress-text">{pushProgressText}</span>{/if}
        <button type="submit" class="primary" disabled={busy}>
          {busy ? 'Đang đẩy dữ liệu…' : 'Đẩy lên Google Sheets'}
        </button>
      </div>

      {#if lastPushResult}
        <div class="push-done">
          <div class="push-done-actions">
            <button type="button" class="primary" disabled={busy} on:click={() => submitOpen(lastPushResult.url)}>
              Mở bảng Google Sheets này ngay
            </button>
            <button type="button" disabled={busy} on:click={() => copyText(lastPushResult.url, 'link')}>
              {copiedLink ? '✓ Đã chép liên kết' : 'Sao chép liên kết'}
            </button>
          </div>
        </div>
      {/if}
    </form>
  {/if}

  {#if issue}<p class="alert-err" role="alert">{issue}</p>{/if}
  {#if notice}<p class="alert-ok" role="status">{notice}</p>{/if}

  <div class="dlg-foot">
    <button type="button" disabled={busy} on:click={() => dialog.close()}>Đóng</button>
  </div>
</dialog>

<style>
  .gsheets-dialog {
    width: min(680px, 95vw);
    max-width: 95vw;
    max-height: 90dvh;
    overflow: auto;
    padding: 18px 20px;
  }
  .dlg-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 12px;
  }
  .dlg-head h2 {
    margin: 0;
    font-size: 18px;
    color: #1f3b2e;
  }
  .close-x {
    min-width: 28px;
    height: 28px;
    padding: 0;
    border-color: transparent;
    background: transparent;
    font-size: 15px;
  }
  .sa-box {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 12px;
    padding: 10px 12px;
    border-radius: 6px;
    background: #eef6f2;
    border: 1px solid #bcd6c8;
    margin-bottom: 14px;
  }
  .sa-box.sa-missing {
    background: #fff7e6;
    border-color: #e6cb94;
  }
  .sa-info {
    flex: 1;
    min-width: 0;
  }
  .sa-title {
    display: flex;
    align-items: center;
    gap: 7px;
    font-size: 13px;
  }
  .sa-file {
    color: #556b79;
    font-size: 12px;
  }
  .dot {
    width: 8px;
    height: 8px;
    border-radius: 50%;
    background: #d08728;
    flex: none;
  }
  .dot.ok {
    background: #237a57;
  }
  .sa-email-row {
    display: flex;
    align-items: center;
    flex-wrap: wrap;
    gap: 8px;
    margin: 6px 0 4px;
  }
  .sa-email-row code {
    font-size: 12px;
    padding: 2px 6px;
    background: #fff;
    border: 1px solid #c9dad1;
    border-radius: 4px;
    overflow-wrap: anywhere;
    user-select: all;
  }
  .sa-info small {
    display: block;
    color: #4b6170;
    font-size: 11.5px;
    line-height: 1.4;
  }
  .warn-text {
    color: #a63a22 !important;
    margin-top: 3px;
  }
  .mini {
    font-size: 11.5px;
    padding: 2px 8px;
    height: 24px;
  }
  .mode-tabs {
    display: flex;
    gap: 4px;
    border-bottom: 1px solid #d4dfe5;
    margin-bottom: 14px;
  }
  .mode-tabs button {
    border-bottom-left-radius: 0;
    border-bottom-right-radius: 0;
    border-bottom: 2px solid transparent;
    background: #f5f8fa;
    color: #435867;
    padding: 6px 12px;
    font-weight: 500;
  }
  .mode-tabs button.active {
    background: #fff;
    color: #1f5c46;
    border-color: #cbd8df;
    border-bottom-color: #236b50;
    font-weight: 650;
  }
  .panel {
    display: flex;
    flex-direction: column;
    gap: 8px;
  }
  .field-label {
    font-size: 12.5px;
    font-weight: 600;
    color: #293e4d;
  }
  .url-row {
    display: flex;
    gap: 8px;
  }
  .url-row input,
  .panel > input {
    flex: 1;
    min-width: 0;
    padding: 6px 9px;
    height: 32px;
  }
  .hint {
    color: #566b7a;
    font-size: 11.5px;
    line-height: 1.4;
  }
  .current-banner {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    padding: 7px 10px;
    border-radius: 5px;
    background: #f1f6f9;
    border: 1px solid #d2dfe7;
    font-size: 12.5px;
  }
  .recent-section {
    margin-top: 6px;
  }
  .recent-title {
    font-size: 12px;
    font-weight: 600;
    color: #4d6272;
    margin-bottom: 5px;
  }
  .recent-list {
    max-height: 185px;
    overflow: auto;
    border: 1px solid #d9e3e8;
    border-radius: 6px;
    divide-y: 1px solid #e7eef2;
  }
  .recent-item {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding: 7px 10px;
    border-bottom: 1px solid #ebf0f3;
  }
  .recent-item:last-child {
    border-bottom: 0;
  }
  .recent-meta {
    min-width: 0;
    flex: 1;
  }
  .recent-meta strong {
    display: block;
    font-size: 12.5px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .recent-meta small {
    display: block;
    color: #667b8a;
    font-size: 11px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .source-note {
    margin: 0 0 4px;
    padding: 7px 10px;
    background: #f4f7f9;
    border: 1px solid #dae4ea;
    border-radius: 5px;
    font-size: 12.5px;
  }
  .quick-chips {
    display: flex;
    flex-wrap: wrap;
    gap: 5px;
  }
  .chip {
    font-size: 11.5px;
    padding: 3px 9px;
    border-radius: 999px;
    background: #f3f7f9;
  }
  .chip.selected {
    background: #dff0e6;
    border-color: #8bb5a0;
    color: #1f5c46;
    font-weight: 600;
  }
  .scope-group {
    border: 1px solid #d7e1e7;
    border-radius: 6px;
    padding: 8px 11px 10px;
    margin: 4px 0 2px;
  }
  .scope-group legend {
    font-size: 12px;
    font-weight: 600;
    padding: 0 5px;
    color: #3e5565;
  }
  .radio-row,
  .check-row {
    display: flex;
    align-items: center;
    gap: 7px;
    font-size: 12.5px;
    margin: 5px 0;
    cursor: pointer;
  }
  .sub-field {
    display: flex;
    align-items: center;
    gap: 8px;
    margin: 5px 0 7px 22px;
    font-size: 12px;
  }
  .sub-field input {
    flex: 1;
    min-width: 140px;
    padding: 4px 8px;
    height: 28px;
  }
  .checks {
    display: flex;
    flex-direction: column;
    gap: 2px;
  }
  .push-actions {
    display: flex;
    align-items: center;
    justify-content: flex-end;
    gap: 10px;
    margin-top: 4px;
  }
  .progress-text {
    flex: 1;
    font-size: 12px;
    color: #2b5a7a;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .field-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }
  .url-mini-actions {
    display: flex;
    gap: 5px;
    flex-wrap: wrap;
  }
  .pin-link-bar {
    display: flex;
    gap: 6px;
    align-items: center;
    padding: 5px 7px;
    background: #f3f7fa;
    border: 1px solid #d5e2eb;
    border-radius: 5px;
  }
  .pin-link-bar input {
    flex: 1;
    height: 27px;
    padding: 3px 8px;
    font-size: 12px;
  }
  .chips-block {
    display: flex;
    flex-direction: column;
    gap: 4px;
  }
  .chips-label {
    font-size: 11px;
    font-weight: 600;
    color: #546a7a;
  }
  .chip-wrap {
    display: inline-flex;
    align-items: center;
  }
  .chip-saved {
    border-top-right-radius: 0;
    border-bottom-right-radius: 0;
  }
  .chip-del {
    padding: 3px 6px;
    font-size: 11.5px;
    border-left: 0;
    border-top-left-radius: 0;
    border-bottom-left-radius: 0;
    border-top-right-radius: 999px;
    border-bottom-right-radius: 999px;
    background: #f3f7f9;
    color: #6b7d8c;
  }
  .chip-del:hover {
    color: #b42318;
    background: #fee2e2;
  }
  .picker-box {
    margin: 4px 0 6px 20px;
    border: 1px solid #d7e1e7;
    border-radius: 6px;
    padding: 6px 8px;
    background: #fbfcfd;
  }
  .picker-actions {
    display: flex;
    gap: 6px;
    flex-wrap: wrap;
    margin-bottom: 6px;
  }
  .picker-list {
    max-height: 145px;
    overflow: auto;
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(135px, 1fr));
    gap: 4px 8px;
  }
  .picker-item {
    display: flex;
    align-items: center;
    gap: 5px;
    font-size: 12px;
    cursor: pointer;
    min-width: 0;
  }
  .picker-item span {
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .push-done {
    padding: 9px 11px;
    background: #eaf6ef;
    border: 1px solid #a9d1ba;
    border-radius: 6px;
  }
  .push-done-actions {
    display: flex;
    gap: 8px;
    flex-wrap: wrap;
  }
  .alert-err {
    margin: 10px 0 0;
    padding: 8px 10px;
    border-radius: 5px;
    background: #fef2f2;
    border: 1px solid #fecaca;
    color: #b42318;
    font-size: 12.5px;
    line-height: 1.4;
  }
  .alert-ok {
    margin: 10px 0 0;
    padding: 8px 10px;
    border-radius: 5px;
    background: #ecfdf3;
    border: 1px solid #abefc6;
    color: #166534;
    font-size: 12.5px;
    line-height: 1.4;
  }
  .recent-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 5px;
  }
  .recent-search {
    width: 190px;
    height: 24px;
    padding: 0 7px;
    font-size: 12px;
  }
  .pin-btn {
    padding: 0 5px;
    color: #94a3b8;
    border-color: transparent;
    background: transparent;
  }
  .pin-btn.pinned {
    color: #d97706;
  }
  .tab-badge {
    font-style: normal;
    font-size: 10px;
    font-weight: 700;
    padding: 1px 5px;
    border-radius: 999px;
    flex: none;
  }
  .tab-badge.new { background: #dcfce7; color: #166534; }
  .tab-badge.exists { background: #fef3c7; color: #92400e; }
  .tab-badge.bad { background: #fee2e2; color: #991b1b; }
  .dlg-foot {
    display: flex;
    justify-content: flex-end;
    margin-top: 14px;
    padding-top: 10px;
    border-top: 1px solid #e1e9ee;
  }
</style>
