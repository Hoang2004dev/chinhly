<script>
  import { tick } from 'svelte';

  export let noteOpen = false;
  export let noteCell = '';
  export let noteDraft = '';
  export let noteHasExisting = false;
  export let noteBusy = false;
  export let noteError = '';

  export let commentsOpen = false;
  export let comments = [];
  export let commentsLoading = false;
  export let commentsError = '';
  export let pinnedCommentIds = new Set();
  export let sheetName = '';
  export let cellAddr = '';
  export let cellText = '';
  export let readOnly = false;
  export let isGoogle = false;

  export let onclosenote = () => {};
  export let oncommitnote = () => {};
  export let ondeletenote = () => {};
  export let onclosecomments = () => {};
  export let onrefreshcomments = () => {};
  export let onaddcomment = () => {};
  export let onreplycomment = () => {};
  export let ondeletecomment = () => {};
  export let onjumpcomment = () => {};
  export let ontogglepin = () => {};

  let noteInput;
  let newCommentInput;
  let newCommentText = '';
  let scope = 'cell';
  let showResolved = false;
  let replyFor = '';
  let replyDraft = '';
  let submitting = false;

  $: if (noteOpen) {
    tick().then(() => {
      noteInput?.focus();
      noteInput?.select?.();
    });
  }

  $: if (commentsOpen) {
    tick().then(() => {
      if (!replyFor) newCommentInput?.focus();
    });
  }

  $: normalizedSheet = String(sheetName || '').trim().toLowerCase();
  $: normalizedCell = String(cellAddr || '').trim().toUpperCase();

  $: cellComments = (comments || []).filter(c => {
    if (!c.cell) return false;
    const sameCell = c.cell.toUpperCase() === normalizedCell;
    const sameSheet = !c.sheet || c.sheet.trim().toLowerCase() === normalizedSheet;
    return sameCell && sameSheet;
  });

  $: visibleComments = (scope === 'cell' ? cellComments : comments || []).filter(
    c => showResolved || !c.resolved
  );

  $: resolvedCount = (scope === 'cell' ? cellComments : comments || []).filter(c => c.resolved).length;

  function formatTime(iso) {
    if (!iso) return '';
    try {
      const d = new Date(iso);
      if (Number.isNaN(d.getTime())) return iso;
      return d.toLocaleString('vi-VN', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric',
        hour: '2-digit',
        minute: '2-digit'
      });
    } catch {
      return iso;
    }
  }

  function noteKey(e) {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      onclosenote();
    } else if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
      e.preventDefault();
      e.stopPropagation();
      oncommitnote(noteDraft);
    }
  }

  async function submitNewComment() {
    const body = newCommentText.trim();
    if (!body || submitting || readOnly) return;
    submitting = true;
    try {
      const ok = await onaddcomment({ content: body, sheet: sheetName, cell: cellAddr, quoted: cellText });
      if (ok !== false) newCommentText = '';
    } finally {
      submitting = false;
    }
  }

  async function submitReply(commentId, action = 'reply') {
    const body = replyDraft.trim();
    if (action === 'reply' && !body) return;
    if (submitting || readOnly) return;
    submitting = true;
    try {
      const ok = await onreplycomment({ commentId, content: action === 'reply' ? body : '', action });
      if (ok !== false && action === 'reply') {
        replyDraft = '';
        replyFor = '';
      }
    } finally {
      submitting = false;
    }
  }

  async function removeComment(commentId) {
    if (submitting || readOnly) return;
    submitting = true;
    try {
      await ondeletecomment(commentId);
    } finally {
      submitting = false;
    }
  }
</script>

{#if noteOpen}
  <!-- svelte-ignore a11y_click_events_have_key_events a11y_no_static_element_interactions -->
  <div class="ann-backdrop" on:click={(e) => { if (e.target === e.currentTarget) onclosenote(); }}>
    <div class="note-card" role="dialog" aria-modal="true" aria-label={'Ghi chú ô ' + noteCell}>
      <div class="card-head">
        <strong>Ghi chú · {sheetName ? sheetName + ' · ' : ''}{noteCell}</strong>
        <button type="button" class="close-x" aria-label="Đóng" on:click={onclosenote}>✕</button>
      </div>
      <textarea
        bind:this={noteInput}
        bind:value={noteDraft}
        rows="5"
        placeholder="Nhập ghi chú cho ô này…"
        disabled={noteBusy || readOnly}
        on:keydown={noteKey}
      ></textarea>
      {#if noteError}<p class="err" role="alert">{noteError}</p>{/if}
      <div class="card-actions">
        {#if noteHasExisting && !readOnly}
          <button type="button" class="danger" disabled={noteBusy} on:click={ondeletenote}>Xóa ghi chú</button>
        {/if}
        <span class="spacer"></span>
        <span class="hint">Ctrl+Enter để lưu</span>
        <button type="button" disabled={noteBusy} on:click={onclosenote}>Hủy</button>
        {#if !readOnly}
          <button type="button" class="primary" disabled={noteBusy} on:click={() => oncommitnote(noteDraft)}>Lưu ghi chú</button>
        {/if}
      </div>
    </div>
  </div>
{/if}

{#if commentsOpen}
  <!-- svelte-ignore a11y_click_events_have_key_events a11y_no_static_element_interactions -->
  <div class="ann-backdrop" on:click={(e) => { if (e.target === e.currentTarget) onclosecomments(); }}>
    <div class="comment-card" role="dialog" aria-modal="true" aria-label="Nhận xét">
      <div class="card-head">
        <strong>Nhận xét {isGoogle ? '· Google Sheets' : '· Excel'}</strong>
        <div class="head-actions">
          <button type="button" class="small-btn" disabled={commentsLoading} on:click={onrefreshcomments} title="Tải lại danh sách nhận xét">↻ Tải lại</button>
          <button type="button" class="close-x" aria-label="Đóng" on:click={onclosecomments}>✕</button>
        </div>
      </div>

      <div class="scope-bar">
        <button type="button" class:active={scope === 'cell'} on:click={() => (scope = 'cell')}>
          Ô {cellAddr || '—'} ({cellComments.filter(c => !c.resolved).length})
        </button>
        <button type="button" class:active={scope === 'all'} on:click={() => (scope = 'all')}>
          Tất cả ({(comments || []).filter(c => !c.resolved).length})
        </button>
        {#if resolvedCount > 0}
          <label class="resolved-toggle">
            <input type="checkbox" bind:checked={showResolved} />
            <span>Đã giải quyết ({resolvedCount})</span>
          </label>
        {/if}
      </div>

      {#if !readOnly}
        <div class="composer">
          <div class="composer-target">Thêm nhận xét cho <b>{sheetName ? sheetName + '!' : ''}{cellAddr}</b></div>
          <textarea
            bind:this={newCommentInput}
            bind:value={newCommentText}
            rows="2"
            placeholder="Viết nhận xét… (Ctrl+Enter để gửi)"
            disabled={submitting}
            on:keydown={(e) => {
              if (e.isComposing || e.keyCode === 229) return;
              if (e.key === 'Escape') { e.preventDefault(); onclosecomments(); }
              else if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') { e.preventDefault(); submitNewComment(); }
            }}
          ></textarea>
          <div class="composer-foot">
            <span class="hint">{isGoogle ? 'Đồng bộ qua Google Drive Comments' : 'Lưu trong tệp Excel (Ctrl+S)'}</span>
            <button type="button" class="primary" disabled={submitting || !newCommentText.trim()} on:click={submitNewComment}>Nhận xét</button>
          </div>
        </div>
      {/if}

      {#if commentsError}
        <p class="err" role="alert">{commentsError}</p>
      {/if}

      <div class="thread-list">
        {#if commentsLoading}
          <p class="empty-msg">Đang tải nhận xét…</p>
        {:else if !visibleComments.length}
          <p class="empty-msg">
            {scope === 'cell' ? 'Chưa có nhận xét nào tại ô ' + cellAddr + '.' : 'Chưa có nhận xét nào.'}
          </p>
        {:else}
          {#each visibleComments as item (item.id)}
            <article class="thread" class:resolved={item.resolved}>
              <div class="thread-head">
                <div class="thread-meta">
                  <b>{item.author || 'Người dùng'}</b>
                  {#if isGoogle && !String(item.id||'').startsWith('sheets:')}<span title="Nhận xét được tạo theo cách cũ ở cấp tệp Drive, chưa gắn vào ô Google Sheets">Nhận xét cũ · chưa gắn ô Google</span>{/if}
                  {#if item.cell}
                    <button
                      type="button"
                      class="cell-pill"
                      title="Nhảy đến ô này"
                      on:click={() => onjumpcomment(item)}
                    >{item.sheet ? item.sheet + '!' : ''}{item.cell}</button>
                  {/if}
                  {#if item.resolved}<span class="resolved-badge">Đã giải quyết</span>{/if}
                </div>
                <span class="time">{formatTime(item.time)}</span>
              </div>

              {#if item.quoted}
                <div class="quoted">“{item.quoted}”</div>
              {/if}

              <div class="thread-body">{item.text}</div>

              {#if item.cell && (item.sheet || item.sheetId)}
                <button type="button" class="link-btn" aria-pressed={pinnedCommentIds.has(item.id)}
                  on:click={() => ontogglepin(item.id)}>{pinnedCommentIds.has(item.id) ? 'Bỏ ghim khỏi ô' : 'Ghim hiện tại ô'}</button>
              {/if}

              {#if item.replies?.length}
                <div class="replies">
                  {#each item.replies as rep (rep.id)}
                    <div class="reply">
                      <div class="reply-head">
                        <b>{rep.author || 'Người dùng'}</b>
                        <span class="time">{formatTime(rep.time)}</span>
                      </div>
                      {#if rep.text}
                        <div class="reply-body">{rep.text}</div>
                      {:else if rep.action === 'resolve'}
                        <div class="reply-action">Đã đánh dấu giải quyết</div>
                      {:else if rep.action === 'reopen'}
                        <div class="reply-action">Đã mở lại nhận xét</div>
                      {/if}
                    </div>
                  {/each}
                </div>
              {/if}

              {#if !readOnly}
                <div class="thread-actions">
                  <button
                    type="button"
                    class="link-btn"
                    disabled={submitting}
                    on:click={() => {
                      replyFor = replyFor === item.id ? '' : item.id;
                      replyDraft = '';
                    }}
                  >Trả lời</button>
                  <button
                    type="button"
                    class="link-btn"
                    disabled={submitting}
                    on:click={() => submitReply(item.id, item.resolved ? 'reopen' : 'resolve')}
                  >{item.resolved ? 'Mở lại' : 'Giải quyết'}</button>
                  <button
                    type="button"
                    class="link-btn danger"
                    disabled={submitting}
                    on:click={() => removeComment(item.id)}
                  >Xóa</button>
                </div>

                {#if replyFor === item.id}
                  <div class="reply-box">
                    <textarea
                      rows="2"
                      bind:value={replyDraft}
                      placeholder="Viết trả lời…"
                      disabled={submitting}
                      on:keydown={(e) => {
                        if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
                          e.preventDefault();
                          submitReply(item.id, 'reply');
                        }
                      }}
                    ></textarea>
                    <div class="reply-box-actions">
                      <button type="button" on:click={() => { replyFor = ''; replyDraft = ''; }}>Hủy</button>
                      <button type="button" class="primary" disabled={submitting || !replyDraft.trim()} on:click={() => submitReply(item.id, 'reply')}>Gửi</button>
                    </div>
                  </div>
                {/if}
              {/if}
            </article>
          {/each}
        {/if}
      </div>
    </div>
  </div>
{/if}

<style>
  .ann-backdrop {
    position: fixed;
    inset: 0;
    z-index: 90;
    background: rgba(23, 47, 65, 0.25);
    display: flex;
    align-items: center;
    justify-content: center;
    padding: 16px;
  }

  .note-card,
  .comment-card {
    background: #fff;
    border: 1px solid #b7c6d1;
    border-radius: 9px;
    box-shadow: 0 10px 36px rgba(23, 47, 65, 0.24);
    color: #203246;
    font: 13px/1.45 "Segoe UI", system-ui, sans-serif;
    display: flex;
    flex-direction: column;
    max-width: 94vw;
  }

  .note-card {
    width: 420px;
    background: #fffdf2;
    border-color: #d9c98b;
    padding: 12px 14px;
    gap: 8px;
  }

  .comment-card {
    width: 480px;
    max-height: 84vh;
    padding: 12px 14px;
    gap: 10px;
  }

  .card-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
  }

  .head-actions {
    display: flex;
    align-items: center;
    gap: 5px;
  }

  .close-x {
    width: 26px;
    height: 26px;
    padding: 0;
    border: 0;
    background: transparent;
    border-radius: 4px;
    cursor: pointer;
    color: #54697d;
  }

  .close-x:hover {
    background: #e6eff6;
  }

  .small-btn {
    font-size: 12px;
    padding: 2px 8px;
    height: 25px;
    border: 1px solid #cbd5de;
    border-radius: 4px;
    background: #fff;
    cursor: pointer;
  }

  textarea {
    width: 100%;
    box-sizing: border-box;
    font: inherit;
    padding: 7px 9px;
    border: 1px solid #c3cfd9;
    border-radius: 6px;
    resize: vertical;
    background: #fff;
    color: inherit;
  }

  .note-card textarea {
    background: #fffef7;
    border-color: #dfd098;
  }

  .card-actions,
  .composer-foot,
  .reply-box-actions {
    display: flex;
    align-items: center;
    justify-content: flex-end;
    gap: 6px;
  }

  .spacer {
    flex: 1;
  }

  .hint {
    font-size: 11px;
    color: #6b7f90;
    margin-right: auto;
  }

  .card-actions .hint {
    margin-right: 4px;
  }

  button {
    font: inherit;
    border: 1px solid #cbd5de;
    background: #fff;
    color: inherit;
    border-radius: 5px;
    padding: 4px 10px;
    cursor: pointer;
  }

  button:hover:not(:disabled) {
    background: #edf5fa;
  }

  button:disabled {
    opacity: 0.5;
    cursor: default;
  }

  button.primary {
    background: #225e85;
    border-color: #225e85;
    color: #fff;
  }

  button.primary:hover:not(:disabled) {
    background: #174c6f;
  }

  button.danger {
    color: #a6261b;
    border-color: #e4b5b0;
  }

  button.danger:hover:not(:disabled) {
    background: #fdf1f0;
  }

  .scope-bar {
    display: flex;
    align-items: center;
    gap: 5px;
    flex-wrap: wrap;
    border-bottom: 1px solid #e2e9ef;
    padding-bottom: 8px;
  }

  .scope-bar button {
    font-size: 12px;
    padding: 3px 9px;
  }

  .scope-bar button.active {
    background: #e4f0ec;
    border-color: #8cb5a3;
    color: #1c5540;
    font-weight: 600;
  }

  .resolved-toggle {
    margin-left: auto;
    display: inline-flex;
    align-items: center;
    gap: 4px;
    font-size: 12px;
    color: #506578;
    cursor: pointer;
  }

  .composer {
    display: flex;
    flex-direction: column;
    gap: 6px;
    background: #f7fafc;
    border: 1px solid #dce5ec;
    border-radius: 7px;
    padding: 8px 10px;
  }

  .composer-target {
    font-size: 12px;
    color: #465d72;
  }

  .thread-list {
    overflow: auto;
    display: flex;
    flex-direction: column;
    gap: 8px;
    min-height: 80px;
    padding-right: 2px;
  }

  .empty-msg {
    text-align: center;
    color: #6a7e90;
    font-size: 12.5px;
    margin: 18px 0;
  }

  .thread {
    border: 1px solid #d5e0e8;
    border-radius: 7px;
    padding: 9px 10px;
    background: #fff;
    display: flex;
    flex-direction: column;
    gap: 6px;
  }

  .thread.resolved {
    background: #f7f9fb;
    opacity: 0.82;
  }

  .thread-head,
  .reply-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    font-size: 12px;
  }

  .thread-meta {
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
  }

  .cell-pill {
    font-size: 11px;
    padding: 1px 6px;
    border-radius: 99px;
    background: #eef4f9;
    border-color: #c2d4e3;
    color: #215780;
    font-weight: 600;
  }

  .resolved-badge {
    font-size: 11px;
    padding: 1px 6px;
    border-radius: 99px;
    background: #e3f2ea;
    color: #1f6448;
    font-weight: 600;
  }

  .time {
    font-size: 11px;
    color: #6c8092;
    white-space: nowrap;
  }

  .quoted {
    font-size: 11.5px;
    color: #546a7d;
    border-left: 3px solid #f0b429;
    padding-left: 7px;
    font-style: italic;
    overflow-wrap: anywhere;
  }

  .thread-body,
  .reply-body {
    white-space: pre-wrap;
    overflow-wrap: anywhere;
  }

  .replies {
    margin-left: 10px;
    padding-left: 9px;
    border-left: 2px solid #e2eaf0;
    display: flex;
    flex-direction: column;
    gap: 6px;
  }

  .reply-action {
    font-size: 11.5px;
    color: #5c7386;
    font-style: italic;
  }

  .thread-actions {
    display: flex;
    align-items: center;
    gap: 6px;
    padding-top: 2px;
  }

  .link-btn {
    border: 0;
    background: transparent;
    padding: 2px 6px;
    font-size: 12px;
    color: #255b84;
  }

  .link-btn:hover:not(:disabled) {
    background: #ebf3f9;
  }

  .link-btn.danger {
    color: #a6261b;
    margin-left: auto;
  }

  .reply-box {
    display: flex;
    flex-direction: column;
    gap: 5px;
    margin-top: 2px;
  }

  .err {
    margin: 0;
    padding: 6px 9px;
    border-radius: 6px;
    background: #fef2f2;
    border: 1px solid #fecaca;
    color: #9e261c;
    font-size: 12px;
  }
</style>
