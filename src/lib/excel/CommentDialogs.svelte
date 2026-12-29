<script>
  import { tick } from 'svelte';
  import {
    collectSheetComments,
    cellCommentSummary,
    commentAuthorName,
    formatCommentTime
  } from '../cell-comments.js';

  export let modal = '';
  export let working = false;
  export let model = null;
  export let sheetName = '';
  export let canEditNote = false;
  export let noteReadOnlyReason = '';
  export let reviewerName = '';

  export let noteTarget = null;
  export let noteDraft = '';
  export let noteError = '';

  export let onclose = () => {};
  export let onreviewerchange = () => {};
  export let oninsertcomment = () => {};
  export let onreplycomment = () => {};
  export let onresolvecomment = () => {};
  export let onupdatepost = () => {};
  export let ondeletecomment = () => {};
  export let ondeletereply = () => {};
  export let onclearlegacynote = () => {};
  export let onjump = () => {};
  export let oneditcell = () => {};

  let dialog;
  let textareaEl;
  let searchEl;
  let query = '';
  let filter = 'all';
  let replyDrafts = {};
  let editingPost = null; // { commentId, postId, content }

  $: liveCell = noteTarget && model?.cells ? model.cells[noteTarget.address] || {} : {};
  $: targetSummary = noteTarget ? cellCommentSummary(liveCell) : null;

  $: allComments = modal === 'notes' ? collectSheetComments(model, '', 'all') : [];
  $: openItemCount = allComments.filter((item) => item.hasOpen).length;
  $: resolvedItemCount = allComments.filter((item) => item.resolvedCount > 0).length;
  $: redCount = allComments.filter((item) => item.isRedFill).length;
  $: visibleComments = modal === 'notes' ? collectSheetComments(model, query, filter) : [];

  export async function openEditor() {
    editingPost = null;
    replyDrafts = {};
    if (dialog && !dialog.open) dialog.showModal();
    await tick();
    textareaEl?.focus();
    const len = textareaEl?.value?.length || 0;
    textareaEl?.setSelectionRange?.(len, len);
  }

  export async function openList() {
    query = '';
    filter = openItemCount > 0 ? 'open' : 'all';
    if (dialog && !dialog.open) dialog.showModal();
    await tick();
    searchEl?.focus();
  }

  export function closeDialog() {
    editingPost = null;
    replyDrafts = {};
    if (dialog?.open) dialog.close();
  }

  function handleNewKey(e) {
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
      e.preventDefault();
      if (!working && canEditNote && noteDraft.trim()) oninsertcomment();
    }
  }

  function submitReply(commentId) {
    const text = String(replyDrafts[commentId] ?? '').trim();
    if (!text || working || !canEditNote) return;
    replyDrafts = { ...replyDrafts, [commentId]: '' };
    onreplycomment(commentId, text);
  }

  function startEditPost(commentId, post) {
    editingPost = { commentId, postId: post.postId, content: post.content || '' };
  }

  function saveEditedPost() {
    if (!editingPost || working || !canEditNote) return;
    const text = String(editingPost.content ?? '').trim();
    if (!text) return;
    const payload = { ...editingPost, content: editingPost.content };
    editingPost = null;
    onupdatepost(payload.commentId, payload.postId, payload.content);
  }
</script>

<dialog
  bind:this={dialog}
  class:notes-list-dialog={modal === 'notes'}
  aria-label={modal === 'notes' ? 'Danh sách cmt trong sheet' : 'Bình luận ô'}
  on:cancel={(e) => {
    e.preventDefault();
    if (!working) onclose();
  }}
>
  {#if modal === 'note' && noteTarget}
    <div class="cmt-head">
      <div>
        <h3>Cmt ô {noteTarget.address}</h3>
        <p class="cmt-sub">
          {#if noteTarget.isRedFill}<span class="red-tag">Ô tô đỏ</span>{/if}
          <span>{noteTarget.cellText ? 'Giá trị: ' + noteTarget.cellText : 'Ô đang trống'}</span>
        </p>
      </div>
      {#if canEditNote}
        <label class="reviewer-field" title="Tùy chọn: gắn tên của bạn vào đầu bình luận khi dùng chung Service Account">
          <span>Tên bạn</span>
          <input
            type="text"
            maxlength="32"
            placeholder="VD: Lan"
            value={reviewerName}
            disabled={working}
            on:input={(e) => onreviewerchange(e.currentTarget.value)}
          />
        </label>
      {/if}
    </div>

    <div class="threads-scroll">
      {#if targetSummary?.threads?.length}
        {#each targetSummary.threads as thread (thread.commentId)}
          {@const resolved = thread.status === 'RESOLVED'}
          <div class="thread-card" class:resolved>
            <div class="thread-head">
              <div class="thread-author">
                <strong>{commentAuthorName(thread.headPost)}</strong>
                {#if thread.headPost?.createTime}
                  <span class="time">{formatCommentTime(thread.headPost.createTime)}</span>
                {/if}
                <span class="status-pill" class:is-resolved={resolved}>
                  {resolved ? '✓ Đã Resolve' : 'Đang mở'}
                </span>
              </div>
              {#if canEditNote}
                <div class="thread-actions">
                  <button
                    type="button"
                    class="mini-btn"
                    class:resolve-btn={!resolved}
                    disabled={working}
                    title={resolved ? 'Mở lại bình luận này' : 'Đánh dấu đã giải quyết (Resolve)'}
                    on:click={() => onresolvecomment(thread.commentId, !resolved)}
                  >{resolved ? 'Mở lại' : '✓ Resolve'}</button>
                  {#if thread.headPost?.author?.me && !thread.headPost?.deleted}
                    <button
                      type="button"
                      class="mini-btn"
                      disabled={working}
                      on:click={() => startEditPost(thread.commentId, thread.headPost)}
                    >Sửa</button>
                  {/if}
                  {#if thread.headPost?.author?.me}
                    <button
                      type="button"
                      class="mini-btn danger"
                      disabled={working}
                      on:click={() => ondeletecomment(thread.commentId)}
                    >Xóa</button>
                  {/if}
                </div>
              {/if}
            </div>

            {#if editingPost && editingPost.commentId === thread.commentId && editingPost.postId === thread.headPost.postId}
              <div class="inline-edit-box">
                <textarea rows="2" bind:value={editingPost.content} disabled={working}></textarea>
                <div class="inline-edit-actions">
                  <button type="button" class="mini-btn" disabled={working} on:click={() => (editingPost = null)}>Hủy</button>
                  <button type="button" class="mini-btn primary" disabled={working || !editingPost.content.trim()} on:click={saveEditedPost}>Lưu</button>
                </div>
              </div>
            {:else}
              <p class="thread-body">{thread.headPost?.deleted ? '(Bình luận đã xóa)' : thread.headPost?.content}</p>
            {/if}

            {#if thread.replies?.length}
              <div class="replies">
                {#each thread.replies as reply (reply.postId)}
                  {#if !reply.deleted || reply.commentAction}
                    <div class="reply-row">
                      <div class="reply-meta">
                        <strong>{commentAuthorName(reply)}</strong>
                        {#if reply.createTime}<span class="time">{formatCommentTime(reply.createTime)}</span>{/if}
                        {#if reply.commentAction === 'RESOLVE'}
                          <span class="action-tag resolved">✓ Đã Resolve</span>
                        {:else if reply.commentAction === 'REOPEN'}
                          <span class="action-tag reopen">↺ Đã mở lại</span>
                        {/if}
                        {#if canEditNote && reply.author?.me && !reply.deleted && !reply.commentAction}
                          <span class="reply-tools">
                            <button type="button" class="link-btn" disabled={working} on:click={() => startEditPost(thread.commentId, reply)}>Sửa</button>
                            <button type="button" class="link-btn danger" disabled={working} on:click={() => ondeletereply(thread.commentId, reply.postId)}>Xóa</button>
                          </span>
                        {/if}
                      </div>
                      {#if editingPost && editingPost.commentId === thread.commentId && editingPost.postId === reply.postId}
                        <div class="inline-edit-box">
                          <textarea rows="2" bind:value={editingPost.content} disabled={working}></textarea>
                          <div class="inline-edit-actions">
                            <button type="button" class="mini-btn" disabled={working} on:click={() => (editingPost = null)}>Hủy</button>
                            <button type="button" class="mini-btn primary" disabled={working || !editingPost.content.trim()} on:click={saveEditedPost}>Lưu</button>
                          </div>
                        </div>
                      {:else if reply.content}
                        <p class="reply-body">{reply.content}</p>
                      {/if}
                    </div>
                  {/if}
                {/each}
              </div>
            {/if}

            {#if canEditNote && !resolved}
              <form class="reply-form" on:submit|preventDefault={() => submitReply(thread.commentId)}>
                <input
                  type="text"
                  placeholder="Trả lời bình luận này…"
                  aria-label="Trả lời bình luận"
                  disabled={working}
                  value={replyDrafts[thread.commentId] || ''}
                  on:input={(e) => (replyDrafts = { ...replyDrafts, [thread.commentId]: e.currentTarget.value })}
                />
                <button type="submit" class="mini-btn" disabled={working || !(replyDrafts[thread.commentId] || '').trim()}>Gửi</button>
              </form>
            {/if}
          </div>
        {/each}
      {/if}

      {#if targetSummary?.note}
        <div class="legacy-note-card">
          <div class="legacy-note-head">
            <strong>Ghi chú ô (Note)</strong>
            {#if canEditNote}
              <button type="button" class="mini-btn danger" disabled={working} on:click={() => onclearlegacynote(noteTarget)}>Xóa ghi chú</button>
            {/if}
          </div>
          <p class="thread-body">{targetSummary.note}</p>
        </div>
      {/if}
    </div>

    {#if canEditNote}
      <div class="new-comment-box">
        <div class="new-comment-head">
          <label for="new-cmt-input">Thêm bình luận mới</label>
          <span class="shortcut-hint">Ctrl+Enter để đăng</span>
        </div>
        <textarea
          id="new-cmt-input"
          bind:this={textareaEl}
          bind:value={noteDraft}
          rows="3"
          placeholder="Nhập nội dung cần đội sau dò lại…"
          aria-label={'Nội dung cmt cho ô ' + noteTarget.address}
          disabled={working}
          on:keydown={handleNewKey}
        ></textarea>
      </div>
    {/if}

    {#if !canEditNote && noteReadOnlyReason}
      <p class="cmt-info" role="status">{noteReadOnlyReason}</p>
    {/if}
    {#if noteError}
      <p class="cmt-error" role="alert">{noteError}</p>
    {:else if working}
      <p class="cmt-info" role="status">Đang đồng bộ lên Google Sheet…</p>
    {/if}

    <footer>
      <div class="spacer"></div>
      <button type="button" disabled={working} on:click={onclose}>Đóng</button>
      {#if canEditNote}
        <button type="button" class="primary" disabled={working || !noteDraft.trim()} on:click={oninsertcomment}>Đăng cmt</button>
      {/if}
    </footer>
  {:else if modal === 'notes'}
    <div class="cmt-head">
      <div>
        <h3>Danh sách cmt · {sheetName || 'Sheet'}</h3>
        <p class="cmt-sub">
          {openItemCount} ô đang mở
          {#if resolvedItemCount > 0} · {resolvedItemCount} ô đã Resolve{/if}
          {#if redCount > 0} · {redCount} ô tô đỏ{/if}
        </p>
      </div>
    </div>

    <div class="cmt-filters" role="group" aria-label="Lọc danh sách cmt">
      <button type="button" class:active={filter === 'all'} on:click={() => (filter = 'all')}>Tất cả ({allComments.length})</button>
      <button type="button" class:active={filter === 'open'} on:click={() => (filter = 'open')}>Chưa Resolve ({openItemCount})</button>
      <button type="button" class:active={filter === 'resolved'} on:click={() => (filter = 'resolved')}>Đã Resolve ({resolvedItemCount})</button>
      <button type="button" class:active={filter === 'red'} on:click={() => (filter = 'red')}>Ô tô đỏ ({redCount})</button>
    </div>

    <input
      bind:this={searchEl}
      class="cmt-search"
      type="search"
      placeholder="Tìm ô (vd: B5), người cmt, giá trị ô hoặc nội dung…"
      aria-label="Tìm trong danh sách cmt"
      bind:value={query}
    />

    {#if noteError}
      <p class="cmt-error" role="alert">{noteError}</p>
    {/if}

    <div class="cmt-list">
      {#each visibleComments as item (item.address)}
        {@const singleThread = item.threads.length === 1 ? item.threads[0] : null}
        <div class="cmt-item" class:is-red={item.isRedFill} class:is-resolved={item.onlyResolved}>
          <button type="button" class="cmt-jump" on:click={() => onjump(item)}>
            <div class="cmt-item-top">
              <span class="addr-pill">{item.address}</span>
              {#if item.fill}
                <span class="fill-dot" style:background={item.fill} title={'Màu nền ô: ' + item.fill} aria-hidden="true"></span>
              {/if}
              <span class="status-pill" class:is-resolved={item.onlyResolved}>
                {item.onlyResolved ? '✓ Đã Resolve' : item.openCount + ' mở'}
              </span>
              {#if item.primaryAuthor}
                <span class="author-chip">{item.primaryAuthor}</span>
              {/if}
              <span class="cell-val">{item.text || '(Ô trống)'}</span>
            </div>
            <p class="cmt-body">
              {item.preview}
              {#if item.primaryReplyCount > 0}<span class="reply-count"> · +{item.primaryReplyCount} trả lời</span>{/if}
            </p>
          </button>
          <div class="cmt-item-actions">
            <button type="button" disabled={working} on:click={() => oneditcell(item)}>Chi tiết</button>
            {#if canEditNote && singleThread}
              <button
                type="button"
                class:resolve-btn={singleThread.status !== 'RESOLVED'}
                disabled={working}
                on:click={() => onresolvecomment(singleThread.commentId, singleThread.status !== 'RESOLVED')}
              >{singleThread.status === 'RESOLVED' ? 'Mở lại' : '✓ Resolve'}</button>
            {/if}
          </div>
        </div>
      {:else}
        <p class="cmt-empty">{allComments.length ? 'Không có cmt nào khớp bộ lọc.' : 'Sheet này chưa có cmt nào.'}</p>
      {/each}
    </div>

    <footer>
      <button type="button" disabled={working} on:click={onclose}>Đóng</button>
    </footer>
  {/if}
</dialog>

<style>
  dialog {
    width: min(520px, 94vw);
    max-height: 88vh;
    display: flex;
    flex-direction: column;
    box-sizing: border-box;
    padding: 16px 18px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 10px;
    color: var(--ui-text);
    background: var(--ui-surface);
    box-shadow: 0 12px 48px var(--ui-backdrop);
    font: inherit;
  }

  dialog:not([open]) {
    display: none;
  }

  dialog.notes-list-dialog {
    width: min(580px, 94vw);
  }

  dialog::backdrop {
    background: var(--ui-backdrop);
  }

  .cmt-head {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 10px;
    margin-bottom: 10px;
    flex: none;
  }

  h3 {
    margin: 0;
    font-size: var(--fs-head);
    color: var(--ui-text);
  }

  .cmt-sub {
    margin: 3px 0 0;
    font-size: var(--fs);
    color: var(--ui-muted);
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
  }

  .reviewer-field {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    font-size: var(--fs-small);
    color: var(--ui-muted);
    flex: none;
  }

  .reviewer-field input {
    width: 96px;
    height: 26px;
    padding: 0 7px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 5px;
    font: inherit;
  }

  .red-tag {
    display: inline-block;
    padding: 1px 6px;
    border-radius: 999px;
    background: var(--ui-danger-soft);
    color: var(--ui-danger);
    font-weight: 600;
    font-size: var(--fs-small);
  }

  .threads-scroll {
    display: flex;
    flex-direction: column;
    gap: 8px;
    overflow: auto;
    max-height: 40vh;
    margin-bottom: 8px;
  }

  .thread-card,
  .legacy-note-card {
    border: 1px solid var(--ui-border);
    border-radius: 8px;
    background: var(--ui-ribbon);
    padding: 9px 10px;
  }

  .thread-card.resolved {
    background: var(--ui-ribbon);
    border-color: var(--ui-border-strong);
    opacity: 0.9;
  }

  .thread-head,
  .legacy-note-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    flex-wrap: wrap;
    margin-bottom: 5px;
  }

  .thread-author {
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
    font-size: var(--fs);
  }

  .time {
    font-size: var(--fs-small);
    color: var(--ui-muted);
    font-variant-numeric: tabular-nums;
  }

  .status-pill {
    font-size: var(--fs-small);
    font-weight: 600;
    padding: 1px 6px;
    border-radius: 999px;
    background: var(--ui-warm-soft);
    color: var(--ui-warm);
  }

  .status-pill.is-resolved {
    background: var(--ui-success-soft);
    color: var(--ui-success);
  }

  .thread-actions {
    display: flex;
    align-items: center;
    gap: 4px;
  }

  .thread-body {
    margin: 0;
    white-space: pre-wrap;
    overflow-wrap: anywhere;
    line-height: 1.4;
    color: var(--ui-text);
  }

  .replies {
    margin-top: 8px;
    padding-left: 10px;
    border-left: 2px solid var(--ui-border-strong);
    display: flex;
    flex-direction: column;
    gap: 6px;
  }

  .reply-meta {
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
    font-size: var(--fs-small);
  }

  .reply-body {
    margin: 2px 0 0;
    white-space: pre-wrap;
    overflow-wrap: anywhere;
    font-size: var(--fs);
    color: var(--ui-text);
  }

  .action-tag {
    font-size: var(--fs-small);
    font-weight: 600;
    padding: 0 5px;
    border-radius: 4px;
  }

  .action-tag.resolved {
    background: var(--ui-success-soft);
    color: var(--ui-success);
  }

  .action-tag.reopen {
    background: var(--ui-accent-soft);
    color: var(--ui-accent);
  }

  .reply-tools {
    display: inline-flex;
    gap: 6px;
    margin-left: auto;
  }

  .link-btn {
    border: 0;
    background: transparent;
    padding: 0;
    height: auto;
    font-size: var(--fs-small);
    color: var(--ui-accent);
  }

  .link-btn.danger {
    color: var(--ui-danger);
  }

  .reply-form {
    display: flex;
    gap: 6px;
    margin-top: 8px;
  }

  .reply-form input {
    flex: 1 1 0;
    min-width: 0;
    height: 27px;
    padding: 0 8px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 5px;
    font: inherit;
    font-size: var(--fs);
  }

  .inline-edit-box {
    margin-top: 4px;
    display: flex;
    flex-direction: column;
    gap: 5px;
  }

  .inline-edit-actions {
    display: flex;
    justify-content: flex-end;
    gap: 5px;
  }

  .new-comment-box {
    flex: none;
  }

  .new-comment-head {
    display: flex;
    align-items: baseline;
    justify-content: space-between;
    margin-bottom: 4px;
    font-size: var(--fs);
    font-weight: 600;
    color: var(--ui-text);
  }

  .shortcut-hint {
    font-weight: 400;
    font-size: var(--fs-small);
    color: var(--ui-muted);
  }

  textarea {
    width: 100%;
    box-sizing: border-box;
    padding: 8px 10px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 6px;
    font: inherit;
    line-height: 1.4;
    resize: vertical;
    color: inherit;
    background: var(--ui-surface);
  }

  textarea:focus {
    outline: 2px solid var(--ui-accent);
    outline-offset: -1px;
  }

  .cmt-filters {
    display: flex;
    gap: 6px;
    flex-wrap: wrap;
    margin-bottom: 8px;
    flex: none;
  }

  .cmt-filters button {
    height: auto;
    padding: 3px 10px;
    border-radius: 999px;
    font-size: var(--fs-small);
    color: var(--ui-muted);
  }

  .cmt-filters button.active {
    background: var(--ui-accent-soft);
    border-color: var(--ui-accent-line);
    color: var(--ui-accent-hover);
    font-weight: 600;
  }

  .cmt-search {
    width: 100%;
    height: 31px;
    padding: 0 10px;
    box-sizing: border-box;
    border: 1px solid var(--ui-border-strong);
    border-radius: 6px;
    margin-bottom: 8px;
    font: inherit;
    flex: none;
  }

  .cmt-list {
    display: flex;
    flex-direction: column;
    gap: 6px;
    max-height: 48vh;
    overflow: auto;
    padding: 2px;
  }

  .cmt-item {
    display: flex;
    align-items: flex-start;
    gap: 6px;
    border: 1px solid var(--ui-border);
    border-radius: 7px;
    background: var(--ui-ribbon);
    padding: 4px;
  }

  .cmt-item.is-red {
    border-color: var(--ui-border-strong);
    background: var(--ui-danger-soft);
  }

  .cmt-item.is-resolved {
    background: var(--ui-ribbon);
  }

  .cmt-jump {
    flex: 1 1 0;
    min-width: 0;
    text-align: left;
    border: 0;
    background: transparent;
    padding: 4px 6px;
    border-radius: 5px;
    height: auto;
  }

  .cmt-jump:hover {
    background: var(--ui-hover);
  }

  .cmt-item-top {
    display: flex;
    align-items: center;
    gap: 5px;
    flex-wrap: wrap;
    min-width: 0;
    margin-bottom: 3px;
  }

  .addr-pill {
    flex: none;
    font-size: var(--fs-small);
    font-weight: 700;
    padding: 1px 6px;
    border-radius: 4px;
    background: var(--ui-accent-soft);
    color: var(--ui-accent-hover);
    font-variant-numeric: tabular-nums;
  }

  .fill-dot {
    flex: none;
    width: 9px;
    height: 9px;
    border-radius: 50%;
    border: 1px solid var(--ui-muted);
  }

  .author-chip {
    font-size: var(--fs-small);
    font-weight: 600;
    color: var(--ui-text);
  }

  .cell-val {
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    font-size: var(--fs);
    color: var(--ui-muted);
  }

  .cmt-body {
    margin: 0;
    white-space: pre-wrap;
    overflow-wrap: anywhere;
    font-size: var(--fs);
    line-height: 1.38;
    color: var(--ui-text);
  }

  .reply-count {
    font-size: var(--fs-small);
    color: var(--ui-muted);
  }

  .cmt-item-actions {
    flex: none;
    display: flex;
    flex-direction: column;
    gap: 4px;
    padding: 2px;
  }

  .cmt-item-actions button,
  .mini-btn {
    height: 24px;
    padding: 0 8px;
    font-size: var(--fs-small);
  }

  .resolve-btn {
    color: var(--ui-success);
    border-color: var(--ui-border-strong);
    background: var(--ui-success-soft);
  }

  .resolve-btn:hover:not(:disabled) {
    background: var(--ui-success-soft);
    border-color: var(--ui-border-strong);
  }

  .cmt-empty {
    margin: 18px 8px;
    text-align: center;
    color: var(--ui-muted);
  }

  .cmt-info {
    margin: 8px 0 0;
    font-size: var(--fs);
    color: var(--ui-muted);
  }

  .cmt-error {
    margin: 8px 0 0;
    font-size: var(--fs);
    color: var(--ui-danger);
  }

  footer {
    display: flex;
    align-items: center;
    justify-content: flex-end;
    gap: 6px;
    margin-top: 12px;
    flex: none;
  }

  .spacer {
    flex: 1;
  }

  button {
    font: inherit;
    height: 29px;
    padding: 0 11px;
    border: 1px solid var(--ui-border-strong);
    border-radius: 5px;
    background: var(--ui-surface);
    color: inherit;
    cursor: pointer;
  }

  button:hover:not(:disabled) {
    background: var(--ui-hover);
    border-color: var(--ui-accent-line);
  }

  button.primary {
    background: var(--ui-action);
    border-color: var(--ui-action);
    color: #fff;
    font-weight: 600;
  }

  button.primary:hover:not(:disabled) {
    background: var(--ui-action-hover);
    border-color: var(--ui-action-hover);
  }

  button.danger {
    color: var(--ui-danger);
    border-color: var(--ui-border-strong);
  }

  button.danger:hover:not(:disabled) {
    background: var(--ui-danger-soft);
    border-color: var(--ui-border-strong);
  }

  button:disabled {
    opacity: 0.5;
    cursor: default;
  }
</style>
