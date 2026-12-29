<script>
  import { onDestroy } from 'svelte';
  import { addr, letters } from './grid-model.js';

  /** Bảng dò dưới trang PDF: đọc và sửa từng cột của dòng tương ứng mà không che ảnh scan. */
  export let cells = [];
  export let settings;
  export let page = 0;
  export let blocked = false;
  export let editTarget = null;
  export let draft = '';
  export let saving = false;
  export let error = '';
  export let highlightColor = '';
  export let reason = '';
  export let onedit = () => {};
  export let onhighlight = () => {};
  export let ondraft = () => {};
  export let onapply = () => {};
  export let oncancel = () => {};

  let editorEl;
  $: locked = blocked || !!editTarget;
  $: size = Math.max(13, Math.round((settings?.size || 24) * 0.56));
  $: headerRow = Math.max(1, (settings?.firstRow || 5) - 1);

  const grow = (text) => Math.min(6, Math.max(1, Math.ceil((text || '').length / 22)));
  const basis = (text) => ((text || '').length > 40 ? 220 : (text || '').length > 6 ? 112 : 84);
  const headingFor = (cell) => {
    const raw = cell?.model?.cells?.[addr(headerRow, cell.col)]?.text;
    return raw ? String(raw).trim() : `Cột ${letters(cell.col)}`;
  };
  function focusEditor(node) {
    node.focus({ preventScroll: true });
    node.setSelectionRange(node.value.length, node.value.length);
  }
  function editKey(e) {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      oncancel();
    } else if (e.key === 'Enter' && !e.shiftKey && !e.ctrlKey && !e.metaKey && !e.altKey) {
      e.preventDefault();
      e.stopPropagation();
      onapply();
    }
  }
  onDestroy(() => { editorEl = null; });
</script>

<section class="check-panel" aria-label={'Bảng dò trang ' + page} style:font-size={size + 'px'}>
  {#each cells as c (c.col)}
    {@const marked = !!c.fill && c.fill.toUpperCase() === String(highlightColor || '').toUpperCase()}
    {@const editing = editTarget?.page === page && editTarget?.address === c.address}
    {@const title = headingFor(c)}
    <article class:marked style:flex={editing ? '6 1 320px' : grow(c.text) + ' 1 ' + basis(c.text) + 'px'}>
      {#if editing}
        <div class="inline-panel-editor">
          <label class="editor-caption" for={'panel-editor-' + page}>{title} · {c.address} · trang {page}</label>
          <textarea
            id={'panel-editor-' + page}
            bind:this={editorEl}
            use:focusEditor
            aria-label={'Sửa ô ' + c.address}
            value={draft}
            on:input={(e) => ondraft(e.currentTarget.value)}
            on:keydown={editKey}
            disabled={saving}
            rows="3"
          ></textarea>
          {#if error}<div class="error" role="alert">{error}</div>{/if}
          <div class="actions">
            <small>Enter: nhận · Shift+Enter: xuống dòng · Esc: hủy</small>
            <button type="button" disabled={saving} on:click={oncancel}>Hủy</button>
            <button type="button" class="primary" disabled={saving} on:click={onapply}>
              {saving ? 'Đang ghi…' : 'Nhận sửa'}
            </button>
          </div>
        </div>
      {:else}
        <div class="head">
          <span title={title + ' · ' + c.address}>{title}{settings?.labels ? ' · ' + c.address : ''}</span>
          {#if c.editable}
            <button type="button" disabled={locked} title="Sửa ô này (hoặc nhấp đúp chữ)" aria-label={'Sửa ô ' + c.address} on:click={() => onedit(c)}>✎</button>
          {/if}
          {#if c.editable}
            <button type="button" class="mark" aria-pressed={marked} disabled={locked} title={marked ? 'Bỏ đánh dấu màu ô' : 'Đánh dấu ô sai (tô màu)'} aria-label={(marked ? 'Bỏ đánh dấu ô ' : 'Đánh dấu ô ') + c.address} on:click={() => onhighlight(c)}>⚑</button>
          {/if}
        </div>
        <!-- svelte-ignore a11y_no_static_element_interactions -->
        <div class="text" class:blank={!c.text} title={c.editable ? 'Nhấp đúp để sửa' : c.reason} on:dblclick={() => { if (c.editable && !locked) onedit(c); }}>{c.text || '(trống)'}</div>
      {/if}
    </article>
  {:else}
    <p>{reason || 'Trang này không có dòng Excel tương ứng.'}</p>
  {/each}
</section>

<style>
  .check-panel {
    flex: none;
    display: flex;
    flex-wrap: wrap;
    gap: 1px;
    max-height: 42%;
    overflow: auto;
    background: var(--ui-border-strong, #cbd5e1);
    border-top: 2px solid var(--ui-accent-line, #94bce8);
    font-family: var(--ui-font, "Segoe UI", system-ui, sans-serif);
    line-height: 1.35;
    color: var(--ui-text, #1e293b);
  }
  article {
    min-width: 0;
    box-sizing: border-box;
    padding: 5px 9px 7px;
    background: var(--ui-surface, #fff);
  }
  article.marked {
    background: var(--ui-danger-soft, #fef2f2);
    box-shadow: inset 3px 0 0 #d9362b;
  }
  .head {
    display: flex;
    align-items: center;
    gap: 3px;
    min-height: 23px;
    font-size: 11px;
    color: var(--ui-muted, #5e6773);
  }
  .head span {
    flex: 1;
    min-width: 0;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    font-weight: 600;
  }
  .head button {
    flex: none;
    width: 24px;
    height: 22px;
    min-height: 0;
    padding: 0;
    font-size: 12px;
    line-height: 1;
  }
  .head .mark[aria-pressed="true"] {
    background: var(--ui-danger-soft, #fef2f2);
    border-color: var(--ui-border-strong, #f87171);
    color: var(--ui-danger, #b42318);
  }
  .text {
    font-weight: 600;
    white-space: pre-wrap;
    overflow-wrap: anywhere;
    user-select: text;
    margin-top: 2px;
  }
  .text.blank {
    color: var(--ui-muted, #64748b);
    font-weight: 400;
    font-style: italic;
  }
  .inline-panel-editor {
    display: grid;
    gap: 6px;
    font-size: 12.5px;
  }
  .editor-caption {
    font-size: 11.5px;
    font-weight: 700;
    color: var(--ui-accent, #0b5ed7);
  }
  .inline-panel-editor textarea {
    width: 100%;
    padding: 6px 8px;
    border-radius: 6px;
    resize: vertical;
    font: inherit;
  }
  .inline-panel-editor .error {
    color: var(--ui-danger, #b42318);
    font-size: 12px;
  }
  .inline-panel-editor .actions {
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
  }
  .inline-panel-editor .actions small {
    margin-right: auto;
    color: var(--ui-muted, #64748b);
    font-size: 11px;
  }
  p {
    margin: 0;
    flex: 1;
    padding: 10px;
    background: var(--ui-surface, #fff);
    font-size: 12.5px;
    color: var(--ui-warm, #8a6100);
  }
</style>
