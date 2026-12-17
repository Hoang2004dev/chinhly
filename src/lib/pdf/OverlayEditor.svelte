<script>
  import { onMount } from 'svelte';

  export let target;
  export let anchor;
  export let saving = false;
  export let error = '';
  export let onapply = () => {};
  export let oncancel = () => {};

  let field;
  let composing = false;

  onMount(() => {
    field.focus({ preventScroll: true });
    field.setSelectionRange(field.value.length, field.value.length);
  });

  $: if (error) field?.focus({ preventScroll: true });

  export function getValue() {
    return field?.value ?? target.raw;
  }

  function submit() {
    if (!saving && !composing) onapply(getValue());
  }

  function handleKey(event) {
    if (composing || event.isComposing || event.keyCode === 229) return;
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      oncancel();
    } else if (event.key === 'Enter' && !event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey) {
      event.preventDefault();
      event.stopPropagation();
      if (!event.repeat) submit();
    }
  }
</script>

<form class="inline-editor" style:--anchor-x={`${anchor.x}px`} style:--anchor-y={`${anchor.y}px`}
  aria-label={'Sửa chữ nổi ô ' + target.address} on:submit|preventDefault={submit}>
  <label for="overlay-editor-value" class="editor-caption">
    <strong>{target.address}</strong>
    <span title={target.sheet}>{target.sheet}</span>
    <small>PDF {target.page}</small>
  </label>
  <textarea id="overlay-editor-value" aria-label={'Sửa ô ' + target.address} bind:this={field}
    value={target.raw} readonly={saving} rows="4" spellcheck="false"
    on:keydown={handleKey} on:compositionstart={() => { composing = true; }} on:compositionend={() => { composing = false; }}></textarea>
  {#if error}<div class="error" role="alert">{error}</div>{/if}
  <div class="editor-actions">
    <small title="Giữ Shift và nhấn Enter để xuống dòng">Shift+Enter xuống dòng</small>
    <button type="button" title="Esc" disabled={saving} on:click={oncancel}>Hủy</button>
    <button type="submit" class="primary" title="Enter" disabled={saving}>{saving ? 'Đang lưu…' : 'Nhận sửa'}</button>
  </div>
</form>

<style>
  .inline-editor {
    --editor-top: clamp(8px, var(--anchor-y), max(8px, 100% - 248px));
    position: absolute;
    z-index: 6;
    left: clamp(8px, var(--anchor-x), max(8px, 100% - 428px));
    top: var(--editor-top);
    display: flex;
    flex-direction: column;
    gap: 8px;
    width: min(420px, 100% - 16px);
    max-height: calc(100% - var(--editor-top) - 8px);
    overflow: auto;
    overscroll-behavior: contain;
    margin: 0;
    padding: 10px;
    border: 1px solid var(--border-editor);
    border-radius: 8px;
    color: var(--text-primary);
    background: var(--bg-bar);
    box-shadow: var(--shadow-menu);
  }
  .editor-caption, .editor-actions { display: flex; align-items: center; gap: 7px; flex: none; }
  .editor-caption strong { padding: 2px 7px; border-radius: 4px; background: var(--blue-badge-bg); color: var(--blue-soft-text); }
  .editor-caption span { flex: 1; min-width: 0; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  small { color: var(--text-muted); white-space: nowrap; }
  textarea {
    display: block;
    width: 100%;
    min-height: 52px;
    padding: 7px 8px;
    background: var(--bg-input);
    border-color: var(--border-editor);
    border-radius: 5px;
    font: inherit;
    font-size: 15px;
    line-height: 1.45;
    resize: vertical;
    overscroll-behavior: contain;
  }
  textarea:focus { outline: 2px solid var(--focus-ring); outline-offset: -1px; }
  .editor-actions { flex-wrap: wrap; justify-content: flex-end; }
  .editor-actions small { margin-right: auto; }
  .editor-actions button { padding: 4px 10px; }
  .error { flex: none; max-height: 38px; overflow: auto; overflow-wrap: anywhere; color: var(--danger-text); }
</style>
