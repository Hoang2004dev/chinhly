<script>
  import {onMount} from 'svelte';
  /** Ô nhập dùng chung cho chữ nổi trên trang và bảng dò. */
  export let cell, page, draft='', saving=false, error='';
  export let ondraft=()=>{}, onapply=()=>{}, oncancel=()=>{};
  let editor;
  onMount(()=>{editor.focus({preventScroll:true});editor.setSelectionRange(editor.value.length,editor.value.length);});
  function editKey(e){
    if(e.isComposing||e.keyCode===229)return;
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();oncancel();}
    else if(e.key==='Enter'&&!e.shiftKey&&!e.ctrlKey&&!e.metaKey&&!e.altKey){e.preventDefault();e.stopPropagation();onapply();}
  }
</script>
<div class="inline-editor">
  <label class="editor-caption" for={'overlay-editor-'+page}>{cell.heading?cell.heading+' · ':''}{cell.address} · trang {page}</label>
  <textarea id={'overlay-editor-'+page} bind:this={editor} aria-label={'Sửa ô '+cell.address} value={draft} on:input={e=>ondraft(e.currentTarget.value)} on:keydown={editKey} disabled={saving} rows="3"></textarea>
  {#if error}<div class="error" role="alert">{error}</div>{/if}
  <div class="actions"><small>Enter: nhận · Shift+Enter: xuống dòng · Esc: hủy</small><button type="button" disabled={saving} on:click={oncancel}>Hủy</button><button type="button" class="primary" disabled={saving} on:click={onapply}>{saving?'Đang ghi…':'Nhận sửa'}</button></div>
</div>
<style>
.inline-editor{background:var(--ui-surface);border:1px solid var(--ui-accent-line);border-radius:6px;padding:7px 8px;color:var(--ui-text);font: inherit;white-space:normal;box-shadow:0 2px 9px #0003}
textarea{display:block;width:100%;min-width:0;box-sizing:border-box;resize:vertical;font:inherit;font-size:var(--fs-head);margin:5px 0;padding:5px 6px}
.editor-caption{font-weight:600;overflow-wrap:anywhere}.error{color:var(--ui-danger)}
.actions{display:flex;align-items:center;justify-content:flex-end;flex-wrap:wrap;gap:5px}.actions small{flex:1;min-width:130px;color:var(--ui-muted);font-size:var(--fs-small)}
</style>
