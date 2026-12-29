<script>
  import OverlayEditor from './OverlayEditor.svelte';
  /** Bảng dò: nội dung Excel của trang đang xem, đặt dưới bản scan nên không che chữ. */
  export let cells=[], settings, page=0, blocked=false, editTarget=null, draft='', saving=false, error='', highlightColor='', reason='';
  export let onedit=()=>{}, onhighlight=()=>{}, ondraft=()=>{}, onapply=()=>{}, oncancel=()=>{};
  $: locked=blocked||!!editTarget;
  $: size=Math.max(13,Math.round(settings.size*.6));
  // Ô dài (trích yếu) được chia nhiều chỗ hơn ô ngắn (số, ngày).
  const grow=text=>Math.min(6,Math.max(1,Math.ceil(text.length/22)));
  const basis=text=>text.length>40?230:text.length>6?112:84;
</script>
<section class="check-panel" aria-label={'Bảng dò trang '+page} style:font-size={size+'px'}>
  {#each cells as c (c.col)}
    {@const marked=!!c.fill&&c.fill.toLowerCase()===highlightColor}
    {@const editing=editTarget?.page===page&&editTarget?.address===c.address}
    <article class:marked style:flex={editing?'6 1 320px':grow(c.text)+' 1 '+basis(c.text)+'px'}>
      {#if editing}
        <OverlayEditor cell={c} {page} {draft} {saving} {error} {ondraft} {onapply} {oncancel}/>
      {:else}
        <div class="head">
          <span title={(c.heading?c.heading+' · ':'')+c.address}>{c.heading||'Cột'}{settings.labels||!c.heading?' · '+c.address:''}</span>
          {#if c.editable}<button type="button" disabled={locked} title="Sửa ô này (hoặc nhấp đúp chữ)" aria-label={'Sửa ô '+c.address} on:click={()=>onedit(c)}>✎</button>{/if}
          {#if c.highlightable}<button type="button" class="mark" aria-pressed={marked} disabled={locked} title={marked?'Bỏ đánh dấu':'Đánh dấu ô sai: tô màu ô trong bảng tính'} aria-label={(marked?'Bỏ đánh dấu ô ':'Đánh dấu ô ')+c.address} on:click={()=>onhighlight(c)}>⚑</button>{/if}
        </div>
        <!-- svelte-ignore a11y_no_static_element_interactions -->
        <div class="text" class:blank={!c.text} title={c.editable?'Nhấp đúp để sửa':c.reason} on:dblclick={()=>{if(c.editable&&!locked)onedit(c)}}>{c.text||'(trống)'}</div>
      {/if}
    </article>
  {:else}<p>{reason||'Trang này không có dòng Excel tương ứng.'}</p>{/each}
</section>
<style>
.check-panel{flex:none;display:flex;flex-wrap:wrap;gap:1px;max-height:45%;overflow:auto;background:var(--ui-border-strong);border-top:2px solid var(--ui-accent-line);font-family:var(--ui-font);line-height:1.35;color:var(--ui-text)}
article{min-width:0;box-sizing:border-box;padding:5px 9px 7px;background:var(--ui-surface)}
article.marked{background:var(--ui-danger-soft);box-shadow:inset 3px 0 0 #d9362b}
.head{display:flex;align-items:center;gap:3px;min-height:23px;font-size:var(--fs-small);color:var(--ui-muted)}
.head span{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:600}
.head button{flex:none;width:24px;height:22px;padding:0;font-size:var(--fs);line-height:1;color:var(--ui-text)}
.head .mark[aria-pressed="true"]{background:var(--ui-danger-soft);border-color:var(--ui-border-strong);color:var(--ui-danger)}
.text{font-weight:600;white-space:pre-wrap;overflow-wrap:anywhere;user-select:text}.text.blank{color:var(--ui-muted);font-weight:400;font-style:italic}
p{margin:0;flex:1;padding:10px;background:var(--ui-surface);font-size:var(--fs);color:var(--ui-warm)}
</style>
