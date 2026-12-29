<script>
  import {tick} from 'svelte';
  import {moveOverlayCells,overlayBackground} from './text-overlay.js';
  export let cells=[], settings, page, blocked=false, editTarget=null, draft='', saving=false, error='';
  export let onmove=()=>{}, onedit=()=>{}, onmark=()=>{}, markColor='#FFFF00', ondraft=()=>{}, onapply=()=>{}, oncancel=()=>{};
  let layer, editor, drag=null, preview={};
  let focusedTarget=null;
  $: backing=overlayBackground(settings);
  $: canDrag=settings.dragMode!=='off'&&!blocked&&!editTarget;
  $: if(editTarget&&editTarget.page===page&&editTarget!==focusedTarget){focusedTarget=editTarget;tick().then(()=>editor?.focus());}
  $: if(!editTarget&&focusedTarget){
    const previous=focusedTarget;focusedTarget=null;
    tick().then(()=>layer?.querySelector(`.floating-cell[data-col="${previous.col}"] button.value`)?.focus({preventScroll:true}));
  }
  // Largest x/y (percent of the page) that keeps each cell fully visible, measured from the DOM.
  function limitsFor(){
    const lb=layer?.getBoundingClientRect(),out={};
    if(!lb||!lb.width||!lb.height)return out;
    for(const el of layer.querySelectorAll('.floating-cell[data-col]')){
      const r=el.getBoundingClientRect();
      out[Number(el.dataset.col)]={x:Math.max(0,100-r.width*100/lb.width),y:Math.max(0,100-r.height*100/lb.height)};
    }
    return out;
  }
  function start(e,cell){
    if(blocked||editTarget||settings.dragMode==='off'||e.button!==0||!e.isPrimary||drag)return;
    const b=layer.getBoundingClientRect();if(!b.width||!b.height)return;
    e.preventDefault();e.stopPropagation();e.currentTarget.setPointerCapture(e.pointerId);
    drag={pointer:e.pointerId,node:e.currentTarget,x:e.clientX,y:e.clientY,width:b.width,height:b.height,
      cells,limits:limitsFor(),columns:settings.dragMode==='row'?cells.map(c=>c.col):[cell.col]};
    preview={};
  }
  function move(e){
    if(!drag||drag.pointer!==e.pointerId)return;
    preview=moveOverlayCells(drag.cells,drag.columns,(e.clientX-drag.x)*100/drag.width,(e.clientY-drag.y)*100/drag.height,drag.limits);
  }
  function finish(e,cancel=false){
    if(!drag||drag.pointer!==e.pointerId)return;
    if(!cancel)move(e);
    const saved=preview, d=drag;drag=null;preview={};
    if(d.node.hasPointerCapture(e.pointerId))d.node.releasePointerCapture(e.pointerId);
    if(!cancel&&Object.keys(saved).length&&(Math.abs(e.clientX-d.x)>1||Math.abs(e.clientY-d.y)>1))onmove(saved);
  }
  function nudge(e,c){
    if(blocked||editTarget||settings.dragMode==='off')return;
    const delta={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]}[e.key];
    if(!delta)return;e.preventDefault();e.stopPropagation();const f=e.shiftKey?5:1;
    onmove(moveOverlayCells(cells,settings.dragMode==='row'?cells.map(c=>c.col):[c.col],delta[0]*f,delta[1]*f,limitsFor()));
  }
  function editKey(e){
    if(e.isComposing||e.keyCode===229)return;
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();oncancel();}
    else if(e.key==='Enter'&&!e.shiftKey&&!e.ctrlKey&&!e.metaKey&&!e.altKey){e.preventDefault();e.stopPropagation();onapply();}
  }
</script>
<div class="layer" bind:this={layer} style:color={settings.color} style:font-size={settings.size+'px'}>
  {#each cells as c (c.col)}
    {@const point=preview[c.col]||c.point}
    {@const editing=editTarget?.page===page&&editTarget?.address===c.address}
    <div class="floating-cell" class:editing class:mark-left={point.x>75} data-col={c.col} style:left={(editing?Math.min(55,point.x):point.x)+'%'} style:top={(editing?Math.min(65,point.y):point.y)+'%'} style:max-width={editing?(100-Math.min(55,point.x))+'%':'100%'} style:max-height={editing?(100-Math.min(65,point.y))+'%':'100%'}>
      {#if editing}
        <div class="inline-editor">
          <label class="editor-caption" for={'overlay-editor-'+page}>{c.sheet} · {c.address} · PDF {page}</label>
          <textarea id={'overlay-editor-'+page} bind:this={editor} aria-label={'Sửa ô '+c.address} value={draft} on:input={e=>ondraft(e.currentTarget.value)} on:keydown={editKey} disabled={saving} rows="3"></textarea>
          {#if error}<div class="error" role="alert">{error}</div>{/if}
          <div class="actions"><button disabled={saving} on:click={oncancel}>Hủy</button><button class="primary" disabled={saving} on:click={onapply}>Nhận sửa</button></div>
        </div>
      {:else}
        <!-- The text box itself is the drag handle: no grip button and no cell-address caption to get in the way. -->
        {#if c.editable&&!blocked&&!editTarget}
          <button class="value" class:backed={backing.padded} class:draggable={canDrag} class:dragging={drag&&drag.columns.includes(c.col)} style:background-color={backing.color} title={(canDrag?'Kéo để di chuyển · ':'')+'Nhấp đúp hoặc Enter để sửa '+c.address} on:pointerdown={e=>start(e,c)} on:pointermove={move} on:pointerup={e=>finish(e)} on:pointercancel={e=>finish(e,true)} on:lostpointercapture={e=>finish(e,true)} on:dblclick={()=>onedit(c)} on:keydown={e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();onedit(c)}else nudge(e,c)}}><span style:opacity={settings.textOpacity/100}>{c.text||'∅'}</span></button>
          <button type="button" class="overlay-mark" class:marked={(c.fill||'').toUpperCase()===String(markColor).toUpperCase()} title={'Tô hoặc bỏ màu ô '+c.address} aria-label={'Tô hoặc bỏ màu ô '+c.address} on:click|stopPropagation={()=>onmark(c)}>⚑</button>
        {:else}<div class="value readonly" role="presentation" class:backed={backing.padded} class:draggable={canDrag} class:dragging={drag&&drag.columns.includes(c.col)} style:background-color={backing.color} title={c.reason} on:pointerdown={e=>start(e,c)} on:pointermove={move} on:pointerup={e=>finish(e)} on:pointercancel={e=>finish(e,true)} on:lostpointercapture={e=>finish(e,true)}><span style:opacity={settings.textOpacity/100}>{c.text||'∅'}</span></div>{/if}
      {/if}
    </div>
  {/each}
</div>
<style>
.layer{position:absolute;inset:0;pointer-events:none;z-index:2;font-family:"Segoe UI",Arial,sans-serif;font-weight:600;line-height:1.25}
.floating-cell{position:absolute;min-width:0;overflow:visible;overflow-wrap:anywhere;white-space:pre-wrap;pointer-events:none}
.floating-cell.editing{z-index:5;overflow:auto;pointer-events:auto;width:min(430px,95%);min-width:0;overscroll-behavior:contain}
.value:focus-visible{outline:3px solid #007aff!important;outline-offset:-3px;background-color:#fff!important;color:#122233!important}
.value,.value:hover:enabled,.value:active:enabled{display:block;width:fit-content;max-width:100%;white-space:pre-wrap;overflow-wrap:anywhere;text-align:left;color:inherit;background:transparent;border:0;border-radius:0;padding:0;font:inherit;line-height:inherit;pointer-events:auto;cursor:text}.value.backed,.value.backed:hover:enabled,.value.backed:active:enabled{padding:2px 4px;border-radius:3px}.value.draggable{cursor:grab;touch-action:none;user-select:none}.value.dragging{cursor:grabbing}.value.readonly{pointer-events:none}.value.readonly.draggable{pointer-events:auto}
.overlay-mark{position:absolute;left:100%;top:0;visibility:hidden;pointer-events:auto;min-width:24px;height:24px;padding:0;border:1px solid #455c70;border-radius:4px;background:#fff;color:#263d51;font:16px/1 sans-serif;cursor:pointer}.mark-left .overlay-mark{left:auto;right:100%}.floating-cell:hover .overlay-mark,.floating-cell:focus-within .overlay-mark,.overlay-mark.marked{visibility:visible}.overlay-mark.marked{background:#fff1b7;color:#844000}
.inline-editor{background:#fff;border:1px solid #92aca1;border-radius:5px;padding:6px;color:#213444;font:12px/1.4 "Segoe UI",sans-serif;white-space:normal;box-shadow:0 2px 7px #0002}.inline-editor textarea{display:block;width:100%;min-width:0;resize:vertical;font:inherit;font-size:15px;margin:4px 0;padding:4px}.editor-caption{font-weight:600;overflow-wrap:anywhere}.error{color:#9e261c}.actions{display:flex;justify-content:flex-end;gap:4px;margin-top:5px}
</style>
