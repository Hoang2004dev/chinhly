<script>
  import {tick} from 'svelte';
  import {moveOverlayCells,overlayBackground,overlayCaptionHeight,overlayTextY} from './text-overlay.js';
  export let cells=[], settings, page, height, blocked=false, editTarget=null, saving=false, error='';
  export let onmove=()=>{}, onedit=()=>{}, onhighlight=()=>{}, ondraft=()=>{}, onapply=()=>{}, oncancel=()=>{};
  let layer, editor, drag=null, preview={};
  let focusedTarget=null, composing=false;
  let clickFromDrag=false, doubleClickIncludesDrag=false;
  $: backing=overlayBackground(settings);
  $: canDrag=settings.dragMode!=='off'&&!blocked&&!editTarget;
  $: dragHint=settings.dragMode==='row'?'Kéo cả hàng':'Kéo ô chữ';
  $: if(drag&&(!canDrag||!cells.some(c=>c.col===drag.col)))clearDrag();
  $: if(editTarget&&editTarget.page===page&&editTarget!==focusedTarget){focusedTarget=editTarget;tick().then(()=>editor?.focus());}
  $: if(!editTarget){focusedTarget=null;composing=false;}
  function start(e,cell){
    if(e.button!==0||!e.isPrimary||drag)return;
    clickFromDrag=false;
    if(!canDrag)return;
    const b=layer.getBoundingClientRect();if(!b.width||!b.height)return;
    e.currentTarget.setPointerCapture(e.pointerId);
    drag={pointer:e.pointerId,node:e.currentTarget,col:cell.col,x:e.clientX,y:e.clientY,width:b.width,height:b.height,moved:false,
      cells,columns:settings.dragMode==='row'?cells.map(c=>c.col):[cell.col]};
  }
  function move(e){
    if(!canDrag||!drag||drag.pointer!==e.pointerId)return;
    const dx=e.clientX-drag.x,dy=e.clientY-drag.y;
    if(!drag.moved&&Math.hypot(dx,dy)<4)return;
    if(!drag.moved)drag.moved=true;
    preview=moveOverlayCells(drag.cells,drag.columns,dx*100/drag.width,dy*100/drag.height,drag.height);
  }
  function finish(e,cancel=false){
    if(!drag||drag.pointer!==e.pointerId)return;
    if(!cancel)move(e);
    const saved=preview,moved=drag.moved;
    clearDrag();
    if(!cancel&&canDrag&&moved){
      clickFromDrag=true;
      onmove(saved,true);
    }
  }
  function clearDrag(){
    const {node,pointer}=drag;
    drag=null;preview={};
    if(node.hasPointerCapture(pointer))node.releasePointerCapture(pointer);
  }
  function trackClick(e){
    // Pointer capture can send a click at the end of a drag.
    doubleClickIncludesDrag=clickFromDrag||(e.detail===2&&doubleClickIncludesDrag);
  }
  function valueKey(e,c,editable){
    if(e.isComposing||e.keyCode===229)return;
    if(editable&&(e.key==='Enter'||e.key===' ')){
      e.preventDefault();if(!e.repeat)onedit(c);return;
    }
    if(!canDrag||e.ctrlKey||e.altKey||e.metaKey)return;
    const delta={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]}[e.key];
    if(!delta)return;e.preventDefault();e.stopPropagation();const f=e.shiftKey?5:1;
    onmove(moveOverlayCells(cells,settings.dragMode==='row'?cells.map(c=>c.col):[c.col],delta[0]*f,delta[1]*f,height));
  }
  function updateDraft(e){ondraft(e.currentTarget.value);}
  function finishComposition(e){composing=false;updateDraft(e);}
  function editKey(e){
    if(composing||e.isComposing||e.keyCode===229)return;
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();oncancel();}
    else if(e.key==='Enter'&&!e.shiftKey&&!e.ctrlKey&&!e.metaKey&&!e.altKey){
      e.preventDefault();e.stopPropagation();if(!e.repeat){updateDraft(e);onapply();}
    }
  }
</script>
<div class="layer" bind:this={layer} style:color={settings.color} style:font-size={settings.size+'px'} style:--caption-height={overlayCaptionHeight+'px'}>
  {#each cells as c (c.col)}
    {@const point=preview[c.col]||c.point}
    {@const editing=editTarget?.page===page&&editTarget?.address===c.address}
    {@const editable=c.editable&&!blocked&&!editTarget}
    {@const editHint=editable?'Nhấp đúp hoặc Enter để sửa trực tiếp':c.reason}
    {@const canHighlight=canDrag&&c.highlightable}
    {@const showCaption=settings.labels||canHighlight}
    {@const textTop=overlayTextY(point.y,height)*height/100}
    {@const captionBelow=textTop<overlayCaptionHeight}
    {@const top=editing?Math.min(height*.65,textTop):showCaption&&!captionBelow?textTop-overlayCaptionHeight:textTop}
    <div class="floating-cell" class:editing
      style:left={(editing?Math.min(55,point.x):point.x)+'%'} style:top={top+'px'} style:max-width={(100-(editing?Math.min(55,point.x):point.x))+'%'} style:max-height={Math.max(0,height-top)+'px'}>
      {#if editing}
        <div class="inline-editor">
          <label class="editor-caption" for={'overlay-editor-'+page}>{c.sheet} · {c.address} · PDF {page}</label>
          <textarea id={'overlay-editor-'+page} bind:this={editor} aria-label={'Sửa ô '+c.address} value={editTarget.raw}
            on:input={updateDraft} on:keydown={editKey} on:compositionstart={()=>composing=true} on:compositionend={finishComposition}
            readonly={saving} rows="3"></textarea>
          {#if error}<div class="error" role="alert">{error}</div>{/if}
          <div class="actions"><button disabled={saving} on:click={oncancel}>Hủy</button><button class="primary" disabled={saving} on:click={onapply}>Nhận sửa</button></div>
        </div>
      {:else}
        {#if showCaption}
          <div class="caption" class:below={captionBelow} style:opacity={settings.textOpacity/100}>
            {#if canHighlight}
              <button type="button" class="highlight" aria-label={'Tô hoặc xóa màu nền ô '+c.address}
                title="Nhấp đúp hoặc nhấn Enter để tô hoặc xóa màu nền ô"
                on:dblclick|stopPropagation={()=>onhighlight(c)}
                on:click={e=>{if(e.detail===0)onhighlight(c)}}>✥</button>
            {/if}
            {#if settings.labels}<span>{c.address}</span>{/if}
          </div>
        {/if}
        {#if editable||canDrag}
          <button type="button" class="value" class:backed={backing.padded} class:draggable={canDrag} class:dragging={drag?.col===c.col&&drag.moved}
            style:background-color={backing.color}
            title={canDrag?[dragHint,editHint].filter(Boolean).join(' · '):editHint}
            on:pointerdown={e=>start(e,c)} on:pointermove={move} on:pointerup={finish}
            on:pointercancel={e=>finish(e,true)} on:lostpointercapture={e=>finish(e,true)}
            on:click={trackClick} on:dblclick={()=>{if(editable&&!doubleClickIncludesDrag)onedit(c)}} on:keydown={e=>valueKey(e,c,editable)}
          ><span style:opacity={settings.textOpacity/100}>{c.text||'∅'}</span></button>
        {:else}<div class="value readonly" class:backed={backing.padded} style:background-color={backing.color} title={c.reason}><span style:opacity={settings.textOpacity/100}>{c.text||'∅'}</span></div>{/if}
      {/if}
    </div>
  {/each}
</div>
<style>
.layer{position:absolute;inset:0;pointer-events:none;z-index:2;font-family:"Segoe UI",Arial,sans-serif;font-weight:600;line-height:1.25}
.floating-cell{position:absolute;min-width:0;overflow:hidden;overflow-wrap:anywhere;white-space:pre-wrap;pointer-events:none}
.floating-cell.editing{z-index:5;overflow:auto;pointer-events:auto;width:min(430px,95%);min-width:0;overscroll-behavior:contain}
.floating-cell:not(.editing){display:flex;flex-direction:column;align-items:flex-start}
.caption{display:flex;align-items:center;gap:3px;height:var(--caption-height);flex:none;font-size:11px;font-weight:500;line-height:1.1}
.caption.below{order:1}
.highlight,.highlight:hover:enabled,.highlight:active:enabled{height:100%;padding:0 2px;border:0;background:transparent;color:inherit;font:inherit;cursor:pointer;pointer-events:auto;touch-action:manipulation}
.value,.value:hover:enabled,.value:active:enabled{display:block;width:fit-content;max-width:100%;white-space:pre-wrap;overflow-wrap:anywhere;text-align:left;color:inherit;background:transparent;border:0;border-radius:0;padding:0;font:inherit;line-height:inherit;pointer-events:auto;cursor:var(--value-cursor,text)}.value.backed,.value.backed:hover:enabled,.value.backed:active:enabled{padding:2px 4px;border-radius:3px}.value.readonly{pointer-events:none}
.value.draggable{--value-cursor:grab;touch-action:none;user-select:none}
.value.dragging{--value-cursor:grabbing}
.inline-editor{background:#fff;border:1px solid #92aca1;border-radius:5px;padding:6px;color:#213444;font:12px/1.4 "Segoe UI",sans-serif;white-space:normal;box-shadow:0 2px 7px #0002}.inline-editor textarea{display:block;width:100%;min-width:0;resize:vertical;font:inherit;font-size:15px;margin:4px 0;padding:4px}.editor-caption{font-weight:600;overflow-wrap:anywhere}.error{color:#9e261c}.actions{display:flex;justify-content:flex-end;gap:4px;margin-top:5px}
</style>
