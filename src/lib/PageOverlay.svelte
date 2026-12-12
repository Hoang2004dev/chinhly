<script>
  import {tick} from 'svelte';
  import {moveOverlayCells,overlayBackground} from './text-overlay.js';
  export let cells=[], settings, page, blocked=false, editTarget=null, draft='', saving=false, error='';
  export let onmove=()=>{}, onedit=()=>{}, onhighlight=()=>{}, ondraft=()=>{}, onapply=()=>{}, oncancel=()=>{};
  let layer, editor, drag=null, preview={};
  let stationaryReleases=0;
  let focusedTarget=null;
  $: backing=overlayBackground(settings);
  $: canDrag=settings.dragMode!=='off'&&!blocked&&!editTarget;
  $: if(editTarget&&editTarget.page===page&&editTarget!==focusedTarget){focusedTarget=editTarget;tick().then(()=>editor?.focus());}
  $: if(!editTarget)focusedTarget=null;
  function start(e,cell){
    if(blocked||editTarget||settings.dragMode==='off'||e.button!==0||!e.isPrimary||drag)return;
    const b=layer.getBoundingClientRect();if(!b.width||!b.height)return;
    e.preventDefault();e.stopPropagation();e.currentTarget.setPointerCapture(e.pointerId);
    drag={pointer:e.pointerId,node:e.currentTarget,x:e.clientX,y:e.clientY,width:b.width,height:b.height,moved:false,
      cells,columns:settings.dragMode==='row'?cells.map(c=>c.col):[cell.col]};
    preview={};
  }
  function move(e){
    if(!drag||drag.pointer!==e.pointerId)return;
    const dx=e.clientX-drag.x, dy=e.clientY-drag.y;
    if(Math.abs(dx)>1||Math.abs(dy)>1)drag.moved=true;
    if(drag.moved)preview=moveOverlayCells(drag.cells,drag.columns,dx*100/drag.width,dy*100/drag.height);
  }
  function finish(e,cancel=false){
    if(!drag||drag.pointer!==e.pointerId)return;
    if(!cancel)move(e);
    const saved=preview, d=drag;drag=null;preview={};
    if(d.node.hasPointerCapture(e.pointerId))d.node.releasePointerCapture(e.pointerId);
    stationaryReleases=cancel||d.moved?0:Math.min(2,stationaryReleases+1);
    if(!cancel&&Object.keys(saved).length)onmove(saved);
  }
  function highlight(cell){
    if(canDrag&&cell.highlightable)onhighlight(cell);
  }
  function nudge(e,c){
    if(blocked||editTarget||settings.dragMode==='off')return;
    if((e.key==='Enter'||e.key===' ')&&!e.altKey&&!e.ctrlKey&&!e.metaKey&&!e.shiftKey){
      e.preventDefault();e.stopPropagation();
      if(!e.repeat)highlight(c);
      return;
    }
    const delta={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]}[e.key];
    if(!delta)return;e.preventDefault();e.stopPropagation();const f=e.shiftKey?5:1;
    onmove(moveOverlayCells(cells,settings.dragMode==='row'?cells.map(c=>c.col):[c.col],delta[0]*f,delta[1]*f));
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
    <div class="floating-cell" class:editing style:left={(editing?Math.min(55,point.x):point.x)+'%'} style:top={(editing?Math.min(65,point.y):point.y)+'%'} style:max-width={(100-(editing?Math.min(55,point.x):point.x))+'%'} style:max-height={(100-(editing?Math.min(65,point.y):point.y))+'%'}>
      {#if editing}
        <div class="inline-editor">
          <label class="editor-caption" for={'overlay-editor-'+page}>{c.sheet} · {c.address} · PDF {page}</label>
          <textarea id={'overlay-editor-'+page} bind:this={editor} aria-label={'Sửa ô '+c.address} value={draft} on:input={e=>ondraft(e.currentTarget.value)} on:keydown={editKey} disabled={saving} rows="3"></textarea>
          {#if error}<div class="error" role="alert">{error}</div>{/if}
          <div class="actions"><button disabled={saving} on:click={oncancel}>Hủy</button><button class="primary" disabled={saving} on:click={onapply}>Nhận sửa</button></div>
        </div>
      {:else}
        <div class="cell-tools">
          <!-- Keep the grip in layout when locked: removing it shifts the value upward. -->
          <button class="grip" class:grip-hidden={!canDrag} disabled={!canDrag} type="button"
            aria-label={'Kéo '+(settings.dragMode==='row'?'cả hàng':'ô '+c.address)+(c.highlightable?'. Nhấp đúp hoặc nhấn Enter để tô hoặc xóa màu nền ô '+c.address:'')}
            title={'Kéo để đặt vị trí. Dùng phím mũi tên để chỉnh nhẹ.'+(c.highlightable?' Nhấp đúp hoặc nhấn Enter để tô hoặc xóa màu nền ô '+c.address+'.':'')}
            on:pointerdown={e=>start(e,c)} on:pointermove={move} on:pointerup={e=>finish(e)}
            on:pointercancel={e=>finish(e,true)} on:lostpointercapture={e=>finish(e,true)}
            on:dblclick={()=>{if(stationaryReleases===2)highlight(c)}} on:keydown={e=>nudge(e,c)}>✥</button>
          {#if settings.labels}<span class="caption" style:opacity={settings.textOpacity/100}>{c.address}</span>{/if}
        </div>
        {#if c.editable&&!blocked&&!editTarget}
          <button class="value" class:backed={backing.padded} style:background-color={backing.color} title="Nhấp đúp hoặc Enter để sửa trực tiếp" on:dblclick={()=>onedit(c)} on:keydown={e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();onedit(c)}}}><span style:opacity={settings.textOpacity/100}>{c.text||'∅'}</span></button>
        {:else}<div class="value readonly" class:backed={backing.padded} style:background-color={backing.color} title={c.reason}><span style:opacity={settings.textOpacity/100}>{c.text||'∅'}</span></div>{/if}
      {/if}
    </div>
  {/each}
</div>
<style>
.layer{position:absolute;inset:0;pointer-events:none;z-index:2;font-family:"Segoe UI",Arial,sans-serif;font-weight:600;line-height:1.25}
.floating-cell{position:absolute;min-width:0;overflow:hidden;overflow-wrap:anywhere;white-space:pre-wrap;pointer-events:none}
.floating-cell.editing{z-index:5;overflow:auto;pointer-events:auto;width:min(430px,95%);min-width:0;overscroll-behavior:contain}
.cell-tools{display:flex;align-items:center;gap:4px;height:auto;line-height:1.1}.caption{font-size:11px;font-weight:500}
.grip,.grip:hover:enabled,.grip:active:enabled{font:14px/1 sans-serif;padding:2px 4px;border:1px solid currentColor;border-radius:3px;background:transparent;color:inherit;cursor:grab;touch-action:none;pointer-events:auto;user-select:none}.grip:active{cursor:grabbing}.grip.grip-hidden{visibility:hidden;pointer-events:none}
.value,.value:hover:enabled,.value:active:enabled{display:block;width:fit-content;max-width:100%;white-space:pre-wrap;overflow-wrap:anywhere;text-align:left;color:inherit;background:transparent;border:0;border-radius:0;padding:0;font:inherit;line-height:inherit;pointer-events:auto;cursor:text}.value.backed,.value.backed:hover:enabled,.value.backed:active:enabled{padding:2px 4px;border-radius:3px}.value.readonly{pointer-events:none}
.inline-editor{background:#fff;border:1px solid #92aca1;border-radius:5px;padding:6px;color:#213444;font:12px/1.4 "Segoe UI",sans-serif;white-space:normal;box-shadow:0 2px 7px #0002}.inline-editor textarea{display:block;width:100%;min-width:0;resize:vertical;font:inherit;font-size:15px;margin:4px 0;padding:4px}.editor-caption{font-weight:600;overflow-wrap:anywhere}.error{color:#9e261c}.actions{display:flex;justify-content:flex-end;gap:4px;margin-top:5px}
</style>
