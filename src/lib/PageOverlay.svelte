<script>
  import OverlayEditor from './OverlayEditor.svelte';
  import {moveOverlayCells,overlayBackground,stackOverlayCells} from './text-overlay.js';
  export let cells=[], settings, page, blocked=false, editTarget=null, draft='', saving=false, error='', highlightColor='';
  export let onmove=()=>{}, onedit=()=>{}, onhighlight=()=>{}, ondraft=()=>{}, onapply=()=>{}, oncancel=()=>{};
  let layer, layerHeight=0, heights={}, drag=null, preview={};
  let stationaryReleases=0;
  $: backing=overlayBackground(settings);
  $: canDrag=settings.dragMode!=='off'&&!blocked&&!editTarget;
  $: placed=stackOverlayCells(cells,heights,layerHeight);
  function start(e,cell){
    if(blocked||editTarget||settings.dragMode==='off'||e.button!==0||!e.isPrimary||drag)return;
    const b=layer.getBoundingClientRect();if(!b.width||!b.height)return;
    e.preventDefault();e.stopPropagation();e.currentTarget.setPointerCapture(e.pointerId);
    drag={pointer:e.pointerId,node:e.currentTarget,x:e.clientX,y:e.clientY,width:b.width,height:b.height,moved:false,
      cells:placed,columns:settings.dragMode==='row'?placed.map(c=>c.col):[cell.col]};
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
    if(!blocked&&!editTarget&&cell.highlightable)onhighlight(cell);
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
    onmove(moveOverlayCells(placed,settings.dragMode==='row'?placed.map(c=>c.col):[c.col],delta[0]*f,delta[1]*f));
  }
</script>
<div class="layer" bind:this={layer} bind:clientHeight={layerHeight} style:color={settings.color} style:font-size={settings.size+'px'}>
  {#each placed as c (c.col)}
    {@const point=preview[c.col]||c.point}
    {@const editing=editTarget?.page===page&&editTarget?.address===c.address}
    {@const marked=!!c.fill&&c.fill.toLowerCase()===highlightColor}
    <div class="floating-cell" bind:clientHeight={heights[c.col]} class:editing class:marked style:left={(editing?Math.min(55,point.x):point.x)+'%'} style:top={(editing?Math.min(65,point.y):point.y)+'%'} style:max-width={(100-(editing?Math.min(55,point.x):point.x))+'%'} style:max-height={(100-(editing?Math.min(65,point.y):point.y))+'%'}>
      {#if editing}
        <OverlayEditor cell={c} {page} {draft} {saving} {error} {ondraft} {onapply} {oncancel}/>
      {:else}
        <div class="cell-tools">
          <!-- Keep the grip in layout when locked: removing it shifts the value upward. -->
          <button class="grip" class:grip-hidden={!canDrag} disabled={!canDrag} type="button"
            aria-label={'Kéo '+(settings.dragMode==='row'?'cả hàng':'ô '+c.address)+(c.highlightable?'. Nhấp đúp hoặc nhấn Enter để tô hoặc xóa màu nền ô '+c.address:'')}
            title={'Kéo để đặt vị trí. Dùng phím mũi tên để chỉnh nhẹ.'+(c.highlightable?' Nhấp đúp hoặc nhấn Enter để tô hoặc xóa màu nền ô '+c.address+'.':'')}
            on:pointerdown={e=>start(e,c)} on:pointermove={move} on:pointerup={e=>finish(e)}
            on:pointercancel={e=>finish(e,true)} on:lostpointercapture={e=>finish(e,true)}
            on:dblclick={()=>{if(stationaryReleases===2)highlight(c)}} on:keydown={e=>nudge(e,c)}>✥</button>
          {#if settings.labels}<span class="caption" class:backed={backing.padded}>{#if c.heading}<b>{c.heading}</b>{' · '}{/if}{c.address}</span>{/if}
          {#if c.editable}<button type="button" class="act" disabled={blocked||!!editTarget} aria-label={'Sửa ô '+c.address} on:click={()=>onedit(c)}>Sửa</button>{/if}
          {#if c.highlightable}<button type="button" class="act mark" aria-pressed={marked} disabled={blocked||!!editTarget} aria-label={(marked?'Bỏ đánh dấu ô ':'Đánh dấu ô ')+c.address} on:click={()=>onhighlight(c)}>{marked?'Bỏ dấu':'Đánh dấu'}</button>{/if}
        </div>
        {#if c.editable&&!blocked&&!editTarget}
          <button class="value" class:backed={backing.padded} style:background-color={backing.color} title="Nhấp đúp hoặc Enter để sửa trực tiếp" on:dblclick={()=>onedit(c)} on:keydown={e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();onedit(c)}}}><span style:opacity={settings.textOpacity/100}>{c.text||'∅'}</span></button>
        {:else}<div class="value readonly" class:backed={backing.padded} style:background-color={backing.color} title={c.reason}><span style:opacity={settings.textOpacity/100}>{c.text||'∅'}</span></div>{/if}
      {/if}
    </div>
  {/each}
</div>
<style>
.layer{position:absolute;inset:0;pointer-events:none;z-index:2;font-family:var(--ui-font);font-weight:600;line-height:1.25}
.floating-cell{position:absolute;min-width:0;overflow:hidden;overflow-wrap:anywhere;pointer-events:none}
.floating-cell.editing{z-index:5;overflow:auto;pointer-events:auto;width:min(430px,95%);min-width:0;overscroll-behavior:contain}
.cell-tools{display:flex;align-items:center;gap:4px;height:auto;margin-bottom:2px;line-height:1.1}.cell-tools{pointer-events:auto;width:fit-content;max-width:100%}.caption{min-width:0;font-size:var(--fs-small);font-weight:500;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.caption b{font-weight:700}.caption.backed{padding:1px 4px;border-radius:3px;background:#ffffffd9}
.act,.act:hover:enabled{flex:none;height:19px;padding:0 6px;border:1px solid var(--ui-border-strong);border-radius:var(--ui-radius);background:var(--ui-surface);color:var(--ui-text);font-weight:500;font-size:var(--fs-small);line-height:1;opacity:0;pointer-events:auto;cursor:pointer}
.act:hover:enabled{background:var(--ui-hover)}.floating-cell:hover .act,.floating-cell:focus-within .act,.act.mark[aria-pressed="true"]{opacity:1}
.act.mark[aria-pressed="true"]{background:var(--ui-danger-soft);border-color:var(--ui-danger);color:var(--ui-danger)}.floating-cell.marked .value{outline:2px solid #d9362b;outline-offset:-2px;border-radius:3px}
.grip,.grip:hover:enabled,.grip:active:enabled{font-size:var(--fs-head);line-height:1;padding:2px 4px;border:1px solid currentColor;border-radius:3px;background:transparent;color:inherit;cursor:grab;touch-action:none;pointer-events:auto;user-select:none}.grip:active{cursor:grabbing}.grip.grip-hidden{visibility:hidden;pointer-events:none}
.value,.value:hover:enabled,.value:active:enabled{display:block;width:fit-content;max-width:100%;white-space:pre-wrap;overflow-wrap:anywhere;text-align:left;color:inherit;background:transparent;border:0;border-radius:0;padding:0;font:inherit;line-height:inherit;pointer-events:auto;cursor:text}.value.backed,.value.backed:hover:enabled,.value.backed:active:enabled{padding:2px 4px;border-radius:3px}.value.readonly{pointer-events:none}
</style>
