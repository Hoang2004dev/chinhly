<script>
  import {tick} from 'svelte';
  import {clampOverlayWidth,moveOverlayCells,overlayBackground,overlayCaptionHeight,overlayTextY} from './text-overlay.js';
  export let cells=[], settings, page, height, blocked=false;
  export let onmove=()=>{}, onresize=()=>{}, onedit=()=>{};
  let layer, drag=null, preview={};
  let widthTarget=null, widthDrag=null, widthHandle;
  let clickFromDrag=false, doubleClickIncludesDrag=false;
  $: backing=overlayBackground(settings);
  $: canDrag=settings.dragMode!=='off'&&!blocked;
  $: canResize=!blocked;
  $: dragHint=settings.dragMode==='row'?'Kéo cả hàng':'Kéo ô chữ';
  $: if(drag&&(!canDrag||!cells.some(c=>c.col===drag.col)))clearDrag();
  $: if(widthTarget&&(!canResize||widthTarget.page!==page||!cells.some(c=>c.address===widthTarget.address)))closeWidth();
  function start(e,cell){
    if(e.button!==0||!e.isPrimary||drag)return;
    clickFromDrag=false;
    if(!canDrag)return;
    e.currentTarget.setPointerCapture(e.pointerId);
    drag={pointer:e.pointerId,node:e.currentTarget,col:cell.col,x:e.clientX,y:e.clientY,moved:false,cells,row:settings.dragMode==='row'};
  }
  function move(e){
    if(!canDrag||!drag||drag.pointer!==e.pointerId)return;
    const dx=e.clientX-drag.x,dy=e.clientY-drag.y;
    if(!drag.moved){
      if(Math.hypot(dx,dy)<4)return;
      const {width,height}=layer.getBoundingClientRect();
      if(!width||!height)return;
      drag.width=width;drag.height=height;
      drag.columns=drag.row?drag.cells.map(c=>c.col):[drag.col];
      drag.moved=true;
    }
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
      e.preventDefault();if(!e.repeat)onedit(c,e.currentTarget);return;
    }
    if(!canDrag||e.ctrlKey||e.altKey||e.metaKey)return;
    const delta={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]}[e.key];
    if(!delta)return;e.preventDefault();e.stopPropagation();const f=e.shiftKey?5:1;
    onmove(moveOverlayCells(cells,settings.dragMode==='row'?cells.map(c=>c.col):[c.col],delta[0]*f,delta[1]*f,height));
  }
  async function openWidth(e,c){
    if(!canResize||drag)return;
    e.preventDefault();
    const trigger=e.currentTarget;
    const layerWidth=layer.getBoundingClientRect().width;
    if(!layerWidth)return;
    closeWidth();
    const width=trigger.getBoundingClientRect().width*100/layerWidth;
    widthTarget={address:c.address,page,trigger,width};
    await tick();
    widthHandle?.focus({preventScroll:true});
  }
  function startWidth(e){
    if(e.button!==0||!e.isPrimary||!canResize||!widthTarget||widthDrag)return;
    const layerWidth=layer.getBoundingClientRect().width;
    if(!layerWidth)return;
    const node=e.currentTarget;
    node.setPointerCapture(e.pointerId);
    widthDrag={node,pointer:e.pointerId,x:e.clientX,width:widthTarget.width,layerWidth};
  }
  function moveWidth(e,c){
    if(!widthTarget||widthDrag?.pointer!==e.pointerId)return;
    const dx=e.clientX-widthDrag.x;
    widthTarget={...widthTarget,width:dx===0?widthDrag.width:clampOverlayWidth(widthDrag.width+dx*100/widthDrag.layerWidth,c.point.x)};
  }
  function finishWidth(e,c,cancel=false){
    if(widthDrag?.pointer!==e.pointerId)return;
    const changed=!cancel&&canResize&&Math.abs(e.clientX-widthDrag.x)>=1;
    if(changed)moveWidth(e,c);
    const width=widthTarget.width;
    closeWidth();
    if(changed)onresize(c.col,width,true);
  }
  function closeWidth(returnFocus=false){
    const trigger=widthTarget?.trigger;
    const active=widthDrag;
    widthTarget=null;widthDrag=null;
    if(active?.node.hasPointerCapture(active.pointer))active.node.releasePointerCapture(active.pointer);
    if(returnFocus)trigger?.focus({preventScroll:true});
  }
  function widthKey(e,c){
    if(e.isComposing||e.ctrlKey||e.altKey||e.metaKey)return;
    if(e.key==='Escape'){
      e.preventDefault();e.stopPropagation();closeWidth(true);return;
    }
    if((e.key!=='ArrowLeft'&&e.key!=='ArrowRight')||!widthTarget||widthDrag)return;
    e.preventDefault();e.stopPropagation();
    const width=clampOverlayWidth(widthTarget.width+(e.key==='ArrowRight'?1:-1)*(e.shiftKey?5:1),c.point.x);
    widthTarget={...widthTarget,width};
    onresize(c.col,width);
  }
</script>
<div class="layer" bind:this={layer} style:color={settings.color} style:font-size={settings.size+'px'} style:--caption-height={overlayCaptionHeight+'px'}>
  {#each cells as c (c.col)}
    {@const point=preview[c.col]||c.point}
    {@const resizing=canResize&&widthTarget?.address===c.address}
    {@const width=resizing?widthTarget.width:settings.widths?.[c.col]}
    {@const editable=c.editable&&!blocked}
    {@const editHint=editable?'Nhấp đúp hoặc Enter để sửa trực tiếp':c.reason}
    {@const textTop=overlayTextY(point.y,height)*height/100}
    {@const captionBelow=textTop<overlayCaptionHeight}
    {@const top=settings.labels&&!captionBelow?textTop-overlayCaptionHeight:textTop}
    <div class="floating-cell" class:resizing class:sized={width!==undefined}
      style:left={point.x+'%'} style:top={top+'px'} style:width={width!==undefined?width+'%':null}
      style:max-width={(100-point.x)+'%'} style:max-height={Math.max(0,height-top)+'px'}>
      {#if settings.labels}<span class="caption" class:below={captionBelow} style:opacity={settings.textOpacity/100}>{c.address}</span>{/if}
      {#if editable||canDrag||canResize}
        <button type="button" class="value" class:backed={backing.padded} class:draggable={canDrag} class:dragging={drag?.col===c.col&&drag.moved}
          style:background-color={backing.color}
          title={[canDrag?dragHint:'',editHint,canResize?'Nhấp phải để đổi chiều rộng':''].filter(Boolean).join(' · ')}
          on:pointerdown={e=>start(e,c)} on:pointermove={move} on:pointerup={finish}
          on:pointercancel={e=>finish(e,true)} on:lostpointercapture={e=>finish(e,true)}
          on:contextmenu={e=>openWidth(e,c)}
          on:click={trackClick} on:dblclick={e=>{if(editable&&!doubleClickIncludesDrag)onedit(c,e.currentTarget)}} on:keydown={e=>valueKey(e,c,editable)}
        ><span style:opacity={settings.textOpacity/100}>{c.text||'∅'}</span></button>
      {:else}<div class="value readonly" class:backed={backing.padded} style:background-color={backing.color} title={c.reason}><span style:opacity={settings.textOpacity/100}>{c.text||'∅'}</span></div>{/if}
      {#if resizing}
        <button type="button" class="width-handle" bind:this={widthHandle}
          style:top={settings.labels&&!captionBelow?overlayCaptionHeight+'px':'0'}
          style:bottom={settings.labels&&captionBelow?overlayCaptionHeight+'px':'0'}
          aria-label={'Đổi chiều rộng ô '+c.address} title="Kéo ngang hoặc dùng phím ← → để đổi chiều rộng"
          on:pointerdown={startWidth} on:pointermove={e=>moveWidth(e,c)} on:pointerup={e=>finishWidth(e,c)}
          on:pointercancel={e=>finishWidth(e,c,true)} on:lostpointercapture={e=>finishWidth(e,c,true)}
          on:keydown={e=>widthKey(e,c)} on:blur={()=>closeWidth()}><span aria-hidden="true">↔</span></button>
      {/if}
    </div>
  {/each}
</div>
<style>
.layer{position:absolute;inset:0;pointer-events:none;z-index:2;font-family:"Segoe UI",Arial,sans-serif;font-weight:600;line-height:1.25}
.floating-cell{position:absolute;display:flex;flex-direction:column;align-items:flex-start;min-width:0;overflow:hidden;overflow-wrap:anywhere;white-space:pre-wrap;pointer-events:none}
.caption{display:flex;align-items:center;height:var(--caption-height);flex:none;font-size:11px;font-weight:500;line-height:1.1}
.caption.below{order:1}
.value,.value:hover:enabled,.value:active:enabled{display:block;width:fit-content;max-width:100%;white-space:pre-wrap;overflow-wrap:anywhere;text-align:left;color:inherit;background:transparent;border:0;border-radius:0;padding:0;font:inherit;line-height:inherit;pointer-events:auto;cursor:var(--value-cursor,text)}.value.backed,.value.backed:hover:enabled,.value.backed:active:enabled{padding:2px 4px;border-radius:3px}.value.readonly{pointer-events:none}
.value.draggable{--value-cursor:grab;touch-action:none;user-select:none}
.value.dragging{--value-cursor:grabbing}
.floating-cell.sized .value{width:100%}
.floating-cell.resizing{z-index:3}
.resizing .value{outline:1px solid #2177a6;outline-offset:-1px}
.width-handle,.width-handle:hover:enabled,.width-handle:active:enabled{position:absolute;right:0;display:grid;place-items:center;width:min(15px,100%);border:0;border-radius:0;padding:0;background:#225b83;color:#fff;cursor:ew-resize;touch-action:none;pointer-events:auto;font:11px/1 system-ui,sans-serif}
.width-handle:focus-visible{outline-offset:-2px;outline-color:white}
</style>
