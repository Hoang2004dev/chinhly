<script>
  import {tick,onDestroy} from 'svelte';
  import {sheetDropIndex} from './sheet-tab-drag.js';
  import {isSheetDone} from './sheet-done.js';
  export let sheets=[], activeId='', disabled=false, reorderable=false;
  export let onselect=()=>{}, onmenu=()=>{}, onmove=()=>{}, onmarkblack=null;
  let strip,lastReveal='',dragId='',dragOrder='',dropGap=-1,dragX=0,scrollFrame=0,suppressClickUntil=0;
  $: order=sheets.map(s=>s.id).join('\0');
  $: if(dragId&&(disabled||!reorderable||order!==dragOrder))resetDrag();
  $: reveal(activeId,sheets);
  async function reveal(id,items){
    await tick();
    if(id!==activeId||items!==sheets||!strip)return;
    const signature=JSON.stringify([id,items.map(s=>s.id)]);
    if(signature===lastReveal||dragId)return;
    lastReveal=signature;
    const tab=strip.querySelector('[aria-selected="true"]')?.closest('.tab-item');
    if(!tab)return;
    const left=tab.offsetLeft,right=left+tab.offsetWidth;
    if(left<strip.scrollLeft)strip.scrollLeft=left;
    else if(right>strip.scrollLeft+strip.clientWidth)strip.scrollLeft=right-strip.clientWidth;
  }
  function wheel(node){
    const handle=e=>{
      if(e.ctrlKey||e.metaKey||e.altKey||node.scrollWidth<=node.clientWidth)return;
      const amount=Math.abs(e.deltaX)>Math.abs(e.deltaY)?e.deltaX:e.deltaY;
      if(!amount)return;
      e.preventDefault();e.stopPropagation();
      node.scrollLeft+=amount*(e.deltaMode===1?24:e.deltaMode===2?node.clientWidth:1);
    };
    node.addEventListener('wheel',handle,{passive:false});
    return {destroy:()=>node.removeEventListener('wheel',handle)};
  }
  function resetDrag(){
    if(dragId)suppressClickUntil=Date.now()+200;
    dragId='';dragOrder='';dropGap=-1;cancelAnimationFrame(scrollFrame);scrollFrame=0;
  }
  function startDrag(e,id){
    if(disabled||!reorderable||sheets.length<2){e.preventDefault();return;}
    dragId=id;dragOrder=order;dragX=e.clientX;
    e.dataTransfer.effectAllowed='move';e.dataTransfer.setData('text/plain',id);
  }
  function locateGap(){
    const tabs=[...strip.querySelectorAll('.tab-item')];
    dropGap=tabs.findIndex(tab=>{const b=tab.getBoundingClientRect();return dragX<b.left+b.width/2;});
    if(dropGap<0)dropGap=tabs.length;
  }
  function edgeScroll(){
    scrollFrame=0;if(!dragId||!strip)return;
    const b=strip.getBoundingClientRect();
    const delta=dragX<b.left+28?-7:dragX>b.right-28?7:0;
    if(delta){strip.scrollLeft+=delta;locateGap();}
    scrollFrame=requestAnimationFrame(edgeScroll);
  }
  function dragOver(e){
    if(!dragId||disabled||!reorderable)return;
    e.preventDefault();e.dataTransfer.dropEffect='move';dragX=e.clientX;locateGap();
    if(!scrollFrame)scrollFrame=requestAnimationFrame(edgeScroll);
  }
  function dragLeave(e){
    if(strip.contains(e.relatedTarget))return;
    dropGap=-1;cancelAnimationFrame(scrollFrame);scrollFrame=0;
  }
  async function drop(e){
    if(!dragId)return;
    e.preventDefault();e.stopPropagation();
    const id=dragId,valid=!disabled&&reorderable&&order===dragOrder;
    dragX=e.clientX;locateGap();
    const from=sheets.findIndex(s=>s.id===id),to=sheetDropIndex(from,dropGap,sheets.length);
    resetDrag();
    if(valid&&to>=0&&to!==from)await onmove(id,to);
  }
  function markBlack(id){
    if(!disabled&&!dragId&&Date.now()>=suppressClickUntil)onmarkblack?.(id);
  }
  onDestroy(()=>cancelAnimationFrame(scrollFrame));
  function navigate(e){
    if(disabled||e.isComposing||e.ctrlKey||e.metaKey||e.altKey||e.shiftKey)return;
    const tabs=[...strip.querySelectorAll('[role="tab"]')];
    const index=tabs.indexOf(e.target);
    if(index<0)return;
    const next={ArrowLeft:Math.max(0,index-1),ArrowRight:Math.min(tabs.length-1,index+1),Home:0,End:tabs.length-1}[e.key];
    if(next===undefined)return;
    e.preventDefault();e.stopPropagation();
    tabs[next]?.focus({preventScroll:true});
    tabs[next]?.scrollIntoView({block:'nearest',inline:'nearest'});
    onselect(sheets[next].id);
  }
</script>

<div class="tabs" class:is-dragging={!!dragId} role="tablist" aria-label="Danh sách sheet" tabindex="-1" bind:this={strip} use:wheel on:keydown={navigate}
  on:dragover={dragOver} on:dragleave={dragLeave} on:drop={drop}>
  {#each sheets as sheet,i (sheet.id)}
    {@const done=isSheetDone(sheet)}
    <div class="tab-item" class:current={sheet.id===activeId} class:done
      class:dragged={dragId===sheet.id} class:drop-before={!!dragId&&dropGap===i} class:drop-after={!!dragId&&dropGap===sheets.length&&i===sheets.length-1}
      style={'--tab-color:'+(sheet.color||'transparent')}>
      <button class="tab-label" type="button" role="tab" aria-selected={sheet.id===activeId}
      tabindex={sheet.id===activeId?0:-1} {disabled} title={sheet.name+(done?' · Đã xong (tab đen)':'')+(onmarkblack&&!done?' · Nhấp đúp để đánh dấu xong (tô đen)':'')+(reorderable?' · Kéo thả để đổi vị trí':'')+' · Chuột phải để thao tác'}
      draggable={reorderable&&!disabled&&sheets.length>1}
      on:dragstart={e=>startDrag(e,sheet.id)} on:dragend={resetDrag}
      on:click={e=>{if(e.detail<=1&&Date.now()>=suppressClickUntil)onselect(sheet.id)}}
      on:dblclick={()=>markBlack(sheet.id)} on:contextmenu|preventDefault={()=>onmenu(sheet.id)}>{#if done}<span class="done-mark" aria-hidden="true">✓</span>{/if}<span class="name">{sheet.name}</span></button>
    </div>
  {/each}
</div>

<style>
  .tabs{position:relative;display:flex;align-items:center;gap:0;flex:1 1 0;min-width:0;overflow-x:auto;overflow-y:hidden;scrollbar-width:thin;scrollbar-color:var(--ui-border-strong) transparent;overscroll-behavior-x:contain;padding:2px;scroll-padding-inline:2px}
  .tabs::-webkit-scrollbar{height:4px}.tabs::-webkit-scrollbar-thumb{background:var(--ui-border-strong)}.tabs::-webkit-scrollbar-track{background:transparent}
  .tab-item{position:relative;display:flex;align-items:center;flex:0 0 auto;min-width:50px;max-width:180px;height:26px;box-sizing:border-box;border:1px solid transparent;border-bottom:2px solid var(--tab-color);border-radius:4px;background:transparent;color:var(--ui-muted)}
  .tab-item:not(.current):hover{background:var(--ui-hover,#e8ecf1)}.tab-item.done:not(.current){background:var(--ui-hover);color:var(--ui-text)}.tab-item.current{background:var(--ui-surface,#ffffff);color:var(--ui-accent,#107c41);border-color:var(--ui-border,#e1e5eb);border-bottom:2px solid var(--tab-color);box-shadow:0 1px 2px #0f172a0d}
  .done-mark{flex:none;margin-right:4px;font-size:var(--fs-small);font-weight:700;color:var(--ui-text)}.tab-item.current .done-mark{color:var(--ui-accent,#107c41)}
  button{display:flex;align-items:center;font: inherit;color:inherit;box-sizing:border-box;cursor:pointer;user-select:none;white-space:nowrap;border:0;border-radius:0;height:24px;background:transparent;box-shadow:none}
  .tab-label{flex:1 1 auto;min-width:0;padding:0 10px}.current .tab-label{font-weight:600}
  .tab-label:hover:enabled{background:transparent;border:0}
  .name{min-width:0;overflow:hidden;text-overflow:ellipsis}
  button[draggable="true"]{cursor:grab}.is-dragging button{cursor:grabbing}.dragged{opacity:.4}
  .drop-before::before,.drop-after::after{content:"";position:absolute;top:1px;bottom:1px;width:2px;background:#1a73e8;pointer-events:none}.drop-before::before{left:-1px}.drop-after::after{right:-1px}
  button:disabled{opacity:.5;cursor:default}button:focus-visible{outline:2px solid var(--ui-focus);outline-offset:-2px}
</style>
