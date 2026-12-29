<script>
  import {tick,onDestroy} from 'svelte';
  import {sheetDropIndex} from './sheet-tab-drag.js';
  export let sheets=[], activeId='', disabled=false, reorderable=false;
  export let commentCounts={};
  export let onselect=()=>{}, onmenu=()=>{}, onmove=()=>{}, ondblclicktab=()=>{};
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
  function select(id){if(Date.now()>=suppressClickUntil)onselect(id);}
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
    <div class="tab-item" class:current={sheet.id===activeId}
      class:dragged={dragId===sheet.id} class:drop-before={!!dragId&&dropGap===i} class:drop-after={!!dragId&&dropGap===sheets.length&&i===sheets.length-1}
      style={'--tab-color:'+(sheet.color||'transparent')}>
      <button class="tab-label" type="button" role="tab" aria-selected={sheet.id===activeId}
      tabindex={sheet.id===activeId?0:-1} {disabled} title={sheet.name+(commentCounts[sheet.id]?' · '+commentCounts[sheet.id]+' nhận xét chưa giải quyết':'')+(reorderable?' · Kéo thả để đổi vị trí':'')+' · Nhấp đúp để đánh dấu xong · Chuột phải để thao tác'}
      aria-label={sheet.name+(sheet.color?', màu tab '+sheet.color:'')+(commentCounts[sheet.id]?', '+commentCounts[sheet.id]+' nhận xét chưa giải quyết':'')}
      draggable={reorderable&&!disabled&&sheets.length>1}
      on:dragstart={e=>startDrag(e,sheet.id)} on:dragend={resetDrag}
      on:click={()=>select(sheet.id)}
      on:dblclick|preventDefault={()=>{if(!disabled)ondblclicktab(sheet.id);}}
      on:contextmenu|preventDefault={()=>onmenu(sheet.id)}>{#if sheet.color}<span class="tab-color-marker" aria-hidden="true"></span>{/if}<span class="name">{sheet.name}</span>{#if commentCounts[sheet.id]}<span class="comment-count" aria-hidden="true">{commentCounts[sheet.id]}</span>{/if}</button>
    </div>
  {/each}
</div>

<style>
  .tabs{position:relative;display:flex;align-items:center;gap:0;flex:1 1 0;min-width:0;overflow-x:auto;overflow-y:hidden;scrollbar-width:thin;scrollbar-color:#c5ccd2 transparent;overscroll-behavior-x:contain;padding:2px;scroll-padding-inline:2px}
  .tabs::-webkit-scrollbar{height:4px}.tabs::-webkit-scrollbar-thumb{background:#c5ccd2}.tabs::-webkit-scrollbar-track{background:transparent}
  .tab-item{position:relative;display:flex;align-items:center;flex:0 0 auto;min-width:50px;max-width:190px;height:28px;box-sizing:border-box;border-radius:6px 6px 0 0;border-bottom:2.5px solid var(--tab-color);background:transparent;color:var(--ui-text-muted,#3c4043);transition:background-color .12s ease,color .12s ease}
  .tab-item:not(.current):hover{background:#e8eef3}.tab-item.current{background:#e6f4ea;color:#137333}
  button{display:flex;align-items:center;font:12px "Segoe UI",system-ui,sans-serif;color:inherit;box-sizing:border-box;cursor:pointer;user-select:none;white-space:nowrap;border:0;border-radius:0;height:26px;background:transparent;box-shadow:none}
  .tab-label{flex:1 1 auto;min-width:0;padding:0 10px;gap:5px}.current .tab-label{font-weight:600}
  .tab-color-marker{width:7px;height:7px;border-radius:999px;background:var(--tab-color);flex:none;box-shadow:inset 0 0 0 1px rgba(0,0,0,.16)}
  .tab-label:hover:enabled{background:transparent;border:0}
  .name{min-width:0;overflow:hidden;text-overflow:ellipsis}
  .comment-count{flex:none;margin-left:5px;padding:1px 5px;border-radius:10px;background:#fff0cc;color:#854d00;font-size:10px;font-weight:600;line-height:14px}
  button[draggable="true"]{cursor:grab}.is-dragging button{cursor:grabbing}.dragged{opacity:.4}
  .drop-before::before,.drop-after::after{content:"";position:absolute;top:1px;bottom:1px;width:2px;background:#1a73e8;pointer-events:none}.drop-before::before{left:-1px}.drop-after::after{right:-1px}
  button:disabled{opacity:.5;cursor:default}button:focus-visible{outline:2px solid #2177a6;outline-offset:-2px}
</style>
