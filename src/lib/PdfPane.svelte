<script>
  import {tick, onDestroy} from 'svelte';
  import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
  import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url';
  import {readRange} from './files.js';
  import {RenderCache,pageKey} from './pdf-cache.js';
  import {turboSettings,turboPlan,rasterScale,readPdfBytes} from './pdf-turbo.js';
  import {layoutPages, pageAt, wheelAmount, capturePageAnchor, restorePageAnchor} from './pdf-view.js';
  import {overlaySurfaceHeight,defaultOverlay,overlayCells} from './text-overlay.js';
  import PageOverlay from './PageOverlay.svelte';
  import {letters} from './grid-model.js';
  import {defaultPdfPages} from './keys.js';
  pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
  export let scrollStep=160, paneActive=true;
  export let pageKeys=defaultPdfPages;
  export let onmessage=()=>{};
  export let overlayOn=false, overlaySettings={...defaultOverlay}, overlay={}, overlayMaxCol=1;
  export let onpage=()=>{}, onoverlaychange=()=>{}, onoverlayedit=()=>{};
  export let onpresets=()=>{};
  export let overlaySnapshot=null, overlayBusy=false, editTarget=null, draft='', saving=false, editError='';
  export let onmoveoverlay=()=>{}, ondraft=()=>{}, onapply=()=>{}, oncancel=()=>{};
  let settingsOpen=false, wheelTime=-Infinity, resizeSerial=0;
  $: onpage({page:currentPage,total:pdf?.numPages||0});
  $: surfaceHeight=overlaySurfaceHeight(layout,viewHeight,overlayOn);
  $: columns=Array.from({length:Math.min(512,overlayMaxCol)},(_,i)=>i+1);

  let host, viewWidth=600, viewHeight=600, top=0;
  let pdf=null, docTask=null, title='', first={width:595,height:842}, measured=new Map();
  let rotation=0, zoom='fit', loading=false, issue='', pageInput='1', pageTyping=false;
  let serial=0, sizeFrame=0, direction=1, lastTop=0, lastPlan='';
  const speed=turboSettings(navigator.deviceMemory);
  let renderedSinceCleanup=0;
  const releaseCanvas=canvas=>{canvas.width=0;canvas.height=0;};
  const cache=new RenderCache(renderPage,{limit:speed.cacheBytes,workers:speed.workers,maxEntries:speed.maxPages,dispose:releaseCanvas,onIdle:async()=>{
    const doc=pdf;
    if(!doc||(paneActive&&renderedSinceCleanup<24))return;
    renderedSinceCleanup=0;
    await doc.cleanup();
  }});
  const pendingSizes=new Map();
  $: layout=layoutPages(pdf?.numPages||0, measured, first, viewWidth||600, zoom, rotation);
  $: currentPage=layout.pages.length ? pageAt(layout.pages,top+(overlayOn?12:Math.min(24,viewHeight/3)))+1 : 0;
  $: if (!pageTyping) pageInput=String(currentPage||1);
  $: visible=visiblePages(layout.pages,top,viewHeight,editTarget);
  function visiblePages(pages,y,h,target){
    const shown=pages.slice(Math.max(0,pageAt(pages,y)-1),pageAt(pages,y+h)+2);
    const pinned=target&&pages[target.page-1];
    return pinned&&!shown.some(p=>p.n===pinned.n)?[...shown,pinned].sort((a,b)=>a.n-b.n):shown;
  }
  $: if(paneActive)planPages(pdf,layout.pages,top,viewHeight,rotation,direction,editTarget);
  else {lastPlan='';cache.clear();}
  function planPages(doc,pages,y,h,angle,dir,target){
    if(!doc||!pages.length)return;
    const start=pageAt(pages,y),end=pageAt(pages,y+h);
    const {items,pinned}=turboPlan(pages,start,end,dir,angle,speed,window.devicePixelRatio||1,target?.page);
    const plan=items.map(({key,page,urgent})=>({key,urgent,args:{doc,...page,rotation:angle}}));
    const signature=plan.map(x=>x.key+(x.urgent?'!':'')).join('|')+';'+pinned.join('|');
    if(signature===lastPlan)return;
    lastPlan=signature;cache.plan(plan,pinned);
  }
  function onScroll(){const next=host.scrollTop;if(next!==lastTop)direction=next>lastTop?1:-1;lastTop=next;top=next;}


  export async function load(file) {
    const token=++serial;
    loading=true; issue='';
    let task, transport, rejectRange, alive=true;
    const rangeFailure=new Promise((_, reject)=>rejectRange=reject);
    // Attach a rejection handler even if reading the first chunk fails first.
    rangeFailure.catch(()=>{});
    try {
      if (!file.size) throw new Error('PDF trống.');
      const chunk=speed.chunk;
      const assets=new URL('./pdf-assets/', document.baseURI).href;
      const options={isEvalSupported:false,cMapUrl:assets+'cmaps/',cMapPacked:true,wasmUrl:assets+'wasm/',standardFontDataUrl:assets+'standard_fonts/',iccUrl:assets+'iccs/'};
      const read=(start,end)=>readRange(file.id,start,end);
      const readBytes=(start,end,check)=>readPdfBytes(read,start,end,{alive:check});
      if(file.size<=speed.fullReadBytes){
        // Small files: one contiguous buffer transferred to the PDF worker.
        const data=await readBytes(0,file.size,()=>token===serial);
        task=pdfjs.getDocument({...options,data});
      }else{
        // Fetch larger files on demand instead of warming the entire PDF.
        const head=await readBytes(0,Math.min(chunk,file.size),()=>token===serial);
        transport=new pdfjs.PDFDataRangeTransport(file.size,head,true,file.name);
        transport.abort=()=>{alive=false};
        transport.requestDataRange=(begin,end)=>{
          readBytes(begin,end,()=>alive).then(data=>{
            if(alive)transport.onDataRange(begin,data);
          }).catch(e=>{
            if(!alive)return;alive=false;rejectRange(e);
            if(docTask===task){issue='Không đọc được PDF: '+String(e);onmessage(issue)}
            task?.destroy().catch(()=>{});
          });
        };
        task=pdfjs.getDocument({...options,range:transport,rangeChunkSize:chunk,disableAutoFetch:true,disableStream:true});
      }
      const next=await Promise.race([task.promise,rangeFailure]);
      const firstPage=await Promise.race([next.getPage(1),rangeFailure]);
      if(token!==serial)throw new Error('Lượt mở PDF đã thay đổi.');
      const v=firstPage.getViewport({scale:1});
      const previous=docTask;cache.clear();renderedSinceCleanup=0;lastPlan='';cancelAnimationFrame(sizeFrame);sizeFrame=0;pendingSizes.clear();
      first={width:v.width,height:v.height};measured=new Map([[1,first]]);
      title=file.name;pdf=next;docTask=task;rotation=0;zoom='fit';top=0;lastTop=0;direction=1;
      await tick();host.scrollTop=0;host.scrollLeft=0;
      if(previous)await previous.destroy().catch(()=>{});
      onmessage('Đã mở '+file.name+' · '+next.numPages+' trang');
    } catch(e) {
      if(task!==docTask)await task?.destroy().catch(()=>{});
      throw new Error(e?.name==='PasswordException'?'PDF có mật khẩu. Hãy mở bản đã giải mã.':String(e?.message||e));
    } finally {if(token===serial)loading=false;}
  }

  function noteSize(doc,n,size){
    if(pdf!==doc||measured.has(n)||pendingSizes.has(n))return;
    // Uniform scan pages already have exactly the correct layout. Avoid a full
    // layout rebuild and scroll adjustment for every prefetched page.
    if(size.width===first.width&&size.height===first.height){measured.set(n,size);return;}
    pendingSizes.set(n,size);
    if(sizeFrame)return;
    sizeFrame=requestAnimationFrame(async()=>{
      sizeFrame=0;
      if(pdf!==doc){pendingSizes.clear();return}
      const y=host.scrollTop, index=pageAt(layout.pages,y+12), pos=layout.pages[index];
      if(!pos)return;
      const x=(y-pos.y)/pos.height;
      measured=new Map([...measured,...pendingSizes]);pendingSizes.clear();
      await tick();
      if(pdf!==doc||!host)return;
      const now=layout.pages[index];host.scrollTop=now.y+x*now.height;top=host.scrollTop;
    });
  }

  async function renderPage(a,signal){
    const page=await a.doc.getPage(a.n);
    let canvas,render,cancel;
    try{
      if(signal.aborted)throw new DOMException('Render cancelled','AbortError');
      const raw=page.getViewport({scale:1});
      noteSize(a.doc,a.n,{width:raw.width,height:raw.height});
      const angle=(page.rotate+a.rotation)%360;
      const original=page.getViewport({scale:1,rotation:angle});
      const width=Math.max(1,Math.round(a.width));
      const height=width*original.height/original.width;
      const device=rasterScale(width,height,window.devicePixelRatio||1);
      const v=page.getViewport({scale:Math.max(0.01,width/original.width*device),rotation:angle});
      canvas=document.createElement('canvas');canvas.width=Math.ceil(v.width);canvas.height=Math.ceil(v.height);
      canvas.style.cssText='width:100%;height:100%;display:block';
      render=page.render({canvas,viewport:v});
      cancel=()=>render.cancel();signal.addEventListener('abort',cancel,{once:true});
      await render.promise;
      if(signal.aborted)throw new DOMException('Render cancelled','AbortError');
      if(pdf===a.doc)renderedSinceCleanup++;
      return canvas;
    }catch(e){if(canvas)releaseCanvas(canvas);throw e;}
    finally{if(cancel)signal.removeEventListener('abort',cancel);page.cleanup();}
  }
  function paint(node,args){
    let version=0,prevKey='',lastDoc=null,lastActive=false,release=null;
    function detach(){node.replaceChildren();release?.();release=null;}
    async function apply(a){
      const key=pageKey(a,a.rotation);
      if(lastDoc===a.doc&&prevKey===key&&lastActive===a.active)return;
      const id=++version;detach();prevKey=key;lastDoc=a.doc;lastActive=a.active;
      if(!a.doc||!a.active)return;
      // Keep mounted canvases alive through plan changes, zoom and scroll.
      release=cache.hold(key);
      try{
        const canvas=cache.get(key)||await cache.request(key,a,0);
        if(id===version)node.replaceChildren(canvas);
      }catch(e){if(id===version&&e?.name!=='RenderingCancelledException'&&e?.name!=='AbortError'){node.textContent='Trang '+a.n+' · '+String(e?.message||e);}}
    }
    apply(args);return {update:apply,destroy(){version++;detach();}};
  }
  function resize(node){
    const ro=new ResizeObserver(async()=>{
      const w=node.clientWidth,h=node.clientHeight;
      if(w<=0||h<=0||(w===viewWidth&&h===viewHeight))return;
      const token=++resizeSerial,doc=pdf;
      const oldProbe=overlayOn?12:Math.min(24,viewHeight/3);
      const anchor=capturePageAnchor(layout.pages,top,oldProbe);
      viewWidth=w;viewHeight=h;
      if(anchor){await tick();if(token!==resizeSerial||pdf!==doc)return;
        const next=restorePageAnchor(layout.pages,anchor,overlayOn?12:Math.min(24,viewHeight/3));
        if(next!==null){node.scrollTop=next;onScroll();}}
    });ro.observe(node);return {destroy:()=>{resizeSerial++;ro.disconnect()}};
  }
  export function scrollByPx(delta){host?.scrollBy({top:delta})}
  export function currentNumber(){return currentPage}
  export function goPage(value){
    if(!pdf)return;
    const n=Math.min(pdf.numPages,Math.max(1,Math.trunc(Number(value)||1)));pageInput=String(n);
    host.scrollTop=Math.max(0,layout.pages[n-1].y-12);onScroll();
  }
  async function setView(nextZoom,nextRotation=rotation){
    const i=pageAt(layout.pages,(host?.scrollTop||0)+12), old=layout.pages[i];
    const fraction=old?(host.scrollTop-old.y)/old.height:0;
    zoom=nextZoom;rotation=nextRotation;await tick();
    const now=layout.pages[i];if(now){host.scrollTop=Math.max(0,now.y+fraction*now.height);onScroll();}
  }
  export function zoomBy(f){
    const m=measured.get(currentPage)||first, p=layout.pages[currentPage-1];
    const scale=zoom==='fit'?(p?p.width/(rotation%180===0?m.width:m.height)*72/96:1):zoom;
    setView(Math.max(0.1,Math.min(3,Math.round(scale*f*100)/100)));
  }
  export function fitWidth(){return setView('fit')}
  export function rotate(){return setView(zoom,(rotation+90)%360)}
  export async function resetView(){await setView('fit',0);goPage(1);if(host)host.scrollLeft=0}
  function wheel(node){
    const handle=e=>{
      if(e.target.closest?.('.inline-editor'))return;
      if(editTarget||overlayBusy){e.preventDefault();return;}
      if(e.ctrlKey||e.metaKey){e.preventDefault();zoomBy(e.deltaY<0?1.12:1/1.12);return}
      if(!pdf)return;e.preventDefault();const d=wheelAmount(e,scrollStep);
      if(e.shiftKey||Math.abs(e.deltaX)>Math.abs(e.deltaY)){if(host)host.scrollLeft+=d;}
      else if(overlayOn&&overlaySettings.pageStep){
        const now=performance.now();if(d&&now-wheelTime>130){wheelTime=now;goPage(currentPage+Math.sign(d));}
      }else if(host)host.scrollTop+=d;
    };
    node.addEventListener('wheel',handle,{passive:false});return {destroy(){node.removeEventListener('wheel',handle)}};
  }
  onDestroy(()=>{serial++;cache.clear();cancelAnimationFrame(sizeFrame);pdf=null;docTask?.destroy().catch(()=>{})});
</script>

<section class="pdf-pane" aria-label="Khung PDF">
  <header inert={!!editTarget||overlayBusy}>
    <strong title={title}>{title||'PDF'}</strong>
    <button aria-label="Trang PDF trước" title={'Trang trước ('+pageKeys.pdfPrev.replace('Mod','Ctrl')+')'} disabled={!pdf||currentPage<=1} on:click={()=>goPage(currentPage-1)}>‹</button>
    <input aria-label="Đi đến trang PDF" type="text" inputmode="numeric" bind:value={pageInput}
      on:focus={()=>pageTyping=true} on:blur={()=>{if(pageTyping){goPage(pageInput);pageTyping=false}}}
      on:keydown={e=>{if(e.key==='Enter'){goPage(pageInput);e.currentTarget.blur()}}} disabled={!pdf}/>
    <span>/ {pdf?.numPages||0}</span>
    <button aria-label="Trang PDF sau" title={'Trang sau ('+pageKeys.pdfNext.replace('Mod','Ctrl')+')'} disabled={!pdf||currentPage>=pdf.numPages} on:click={()=>goPage(currentPage+1)}>›</button>
    <div class="zoom"><button title="Thu nhỏ PDF" on:click={()=>zoomBy(1/1.2)}>−</button>
      <select aria-label="Zoom PDF" value={zoom} on:change={e=>setView(e.currentTarget.value==='fit'?'fit':Number(e.currentTarget.value))}>
        <option value="fit">Vừa rộng</option>
        {#each Array.from(new Set([0.25,0.5,0.75,1,1.25,1.5,2,3,...(zoom==='fit'?[]:[zoom])])).sort((a,b)=>a-b) as s}
          <option value={s}>{Math.round(s*100)}%</option>
        {/each}
      </select><button title="Phóng to PDF" on:click={()=>zoomBy(1.2)}>+</button></div>
  </header>
  {#if overlayOn}
    <div class="overlay-bar" inert={!!editTarget||overlayBusy}>
      <button title="Trang trước" disabled={!pdf||currentPage<=1} on:click={()=>goPage(currentPage-1)}>‹</button>
      <button title="Trang tiếp theo" disabled={!pdf||currentPage>=pdf.numPages} on:click={()=>goPage(currentPage+1)}>›</button>
      <label>Cột <select aria-label="Cột chữ nổi" value={overlaySettings.column} on:change={e=>onoverlaychange({column:Number(e.currentTarget.value)})}>
        <option value={0}>Tự động</option><option value={-1}>Cả hàng A:H</option>
        {#each columns as c}<option value={c}>{letters(c)}{c===8?' · Mã kèm theo':c===4?' · Trích yếu':''}</option>{/each}
        {#if overlaySettings.column>overlayMaxCol}<option value={overlaySettings.column}>{letters(overlaySettings.column)} (không có)</option>{/if}
      </select></label>
      <label>Hàng đầu <input aria-label="Hàng Excel ứng với trang 1" type="number" min="-100000" max="100000" value={overlaySettings.firstRow} on:change={e=>onoverlaychange({firstRow:e.currentTarget.value})}/></label>
      <label class="overlay-color">Màu chữ <input type="color" aria-label="Màu chữ nổi" title="Đổi màu chữ nổi" value={overlaySettings.color} on:input={e=>onoverlaychange({color:e.currentTarget.value})}/></label>
      <button class="background-toggle" aria-pressed={overlaySettings.backgroundEnabled} title="Bật/tắt nền trắng ôm sát chữ" on:click={()=>onoverlaychange({backgroundEnabled:!overlaySettings.backgroundEnabled})}>{overlaySettings.backgroundEnabled?'Nền chữ: Bật':'Nền chữ: Tắt'}</button>
      <button aria-expanded={settingsOpen} on:click={()=>settingsOpen=!settingsOpen}>Hiển thị {settingsOpen?'▴':'▾'}</button>
      <label>Di chuyển <select aria-label="Kiểu kéo chữ nổi" value={overlaySettings.dragMode} on:change={e=>onoverlaychange({dragMode:e.currentTarget.value})}><option value="cell">Từng ô</option><option value="row">Cả hàng</option><option value="off">Khóa vị trí</option></select></label>
      <label>Neo <select aria-label="Neo chữ nổi" value={overlaySettings.anchor} on:change={e=>onoverlaychange({anchor:e.currentTarget.value})}><option value="page">Theo trang</option><option value="screen">Cố định màn hình</option></select></label>
      <button aria-haspopup="dialog" title="Lưu nhiều bộ vị trí chữ nổi và chọn dùng lại" on:click={onpresets}>Vị trí đã lưu…</button>
      <button title="Xóa tọa độ đã kéo, dùng vị trí mặc định" on:click={()=>onoverlaychange({positions:{}})}>Đặt lại vị trí</button>
    </div>
    {#if settingsOpen}<div class="overlay-settings" inert={!!editTarget||overlayBusy}>
      {#each [['size','Cỡ chữ',12,90,'px'],['imageOpacity','Độ rõ ảnh',0,100,'%'],['textOpacity','Độ rõ chữ',10,100,'%'],['x','Ngang mặc định',0,85,'%'],['y','Dọc mặc định',0,80,'%']] as [key,label,min,max,unit]}
        <label>{label}<input aria-label={label} type="range" {min} {max} value={overlaySettings[key]} on:input={e=>onoverlaychange({[key]:Number(e.currentTarget.value)})}/><output>{overlaySettings[key]}{unit}</output></label>
      {/each}
      <label>Độ trắng nền <input aria-label="Độ trắng nền chữ" type="range" min="0" max="100" value={overlaySettings.backgroundOpacity} disabled={!overlaySettings.backgroundEnabled} on:input={e=>onoverlaychange({backgroundOpacity:Number(e.currentTarget.value)})}/><output>{overlaySettings.backgroundOpacity}%</output></label>
      <label class="check"><input type="checkbox" checked={overlaySettings.pageStep} on:change={e=>onoverlaychange({pageStep:e.currentTarget.checked})}/> Cuộn từng trang</label>
      <label class="check"><input type="checkbox" checked={overlaySettings.labels} on:change={e=>onoverlaychange({labels:e.currentTarget.checked})}/> Hiện địa chỉ ô</label>
      <button on:click={()=>onoverlaychange({...defaultOverlay})}>Đặt lại</button>
    </div>{/if}
    <div class="overlay-status" class:warn={!!overlay.warning||!overlay.ready} title={overlay.warning||overlay.reason}>
      {#if overlay.ready}<strong>{overlay.sheet} · {overlay.address} ↔ PDF {overlay.page}/{overlay.total}</strong>{:else}{overlay.reason}{/if}
      {#if overlay.warning}<span>{overlay.warning}</span>{/if}
      {#if editTarget}
        <span>Đang sửa {editTarget.sheet} · {editTarget.address} · PDF {editTarget.page}</span>
        <button disabled={saving} on:click={onapply}>Nhận sửa</button><button disabled={saving} on:click={oncancel}>Hủy (Esc)</button>
        {#if editError}<span role="alert">{editError}</span>{/if}
      {:else}<span>✥ Kéo chữ · Nhấp đúp để sửa · Tọa độ tự lưu</span>{/if}
    </div>
  {/if}
  <div class="pdf-stage" class:overlay-active={overlayOn} use:wheel>
  <div class="viewport" class:editing={!!editTarget} bind:this={host} use:resize on:scroll={onScroll} tabindex="0" role="region" aria-label="Trang PDF">
    {#if pdf}
      <div class="surface" style:width={layout.width+'px'} style:height={surfaceHeight+'px'}>
        {#each visible as p (p.n)}
          <div class="paper" aria-label={'Trang '+p.n} style:left={(layout.width-p.width)/2+'px'} style:top={p.y+'px'} style:width={p.width+'px'} style:height={p.height+'px'} style:opacity={overlayOn?overlaySettings.imageOpacity/100:1}
            use:paint={{doc:pdf,n:p.n,width:p.width,height:p.height,rotation,active:paneActive}}></div>
          {#if overlayOn&&overlaySnapshot&&overlaySettings.anchor==='page'}
            <div class="page-layer" style:left={(layout.width-p.width)/2+'px'} style:top={p.y+'px'} style:width={p.width+'px'} style:height={p.height+'px'}>
              <PageOverlay cells={overlayCells(overlaySnapshot,{page:p.n,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={p.n} blocked={overlayBusy} {editTarget} {draft} {saving} error={editError} onmove={onmoveoverlay} onedit={onoverlayedit} {ondraft} {onapply} {oncancel}/>
            </div>
          {/if}
        {/each}
      </div>
    {:else}
      <div class="empty"><b>PDF</b><p>Mở bản scan để đối chiếu</p><small>Chọn “Mở PDF…” trên thanh công cụ</small></div>
    {/if}
  </div>
  {#if overlayOn&&overlaySnapshot&&pdf&&overlaySettings.anchor==='screen'}
    <div class="screen-layer">
      <PageOverlay cells={overlayCells(overlaySnapshot,{page:editTarget?.page||currentPage,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={editTarget?.page||currentPage} blocked={overlayBusy} {editTarget} {draft} {saving} error={editError} onmove={onmoveoverlay} onedit={onoverlayedit} {ondraft} {onapply} {oncancel}/>
    </div>
  {/if}
  </div>
  {#if loading||issue}<aside role="status">{issue||'Đang mở PDF…'}</aside>{/if}
</section>
<style>
.pdf-pane{display:flex;flex-direction:column;height:100%;min-width:0;position:relative;background:#eef1f3}
header{display:flex;gap:7px;align-items:center;padding:6px 8px;background:#f7f9fa;border-bottom:1px solid #cfd8dd;min-height:36px;box-sizing:border-box}
strong{font-weight:650;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#225b83;max-width:40%}
header input{width:4em;text-align:center}header span{white-space:nowrap;font-variant-numeric:tabular-nums}
.zoom{margin-left:auto;display:flex;gap:3px;align-items:center}.zoom button{min-width:25px}
.pdf-stage{position:relative;flex:1;min-height:0;display:flex;flex-direction:column;overflow:hidden;background:#eef1f3}.pdf-stage.overlay-active{background:#fff}
.viewport{overflow-anchor:none;overflow:auto;flex:1;min-height:0;position:relative;overscroll-behavior:contain;scrollbar-gutter:stable}
.surface{position:relative;margin:0 auto}.paper{position:absolute;background:white;box-shadow:0 1px 4px #41546735;overflow:hidden}
.empty{display:grid;place-content:center;justify-items:center;text-align:center;height:100%;color:#536979}.empty b{font-size:20px;letter-spacing:.06em;color:#325b75}.empty p{font-size:16px;margin:.8em 0 .4em}
aside{position:absolute;bottom:8px;left:8px;padding:5px 10px;background:#fff8da;border:1px solid #dfce9c;border-radius:4px}
.overlay-bar,.overlay-settings{display:flex;align-items:center;flex-wrap:wrap;gap:6px;padding:6px 8px;background:#f6faf8;border-bottom:1px solid #dce6e0}
.overlay-bar label,.overlay-settings label{display:flex;align-items:center;gap:5px;font-size:12px}
.background-toggle[aria-pressed="true"]{background:#e2f0e8;border-color:#9dbdad;color:#235d49;font-weight:600}.overlay-bar input{width:66px}.overlay-bar .overlay-color input{width:34px;height:26px;padding:2px;cursor:pointer;flex-shrink:0}.overlay-bar select{max-width:155px}
.overlay-settings{background:#f9fafb;column-gap:14px}.overlay-settings input[type=range]{width:92px;accent-color:#467b65;padding:0}.overlay-settings output{min-width:34px;color:#466052;font-variant-numeric:tabular-nums}.overlay-settings .check{gap:3px}
.overlay-status{display:flex;gap:8px;flex-wrap:wrap;background:#edf5f0;color:#385b48;padding:4px 9px;font-size:11px;line-height:1.35}.overlay-status strong{max-width:100%;color:inherit}.overlay-status.warn{background:#fff3df;color:#85561c}
.page-layer{position:absolute;pointer-events:none;z-index:2;overflow:hidden}
.viewport.editing{overflow:hidden}.screen-layer{position:absolute;inset:0 14px 0 0;pointer-events:none;z-index:3;overflow:hidden}
</style>

