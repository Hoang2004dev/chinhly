<script>
  import {tick, onDestroy} from 'svelte';
  import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
  import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url';
  import {readRange} from './files.js';
  import {RenderCache,renderPlan,pageKey} from './pdf-cache.js';
  import {layoutPages, pageAt, wheelAmount, capturePageAnchor, restorePageAnchor} from './pdf-view.js';
  import {overlaySurfaceHeight,defaultOverlay,overlayCells} from './text-overlay.js';
  import PageOverlay from './PageOverlay.svelte';
  import ColorMenu from './ColorMenu.svelte';
  import {letters} from './grid-model.js';
  import {defaultPdfPages} from './keys.js';
  pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
  export let scrollStep=160, paneActive=true;
  export let pageKeys=defaultPdfPages;
  export let onmessage=()=>{};
  export let overlayOn=false, canOverlay=false, ontoggleoverlay=()=>{}, overlaySettings={...defaultOverlay}, overlay={}, overlayMaxCol=1;
  export let onpage=()=>{}, onoverlaychange=()=>{}, onoverlayedit=()=>{};
  export let onpresets=()=>{};
  export let overlaySnapshot=null, overlayBusy=false, editTarget=null, draft='', saving=false, editError='';
  export let onmoveoverlay=()=>{}, ondraft=()=>{}, onapply=()=>{}, oncancel=()=>{};
  let settingsOpen=false, settingsRight=false, colorMenu=false, colorMenuRight=false, colMenu=false, colMenuRight=false, zoomDraft='100%', zoomEditing=false, zoomMenu=false, zoomMenuRight=false, wheelTime=-Infinity, resizeSerial=0;
  const zoomPresets=[25,50,75,100,125,150,200,300];
  function toggleSettings(e){
    if(settingsOpen){settingsOpen=false;return;}
    zoomMenu=false;colorMenu=false;colMenu=false;
    const b=e.currentTarget.closest('.opacity-pop-wrap')?.getBoundingClientRect(), pane=e.currentTarget.closest('.pdf-pane')?.getBoundingClientRect();
    settingsRight=!!(b&&pane&&b.left+300>pane.right-8&&b.right-300>=pane.left);
    settingsOpen=true;
  }
  function toggleColorMenu(e){
    if(colorMenu){colorMenu=false;return;}
    settingsOpen=false;zoomMenu=false;colMenu=false;
    const b=e.currentTarget.closest('.color-picker-wrap')?.getBoundingClientRect(), pane=e.currentTarget.closest('.pdf-pane')?.getBoundingClientRect();
    colorMenuRight=!!(b&&pane&&b.left+216>pane.right-8&&b.right-216>=pane.left);
    colorMenu=true;
  }
  function pickOverlayColor(hex){colorMenu=false;onoverlaychange({color:hex});}
  function toggleColMenu(e){
    if(colMenu){colMenu=false;return;}
    settingsOpen=false;colorMenu=false;zoomMenu=false;
    const b=e.currentTarget.closest('.col-picker-wrap')?.getBoundingClientRect(), pane=e.currentTarget.closest('.pdf-pane')?.getBoundingClientRect();
    colMenuRight=!!(b&&pane&&b.left+230>pane.right-8&&b.right-230>=pane.left);
    colMenu=true;
  }
  function togglePickedCol(c){
    const base=overlaySettings.column===-2?pickedCols:(overlaySettings.column>0?[overlaySettings.column]:[]);
    const next=base.includes(c)?base.filter(x=>x!==c):[...base,c].sort((a,b)=>a-b);
    onoverlaychange({column:-2,columns:next});
  }
  function columnLabel(s){
    if(s.column===-1)return 'A:H';
    if(s.column===-2){
      const list=s.columns||[];
      if(!list.length)return 'Chưa chọn';
      return list.length<=4?list.map(letters).join(', '):list.slice(0,3).map(letters).join(', ')+' +'+(list.length-3);
    }
    return s.column===0?'Tự động':letters(s.column);
  }
  function currentScale(){
    if(zoom!=='fit')return zoom;
    if(!pdf)return 1;
    const m=measured.get(currentPage)||first, p=layout.pages[currentPage-1];
    return p?p.width/(rotation%180===0?m.width:m.height)*72/96:1;
  }
  function toggleZoomMenu(e){
    if(zoomMenu){zoomMenu=false;return;}
    settingsOpen=false;colorMenu=false;colMenu=false;
    const b=e.currentTarget.closest('.zoom-wrap')?.getBoundingClientRect(), pane=e.currentTarget.closest('.pdf-pane')?.getBoundingClientRect();
    zoomMenuRight=!!(b&&pane&&b.left+90>pane.right-8);
    zoomMenu=true;
  }
  function setZoomChoice(next){zoomMenu=false;setView(next);}
  function commitZoom(){
    if(!zoomEditing)return;
    zoomEditing=false;
    const pct=Number(String(zoomDraft).replace(/%/g,'').trim().replace(',','.'));
    if(Number.isFinite(pct)&&pct>0){const next=Math.max(0.1,Math.min(3,Math.round(pct)/100));setView(next);zoomDraft=Math.round(next*100)+'%';}
    else zoomDraft=Math.round(currentScale()*100)+'%';
  }
  function zoomInputKey(e){
    if(e.key==='Enter'){e.preventDefault();commitZoom();e.currentTarget.blur();}
    else if(e.key==='Escape'){e.preventDefault();e.stopPropagation();zoomEditing=false;zoomDraft=Math.round(currentScale()*100)+'%';e.currentTarget.blur();}
  }
  $: onpage({page:currentPage,total:pdf?.numPages||0});
  $: surfaceHeight=overlaySurfaceHeight(layout,viewHeight,overlayOn);
  $: columns=Array.from({length:Math.min(512,Math.max(8,overlayMaxCol))},(_,i)=>i+1);
  $: pickedCols=overlaySettings.columns||[];
  $: pickedSet=new Set(overlaySettings.column===-2?pickedCols:[]);

  let host, viewWidth=600, viewHeight=600, top=0;
  let pdf=null, docTask=null, title='', first={width:595,height:842}, measured=new Map();
  let rotation=0, zoom='fit', loading=false, issue='', pageInput='1', pageTyping=false;
  let serial=0, sizeFrame=0, direction=1, lastTop=0, lastPlan='';
  const cache=new RenderCache(renderPage);
  const pendingSizes=new Map();
  $: layout=layoutPages(pdf?.numPages||0, measured, first, viewWidth||600, zoom, rotation);
  $: currentPage=layout.pages.length ? pageAt(layout.pages,top+(overlayOn?12:Math.min(24,viewHeight/3)))+1 : 0;
  $: displayZoom=(()=>{
    if(zoom!=='fit')return zoom;
    if(!pdf)return 1;
    const m=measured.get(currentPage)||first, p=layout.pages[currentPage-1];
    return p?p.width/(rotation%180===0?m.width:m.height)*72/96:1;
  })();
  $: if(!zoomEditing)zoomDraft=Math.round(displayZoom*100)+'%';
  $: if (!pageTyping) pageInput=String(currentPage||1);
  $: visible=visiblePages(layout.pages,top,viewHeight,editTarget);
  function visiblePages(pages,y,h,target){
    const shown=pages.slice(Math.max(0,pageAt(pages,y)-1),pageAt(pages,y+h)+2);
    const pinned=target&&pages[target.page-1];
    return pinned&&!shown.some(p=>p.n===pinned.n)?[...shown,pinned].sort((a,b)=>a.n-b.n):shown;
  }
  $: if(paneActive)planPages(pdf,layout.pages,top,viewHeight,rotation,direction);
  function planPages(doc,pages,y,h,angle,dir){
    if(!doc||!pages.length)return;
    const start=pageAt(pages,y),end=pageAt(pages,y+h);
    const candidates=renderPlan(pages,start,end,dir,10,4);
    // The adjacent DOM nodes must remain requested even when direction changes.
    const pinned=pages.slice(Math.max(0,start-1),end+2).map(p=>pageKey(p,angle));
    const pinnedSet=new Set(pinned),plan=[];let estimated=0;
    for(const p of candidates){
      const key=pageKey(p,angle),d=Math.min(window.devicePixelRatio||1,1.5,4096/Math.max(p.width,p.height),Math.sqrt(3_500_000/(p.width*p.height)));
      const bytes=Math.ceil(p.width*d)*Math.ceil(p.height*d)*4;
      if(pinnedSet.has(key)||estimated+bytes<=cache.limit*.88){plan.push({key,args:{doc,...p,rotation:angle}});estimated+=bytes;}
    }
    const signature=plan.map(x=>x.key).join('|')+';'+pinned.join('|');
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
      const chunk=1024*1024;
      const assets=new URL('./pdf-assets/', document.baseURI).href;
      const options={isEvalSupported:false,cMapUrl:assets+'cmaps/',cMapPacked:true,wasmUrl:assets+'wasm/',standardFontDataUrl:assets+'standard_fonts/',iccUrl:assets+'iccs/'};
      const head=await readRange(file.id,0,Math.min(chunk,file.size));
      transport=new pdfjs.PDFDataRangeTransport(file.size,head,true,file.name);
      transport.abort=()=>{alive=false};
      transport.requestDataRange=(begin,end)=>{
        (async()=>{
          // PDF.js can collapse many chunk requests into one. The native bridge bounds each read.
          const blocks=[];
          for(let start=begin;alive&&start<end;start+=4*1024*1024){
            blocks.push(await readRange(file.id,start,Math.min(end,start+4*1024*1024)));
          }
          if(!alive)return;
          let data=blocks[0];
          if(blocks.length>1){data=new Uint8Array(end-begin);let offset=0;for(const b of blocks){data.set(b,offset);offset+=b.length}}
          transport.onDataRange(begin,data);
        })().catch(e=>{if(!alive)return;rejectRange(e);if(docTask===task){issue='Không đọc được PDF: '+String(e);onmessage(issue)}task?.destroy().catch(()=>{})});
      };
      task=pdfjs.getDocument({...options,range:transport,rangeChunkSize:chunk,disableAutoFetch:true,disableStream:true});
      const next=await Promise.race([task.promise,rangeFailure]);
      const firstPage=await Promise.race([next.getPage(1),rangeFailure]);
      if(token!==serial)throw new Error('Lượt mở PDF đã thay đổi.');
      const v=firstPage.getViewport({scale:1});
      const previous=docTask;cache.clear();lastPlan='';cancelAnimationFrame(sizeFrame);sizeFrame=0;pendingSizes.clear();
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
    if(signal.aborted)throw new DOMException('Render cancelled','AbortError');
    const raw=page.getViewport({scale:1});
    noteSize(a.doc,a.n,{width:raw.width,height:raw.height});
    const angle=(page.rotate+a.rotation)%360;
    const original=page.getViewport({scale:1,rotation:angle});
    const width=Math.max(1,Math.round(a.width));
    const height=width*original.height/original.width;
    const cssScale=width/original.width;
    // Bound rendering resolution (not PDF source quality); zoom still gives more detail.
    const device=Math.min(window.devicePixelRatio||1,1.5,4096/Math.max(width,height),Math.sqrt(3_500_000/(width*height)));
    const v=page.getViewport({scale:Math.max(0.01,cssScale*device),rotation:angle});
    const canvas=document.createElement('canvas');canvas.width=Math.ceil(v.width);canvas.height=Math.ceil(v.height);
    canvas.style.cssText='width:100%;height:100%;display:block';
    const render=page.render({canvas,viewport:v});
    const cancel=()=>render.cancel();signal.addEventListener('abort',cancel,{once:true});
    try{await render.promise;return canvas;}finally{signal.removeEventListener('abort',cancel);}
  }
  function paint(node,args){
    let version=0,prevKey='',lastDoc=null;
    async function apply(a){
      const key=pageKey(a,a.rotation);
      if(lastDoc===a.doc&&prevKey===key)return;
      if(lastDoc!==a.doc)node.replaceChildren();
      prevKey=key;lastDoc=a.doc;const id=++version;
      if(!a.doc)return;
      const cached=cache.get(key);
      if(cached){node.replaceChildren(cached);return;}
      try{const canvas=await cache.request(key,a,0);if(id===version)node.replaceChildren(canvas);}
      catch(e){if(id===version&&e?.name!=='RenderingCancelledException'&&e?.name!=='AbortError'){node.textContent='Trang '+a.n+' · '+String(e?.message||e);}}
    }
    apply(args);return {update:apply,destroy(){version++;node.replaceChildren();}};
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
    setView(Math.max(0.1,Math.min(3,Math.round(currentScale()*f*100)/100)));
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

<svelte:window on:pointerdown={e=>{if(settingsOpen&&!e.target.closest('.opacity-pop-wrap'))settingsOpen=false;if(colorMenu&&!e.target.closest('.color-picker-wrap'))colorMenu=false;if(colMenu&&!e.target.closest('.col-picker-wrap'))colMenu=false;if(zoomMenu&&!e.target.closest('.zoom-wrap'))zoomMenu=false;}} on:keydown={e=>{if(e.key==='Escape'&&(settingsOpen||colorMenu||colMenu||zoomMenu)){settingsOpen=false;colorMenu=false;colMenu=false;zoomMenu=false;e.stopPropagation();}}} on:blur={()=>{settingsOpen=false;colorMenu=false;colMenu=false;zoomMenu=false;}}/>
<section class="pdf-pane" aria-label="Khung PDF">
  <header inert={!!editTarget||overlayBusy}>
    <strong title={title}>{title||'PDF'}</strong>
    <div class="pdf-tools">
      <button class="rotate-btn" disabled={!pdf||overlayBusy} title="Xoay PDF theo chiều kim đồng hồ 90°" aria-label="Xoay PDF theo chiều kim đồng hồ 90°" on:click={rotate}>
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M13 8a5 5 0 1 1-1.35-3.42"/>
          <path d="M13 2.5V5.6H9.9"/>
        </svg>
        <span>Xoay PDF</span>
      </button>
      <div class="zoom-wrap">
        <div class="zoom-combo">
          <input class="zoom-input" type="text" inputmode="decimal" aria-label="Zoom PDF"
            bind:value={zoomDraft}
            on:focus={e=>{zoomEditing=true;zoomDraft=String(Math.round(displayZoom*100));const el=e.currentTarget;tick().then(()=>el.select());}}
            on:blur={commitZoom}
            on:keydown={zoomInputKey}/>
          <button type="button" class="zoom-arrow" title="Chọn mức thu phóng PDF" aria-label="Chọn mức thu phóng PDF" aria-expanded={zoomMenu} aria-haspopup="listbox" on:click={toggleZoomMenu}>▾</button>
        </div>
        {#if zoomMenu}
          <div class="zoom-menu" class:align-right={zoomMenuRight} role="listbox" aria-label="Mức thu phóng PDF có sẵn">
            {#each zoomPresets as pct}
              <button type="button" role="option" aria-selected={Math.round(displayZoom*100)===pct} on:click={()=>setZoomChoice(pct/100)}>{pct}%</button>
            {/each}
          </div>
        {/if}
      </div>
    </div>
  </header>
  <div class="overlay-bar" aria-label="Cấu hình chữ nổi PDF" inert={!!editTarget||overlayBusy}>
    <div class="bar-group" role="group" aria-label="Nguồn chữ nổi">
      <button type="button" class="overlay-toggle-btn" aria-pressed={overlayOn} disabled={overlayBusy||!canOverlay} title={canOverlay?'Hiện/ẩn chữ Excel trên ảnh PDF':'Mở cả Excel và PDF để bật chữ nổi'} on:click={ontoggleoverlay}>
        <span class="toggle-dot" aria-hidden="true"></span><span>Chữ nổi</span>
      </button>
      <div class="col-picker-wrap">
        <button type="button" class="col-trigger" class:pressed={colMenu} aria-label="Cột chữ nổi" aria-expanded={colMenu} aria-haspopup="dialog"
          title={overlaySettings.column===-2&&pickedCols.length?'Các cột đã chọn: '+pickedCols.map(letters).join(', '):'Chọn vùng cột Excel cần dò'}
          on:click={toggleColMenu}>
          <span>Cột: <b>{columnLabel(overlaySettings)}</b></span>
          <span class="caret" aria-hidden="true">{colMenu?'▴':'▾'}</span>
        </button>
        {#if colMenu}
          <div class="col-menu" class:align-right={colMenuRight} role="dialog" aria-label="Chọn cột chữ nổi">
            <button type="button" class="col-opt" aria-pressed={overlaySettings.column===-1}
              on:click={()=>{onoverlaychange({column:-1});colMenu=false;}}>
              <span>Cả hàng A:H</span>
              <span>{overlaySettings.column===-1?'✓':''}</span>
            </button>
            <hr/>
            <div class="col-multi-head">
              <button type="button" class="col-opt" aria-pressed={overlaySettings.column===-2}
                on:click={()=>{onoverlaychange({column:-2,columns:pickedCols.length?pickedCols:(overlaySettings.column>0?[overlaySettings.column]:[])});}}>
                <span>Chọn nhiều cột</span>
                <span>{overlaySettings.column===-2?'✓':''}</span>
              </button>
              {#if overlaySettings.column===-2&&pickedCols.length}
                <button type="button" class="col-clear" on:click={()=>onoverlaychange({column:-2,columns:[]})}>Bỏ chọn</button>
              {/if}
            </div>
            <div class="col-grid" role="group" aria-label="Danh sách cột">
              {#each columns as c}
                {@const checked=overlaySettings.column===-2&&pickedSet.has(c)}
                <label class="col-check" class:active={checked} title={'Cột '+letters(c)+(c===8?' · Mã kèm theo':c===4?' · Trích yếu':'')}>
                  <input type="checkbox" {checked} on:change={()=>togglePickedCol(c)}/>
                  <span>{letters(c)}</span>
                </label>
              {/each}
            </div>
          </div>
        {/if}
      </div>
      <label title="Hàng Excel tương ứng với trang 1 PDF"><span>Từ hàng</span><input class="row-input" aria-label="Hàng Excel ứng với trang 1" type="number" min="-100000" max="100000" value={overlaySettings.firstRow} on:change={e=>onoverlaychange({firstRow:e.currentTarget.value})}/></label>
    </div>
    <div class="bar-group" role="group" aria-label="Hiển thị chữ nổi">
      <div class="color-picker-wrap">
        <button type="button" class="color-tool" class:pressed={colorMenu} title="Màu chữ nổi" aria-label="Màu chữ nổi" aria-expanded={colorMenu} aria-haspopup="dialog" on:click={toggleColorMenu}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
            <path d="M4.8 10.5L8 2.3L11.2 10.5M5.9 7.8H10.1" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
            <rect x="2" y="12.5" width="12" height="2.5" rx="0.5" fill={overlaySettings.color}/>
          </svg>
        </button>
        {#if colorMenu}
          <ColorMenu activeColor={overlaySettings.color} alignRight={colorMenuRight} ariaLabel="Chọn màu chữ nổi" resetLabel="Màu mặc định (Đỏ)" resetColor={defaultOverlay.color} onpick={pickOverlayColor}/>
        {/if}
      </div>
      <button type="button" class="background-toggle" aria-pressed={overlaySettings.backgroundEnabled} title="Bật/tắt nền trắng phía sau chữ" on:click={()=>onoverlaychange({backgroundEnabled:!overlaySettings.backgroundEnabled})}>Nền chữ</button>
      <div class="opacity-pop-wrap">
        <button type="button" class:pressed={settingsOpen} aria-expanded={settingsOpen} aria-haspopup="dialog" on:click={toggleSettings}>Độ mờ {settingsOpen?'▴':'▾'}</button>
        {#if settingsOpen}<div class="overlay-settings" class:align-right={settingsRight} role="dialog" aria-label="Thiết lập độ mờ và hiển thị chữ nổi" inert={!!editTarget||overlayBusy}>
          {#each [['size','Cỡ chữ',12,90,'px'],['imageOpacity','Độ rõ ảnh',0,100,'%'],['textOpacity','Độ rõ chữ',10,100,'%'],['x','Ngang mặc định',0,85,'%'],['y','Dọc mặc định',0,80,'%']] as [key,label,min,max,unit]}
            <label class="pop-slider"><span>{label}</span><input aria-label={label} type="range" {min} {max} value={overlaySettings[key]} on:input={e=>onoverlaychange({[key]:Number(e.currentTarget.value)})}/><output>{overlaySettings[key]}{unit}</output></label>
          {/each}
          <label class="pop-slider"><span>Độ trắng nền</span><input aria-label="Độ trắng nền chữ" type="range" min="0" max="100" value={overlaySettings.backgroundOpacity} disabled={!overlaySettings.backgroundEnabled} on:input={e=>onoverlaychange({backgroundOpacity:Number(e.currentTarget.value)})}/><output>{overlaySettings.backgroundOpacity}%</output></label>
          <div class="pop-actions">
            <label class="check"><input type="checkbox" checked={overlaySettings.pageStep} on:change={e=>onoverlaychange({pageStep:e.currentTarget.checked})}/> Cuộn từng trang</label>
            <label class="check"><input type="checkbox" checked={overlaySettings.labels} on:change={e=>onoverlaychange({labels:e.currentTarget.checked})}/> Hiện địa chỉ ô</label>
            <button type="button" class="pop-reset" on:click={()=>onoverlaychange({...defaultOverlay})}>Đặt lại</button>
          </div>
        </div>{/if}
      </div>
    </div>
    <div class="bar-group" role="group" aria-label="Vị trí chữ nổi">
      <select aria-label="Kiểu kéo chữ nổi" title="Chế độ kéo chữ trên trang PDF" value={overlaySettings.dragMode} on:change={e=>onoverlaychange({dragMode:e.currentTarget.value})}><option value="cell">Kéo: Từng ô</option><option value="row">Kéo: Cả hàng</option><option value="off">Khóa vị trí</option></select>
      <button type="button" aria-haspopup="dialog" title="Lưu nhiều bộ vị trí chữ nổi và chọn dùng lại" on:click={onpresets}>Vị trí đã lưu</button>
      <button type="button" class="reset-pos-btn" title="Đặt lại tọa độ chữ nổi về vị trí mặc định" on:click={()=>onoverlaychange({positions:{}})}>
        <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M3 8a5 5 0 1 0 1.4-3.45"/><path d="M3 2.5V5.6H6.1"/>
        </svg>
        <span>Đặt lại</span>
      </button>
    </div>
  </div>
  {#if overlayOn}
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
            use:paint={{doc:pdf,n:p.n,width:p.width,height:p.height,rotation}}></div>
          {#if overlayOn&&overlaySnapshot&&overlaySettings.anchor==='page'}
            <div class="page-layer" style:left={(layout.width-p.width)/2+'px'} style:top={p.y+'px'} style:width={p.width+'px'} style:height={p.height+'px'}>
              <PageOverlay cells={overlayCells(overlaySnapshot,{page:p.n,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={p.n} blocked={overlayBusy} {editTarget} {draft} {saving} error={editError} onmove={onmoveoverlay} onedit={onoverlayedit} {ondraft} {onapply} {oncancel}/>
            </div>
          {/if}
        {/each}
      </div>
    {:else}
      <div class="empty"><b>PDF</b><p>Mở bản scan để đối chiếu</p><small>Chọn “Mở PDF” trên thanh công cụ</small></div>
    {/if}
  </div>
  {#if overlayOn&&overlaySnapshot&&pdf&&overlaySettings.anchor==='screen'}
    <div class="screen-layer">
      <PageOverlay cells={overlayCells(overlaySnapshot,{page:editTarget?.page||currentPage,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={editTarget?.page||currentPage} blocked={overlayBusy} {editTarget} {draft} {saving} error={editError} onmove={onmoveoverlay} onedit={onoverlayedit} {ondraft} {onapply} {oncancel}/>
    </div>
  {/if}
  {#if loading||issue}<aside role="status">{issue||'Đang mở PDF…'}</aside>{/if}
  </div>
  <footer class="pdf-foot" aria-label="Phân trang PDF" inert={!!editTarget||overlayBusy}>
    <button aria-label="Trang PDF trước" title={'Trang trước ('+pageKeys.pdfPrev.replace('Mod','Ctrl')+')'} disabled={!pdf||currentPage<=1} on:click={()=>goPage(currentPage-1)}>‹</button>
    <input aria-label="Đi đến trang PDF" type="text" inputmode="numeric" bind:value={pageInput}
      on:focus={()=>pageTyping=true} on:blur={()=>{if(pageTyping){goPage(pageInput);pageTyping=false}}}
      on:keydown={e=>{if(e.key==='Enter'){goPage(pageInput);e.currentTarget.blur()}}} disabled={!pdf}/>
    <span>/ {pdf?.numPages||0}</span>
    <button aria-label="Trang PDF sau" title={'Trang sau ('+pageKeys.pdfNext.replace('Mod','Ctrl')+')'} disabled={!pdf||currentPage>=pdf.numPages} on:click={()=>goPage(currentPage+1)}>›</button>
  </footer>
</section>
<style>
.pdf-pane{display:flex;flex-direction:column;height:100%;min-width:0;position:relative;background:#eef1f3}
header{position:relative;z-index:7;display:flex;gap:7px;align-items:center;padding:6px 8px;background:#f7f9fa;border-bottom:1px solid #cfd8dd;min-height:36px;box-sizing:border-box}
strong{font-weight:650;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#225b83;flex:1;min-width:0}
.pdf-tools{margin-left:auto;display:flex;align-items:center;gap:6px;flex:none}
.rotate-btn{display:inline-flex;align-items:center;gap:4px}
.zoom-wrap{position:relative;flex:none;display:inline-flex;align-items:center}
.zoom-combo{display:inline-flex;align-items:center;height:27px;background:white;border:1px solid #cbd5de;border-radius:4px;overflow:hidden}
.zoom-combo:focus-within{outline:2px solid #2177a6;outline-offset:-1px}
header input.zoom-input{width:46px;height:25px;border:0;border-radius:0;padding:0 3px 0 5px;text-align:right;font-size:12px;font-variant-numeric:tabular-nums;background:transparent;outline:none}
header button.zoom-arrow{width:18px;min-width:18px;height:25px;padding:0;border:0;border-left:1px solid #e1e8ed;border-radius:0;font-size:10px}
.zoom-menu{position:absolute;top:calc(100% + 4px);left:0;z-index:26;display:grid;min-width:82px;padding:4px;background:white;border:1px solid #bbcbd8;border-radius:6px;box-shadow:0 8px 24px #1c283e26}
.zoom-menu.align-right{left:auto;right:0}
.zoom-menu button{height:25px;border:0;text-align:right;font-size:12px;padding:2px 8px;font-variant-numeric:tabular-nums}
.zoom-menu button[aria-selected="true"]{background:#e6f0f7;font-weight:600}
.pdf-foot{display:flex;gap:6px;align-items:center;justify-content:flex-start;padding:3px 8px;background:#f7f9fa;border-top:1px solid #cfd8dd;min-height:34px;box-sizing:border-box;flex:none;font-size:13px;color:inherit}
.pdf-foot input{width:4em;text-align:center}.pdf-foot span{white-space:nowrap;font-variant-numeric:tabular-nums}
.pdf-stage{position:relative;flex:1;min-height:0;display:flex;flex-direction:column;overflow:hidden;background:#eef1f3}.pdf-stage.overlay-active{background:#fff}
.viewport{overflow-anchor:none;overflow:auto;flex:1;min-height:0;position:relative;overscroll-behavior:contain;scrollbar-gutter:stable}
.surface{position:relative;margin:0 auto}.paper{position:absolute;background:white;box-shadow:0 1px 4px #41546735;overflow:hidden}
.empty{display:grid;place-content:center;justify-items:center;text-align:center;height:100%;color:#536979}.empty b{font-size:20px;letter-spacing:.06em;color:#325b75}.empty p{font-size:16px;margin:.8em 0 .4em}
aside{position:absolute;bottom:8px;left:8px;z-index:4;padding:5px 10px;background:#fff8da;border:1px solid #dfce9c;border-radius:4px}
.overlay-bar{position:relative;z-index:6;display:flex;align-items:center;flex-wrap:wrap;gap:5px;padding:4px 7px;background:#f8fafc;border-bottom:1px solid #dce3ea;flex:none}
.bar-group{display:inline-flex;align-items:center;flex-wrap:wrap;gap:4px;padding:2px 4px;background:#f2f6f9;border:1px solid #dde5ec;border-radius:5px}
.bar-group label{display:flex;align-items:center;gap:4px;font-size:12px;color:#425666}
.overlay-bar button,.overlay-bar select,.overlay-bar input.row-input{height:26px;box-sizing:border-box;font-size:12px}
.overlay-bar button{padding:0 8px}
.overlay-bar select{max-width:136px;padding:0 4px}
.overlay-bar input.row-input{width:48px;text-align:center;padding:0 4px}
.overlay-toggle-btn{display:inline-flex;align-items:center;gap:5px}
.toggle-dot{width:7px;height:7px;border-radius:50%;background:#96a8b6;flex:none}
.overlay-toggle-btn[aria-pressed="true"] .toggle-dot{background:#248a5b}
.overlay-toggle-btn[aria-pressed="true"],.background-toggle[aria-pressed="true"],.opacity-pop-wrap button.pressed,.color-tool.pressed,.col-trigger.pressed{background:#e2f0e8;border-color:#9dbdad;color:#235d49;font-weight:600}
.color-picker-wrap,.col-picker-wrap{position:relative;display:inline-flex;align-items:center}
.col-trigger{display:inline-flex;align-items:center;gap:4px}
.col-trigger b{font-weight:600;color:#213444}
.col-trigger .caret{font-size:10px;opacity:.75}
.col-menu{position:absolute;top:calc(100% + 5px);left:0;z-index:26;display:grid;gap:6px;width:228px;padding:7px;background:#fff;border:1px solid #bbcbd8;border-radius:7px;box-shadow:0 8px 24px #1c283e26}
.col-menu.align-right{left:auto;right:0}
.col-menu hr{margin:0}
.col-menu button.col-opt{display:flex;align-items:center;justify-content:space-between;width:100%;height:26px;padding:0 8px;border:0;border-radius:4px;text-align:left;font-size:12px}
.col-menu button.col-opt[aria-pressed="true"]{background:#e2f0e8;color:#235d49;font-weight:600}
.col-multi-head{display:flex;align-items:center;gap:4px}
.col-multi-head .col-opt{flex:1}
.col-menu button.col-clear{height:24px;padding:0 6px;border:0;font-size:11px;color:#52667a}
.col-grid{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:4px;max-height:190px;overflow:auto;padding-top:2px}
.col-menu label.col-check{display:flex;align-items:center;gap:4px;height:25px;padding:0 6px;border:1px solid #d5dfe6;border-radius:4px;background:#fff;cursor:pointer;font-size:12px;color:#213444;user-select:none}
.col-menu label.col-check:hover{background:#edf5fa;border-color:#8facbf}
.col-menu label.col-check.active{background:#e2f0e8;border-color:#9dbdad;color:#235d49;font-weight:600}
.col-menu label.col-check input{width:auto;margin:0;accent-color:#235d49;cursor:pointer}
.overlay-bar .color-tool{width:27px;padding:0;display:inline-flex;align-items:center;justify-content:center}
.reset-pos-btn{display:inline-flex;align-items:center;gap:4px}
.opacity-pop-wrap{position:relative;display:inline-flex;align-items:center}
.overlay-settings{position:absolute;top:calc(100% + 5px);left:0;z-index:25;display:grid;gap:8px;width:min(300px,86vw);padding:10px 12px;background:#fff;border:1px solid #bbcbd8;border-radius:7px;box-shadow:0 8px 24px #1c283e26}
.overlay-settings.align-right{left:auto;right:0}
.overlay-settings label.pop-slider{display:grid;grid-template-columns:96px 1fr 40px;align-items:center;gap:8px;font-size:12px}
.overlay-settings input[type=range]{width:100%;accent-color:#467b65;padding:0;border:0;background:transparent}
.overlay-settings output{text-align:right;color:#466052;font-variant-numeric:tabular-nums}
.pop-actions{display:flex;align-items:center;flex-wrap:wrap;gap:8px 12px;padding-top:6px;border-top:1px solid #e6edf2}
.overlay-settings .check{display:flex;align-items:center;gap:4px;font-size:12px}
.overlay-settings .check input{width:auto;margin:0}
.pop-reset{margin-left:auto}
.overlay-status{display:flex;gap:8px;flex-wrap:wrap;background:#edf5f0;color:#385b48;padding:4px 9px;font-size:11px;line-height:1.35}.overlay-status strong{max-width:100%;color:inherit}.overlay-status.warn{background:#fff3df;color:#85561c}
.page-layer{position:absolute;pointer-events:none;z-index:2;overflow:hidden}
.viewport.editing{overflow:hidden}.screen-layer{position:absolute;inset:0 14px 0 0;pointer-events:none;z-index:3;overflow:hidden}
</style>

