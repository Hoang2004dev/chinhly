<script>
  import {tick, onDestroy} from 'svelte';
  import {openPdfDocument, renderPdfCanvas, releasePdfCanvas} from './pdf/pdf-document.js';
  import {RenderCache,pageKey} from './pdf-cache.js';
  import {turboSettings,turboPlan} from './pdf-turbo.js';
  import {layoutPages, pageAt, visiblePageRange, wheelAmount, capturePageAnchor, restorePageAnchor, normalizePagePosition, pageStopTop, pdfSurfaceHeight, nextRotation} from './pdf-view.js';
  import {defaultOverlay,overlayCells} from './text-overlay.js';
  import PageOverlay from './PageOverlay.svelte';
  import OverlayEditor from './pdf/OverlayEditor.svelte';
  import ColorMenu from './ColorMenu.svelte';
  import ZoomCombo from './ui/ZoomCombo.svelte';
  import ColumnPicker from './pdf/ColumnPicker.svelte';
  import PdfFileTabs from './pdf/PdfFileTabs.svelte';
  import FocusMask from './pdf/FocusMask.svelte';
  import {focusPageRect, focusViewportRect, revealFocusInterval, focusShortcut} from './pdf/focus-boxes.js';
  import {formatFocusProgress, formatFocusProgressTitle} from './pdf/focus-progress.js';
  import { shouldAlignRight } from './ui/popover.js';
  import { defaultKeys } from './keys.js';
  export let scrollStep=160, paneActive=true;
  export let toolsCollapsed = false, ontoggletools = () => {};
  export let pageKeys=defaultKeys;
  export let pdfDark=false, ontoggledark=()=>{};
  export let pdfFast=true;
  export let pdfPagePosition=null, onpositionchange=()=>true, onpagedirection=()=>{};
  export let onmessage=()=>{};
  export let overlayOn=false, canOverlay=false, ontoggleoverlay=()=>{}, overlaySettings={...defaultOverlay}, overlay={}, overlayMaxCol=1;
  export let onpage=()=>{}, onoverlaychange=()=>{}, onoverlayedit=()=>{};
  export let onpresets=()=>{};
  export let continuousPdf=false, sheetPairAvailable=false;
  export let ontogglecontinuous=()=>{}, onpairpdf=()=>{}, onturnpage=delta=>stepPage(delta);
  export let focusBoxes=[], onfocussettings=()=>{};
  export let focusProgress=null, canJumpFocusProgress=false, canMarkFocusProgress=false;
  export let onfocuschange=()=>{}, onjumpprogress=()=>{}, onmarkprogress=()=>{};
  let focusOn=false, focusIndex=0, focusDigits='', focusTimer;
  $: if(focusIndex>=focusBoxes.length)focusIndex=Math.max(0,focusBoxes.length-1);
  $: activeFocus=focusOn?focusBoxes[focusIndex]:null;
  $: onfocuschange(!!activeFocus);
  $: focusPage=activeFocus&&layout.pages[currentPage-1];
  $: focusRect=focusPage?focusViewportRect(focusPageRect(activeFocus,focusPage,layout.width,rotation),left,top,viewWidth,viewHeight):null;

  export let overlaySnapshot=null, overlayBusy=false, editTarget=null, saving=false, editError='';
  export let onmoveoverlay=()=>{}, onapply=()=>{}, oncancel=()=>{};
  let stage, overlayEditor, editorAnchor={x:8,y:8};
  function beginOverlayEdit(target, source){
    if(!onoverlayedit(target))return;
    const bounds=stage.getBoundingClientRect();
    const text=source.getBoundingClientRect();
    editorAnchor={x:text.left-bounds.left,y:text.top-bounds.top};
  }
  export function getOverlayDraft(){return overlayEditor?.getValue();}
  export let folderName='', folderEntries=[], activeFolderEntryId='', loadingEntryId='';
  export let onopenfolder=()=>{}, onselectentry=()=>{}, onrefreshfolder=()=>{}, onstepfile=()=>{};
  let fileTabs;
  export function findPdfFile(){return fileTabs?.openFinder?.();}
  let settingsOpen=false, settingsRight=false, colorMenu=false, colorMenuRight=false, colMenu=false, zoomMenu=false, wheelTime=-Infinity, resizeSerial=0;
  let positionOpen=false, positionButton;
  $: if(toolsCollapsed){
    settingsOpen=false;
    colorMenu=false;
    positionOpen=false;
    zoomMenu=false;
    colMenu=false;
  }
  const zoomPresets=[25,50,75,100,125,150,200,300];
  function toggleSettings(e){
    if(settingsOpen){settingsOpen=false;return;}
    zoomMenu=false;colorMenu=false;colMenu=false;
    settingsRight=shouldAlignRight(e.currentTarget.closest('.opacity-pop-wrap'),'.pdf-pane',300);
    settingsOpen=true;
  }
  function toggleColorMenu(e){
    if(colorMenu){colorMenu=false;return;}
    settingsOpen=false;zoomMenu=false;colMenu=false;
    colorMenuRight=shouldAlignRight(e.currentTarget.closest('.color-picker-wrap'),'.pdf-pane',216);
    colorMenu=true;
  }
  function pickOverlayColor(hex){colorMenu=false;onoverlaychange({color:hex});}
  function resizeOverlayWidth(column,width,fromPointer=false){
    const saved=onoverlaychange({widths:{...overlaySettings.widths,[column]:width}});
    if(fromPointer)focusViewer();
    onmessage(saved===false?'Đã chỉnh chiều rộng ô chữ nổi cho phiên này. Chưa lưu được trên máy.':'Đã lưu chiều rộng ô chữ nổi theo cột.');
  }
  function currentScale(){
    if(zoom!=='fit')return zoom;
    if(!pdf)return 1;
    const m=measured.get(currentPage)||first, p=layout.pages[currentPage-1];
    return p?p.width/(rotation%180===0?m.width:m.height)*72/96:1;
  }
  $: onpage({page:currentPage,total:pdf?.numPages||0});

  let host, viewWidth=600, viewHeight=600, top=0, left=0;
  let pdf=null, docTask=null, title='', first={width:595,height:842}, measured=new Map();
  let rotation=0, zoom='fit', loading=false, installing=false, issue='', pageInput='', pageTyping=false;
  let serial=0, sizeFrame=0, direction=1, lastTop=0, lastPlan='', lastPlanInput=null;
  let dpr=window.devicePixelRatio||1;
  const deviceMemory=navigator.deviceMemory;
  $: baseSpeed=turboSettings(deviceMemory,pdfFast);
  $: activeSpeed=continuousPdf?{...baseSpeed,ahead:baseSpeed.continuousAhead,behind:baseSpeed.continuousBehind}:baseSpeed;
  let renderedSinceCleanup=0;
  const cache=new RenderCache(renderPage,{limit:96*1024*1024,workers:2,maxEntries:12,dispose:releasePdfCanvas,onIdle:async()=>{
    const doc=pdf;
    if(!doc||(paneActive&&renderedSinceCleanup<(baseSpeed?.idleCleanupPages||24)))return;
    renderedSinceCleanup=0;
    await doc.cleanup();
  }});
  $: cache.configure({limit:baseSpeed.cacheBytes,workers:baseSpeed.workers,maxEntries:baseSpeed.maxPages});
  const pendingSizes=new Map();
  $: layout=layoutPages(pdf?.numPages||0, measured, first, viewWidth||600, zoom, rotation);
  $: pageProbe=overlayOn?12:Math.min(24,viewHeight/3);
  $: surfaceHeight=pdfSurfaceHeight(layout,viewHeight,pdfPagePosition,pageProbe);
  $: currentPage=pageNumberAt(layout.pages,top,pageProbe);
  $: displayZoom=(()=>{
    if(zoom!=='fit')return zoom;
    if(!pdf)return 1;
    const m=measured.get(currentPage)||first, p=layout.pages[currentPage-1];
    return p?p.width/(rotation%180===0?m.width:m.height)*72/96:1;
  })();
  $: if (!pageTyping) pageInput=currentPage?String(currentPage):'';
  $: if (!paneActive||overlayBusy||editTarget) positionOpen=false;
  $: [firstVisible,lastVisible]=visiblePageRange(layout.pages,top,top+viewHeight);
  $: visible=layout.pages.slice(firstVisible,lastVisible+1);
  function pageNumberAt(pages,y,probe){return pages.length?pageAt(pages,y+probe)+1:0;}
  $: if(paneActive)planPages(pdf,layout.pages,firstVisible,lastVisible,rotation,direction,dpr,activeSpeed,installing);
  else {lastPlan='';lastPlanInput=null;cache.clear();}
  function planPages(doc,pages,start,end,angle,dir,dpr,settings,installing){
    if(installing||!doc||!pages.length)return;
    const previous=lastPlanInput;
    if(previous?.doc===doc&&previous.pages===pages&&previous.start===start&&previous.end===end&&previous.angle===angle&&previous.dir===dir&&previous.dpr===dpr&&previous.settings===settings)return;
    lastPlanInput={doc,pages,start,end,angle,dir,dpr,settings};
    const {items,pinned}=turboPlan(pages,start,end,dir,angle,settings,dpr);
    const fast=settings.fast===true;
    const plan=items.map(({key,page,urgent})=>({key,urgent,args:{doc,...page,rotation:angle,dpr,fast}}));
    const signature=plan.map(x=>x.key+(x.urgent?'!':'')).join('|')+';'+pinned.join('|');
    if(signature===lastPlan)return;
    lastPlan=signature;cache.plan(plan,pinned);
  }
  function onScroll(){const next=host.scrollTop;if(next!==lastTop)direction=next>lastTop?1:-1;lastTop=next;top=next;left=host.scrollLeft;dpr=window.devicePixelRatio||1;}


  export async function load(file,{startAtEnd=false,beforeActivate,carryView=false}={}) {
    const token=++serial;
    loading=true; issue='';
    let next;
    try {
      next=await openPdfDocument(file,{
        speed:baseSpeed,
        isCurrent:()=>token===serial,
        onRangeError:(error,task)=>{
          if(docTask===task){issue='Không đọc được PDF: '+String(error);onmessage(issue);}
        }
      });
      const start=startAtEnd?next.doc.numPages:1;
      const sizes=new Map([[1,next.first]]);
      if(start>1){
        const page=await next.doc.getPage(start);
        const {width,height}=page.getViewport({scale:1});
        sizes.set(start,{width,height});
      }
      if(token!==serial)throw new Error('Lượt mở PDF đã thay đổi.');
      if(beforeActivate)await beforeActivate();
      if(token!==serial)throw new Error('Lượt mở PDF đã thay đổi.');
      installing=true;
      const previous=docTask;cache.clear();renderedSinceCleanup=0;lastPlan='';lastPlanInput=null;cancelAnimationFrame(sizeFrame);sizeFrame=0;pendingSizes.clear();
      first=next.first;measured=sizes;
      title=file.name;pdf=next.doc;docTask=next.task;
      if(!carryView){rotation=0;zoom='fit';}
      top=0;left=0;lastTop=0;direction=startAtEnd?-1:1;
      await tick();host.scrollTop=0;host.scrollLeft=0;
      if(carryView||startAtEnd)goPage(start);
      else if(activeFocus)goPage(1,null);
      installing=false;
      onmessage('Đã mở '+file.name+' · '+next.doc.numPages+' trang');
      if(previous)void previous.destroy().catch(()=>{});
    } finally {
      if(next&&docTask!==next.task)await next.task.destroy().catch(()=>{});
      if(token===serial){loading=false;installing=false;}
    }
  }

  function noteSize(doc,n,size){
    if(pdf!==doc||measured.has(n)||pendingSizes.has(n))return;
    // Only sizes that differ from the default affect the layout.
    if(size.width===first.width&&size.height===first.height)return;
    pendingSizes.set(n,size);
    if(sizeFrame)return;
    sizeFrame=requestAnimationFrame(async()=>{
      sizeFrame=0;
      if(pdf!==doc||!host){pendingSizes.clear();return}
      const anchor=capturePageAnchor(layout.pages,host.scrollTop,pageProbe);
      measured=new Map([...measured,...pendingSizes]);pendingSizes.clear();
      await tick();
      if(pdf!==doc||!host)return;
      const next=restorePageAnchor(layout.pages,anchor,pageProbe);
      if(next!==null){host.scrollTop=next;onScroll();}
    });
  }

  async function renderPage(a,signal){
    const page=await a.doc.getPage(a.n);
    try{
      const raw=page.getViewport({scale:1});
      noteSize(a.doc,a.n,{width:raw.width,height:raw.height});
      const canvas=await renderPdfCanvas(page,Math.max(1,Math.round(a.width)),a.rotation,signal,a.dpr,a.fast);
      if(signal.aborted){releasePdfCanvas(canvas);signal.throwIfAborted();}
      if(pdf===a.doc)renderedSinceCleanup++;
      return canvas;
    }finally{page.cleanup();}
  }
  function paint(node,args){
    let version=0,prevKey='',lastDoc=null,lastPage=0,lastRotation=0,lastActive=false,shownRelease=null;
    function detach(){node.replaceChildren();shownRelease?.();shownRelease=null;}
    async function apply(a){
      const key=pageKey(a,a.rotation,a.dpr,a.fast);
      if(lastDoc===a.doc&&prevKey===key&&lastActive===a.active)return;
      const id=++version;
      const keepShown=lastDoc===a.doc&&lastPage===a.n&&lastRotation===a.rotation&&lastActive&&a.active;
      if(!keepShown)detach();
      prevKey=key;lastDoc=a.doc;lastPage=a.n;lastRotation=a.rotation;lastActive=a.active;
      if(!a.doc||!a.active)return;
      // Keep mounted canvases alive through plan changes, zoom and scroll.
      const hold=cache.hold(key);
      try{
        const canvas=cache.get(key)||await cache.request(key,a,0);
        if(id!==version){hold();return;}
        node.replaceChildren(canvas);
        shownRelease?.();
        shownRelease=hold;
      }catch(e){
        hold();
        if(id===version&&e?.name!=='RenderingCancelledException'&&e?.name!=='AbortError'){
          detach();
          node.textContent='Trang '+a.n+' · '+String(e?.message||e);
        }
      }
    }
    apply(args);return {update:apply,destroy(){version++;detach();}};
  }
  function resize(node){
    const ro=new ResizeObserver(async()=>{
      dpr=window.devicePixelRatio||1;
      const w=node.clientWidth,h=node.clientHeight;
      if(w<=0||h<=0||(w===viewWidth&&h===viewHeight))return;
      const token=++resizeSerial,doc=pdf;
      const anchor=capturePageAnchor(layout.pages,node.scrollTop,pageProbe);
      viewWidth=w;viewHeight=h;
      if(anchor){await tick();if(token!==resizeSerial||pdf!==doc)return;
        const next=restorePageAnchor(layout.pages,anchor,pageProbe);
        if(next!==null){node.scrollTop=next;onScroll();}}
    });ro.observe(node);return {destroy:()=>{resizeSerial++;ro.disconnect()}};
  }
  export function scrollByPx(delta){host?.scrollBy({top:delta})}
  export function focusViewer(){host?.focus({preventScroll:true});}
  export function currentNumber(){return pageNumberAt(layout.pages,host?.scrollTop??top,pageProbe);}
  export function getSnapshot(){
    return {title,loaded:!!pdf,page:currentNumber(),total:pdf?.numPages||0,rotation,zoom,displayPercent:Math.round(displayZoom*100),fast:pdfFast};
  }
  export function goPage(value,position=pdfPagePosition){
    if(!pdf)return;
    const n=Math.min(pdf.numPages,Math.max(1,Math.trunc(Number(value)||1)));
    const page=layout.pages[n-1];
    host.scrollTop=pageStopTop(page,position,pageProbe);
    if(activeFocus&&page)revealFocusBox(activeFocus,page);
    onScroll();
  }
  export function stepPage(delta){
    const current=currentNumber(), next=current+delta;
    if(!pdf||next<1||next>pdf.numPages)return;
    goPage(next);
    if(next!==current&&currentNumber()===next)onpagedirection(next<current?'up':'down');
  }
  function revealFocusBox(box,page){
    if(!host||!page)return;
    const rect=focusPageRect(box,page,layout.width,rotation);
    host.scrollLeft=revealFocusInterval(host.scrollLeft,host.clientWidth,rect.x,rect.width);
    host.scrollTop=revealFocusInterval(host.scrollTop,host.clientHeight,rect.y,rect.height);
    onScroll();
  }
  function clearFocusShortcut(){
    clearTimeout(focusTimer);
    focusDigits='';
  }
  function selectFocusBox(index){
    clearFocusShortcut();
    if(!focusBoxes[index])return;
    focusIndex=index;
    revealFocusBox(focusBoxes[index],layout.pages[currentNumber()-1]);
    focusViewer();
  }
  function toggleFocusBoxes(){
    if(!focusBoxes.length){onfocussettings();return;}
    clearFocusShortcut();
    focusOn=!focusOn;
    if(focusOn)selectFocusBox(focusIndex);
    else focusViewer();
  }
  export function restoreFocusView(){
    if(activeFocus)revealFocusBox(activeFocus,layout.pages[currentNumber()-1]);
    focusViewer();
  }
  export function handleFocusShortcut(code,repeat){
    if(!focusOn||!pdf)return false;
    if(focusDigits&&document.activeElement!==host)clearFocusShortcut();
    const next=focusShortcut(focusDigits,code,focusBoxes.length);
    if(!next){clearFocusShortcut();return false;}
    if(repeat)return true;
    clearFocusShortcut();
    focusDigits=next.pending;
    if(next.number)selectFocusBox(next.number-1);
    else{
      focusViewer();
      focusTimer=setTimeout(()=>{
        const index=Number(focusDigits)-1;
        clearFocusShortcut();
        if(focusOn&&paneActive&&document.activeElement===host)selectFocusBox(index);
      },650);
    }
    return true;
  }
  function handlePageInput(e){
    if(e.isComposing||e.keyCode===229||!['Enter','Escape'].includes(e.key))return;
    e.preventDefault();
    if(e.key==='Enter'&&/^\d+$/.test(pageInput.trim()))goPage(pageInput);
    focusViewer();
  }
  function cancelPageInput(){
    pageTyping=false;
    const page=currentNumber();
    pageInput=page?String(page):'';
  }
  function togglePositionMenu(){
    positionOpen=!positionOpen;
    if(positionOpen){settingsOpen=false;colorMenu=false;colMenu=false;zoomMenu=false;}
  }
  function savePagePosition(reset=false){
    const anchor=capturePageAnchor(layout.pages,host.scrollTop,pageProbe);
    if(!anchor)return;
    const position=reset?null:normalizePagePosition(anchor.fraction);
    const saved=onpositionchange(position);
    positionOpen=false;
    focusViewer();
    const message=reset?'Sẽ dừng ở đầu trang khi chuyển trang PDF.':`Đã đặt vị trí dừng PDF ở ${Math.round(position*100)}% chiều cao trang.`;
    onmessage(saved?message:message+' Chưa lưu được cài đặt cho lần mở sau.');
  }
  async function setView(nextZoom,nextRotation=rotation){
    const anchor=capturePageAnchor(layout.pages,host?.scrollTop||0,pageProbe);
    zoom=nextZoom;rotation=nextRotation;await tick();
    const next=restorePageAnchor(layout.pages,anchor,pageProbe);
    if(next!==null){
      host.scrollTop=next;onScroll();
      if(activeFocus&&anchor)revealFocusBox(activeFocus,layout.pages[anchor.page-1]);
    }
  }
  export function zoomBy(f){
    setView(Math.max(0.1,Math.min(3,Math.round(currentScale()*f*100)/100)));
  }
  export function fitWidth(){return setView('fit')}
  export function rotate(step=90){
    if(!pdf||overlayBusy||editTarget)return;
    const next=nextRotation(rotation,step);
    onmessage(`Xoay PDF: ${next}°`);
    return setView(zoom,next);
  }
  export async function resetView(){await setView('fit',0);goPage(1,null);if(host)host.scrollLeft=0}
  function wheel(node){
    const handle=e=>{
      if(e.target.closest?.('.inline-editor'))return;
      if(editTarget||overlayBusy){e.preventDefault();return;}
      if(e.ctrlKey||e.metaKey){e.preventDefault();zoomBy(e.deltaY<0?1.12:1/1.12);return}
      if(!pdf)return;e.preventDefault();const d=wheelAmount(e,scrollStep);
      if(e.shiftKey||Math.abs(e.deltaX)>Math.abs(e.deltaY)){if(host)host.scrollLeft+=d;}
      else if(overlayOn&&overlaySettings.pageStep){
        const now=performance.now();if(d&&now-wheelTime>130){wheelTime=now;stepPage(Math.sign(d));}
      }else if(host)host.scrollTop+=d;
    };
    node.addEventListener('wheel',handle,{passive:false});return {destroy(){node.removeEventListener('wheel',handle)}};
  }
  onDestroy(()=>{serial++;clearFocusShortcut();cache.clear();cancelAnimationFrame(sizeFrame);pdf=null;docTask?.destroy().catch(()=>{})});
</script>

<svelte:window
  on:pointerdown={e=>{
    if(settingsOpen&&!e.target.closest('.opacity-pop-wrap'))settingsOpen=false;
    if(colorMenu&&!e.target.closest('.color-picker-wrap'))colorMenu=false;
    if(positionOpen&&!e.target.closest('.pdf-position'))positionOpen=false;
  }}
  on:keydown={e=>{
    if(e.key==='Escape'&&(settingsOpen||colorMenu||positionOpen)){
      if(positionOpen)positionButton?.focus({preventScroll:true});
      settingsOpen=false;colorMenu=false;positionOpen=false;e.stopPropagation();
    }
  }}
  on:blur={()=>{settingsOpen=false;colorMenu=false;positionOpen=false;clearFocusShortcut();}}
/>
<section class="pdf-pane" aria-label="Khung PDF">
  <header aria-label="Thanh công cụ PDF" inert={!!editTarget||overlayBusy}>
    <strong title={title}>{title||'PDF'}</strong>
    <button class="tools-toggle" type="button" aria-expanded={!toolsCollapsed}
      title={(toolsCollapsed?'Hiện':'Thu gọn')+' tiện ích PDF (Alt+Shift+P)'}
      aria-label={(toolsCollapsed?'Hiện':'Thu gọn')+' tiện ích PDF'}
      on:click={ontoggletools}>{toolsCollapsed?'Hiện tiện ích':'Thu gọn'}</button>
    {#if !toolsCollapsed}
    <div class="pdf-tools">
      <button class="rotate-btn" disabled={!pdf||overlayBusy} title={'Xoay PDF theo chiều kim đồng hồ 90° (Phím tắt xoay 180°: '+(pageKeys.pdfRotate||defaultKeys.pdfRotate).replace('Mod','Ctrl')+')'} aria-label="Xoay PDF theo chiều kim đồng hồ 90°" on:click={()=>rotate(90)}>
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M13 8a5 5 0 1 1-1.35-3.42"/>
          <path d="M13 2.5V5.6H9.9"/>
        </svg>
        <span>Xoay PDF</span>
      </button>
      <ZoomCombo
        percent={Math.round(displayZoom*100)}
        presets={zoomPresets}
        min={10}
        max={300}
        ariaLabel="Zoom PDF"
        buttonTitle="Chọn mức thu phóng PDF"
        menuAriaLabel="Mức thu phóng PDF có sẵn"
        containerSelector=".pdf-pane"
        bind:open={zoomMenu}
        onopen={()=>{settingsOpen=false;colorMenu=false;colMenu=false;}}
        onchange={pct=>setView(pct/100)}
      />
      <button type="button" class="pdf-dark-toggle" aria-pressed={pdfDark} disabled={!pdf}
        title={pdfDark?'Trở về màu gốc của trang PDF':'Đảo màu trang PDF để đọc trên nền tối'}
        on:click={ontoggledark}>Nền tối</button>
      <div class="pdf-pager" role="group" aria-label="Chuyển trang PDF">
        <button type="button" aria-label="Trang PDF trước" title={'Trang trước ('+pageKeys.pdfPrev.replace('Mod','Ctrl')+')'} disabled={!pdf||(!continuousPdf&&currentPage<=1)} on:click={()=>onturnpage(-1)}>↑</button>
        <input aria-label="Đi đến trang PDF" title="Nhập số trang rồi nhấn Enter" type="text" inputmode="numeric" placeholder="—" bind:value={pageInput}
          on:focus={e=>{pageTyping=true;e.currentTarget.select();}} on:blur={cancelPageInput}
          on:keydown={handlePageInput} disabled={!pdf}/>
        <span title="Tổng số trang">/ {pdf?.numPages||0}</span>
        <button type="button" aria-label="Trang PDF sau" title={'Trang sau ('+pageKeys.pdfNext.replace('Mod','Ctrl')+')'} disabled={!pdf||(!continuousPdf&&currentPage>=pdf.numPages)} on:click={()=>onturnpage(1)}>↓</button>
      </div>
      <div class="pdf-continuous" role="group" aria-label="Chuyển trang theo sheet">
        <button type="button" aria-pressed={continuousPdf} disabled={!continuousPdf&&!sheetPairAvailable}
          title="Chuyển sang PDF của sheet liền kề ở đầu hoặc cuối tệp" on:click={ontogglecontinuous}>Liên tục</button>
        <button type="button" disabled={!sheetPairAvailable} aria-haspopup="dialog"
          title="Chọn PDF tương ứng với sheet đang mở" on:click={onpairpdf}>Ghép PDF</button>
      </div>
      {#if pdf}
        <div class="pdf-file-nav" role="group" aria-label="Chuyển tệp PDF trong cùng thư mục">
          <button type="button" aria-label="Tệp PDF trước" title={'Tệp trước trong cùng thư mục ('+pageKeys.pdfFilePrev.replace('Mod','Ctrl')+')'} on:click={()=>onstepfile(false)}>‹</button>
          <span>Tệp</span>
          <button type="button" aria-label="Tệp PDF sau" title={'Tệp sau trong cùng thư mục ('+pageKeys.pdfFileNext.replace('Mod','Ctrl')+')'} on:click={()=>onstepfile(true)}>›</button>
        </div>
      {/if}
      <div class="pdf-position">
        <button type="button" bind:this={positionButton} class:position-set={pdfPagePosition!==null} aria-expanded={positionOpen} disabled={!pdf}
          title={pdfPagePosition===null?'Dừng ở đầu trang khi chuyển trang PDF':`Dừng tại ${Math.round(pdfPagePosition*100)}% chiều cao trang khi chuyển trang PDF`}
          on:click={togglePositionMenu}>Vị trí dừng ▾</button>
        {#if positionOpen}
          <div class="pdf-position-menu" role="group" aria-label="Vị trí dừng khi chuyển trang PDF">
            <button type="button" on:click={()=>savePagePosition()}>Lưu vị trí hiện tại</button>
            <button type="button" disabled={pdfPagePosition===null} on:click={()=>savePagePosition(true)}>Đặt lại về đầu trang</button>
          </div>
        {/if}
      </div>
      <div class="pdf-focus-controls" role="group" aria-label="Focus Box">
        <button type="button" class="focus-toggle" aria-pressed={!!activeFocus} disabled={!pdf&&focusBoxes.length>0}
          title={activeFocus?'Tắt Focus Box':focusBoxes.length?'Bật Focus Box':'Thiết lập Focus Box'}
          on:click={toggleFocusBoxes}>Focus Box</button>
        {#if activeFocus}
          <select aria-label="Chọn số Focus Box" title="Chọn Focus Box hoặc nhấn phím số trong khung PDF"
            value={focusIndex} on:change={event=>selectFocusBox(Number(event.currentTarget.value))}>
            {#each focusBoxes as _, index}<option value={index}>{index+1}</option>{/each}
          </select>
        {/if}
        <button type="button" class="focus-settings-button" aria-label="Thiết lập Focus Box" title="Thiết lập Focus Box"
          on:click={onfocussettings}>
          <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" aria-hidden="true">
            <path d="M2.5 4h11m-11 4h11m-11 4h11M5 2v4m6 0v4m-4 0v4"/>
          </svg>
        </button>
      </div>
    </div>
    {/if}
  </header>
  {#if !toolsCollapsed}
  <div class="overlay-bar" aria-label="Cấu hình chữ nổi PDF" inert={!!editTarget||overlayBusy}>
    <div class="bar-group" role="group" aria-label="Nguồn chữ nổi">
      <button type="button" class="overlay-toggle-btn" aria-pressed={overlayOn} disabled={overlayBusy||!canOverlay} title={canOverlay?'Hiện/ẩn chữ Excel trên ảnh PDF':'Mở cả Excel và PDF để bật chữ nổi'} on:click={ontoggleoverlay}>
        <span class="toggle-dot" aria-hidden="true"></span><span>Chữ nổi</span>
      </button>
      <ColumnPicker
        column={overlaySettings.column}
        selectedColumns={overlaySettings.columns}
        maxCol={overlayMaxCol}
        bind:open={colMenu}
        onopen={()=>{settingsOpen=false;colorMenu=false;zoomMenu=false;}}
        onchange={onoverlaychange}
      />
      <label title={'Hàng Excel tương ứng với trang 1 PDF (Giảm 1: '+(pageKeys.overlayRowDec||defaultKeys.overlayRowDec).replace('Mod','Ctrl')+' · Tăng 1: '+(pageKeys.overlayRowInc||defaultKeys.overlayRowInc).replace('Mod','Ctrl')+')'}><span>Từ hàng</span><input class="row-input" aria-label="Hàng Excel ứng với trang 1" type="number" min="-100000" max="100000" value={overlaySettings.firstRow} on:change={e=>onoverlaychange({firstRow:e.currentTarget.value})}/></label>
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
      <span class:editing={!!editTarget}>{overlaySettings.dragMode==='off'?'Đã khóa vị trí':'Kéo trực tiếp ô chữ · Tọa độ tự lưu'} · Nhấp đúp để sửa</span>
    </div>
  {/if}
  {#if activeFocus}
    <div class="focus-status" role="status" title={focusProgress?formatFocusProgressTitle(focusProgress):'Chưa có vị trí Excel nào được ghi cho Focus Box'}>
      <span>Vị trí Excel cuối:</span>
      {#if focusProgress}
        <strong>{formatFocusProgress(focusProgress)}</strong>
        {#if canJumpFocusProgress}
          <button type="button" class="focus-progress-btn" disabled={overlayBusy||!!editTarget} on:click={onjumpprogress}>Đến ô</button>
        {/if}
        {#if canMarkFocusProgress}
          <button type="button" class="focus-progress-btn" disabled={overlayBusy||!!editTarget} on:click={onmarkprogress}>Ghi vị trí hiện tại</button>
        {/if}
      {:else}
        <span>Mở Excel và chọn ô để lưu tiến trình</span>
      {/if}
    </div>
  {/if}
  {/if}
  <div class="pdf-stage" class:overlay-active={overlayOn} class:dark-pages={pdfDark&&!!pdf} bind:this={stage} use:wheel>
  <div class="viewport" inert={!!editTarget} bind:this={host} use:resize on:scroll={onScroll} tabindex="0" role="region" aria-label="Trang PDF">
    {#if pdf}
      <div class="surface" style:width={layout.width+'px'} style:height={surfaceHeight+'px'}>
        {#each visible as p (p.n)}
          <div class="paper" aria-label={'Trang '+p.n} style:left={(layout.width-p.width)/2+'px'} style:top={p.y+'px'} style:width={p.width+'px'} style:height={p.height+'px'} style:opacity={overlayOn?overlaySettings.imageOpacity/100:1}
            use:paint={{doc:pdf,n:p.n,width:p.width,height:p.height,rotation,dpr,fast:pdfFast,active:paneActive&&!installing}}></div>
          {#if overlayOn&&overlaySnapshot&&overlaySettings.anchor==='page'}
            <div class="page-layer" style:left={(layout.width-p.width)/2+'px'} style:top={p.y+'px'} style:width={p.width+'px'} style:height={p.height+'px'}>
              <PageOverlay cells={overlayCells(overlaySnapshot,{page:p.n,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={p.n} height={p.height} blocked={overlayBusy} onmove={onmoveoverlay} onresize={resizeOverlayWidth} onedit={beginOverlayEdit}/>
            </div>
          {/if}
        {/each}
      </div>
    {:else}
      <div class="empty">
        <b>PDF</b>
        {#if folderEntries.length}
          <p>Đã liệt kê {folderEntries.length} file PDF trong “{folderName}”</p>
          <small>Chọn một tab PDF ở thanh dưới để tải và đối chiếu</small>
        {:else}
          <p>Mở bản scan để đối chiếu</p>
          <small>Chọn “Mở PDF” trên thanh công cụ hoặc mở cả thư mục PDF</small>
          <button type="button" class="empty-folder-cta" disabled={overlayBusy} on:click={onopenfolder}>Chọn thư mục PDF</button>
        {/if}
      </div>
    {/if}
  </div>
  {#if overlayOn&&overlaySnapshot&&pdf&&overlaySettings.anchor==='screen'}
    <div class="screen-layer" style:height={viewHeight+'px'} inert={!!editTarget}>
    <PageOverlay cells={overlayCells(overlaySnapshot,{page:currentPage,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={currentPage} height={viewHeight} blocked={overlayBusy} onmove={onmoveoverlay} onresize={resizeOverlayWidth} onedit={beginOverlayEdit}/>
    </div>
  {/if}
  {#if editTarget}
    <OverlayEditor bind:this={overlayEditor} target={editTarget} anchor={editorAnchor} {saving} error={editError} {onapply} {oncancel}/>
  {/if}
  {#if focusRect&&!editTarget}
    <div class="pdf-focus-mask" style:width={viewWidth+'px'} style:height={viewHeight+'px'}>
      <FocusMask rect={focusRect}/>
    </div>
  {/if}
  {#if loading||issue}<aside role="status">{issue||'Đang mở PDF…'}</aside>{/if}
  </div>
  <footer class="pdf-foot" aria-label="Danh sách PDF" inert={!!editTarget||overlayBusy}>
    <PdfFileTabs
      bind:this={fileTabs}
      {folderName}
      entries={folderEntries}
      activeId={activeFolderEntryId}
      loadingId={loadingEntryId}
      disabled={overlayBusy}
      {onopenfolder}
      onrefresh={onrefreshfolder}
      onselect={onselectentry}
    />
  </footer>
</section>
<style>
.pdf-pane{display:flex;flex-direction:column;height:100%;min-width:0;position:relative;background:var(--bg-well);color:var(--text-primary);container-type:inline-size}
header{position:relative;z-index:7;display:flex;flex-wrap:wrap;gap:5px 7px;align-items:center;padding:6px 8px;background:var(--bg-bar-alt);border-bottom:1px solid var(--border-bar);min-height:36px;box-sizing:border-box}
strong{font-weight:650;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--text-heading);flex:1;min-width:0}
header strong{flex-basis:44px}
.tools-toggle{flex:none;margin-left:auto;font-size:12px}
.pdf-tools{margin-left:auto;display:flex;flex-wrap:wrap;justify-content:flex-end;align-items:center;gap:5px 6px;max-width:100%}
.pdf-dark-toggle{height:26px;font-size:12px;font-weight:600}
.pdf-dark-toggle[aria-pressed="true"]{background:var(--blue-soft-bg);border-color:var(--blue-soft-border);color:var(--blue-soft-text)}
.pdf-focus-controls{display:inline-flex;align-items:center;gap:4px}
.pdf-focus-controls button,.pdf-focus-controls select{height:26px;font-size:12px}
.focus-toggle[aria-pressed="true"]{background:var(--blue-soft-bg);border-color:var(--blue-soft-border);color:var(--blue-soft-text);font-weight:600}
.focus-settings-button{display:grid;place-items:center;width:26px;padding:0}
.pdf-focus-mask{position:absolute;top:0;left:0;z-index:4;pointer-events:none}
.rotate-btn{display:inline-flex;align-items:center;gap:4px}
@container (max-width: 420px){.rotate-btn span{display:none}}
.pdf-foot{display:flex;gap:6px;align-items:center;justify-content:flex-start;padding:3px 6px;background:var(--bg-bar-alt);border-top:1px solid var(--border-bar);min-height:34px;min-width:0;box-sizing:border-box;flex:none;font-size:13px;color:inherit}
.pdf-pager,.pdf-file-nav{display:inline-flex;gap:4px;align-items:center;flex:none}
.pdf-pager button,.pdf-file-nav button{height:26px;width:22px;padding:0}
.pdf-pager input{width:3.4em;height:26px;text-align:center;font-variant-numeric:tabular-nums}
.pdf-pager span,.pdf-file-nav span{white-space:nowrap;font-variant-numeric:tabular-nums;font-size:12px;color:var(--text-secondary)}
.pdf-continuous{display:inline-flex;gap:4px}
.pdf-continuous button{height:26px;font-size:12px}
.pdf-continuous button[aria-pressed="true"]{background:var(--green-soft-bg);border-color:var(--green-soft-border);color:var(--green-soft-text);font-weight:600}
.pdf-position{position:relative;flex:none}
.pdf-position button{font-size:12px}
.pdf-position>button{height:26px}
.pdf-position>button.position-set{background:var(--green-soft-bg);border-color:var(--green-soft-border);color:var(--green-soft-text)}
.pdf-position-menu{position:absolute;top:calc(100% + 4px);right:0;z-index:25;display:grid;width:max-content;padding:4px;background:var(--bg-elevated);color:var(--text-primary);border:1px solid var(--border-menu);border-radius:6px;box-shadow:var(--shadow-menu)}
.pdf-position-menu button{border:0;text-align:left;padding:4px 7px;background:transparent}
.pdf-position-menu button:hover:enabled{background:var(--bg-hover)}
.pdf-stage{position:relative;flex:1;min-height:0;display:flex;flex-direction:column;overflow:hidden;background:var(--bg-well)}.pdf-stage.overlay-active{background:var(--bg-well-overlay)}
.viewport{overflow-anchor:none;overflow:auto;flex:1;min-height:0;position:relative;overscroll-behavior:contain;scrollbar-gutter:stable}
.surface{position:relative;margin:0 auto}.paper{position:absolute;background:white;box-shadow:var(--shadow-paper);overflow:hidden}
.pdf-stage.dark-pages{background:#151a20}
.dark-pages .paper{background:#000;color:#e1e8ef;box-shadow:0 1px 5px #0008}
.dark-pages .paper :global(canvas){filter:invert(1)}
.empty{display:grid;place-content:center;justify-items:center;text-align:center;height:100%;color:var(--text-empty)}.empty b{font-size:20px;letter-spacing:.06em;color:var(--text-empty-title)}.empty p{font-size:16px;margin:.8em 0 .4em}
.empty-folder-cta{margin-top:12px;padding:5px 12px;color:var(--text-heading)}
aside{position:absolute;bottom:8px;left:8px;z-index:5;padding:5px 10px;background:var(--aside-bg);color:var(--warn-text);border:1px solid var(--aside-border);border-radius:4px}
.overlay-bar{position:relative;z-index:6;display:flex;align-items:center;flex-wrap:wrap;gap:5px;padding:4px 7px;background:var(--bg-bar);border-bottom:1px solid var(--border-subtle);flex:none}
.bar-group{display:inline-flex;align-items:center;flex-wrap:wrap;gap:4px;padding:2px 4px;background:var(--bg-group);border:1px solid var(--border-subtle);border-radius:5px}
.bar-group label{display:flex;align-items:center;gap:4px;font-size:12px;color:var(--text-secondary)}
.overlay-bar button,.overlay-bar select,.overlay-bar input.row-input{height:26px;box-sizing:border-box;font-size:12px}
.overlay-bar button{padding:0 8px}
.overlay-bar select{max-width:136px;padding:0 4px}
.overlay-bar input.row-input{width:48px;text-align:center;padding:0 4px}
.overlay-toggle-btn{display:inline-flex;align-items:center;gap:5px}
.toggle-dot{width:7px;height:7px;border-radius:50%;background:var(--text-subtle);flex:none}
.overlay-toggle-btn[aria-pressed="true"] .toggle-dot{background:var(--green-dot)}
.overlay-toggle-btn[aria-pressed="true"],.background-toggle[aria-pressed="true"],.opacity-pop-wrap button.pressed,.color-tool.pressed{background:var(--green-soft-bg);border-color:var(--green-soft-border);color:var(--green-soft-text);font-weight:600}
.color-picker-wrap{position:relative;display:inline-flex;align-items:center}
.overlay-bar .color-tool{width:27px;padding:0;display:inline-flex;align-items:center;justify-content:center}
.reset-pos-btn{display:inline-flex;align-items:center;gap:4px}
.opacity-pop-wrap{position:relative;display:inline-flex;align-items:center}
.overlay-settings{position:absolute;top:calc(100% + 5px);left:0;z-index:25;display:grid;gap:8px;width:min(300px,86vw);padding:10px 12px;background:var(--bg-elevated);color:var(--text-primary);border:1px solid var(--border-menu);border-radius:7px;box-shadow:var(--shadow-menu)}
.overlay-settings.align-right{left:auto;right:0}
.overlay-settings label.pop-slider{display:grid;grid-template-columns:96px 1fr 40px;align-items:center;gap:8px;font-size:12px}
.overlay-settings input[type=range]{width:100%;accent-color:var(--green-solid);padding:0;border:0;background:transparent}
.overlay-settings output{text-align:right;color:var(--green-soft-text);font-variant-numeric:tabular-nums}
.pop-actions{display:flex;align-items:center;flex-wrap:wrap;gap:8px 12px;padding-top:6px;border-top:1px solid var(--border-divider)}
.overlay-settings .check{display:flex;align-items:center;gap:4px;font-size:12px}
.overlay-settings .check input{width:auto;margin:0}
.pop-reset{margin-left:auto}
.overlay-status{display:flex;gap:8px;flex-wrap:wrap;background:var(--green-pill-bg);color:var(--green-soft-text);padding:4px 9px;font-size:11px;line-height:1.35}.overlay-status strong{max-width:100%;color:inherit}.overlay-status.warn{background:var(--warn-bg);color:var(--warn-text)}
.overlay-status .editing{visibility:hidden}
.focus-status{display:flex;align-items:center;gap:6px 8px;flex-wrap:wrap;background:var(--blue-soft-bg);color:var(--blue-soft-text);border-bottom:1px solid var(--blue-soft-border);padding:4px 9px;font-size:11px;line-height:1.35}
.focus-status strong{flex:0 1 auto;max-width:100%;color:inherit}
.focus-progress-btn{height:20px;padding:0 7px;font-size:11px;background:var(--bg-elevated);border-color:var(--blue-soft-border);color:var(--blue-soft-text)}
.page-layer{position:absolute;pointer-events:none;z-index:2;overflow:hidden}
.screen-layer{position:absolute;inset:0 14px auto 0;pointer-events:none;z-index:3;overflow:hidden}
</style>

