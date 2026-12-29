<script>
  import {tick, onDestroy} from 'svelte';
  import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
  import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url';
  import {readRange} from './files.js';
  import {RenderCache,renderPlan,pageKey} from './pdf-cache.js';
  import {layoutPages, pageAt, wheelAmount, capturePageAnchor, restorePageAnchor} from './pdf-view.js';
  import {magnifierWidth} from './pdf/magnifier.js';
  import {overlaySurfaceHeight,defaultOverlay,overlayCells} from './text-overlay.js';
  import PageOverlay from './PageOverlay.svelte';
  import OverlayPanel from './OverlayPanel.svelte';
  import ColorMenu from './ColorMenu.svelte';
  import ZoomCombo from './ui/ZoomCombo.svelte';
  import ColumnPicker from './pdf/ColumnPicker.svelte';
  import PdfFileTabs from './pdf/PdfFileTabs.svelte';
  import { shouldAlignRight } from './ui/popover.js';
  import { defaultKeys, formatShortcut } from './keys.js';
  pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
  export let scrollStep=160, paneActive=true, focused=false, onfocuspane=null;
  export let pageKeys=defaultKeys;
  export let onmessage=()=>{};
  export let overlayOn=false, canOverlay=false, ontoggleoverlay=()=>{}, overlaySettings={...defaultOverlay}, overlay={}, overlayMaxCol=1;
  export let onpage=()=>{}, onoverlaychange=()=>{}, onoverlayedit=()=>{}, onoverlaymark=()=>{}, overlayMarkColor='#FFFF00';
  export let onpresets=()=>{}, onopenpin=()=>{};
  export let pdfPins=[], currentPinSegment=null;
  export let overlaySnapshot=null, overlayBusy=false, editTarget=null, draft='', saving=false, editError='';
  export let onmoveoverlay=()=>{}, ondraft=()=>{}, onapply=()=>{}, oncancel=()=>{};
  export let folderName='', folderEntries=[], activeFolderEntryId='', loadingEntryId='', syncPdfWithSheet=false;
  export let onopenfolder=()=>{}, onselectentry=()=>{}, onrefreshfolder=()=>{}, onsynctoggle=()=>{}, onmarkchange=()=>{};
  let fileTabs;
  export function findPdfFile(){return fileTabs?.openFinder?.();}
  export function selectOverlayCell(direction=1){
    if(!pdf||!overlayOn||!overlaySnapshot||overlayBusy||editTarget)return false;
    const container=overlaySettings.anchor==='screen'
      ?stage?.querySelector('.screen-layer')
      :stage?.querySelector(`.page-layer[data-overlay-page="${currentPage}"]`);
    const buttons=[...(container?.querySelectorAll('button.value')||[])].filter(el=>!el.disabled);
    if(!buttons.length)return false;
    const active=buttons.indexOf(document.activeElement);
    const next=active<0?(direction<0?buttons.length-1:0):(active+(direction<0?-1:1)+buttons.length)%buttons.length;
    buttons[next].focus({preventScroll:true});return true;
  }
  let settingsOpen=false, settingsRight=false, colorMenu=false, colorMenuRight=false, colMenu=false, zoomMenu=false, wheelTime=-Infinity, resizeSerial=0;
  let advancedOpen=false;
  let invertScan=false;
  try{invertScan=typeof localStorage!=='undefined'&&localStorage.getItem('doi-chieu.pdfInvert.v1')==='1';}catch{}
  export function toggleInvertScan(){
    invertScan=!invertScan;
    try{localStorage.setItem('doi-chieu.pdfInvert.v1',invertScan?'1':'0');}catch{}
    onmessage(invertScan?'Đã bật chế độ âm bản PDF (chữ mờ rõ hơn).':'Đã tắt chế độ âm bản PDF.');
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
  function currentScale(){
    if(zoom!=='fit')return zoom;
    if(!pdf)return 1;
    const m=measured.get(currentPage)||first, p=layout.pages[currentPage-1];
    return p?p.width/(rotation%180===0?m.width:m.height)*72/96:1;
  }
  $: onpage({page:currentPage,total:pdf?.numPages||0});
  $: surfaceHeight=overlaySurfaceHeight(layout,viewHeight,overlayOn);

  let host, stage, lensCanvas, viewWidth=600, viewHeight=600, top=0;
  let magnifierOn=false, lensVisible=false, lensX=0, lensY=0, lensFrame=0, lensTask=null, lensVersion=0;
  let lensPending=Promise.resolve();
  const lensHeight=180, lensZoom=2.5;
  function hideLens(){lensVisible=false;lensVersion++;cancelAnimationFrame(lensFrame);lensFrame=0;lensTask?.cancel();lensTask=null;}
  export function toggleMagnifier(){
    if(!pdf||overlayBusy||editTarget)return;
    magnifierOn=!magnifierOn;
    if(!magnifierOn)hideLens();
    onmessage(magnifierOn?'Đã bật kính lúp PDF. Di chuyển chuột trên trang để phóng đại.':'Đã tắt kính lúp PDF.');
  }
  function moveLens(e){
    if(!magnifierOn||!pdf||overlayBusy||editTarget||e.pointerType==='touch'){hideLens();return;}
    const canvas=[...host.querySelectorAll('.paper canvas')].find(c=>{
      const r=c.getBoundingClientRect();return e.clientX>=r.left&&e.clientX<r.right&&e.clientY>=r.top&&e.clientY<r.bottom;
    });
    if(!canvas){hideLens();return;}
    const rect=canvas.getBoundingClientRect(), stageRect=stage.getBoundingClientRect();
    const paper=canvas.parentElement, n=Number(paper.dataset.page);
    lensX=e.clientX-stageRect.left;lensY=e.clientY-stageRect.top;lensVisible=true;
    const point={x:e.clientX-rect.left,y:e.clientY-rect.top,width:rect.width,n,doc:pdf,angle:rotation};
    const version=++lensVersion;
    cancelAnimationFrame(lensFrame);lensTask?.cancel();lensTask=null;
    lensFrame=requestAnimationFrame(()=>{lensFrame=0;renderLens(point,version);});
  }
  async function renderLens(point,version){
    try{
      const page=await point.doc.getPage(point.n);
      await lensPending;
      if(version!==lensVersion||!lensCanvas)return;
      const angle=(page.rotate+point.angle)%360, base=page.getViewport({scale:1,rotation:angle});
      const dpr=Math.min(window.devicePixelRatio||1,2);
      const viewport=page.getViewport({scale:point.width/base.width*lensZoom*dpr,rotation:angle});
      const lensWidth=magnifierWidth(stage?.clientWidth);
      lensCanvas.width=Math.round(lensWidth*dpr);lensCanvas.height=Math.round(lensHeight*dpr);
      const transform=[1,0,0,1,(lensWidth/2-point.x*lensZoom)*dpr,(lensHeight/2-point.y*lensZoom)*dpr];
      const task=page.render({canvas:lensCanvas,viewport,transform});lensTask=task;
      lensPending=task.promise.catch(()=>{});
      await task.promise;
      if(lensTask===task)lensTask=null;
    }catch(error){if(error?.name!=='RenderingCancelledException'&&version===lensVersion)hideLens();}
  }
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
  function onScroll(){hideLens();const next=host.scrollTop;if(next!==lastTop)direction=next>lastTop?1:-1;lastTop=next;top=next;}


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
  export function toggleActivePdfMark(){return fileTabs?.toggleActiveMark?.()||null;}
  export function ensureActivePdfMarked(markId='done'){return fileTabs?.ensureActiveMarked?.(markId)||null;}
  export function clearAllPdfMarks(){fileTabs?.clearAllSavedMarks?.();}
  export function getSnapshot(){
    return {title,loaded:!!pdf,page:currentPage,total:pdf?.numPages||0,rotation,zoom,displayPercent:Math.round(displayZoom*100)};
  }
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
  onDestroy(()=>{hideLens();serial++;cache.clear();cancelAnimationFrame(sizeFrame);pdf=null;docTask?.destroy().catch(()=>{})});
</script>

<svelte:window on:pointerdown={e=>{if(settingsOpen&&!e.target.closest('.opacity-pop-wrap'))settingsOpen=false;if(colorMenu&&!e.target.closest('.color-picker-wrap'))colorMenu=false;if(advancedOpen&&!e.target.closest('.overlay-advanced'))advancedOpen=false;}} on:keydown={e=>{if(e.key==='Escape'&&(settingsOpen||colorMenu||advancedOpen)){settingsOpen=false;colorMenu=false;advancedOpen=false;e.stopPropagation();}}} on:blur={()=>{settingsOpen=false;colorMenu=false;advancedOpen=false;}}/>
<section class="pdf-pane" aria-label="Khung PDF">
  <header inert={!!editTarget&&!overlayOn||overlayBusy}>
    <strong title={title}>{title||'PDF'}</strong>
    <div class="pdf-tools">
      <button type="button" class="magnifier-toggle" aria-pressed={magnifierOn} disabled={!pdf||overlayBusy} title={'Bật/tắt kính lúp PDF'+(pageKeys.pdfMagnifier?' ('+formatShortcut(pageKeys.pdfMagnifier)+')':'')} on:click={toggleMagnifier}>🔍 Kính lúp</button>
      <button type="button" class="invert-toggle" aria-pressed={invertScan} disabled={!pdf||overlayBusy} title={'Đảo màu âm bản trang PDF để nhìn nét chữ mờ rõ hơn'+(pageKeys.pdfInvert?' ('+formatShortcut(pageKeys.pdfInvert)+')':'')} on:click={toggleInvertScan}>◐ Âm bản</button>
      <button class="rotate-btn" disabled={!pdf||overlayBusy} title={'Xoay PDF theo chiều kim đồng hồ 90°'+(pageKeys.pdfRotate?' ('+formatShortcut(pageKeys.pdfRotate)+')':'')} aria-label="Xoay PDF theo chiều kim đồng hồ 90°" on:click={rotate}>
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M13 8a5 5 0 1 1-1.35-3.42"/>
          <path d="M13 2.5V5.6H9.9"/>
        </svg>
        <span>Xoay</span>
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
      {#if onfocuspane}
        <button
          type="button"
          class="focus-pane-btn"
          class:active={focused}
          aria-pressed={focused}
          title={focused ? 'Thoát Focus, hiện lại cả 2 màn' : 'Focus toàn bộ màn hình cho PDF'}
          on:click={onfocuspane}
        >{focused ? '◫ 2 màn' : '⛶ Focus'}</button>
      {/if}
    </div>
  </header>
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
      <label title={'Hàng Excel tương ứng với trang 1 PDF (Giảm 1: '+formatShortcut(pageKeys.overlayRowDec||defaultKeys.overlayRowDec)+' · Tăng 1: '+formatShortcut(pageKeys.overlayRowInc||defaultKeys.overlayRowInc)+')'}><span>Từ hàng</span><input class="row-input" aria-label="Hàng Excel ứng với trang 1" type="number" min="-100000" max="100000" value={overlaySettings.firstRow} on:change={e=>onoverlaychange({firstRow:e.currentTarget.value})}/></label>
      <button
        type="button"
        class="pin-page-btn"
        class:has-pins={pdfPins.length>0}
        class:at-pin={!!currentPinSegment?.exactPin}
        disabled={!pdf||overlayBusy}
        aria-haspopup="dialog"
        title={currentPinSegment?.exactPin
          ? `Trang ${currentPage} đã ghim trùng: trước → Từ hàng ${currentPinSegment.exactPin.beforeFirstRow}, ${currentPinSegment.exactPin.mode==='after'?'sau':'từ'} trang này → Từ hàng ${currentPinSegment.exactPin.afterFirstRow} (${formatShortcut(pageKeys.overlayPinPage||defaultKeys.overlayPinPage)})`
          : `Ghim trang PDF bị scan/đẩy trùng để tự nhảy Từ hàng khi xem qua (${formatShortcut(pageKeys.overlayPinPage||defaultKeys.overlayPinPage)})`}
        on:click={onopenpin}
      >📌 {currentPinSegment?.exactPin?`Ghim tr.${currentPage}`:pdfPins.length?`Ghim (${pdfPins.length})`:'Ghim trang'}</button>
      <button type="button" class="follow-row-toggle" aria-pressed={overlaySettings.followRow} title="Khi chuyển trang PDF có Chữ nổi, tự động trỏ & cuộn tới hàng tương ứng bên Excel / Google Sheets" on:click={()=>onoverlaychange({followRow:!overlaySettings.followRow})}>Trỏ hàng</button>
      <button type="button" class="panel-mode-toggle" aria-pressed={overlaySettings.displayMode==='panel'} title="Chuyển giữa Chữ nổi trực tiếp trên trang PDF và Bảng dò dưới trang PDF" on:click={()=>onoverlaychange({displayMode:overlaySettings.displayMode==='panel'?'overlay':'panel'})}>
        {overlaySettings.displayMode==='panel'?'Bảng dò dưới':'Trên trang'}
      </button>
    </div>
    <div class="overlay-advanced">
      <button type="button" class="advanced-trigger" class:pressed={advancedOpen} title="Màu chữ, nền, độ mờ và vị trí chữ nổi" aria-expanded={advancedOpen} aria-controls="overlay-advanced-content" on:click={()=>advancedOpen=!advancedOpen}>Tùy chỉnh {advancedOpen?'▴':'▾'}</button>
      {#if advancedOpen}<div id="overlay-advanced-content" class="advanced-content">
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
      </div>{/if}
    </div>
  </div>
  {#if overlayOn}
    <div class="overlay-status inline-stat overlay-statbar" class:warn={!!overlay.warning||!overlay.ready} title={(overlay.ready?`${overlay.sheet} · ${overlay.address} ↔ PDF ${overlay.page}/${overlay.total}`:overlay.reason)+(overlay.warning?' · '+overlay.warning:'')+' · Kéo khung chữ để di chuyển · Nhấp đúp để sửa'}>
      {#if overlay.ready}<strong>{overlay.sheet} · {overlay.address} ↔ PDF {overlay.page}/{overlay.total}</strong>{:else}<span>{overlay.reason}</span>{/if}
      {#if overlay.warning}<span class="stat-warn">· {overlay.warning}</span>{/if}
      {#if editTarget}
        <span class="stat-editing">· Đang sửa {editTarget.sheet} · {editTarget.address}</span>
        <div class="stat-actions">
          <button type="button" class="primary-mini" disabled={saving} on:click={onapply}>Nhận sửa</button>
          <button type="button" disabled={saving} on:click={oncancel}>Hủy</button>
        </div>
        {#if editError}<span class="stat-err" role="alert">{editError}</span>{/if}
      {/if}
    </div>
  {/if}
  <div class="pdf-stage" class:overlay-active={overlayOn} bind:this={stage} use:wheel on:pointermove={moveLens} on:pointerleave={hideLens}>
  <div class="viewport" class:editing={!!editTarget} bind:this={host} use:resize on:scroll={onScroll} tabindex="0" role="region" aria-label="Trang PDF">
    {#if pdf}
      <div class="surface" style:width={layout.width+'px'} style:height={surfaceHeight+'px'}>
        {#each visible as p (p.n)}
          <div class="paper" class:inverted={invertScan} data-page={p.n} aria-label={'Trang '+p.n} style:left={(layout.width-p.width)/2+'px'} style:top={p.y+'px'} style:width={p.width+'px'} style:height={p.height+'px'} style:opacity={overlayOn?overlaySettings.imageOpacity/100:1}
            use:paint={{doc:pdf,n:p.n,width:p.width,height:p.height,rotation}}></div>
          {#if overlayOn&&overlaySnapshot&&overlaySettings.anchor==='page'&&overlaySettings.displayMode!=='panel'}
            <div class="page-layer" data-overlay-page={p.n} style:left={(layout.width-p.width)/2+'px'} style:top={p.y+'px'} style:width={p.width+'px'} style:height={p.height+'px'}>
              <PageOverlay cells={overlayCells(overlaySnapshot,{page:p.n,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={p.n} blocked={overlayBusy||saving} {editTarget} {draft} {saving} error={editError} onmove={onmoveoverlay} onedit={onoverlayedit} onmark={onoverlaymark} markColor={overlayMarkColor} {ondraft} {onapply} {oncancel}/>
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
  {#if overlayOn&&overlaySnapshot&&pdf&&overlaySettings.anchor==='screen'&&overlaySettings.displayMode!=='panel'}
    <div class="screen-layer">
      <PageOverlay cells={overlayCells(overlaySnapshot,{page:editTarget?.page||currentPage,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={editTarget?.page||currentPage} blocked={overlayBusy||saving} {editTarget} {draft} {saving} error={editError} onmove={onmoveoverlay} onedit={onoverlayedit} onmark={onoverlaymark} markColor={overlayMarkColor} {ondraft} {onapply} {oncancel}/>
    </div>
  {/if}
  {#if overlayOn&&overlaySettings.displayMode==='panel'&&pdf}
    <OverlayPanel
      cells={overlayCells(overlaySnapshot,{page:editTarget?.page||currentPage,total:pdf.numPages},overlaySettings)}
      settings={overlaySettings}
      page={editTarget?.page||currentPage}
      blocked={overlayBusy||saving}
      {editTarget}
      {draft}
      {saving}
      error={editError}
      highlightColor={overlayMarkColor}
      reason={overlay.reason}
      onedit={onoverlayedit}
      onhighlight={onoverlaymark}
      {ondraft}
      {onapply}
      {oncancel}
    />
  {/if}
  <canvas bind:this={lensCanvas} class="magnifier-lens" class:inverted={invertScan} class:visible={lensVisible&&magnifierOn} style:left={lensX+'px'} style:top={lensY+'px'} aria-hidden="true"></canvas>
  {#if loading||issue}<aside role="status">{issue||'Đang mở PDF…'}</aside>{/if}
  </div>
  <footer class="pdf-foot" aria-label="Phân trang và danh sách PDF" inert={!!editTarget||overlayBusy}>
    <div class="pdf-pager">
      <button aria-label="Trang PDF trước" title={'Trang trước ('+formatShortcut(pageKeys.pdfPrev)+')'} disabled={!pdf||currentPage<=1} on:click={()=>goPage(currentPage-1)}>‹</button>
      <input aria-label="Đi đến trang PDF" type="text" inputmode="numeric" bind:value={pageInput}
        on:focus={()=>pageTyping=true} on:blur={()=>{if(pageTyping){goPage(pageInput);pageTyping=false}}}
        on:keydown={e=>{if(e.key==='Enter'){goPage(pageInput);e.currentTarget.blur()}}} disabled={!pdf}/>
      <span>/ {pdf?.numPages||0}</span>
      <button aria-label="Trang PDF sau" title={'Trang sau ('+formatShortcut(pageKeys.pdfNext)+')'} disabled={!pdf||currentPage>=pdf.numPages} on:click={()=>goPage(currentPage+1)}>›</button>
    </div>
    <i class="foot-sep" aria-hidden="true"></i>
    <PdfFileTabs
      bind:this={fileTabs}
      {folderName}
      entries={folderEntries}
      activeId={activeFolderEntryId}
      loadingId={loadingEntryId}
      disabled={overlayBusy}
      syncWithSheet={syncPdfWithSheet}
      fileKeys={pageKeys}
      {onopenfolder}
      onrefresh={onrefreshfolder}
      onselect={onselectentry}
      {onsynctoggle}
      {onmarkchange}
    />
  </footer>
</section>
<style>
.pdf-pane{display:flex;flex-direction:column;height:100%;min-width:0;position:relative;background:#eef1f3}
header{position:relative;z-index:7;display:flex;gap:6px;align-items:center;padding:3px 7px;background:#f8f8f9;border-bottom:1px solid #e0e3e6;min-height:32px;box-sizing:border-box}
strong{font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#303940;flex:1;min-width:0}
.pdf-tools{margin-left:auto;display:flex;align-items:center;gap:6px;flex:none}
.rotate-btn{display:inline-flex;align-items:center;gap:4px}
.magnifier-toggle[aria-pressed="true"]{background:#dcefe4;border-color:#75a78b;color:#18583a}
.invert-toggle[aria-pressed="true"]{background:#1e293b;border-color:#475569;color:#f8fafc}
.paper.inverted,.magnifier-lens.inverted{filter:invert(0.92) hue-rotate(180deg) contrast(1.18)}
.magnifier-lens{position:absolute;z-index:5;display:none;pointer-events:none;width:min(720px, calc(100% - 12px));height:180px;transform:translate(-50%,-50%);border:2px solid #345d76;border-radius:8px;background:white;box-shadow:0 3px 12px #10293e66;box-sizing:border-box}
.magnifier-lens.visible{display:block}
.pdf-foot{display:flex;gap:6px;align-items:center;justify-content:flex-start;padding:3px 6px;background:#f7f9fa;border-top:1px solid #cfd8dd;min-height:34px;min-width:0;box-sizing:border-box;flex:none;font-size:13px;color:inherit}
.pdf-pager{display:inline-flex;gap:4px;align-items:center;flex:none}
.pdf-pager button{height:26px;width:22px;padding:0}
.pdf-pager input{width:3.4em;height:26px;text-align:center;box-sizing:border-box}
.pdf-pager span{white-space:nowrap;font-variant-numeric:tabular-nums;font-size:12px;color:#4a6070}
.foot-sep{display:block;width:1px;height:20px;background:#cfd8dd;flex:none}
.pdf-stage{position:relative;flex:1;min-height:0;display:flex;flex-direction:column;overflow:hidden;background:#eef1f3}.pdf-stage.overlay-active{background:#fff}
.viewport{overflow-anchor:none;overflow:auto;flex:1;min-height:0;position:relative;overscroll-behavior:contain;scrollbar-gutter:stable}
.surface{position:relative;margin:0 auto}.paper{position:absolute;background:white;box-shadow:0 1px 4px #41546735;overflow:hidden}
.empty{display:grid;place-content:center;justify-items:center;text-align:center;height:100%;color:#536979}.empty b{font-size:20px;letter-spacing:.06em;color:#325b75}.empty p{font-size:16px;margin:.8em 0 .4em}
.empty-folder-cta{margin-top:12px;padding:5px 12px;color:#24577c}
aside{position:absolute;bottom:8px;left:8px;z-index:4;padding:5px 10px;background:#fff8da;border:1px solid #dfce9c;border-radius:4px}
.overlay-bar{position:relative;z-index:6;display:flex;align-items:center;flex-wrap:wrap;gap:4px;padding:3px 7px;background:#f8f8f9;border-bottom:1px solid #e0e3e6;flex:none}
.bar-group{display:inline-flex;align-items:center;flex-wrap:wrap;gap:4px;padding:0;background:transparent;border:0}
.overlay-advanced{position:relative;flex:none}
.advanced-content{position:absolute;top:calc(100% + 5px);right:0;z-index:30;display:grid;gap:7px;padding:8px;background:#fff;border:1px solid #d3d9df;border-radius:8px;box-shadow:0 8px 24px #1c283e26;min-width:max-content}
.advanced-content .bar-group{background:transparent;border:0;padding:0}
:global(:root[data-theme="dark"]) .advanced-content{background:#1e2733;border-color:#324256}
.bar-group label{display:flex;align-items:center;gap:4px;font-size:12px;color:#425666}
.overlay-bar button,.overlay-bar select,.overlay-bar input.row-input{height:26px;box-sizing:border-box;font-size:12px}
.overlay-bar button{padding:0 8px}
.overlay-bar select{max-width:136px;padding:0 4px}
.overlay-bar input.row-input{width:48px;text-align:center;padding:0 4px}
.overlay-toggle-btn{display:inline-flex;align-items:center;gap:5px}
.toggle-dot{width:7px;height:7px;border-radius:50%;background:#96a8b6;flex:none}
.overlay-toggle-btn[aria-pressed="true"] .toggle-dot{background:#248a5b}
.overlay-toggle-btn[aria-pressed="true"],.follow-row-toggle[aria-pressed="true"],.panel-mode-toggle[aria-pressed="true"],.background-toggle[aria-pressed="true"],.opacity-pop-wrap button.pressed,.color-tool.pressed{background:#e2f0e8;border-color:#9dbdad;color:#235d49;font-weight:600}
.pin-page-btn.has-pins{background:#e9f2fb;border-color:#93bce0;color:#1b5583;font-weight:600}
.pin-page-btn.at-pin{background:#fef3c7;border-color:#f59e0b;color:#92400e;font-weight:700}
.color-picker-wrap{position:relative;display:inline-flex;align-items:center}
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
.overlay-status.inline-stat.overlay-statbar{display:flex;align-items:center;gap:6px;flex:none;min-width:0;overflow:hidden;white-space:nowrap;background:#edf5f0;color:#2e5440;padding:2px 8px;border-bottom:1px solid #d5e4db;font-size:11.5px;line-height:1.35}.overlay-status.inline-stat strong{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:inherit;flex:0 1 auto}.overlay-status.inline-stat.warn{background:#fff3df;border-bottom-color:#ead2a8;color:#85561c}.overlay-status.inline-stat .stat-editing{font-weight:600}.overlay-status.inline-stat .stat-actions{margin-left:auto;display:inline-flex;gap:4px;flex:none}.overlay-status.inline-stat button{height:20px;padding:0 7px;font-size:11px;border-radius:4px}.overlay-status.inline-stat button.primary-mini{background:#225e85;border-color:#225e85;color:#fff;font-weight:600}.overlay-status.inline-stat .stat-err{color:#b42318;font-weight:600}
.page-layer{position:absolute;pointer-events:none;z-index:2;overflow:hidden}
.viewport.editing{overflow:hidden}.screen-layer{position:absolute;inset:0 14px 0 0;pointer-events:none;z-index:3;overflow:hidden}
.focus-pane-btn{flex:none;height:24px;padding:0 8px;border-radius:999px;font-size:11px;font-weight:600;border:1px solid #cbd5de;background:#fff;color:#365268}
.focus-pane-btn.active{background:#e2effa;border-color:#84b4d8;color:#165685}
</style>

