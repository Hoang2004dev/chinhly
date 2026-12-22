<script>
  import {tick, onDestroy} from 'svelte';
  import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
  import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url';
  import {readRange} from './files.js';
  import {RenderCache,renderPlan,pageKey} from './pdf-cache.js';
  import {layoutPages, pageAt, wheelAmount, capturePageAnchor, restorePageAnchor} from './pdf-view.js';
  import {overlaySurfaceHeight,overlayHeading,defaultOverlay,makeOverlayMemo} from './text-overlay.js';
  const overlayCells=makeOverlayMemo();
  import PageOverlay from './PageOverlay.svelte';
  import OverlayPanel from './OverlayPanel.svelte';
  import ColorMenu from './ColorMenu.svelte';
  import ZoomCombo from './ui/ZoomCombo.svelte';
  import SelectMenu from './ui/SelectMenu.svelte';
  import ColumnPicker from './pdf/ColumnPicker.svelte';
  import PdfFileTabs from './pdf/PdfFileTabs.svelte';
  import { resolvePdfEntryStatus } from './pdf/pdf-folder.js';
  import { shouldAlignRight } from './ui/popover.js';
  import { defaultKeys } from './keys.js';
  import {
    LOUPE_WIDTH, LOUPE_HEIGHT, LOUPE_ZOOMS,
    stepLoupeZoom, findPaperHit, computeLoupeBox, computeTileSpec, tileCovers, drawCanvasRegion
  } from './pdf/pdf-loupe.js';
  pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
  const DRAG_MODES=[{value:'cell',label:'Dời từng ô'},{value:'row',label:'Dời tất cả ô'},{value:'off',label:'Khóa vị trí'}];
  const VIEWS=[{value:'float',label:'Nổi trên trang'},{value:'panel',label:'Bảng dò'}];
  const ANCHORS=[{value:'page',label:'Trang PDF'},{value:'screen',label:'Màn hình'}];
  const SLIDERS=[['size','Cỡ chữ',12,90,'px'],['imageOpacity','Độ rõ ảnh',0,100,'%'],['textOpacity','Độ rõ chữ',10,100,'%']];
  const DISPLAY_DEFAULTS=Object.fromEntries(['size','color','imageOpacity','textOpacity','backgroundEnabled','backgroundOpacity','labels','pageStep'].map(k=>[k,defaultOverlay[k]]));
  export let scrollStep=160, paneActive=true;
  export let pageKeys=defaultKeys;
  export let onmessage=()=>{};
  export let overlayOn=false, canOverlay=false, ontoggleoverlay=()=>{}, overlaySettings={...defaultOverlay}, overlay={}, overlayMaxCol=1;
  export let onpage=()=>{}, onoverlaychange=()=>{}, onoverlayedit=()=>{}, onoverlayhighlight=()=>{};
  export let onpresets=()=>{}, onrow=()=>{}, onresetrows=()=>{}, onlocate=()=>{}, highlightColor='';
  export let overlaySnapshot=null, overlayBusy=false, editTarget=null, draft='', saving=false, editError='';
  export let onmoveoverlay=()=>{}, ondraft=()=>{}, onapply=()=>{}, oncancel=()=>{};
  export let folderName='', folderEntries=[], activeFolderEntryId='', loadingEntryId='', autoMatchSheet=true, hasExcel=false, sheets=[], isLiveSheet=false;
  export let onopenfolder=()=>{}, onselectentry=()=>{}, onrefreshfolder=()=>{}, ontoggleautomatch=()=>{}, ontoggledone=()=>{};
  let fileTabs;
  $: openPdfStatus=title?resolvePdfEntryStatus({name:title},sheets):{sheetDone:false,matchedSheet:null};
  export function findPdfFile(){return fileTabs?.openFinder?.();}
  $: columnHeadings=Array.from({length:Math.min(26,overlayMaxCol)},(_,i)=>overlayHeading(overlaySnapshot?.model,overlaySettings.firstRow,i+1));
  let settingsOpen=false, settingsRight=false, colorMenu=false, colorMenuRight=false, colMenu=false, zoomMenu=false, wheelTime=-Infinity, resizeSerial=0;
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
  $: panelView=overlaySettings.view==='panel';
  $: scanOpacity=overlayOn&&!panelView?overlaySettings.imageOpacity/100:1;
  $: canMatch=overlayOn&&!!pdf&&!!overlaySnapshot?.model&&currentPage>0;
  $: shiftCount=Object.keys(overlaySettings.shifts||{}).length;
  $: panelPage=editTarget?.page||currentPage;
  const keyText=id=>(pageKeys[id]||defaultKeys[id]).replace('Mod','Ctrl');
  function commitRow(e){
    const text=e.currentTarget.value.trim();
    if(/^\d{1,6}$/.test(text)&&Number(text)>0)onrow(Number(text));
    // Luôn hiện lại hàng thật khi số nhập không dùng được.
    tick().then(()=>{e.target.value=overlay.row??'';});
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

  let host, stageEl, viewWidth=600, viewHeight=600, top=0;
  let pdf=null, docTask=null, docAbort=null, docWorker=null, title='', first={width:595,height:842}, measured=new Map();
  let rotation=0, zoom='fit', loading=false, renderingPaused=false, issue='', pageInput='1', pageTyping=false;
  let serial=0, sizeFrame=0, direction=1, lastTop=0, lastPlan='';
  let loupeOn=false, loupePeek=false, loupeZoom=3, loupePos=null, loupeCanvas=null;
  let loupeTimer=0, loupeSerial=0, loupeRenderTask=null, loupeTile=null, lastPointer=null;
  const paperNodes=new Map();
  $: loupeActive=(loupeOn||loupePeek)&&!!pdf&&!editTarget&&!overlayBusy;
  $: if(!loupeActive)clearLoupeState();
  function disposeCanvas(canvas){
    if(!canvas||canvas.isConnected)return;
    canvas.width=0;canvas.height=0;
  }
  const cache=new RenderCache(renderPage,{limit:48*1024*1024,dispose:disposeCanvas});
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
  $: if(paneActive)planPages(pdf,layout.pages,top,viewHeight,rotation,direction,editTarget,renderingPaused);
  function planPages(doc,pages,y,h,angle,dir,target,paused=false){
    if(!doc||!pages.length||paused)return;
    const start=pageAt(pages,y),end=pageAt(pages,y+h);
    const candidates=renderPlan(pages,start,end,dir,4,2);
    // The adjacent DOM nodes must remain requested even when direction changes.
    const pinned=pages.slice(Math.max(0,start-1),end+2).map(p=>pageKey(p,angle));
    const targetPage=target&&pages[target.page-1];
    if(targetPage){
      const targetKey=pageKey(targetPage,angle);
      if(!pinned.includes(targetKey))pinned.push(targetKey);
      if(!candidates.some(p=>p.n===targetPage.n))candidates.push(targetPage);
    }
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
  function onScroll(){
    const next=host.scrollTop;
    if(next!==lastTop)direction=next>lastTop?1:-1;
    lastTop=next;top=next;
    if(loupeActive&&lastPointer)updateLoupeFromPoint(lastPointer.clientX,lastPointer.clientY);
  }
  function disposeLoupeTile(){
    if(loupeTile?.canvas){loupeTile.canvas.width=0;loupeTile.canvas.height=0;}
    loupeTile=null;
  }
  function cancelLoupeRender(){
    clearTimeout(loupeTimer);loupeTimer=0;loupeSerial++;
    try{loupeRenderTask?.cancel();}catch{}
    loupeRenderTask=null;
  }
  function clearLoupeState(){
    cancelLoupeRender();
    disposeLoupeTile();
    loupePos=null;
  }
  function toggleLoupe(){
    if(!pdf||overlayBusy)return;
    loupeOn=!loupeOn;
    if(!loupeOn){loupePeek=false;clearLoupeState();}
    else if(lastPointer)updateLoupeFromPoint(lastPointer.clientX,lastPointer.clientY);
  }
  function setLoupeZoomLevel(nextZoom){
    loupeZoom=nextZoom;
    disposeLoupeTile();
    if(loupePos)paintLoupe();
  }
  function updateLoupeFromPoint(clientX,clientY){
    lastPointer={clientX,clientY};
    if(!loupeActive||!host||!stageEl){loupePos=null;return;}
    const hit=findPaperHit(layout.pages,layout.width,host.scrollLeft,host.scrollTop,clientX,clientY,host.getBoundingClientRect(),stageEl.getBoundingClientRect());
    if(!hit){loupePos=null;return;}
    const box=computeLoupeBox(hit.stageX,hit.stageY,stageEl.clientWidth,stageEl.clientHeight);
    loupePos={...hit,...box};
    tick().then(()=>{if(loupePos)paintLoupe();});
  }
  function paintLoupe(){
    const pos=loupePos, canvas=loupeCanvas, doc=pdf;
    if(!pos||!canvas||!doc||!loupeActive)return;
    const dpr=Math.min(window.devicePixelRatio||1,2);
    const outW=Math.round(LOUPE_WIDTH*dpr), outH=Math.round(LOUPE_HEIGHT*dpr);
    if(canvas.width!==outW)canvas.width=outW;
    if(canvas.height!==outH)canvas.height=outH;
    const ctx=canvas.getContext('2d');
    if(!ctx)return;
    if(tileCovers(loupeTile,pos.page.n,rotation,pos.page.width,loupeZoom,dpr,pos.nx,pos.ny)){
      drawCanvasRegion(ctx,loupeTile.canvas,loupeTile.fullW,loupeTile.fullH,loupeTile.tileLeft,loupeTile.tileTop,pos.nx,pos.ny,pos.page.width,pos.page.height,loupeZoom,outW,outH);
      return;
    }
    const previewCanvas=paperNodes.get(pos.page.n)?.querySelector('canvas');
    if(previewCanvas){
      drawCanvasRegion(ctx,previewCanvas,previewCanvas.width,previewCanvas.height,0,0,pos.nx,pos.ny,pos.page.width,pos.page.height,loupeZoom,outW,outH);
    }else{
      ctx.fillStyle='#eef1f3';ctx.fillRect(0,0,outW,outH);
    }
    scheduleLoupeTile(doc,pos.page,pos.nx,pos.ny,loupeZoom,dpr);
  }
  function scheduleLoupeTile(doc,pageMeta,nx,ny,zoomFactor,dpr){
    clearTimeout(loupeTimer);
    const token=++loupeSerial;
    loupeTimer=setTimeout(async()=>{
      loupeTimer=0;
      if(!loupeActive||pdf!==doc||token!==loupeSerial)return;
      try{loupeRenderTask?.cancel();}catch{}
      let pageObj, tileCanvas;
      try{
        pageObj=await doc.getPage(pageMeta.n);
        if(!loupeActive||pdf!==doc||token!==loupeSerial)return;
        const angle=(pageObj.rotate+rotation)%360;
        const original=pageObj.getViewport({scale:1,rotation:angle});
        const spec=computeTileSpec(pageMeta.width,pageMeta.height,original.width,original.height,nx,ny,zoomFactor,dpr);
        tileCanvas=document.createElement('canvas');
        tileCanvas.width=spec.tileW;
        tileCanvas.height=spec.tileH;
        const viewport=pageObj.getViewport({scale:spec.tileScale,rotation:angle,offsetX:-spec.tileLeft,offsetY:-spec.tileTop});
        const task=pageObj.render({canvas:tileCanvas,viewport});
        loupeRenderTask=task;
        await task.promise;
        if(loupeRenderTask===task)loupeRenderTask=null;
        if(!loupeActive||pdf!==doc||token!==loupeSerial){tileCanvas.width=0;tileCanvas.height=0;return;}
        disposeLoupeTile();
        loupeTile={pageNum:pageMeta.n,rotation,pageCssW:pageMeta.width,zoomFactor,dpr,canvas:tileCanvas,...spec};
        paintLoupe();
      }catch(e){
        if(tileCanvas){tileCanvas.width=0;tileCanvas.height=0;}
        if(e?.name!=='RenderingCancelledException'&&e?.name!=='AbortError'){/* fallback stays on preview canvas */}
      }finally{
        try{pageObj?.cleanup();}catch{}
      }
    },40);
  }
  function loupePointerDown(e){
    if(e.button!==2||!pdf||editTarget||overlayBusy||e.target?.closest?.('.inline-editor,.cell-tools'))return;
    e.preventDefault();
    loupePeek=true;
    host?.setPointerCapture?.(e.pointerId);
    updateLoupeFromPoint(e.clientX,e.clientY);
  }
  function loupePointerUp(e){
    if(!loupePeek)return;
    loupePeek=false;
    if(host?.hasPointerCapture?.(e.pointerId))host.releasePointerCapture(e.pointerId);
    if(!loupeOn)clearLoupeState();
  }
  async function destroyTask(task,abort,worker){
    try{abort?.();}catch{}
    if(task){
      await Promise.race([
        task.destroy().catch(()=>{}),
        new Promise(resolve=>setTimeout(resolve,800))
      ]);
    }
    try{worker?.destroy();}catch{}
  }


  export async function load(file, {initialPage=1}={}) {
    const token=++serial;
    loading=true; issue='';
    let task, transport, worker, rejectRange, alive=true;
    const abortTransport=()=>{alive=false;};
    const rangeFailure=new Promise((_, reject)=>rejectRange=reject);
    // Attach a rejection handler even if reading the first chunk fails first.
    rangeFailure.catch(()=>{});
    try {
      if (!file.size) throw new Error('PDF trống.');
      const chunk=1024*1024;
      const assets=new URL('./pdf-assets/', document.baseURI).href;
      // Keep decoded scan images as CPU byte arrays instead of worker ImageBitmaps so WebView2's GPU process does not exhaust texture memory or draw black alpha:false surfaces.
      const options={isEvalSupported:false,isOffscreenCanvasSupported:false,isImageDecoderSupported:false,cMapUrl:assets+'cmaps/',cMapPacked:true,wasmUrl:assets+'wasm/',standardFontDataUrl:assets+'standard_fonts/',iccUrl:assets+'iccs/'};
      const head=await readRange(file.id,0,Math.min(chunk,file.size));
      if(token!==serial)throw new Error('Lượt mở PDF đã thay đổi.');
      transport=new pdfjs.PDFDataRangeTransport(file.size,head,true,file.name);
      transport.abort=abortTransport;
      transport.requestDataRange=(begin,end)=>{
        (async()=>{
          if(!alive||token!==serial)return;
          // PDF.js can collapse many chunk requests into one. The native bridge bounds each read.
          const blocks=[];
          for(let start=begin;alive&&token===serial&&start<end;start+=4*1024*1024){
            blocks.push(await readRange(file.id,start,Math.min(end,start+4*1024*1024)));
          }
          if(!alive||token!==serial)return;
          let data=blocks[0];
          if(blocks.length>1){data=new Uint8Array(end-begin);let offset=0;for(const b of blocks){data.set(b,offset);offset+=b.length}}
          transport.onDataRange(begin,data);
        })().catch(e=>{if(!alive)return;rejectRange(e);if(docTask===task){issue='Không đọc được PDF: '+String(e);onmessage(issue)}abortTransport();task?.destroy().catch(()=>{})});
      };
      worker=new pdfjs.PDFWorker();
      task=pdfjs.getDocument({...options,worker,range:transport,rangeChunkSize:chunk,disableAutoFetch:true,disableStream:true});
      const next=await Promise.race([task.promise,rangeFailure]);
      const firstPage=await Promise.race([next.getPage(1),rangeFailure]);
      if(token!==serial)throw new Error('Lượt mở PDF đã thay đổi.');
      const v=firstPage.getViewport({scale:1});
      try{firstPage.cleanup();}catch{}
      const previous=docTask, previousAbort=docAbort, previousWorker=docWorker;
      renderingPaused=true;
      clearLoupeState();
      cache.clear();lastPlan='';cancelAnimationFrame(sizeFrame);sizeFrame=0;pendingSizes.clear();
      await destroyTask(previous,previousAbort,previousWorker);
      if(token!==serial)throw new Error('Lượt mở PDF đã thay đổi.');
      first={width:v.width,height:v.height};measured=new Map([[1,first]]);
      const targetPage=initialPage>1?Math.min(next.numPages,Math.max(1,Math.trunc(initialPage))):1;
      const initialLayout=layoutPages(next.numPages,measured,first,viewWidth||600,'fit',0);
      const initialTop=targetPage>1&&initialLayout.pages[targetPage-1]?Math.max(0,initialLayout.pages[targetPage-1].y-12):0;
      title=file.name;pdf=next;docTask=task;docAbort=abortTransport;docWorker=worker;rotation=0;zoom='fit';top=initialTop;lastTop=initialTop;direction=1;
      renderingPaused=false;
      await tick();
      if(host){
        host.scrollTop=initialTop;
        host.scrollLeft=0;
        onScroll();
      }
      onmessage('Đã mở '+file.name+' · '+next.numPages+' trang'+(targetPage>1?' (tiếp tục trang '+targetPage+')':''));
    } catch(e) {
      renderingPaused=false;
      if(task&&task!==docTask)await destroyTask(task,abortTransport,worker);
      else if(!task)try{worker?.destroy();}catch{}
      throw new Error(e?.name==='PasswordException'?'PDF có mật khẩu. Hãy mở bản đã giải mã.':String(e?.message||e));
    } finally {renderingPaused=false;if(token===serial)loading=false;}
  }

  function noteSize(doc,n,size){
    if(pdf!==doc||measured.has(n)||pendingSizes.has(n))return;
    pendingSizes.set(n,size);
    if(sizeFrame)return;
    sizeFrame=requestAnimationFrame(async()=>{
      sizeFrame=0;
      if(pdf!==doc){pendingSizes.clear();return}
      const y=host.scrollTop, index=pageAt(layout.pages,y+12), pos=layout.pages[index];
      if(!pos){pendingSizes.clear();return;}
      const x=(y-pos.y)/pos.height;
      measured=new Map([...measured,...pendingSizes]);pendingSizes.clear();
      await tick();
      if(pdf!==doc||!host)return;
      const now=layout.pages[index];host.scrollTop=now.y+x*now.height;top=host.scrollTop;
    });
  }

  async function renderPage(a,signal){
    let page;
    try{page=await a.doc.getPage(a.n);}
    catch(e){if(signal.aborted)throw new DOMException('Render cancelled','AbortError');throw e;}
    if(signal.aborted){try{page.cleanup();}catch{}throw new DOMException('Render cancelled','AbortError');}
    const raw=page.getViewport({scale:1});
    noteSize(a.doc,a.n,{width:raw.width,height:raw.height});
    const angle=(page.rotate+a.rotation)%360;
    const original=page.getViewport({scale:1,rotation:angle});
    const width=Math.max(1,Math.round(a.width));
    const height=width*original.height/original.width;
    const cssScale=width/original.width;
    // Bound rendering resolution (not PDF source quality); zoom still gives more detail.
    const device=Math.min(window.devicePixelRatio||1,1.5,4096/Math.max(width,height),Math.sqrt(2_500_000/(width*height)));
    const v=page.getViewport({scale:Math.max(0.01,cssScale*device),rotation:angle});
    const canvas=document.createElement('canvas');canvas.width=Math.ceil(v.width);canvas.height=Math.ceil(v.height);
    canvas.style.cssText='width:100%;height:100%;display:block';
    const render=page.render({canvas,viewport:v});
    const cancel=()=>render.cancel();signal.addEventListener('abort',cancel,{once:true});
    let ok=false;
    try{
      await render.promise;
      if(signal.aborted)throw new DOMException('Render cancelled','AbortError');
      ok=true;
      return canvas;
    }finally{
      signal.removeEventListener('abort',cancel);
      if(!ok){canvas.width=0;canvas.height=0;}
      try{page.cleanup();}catch{}
    }
  }
  function clearNode(node,next=null){
    const kids=[...node.children];
    if(next)node.replaceChildren(next);else node.replaceChildren();
    for(const el of kids){
      if(el!==next&&el instanceof HTMLCanvasElement&&!cache.owns(el)){el.width=0;el.height=0;}
    }
  }
  function paint(node,args){
    let version=0,prevKey='',lastDoc=null,lastPage=0;
    async function apply(a){
      const key=pageKey(a,a.rotation);
      if(lastPage!==a.n){if(lastPage&&paperNodes.get(lastPage)===node)paperNodes.delete(lastPage);lastPage=a.n;}
      paperNodes.set(a.n,node);
      if(lastDoc===a.doc&&prevKey===key)return;
      if(lastDoc!==a.doc)clearNode(node);
      prevKey=key;lastDoc=a.doc;const id=++version;
      if(!a.doc)return;
      const cached=cache.get(key);
      if(cached){clearNode(node,cached);return;}
      try{const canvas=await cache.request(key,a,0);if(id===version)clearNode(node,canvas);else if(!cache.owns(canvas))disposeCanvas(canvas);}
      catch(e){if(id===version&&e?.name!=='RenderingCancelledException'&&e?.name!=='AbortError'){clearNode(node);node.textContent='Trang '+a.n+' · '+String(e?.message||e);}}
    }
    apply(args);return {update:apply,destroy(){version++;if(lastPage&&paperNodes.get(lastPage)===node)paperNodes.delete(lastPage);clearNode(node);}};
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
  export function getSnapshot(){
    return {title,loaded:!!pdf,page:currentPage,total:pdf?.numPages||0,rotation,zoom,displayPercent:Math.round(displayZoom*100)};
  }
  export function goPage(value){
    if(!pdf)return;
    const n=Math.min(pdf.numPages,Math.max(1,Math.trunc(Number(value)||1)));pageInput=String(n);
    host.scrollTop=Math.max(0,layout.pages[n-1].y-12);onScroll();
  }
  async function setView(nextZoom,nextRotation=rotation){
    disposeLoupeTile();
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
      if(loupePeek||(loupeOn&&(e.altKey||e.shiftKey))){
        e.preventDefault();
        setLoupeZoomLevel(stepLoupeZoom(loupeZoom,e.deltaY<0?1:-1));
        return;
      }
      if(e.ctrlKey||e.metaKey){e.preventDefault();zoomBy(e.deltaY<0?1.12:1/1.12);return}
      if(!pdf)return;e.preventDefault();const d=wheelAmount(e,scrollStep);
      if(e.shiftKey||Math.abs(e.deltaX)>Math.abs(e.deltaY)){if(host)host.scrollLeft+=d;}
      else if(overlayOn&&overlaySettings.pageStep){
        const now=performance.now();if(d&&now-wheelTime>130){wheelTime=now;goPage(currentPage+Math.sign(d));}
      }else if(host)host.scrollTop+=d;
    };
    node.addEventListener('wheel',handle,{passive:false});return {destroy(){node.removeEventListener('wheel',handle)}};
  }
  onDestroy(()=>{serial++;clearLoupeState();cache.clear();cancelAnimationFrame(sizeFrame);pdf=null;destroyTask(docTask,docAbort,docWorker);docTask=null;docAbort=null;docWorker=null;});
</script>

<svelte:window on:pointerdown={e=>{if(settingsOpen&&!e.target.closest('.opacity-pop-wrap'))settingsOpen=false;if(colorMenu&&!e.target.closest('.color-picker-wrap'))colorMenu=false;}} on:keydown={e=>{if(e.key==='Escape'){if(loupeOn||loupePeek){loupeOn=false;loupePeek=false;clearLoupeState();e.stopPropagation();return;}if(settingsOpen||colorMenu){settingsOpen=false;colorMenu=false;e.stopPropagation();}}}} on:blur={()=>{settingsOpen=false;colorMenu=false;loupePeek=false;if(!loupeOn)clearLoupeState();}}/>
<section class="pdf-pane" aria-label="Khung PDF">
  <header inert={!!editTarget||overlayBusy}>
    <strong title={title}>{title||'PDF'}</strong>
    {#if openPdfStatus.sheetDone}
      <span class="sheet-done-badge" title={'Tab “'+openPdfStatus.matchedSheet.name+'” trên '+(isLiveSheet?'Google Sheet':'Excel')+' đang màu đen (đã xong)'}>✓ Tab đen · Đã xong</span>
    {/if}
    <div class="pdf-tools">
      <button type="button" class="loupe-btn" class:pressed={loupeOn} disabled={!pdf||overlayBusy} aria-pressed={loupeOn}
        title="Kính lúp soi nhanh vùng mờ (bấm để bật/tắt, hoặc nhấn giữ Chuột phải trực tiếp trên trang PDF)"
        on:click={toggleLoupe}>
        <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <circle cx="7" cy="7" r="4.5"/>
          <path d="M10.4 10.4L14 14"/>
          <path d="M5.2 7H8.8M7 5.2V8.8"/>
        </svg>
        <span>Kính lúp</span>
      </button>
      {#if loupeOn}
        <div class="loupe-zooms" role="group" aria-label="Độ phóng kính lúp">
          {#each [2,3,4] as factor}
            <button type="button" class="loupe-zoom-chip" class:active={Math.abs(loupeZoom-factor)<0.01} on:click={()=>setLoupeZoomLevel(factor)}>{factor}×</button>
          {/each}
        </div>
      {/if}
      <button class="rotate-btn" disabled={!pdf||overlayBusy} title="Xoay PDF theo chiều kim đồng hồ 90°" aria-label="Xoay PDF theo chiều kim đồng hồ 90°" on:click={rotate}>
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
        bind:open={zoomMenu}
        onopen={()=>{settingsOpen=false;colorMenu=false;colMenu=false;}}
        onchange={pct=>setView(pct/100)}
      />
    </div>
  </header>
  <div class="overlay-bar" aria-label="Cấu hình chữ nổi PDF" inert={!!editTarget||overlayBusy}>
    <div class="bar-group" role="group" aria-label="Nguồn chữ nổi">
      <button type="button" class="overlay-toggle-btn" aria-pressed={overlayOn} disabled={overlayBusy||!canOverlay} title={canOverlay?'Hiện/ẩn nội dung Excel cạnh bản scan ('+keyText('overlayToggle')+')':'Mở cả Excel và PDF để bật chữ nổi'} on:click={ontoggleoverlay}>
        <span class="toggle-dot" aria-hidden="true"></span><span>Chữ nổi</span>
      </button>
      <ColumnPicker
        column={overlaySettings.column}
        selectedColumns={overlaySettings.columns}
        maxCol={overlayMaxCol}
        headings={columnHeadings}
        bind:open={colMenu}
        onopen={()=>{settingsOpen=false;colorMenu=false;zoomMenu=false;}}
        onchange={onoverlaychange}
      />
      <label title="Hàng Excel của văn bản đầu tiên, dùng cho mọi hồ sơ"><span>Hàng đầu</span><input class="row-input" aria-label="Hàng Excel ứng với trang 1" type="number" min="-100000" max="100000" value={overlaySettings.firstRow} on:change={e=>onoverlaychange({firstRow:e.currentTarget.value})}/></label>
    </div>
    {#if overlayOn}
    <div class="bar-group" role="group" aria-label="Hiển thị chữ nổi">
      <SelectMenu size="sm" width="124px" ariaLabel="Kiểu hiện chữ" title="Nổi trên trang: chữ nằm trên bản scan. Bảng dò: chữ nằm dưới, không che bản scan." value={overlaySettings.view} options={VIEWS} onchange={view=>onoverlaychange({view})}/>
      {#if !panelView}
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
      {/if}
      <div class="opacity-pop-wrap">
        <button type="button" class:pressed={settingsOpen} aria-expanded={settingsOpen} aria-haspopup="dialog" on:click={toggleSettings}>Tùy chỉnh {settingsOpen?'▴':'▾'}</button>
        {#if settingsOpen}<div class="overlay-settings" class:align-right={settingsRight} role="dialog" aria-label="Tùy chỉnh chữ nổi" inert={!!editTarget||overlayBusy}>
          <h3>Hiển thị</h3>
          {#each panelView?SLIDERS.slice(0,1):SLIDERS as [key,label,min,max,unit]}
            <label class="pop-slider"><span>{label}</span><input aria-label={label} type="range" {min} {max} value={overlaySettings[key]} on:input={e=>onoverlaychange({[key]:Number(e.currentTarget.value)})}/><output>{overlaySettings[key]}{unit}</output></label>
          {/each}
          {#if !panelView}
          <label class="pop-slider"><span class="with-check"><input type="checkbox" aria-label="Nền trắng sau chữ" checked={overlaySettings.backgroundEnabled} on:change={()=>onoverlaychange({backgroundEnabled:!overlaySettings.backgroundEnabled})}/> Nền trắng</span><input aria-label="Độ trắng nền chữ" type="range" min="0" max="100" value={overlaySettings.backgroundOpacity} disabled={!overlaySettings.backgroundEnabled} on:input={e=>onoverlaychange({backgroundOpacity:Number(e.currentTarget.value)})}/><output>{overlaySettings.backgroundOpacity}%</output></label>
          {/if}
          <label class="check"><input type="checkbox" checked={overlaySettings.labels} on:change={e=>onoverlaychange({labels:e.currentTarget.checked})}/> {panelView?'Hiện địa chỉ ô':'Hiện tên cột và địa chỉ ô'}</label>
          <label class="check"><input type="checkbox" checked={overlaySettings.pageStep} on:change={e=>onoverlaychange({pageStep:e.currentTarget.checked})}/> Lăn chuột chuyển từng trang</label>
          {#if !panelView}
          <h3>Vị trí chữ</h3>
          <div class="pop-row"><span>Khi kéo ✥</span><SelectMenu size="sm" width="150px" ariaLabel="Kiểu kéo chữ nổi" value={overlaySettings.dragMode} options={DRAG_MODES} onchange={dragMode=>onoverlaychange({dragMode})}/></div>
          <div class="pop-row"><span>Bám theo</span><SelectMenu size="sm" width="150px" ariaLabel="Chữ bám theo" value={overlaySettings.anchor} options={ANCHORS} onchange={anchor=>onoverlaychange({anchor})}/></div>
          <div class="pop-actions">
            <button type="button" aria-haspopup="dialog" on:click={()=>{settingsOpen=false;onpresets();}}>Vị trí đã lưu…</button>
            <button type="button" disabled={!Object.keys(overlaySettings.positions).length} title="Bỏ các vị trí đã kéo, xếp chữ lại từ đầu trang" on:click={()=>onoverlaychange({positions:{}})}>Xếp lại từ đầu</button>
          </div>
          {/if}
          <button type="button" class="pop-reset" title="Giữ nguyên cột, hàng và vị trí chữ" on:click={()=>onoverlaychange(DISPLAY_DEFAULTS)}>Hiển thị mặc định</button>
        </div>{/if}
      </div>
    </div>
    {/if}
  </div>
  {#if overlayOn}
    <div class="overlay-status" class:warn={!overlay.ready}>
      {#if editTarget}
        <strong>Đang sửa {editTarget.address} · trang {editTarget.page}</strong>
        <button disabled={saving} on:click={onapply}>Nhận sửa</button><button disabled={saving} on:click={oncancel}>Hủy (Esc)</button>
        {#if editError}<span role="alert">{editError}</span>{/if}
      {:else}
        <div class="row-match" role="group" aria-label="Hàng Excel của trang đang xem">
          <span>Trang <b>{currentPage}</b> ↔ hàng</span>
          <button type="button" aria-label="Lùi một hàng từ trang này" disabled={!canMatch} title={'Trang này vẫn thuộc hàng trên (văn bản nhiều trang). Các trang sau dời theo · '+keyText('overlayRowDec')} on:click={()=>onrow(overlay.row-1)}>−</button>
          <input class="row-input" aria-label="Hàng Excel khớp với trang này" title="Gõ số hàng Excel của trang đang xem rồi nhấn Enter" type="text" inputmode="numeric" disabled={!canMatch} value={overlay.row??''} on:change={commitRow} on:keydown={e=>{if(e.key==='Enter')e.currentTarget.blur();}}/>
          <button type="button" aria-label="Tiến một hàng từ trang này" disabled={!canMatch} title={'Trang này thuộc hàng dưới. Các trang sau dời theo · '+keyText('overlayRowInc')} on:click={()=>onrow(overlay.row+1)}>+</button>
        </div>
        <button type="button" disabled={!canMatch} title="Cuộn PDF tới trang khớp với ô đang chọn bên Excel" on:click={onlocate}>Tới hàng đang chọn</button>
        {#if shiftCount}<button type="button" title="Đưa về cách tính ban đầu: mỗi trang một hàng" on:click={onresetrows}>Bỏ {shiftCount} chỗ chỉnh hàng</button>{/if}
        <span class="note" title={overlay.warning||overlay.reason}>{overlay.ready?overlay.warning:overlay.reason}</span>
      {/if}
    </div>
  {/if}
  <div class="pdf-stage" class:overlay-active={overlayOn&&!panelView} bind:this={stageEl} use:wheel>
  <!-- svelte-ignore a11y_no_noninteractive_tabindex -->
  <div class="viewport" class:editing={!!editTarget} class:loupe-active={loupeActive} bind:this={host} use:resize on:scroll={onScroll}
    on:pointerdown={loupePointerDown} on:pointermove={e=>{if(loupeActive)updateLoupeFromPoint(e.clientX,e.clientY);else lastPointer={clientX:e.clientX,clientY:e.clientY};}}
    on:pointerup={loupePointerUp} on:pointercancel={loupePointerUp} on:lostpointercapture={loupePointerUp}
    on:pointerleave={()=>{if(!loupePeek)loupePos=null;}} on:contextmenu={e=>{if(pdf&&!editTarget&&!overlayBusy&&!e.target?.closest?.('.inline-editor'))e.preventDefault();}}
    tabindex="0" role="region" aria-label="Trang PDF">
    {#if pdf}
      <div class="surface" style:width={layout.width+'px'} style:height={surfaceHeight+'px'}>
        {#each visible as p (p.n)}
          <div class="paper" aria-label={'Trang '+p.n} style:left={(layout.width-p.width)/2+'px'} style:top={p.y+'px'} style:width={p.width+'px'} style:height={p.height+'px'} style:opacity={scanOpacity}
            use:paint={{doc:pdf,n:p.n,width:p.width,height:p.height,rotation}}></div>
          {#if overlayOn&&!panelView&&overlaySnapshot&&overlaySettings.anchor==='page'}
            <div class="page-layer" style:left={(layout.width-p.width)/2+'px'} style:top={p.y+'px'} style:width={p.width+'px'} style:height={p.height+'px'}>
              <PageOverlay cells={overlayCells(overlaySnapshot,{page:p.n,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={p.n} blocked={overlayBusy} {editTarget} {draft} {saving} error={editError} {highlightColor} onmove={onmoveoverlay} onedit={onoverlayedit} onhighlight={onoverlayhighlight} {ondraft} {onapply} {oncancel}/>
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
  {#if overlayOn&&!panelView&&overlaySnapshot&&pdf&&overlaySettings.anchor==='screen'}
    <div class="screen-layer">
      <PageOverlay cells={overlayCells(overlaySnapshot,{page:editTarget?.page||currentPage,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={editTarget?.page||currentPage} blocked={overlayBusy} {editTarget} {draft} {saving} error={editError} {highlightColor} onmove={onmoveoverlay} onedit={onoverlayedit} onhighlight={onoverlayhighlight} {ondraft} {onapply} {oncancel}/>
    </div>
  {/if}
  {#if overlayOn&&panelView&&overlaySnapshot&&pdf}
    <OverlayPanel cells={overlayCells(overlaySnapshot,{page:panelPage,total:pdf.numPages},overlaySettings)} settings={overlaySettings} page={panelPage} reason={overlay.reason} blocked={overlayBusy} {editTarget} {draft} {saving} error={editError} {highlightColor} onedit={onoverlayedit} onhighlight={onoverlayhighlight} {ondraft} {onapply} {oncancel}/>
  {/if}
  {#if loupeActive&&loupePos}
    <div class="loupe-lens" aria-hidden="true" style:left={loupePos.left+'px'} style:top={loupePos.top+'px'} style:width={LOUPE_WIDTH+'px'} style:height={LOUPE_HEIGHT+'px'}>
      <canvas bind:this={loupeCanvas}></canvas>
      <span class="loupe-cross"></span>
      <div class="loupe-badge">Trang {loupePos.page.n} · {loupeZoom}× · {loupePeek?'Lăn chuột đổi độ phóng':'Esc tắt'}</div>
    </div>
  {/if}
  {#if loading||issue}<aside role="status">{issue||'Đang mở PDF…'}</aside>{/if}
  </div>
  <footer class="pdf-foot" aria-label="Phân trang và danh sách PDF" inert={!!editTarget||overlayBusy}>
    <div class="pdf-pager">
      <button aria-label="Trang PDF trước" title={'Trang trước ('+pageKeys.pdfPrev.replace('Mod','Ctrl')+')'} disabled={!pdf||currentPage<=1} on:click={()=>goPage(currentPage-1)}>‹</button>
      <input aria-label="Đi đến trang PDF" type="text" inputmode="numeric" bind:value={pageInput}
        on:focus={()=>pageTyping=true} on:blur={()=>{if(pageTyping){goPage(pageInput);pageTyping=false}}}
        on:keydown={e=>{if(e.key==='Enter'){goPage(pageInput);e.currentTarget.blur()}}} disabled={!pdf}/>
      <span>/ {pdf?.numPages||0}</span>
      <button aria-label="Trang PDF sau" title={'Trang sau ('+pageKeys.pdfNext.replace('Mod','Ctrl')+')'} disabled={!pdf||currentPage>=pdf.numPages} on:click={()=>goPage(currentPage+1)}>›</button>
    </div>
    <i class="foot-sep" aria-hidden="true"></i>
    <PdfFileTabs
      bind:this={fileTabs}
      {folderName}
      entries={folderEntries}
      activeId={activeFolderEntryId}
      loadingId={loadingEntryId}
      {autoMatchSheet}
      {hasExcel}
      {sheets}
      {isLiveSheet}
      disabled={overlayBusy}
      {onopenfolder}
      onrefresh={onrefreshfolder}
      onselect={onselectentry}
      {ontoggleautomatch}
      {ontoggledone}
    />
  </footer>
</section>
<style>
.pdf-pane{display:flex;flex-direction:column;height:100%;min-width:0;position:relative;background:#eef1f3}
header{position:relative;z-index:7;display:flex;gap:7px;align-items:center;padding:6px 8px;background:#f7f9fa;border-bottom:1px solid #cfd8dd;min-height:36px;box-sizing:border-box}
strong{font-weight:650;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#225b83;flex:1;min-width:0}
.sheet-done-badge{flex:none;display:inline-flex;align-items:center;padding:2px 8px;border-radius:999px;background:#e5e7eb;border:1px solid #9ca3af;color:#111827;font-size:11px;font-weight:600;white-space:nowrap}
.pdf-tools{margin-left:auto;display:flex;align-items:center;gap:6px;flex:none}
.loupe-btn{display:inline-flex;align-items:center;gap:4px}
.loupe-btn.pressed{background:#dbeafe;border-color:#60a5fa;color:#1d4ed8;font-weight:600}
.loupe-zooms{display:inline-flex;align-items:center;border:1px solid #cbd5de;border-radius:4px;overflow:hidden;background:#fff}
.loupe-zoom-chip{border:0;border-right:1px solid #dce3ea;border-radius:0;height:25px;padding:0 6px;font-size:11px;font-weight:600;color:#425666;background:transparent}
.loupe-zoom-chip:last-child{border-right:0}
.loupe-zoom-chip.active{background:#1d4ed8;color:#fff}
.rotate-btn{display:inline-flex;align-items:center;gap:4px}
.pdf-foot{display:flex;gap:6px;align-items:center;justify-content:flex-start;padding:3px 6px;background:#f7f9fa;border-top:1px solid #cfd8dd;min-height:34px;min-width:0;box-sizing:border-box;flex:none;font-size:13px;color:inherit}
.pdf-pager{display:inline-flex;gap:4px;align-items:center;flex:none}
.pdf-pager button{height:26px;width:22px;padding:0}
.pdf-pager input{width:3.4em;height:26px;text-align:center;box-sizing:border-box}
.pdf-pager span{white-space:nowrap;font-variant-numeric:tabular-nums;font-size:12px;color:#4a6070}
.foot-sep{display:block;width:1px;height:20px;background:#cfd8dd;flex:none}
.pdf-stage{position:relative;flex:1;min-height:0;display:flex;flex-direction:column;overflow:hidden;background:#eef1f3}.pdf-stage.overlay-active{background:#fff}
.viewport{overflow-anchor:none;overflow:auto;flex:1;min-height:0;position:relative;overscroll-behavior:contain;scrollbar-gutter:stable}
.viewport.loupe-active{cursor:crosshair}
.loupe-lens{position:absolute;z-index:8;pointer-events:none;border-radius:10px;border:2px solid #2563eb;box-shadow:0 14px 32px #0f172a47,0 0 0 1px #ffffffaa;overflow:hidden;background:#eef1f3}
.loupe-lens canvas{width:100%;height:100%;display:block}
.loupe-cross{position:absolute;left:50%;top:50%;width:18px;height:18px;transform:translate(-50%,-50%);pointer-events:none}
.loupe-cross::before,.loupe-cross::after{content:"";position:absolute;background:#2563eb99}
.loupe-cross::before{left:0;right:0;top:50%;height:1px;transform:translateY(-50%)}
.loupe-cross::after{top:0;bottom:0;left:50%;width:1px;transform:translateX(-50%)}
.loupe-badge{position:absolute;left:6px;bottom:6px;padding:2px 7px;border-radius:999px;background:#0f172acc;color:#f8fafc;font:600 10.5px/1.3 system-ui,sans-serif;letter-spacing:.01em;white-space:nowrap}
.surface{position:relative;margin:0 auto}.paper{position:absolute;background:white;box-shadow:0 1px 4px #41546735;overflow:hidden}
.empty{display:grid;place-content:center;justify-items:center;text-align:center;height:100%;color:#536979}.empty b{font-size:20px;letter-spacing:.06em;color:#325b75}.empty p{font-size:16px;margin:.8em 0 .4em}
.empty-folder-cta{margin-top:12px;padding:5px 12px;color:#24577c}
aside{position:absolute;bottom:8px;left:8px;z-index:4;padding:5px 10px;background:#fff8da;border:1px solid #dfce9c;border-radius:4px}
.overlay-bar{position:relative;z-index:6;display:flex;align-items:center;flex-wrap:wrap;gap:5px;padding:4px 7px;background:#f8fafc;border-bottom:1px solid #dce3ea;flex:none}
.bar-group{display:inline-flex;align-items:center;flex-wrap:wrap;gap:4px;padding:2px 4px;background:#f2f6f9;border:1px solid #dde5ec;border-radius:5px}
.bar-group label{display:flex;align-items:center;gap:4px;font-size:12px;color:#425666}
.overlay-bar button,.overlay-bar input.row-input{height:26px;box-sizing:border-box;font-size:12px}
.overlay-bar button{padding:0 8px}
.overlay-bar input.row-input{width:48px;text-align:center;padding:0 4px}
.overlay-toggle-btn{display:inline-flex;align-items:center;gap:5px}
.toggle-dot{width:7px;height:7px;border-radius:50%;background:#96a8b6;flex:none}
.overlay-toggle-btn[aria-pressed="true"] .toggle-dot{background:#248a5b}
.overlay-toggle-btn[aria-pressed="true"],.opacity-pop-wrap button.pressed,.color-tool.pressed{background:#e2f0e8;border-color:#9dbdad;color:#235d49;font-weight:600}
.color-picker-wrap{position:relative;display:inline-flex;align-items:center}
.overlay-bar .color-tool{width:27px;padding:0;display:inline-flex;align-items:center;justify-content:center}
.opacity-pop-wrap{position:relative;display:inline-flex;align-items:center}
.overlay-settings{position:absolute;top:calc(100% + 5px);left:0;z-index:25;display:grid;gap:8px;width:min(300px,86vw);padding:10px 12px;background:#fff;border:1px solid #bbcbd8;border-radius:7px;box-shadow:0 8px 24px #1c283e26}
.overlay-settings.align-right{left:auto;right:0}
.overlay-settings label.pop-slider{display:grid;grid-template-columns:96px 1fr 40px;align-items:center;gap:8px;font-size:12px}
.overlay-settings input[type=range]{width:100%;accent-color:#467b65;padding:0;border:0;background:transparent}
.overlay-settings output{text-align:right;color:#466052;font-variant-numeric:tabular-nums}
.pop-actions{display:flex;align-items:center;flex-wrap:wrap;gap:8px 12px;}
.overlay-settings .check{display:flex;align-items:center;gap:4px;font-size:12px}
.overlay-settings .check input{width:auto;margin:0}
.pop-actions button{flex:1}.pop-reset{justify-self:start}
.overlay-settings h3{margin:2px 0 0;font-size:11px;font-weight:650;color:#52667a}.overlay-settings h3:not(:first-child){padding-top:8px;border-top:1px solid #e6edf2}
.pop-row{display:flex;align-items:center;justify-content:space-between;gap:8px;font-size:12px;color:#425666}
.with-check{display:flex;align-items:center;gap:4px}.with-check input{width:auto;margin:0}
.overlay-status{display:flex;align-items:center;gap:6px;flex-wrap:wrap;background:#edf5f0;color:#2f5140;padding:3px 7px;font-size:12px;line-height:1.35;border-bottom:1px solid #d3e3d9;flex:none}.overlay-status strong{flex:none;color:inherit}.overlay-status.warn{background:#fff3df;color:#7a4c14}
.overlay-status button{height:24px;padding:0 8px;font-size:12px}
.row-match{display:inline-flex;align-items:center;gap:3px}.row-match span{margin-right:3px;white-space:nowrap}.row-match b{display:inline-block;min-width:1.4em;text-align:center}.row-match button{width:24px;padding:0;font-size:15px;line-height:1}
.row-match .row-input{width:46px;height:24px;box-sizing:border-box;padding:0 3px;text-align:center;font-size:13px;font-weight:650}
.overlay-status .note{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#7a4c14}
.page-layer{position:absolute;pointer-events:none;z-index:2;overflow:hidden}
.viewport.editing{overflow:hidden}.screen-layer{position:absolute;inset:0 14px 0 0;pointer-events:none;z-index:3;overflow:hidden}
</style>

