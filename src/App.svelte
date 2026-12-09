<script>
  import {onMount, tick} from 'svelte';
  import ExcelPane from './lib/ExcelPane.svelte';
  import PdfPane from './lib/PdfPane.svelte';
  import SheetTabs from './lib/SheetTabs.svelte';
  import OverlayPresets from './lib/OverlayPresets.svelte';
  import GoogleSheetDialog from './lib/GoogleSheetDialog.svelte';
  import {choose,readExcel,saveExcel,closeFile,reopen,rememberDocument,restoreDocuments} from './lib/files.js';
  import {rememberRecentSheet} from './lib/gsheet-url.js';
  import {loadRememberedDocuments} from './lib/restore-files.js';
  import {defaultOverlay,normalizeOverlay,overlayTarget,assertOverlayEdit} from './lib/text-overlay.js';
  import {chord,defaultKeys,validShortcut,isPdfPageAction,normalizeKeymap,shortcutAction,stepValue} from './lib/keys.js';
  import {normalizePaneMode,paneVisible,showPaneMode,hidePaneMode,paneColumn,paneSize} from './lib/pane-layout.js';
  let excel, pdf, excelFile=null, pdfFile=null, state={}, busy=false, status='Mở Excel và PDF để bắt đầu đối chiếu.';
  let split=50, swapped=false, steps={excel:80,pdf:160}, keymap={...defaultKeys}, editTools=true;
  let overlayOn=false, overlaySettings={...defaultOverlay}, overlaySnapshot=null, pageInfo={page:0,total:0};
  let overlayEditTarget=null, overlayDraft='', overlayError='', overlaySaving=false;
  let paneMode='both', excelSlot, pdfSlot;
  let restoreNotice='';
  let parked={excel:{width:600,height:600},pdf:{width:600,height:600}};
  $: excelVisible=paneVisible(paneMode,'excel');
  $: pdfVisible=paneVisible(paneMode,'pdf');
  function setPaneMode(next){
    next=normalizePaneMode(next);
    if(next===paneMode||overlayEditTarget)return;
    // Preserve actual geometry of a pane before hiding it. It remains mounted
    // (including worker, scroll position, selection and dirty workbook).
    parked={
      excel:paneVisible(paneMode,'excel')?paneSize(excelSlot?.getBoundingClientRect(),parked.excel):parked.excel,
      pdf:paneVisible(paneMode,'pdf')?paneSize(pdfSlot?.getBoundingClientRect(),parked.pdf):parked.pdf
    };
    paneMode=next;remember();
  }
  async function togglePane(kind){
    if(busy||overlayEditTarget)return;
    if(paneVisible(paneMode,kind)){
      if(kind==='excel'&&state.editing){tell('Nhận hoặc hủy ô Excel đang sửa trước khi ẩn khung.');return;}
      setPaneMode(hidePaneMode(paneMode,kind));
    }else{
      setPaneMode(showPaneMode(paneMode,kind));
      await tick();
      if(!(kind==='excel'?excelFile:pdfFile))await open(kind);
    }
  }
  function revealPane(kind){setPaneMode(showPaneMode(paneMode,kind));}
  $: overlay=overlayTarget(overlaySnapshot,pageInfo,overlaySettings);
  function changeOverlay(patch){overlaySettings=normalizeOverlay({...overlaySettings,...patch});return remember();}
  function toggleOverlay(){overlayOn=!overlayOn;if(overlayOn)revealPane('pdf');}
  function moveOverlay(positions){
    const saved=changeOverlay({positions:{...overlaySettings.positions,...positions}});
    tell(saved?'Đã lưu bố cục chữ nổi theo cột.':'Đã di chuyển chữ; không lưu được cài đặt vị trí trên máy.');
  }
  function openOverlayEdit(target){
    if(!pdfVisible||!overlayOn||!target?.editable||busy||overlayEditTarget||dialogOpen())return;
    try{assertOverlayEdit(target,overlaySnapshot);}catch(e){error(e);return;}
    overlayEditTarget=target;overlayDraft=target.raw;overlayError='';
  }
  function cancelOverlayEdit(){if(!overlaySaving){overlayEditTarget=null;overlayError='';overlayDraft='';}}
  async function saveOverlayEdit(){
    if(overlaySaving||!overlayEditTarget)return false;
    overlaySaving=true;overlayError='';const target=overlayEditTarget;
    try{await excel.editOverlayCell(target,overlayDraft);overlayEditTarget=null;tell('Đã sửa '+target.sheet+' · '+target.address+' ↔ trang '+target.page+(excelFile?.liveSync?' (đã đồng bộ Google Sheet).':' (Ctrl+S để lưu Excel).'));return true;}
    catch(e){overlayError=String(e?.message||e);return false;}finally{overlaySaving=false;}
  }
  async function saveInlineAndFile(copy=false){if(await saveOverlayEdit())await run(()=>save(copy));}
  let enterDown=false;
  $: liveSyncState=state.syncState||{status:'synced',pending:0,error:''};
  $: unsaved=excelFile?.liveSync?(liveSyncState.pending>0||!!overlayEditTarget):(!!state.dirty||!!overlayEditTarget);
  let container, prefs, leave, help, about, gsheetDialog, menu=false, dirtyChoice, recording='', draft={}, keyIssue='', dragging=false;
  const labels={excelUp:'Cuộn Excel lên',excelDown:'Cuộn Excel xuống',pdfUp:'Cuộn PDF lên',pdfDown:'Cuộn PDF xuống',pdfPrev:'PDF: trang trước',pdfNext:'PDF: trang sau',pdfFirst:'PDF: trang đầu',pdfLast:'PDF: trang cuối'};
  const apple=/Mac|iPhone|iPad/.test(navigator.platform||'');
  const mod=apple?'⌘':'Ctrl';
  let windowApi, closeListener, closing=false, alive=true, nativeFullscreen=false;
  let marksDialog, marks=[];
  let positionPresets;
  function showPositionPresets(){
    menu=false;
    if(busy||overlayEditTarget||state.editing)return;
    positionPresets.open(overlaySettings);
  }
  const tell=message=>{status=String(message)};
  function error(e){tell(e?.message||e)}
  function remember(){try{localStorage.setItem('doi-chieu.view.v5',JSON.stringify({steps,keymap,split,swapped,editTools,enterDown,overlaySettings,paneMode}));return true;}catch{return false;}}
  function readable(s){return s.split('+').map(key=>({Mod:mod,Alt:apple?'⌥':'Alt',Space:'Space',Plus:'[+]',ArrowUp:'↑',ArrowDown:'↓',ArrowLeft:'←',ArrowRight:'→'})[key]||key).join('+')}
  function adjust(kind,input){const n=stepValue(input.value,steps[kind]);steps={...steps,[kind]:n};input.value=n;remember()}
  function dialogOpen(){return !!document.querySelector('dialog[open]')}
  function show(d){menu=false;if(!d.open)d.showModal()}
  function showKeys(){draft={...keymap};recording='';keyIssue='';show(prefs)}
  function acceptKeys(){keymap={...draft};remember();prefs.close();excel?.focusGrid()}
  function useSinglePageKeys(){
    recording='';
    if(Object.entries(draft).some(([id,key])=>!['pdfPrev','pdfNext'].includes(id)&&['F7','F8'].includes(key))){
      keyIssue='F7 hoặc F8 đang dùng cho lệnh khác. Chọn phím khác hoặc đổi lệnh đang dùng trước.';return;
    }
    draft={...draft,pdfPrev:'F7',pdfNext:'F8'};keyIssue='';
  }
  function chooseLeave(action){if(!unsaved&&!excel?.hasPendingChanges?.())return Promise.resolve('discard');
    return new Promise(resolve=>{dirtyChoice={action,resolve};show(leave)})}
  function decide(value){leave.close();const saved=dirtyChoice;dirtyChoice=null;saved?.resolve(value)}
  async function save(copy=false){
    if(!excelFile)return false;
    if(excelFile.liveSync){
      if(copy){tell('Google Sheet tự đồng bộ trực tiếp, không lưu bản sao cục bộ.');return false;}
      await excel.retryGoogleSync();
      tell('Đã đồng bộ Google Sheet '+excelFile.name+'.');
      return true;
    }
    const bytes=await excel.exportBytes();
    try {
      const result=await saveExcel(excelFile,bytes,copy);
      if(!result){tell('Đã hủy lưu.');return false}
      if(!copy)await excel.markSaved();
      tell((copy?'Đã lưu bản sao ':'Đã lưu file gốc ')+result.name+(result.backup?' · Đã tạo bản sao lưu.':''));
      return true;
    }finally{excel.finishExport?.()}
  }
  async function guard(action){
    const answer=await chooseLeave(action);
    if(answer==='cancel')return false;
    if(answer==='save')return save(false);
    return true;
  }
  async function run(fn){
    menu=false;if(busy||overlayEditTarget)return;
    busy=true;try{await fn()}catch(e){error(e)}finally{busy=false}
  }
  async function loadFile(kind,file){
    if(kind==='excel'){
      const bytes=await readExcel(file.id);
      await excel.load(bytes,file.name);
      excelFile=file;tell('Đã mở '+file.name);
    }else{await pdf.load(file);pdfFile=file;}
  }
  async function restoreLastFiles(){
    await run(async()=>{
      try{
        const result=await loadRememberedDocuments({restore:restoreDocuments,load:loadFile,close:closeFile});
        // Keep the saved pane layout, unless its only visible file could not open.
        if(result.loaded.length&&!result.loaded.some(kind=>paneVisible(paneMode,kind)))revealPane(result.loaded[0]);
        restoreNotice=result.warnings.length?result.warnings.join(' ')+' Hãy chọn lại tệp bằng nút Mở/Đổi Excel hoặc PDF.':'';
        if(result.loaded.length)tell('Đã mở lại tệp lần trước: '+result.loaded.map(kind=>kind==='excel'?excelFile.name:pdfFile.name).join(' · '));
        else if(restoreNotice)tell('Không mở lại được tệp lần trước. Hãy chọn tệp để tiếp tục.');
      }catch(e){
        restoreNotice='Không khôi phục được tệp lần trước: '+String(e?.message||e)+'. Bạn vẫn có thể chọn tệp để mở.';
        tell(restoreNotice);
      }
    });
  }
  async function openGoogleSheet(url){
    if(busy||overlayEditTarget)return false;
    menu=false;
    busy=true;
    let opened=false;
    try{
      const old=excelFile;
      if(!(await guard('mở Google Sheet')))return false;
      const loaded=await excel.loadGoogleSheet(url);
      excelFile={...loaded,kind:'gsheet'};
      rememberRecentSheet(localStorage,loaded);
      revealPane('excel');
      marks=[];
      if(old&&!old.liveSync)await closeFile(old).catch(()=>{});
      tell('Đã mở Google Sheet '+loaded.name+' (đồng bộ realtime).');
      opened=true;
    }catch(e){
      error(e);
      throw e;
    }finally{
      busy=false;
    }
    if(opened){await tick();excel.focusGrid();}
    return opened;
  }
  async function open(kind,reload=false) {
    let focusExcel=false;
    await run(async()=>{
      const old=kind==='excel'?excelFile:pdfFile;
      if(reload&&!old)return;
      if(kind==='excel'&&reload&&old?.liveSync){
        if(!(await guard('tải lại Google Sheet')))return;
        await excel.reloadGoogleSheet();
        focusExcel=true;
        return;
      }
      if(kind==='excel'&&!(await guard(reload?'tải lại Excel':'đổi Excel')))return;
      const file=reload?await reopen(old):await choose(kind);
      if(!file)return;
      try{
        await loadFile(kind,file);focusExcel=kind==='excel';
      }catch(e){await closeFile(file).catch(()=>{});throw e}
      revealPane(kind);
      marks=[];
      if(old&&!old.liveSync)await closeFile(old).catch(()=>{});
      try{await rememberDocument(file);}
      catch(e){restoreNotice='Đã mở tệp nhưng chưa nhớ được cho lần sau: '+String(e?.message||e);}
    });
    if(focusExcel){await tick();excel.focusGrid();}
  }
  function addMark(){
    menu=false;
    const location=excel?.getLocation(), page=pdf?.currentNumber();
    if(!location||!page)return;
    if(!marks.some(m=>m.sheetId===location.sheetId&&m.cell===location.cell&&m.page===page))
      marks=[...marks,{...location,page}];
    tell('Đã ghim '+location.sheet+' · '+location.cell+' ↔ trang '+page);
  }
  async function visitMark(m){
    try{await excel.goToLocation(m);pdf.goPage(m.page);marksDialog.close();excel.focusGrid();
      tell('Đã đến '+m.sheet+' · '+m.cell+' ↔ trang '+m.page)}catch(e){error(e);markError=String(e?.message||e)}
  }
  let markError='';
  async function fullscreen(){
    menu=false;
    try{
      const w=(await import('@tauri-apps/api/window')).getCurrentWindow();nativeFullscreen=!await w.isFullscreen();await w.setFullscreen(nativeFullscreen);
    }catch(e){error(e)}
  }
  function reset(){
    overlayOn=false;setPaneMode('both');overlaySettings={...defaultOverlay};swapped=false;split=50;steps={excel:80,pdf:160};
    excel?.resetView();pdf?.resetView();remember();menu=false;
  }
  function moveSplitter(e){
    if(!dragging)return;
    const b=container.getBoundingClientRect();
    split=Math.max(18,Math.min(82,100*(e.clientX-b.left)/b.width));
  }
  function endSplit(){if(dragging){dragging=false;remember()}}
  function toggleTools(){editTools=!editTools;excel?.setEditTools(editTools);remember();menu=false}
  function menuAction(fn){menu=false;fn()}
  async function findExcel(replace=false){if(!excelFile||busy||overlayEditTarget)return;revealPane('excel');await tick();await excel.find(replace);}
  function inputFocus(node){return !!node?.closest?.('input,textarea,select,[contenteditable]:not([contenteditable="false"]),[role="textbox"]')}
  function handleKey(e){
    if(e.isComposing||e.keyCode===229)return;
    const code=chord(e);
    if(prefs?.open&&recording){
      if(!code)return;
      e.preventDefault();e.stopPropagation();
      if(code==='Escape'&&!isPdfPageAction(recording)){recording='';return}
      if(Object.entries(draft).some(([k,v])=>k!==recording&&v===code)){
        keyIssue='Phím này đã gán cho lệnh khác. Chọn phím khác hoặc đổi lệnh đang dùng trước.';return;
      }
      if(!validShortcut(recording,code)){
        keyIssue='Lệnh cuộn cần phím F hoặc tổ hợp có Ctrl/Alt. Các lệnh chuyển trang PDF nhận phím đơn và tổ hợp tùy chọn.';return;
      }
      draft={...draft,[recording]:code};recording='';keyIssue='';return;
    }
    if(overlayEditTarget){
      if(code==='Mod+S'||code==='Mod+Shift+S'){e.preventDefault();e.stopPropagation();saveInlineAndFile(code==='Mod+Shift+S');}
      else if(code==='Escape'){e.preventDefault();e.stopPropagation();cancelOverlayEdit();}
      return;
    }
    if(dialogOpen())return;
    const input=inputFocus(e.target);
    const protectedFocus=!!e.target?.closest?.('.excel-slot,.sheet-switch,[role="tablist"],.cell-tools,.menulist,button,a[href],[role="button"]');
    const scrollKey=shortcutAction(e,keymap,{input,busy,editing:state.editing,pdfVisible,pdfLoaded:!!pdfFile,excelVisible,protectedFocus});
    if(scrollKey){
      const which=scrollKey.startsWith('pdf')?'pdf':'excel';
      e.preventDefault();e.stopPropagation();
      const page={pdfPrev:pageInfo.page-1,pdfNext:pageInfo.page+1,pdfFirst:1,pdfLast:pageInfo.total}[scrollKey];
      if(page!==undefined)pdf?.goPage(page);
      else if(paneVisible(paneMode,which))(which==='pdf'?pdf:excel)?.scrollByPx(steps[which]*(scrollKey.endsWith('Up')?-1:1));
      return;
    }
    if(nativeFullscreen&&!input&&e.key==='Escape'){e.preventDefault();fullscreen();return}
    if(menu&&e.key==='Escape'){menu=false;e.preventDefault();return}
    if(code==='Mod+A'&&!input&&!busy&&excelFile&&e.target?.closest?.('.excel-slot')){
      e.preventDefault();e.stopPropagation();excel.selectAll();excel.focusGrid();return;
    }
    const fn={
      'Mod+O':()=>open('excel'),'Mod+Shift+O':()=>open('pdf'),'Mod+S':()=>run(()=>save(false)),
      'Mod+Shift+S':()=>run(()=>save(true)),'Mod+F':()=>findExcel(false),'Mod+H':()=>findExcel(true),
      'Mod+G':()=>excel?.findSheet(),'F5':()=>open('excel',true),'Shift+F5':()=>open('pdf',true),
      'Mod+Shift+R':reset,'F11':fullscreen,'F1':()=>show(help)
    }[code];
    if(fn){e.preventDefault();e.stopPropagation();if(!busy)fn();}
  }
  onMount(()=>{
    try{
      const s=JSON.parse(localStorage.getItem('doi-chieu.view.v5')||'{}');
      steps={excel:stepValue(s.steps?.excel,80),pdf:stepValue(s.steps?.pdf,160)};
      keymap=normalizeKeymap(s.keymap);
      split=Math.max(18,Math.min(82,Number(s.split)||50));swapped=s.swapped===true;editTools=s.editTools!==false;enterDown=s.enterDown===true;
      overlaySettings=normalizeOverlay(s.overlaySettings);
      excel.setEditTools?.(editTools);
      setPaneMode(normalizePaneMode(s.paneMode));
    }catch{}
    document.addEventListener('keydown',handleKey,true);
    restoreLastFiles();
    (async()=>{
      try {
        const {getCurrentWindow}=await import('@tauri-apps/api/window');if(!alive)return;
        windowApi=getCurrentWindow();
        const unlisten=await windowApi.onCloseRequested(async e=>{
          e.preventDefault();if(closing||busy||dialogOpen())return;if(overlayEditTarget){tell('Nhận sửa hoặc hủy ô chữ nổi trước khi đóng.');return;}
          closing=true;busy=true;try{if(await guard('đóng ứng dụng'))await windowApi.destroy()}catch(err){error(err)}finally{closing=false;busy=false}
        });
        if(alive)closeListener=unlisten;else unlisten();
      }catch(err){error(err)}
    })();
    return ()=>{alive=false;closeListener?.();document.removeEventListener('keydown',handleKey,true)};
  });
  $: document.title=(unsaved?'● ':'')+(excelFile?.name||'Đối chiếu Excel')+' · '+(pdfFile?.name||'PDF');
</script>

<svelte:window on:blur={endSplit} on:pointerdown={e=>{if(menu&&!e.target.closest('.options'))menu=false}}/>
<main>
  <nav class="global" aria-label="Thanh công cụ chính" inert={!!overlayEditTarget}>
    {#each ['excel','pdf'] as kind}
      {@const name=kind==='excel'?'Excel':'PDF'}
      {@const file=kind==='excel'?excelFile:pdfFile}
      {@const shown=paneVisible(paneMode,kind)}
      <div class="pane-controls" class:active={shown}>
        {#if shown}
          <button class="open" on:click={()=>open(kind)} disabled={busy} title={kind==='excel'?mod+'+O':mod+'+Shift+O'}>{file?'Đổi':'Mở'} {name}…</button>
          {#if kind==='excel'}
            <button class="gsheet-btn" on:click={()=>gsheetDialog.open(excelFile?.liveSync?excelFile.url:'')} disabled={busy} title="Mở và sửa trực tiếp Google Sheet từ đường link">Mở Google Sheet…</button>
          {/if}
        {/if}
        <button class="pane-toggle" aria-pressed={shown} aria-label={(shown?'Ẩn':file?'Hiện':'Mở')+' khung '+name}
          disabled={busy||(shown&&paneMode!=='both')||(shown&&kind==='excel'&&state.editing)}
          title={shown?(paneMode!=='both'?'Phải giữ ít nhất một khung đang hiện':'Ẩn khung, giữ tài liệu đang mở'):file?'Hiện lại tài liệu đang mở':'Hiện khung và chọn tệp'}
          on:click={()=>togglePane(kind)}>{shown?'Ẩn '+name:file?'Hiện '+name:'Mở '+name+'…'}</button>
      </div>
    {/each}
    <button class="overlay-toggle" aria-pressed={overlayOn} disabled={busy||!excelFile||!pdfFile} on:click={toggleOverlay} title="Hiện chữ Excel trên ảnh PDF, cuộn ảnh bên dưới">{overlayOn?'Chữ nổi: Bật':'Chữ nổi'}</button>
    <i></i>
    {#if excelFile?.liveSync}
      <button
        class="sync-pill"
        class:syncing={liveSyncState.status==='syncing'}
        class:error={liveSyncState.status==='error'}
        disabled={busy}
        title={liveSyncState.error||'Google Sheet tự động đồng bộ hai chiều (bấm để thử đồng bộ ngay)'}
        on:click={()=>run(()=>save(false))}
      >
        {liveSyncState.status==='error'?'● Lỗi đồng bộ · Thử lại':liveSyncState.status==='syncing'?'● Đang đồng bộ…':'● Đã đồng bộ'}
      </button>
    {:else}
      <button on:click={()=>run(()=>save(false))} disabled={busy||!excelFile} title={mod+'+S'}>Lưu{unsaved?' *':''}</button><button on:click={()=>run(()=>save(true))} disabled={busy||!excelFile} title={mod+'+Shift+S'}>Lưu bản sao…</button>
    {/if}
    <i></i><button on:click={showKeys}>Phím tắt…</button>
    {#each ['excel','pdf'] as kind}
      <label>{kind==='excel'?'Excel':'PDF'} px <input aria-label={kind+' pixel mỗi nấc'} type="text" inputmode="decimal" list="px-presets" value={steps[kind]}
        on:change={e=>adjust(kind,e.currentTarget)} on:keydown={e=>{if(e.key==='Enter')e.currentTarget.blur()}}/></label>
    {/each}
    <datalist id="px-presets">{#each [20,40,80,100,160,250,400,800] as v}<option value={v}></option>{/each}</datalist>
    <div class="options"><button aria-haspopup="menu" aria-expanded={menu} on:click={()=>menu=!menu}>Tùy chọn ▾</button>
      {#if menu}<div class="menulist" role="group" aria-label="Tùy chọn">
        <button disabled={!excelFile||busy} on:click={()=>menuAction(()=>excel.findSheet())}>Tìm sheet… <kbd>{mod}+G</kbd></button>
        <button disabled={!excelFile||busy} on:click={()=>menuAction(()=>findExcel(false))}>Tìm trong Excel… <kbd>{mod}+F</kbd></button>
        <button disabled={!excelFile||busy} on:click={()=>menuAction(()=>findExcel(true))}>Thay thế… <kbd>{mod}+H</kbd></button>
        <button disabled={!excelFile||!pdfFile||busy} on:click={addMark}>Ghim ô và trang hiện tại</button>
        <button disabled={!marks.length} on:click={()=>{markError='';show(marksDialog)}}>Mốc đối chiếu ({marks.length})…</button>
        <button disabled={busy||!!state.editing} on:click={showPositionPresets}>Vị trí chữ nổi đã lưu…</button>
        <button on:click={toggleTools}>{editTools?'Ẩn':'Hiện'} thanh sửa Excel</button>
        {#if paneMode==='both'}
          <button on:click={()=>{swapped=!swapped;remember();menu=false}}>Hoán đổi hai khung</button>
          <button on:click={()=>{split=50;remember();menu=false}}>Chia đều hai khung</button>
        {/if}
        <button disabled={busy} on:click={reset}>Đặt lại bố cục và chữ nổi</button>
        <button on:click={fullscreen}>Toàn màn hình <kbd>F11</kbd></button>
        <hr/><button disabled={!excelFile||busy} on:click={()=>open('excel',true)}>Tải lại Excel <kbd>F5</kbd></button>
        <button disabled={!pdfFile||busy} on:click={()=>open('pdf',true)}>Tải lại PDF <kbd>Shift+F5</kbd></button>
        <button on:click={()=>show(help)}>Hướng dẫn <kbd>F1</kbd></button><button on:click={()=>show(about)}>Thông tin phiên bản</button>
      </div>{/if}
    </div>
    {#if pdfVisible}<button disabled={!pdfFile||busy} title="Xoay PDF theo chiều kim đồng hồ 90°" on:click={()=>pdf.rotate()}>↻ Xoay PDF</button>{/if}
    <button aria-pressed={enterDown} title="Chọn hành vi Enter khi đang sửa nội dung ô" on:click={()=>{enterDown=!enterDown;remember()}}>Enter: {enterDown?'↓ Xuống':'Ở nguyên'}</button>
  </nav>
  {#if restoreNotice}<div class="restore-notice" role="status"><span>{restoreNotice}</span><button aria-label="Đóng thông báo mở lại tệp" on:click={()=>restoreNotice=''}>Đóng</button></div>{/if}
  {#if !excelVisible}<div class="sheet-switch" inert={busy||!!overlayEditTarget}>
    <button aria-label="Tab trước" title="Tab Excel trước" disabled={!excelFile||state.sheetIndex<=0} on:click={()=>run(()=>excel.stepSheet(-1))}>‹ Trước</button>
    <SheetTabs sheets={state.sheets||[]} activeId={state.sheetId||''} disabled={!excelFile||state.frozen} reorderable={state.canReorderSheets===true} onselect={id=>excel.selectSheet(id)} onmenu={id=>excel.sheetMenu(id)} onmove={(id,index)=>excel.moveSheet(id,index)}/>
    <button title="Tìm sheet (Ctrl+G)" disabled={!excelFile||state.frozen} on:click={()=>excel.findSheet()}>{state.sheetCount?state.sheetIndex+1:0}/{state.sheetCount||0} ▾</button>
    <button aria-label="Tab sau" title="Tab Excel sau" disabled={!excelFile||state.sheetIndex>=state.sheetCount-1} on:click={()=>run(()=>excel.stepSheet(1))}>Sau ›</button>
  </div>{/if}
  <div class="panes" bind:this={container} style:grid-template-columns={paneMode==='both'?split+'fr 7px '+(100-split)+'fr':'minmax(0,1fr)'}>
    <div class="excel-slot" class:parked={!excelVisible} bind:this={excelSlot} inert={!excelVisible||busy||!!overlayEditTarget}
      style:grid-column={paneColumn(paneMode,'excel',swapped)} style:--park-width={parked.excel.width+'px'} style:--park-height={parked.excel.height+'px'}><ExcelPane bind:this={excel} scrollStep={steps.excel} {enterDown} onstate={v=>{state=v;if(v.status)tell(v.status)}} onoverlay={v=>overlaySnapshot=v}/></div>
    {#if paneMode==='both'}<div class="splitter" inert={!!overlayEditTarget} role="separator" aria-label="Độ rộng hai khung" aria-orientation="vertical" aria-valuemin={18} aria-valuemax={82} aria-valuenow={Math.round(split)} tabindex="0"
      on:pointerdown={e=>{e.currentTarget.setPointerCapture(e.pointerId);dragging=true}}
      on:pointermove={moveSplitter} on:pointerup={endSplit} on:lostpointercapture={endSplit}
      on:dblclick={()=>{split=50;remember()}} on:keydown={e=>{if(['ArrowLeft','ArrowRight'].includes(e.key)){split=Math.max(18,Math.min(82,split+(e.key==='ArrowLeft'?-2:2)));remember();e.preventDefault()}}}></div>{/if}
    <div class="pdf-slot" class:parked={!pdfVisible} bind:this={pdfSlot} inert={!pdfVisible}
      style:grid-column={paneColumn(paneMode,'pdf',swapped)} style:--park-width={parked.pdf.width+'px'} style:--park-height={parked.pdf.height+'px'}><PdfPane onpresets={showPositionPresets} pageKeys={keymap} paneActive={pdfVisible} bind:this={pdf} scrollStep={steps.pdf} onmessage={tell} {overlayOn} {overlaySettings} {overlay} overlayMaxCol={overlaySnapshot?.model?.maxCol||1} onpage={v=>pageInfo=v} onoverlaychange={changeOverlay} onoverlayedit={openOverlayEdit} {overlaySnapshot} overlayBusy={busy} editTarget={overlayEditTarget} draft={overlayDraft} saving={overlaySaving} editError={overlayError} onmoveoverlay={moveOverlay} ondraft={v=>overlayDraft=v} onapply={saveOverlayEdit} oncancel={cancelOverlayEdit}/></div>
  </div>
  <footer><span class="lamp" class:dirty={unsaved}></span><span class="status" role="status" title={status}>{unsaved?'Chưa lưu · ':''}{status}</span>
    <b>R5.5 · Desktop</b></footer>
</main>
<dialog bind:this={leave} on:cancel={e=>{e.preventDefault();decide('cancel')}}><h2>Lưu các ô đã sửa?</h2>
  <p><strong>{excelFile?.name||'Bảng Excel'}</strong> có thay đổi. Bạn đang {dirtyChoice?.action||'rời bảng'}.</p>
  <div class="dialog-buttons"><button on:click={()=>decide('cancel')}>Quay lại</button><button on:click={()=>decide('discard')}>Bỏ thay đổi</button><button class="primary" on:click={()=>decide('save')}>Lưu rồi tiếp tục</button></div>
</dialog>
<dialog class="preferences" bind:this={prefs} on:close={()=>recording=''}><h2>Phím cuộn và chuyển trang PDF</h2><p>Chọn một lệnh rồi nhấn phím hoặc tổ hợp muốn gán. Các lệnh chuyển trang PDF nhận mọi phím ứng dụng đọc được; phím đã dùng cho lệnh khác sẽ báo trùng.</p>
  {#each Object.entries(labels) as [id,label]}
    {#if id==='pdfPrev'}<div class="page-key-note"><div><strong>Chuyển trang PDF</strong><small>Phím chữ, số, dấu câu, Space, Enter, Tab, Esc, phím F hoặc tổ hợp đều có thể gán.</small></div><button on:click={useSinglePageKeys}>Dùng F7 / F8</button></div>{/if}
    <div class="keyrow"><span>{label}</span><div class="binding-controls"><button aria-label={'Đổi phím '+label} on:click={()=>{recording=id;keyIssue=''}}>{recording===id?'Nhấn phím mới…':readable(draft[id]||defaultKeys[id])}</button>{#if recording===id}<button class="cancel-recording" on:click={()=>{recording='';keyIssue=''}}>Hủy gán</button>{/if}</div></div>
  {/each}
  {#if keyIssue}<p role="alert">{keyIssue}</p>{/if}
  <p>Phím cuộn và chuyển trang tạm ngưng khi nhập liệu, sửa ô hoặc mở hộp thoại. {mod}+PageUp/PageDown vẫn chuyển sheet Excel.</p>
  <p class="preference-hint">Bấm vùng trang PDF để dùng phím đã gán. Khi nhập liệu, sửa ô, chọn sheet hoặc bấm nút, phím vẫn giữ thao tác bình thường. F7/F8 dùng được từ cả hai khung khi không nhập liệu.</p>
  <div class="dialog-buttons"><button on:click={()=>{draft={...defaultKeys};recording='';keyIssue=''}}>Phím mặc định</button><button on:click={()=>prefs.close()}>Hủy</button><button class="primary" on:click={acceptKeys}>Lưu phím</button></div>
</dialog>
<dialog bind:this={help}><h2>Đối chiếu Excel và PDF</h2>
  <p>Mở Excel và PDF. Nút Ẩn/Hiện riêng từng khung cho phép xem một hoặc cả hai tài liệu; khung còn lại tự mở rộng. Nếu chưa mở tệp, nút Mở sẽ cho chọn tệp. Ẩn không đóng tài liệu. Tên sheet và số trang chọn độc lập.</p>
  <p>Ứng dụng nhớ tệp Excel và PDF được mở thành công gần nhất, tự mở lại khi khởi động. Nếu tệp đã chuyển hoặc xóa, chọn lại tệp bằng nút Mở/Đổi.</p>
  <dl><dt>{mod}+O / {mod}+Shift+O</dt><dd>Mở Excel / mở PDF</dd><dt>{mod}+G</dt><dd>Tìm tên sheet</dd><dt>Enter / F2</dt><dd>Sửa ô đang chọn</dd><dt>{mod}+F / {mod}+H</dt><dd>Tìm / thay thế trong bảng</dd><dt>{mod}+A, {mod}+C</dt><dd>Chọn và sao chép toàn bộ sheet đang mở</dd><dt>Shift+Space / Ctrl+Space</dt><dd>Chọn cả hàng / chọn cả cột</dd><dt>{mod}+D</dt><dd>Điền từ hàng trên vào ô hoặc cả hàng đã chọn</dd><dt>{mod}+S / {mod}+Shift+S</dt><dd>Lưu file gốc / lưu bản sao</dd></dl>
  <p>Chữ nổi: mở cả hai tệp, chọn sheet đúng, chọn cột và hàng bắt đầu. Cuộn PDF để đổi nội dung chữ; nhấp đúp chữ để sửa ô tương ứng.</p>
  <p>Lưu nhiều bộ vị trí chữ nổi: chọn “Vị trí đã lưu…” trên thanh chữ nổi hoặc trong Tùy chọn. Nhập tên và lưu vị trí hiện tại. Chọn “Dùng lại” để áp dụng bộ đã lưu; các bộ vẫn còn sau khi mở lại ứng dụng.</p>
  <p>Thanh sheet hiển thị các tab, có thể cuộn ngang; nhấp để chuyển sheet, nhấp phải để mở thao tác. Ctrl+G tìm nhanh theo tên. Trong thanh tab, dùng ←/→ hoặc Home/End để chọn sheet.</p>
  <p>Chuyển trang PDF: trang trước {readable(keymap.pdfPrev)}, trang sau {readable(keymap.pdfNext)}, trang đầu {readable(keymap.pdfFirst)}, trang cuối {readable(keymap.pdfLast)}. Đổi tổ hợp trong “Phím tắt…”.</p>
  <p>Khi ghi đè, ứng dụng kiểm tra tệp nguồn và tạo bản sao lưu.</p>
  <form method="dialog"><button class="primary">Đóng</button></form></dialog>
<dialog bind:this={about}><h2>Đối chiếu Excel · PDF 5.4.10 — R5.5 Desktop · Tauri</h2><p>Chế độ cục bộ · Không cần tài khoản.</p>
  <p>Một không gian làm việc cho mục lục Excel và bản scan. Hỗ trợ XLSX, XLSM và PDF. Tài liệu được xử lý trên máy.</p><form method="dialog"><button>Đóng</button></form></dialog>

<dialog bind:this={marksDialog} aria-label="Mốc đối chiếu"><h2>Mốc đối chiếu</h2>
  <p>Các mốc của cặp tài liệu đang mở.</p>
  <div class="mark-list">{#each marks as m}
    <div class="keyrow"><button on:click={()=>visitMark(m)}>{m.sheet} · {m.cell} ↔ trang {m.page}</button>
      <button aria-label={'Bỏ mốc '+m.cell+' trang '+m.page} on:click={()=>marks=marks.filter(x=>x!==m)}>Bỏ</button></div>
  {/each}</div>
  {#if markError}<p role="alert">{markError}</p>{/if}
  <form method="dialog"><button>Đóng</button></form>
</dialog>


<OverlayPresets bind:this={positionPresets} onapply={changeOverlay} onmessage={tell}/>
<GoogleSheetDialog bind:this={gsheetDialog} onopen={openGoogleSheet} onstatus={tell}/>

<style>
  .restore-notice{display:flex;align-items:center;gap:12px;padding:7px 10px;background:#fff3df;color:#85561c;border-bottom:1px solid #e6cd9d;font-size:12px}.restore-notice span{flex:1;min-width:0;overflow-wrap:anywhere}.restore-notice button{flex:none}
  .panes{position:relative;overflow:hidden}
  .pane-controls{display:flex;gap:3px;align-items:center;padding:2px;border:1px solid #cbd6dd;border-radius:5px}
  .pane-controls.active{background:#e8f1ed;border-color:#adc8bb}
  .pane-toggle{font-size:12px;color:#315c49}
  /* Park the existing pane instead of display:none/unmount. Keep its real dimensions
     and scroll range; inert prevents pointer and keyboard interaction. */
  .panes>.parked{position:absolute;inset:0 auto auto 0;width:var(--park-width);height:var(--park-height);visibility:hidden;pointer-events:none;overflow:hidden}
  /* A modal sheet picker may be opened from the visible PDF navigation. */
  .panes>.parked :global(dialog[open]){visibility:visible;pointer-events:auto}
  .overlay-toggle[aria-pressed="true"]{color:#235d49;background:#dff0e6;border-color:#8ab5a0;font-weight:650}
  .gsheet-btn{font-size:12px;color:#1e6b46;border-color:#9fc7b3;background:#f0f8f4}
  .sync-pill{font-size:12px;color:#1e6b46;background:#e6f4ec;border-color:#98c4ad;font-weight:600}
  .sync-pill.syncing{color:#8a5a14;background:#fff4df;border-color:#e5c588}
  .sync-pill.error{color:#a82424;background:#fdecec;border-color:#e2a2a2}
  .sheet-switch{display:flex;align-items:center;gap:5px;padding:3px 7px;background:#eef4f1;border-bottom:1px solid #cddad3;min-width:0}.sheet-switch>button{flex:none}
  .preferences{max-height:90dvh;overflow:auto}.preference-hint{color:#718491;font-size:12px}
  .preferences .keyrow{flex-wrap:wrap;column-gap:12px}.binding-controls{display:flex;align-items:center;gap:6px;margin-left:auto}.preferences .cancel-recording{min-width:0;font-size:11px;padding-inline:7px}
  .page-key-note{display:flex;align-items:center;justify-content:space-between;gap:12px;border-top:1px solid #e1e8ed;margin-top:12px;padding-top:14px;font-size:12px}.page-key-note small{display:block;margin-top:4px;color:#718491;line-height:1.4}.page-key-note button{flex:none;color:#35654d}
</style>
