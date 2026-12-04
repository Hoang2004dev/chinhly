<script>
  import {onMount, tick} from 'svelte';
  import ExcelPane from './lib/ExcelPane.svelte';
  import PdfPane from './lib/PdfPane.svelte';
  import {choose,readExcel,saveExcel,closeFile,reopen} from './lib/files.js';
  import {defaultOverlay,normalizeOverlay,overlayTarget,assertOverlayEdit} from './lib/text-overlay.js';
  import {chord,defaultScroll,validScroll,stepValue} from './lib/keys.js';
  import {normalizePaneMode,paneVisible,showPaneMode,hidePaneMode,paneColumn,paneSize} from './lib/pane-layout.js';
  let excel, pdf, excelFile=null, pdfFile=null, state={}, busy=false, status='Mở Excel và PDF để bắt đầu đối chiếu.';
  let split=50, swapped=false, steps={excel:80,pdf:160}, keymap={...defaultScroll}, editTools=true;
  let overlayOn=false, overlaySettings={...defaultOverlay}, overlaySnapshot=null, pageInfo={page:0,total:0};
  let overlayEditTarget=null, overlayDraft='', overlayError='', overlaySaving=false, overlayConfirm=false;
  let paneMode='both', excelSlot, pdfSlot;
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
    overlayEditTarget=target;overlayDraft=target.raw;overlayError='';overlayConfirm=false;
  }
  function cancelOverlayEdit(){if(!overlaySaving){overlayEditTarget=null;overlayError='';overlayDraft='';overlayConfirm=false;}}
  async function saveOverlayEdit(){
    if(overlaySaving||!overlayEditTarget||overlayEditTarget.warning&&!overlayConfirm)return false;
    overlaySaving=true;overlayError='';const target=overlayEditTarget;
    try{await excel.editOverlayCell(target,overlayDraft);overlayEditTarget=null;tell('Đã sửa '+target.sheet+' · '+target.address+' ↔ trang '+target.page+' (Ctrl+S để lưu Excel).');return true;}
    catch(e){overlayError=String(e?.message||e);return false;}finally{overlaySaving=false;}
  }
  async function saveInlineAndFile(copy=false){if(await saveOverlayEdit())await run(()=>save(copy));}
  let enterDown=false;
  $: unsaved=!!state.dirty||!!overlayEditTarget;
  let container, prefs, leave, help, about, menu=false, dirtyChoice, recording='', draft={}, keyIssue='', dragging=false;
  const labels={excelUp:'Cuộn Excel lên',excelDown:'Cuộn Excel xuống',pdfUp:'Cuộn PDF lên',pdfDown:'Cuộn PDF xuống'};
  const apple=/Mac|iPhone|iPad/.test(navigator.platform||'');
  const mod=apple?'⌘':'Ctrl';
  let windowApi, closeListener, closing=false, alive=true, nativeFullscreen=false;
  let marksDialog, marks=[];
  const tell=message=>{status=String(message)};
  function error(e){tell(e?.message||e)}
  function remember(){try{localStorage.setItem('doi-chieu.view.v5',JSON.stringify({steps,keymap,split,swapped,editTools,enterDown,overlaySettings,paneMode}));return true;}catch{return false;}}
  function readable(s){return s.replace('Mod',mod).replace('Alt',apple?'⌥':'Alt').replace('ArrowUp','↑').replace('ArrowDown','↓')}
  function adjust(kind,input){const n=stepValue(input.value,steps[kind]);steps={...steps,[kind]:n};input.value=n;remember()}
  function dialogOpen(){return !!document.querySelector('dialog[open]')}
  function show(d){menu=false;if(!d.open)d.showModal()}
  function showKeys(){draft={...keymap};recording='';keyIssue='';show(prefs)}
  function acceptKeys(){keymap={...draft};remember();prefs.close();excel?.focusGrid()}
  function chooseLeave(action){if(!unsaved&&!excel?.hasPendingChanges?.())return Promise.resolve('discard');
    return new Promise(resolve=>{dirtyChoice={action,resolve};show(leave)})}
  function decide(value){leave.close();const saved=dirtyChoice;dirtyChoice=null;saved?.resolve(value)}
  async function save(copy=false){
    if(!excelFile)return false;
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
  async function open(kind,reload=false) {
    let focusExcel=false;
    await run(async()=>{
      const old=kind==='excel'?excelFile:pdfFile;
      if(reload&&!old)return;
      if(kind==='excel'&&!(await guard(reload?'tải lại Excel':'đổi Excel')))return;
      const file=reload?await reopen(old):await choose(kind);
      if(!file)return;
      try{
        if(kind==='excel'){
          const bytes=await readExcel(file.id);
          await excel.load(bytes,file.name);
          excelFile=file;focusExcel=true;tell('Đã mở '+file.name);
        }else{await pdf.load(file);pdfFile=file}
      }catch(e){await closeFile(file).catch(()=>{});throw e}
      revealPane(kind);
      marks=[];
      await closeFile(old).catch(()=>{});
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
  function inputFocus(node){return node?.matches?.('input,textarea,select,[contenteditable="true"]')}
  function handleKey(e){
    if(e.isComposing||e.keyCode===229)return;
    const code=chord(e);
    if(prefs?.open&&recording){
      if(!code)return;
      e.preventDefault();e.stopPropagation();
      if(code==='Escape'){recording='';return}
      if(!validScroll(code)||Object.entries(draft).some(([k,v])=>k!==recording&&v===code)){
        keyIssue='Chọn tổ hợp có phím bổ trợ hoặc phím F, chưa gán cho thao tác khác.';return
      }
      draft={...draft,[recording]:code};recording='';keyIssue='';return;
    }
    if(overlayEditTarget){
      if(code==='Mod+S'||code==='Mod+Shift+S'){e.preventDefault();e.stopPropagation();saveInlineAndFile(code==='Mod+Shift+S');}
      else if(code==='Escape'){e.preventDefault();e.stopPropagation();cancelOverlayEdit();}
      return;
    }
    if(dialogOpen())return;
    if(nativeFullscreen&&!inputFocus(e.target)&&e.key==='Escape'){e.preventDefault();fullscreen();return}
    if(menu&&e.key==='Escape'){menu=false;e.preventDefault();return}
    const input=e.target?.matches?.('input,textarea,select,[contenteditable="true"]');
    if(code==='Mod+A'&&!input&&!busy&&excelFile&&e.target?.closest?.('.excel-slot')){
      e.preventDefault();e.stopPropagation();excel.selectAll();excel.focusGrid();return;
    }
    const scrollKey=!input&&Object.keys(keymap).find(k=>keymap[k]===code);
    let fn;
    if(scrollKey){
      const which=scrollKey.startsWith('pdf')?'pdf':'excel';
      fn=()=> {if(paneVisible(paneMode,which))(which==='pdf'?pdf:excel)?.scrollByPx(steps[which]*(scrollKey.endsWith('Up')?-1:1));};
    }else fn={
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
      if(Object.keys(defaultScroll).every(k=>validScroll(s.keymap?.[k]))&&new Set(Object.values(s.keymap)).size===4)keymap=s.keymap;
      split=Math.max(18,Math.min(82,Number(s.split)||50));swapped=s.swapped===true;editTools=s.editTools!==false;enterDown=s.enterDown===true;
      overlaySettings=normalizeOverlay(s.overlaySettings);
      excel.setEditTools?.(editTools);
      setPaneMode(normalizePaneMode(s.paneMode));
    }catch{}
    document.addEventListener('keydown',handleKey,true);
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
        {/if}
        <button class="pane-toggle" aria-pressed={shown} aria-label={(shown?'Ẩn':file?'Hiện':'Mở')+' khung '+name}
          disabled={busy||(shown&&paneMode!=='both')||(shown&&kind==='excel'&&state.editing)}
          title={shown?(paneMode!=='both'?'Phải giữ ít nhất một khung đang hiện':'Ẩn khung, giữ tài liệu đang mở'):file?'Hiện lại tài liệu đang mở':'Hiện khung và chọn tệp'}
          on:click={()=>togglePane(kind)}>{shown?'Ẩn '+name:file?'Hiện '+name:'Mở '+name+'…'}</button>
      </div>
    {/each}
    <button class="overlay-toggle" aria-pressed={overlayOn} disabled={busy||!excelFile||!pdfFile} on:click={toggleOverlay} title="Hiện chữ Excel trên ảnh PDF, cuộn ảnh bên dưới">{overlayOn?'Chữ nổi: Bật':'Chữ nổi'}</button>
    <i></i><button on:click={()=>run(()=>save(false))} disabled={busy||!excelFile} title={mod+'+S'}>Lưu{unsaved?' *':''}</button><button on:click={()=>run(()=>save(true))} disabled={busy||!excelFile} title={mod+'+Shift+S'}>Lưu bản sao…</button><i></i><button on:click={showKeys}>Phím cuộn…</button>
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
  {#if !excelVisible}<div class="sheet-switch" inert={busy||!!overlayEditTarget}>
    <button aria-label="Tab trước" title="Tab Excel trước" disabled={!excelFile||state.sheetIndex<=0} on:click={()=>run(()=>excel.stepSheet(-1))}>‹ Trước</button>
    <button class="current-sheet" title={state.sheet||'Chưa mở Excel'} disabled={!excelFile} on:click={()=>excel.findSheet()}>{state.sheet||'Chưa mở Excel'} · {state.sheetCount?state.sheetIndex+1:0}/{state.sheetCount||0}</button>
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
      style:grid-column={paneColumn(paneMode,'pdf',swapped)} style:--park-width={parked.pdf.width+'px'} style:--park-height={parked.pdf.height+'px'}><PdfPane paneActive={pdfVisible} bind:this={pdf} scrollStep={steps.pdf} onmessage={tell} {overlayOn} {overlaySettings} {overlay} overlayMaxCol={overlaySnapshot?.model?.maxCol||1} onpage={v=>pageInfo=v} onoverlaychange={changeOverlay} onoverlayedit={openOverlayEdit} {overlaySnapshot} overlayBusy={busy} editTarget={overlayEditTarget} draft={overlayDraft} confirm={overlayConfirm} saving={overlaySaving} editError={overlayError} onmoveoverlay={moveOverlay} ondraft={v=>overlayDraft=v} onconfirm={v=>overlayConfirm=v} onapply={saveOverlayEdit} oncancel={cancelOverlayEdit}/></div>
  </div>
  <footer><span class="lamp" class:dirty={unsaved}></span><span class="status" role="status" title={status}>{unsaved?'Chưa lưu · ':''}{status}</span>
    <b>R5.5 · Desktop</b></footer>
</main>
<dialog bind:this={leave} on:cancel={e=>{e.preventDefault();decide('cancel')}}><h2>Lưu các ô đã sửa?</h2>
  <p><strong>{excelFile?.name||'Bảng Excel'}</strong> có thay đổi. Bạn đang {dirtyChoice?.action||'rời bảng'}.</p>
  <div class="dialog-buttons"><button on:click={()=>decide('cancel')}>Quay lại</button><button on:click={()=>decide('discard')}>Bỏ thay đổi</button><button class="primary" on:click={()=>decide('save')}>Lưu rồi tiếp tục</button></div>
</dialog>
<dialog bind:this={prefs}><h2>Phím cuộn riêng</h2><p>Chọn một phím bên dưới, rồi nhấn tổ hợp muốn dùng.</p>
  {#each Object.entries(labels) as [id,label]}
    <div class="keyrow"><span>{label}</span><button on:click={()=>{recording=id;keyIssue=''}}>{recording===id?'Nhấn tổ hợp mới…':readable(draft[id]||defaultScroll[id])}</button></div>
  {/each}
  {#if keyIssue}<p role="alert">{keyIssue}</p>{/if}
  <div class="dialog-buttons"><button on:click={()=>{draft={...defaultScroll};recording=''}}>Phím mặc định</button><button on:click={()=>prefs.close()}>Hủy</button><button class="primary" on:click={acceptKeys}>Lưu phím</button></div>
</dialog>
<dialog bind:this={help}><h2>Đối chiếu Excel và PDF</h2>
  <p>Mở Excel và PDF. Nút Ẩn/Hiện riêng từng khung cho phép xem một hoặc cả hai tài liệu; khung còn lại tự mở rộng. Nếu chưa mở tệp, nút Mở sẽ cho chọn tệp. Ẩn không đóng tài liệu. Tên sheet và số trang chọn độc lập.</p>
  <dl><dt>{mod}+O / {mod}+Shift+O</dt><dd>Mở Excel / mở PDF</dd><dt>{mod}+G</dt><dd>Tìm tên sheet</dd><dt>Enter / F2</dt><dd>Sửa ô đang chọn</dd><dt>{mod}+F / {mod}+H</dt><dd>Tìm / thay thế trong bảng</dd><dt>{mod}+A, {mod}+C</dt><dd>Chọn và sao chép toàn bộ sheet đang mở</dd><dt>Shift+Space / Ctrl+Space</dt><dd>Chọn cả hàng / chọn cả cột</dd><dt>{mod}+D</dt><dd>Điền từ hàng trên vào ô hoặc cả hàng đã chọn</dd><dt>{mod}+S / {mod}+Shift+S</dt><dd>Lưu file gốc / lưu bản sao</dd></dl>
  <p>Chữ nổi: mở cả hai tệp, chọn sheet đúng, chọn cột và hàng bắt đầu. Cuộn PDF để đổi nội dung chữ; nhấp đúp chữ để sửa ô tương ứng.</p>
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


<style>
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
  .sheet-switch{display:flex;align-items:center;justify-content:center;gap:5px;padding:3px 7px;background:#eef4f1;border-bottom:1px solid #cddad3;min-width:0}.current-sheet{min-width:100px;max-width:60%;overflow:hidden;text-overflow:ellipsis;font-weight:600;color:#235d49}
</style>
