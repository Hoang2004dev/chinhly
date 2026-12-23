<script>
  import {onMount, tick} from 'svelte';
  import ExcelPane from './lib/ExcelPane.svelte';
  import PdfPane from './lib/PdfPane.svelte';
  import SheetTabs from './lib/SheetTabs.svelte';
  import OverlayPresets from './lib/OverlayPresets.svelte';
  import GoogleSheetDialog from './lib/GoogleSheetDialog.svelte';
  import {choose,readExcel,saveExcel,closeFile,reopen,rememberDocument,forgetDocument,restoreDocuments,selectPdfFolder,refreshPdfFolder,openPdfEntry,savePdfProgress} from './lib/files.js';
  import {findMatchingSheet,resolvePdfEntryStatus} from './lib/pdf/pdf-folder.js';
  import {countDoneSheets} from './lib/sheet-done.js';
  import {rememberRecentSheet} from './lib/gsheet-url.js';
  import {loadRememberedDocuments} from './lib/restore-files.js';
  import {defaultOverlay,normalizeOverlay,overlayTarget,overlayColumns,overlayRow as rowOfPage,shiftToRow,pageForRow,assertOverlayEdit} from './lib/text-overlay.js';
  import {shiftKey,loadShiftStore,saveShiftStore,withShifts} from './lib/overlay-shifts.js';
  import {chord,defaultKeys,validShortcut,isPdfPageAction,isReloadKey,normalizeKeymap,shortcutAction,stepValue} from './lib/keys.js';
  import {normalizePaneMode,paneVisible,showPaneMode,hidePaneMode,paneColumn,paneSize} from './lib/pane-layout.js';
  import {shouldAlignRight} from './lib/ui/popover.js';
  import SelectMenu from './lib/ui/SelectMenu.svelte';
  import {createIntegrationHub} from './lib/services/connector-registry.js';
  import {registerWorkspaceTools} from './lib/services/register-workspace-tools.js';
  const STEP_PRESETS=[20,40,80,100,160,250,400,800].map(v=>({value:String(v),label:String(v)}));
  const integrationHub=createIntegrationHub();
  export function getIntegrationHub(){return integrationHub;}
  let excel, pdf, excelFile=null, pdfFile=null, pdfFolder=null, activePdfEntryId='', loadingPdfEntryId='', state={}, busy=false, status='Mở Excel và PDF để bắt đầu đối chiếu.';
  let split=50, swapped=false, steps={excel:80,pdf:160}, keymap={...defaultKeys}, editTools=true, excelZoom=1, autoMatchSheet=true;
  let quickHighlightColor='#ff0000';
  let progressTimer=0;
  let overlayOn=false, overlaySettings={...defaultOverlay}, overlaySnapshot=null, pageInfo={page:0,total:0};
  let overlayEditTarget=null, overlayDraft='', overlayError='', overlaySaving=false;
  // Latest textarea text lives outside the reactive tree so each keystroke does not re-render App/PdfPane.
  let draftLatest='';
  let paneMode='both', excelSlot, pdfSlot;
  let restoreNotice='';
  let parked={excel:{width:600,height:600},pdf:{width:600,height:600}};
  $: excelVisible=paneVisible(paneMode,'excel');
  $: pdfVisible=paneVisible(paneMode,'pdf');
  let sheetTabs=[];
  let toolsMenu=false;
  function updateExcelState(next){
    // Editing/cursor updates must not invalidate the PDF folder's list of sheet matches.
    if(sheetTabs!==next.sheets)sheetTabs=next.sheets;
    if(next.status&&next.status!==state.status)tell(next.status);
    state=next;
  }
  $: doneSheetCount=countDoneSheets(sheetTabs);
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
      if(kind==='pdf'&&!pdfFile&&pdfFolder)return;
      if(!(kind==='excel'?excelFile:pdfFile))await open(kind);
    }
  }
  function revealPane(kind){setPaneMode(showPaneMode(paneMode,kind));}
  // Chỉnh hàng theo trang thuộc về từng cặp sheet–PDF nên không nằm trong cài đặt chung.
  let shiftStore=loadShiftStore(localStorage);
  $: rowKey=shiftKey(excelFile,overlaySnapshot?.model?overlaySnapshot.sheetId:'',pdfFile);
  $: overlayView={...overlaySettings,shifts:shiftStore[rowKey]||{}};
  $: overlay=overlayTarget(overlaySnapshot,pageInfo,overlayView);
  $: overlayRow=overlayOn && excelVisible && pdfVisible && overlay.ready ? overlay.row : 0;
  $: overlayCols=overlayRow ? overlayColumns(overlaySnapshot?.model,overlaySettings) : [];
  function changeOverlay(patch){overlaySettings=normalizeOverlay({...overlaySettings,...patch});return remember();}
  function saveShifts(shifts){shiftStore=withShifts(shiftStore,rowKey,shifts);return saveShiftStore(localStorage,shiftStore);}
  function setOverlayRow(row){
    const page=pageInfo.page;
    if(!overlayOn||!rowKey||!page||busy||overlayEditTarget||row<1||row===rowOfPage(overlayView,page))return;
    const saved=saveShifts(shiftToRow(overlayView,page,row));
    tell('Trang '+page+' khớp hàng '+row+'; các trang sau dời theo.'+(saved?'':' Không lưu được trên máy.'));
  }
  function resetOverlayRows(){saveShifts({});tell('Đã bỏ các chỗ chỉnh hàng: mỗi trang ứng với một hàng.');}
  function locateSelectedRow(){
    const row=Number(/\d+$/.exec(excel?.getLocation()?.cell||'')?.[0]);
    const page=row?pageForRow(overlayView,row,pageInfo.total):0;
    if(page){pdf.goPage(page);tell('Hàng '+row+' ↔ trang '+page+'.');}
    else tell(row?'Hàng '+row+' không khớp với trang PDF nào.':'Chọn một ô trong Excel trước.');
  }
  // Đang dò bằng Chữ nổi đúng hồ sơ này thì PDF mở luôn trang của hàng có lỗi.
  function followAuditIssue(target){
    if(!overlayOn||!pdfVisible||!pdfFile||findMatchingSheet(pdfFile.name,state.sheets||[])?.id!==target.sheetId)return;
    const page=pageForRow(overlayView,target.r,pageInfo.total);
    if(page)pdf.goPage(page);
  }
  function toggleOverlay(){if(!overlayOn&&!(excelFile&&pdfFile)){tell('Mở cả Excel và PDF để bật chữ nổi.');return;}overlayOn=!overlayOn;if(overlayOn)revealPane('pdf');}
  function moveOverlay(positions){
    const saved=changeOverlay({positions:{...overlaySettings.positions,...positions}});
    tell(saved?'Đã lưu bố cục chữ nổi theo cột.':'Đã di chuyển chữ; không lưu được cài đặt vị trí trên máy.');
  }
  async function highlightOverlayCell(target){
    if(!pdfVisible||!overlayOn||!target?.highlightable||busy||overlayEditTarget||dialogOpen())return;
    try{await excel.toggleOverlayHighlight(target,quickHighlightColor);}catch(e){error(e);}
  }
  function openOverlayEdit(target){
    if(!pdfVisible||!overlayOn||!target?.editable||busy||overlayEditTarget||dialogOpen())return;
    try{assertOverlayEdit(target,overlaySnapshot);}catch(e){error(e);return;}
    overlayEditTarget=target;overlayDraft=target.raw;draftLatest=target.raw;overlayError='';
  }
  function cancelOverlayEdit(){if(!overlaySaving){overlayEditTarget=null;overlayError='';overlayDraft='';draftLatest='';}}
  async function saveOverlayEdit(){
    if(overlaySaving||!overlayEditTarget)return false;
    overlaySaving=true;overlayError='';const target=overlayEditTarget;
    try{
      await excel.editOverlayCell(target,draftLatest);
      overlayEditTarget=null;
      const result=excelFile?.liveSync
        ?(excel.hasPendingChanges()?' (chưa đồng bộ Google Sheet).':' (đã đồng bộ Google Sheet).')
        :' (Ctrl+S để lưu Excel).';
      tell('Đã sửa '+target.sheet+' · '+target.address+' ↔ trang '+target.page+result);
      return true;
    }
    catch(e){overlayError=String(e?.message||e);return false;}finally{overlaySaving=false;}
  }
  async function saveInlineAndFile(copy=false){if(await saveOverlayEdit())await saveCurrent(copy);}
  $: excel?.setOverlayEditing?.(!!overlayEditTarget);
  let enterDown=true;
  $: liveSyncState=state.syncState||{status:'synced',pending:0,error:''};
  $: unsaved=!!state.dirty||!!overlayEditTarget;
  let container, prefs, leave, help, about, gsheetDialog, menu=false, viewMenu=false, settingsMenu=false, settingsMenuRight=false, dirtyChoice, leaveSaving=false, leaveError='', recording='', draft={}, keyIssue='', dragging=false;
  const labels={excelUp:'Cuộn Excel lên',excelDown:'Cuộn Excel xuống',pdfUp:'Cuộn PDF lên',pdfDown:'Cuộn PDF xuống',pdfPrev:'PDF: trang trước',pdfNext:'PDF: trang sau',pdfFirst:'PDF: trang đầu',pdfLast:'PDF: trang cuối',overlayRowDec:'Trang này: lùi 1 hàng',overlayRowInc:'Trang này: tiến 1 hàng',overlayToggle:'Bật / tắt chữ nổi'};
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
  function remember(){try{localStorage.setItem('doi-chieu.view.v5',JSON.stringify({steps,keymap,split,swapped,editTools,enterDown,overlaySettings,paneMode,excelZoom,quickHighlightColor,autoMatchSheet}));return true;}catch{return false;}}
  function readable(s){return s.split('+').map(key=>({Mod:mod,Alt:apple?'⌥':'Alt',Space:'Space',Plus:'[+]',ArrowUp:'↑',ArrowDown:'↓',ArrowLeft:'←',ArrowRight:'→'})[key]||key).join('+')}
  function adjust(kind,text){steps={...steps,[kind]:stepValue(text,steps[kind])};remember()}
  function dialogOpen(){return !!document.querySelector('dialog[open]')}
  function show(d){menu=false;viewMenu=false;settingsMenu=false;if(!d.open)d.showModal()}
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
    return new Promise(resolve=>{leaveError='';dirtyChoice={action,resolve};show(leave)})}
  async function decide(value){
    if(leaveSaving)return;
    if(value==='save'){
      leaveSaving=true;leaveError='';
      try{
        if(!await save(false)){
          leaveError='Chưa lưu được các thay đổi. Hãy kiểm tra trạng thái đồng bộ rồi thử lại.';
          return;
        }
      }catch(e){leaveError=String(e?.message||e);return;}
      finally{leaveSaving=false;}
    }
    leave.close();const saved=dirtyChoice;dirtyChoice=null;saved?.resolve(value);
  }
  // Ctrl+S on a live sheet waits for writes without disabling the editor.
  // File replacement and close still use the blocking save guard below.
  async function saveCurrent(copy=false,refresh=false){
    if(busy)return;
    if(!excelFile?.liveSync||copy){
      const restoreFocus=excelSlot?.contains(document.activeElement);
      await run(()=>save(copy));
      await tick();
      if(restoreFocus&&!state.editing&&excelVisible&&!dialogOpen()&&document.activeElement===document.body)excel.focusGrid();
      return;
    }
    try{await save(false,refresh);}catch(e){error(e);}
  }
  async function save(copy=false,refresh=false){
    if(!excelFile)return false;
    if(excelFile.liveSync){
      if(copy){tell('Google Sheet tự đồng bộ trực tiếp, không lưu bản sao cục bộ.');return false;}
      const file=excelFile;
      if(!await excel.retryGoogleSync(refresh)||file!==excelFile)return false;
      if(liveSyncState.status!=='error')tell('Đã đồng bộ Google Sheet '+file.name+'.');
      return true;
    }
    tell('Đang lưu '+excelFile.name+'…');
    const bytes=await excel.exportBytes();
    try {
      const result=await saveExcel(excelFile,bytes,copy);
      if(!result){tell('Đã hủy lưu.');return false}
      if(!copy)await excel.markSaved();
      integrationHub.bridge.emit('workspace:saved',{name:result.name,copy});
      tell((copy?'Đã lưu bản sao ':'Đã lưu file gốc ')+result.name+(result.backup?' · Đã tạo bản sao lưu.':''));
      return true;
    }finally{excel.finishExport?.()}
  }
  async function guard(action){
    const answer=await chooseLeave(action);
    if(answer==='cancel')return false;
    return true;
  }
  async function run(fn){
    menu=false;viewMenu=false;settingsMenu=false;if(busy||overlayEditTarget)return;
    busy=true;try{await fn()}catch(e){error(e)}finally{busy=false}
  }
  async function loadFile(kind,file,options={}){
    if(kind==='excel'){
      const bytes=await readExcel(file.id);
      await excel.load(bytes,file.name);
      excelFile=file;tell('Đã mở '+file.name);
      integrationHub.bridge.emit('excel:loaded',{name:file.name});
    }else{await pdf.load(file,options);pdfFile=file;integrationHub.bridge.emit('pdf:loaded',{name:file.name});}
  }
  function patchEntryProgress(entryId,progress){
    if(!pdfFolder||!entryId||!progress)return;
    pdfFolder={...pdfFolder,entries:pdfFolder.entries.map(e=>e.id===entryId?{...e,progress}:e)};
  }
  async function persistPdfProgress(entryId,patch){
    if(!pdfFolder||!entryId)return null;
    try{const saved=await savePdfProgress(entryId,patch);patchEntryProgress(entryId,saved);return saved;}
    catch{return null;}
  }
  function clearProgressTimer(){if(progressTimer){clearTimeout(progressTimer);progressTimer=0;}}
  async function flushPdfProgress(){
    clearProgressTimer();
    if(!pdfFile||!activePdfEntryId||loadingPdfEntryId||pageInfo.total<=0)return;
    await persistPdfProgress(activePdfEntryId,{lastPage:pageInfo.page||1,totalPages:pageInfo.total});
  }
  function schedulePdfProgress(){
    clearProgressTimer();
    const entryId=activePdfEntryId, page=pageInfo.page||1, total=pageInfo.total||0;
    if(!pdfFile||!entryId||loadingPdfEntryId||total<=0)return;
    progressTimer=setTimeout(()=>{
      progressTimer=0;
      if(activePdfEntryId===entryId&&!loadingPdfEntryId)persistPdfProgress(entryId,{lastPage:page,totalPages:total});
    },350);
  }
  $: if(pdfFile&&activePdfEntryId&&!loadingPdfEntryId&&pageInfo.total>0){
    pageInfo.page;
    schedulePdfProgress();
  }
  async function toggleEntryDone(entry){
    if(!entry||busy)return;
    const matchedStatus=resolvePdfEntryStatus(entry,state.sheets||[]);
    if(matchedStatus.sheetDone&&!matchedStatus.localDone){
      tell('Tab “'+matchedStatus.matchedSheet.name+'” trên '+(excelFile?.liveSync?'Google Sheet':'Excel')+' đang màu đen (đã xong). Hãy bỏ màu đen trên tab sheet nếu muốn bỏ đánh dấu.');
      return;
    }
    const patch={done:!entry.progress?.done};
    if(entry.id===activePdfEntryId&&pageInfo.total>0){
      patch.lastPage=pageInfo.page||1;
      patch.totalPages=pageInfo.total;
    }
    const saved=await persistPdfProgress(entry.id,patch);
    if(saved)tell((saved.done?'Đã đánh dấu xong ':'Đã bỏ đánh dấu xong ')+entry.name+(matchedStatus.sheetDone&&!saved.done?' (vẫn giữ ✓ vì tab sheet đang màu đen)':''));
  }
  function syncSheetForPdf(pdfName,announce=false){
    if(!autoMatchSheet||!pdfName||!excelFile||state.frozen||state.editing||!state.sheets?.length)return null;
    const matched=findMatchingSheet(pdfName,state.sheets);
    if(!matched)return null;
    if(matched.id!==state.sheetId){
      excel.selectSheet(matched.id);
      if(announce)tell('Đã khớp sheet “'+matched.name+'” theo '+pdfName);
    }else if(announce){
      tell('Đang ở đúng sheet “'+matched.name+'” khớp với '+pdfName);
    }
    return matched;
  }
  function toggleAutoMatchSheet(){
    autoMatchSheet=!autoMatchSheet;
    remember();
    if(autoMatchSheet&&pdfFile){
      const matched=syncSheetForPdf(pdfFile.name,true);
      if(!matched&&excelFile)tell('Đã bật tự khớp sheet theo tên PDF (chưa có sheet khớp tên hiện tại).');
    }else{
      tell(autoMatchSheet?'Đã bật tự khớp sheet theo tên PDF.':'Đã tắt tự khớp sheet theo tên PDF.');
    }
  }
  function applyPdfFolder(folder){
    if(!folder){pdfFolder=null;activePdfEntryId='';return;}
    pdfFolder={name:folder.name,entries:folder.entries||[]};
    activePdfEntryId=folder.activeEntryId||'';
  }
  async function openPdfFolder(){
    await run(async()=>{
      const folder=await selectPdfFolder(pdfFile?.id||null);
      if(!folder)return;
      applyPdfFolder(folder);
      revealPane('pdf');
      tell(folder.entries.length
        ?'Đã mở thư mục PDF “'+folder.name+'” ('+folder.entries.length+' file) — chọn tab ở thanh dưới để tải.'
        :'Thư mục “'+folder.name+'” không có file PDF nào.');
    });
  }
  async function refreshFolder(){
    if(!pdfFolder)return;
    await run(async()=>{
      const folder=await refreshPdfFolder(pdfFile?.id||null);
      if(!folder)return;
      applyPdfFolder(folder);
      tell('Đã làm mới thư mục “'+folder.name+'” · '+folder.entries.length+' file PDF.');
    });
  }
  async function selectPdfFolderEntry(entry){
    if(!entry||(entry.id===activePdfEntryId&&pdfFile)||busy||overlayEditTarget)return;
    let switched=false;
    await run(async()=>{
      await flushPdfProgress();
      const old=pdfFile;
      loadingPdfEntryId=entry.id;
      let file=null;
      try{
        file=await openPdfEntry(entry.id);
        const initialPage=entry.progress?.lastPage>1?entry.progress.lastPage:1;
        await loadFile('pdf',file,{initialPage});
        activePdfEntryId=entry.id;
        revealPane('pdf');
        marks=[];
        switched=true;
        await closeFile(old).catch(()=>{});
        restoreNotice='';
        try{await rememberDocument(file);}
        catch(e){restoreNotice='Đã mở tệp nhưng chưa nhớ được cho lần sau: '+String(e?.message||e);}
      }catch(e){
        if(file)await closeFile(file).catch(()=>{});
        throw e;
      }finally{
        loadingPdfEntryId='';
      }
    });
    if(switched){
      await tick();
      clearProgressTimer();
      const total=pdf?.getSnapshot?.()?.total||pageInfo.total;
      const page=pdf?.currentNumber?.()||pageInfo.page||1;
      if(total>0&&(!entry.progress||entry.progress.lastPage!==page||entry.progress.totalPages!==total)){
        persistPdfProgress(entry.id,{lastPage:page,totalPages:total});
      }
      const matched=syncSheetForPdf(entry.name);
      if(matched)tell('Đã mở '+entry.name+' · Tự khớp sheet “'+matched.name+'”');
    }
  }
  async function restoreLastFiles(){
    await run(async()=>{
      try{
        const result=await loadRememberedDocuments({restore:restoreDocuments,load:loadFile,close:closeFile,onPdfFolder:applyPdfFolder});
        // Keep the saved pane layout, unless its only visible file could not open.
        if(result.loaded.length&&!result.loaded.some(kind=>paneVisible(paneMode,kind)))revealPane(result.loaded[0]);
        restoreNotice=result.warnings.length?result.warnings.join(' ')+' Hãy chọn lại tệp bằng nút Mở/Đổi Excel hoặc PDF.':'';
        if(result.loaded.length)tell('Đã mở lại tệp lần trước: '+result.loaded.map(kind=>kind==='excel'?excelFile.name:pdfFile.name).join(' · '));
        else if(pdfFolder?.entries?.length&&!restoreNotice)tell('Đã nhớ thư mục PDF “'+pdfFolder.name+'” ('+pdfFolder.entries.length+' file) — chọn tab ở thanh dưới để tải.');
        else if(restoreNotice)tell('Không mở lại được tệp lần trước. Hãy chọn tệp để tiếp tục.');
        if(result.loaded.includes('pdf')&&pdfFolder&&activePdfEntryId){
          const entry=pdfFolder.entries.find(e=>e.id===activePdfEntryId);
          if(entry?.progress?.lastPage>1)pdf?.goPage(entry.progress.lastPage);
        }
      }catch(e){
        restoreNotice='Không khôi phục được tệp lần trước: '+String(e?.message||e)+'. Bạn vẫn có thể chọn tệp để mở.';
        tell(restoreNotice);
      }
    });
    if(excelFile&&pdfFile){await tick();syncSheetForPdf(pdfFile.name);}
  }
  async function openGoogleSheet(url){
    if(busy||overlayEditTarget)return false;
    menu=false;viewMenu=false;settingsMenu=false;
    busy=true;
    let opened=false;
    try{
      const old=excelFile;
      if(!(await guard('mở Google Sheet')))return false;
      const loaded=await excel.loadGoogleSheet(url);
      excelFile={...loaded,kind:'gsheet'};
      restoreNotice='';
      forgetDocument('excel').catch(()=>{});
      rememberRecentSheet(localStorage,loaded);
      revealPane('excel');
      marks=[];
      if(old&&!old.liveSync)await closeFile(old).catch(()=>{});
      integrationHub.bridge.emit('excel:loaded',{name:loaded.name});
      tell('Đã mở Google Sheet '+loaded.name+' (đồng bộ realtime).');
      opened=true;
    }catch(e){
      error(e);
      throw e;
    }finally{
      busy=false;
    }
    if(opened){await tick();excel.focusGrid();if(pdfFile)syncSheetForPdf(pdfFile.name);}
    return opened;
  }
  async function open(kind,reload=false) {
    let focusExcel=false, opened=false;
    if(kind==='pdf'&&!reload&&!busy&&!overlayEditTarget)await flushPdfProgress();
    await run(async()=>{
      const old=kind==='excel'?excelFile:pdfFile;
      if(reload&&!old)return;
      if(kind==='excel'&&reload&&old?.liveSync){
        if(!(await guard('tải lại Google Sheet')))return;
        await excel.reloadGoogleSheet();
        focusExcel=true;
        opened=true;
        return;
      }
      if(kind==='excel'&&!(await guard(reload?'tải lại Excel':'đổi Excel')))return;
      const file=reload?await reopen(old):await choose(kind);
      if(!file)return;
      try{
        await loadFile(kind,file);focusExcel=kind==='excel';opened=true;
      }catch(e){await closeFile(file).catch(()=>{});throw e}
      if(kind==='pdf'&&!reload){
        if(pdfFolder){
          const updated=await refreshPdfFolder(file.id).catch(()=>null);
          if(updated)applyPdfFolder(updated);else activePdfEntryId='';
        }else activePdfEntryId='';
      }
      revealPane(kind);
      marks=[];
      if(old&&!old.liveSync)await closeFile(old).catch(()=>{});
      restoreNotice='';
      try{await rememberDocument(file);}
      catch(e){restoreNotice='Đã mở tệp nhưng chưa nhớ được cho lần sau: '+String(e?.message||e);}
    });
    if(focusExcel){await tick();excel.focusGrid();}
    if(opened&&!reload&&excelFile&&pdfFile){await tick();syncSheetForPdf(pdfFile.name);}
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
  function menuAction(fn){toolsMenu=false;menu=false;viewMenu=false;settingsMenu=false;fn()}
  async function openCatalogTool(kind){
    if(!excelFile||busy||overlayEditTarget)return;
    try{await excel.openCatalogTool(kind,excelFile.serial_key);}
    catch(e){error(e);}
  }
  function toggleSettingsMenu(e){
    if(settingsMenu){settingsMenu=false;return;}
    menu=false;viewMenu=false;
    settingsMenuRight=shouldAlignRight(e.currentTarget,'',216);
    settingsMenu=true;
  }
  async function findExcel(replace=false){if(!excelFile||busy||overlayEditTarget)return;revealPane('excel');await tick();await excel.find(replace);}
  function inputFocus(node){return !!node?.closest?.('input,textarea,select,[contenteditable]:not([contenteditable="false"]),[role="textbox"]')}
  function handleKey(e){
    if(e.isComposing||e.keyCode===229)return;
    const code=chord(e);
    if(isReloadKey(code))e.preventDefault();
    if(prefs?.open&&recording){
      if(!code)return;
      e.preventDefault();e.stopPropagation();
      if(code==='Escape'&&!isPdfPageAction(recording)){recording='';return}
      if(Object.entries(draft).some(([k,v])=>k!==recording&&v===code)){
        keyIssue='Phím này đã gán cho lệnh khác. Chọn phím khác hoặc đổi lệnh đang dùng trước.';return;
      }
      if(!validShortcut(recording,code)){
        keyIssue='Không đọc được phím này hoặc phím không hợp lệ.';return;
      }
      draft={...draft,[recording]:code};recording='';keyIssue='';return;
    }
    if(overlayEditTarget){
      if(code==='Mod+S'||code==='Mod+Shift+S'){e.preventDefault();e.stopPropagation();saveInlineAndFile(code==='Mod+Shift+S');}
      else if(code==='Escape'){e.preventDefault();e.stopPropagation();cancelOverlayEdit();}
      return;
    }
    // Danh sách chọn đang mở tự xử lý các phím này; phím tắt khác vẫn hoạt động.
    if(/^(?:Arrow(?:Up|Down)|Enter|Escape|Tab|Home|End)$/.test(code)&&e.target?.closest?.('[role="combobox"][aria-expanded="true"]'))return;
    if(dialogOpen())return;
    const input=inputFocus(e.target);
    const protectedFocus=!!e.target?.closest?.('.excel-slot,.sheet-switch,[role="tablist"],.cell-tools,.menulist,button,a[href],[role="button"]');
    const scrollKey=shortcutAction(e,keymap,{input,busy,editing:state.editing,pdfVisible,pdfLoaded:!!pdfFile,excelVisible,protectedFocus});
    if(scrollKey){
      e.preventDefault();e.stopPropagation();
      if(scrollKey==='overlayRowDec'||scrollKey==='overlayRowInc'){
        if(!overlayOn)tell('Bật Chữ nổi trước khi chỉnh hàng.');
        else setOverlayRow(rowOfPage(overlayView,pageInfo.page)+(scrollKey==='overlayRowInc'?1:-1));
        return;
      }
      if(scrollKey==='overlayToggle'){toggleOverlay();return;}
      const which=scrollKey.startsWith('pdf')?'pdf':'excel';
      const page={pdfPrev:pageInfo.page-1,pdfNext:pageInfo.page+1,pdfFirst:1,pdfLast:pageInfo.total}[scrollKey];
      if(page!==undefined)pdf?.goPage(page);
      else if(paneVisible(paneMode,which))(which==='pdf'?pdf:excel)?.scrollByPx(steps[which]*(scrollKey.endsWith('Up')?-1:1));
      return;
    }
    if(nativeFullscreen&&!input&&e.key==='Escape'){e.preventDefault();fullscreen();return}
    if((menu||viewMenu||settingsMenu||toolsMenu)&&e.key==='Escape'){toolsMenu=false;menu=false;viewMenu=false;settingsMenu=false;e.preventDefault();return}
    if(code==='Mod+A'&&!input&&!busy&&excelFile&&e.target?.closest?.('.excel-slot')){
      e.preventDefault();e.stopPropagation();excel.selectAll();excel.focusGrid();return;
    }
    const fn={
      'Mod+O':()=>open('excel'),'Mod+Shift+O':()=>open('pdf'),'Mod+S':()=>saveCurrent(),
      'Mod+Shift+S':()=>saveCurrent(true),'Mod+F':()=>findExcel(false),'Mod+H':()=>findExcel(true),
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
      split=Math.max(18,Math.min(82,Number(s.split)||50));swapped=s.swapped===true;editTools=s.editTools!==false;enterDown=true;autoMatchSheet=s.autoMatchSheet!==false;
      overlaySettings=normalizeOverlay(s.overlaySettings);
      if(typeof s.quickHighlightColor==='string' && /^#[0-9a-f]{6}$/i.test(s.quickHighlightColor))quickHighlightColor=s.quickHighlightColor.toLowerCase();
      excelZoom=typeof s.excelZoom==='number'&&Number.isFinite(s.excelZoom)&&s.excelZoom>=0.25&&s.excelZoom<=5?s.excelZoom:1;
      excel.setEditTools?.(editTools);
      setPaneMode(normalizePaneMode(s.paneMode));
      excel.setZoomPercent(excelZoom*100);
    }catch{}
    const disposeTools=registerWorkspaceTools(integrationHub.bridge,{
      getContext:()=>({
        excel:excel?.getSnapshot?.()||null,
        pdf:pdf?.getSnapshot?.()||null,
        paneMode,swapped,overlayOn,overlaySettings:{...overlaySettings},unsaved
      }),
      readSheet:sheetId=>excel?.readSheetData(sheetId),
      editCells:(changes,sheetId)=>excel?.applyCellEdits(changes,sheetId),
      goToCell:location=>excel?.goToLocation(location),
      goToPdfPage:page=>{pdf?.goPage(page);return pdf?.getSnapshot?.()||null;},
      rotatePdf:async()=>{await pdf?.rotate();return pdf?.getSnapshot?.()||null;},
      configureOverlay:({enabled,settings}={})=>{
        if(settings)changeOverlay(settings);
        if(typeof enabled==='boolean'&&enabled!==overlayOn)toggleOverlay();
        return {overlayOn,overlaySettings:{...overlaySettings}};
      },
      saveDocument:copy=>save(copy)
    });
    document.addEventListener('keydown',handleKey,true);
    restoreLastFiles();
    (async()=>{
      try {
        const {getCurrentWindow}=await import('@tauri-apps/api/window');if(!alive)return;
        windowApi=getCurrentWindow();
        const unlisten=await windowApi.onCloseRequested(async e=>{
          e.preventDefault();if(closing||busy||dialogOpen())return;if(overlayEditTarget){tell('Nhận sửa hoặc hủy ô chữ nổi trước khi đóng.');return;}
          closing=true;busy=true;try{await flushPdfProgress();if(await guard('đóng ứng dụng'))await windowApi.destroy()}catch(err){error(err)}finally{closing=false;busy=false}
        });
        if(alive)closeListener=unlisten;else unlisten();
      }catch(err){error(err)}
    })();
    return ()=>{alive=false;clearProgressTimer();disposeTools();closeListener?.();document.removeEventListener('keydown',handleKey,true)};
  });
  $: document.title=(unsaved?'● ':'')+(excelFile?.name||'Đối chiếu Excel')+' · '+(pdfFile?.name||'PDF');
</script>

<svelte:window on:blur={endSplit} on:pointerdown={e=>{if(toolsMenu&&!e.target.closest('.tools-menu-wrap'))toolsMenu=false;if(menu&&!e.target.closest('.options'))menu=false;if(viewMenu&&!e.target.closest('.view-menu-wrap'))viewMenu=false;if(settingsMenu&&!e.target.closest('.settings-menu-wrap'))settingsMenu=false;}}/>
<main>
  <nav class="global" aria-label="Thanh công cụ chính" inert={!!overlayEditTarget}>
    {#each ['excel','pdf'] as kind}
      {@const name=kind==='excel'?'Excel':'PDF'}
      {@const file=kind==='excel'?excelFile:pdfFile}
      <button class="open" on:click={()=>open(kind)} disabled={busy} title={kind==='excel'?mod+'+O':mod+'+Shift+O'}>{file?'Đổi':'Mở'} {name}</button>
      {#if kind==='excel'}
        <button class="gsheet-btn" on:click={()=>gsheetDialog.open(excelFile?.liveSync?excelFile.url:'')} disabled={busy} title="Mở và sửa trực tiếp Google Sheet từ đường link">Mở Google Sheet…</button>
      {/if}
    {/each}
    <div class="view-menu-wrap">
      <button class:view-active={viewMenu||paneMode!=='both'} aria-haspopup="menu" aria-expanded={viewMenu} on:click={()=>{viewMenu=!viewMenu;menu=false;settingsMenu=false;}}>View ▾</button>
      {#if viewMenu}<div class="menulist view-menulist" role="group" aria-label="Hiển thị">
        {#each ['excel','pdf'] as kind}
          {@const name=kind==='excel'?'Excel':'PDF'}
          {@const file=kind==='excel'?excelFile:pdfFile}
          {@const shown=paneVisible(paneMode,kind)}
          <button aria-pressed={shown}
            disabled={busy||(shown&&paneMode!=='both')||(shown&&kind==='excel'&&state.editing)}
            title={shown?(paneMode!=='both'?'Phải giữ ít nhất một khung đang hiện':'Ẩn khung, giữ tài liệu đang mở'):file?'Hiện lại tài liệu đang mở':'Hiện khung và chọn tệp'}
            on:click={()=>{viewMenu=false;togglePane(kind);}}>
            <span>{shown?'Ẩn '+name:file?'Hiện '+name:'Mở '+name}</span><span>{shown?'✓':''}</span>
          </button>
        {/each}
      </div>{/if}
    </div>
    <i></i>{#if excelFile?.liveSync}
      <button
        class="sync-pill"
        class:syncing={liveSyncState.status==='syncing'}
        class:error={liveSyncState.status==='error'}
        disabled={busy}
        title={liveSyncState.error||'Google Sheet tự động đồng bộ hai chiều (bấm để thử đồng bộ ngay)'}
        on:click={()=>saveCurrent(false,true)}
      >
        {liveSyncState.status==='error'?'● Lỗi đồng bộ · Thử lại':liveSyncState.status==='syncing'?'● Đang đồng bộ…':unsaved?'● Chưa đồng bộ':'● Đã đồng bộ'}
      </button>
    {:else}
      <button class="icon-tool" class:dirty-save={unsaved} on:click={()=>saveCurrent()} disabled={busy||!excelFile} title={'Lưu ('+mod+'+S)'} aria-label="Lưu">
        <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M3 2.5H11.2L13.5 4.8V13A.5.5 0 0 1 13 13.5H3A.5.5 0 0 1 2.5 13V3A.5.5 0 0 1 3 2.5Z"/>
          <path d="M5 2.5V6H10.2V2.5"/><rect x="4.8" y="9" width="6.4" height="4.5"/>
        </svg>{#if unsaved}<span class="save-dot" aria-hidden="true"></span>{/if}
      </button><button class="icon-tool" on:click={()=>saveCurrent(true)} disabled={busy||!excelFile} title={'Lưu bản sao ('+mod+'+Shift+S)'} aria-label="Lưu bản sao">
        <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M3 2.5H10.5L12.5 4.5V8M3 2.5A.5.5 0 0 0 2.5 3V13A.5.5 0 0 0 3 13.5H7.5"/>
          <path d="M4.8 2.5V5.5H9.5V2.5"/><path d="M4.8 13.5V9H8"/>
          <path d="M12 9.5V14.5M9.5 12H14.5"/>
        </svg>
      </button>
    {/if}
    <div class="tools-menu-wrap">
      <button class:view-active={toolsMenu} aria-expanded={toolsMenu} aria-haspopup="menu"
        on:click={()=>{toolsMenu=!toolsMenu;menu=false;viewMenu=false;settingsMenu=false;}}>Công cụ hồ sơ ▾</button>
      {#if toolsMenu}
        <div class="menulist" role="group" aria-label="Công cụ hồ sơ">
          <button disabled={!excelFile||busy||state.frozen} on:click={()=>menuAction(()=>openCatalogTool('serials'))}>Đánh lại STT hàng loạt…</button>
          <button disabled={!excelFile||busy||state.frozen} on:click={()=>menuAction(()=>openCatalogTool('highlights'))}>Kiểm tra lỗi hồ sơ…</button>
          <button disabled={!excelFile||busy||state.frozen} on:click={()=>menuAction(()=>openCatalogTool('missingVolumes'))}>Báo cáo tập bị thiếu…</button>
          <button disabled={!excelFile||busy||state.frozen} on:click={()=>menuAction(()=>openCatalogTool('duplexPrint'))}>In sheet hai mặt…</button>
          <button disabled={!excelFile||busy||!state.canFormatCatalog} title={state.editReason}
            on:click={()=>menuAction(()=>openCatalogTool('catalogFormat'))}>Chuẩn hóa định dạng mục lục…</button>
          {#if excelFile?.liveSync}
            <hr>
            <button disabled={busy||state.frozen||!state.canReorderSheets} on:click={()=>menuAction(()=>openCatalogTool('sortTabs'))}>Sắp xếp tất cả tab…</button>
          {/if}
        </div>
      {/if}
    </div>
    <div class="options"><button aria-haspopup="menu" aria-expanded={menu} on:click={()=>{menu=!menu;viewMenu=false;settingsMenu=false;}}>Tùy chọn ▾</button>
      {#if menu}<div class="menulist" role="group" aria-label="Tùy chọn">
        <button disabled={busy} on:click={()=>menuAction(openPdfFolder)}>Mở thư mục PDF…</button>
        {#if pdfFolder?.entries?.length}<button disabled={busy} on:click={()=>menuAction(()=>pdf?.findPdfFile())}>Tìm file PDF ({pdfFolder.entries.length})</button>{/if}
        <button disabled={!excelFile||busy} on:click={()=>menuAction(()=>excel.findSheet())}>Tìm sheet <kbd>{mod}+G</kbd></button>
        <button disabled={!excelFile||busy} on:click={()=>menuAction(()=>findExcel(false))}>Tìm trong Excel <kbd>{mod}+F</kbd></button>
        <button disabled={!excelFile||busy} on:click={()=>menuAction(()=>findExcel(true))}>Thay thế <kbd>{mod}+H</kbd></button>
        <button disabled={!excelFile||!pdfFile||busy} on:click={addMark}>Ghim ô và trang hiện tại</button>
        <button disabled={!marks.length} on:click={()=>{markError='';show(marksDialog)}}>Mốc đối chiếu ({marks.length})</button>
        <button disabled={busy||!!state.editing} on:click={showPositionPresets}>Vị trí chữ nổi đã lưu</button>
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
    <div class="settings-menu-wrap">
      <button class="icon-tool" class:view-active={settingsMenu} title="Cài đặt" aria-label="Cài đặt" aria-haspopup="menu" aria-expanded={settingsMenu} on:click={toggleSettingsMenu}>
        <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.35" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M6.7 2H9.3L9.7 3.5C10.1 3.7 10.5 3.9 10.9 4.2L12.4 3.7L13.7 5.9L12.5 7C12.6 7.3 12.6 7.7 12.6 8C12.6 8.3 12.6 8.7 12.5 9L13.7 10.1L12.4 12.3L10.9 11.8C10.5 12.1 10.1 12.3 9.7 12.5L9.3 14H6.7L6.3 12.5C5.9 12.3 5.5 12.1 5.1 11.8L3.6 12.3L2.3 10.1L3.5 9C3.4 8.7 3.4 8.3 3.4 8C3.4 7.7 3.4 7.3 3.5 7L2.3 5.9L3.6 3.7L5.1 4.2C5.5 3.9 5.9 3.7 6.3 3.5Z"/>
          <circle cx="8" cy="8" r="2"/>
        </svg>
      </button>
      {#if settingsMenu}
        <div class="menulist settings-menulist" class:align-right={settingsMenuRight} role="group" aria-label="Cài đặt">
          <button on:click={showKeys}><span>Phím tắt</span></button>
          <label class="setting-row">
            <span>Màu đánh dấu ô</span>
            <input type="color" value={quickHighlightColor} on:change={e=>{
              quickHighlightColor=e.currentTarget.value;
              if(!remember())tell('Không lưu được màu đánh dấu ô trên máy.');
            }}/>
          </label>
          <hr/>
          <div class="setting-section">Tốc độ cuộn (px)</div>
          {#each ['excel','pdf'] as kind}
            <label class="setting-row">
              <span>{kind==='excel'?'Excel px':'PDF px'}</span>
              <SelectMenu editable size="sm" width="76px" align="right" inputmode="decimal" ariaLabel={kind+' pixel mỗi nấc'}
                value={String(steps[kind])} options={STEP_PRESETS} onchange={text=>adjust(kind,text)}/>
            </label>
          {/each}
        </div>
      {/if}
    </div>
  </nav>
  {#if restoreNotice}<div class="restore-notice" role="status"><span>{restoreNotice}</span><button aria-label="Đóng thông báo mở lại tệp" on:click={()=>restoreNotice=''}>Đóng</button></div>{/if}
  {#if !excelVisible}<div class="sheet-switch" inert={busy||!!overlayEditTarget}>
    <button aria-label="Tab trước" title="Tab Excel trước" disabled={!excelFile||state.sheetIndex<=0} on:click={()=>run(()=>excel.stepSheet(-1))}>‹ Trước</button>
    <SheetTabs sheets={state.sheets||[]} activeId={state.sheetId||''} disabled={!excelFile||state.frozen} reorderable={state.canReorderSheets===true} onselect={id=>excel.selectSheet(id)} onmenu={id=>excel.sheetMenu(id)} onmove={(id,index)=>excel.moveSheet(id,index)} onmarkblack={state.canReorderSheets?id=>excel.markSheetBlack(id):null}/>
    <button title={'Tìm sheet (Ctrl+G)'+(doneSheetCount>0?' · Đã xong '+doneSheetCount+'/'+state.sheetCount+' (tab đen)':'')} disabled={!excelFile||state.frozen} on:click={()=>excel.findSheet()}>{state.sheetCount?state.sheetIndex+1:0}/{state.sheetCount||0}{doneSheetCount>0?' · '+doneSheetCount+'✓':''} ▾</button>
    <button aria-label="Tab sau" title="Tab Excel sau" disabled={!excelFile||state.sheetIndex>=state.sheetCount-1} on:click={()=>run(()=>excel.stepSheet(1))}>Sau ›</button>
  </div>{/if}
  <div class="panes" bind:this={container} style:grid-template-columns={paneMode==='both'?split+'fr 7px '+(100-split)+'fr':'minmax(0,1fr)'}>
    <div class="excel-slot" class:parked={!excelVisible} bind:this={excelSlot} inert={!excelVisible||busy||!!overlayEditTarget}
      style:grid-column={paneColumn(paneMode,'excel',swapped)} style:--park-width={parked.excel.width+'px'} style:--park-height={parked.excel.height+'px'}><ExcelPane bind:this={excel} localDocId={excelFile&&!excelFile.liveSync?excelFile.id:''} scrollStep={steps.excel} {enterDown} {overlayRow} {overlayCols} onstate={updateExcelState} onoverlay={v=>overlaySnapshot=v} onzoomchange={v=>{excelZoom=v;remember()}}
        onauditjump={followAuditIssue} oncheckcatalog={()=>openCatalogTool('highlights')} onshowexcel={()=>revealPane('excel')}/></div>
    <!-- svelte-ignore a11y_no_noninteractive_tabindex a11y_no_noninteractive_element_interactions -->
    {#if paneMode==='both'}<div class="splitter" inert={!!overlayEditTarget} role="separator" aria-label="Độ rộng hai khung" aria-orientation="vertical" aria-valuemin={18} aria-valuemax={82} aria-valuenow={Math.round(split)} tabindex="0"
      on:pointerdown={e=>{e.currentTarget.setPointerCapture(e.pointerId);dragging=true}}
      on:pointermove={moveSplitter} on:pointerup={endSplit} on:lostpointercapture={endSplit}
      on:dblclick={()=>{split=50;remember()}} on:keydown={e=>{if(['ArrowLeft','ArrowRight'].includes(e.key)){split=Math.max(18,Math.min(82,split+(e.key==='ArrowLeft'?-2:2)));remember();e.preventDefault()}}}></div>{/if}
    <div class="pdf-slot" class:parked={!pdfVisible} bind:this={pdfSlot} inert={!pdfVisible}
      style:grid-column={paneColumn(paneMode,'pdf',swapped)} style:--park-width={parked.pdf.width+'px'} style:--park-height={parked.pdf.height+'px'}><PdfPane onpresets={showPositionPresets} pageKeys={keymap} paneActive={pdfVisible} bind:this={pdf} scrollStep={steps.pdf} onmessage={tell} {overlayOn} canOverlay={!!excelFile&&!!pdfFile} ontoggleoverlay={toggleOverlay} overlaySettings={overlayView} {overlay} onrow={setOverlayRow} onresetrows={resetOverlayRows} onlocate={locateSelectedRow} highlightColor={quickHighlightColor} overlayMaxCol={overlaySnapshot?.model?.maxCol||1} onpage={v=>pageInfo=v} onoverlaychange={changeOverlay} onoverlayedit={openOverlayEdit} onoverlayhighlight={highlightOverlayCell} {overlaySnapshot} overlayBusy={busy} editTarget={overlayEditTarget} draft={overlayDraft} saving={overlaySaving} editError={overlayError} onmoveoverlay={moveOverlay} ondraft={v=>{draftLatest=v;}} onapply={saveOverlayEdit} oncancel={cancelOverlayEdit} folderName={pdfFolder?.name||''} folderEntries={pdfFolder?.entries||[]} activeFolderEntryId={activePdfEntryId} loadingEntryId={loadingPdfEntryId} {autoMatchSheet} hasExcel={!!excelFile} sheets={sheetTabs} isLiveSheet={!!excelFile?.liveSync} onopenfolder={openPdfFolder} onselectentry={selectPdfFolderEntry} onrefreshfolder={refreshFolder} ontoggleautomatch={toggleAutoMatchSheet} ontoggledone={toggleEntryDone}/></div>
  </div>
  <footer><span class="lamp" class:dirty={unsaved}></span><span class="status" role="status" title={status}>{unsaved?'Chưa lưu · ':''}{status}</span>
    <b>R5.5 · Desktop</b></footer>
</main>
<dialog bind:this={leave} on:cancel={e=>{e.preventDefault();decide('cancel')}}><h2>Lưu các ô đã sửa?</h2>
  <p><strong>{excelFile?.name||'Bảng Excel'}</strong> có thay đổi. Bạn đang {dirtyChoice?.action||'rời bảng'}.</p>
  {#if leaveError}<p role="alert">{leaveError}</p>{/if}
  <div class="dialog-buttons"><button disabled={leaveSaving} on:click={()=>decide('cancel')}>Quay lại</button><button disabled={leaveSaving} on:click={()=>decide('discard')}>Bỏ thay đổi</button><button disabled={leaveSaving} class="primary" on:click={()=>decide('save')}>{leaveSaving?'Đang lưu…':'Lưu rồi tiếp tục'}</button></div>
</dialog>
<dialog class="preferences" bind:this={prefs} on:close={()=>{recording='';keyIssue=''}}><h2>Phím tắt thao tác nhanh</h2><p class="pref-lead">Chọn phím bên phải rồi nhấn phím hoặc tổ hợp mới để gán.</p>
  {#each Object.entries(labels) as [id,label]}
    {#if id==='pdfPrev'}<div class="page-key-note"><strong>Chuyển trang PDF</strong><button on:click={useSinglePageKeys}>Dùng F7 / F8</button></div>{#if keyIssue&&!recording}<p class="key-alert" role="alert">{keyIssue}</p>{/if}{/if}
    {#if id==='overlayRowDec'}<div class="page-key-note"><strong>Chữ nổi</strong></div>{/if}
    <div class="keyrow"><span>{label}</span><div class="binding-controls"><button aria-label={'Đổi phím '+label} on:click={()=>{recording=id;keyIssue=''}}>{recording===id?'Nhấn phím mới…':readable(draft[id]||defaultKeys[id])}</button>{#if recording===id}<button class="cancel-recording" on:click={()=>{recording='';keyIssue=''}}>Hủy gán</button>{/if}</div></div>
    {#if keyIssue&&recording===id}<p class="key-alert" role="alert">{keyIssue}</p>{/if}
  {/each}
  <p class="preference-hint">Tạm ngưng khi nhập liệu, sửa ô hoặc mở hộp thoại. Phím đơn ưu tiên dùng ở khung PDF.</p>
  <div class="dialog-buttons"><button on:click={()=>{draft={...defaultKeys};recording='';keyIssue=''}}>Phím mặc định</button><button on:click={()=>prefs.close()}>Hủy</button><button class="primary" on:click={acceptKeys}>Lưu phím</button></div>
</dialog>
<dialog bind:this={help}><h2>Đối chiếu Excel và PDF</h2>
  <p>Mở Excel và PDF. Nút Ẩn/Hiện riêng từng khung cho phép xem một hoặc cả hai tài liệu; khung còn lại tự mở rộng. Nếu chưa mở tệp, nút Mở sẽ cho chọn tệp. Ẩn không đóng tài liệu. Tên sheet và số trang chọn độc lập.</p>
  <p>Ứng dụng nhớ tệp Excel và PDF được mở thành công gần nhất, tự mở lại khi khởi động. Nếu tệp đã chuyển hoặc xóa, chọn lại tệp bằng nút Mở/Đổi.</p>
  <dl><dt>{mod}+O / {mod}+Shift+O</dt><dd>Mở Excel / mở PDF</dd><dt>{mod}+G</dt><dd>Tìm tên sheet</dd><dt>Enter / F2</dt><dd>Sửa ô đang chọn</dd><dt>{mod}+F / {mod}+H</dt><dd>Tìm / thay thế trong bảng</dd><dt>{mod}+A, {mod}+C</dt><dd>Chọn và sao chép toàn bộ sheet đang mở</dd><dt>Shift+Space / Ctrl+Space</dt><dd>Chọn cả hàng / chọn cả cột</dd><dt>{mod}+D</dt><dd>Điền từ hàng trên vào ô hoặc cả hàng đã chọn</dd><dt>{mod}+S / {mod}+Shift+S</dt><dd>Lưu file gốc / lưu bản sao</dd></dl>
  <p>Chữ nổi ({readable(keymap.overlayToggle)}): mở cả hai tệp, chọn sheet và các cột cần dò. Chọn “Bảng dò” để chữ nằm dưới bản scan. Cuộn PDF để đổi hàng; dùng nút Sửa, Đánh dấu hoặc nhấp đúp chữ.</p>
  <p>Văn bản nhiều trang: ở trang nối tiếp bấm − ({readable(keymap.overlayRowDec)}) để giữ hàng trên. Các trang sau tự dời theo; app nhớ riêng cho từng sheet và tệp PDF.</p>
  <p>Lưu nhiều bộ vị trí chữ nổi: chọn Tùy chỉnh → “Vị trí đã lưu” trên thanh chữ nổi hoặc trong Tùy chọn. Nhập tên và lưu vị trí hiện tại. Chọn “Dùng lại” để áp dụng bộ đã lưu; các bộ vẫn còn sau khi mở lại ứng dụng.</p>
  <p>Nhấp tên tab để chuyển sheet. Nhấp đúp để đổi màu tab thành đen. Nhấp phải để mở các thao tác khác. Ctrl+G tìm nhanh theo tên. Trong thanh tab, dùng ←/→ hoặc Home/End để chọn sheet.</p>
  <p>Vào Công cụ hồ sơ → Đánh lại STT hàng loạt để xem trước các ô cột A cần sửa, từ A5 trên từng tab có tên bắt đầu bằng số. Nhấp vào tên tab để xem từng ô. Nút Khôi phục STT mở bản sao lưu gần nhất trên máy.</p>
  <p>Vào Công cụ hồ sơ → Kiểm tra lỗi hồ sơ (hoặc nút Kiểm tra). Chọn sheet và nội dung cần kiểm tra rồi bấm Quét. Lọc theo loại lỗi hoặc gõ để tìm; mọi lỗi được tích sẵn, bỏ tích ô không muốn tô rồi bấm Tô đỏ.</p>
  <p>Bấm vào một lỗi hoặc “Sửa lần lượt” để sửa ngay trong bảng. Danh sách nằm dưới bảng, tự cập nhật sau mỗi lần sửa; bấm “Lỗi tiếp” để đi tiếp, tự sang sheet khác. Đang bật Chữ nổi đúng hồ sơ thì PDF mở theo trang của hàng có lỗi.</p>
  <p>Trên Google Sheets, bấm Tạo tab Report sau khi quét để lưu toàn bộ kết quả vào một tab mới. Tên tab có ngày giờ tạo báo cáo theo giờ Việt Nam. Bấm Mở tab Report để xem.</p>
  <p>Trên Google Sheets, vào Công cụ hồ sơ → Sắp xếp tất cả tab. Xem thứ tự mới theo số hộp, hồ sơ và số phụ rồi bấm Áp dụng. Tab chữ lên đầu, tab ẩn giữ nguyên vị trí.</p>
  <p>Thư mục PDF: bấm “Thư mục PDF” ở chân khung PDF (hoặc trong Tùy chọn) để liệt kê toàn bộ file PDF thành các tab ngang; mỗi file chỉ tải khi bạn bấm chọn tab.</p>
  <p>Chuyển trang PDF: trang trước {readable(keymap.pdfPrev)}, trang sau {readable(keymap.pdfNext)}, trang đầu {readable(keymap.pdfFirst)}, trang cuối {readable(keymap.pdfLast)}. Chỉnh hàng khớp với trang đang xem: {readable(keymap.overlayRowDec)} / {readable(keymap.overlayRowInc)}. Đổi tổ hợp trong “Phím tắt”.</p>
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
<GoogleSheetDialog bind:this={gsheetDialog} currentId={excelFile?.liveSync?excelFile.spreadsheetId:''} onopen={openGoogleSheet} onstatus={tell}/>

<style>
  .restore-notice{display:flex;align-items:center;gap:12px;padding:7px 10px;background:#fff3df;color:#85561c;border-bottom:1px solid #e6cd9d;font-size:12px}.restore-notice span{flex:1;min-width:0;overflow-wrap:anywhere}.restore-notice button{flex:none}
  .panes{position:relative;overflow:hidden}
  .icon-tool{position:relative;display:inline-flex;align-items:center;justify-content:center;width:28px;height:27px;padding:0}
  .save-dot{position:absolute;top:3px;right:3px;width:5px;height:5px;border-radius:50%;background:#ca8b27}
  .view-menu-wrap,.settings-menu-wrap,.tools-menu-wrap{position:relative}
  .view-menulist{left:0;right:auto;width:185px}
  .settings-menulist{left:0;right:auto;width:210px;padding:6px}
  .settings-menulist.align-right{left:auto;right:0}
  .setting-section{font-size:11px;font-weight:600;color:#52667a;padding:3px 6px}
  .setting-row{justify-content:space-between;padding:4px 6px;font-size:12.5px}
  .setting-row input{width:76px;height:26px;text-align:right}
  .setting-row input[type="color"]{width:38px;padding:2px;cursor:pointer}
  .view-active{color:#235d49;background:#e8f1ed;border-color:#adc8bb;font-weight:600}
  /* Park the existing pane instead of display:none/unmount. Keep its real dimensions
     and scroll range; inert prevents pointer and keyboard interaction. */
  .panes>.parked{position:absolute;inset:0 auto auto 0;width:var(--park-width);height:var(--park-height);visibility:hidden;pointer-events:none;overflow:hidden}
  /* A modal sheet picker may be opened from the visible PDF navigation. */
  .panes>.parked :global(dialog[open]){visibility:visible;pointer-events:auto}
  .gsheet-btn{font-size:12px;color:#1e6b46;border-color:#9fc7b3;background:#f0f8f4}
  .sync-pill{font-size:12px;color:#1e6b46;background:#e6f4ec;border-color:#98c4ad;font-weight:600}
  .sync-pill.syncing{color:#8a5a14;background:#fff4df;border-color:#e5c588}
  .sync-pill.error{color:#a82424;background:#fdecec;border-color:#e2a2a2}
  .sheet-switch{display:flex;align-items:center;gap:5px;padding:3px 7px;background:#eef4f1;border-bottom:1px solid #cddad3;min-width:0}.sheet-switch>button{flex:none}
  .preferences{max-height:90dvh;overflow:auto}.pref-lead{margin:4px 0 12px;color:#4a6070}.preference-hint{color:#718491;font-size:12px;margin:12px 0 0}
  .preferences .keyrow{flex-wrap:wrap;column-gap:12px}.binding-controls{display:flex;align-items:center;gap:6px;margin-left:auto}.preferences .cancel-recording{min-width:0;font-size:11px;padding-inline:7px}
  .key-alert{margin:4px 0 8px;padding:6px 10px;border-radius:5px;background:#fef2f2;border:1px solid #fecaca;color:#b91c1c;font-size:12px;font-weight:600}
  .page-key-note{display:flex;align-items:center;justify-content:space-between;gap:12px;border-top:1px solid #e1e8ed;margin-top:12px;padding:12px 0 4px;font-size:12px}.page-key-note button{flex:none;color:#35654d}
</style>
