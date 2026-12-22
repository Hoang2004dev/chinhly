<script>
  import {onMount, tick} from 'svelte';
  import ExcelPane from './lib/ExcelPane.svelte';
  import PdfPane from './lib/PdfPane.svelte';
  import SheetTabs from './lib/SheetTabs.svelte';
  import OverlayPresets from './lib/OverlayPresets.svelte';
  import GoogleSheetDialog from './lib/GoogleSheetDialog.svelte';
  import SheetManagerPane from './lib/SheetManagerPane.svelte';
  import FocusBoxSettings from './lib/pdf/FocusBoxSettings.svelte';
  import SheetPdfPicker from './lib/pdf/SheetPdfPicker.svelte';
  import {normalizeFocusBoxes} from './lib/pdf/focus-boxes.js';
  import {createFocusTracker,excelLocationFromState,findProgressSheet,formatFocusProgress,normalizeFocusProgress,sameExcelLocation,sameWorkbook,stepFocusProgress} from './lib/pdf/focus-progress.js';
  import {matchSheetPdf} from './lib/pdf/pdf-folder.js';
  import {choose,readExcel,saveExcel,closeFile,reopen,rememberDocument,restoreDocuments,selectPdfFolder,refreshPdfFolder,openPdfEntry,stepPdfFile,openPairedDocument} from './lib/files.js';
  import {loadRememberedDocuments} from './lib/restore-files.js';
  import {defaultOverlay,normalizeOverlay,overlayTarget,assertOverlayEdit} from './lib/text-overlay.js';
  import {chord,defaultKeys,toolbarKeys,validShortcut,isPdfPageAction,normalizeKeymap,shortcutAction,stepValue} from './lib/keys.js';
  import {normalizePaneMode,paneVisible,showPaneMode,hidePaneMode,paneColumn,paneSize,normalizeWorkspaceLayout,activeWorkspacePanes,toggleWorkspacePane,revealWorkspacePane,paneGridColumns,workspacePaneColumn} from './lib/pane-layout.js';
  import {normalizePagePosition} from './lib/pdf-view.js';
  import {applyDocumentTheme,normalizeTheme} from './lib/theme.js';
  import {shouldAlignRight} from './lib/ui/popover.js';
  import {createIntegrationHub} from './lib/services/connector-registry.js';
  import {registerWorkspaceTools} from './lib/services/register-workspace-tools.js';
  const integrationHub=createIntegrationHub();
  export function getIntegrationHub(){return integrationHub;}
  let excel, pdf, excelFile=null, pdfFile=null, pdfFolder=null, activePdfEntryId='', loadingPdfEntryId='', state={}, busy=false, status='Mở Excel và PDF để bắt đầu đối chiếu.';
  let split=50, swapped=false, steps={excel:80,pdf:160}, keymap={...defaultKeys}, editTools=true, excelZoom=1;
  let pdfPagePosition=null, pdfPageDirection=null, pdfDark=false;
  let theme='light';
  let continuousPdf=false, pairingSheet=false, sheetPdfPicker, autoPairFiles=false;
  const sheetPdfChoices=new Map();
  let focusBoxes=[], focusSettingsOpen=false, focusSamplePage=1;
  let focusProgress=null, focusActive=false, focusProgressTracker=createFocusTracker(), viewPrefsReady=false;
  let overlayOn=false, overlaySettings={...defaultOverlay}, overlaySnapshot=null, pageInfo={page:0,total:0};
  let overlayEditTarget=null, overlayError='', overlaySaving=false;
  let paneMode='both', showCompare=true, managerVisible=false, managerSplit=42, excelSlot, pdfSlot, managerSlot, manager;
  let restoreNotice='';
  let parked={excel:{width:600,height:600},pdf:{width:600,height:600},manager:{width:600,height:600}};
  $: excelVisible=showCompare&&paneVisible(paneMode,'excel');
  $: pdfVisible=showCompare&&paneVisible(paneMode,'pdf');
  $: activePanes=activeWorkspacePanes({paneMode,showCompare,managerVisible},swapped);
  $: panesColumns=paneGridColumns(activePanes,split,managerSplit);
  function captureParked(){
    parked={
      excel:excelVisible?paneSize(excelSlot?.getBoundingClientRect(),parked.excel):parked.excel,
      pdf:pdfVisible?paneSize(pdfSlot?.getBoundingClientRect(),parked.pdf):parked.pdf,
      manager:managerVisible?paneSize(managerSlot?.getBoundingClientRect(),parked.manager):parked.manager
    };
  }
  function applyLayout(next){
    const layout=normalizeWorkspaceLayout(next);
    if(layout.paneMode===paneMode&&layout.showCompare===showCompare&&layout.managerVisible===managerVisible)return;
    captureParked();
    paneMode=layout.paneMode;showCompare=layout.showCompare;managerVisible=layout.managerVisible;
    remember();
  }
  function setPaneMode(next){
    next=normalizePaneMode(next);
    if(next===paneMode||overlayEditTarget)return;
    // Preserve actual geometry of a pane before hiding it. It remains mounted
    // (including worker, scroll position, selection and dirty workbook).
    captureParked();
    paneMode=next;remember();
  }
  async function togglePane(kind){
    if(busy||overlayEditTarget)return;
    if(kind==='manager'){
      applyLayout(toggleWorkspacePane({paneMode,showCompare,managerVisible},'manager'));
      return;
    }
    if(showCompare&&paneVisible(paneMode,kind)){
      if(kind==='excel'&&state.editing){tell('Nhận hoặc hủy ô Excel đang sửa trước khi ẩn khung.');return;}
      applyLayout(toggleWorkspacePane({paneMode,showCompare,managerVisible},kind));
    }else{
      applyLayout(toggleWorkspacePane({paneMode,showCompare,managerVisible},kind));
      await tick();
      if(kind==='pdf'&&!pdfFile&&pdfFolder)return;
      if(!(kind==='excel'?excelFile:pdfFile))await open(kind);
    }
  }
  function toggleManagerPane(){
    if(busy||overlayEditTarget)return;
    applyLayout(toggleWorkspacePane({paneMode,showCompare,managerVisible},'manager'));
    if(managerVisible){manager?.refreshLinks?.();void manager?.refreshAuth?.();}
  }
  function toggleManagerSolo(){
    if(busy||overlayEditTarget)return;
    if(showCompare&&state.editing){tell('Nhận hoặc hủy ô Excel đang sửa trước khi ẩn khung.');return;}
    applyLayout(showCompare?{paneMode,showCompare:false,managerVisible:true}:{paneMode,showCompare:true,managerVisible:true});
  }
  function revealPane(kind){
    applyLayout(revealWorkspacePane({paneMode,showCompare,managerVisible},kind));
  }
  $: overlay=overlayTarget(pairingSheet?null:overlaySnapshot,pageInfo,overlaySettings);
  $: overlayRow=overlayOn && excelVisible && pdfVisible && overlay.ready ? overlay.row : 0;
  function changeOverlay(patch){overlaySettings=normalizeOverlay({...overlaySettings,...patch});return remember();}
  function stepOverlayFirstRow(delta){
    const next=normalizeOverlay({...overlaySettings,firstRow:overlaySettings.firstRow+delta}).firstRow;
    if(next===overlaySettings.firstRow)return;
    changeOverlay({firstRow:next});
    tell('Từ hàng chữ nổi: '+next);
  }
  function toggleOverlay(){overlayOn=!overlayOn;if(overlayOn)revealPane('pdf');}
  function moveOverlay(positions,fromPointer=false){
    const saved=changeOverlay({positions:{...overlaySettings.positions,...positions}});
    if(fromPointer)pdf?.focusViewer();
    tell(saved?'Đã lưu bố cục chữ nổi theo cột.':'Đã di chuyển chữ; không lưu được cài đặt vị trí trên máy.');
  }
  function openOverlayEdit(target){
    if(!pdfVisible||!overlayOn||!target?.editable||busy||overlayEditTarget||dialogOpen())return false;
    try{assertOverlayEdit(target,overlaySnapshot);}catch(e){error(e);return false;}
    overlayEditTarget=target;overlayError='';
    return true;
  }
  async function closeOverlayEdit(){
    overlayEditTarget=null;overlayError='';
    await tick();
    if(pdfVisible&&!overlayEditTarget)pdf?.focusViewer();
  }
  function cancelOverlayEdit(){if(!overlaySaving)void closeOverlayEdit();}
  async function saveOverlayEdit(value=pdf?.getOverlayDraft()){
    if(overlaySaving||!overlayEditTarget||typeof value!=='string')return false;
    overlaySaving=true;overlayError='';const target=overlayEditTarget;
    try{
      await excel.editOverlayCell(target,value);
      if(focusActive&&excelLocation){
        focusProgress={fileName:excelLocation.fileName,workbookKey:excelLocation.workbookKey,sheet:target.sheet,sheetId:target.sheetId,cell:target.address,updatedAt:Date.now()};
        remember();
      }
      await closeOverlayEdit();
      const saveHint=excelFile?.liveSync
        ?(liveSyncState.manual?' ('+mod+'+S để gửi lên Google Sheet).':' (Google Sheet tự đồng bộ).')
        :' ('+mod+'+S để lưu Excel).';
      tell('Đã sửa '+target.sheet+' · '+target.address+' ↔ trang '+target.page+saveHint);
      return true;
    }
    catch(e){overlayError=String(e?.message||e);return false;}finally{overlaySaving=false;}
  }
  async function saveInlineAndFile(copy=false){if(await saveOverlayEdit())await run(()=>save(copy,true));}
  let enterDown=true;
  let manualGoogleSave=false, discardGoogleDialog;
  let googleConflictDialog, googleConflictError='';
  let pdfToolsCollapsed=false;
  $: liveSyncState=state.syncState||{status:'synced',pending:0,error:''};
  $: googleConflict=liveSyncState.conflicts?.[0];
  $: footerStatus=excelFile?.liveSync&&googleConflict?liveSyncState.error:status;
  $: unsaved=excelFile?.liveSync?(liveSyncState.pending>0||!!overlayEditTarget||(liveSyncState.manual&&!!state.dirty)):(!!state.dirty||!!overlayEditTarget);
  let container, prefs, leave, help, about, gsheetDialog, menu=false, viewMenu=false, settingsMenu=false, settingsMenuRight=false, dirtyChoice, recording='', draft={}, keyIssue='', dragging=false, draggingKind='';
  const labels={excelUp:'Cuộn Excel lên',excelDown:'Cuộn Excel xuống',pdfUp:'Cuộn PDF lên',pdfDown:'Cuộn PDF xuống',pdfPrev:'PDF: trang trước',pdfNext:'PDF: trang sau',pdfFirst:'PDF: trang đầu',pdfLast:'PDF: trang cuối',pdfFilePrev:'PDF: tệp trước',pdfFileNext:'PDF: tệp sau',pdfRotate:'PDF: xoay 180°',overlayRowDec:'Từ hàng: giảm 1',overlayRowInc:'Từ hàng: tăng 1'};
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
  function showFocusSettings(){
    menu=false;viewMenu=false;settingsMenu=false;
    if(busy||overlayEditTarget||dialogOpen())return;
    if(state.editing){tell('Nhận hoặc hủy ô Excel đang sửa trước khi thiết lập Focus Box.');return;}
    focusSamplePage=pdf?.currentNumber()||1;
    focusSettingsOpen=true;
  }
  async function closeFocusSettings(apply=false){
    focusSettingsOpen=false;
    await tick();
    if(pdfVisible){
      if(apply)pdf?.restoreFocusView();
      else pdf?.focusViewer();
    }
    else excel?.focusGrid();
  }
  function saveFocusSettings(boxes){
    focusBoxes=normalizeFocusBoxes(boxes);
    const saved=remember();
    tell(saved?'Đã lưu '+focusBoxes.length+' Focus Box.':'Đã áp dụng Focus Box cho phiên này. Chưa lưu được cài đặt trên máy.');
    void closeFocusSettings(true);
  }
  $: excelLocation=excelLocationFromState(state,excelFile);
  $: canMarkFocusProgress=!!excelLocation&&(!focusProgress||!sameExcelLocation(focusProgress,excelLocation));
  $: progressTargetSheet=focusProgress&&sameWorkbook(focusProgress,excelLocation)?findProgressSheet(focusProgress,state.sheets):null;
  $: canJumpFocusProgress=!!progressTargetSheet&&!sameExcelLocation(focusProgress,excelLocation);
  function syncFocusProgress(active,location){
    if(!viewPrefsReady)return;
    const next=stepFocusProgress(focusProgressTracker,focusProgress,{focusActive:active,location});
    focusProgressTracker=next.tracker;
    if(next.changed){
      focusProgress=next.progress;
      remember();
    }
  }
  $: syncFocusProgress(focusActive,excelLocation);
  function markFocusProgress(){
    if(!excelLocation)return;
    const next=stepFocusProgress(createFocusTracker(),null,{focusActive,location:excelLocation});
    focusProgress=next.progress||{...excelLocation,updatedAt:Date.now()};
    focusProgressTracker=next.tracker;
    const saved=remember();
    tell(saved?'Đã ghi tiến trình Focus Box: '+formatFocusProgress(focusProgress):'Đã ghi tiến trình cho phiên này; không lưu được trên máy.');
  }
  async function jumpToFocusProgress(){
    if(!focusProgress||busy||overlayEditTarget)return;
    const target=findProgressSheet(focusProgress,state.sheets);
    if(!target||!sameWorkbook(focusProgress,excelLocation)){
      tell('Hãy mở đúng tệp Excel “'+focusProgress.fileName+'” để đi tới '+focusProgress.cell+'.');
      return;
    }
    try{
      revealPane('excel');
      await tick();
      await excel.goToLocation({sheetId:target.id,cell:focusProgress.cell});
      tell('Đã đến vị trí Focus Box: '+formatFocusProgress(focusProgress));
    }catch(e){error(e);}
  }
  const tell=message=>{status=String(message)};
  function error(e){tell(e?.message||e)}
  function remember(){try{localStorage.setItem('doi-chieu.view.v5',JSON.stringify({steps,keymap,split,swapped,editTools,enterDown,overlaySettings,paneMode,showCompare,managerVisible,managerSplit,pdfPagePosition,pdfPageDirection,pdfDark,continuousPdf,excelZoom,focusBoxes,focusProgress,manualGoogleSave,autoPairFiles,pdfToolsCollapsed,theme}));return true;}catch{return false;}}
  function togglePdfTools(){
    pdfToolsCollapsed=!pdfToolsCollapsed;
    remember();
  }
  function setTheme(next){
    const normalized=normalizeTheme(next);
    if(normalized===theme)return;
    theme=normalized;
    applyDocumentTheme(theme);
    windowApi?.setTheme?.(theme).catch(()=>{});
    const saved=remember();
    const message=theme==='dark'?'Đã chuyển sang giao diện tối.':'Đã chuyển sang giao diện sáng.';
    tell(saved?message:message+' Chưa lưu được cài đặt cho lần mở sau.');
  }
  function toggleTheme(){setTheme(theme==='dark'?'light':'dark');}
  function togglePdfDark(){pdfDark=!pdfDark;remember();}
  function changePdfPagePosition(position){pdfPagePosition=position;return remember();}
  function rememberPdfPageDirection(direction){
    if(direction===pdfPageDirection)return;
    pdfPageDirection=direction;
    remember();
  }
  function readable(s){return s.split('+').map(key=>({Mod:mod,Alt:apple?'⌥':'Alt',Space:'Space',Plus:'[+]',ArrowUp:'↑',ArrowDown:'↓',ArrowLeft:'←',ArrowRight:'→'})[key]||key).join('+')}
  function adjust(kind,input){const n=stepValue(input.value,steps[kind]);steps={...steps,[kind]:n};input.value=n;remember()}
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
    return new Promise(resolve=>{dirtyChoice={action,resolve};show(leave)})}
  function decide(value){leave.close();const saved=dirtyChoice;dirtyChoice=null;saved?.resolve(value)}
  async function save(copy=false,sendGoogleDrafts=false){
    if(!excelFile)return false;
    if(excelFile.liveSync){
      if(copy){tell('Dùng '+mod+'+S để lưu Google Sheet.');return false;}
      if(liveSyncState.manual&&!sendGoogleDrafts){tell('Nhấn '+mod+'+S để gửi bản nháp lên Google Sheet.');return false;}
      if(!await excel.retryGoogleSync()){
        await tick();
        if(googleConflict)show(googleConflictDialog);
        return false;
      }
      tell('Đã đồng bộ Google Sheet '+excelFile.name+'.');
      return true;
    }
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
    if(excelFile?.liveSync&&liveSyncState.manual){
      await excel.keepGoogleDraft();
      return true;
    }
    const answer=await chooseLeave(action);
    if(answer==='cancel')return false;
    if(answer==='save')return save(false);
    return true;
  }
  function toggleManualGoogleSave(){
    void run(async()=>{
      const enabled=!manualGoogleSave;
      if(excelFile?.liveSync)await excel.setGoogleManualSave(enabled);
      manualGoogleSave=enabled;
      remember();
      await tick();
      tell(enabled?'Đã bật lưu nội dung ô Google Sheet trên máy. Nhấn '+mod+'+S để gửi.'
        :liveSyncState.drafts>0?'Nhấn '+mod+'+S để gửi bản nháp rồi tiếp tục đồng bộ tự động.':'Đã bật đồng bộ Google Sheet tự động.');
    });
  }
  function toggleAutoPairFiles(){
    autoPairFiles=!autoPairFiles;
    const message=(autoPairFiles?'Đã bật':'Đã tắt')+' tự mở cặp Excel / PDF.';
    tell(remember()?message:message+' Chỉ áp dụng cho phiên này.');
  }
  function discardGoogleDrafts(){
    discardGoogleDialog.close();
    void run(async()=>{
      if(await excel.reloadGoogleSheet(true))tell('Đã bỏ bản nháp và tải lại Google Sheet.');
    });
  }
  function resolveGoogleDraftConflict(keepDraft){
    const conflict=googleConflict;
    if(!conflict)return;
    void run(async()=>{
      googleConflictError='';
      try{await excel.resolveGoogleDraftConflict(conflict,keepDraft);}
      catch(e){googleConflictError=e?.message||String(e);return;}
      await tick();
      if(googleConflict)return;
      googleConflictDialog.close();
      await save(false,true);
    });
  }
  async function run(fn){
    menu=false;viewMenu=false;settingsMenu=false;if(busy||overlayEditTarget)return;
    busy=true;try{await fn()}catch(e){error(e)}finally{busy=false}
  }
  async function loadFile(kind,file,pdfOptions){
    if(kind==='excel'){
      const bytes=await readExcel(file.id);
      await excel.load(bytes,file.name,file.workbookKey,{transferSource:true});
      excelFile=file;tell('Đã mở '+file.name);
      integrationHub.bridge.emit('excel:loaded',{name:file.name});
    }else{await pdf.load(file,pdfOptions);pdfFile=file;integrationHub.bridge.emit('pdf:loaded',{name:file.name});}
  }
  function applyPdfFolder(folder){
    if(!folder){pdfFolder=null;activePdfEntryId='';return;}
    pdfFolder={key:folder.key,name:folder.name,entries:folder.entries||[]};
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
    if(!entry||(entry.id===activePdfEntryId&&pdfFile))return;
    await run(async()=>{
      loadingPdfEntryId=entry.id;
      try{
        await changeFile('pdf',await openPdfEntry(entry.id),entry.id);
      }finally{
        loadingPdfEntryId='';
      }
    });
  }
  async function switchPdfFile(forward){
    if(!pdfFile)return;
    await run(async()=>{
      const file=await stepPdfFile(pdfFile,forward);
      if(file)await changeFile('pdf',file);
      else tell(forward?'Đã ở tệp PDF cuối thư mục.':'Đã ở tệp PDF đầu thư mục.');
    });
  }
  function sheetPdfKey(sheet){
    const workbook=excelFile?.workbookKey||excelFile?.spreadsheetId||excelFile?.name;
    return 'doi-chieu.sheet-pdf.v1.'+JSON.stringify([workbook,pdfFolder.key||pdfFolder.name,sheet.id]);
  }
  function findSheetPdf(sheet){
    if(!pdfFolder||!sheet)return null;
    const key=sheetPdfKey(sheet);
    if(!sheetPdfChoices.has(key)){
      let name=null;
      try{name=localStorage.getItem(key);}catch{}
      sheetPdfChoices.set(key,name);
    }
    return matchSheetPdf(pdfFolder.entries,sheet.name,sheetPdfChoices.get(key));
  }
  async function folderForSheetPdf(){
    if(pdfFolder?.entries.length)return pdfFolder;
    const folder=await selectPdfFolder(pdfFile?.id||null,!pdfFolder&&!!pdfFile);
    if(folder)applyPdfFolder(folder);
    if(!pdfFolder?.entries.length){tell('Chọn thư mục có PDF để ghép với sheet.');return null;}
    return pdfFolder;
  }
  async function openLinkedSheetPdf(sheet,{delta=0,backward=false,pick=false}={}){
    const from=state.sheetId;
    const folder=await folderForSheetPdf();
    if(!folder)return false;
    const match=findSheetPdf(sheet);
    const manual=pick||!match;
    const suggestedId=match?.id||(pick?activePdfEntryId:'');
    const entry=manual?await sheetPdfPicker.open(sheet.name,folder.entries,suggestedId,!pick):match;
    if(!entry)return false;
    const beforeActivate=async()=>{
      if(excel.getLocation()?.sheetId!==from)throw Error('Sheet đang mở đã thay đổi. Hãy thử lại.');
      if(delta&&!await excel.stepSheet(delta,sheet.id))throw Error('Sheet liền kề đã thay đổi. Hãy thử chuyển trang lại.');
    };

    pairingSheet=!!delta;
    try{
      if(pdfFile&&entry.id===activePdfEntryId){
        await beforeActivate();
        if(delta)pdf.goPage(backward?pdf.getSnapshot().total:1);
      }else{
        loadingPdfEntryId=entry.id;
        await replaceFile('pdf',await openPdfEntry(entry.id),entry.id,{startAtEnd:backward,beforeActivate,carryView:true});
      }
      if(delta)rememberPdfPageDirection(backward?'up':'down');
      let notice='Sheet '+sheet.name+' · '+entry.name+' · Trang '+pdf.currentNumber();
      if(manual){
        const key=sheetPdfKey(sheet);
        const chosen=entry.key||entry.name;
        sheetPdfChoices.set(key,chosen);
        try{localStorage.setItem(key,chosen);}
        catch{notice+=' · Đã ghép PDF cho phiên này.';}
      }
      tell(notice);
      return true;
    }finally{loadingPdfEntryId='';pairingSheet=false;}
  }
  function toggleContinuousPdf(){
    if(continuousPdf){continuousPdf=false;remember();tell('Đã tắt chuyển trang liên tục theo sheet.');return;}
    const sheet=state.sheets?.[state.sheetIndex];
    if(!sheet||state.editing||state.frozen)return;
    void run(async()=>{
      if(!await openLinkedSheetPdf(sheet))return;
      continuousPdf=true;remember();
      await tick();pdf.focusViewer();
      tell('Đã bật chuyển trang liên tục theo sheet · '+sheet.name);
    });
  }
  function chooseSheetPdf(){
    const sheet=state.sheets?.[state.sheetIndex];
    if(!sheet||state.editing||state.frozen)return;
    void run(async()=>{if(await openLinkedSheetPdf(sheet,{pick:true}))pdf.focusViewer();});
  }
  function turnPdfPage(delta){
    if(busy||overlayEditTarget)return;
    const sheet=state.sheets?.[state.sheetIndex];
    if(!continuousPdf||!sheet){pdf?.stepPage(delta);return;}
    if(state.editing||state.frozen){tell('Hoàn tất thao tác đang làm trên bảng tính rồi chuyển trang.');return;}
    const current=findSheetPdf(sheet);
    const backward=delta<0;
    if(!current||!pdfFile||current.id!==activePdfEntryId){
      void run(async()=>{if(await openLinkedSheetPdf(sheet,{backward}))pdf.focusViewer();});
      return;
    }
    const {page,total}=pdf.getSnapshot();
    if(backward?page>1:page<total){pdf.stepPage(delta);return;}
    const next=state.sheets[state.sheetIndex+delta];
    if(!next){tell(backward?'Đã ở trang đầu của sheet đầu tiên.':'Đã ở trang cuối của sheet cuối cùng.');return;}
    void run(async()=>{if(await openLinkedSheetPdf(next,{delta,backward}))pdf.focusViewer();});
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
      }catch(e){
        restoreNotice='Không khôi phục được tệp lần trước: '+String(e?.message||e)+'. Bạn vẫn có thể chọn tệp để mở.';
        tell(restoreNotice);
      }
    });
  }
  async function replaceFile(kind,file,entryId,pdfOptions){
    const old=kind==='excel'?excelFile:pdfFile;
    try{await loadFile(kind,file,pdfOptions);}
    catch(e){await closeFile(file).catch(()=>{});throw e;}
    if(kind==='pdf'){
      activePdfEntryId=entryId??'';
      if(entryId===undefined&&pdfFolder){
        const updated=await refreshPdfFolder(file.id).catch(()=>null);
        if(updated)applyPdfFolder(updated);
      }
    }
    revealPane(kind);
    marks=[];
    if(old&&!old.liveSync)await closeFile(old).catch(()=>{});
    try{await rememberDocument(file);}
    catch(e){restoreNotice='Đã mở tệp nhưng chưa nhớ được cho lần sau: '+String(e?.message||e);}
  }
  async function changeFile(kind,file,entryId){
    await replaceFile(kind,file,entryId);
    if(!autoPairFiles)return;
    const target=kind==='excel'?'pdf':'excel';
    const label=target==='pdf'?'PDF':'Excel';
    const current=target==='pdf'?pdfFile:excelFile;
    const message='Đã mở '+file.name+' · ';
    try{
      const pair=await openPairedDocument(file,current);
      if(pair.status==='current')return;
      if(pair.status==='missing'){
        tell(message+'Không tìm thấy '+label+' cùng tên.');
        return;
      }
      if(pair.status==='ambiguous'){
        tell(message+'Có nhiều tệp '+label+' cùng tên. Hãy chọn tệp thủ công.');
        return;
      }
      if(target==='excel'){
        let approved=false;
        try{approved=await guard('mở Excel tương ứng');}
        finally{if(!approved)await closeFile(pair.file).catch(()=>{});}
        if(!approved){tell(message+'Giữ bảng tính đang mở.');return;}
      }
      await replaceFile(target,pair.file);
      tell('Đã mở cặp '+excelFile.name+' · '+pdfFile.name+'.');
    }catch(e){
      tell(message+'Không mở được '+label+' tương ứng: '+String(e?.message||e));
    }
  }
  async function openGoogleSheet(url){
    if(busy||overlayEditTarget)return false;
    menu=false;viewMenu=false;settingsMenu=false;
    busy=true;
    let opened=false;
    try{
      const old=excelFile;
      if(!(await guard('mở Google Sheet')))return false;
      const loaded=await excel.loadGoogleSheet(url,{manualSave:manualGoogleSave});
      excelFile={...loaded,kind:'gsheet'};
      revealPane('excel');
      marks=[];
      if(old&&!old.liveSync)await closeFile(old).catch(()=>{});
      integrationHub.bridge.emit('excel:loaded',{name:loaded.name});
      await tick();
      tell('Đã mở Google Sheet '+loaded.name+(liveSyncState.manual?' · Lưu thủ công':' · Đồng bộ tự động'));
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
  async function jumpToAuditError({sid,gid,cell}){
    if(busy||overlayEditTarget)return;
    const targetGid=String(gid);
    const sameLive=excelFile?.liveSync&&excelFile?.spreadsheetId===sid;
    if(!sameLive||!state.sheets?.some(s=>s.id===targetGid)){
      const url=`https://docs.google.com/spreadsheets/d/${sid}/edit#gid=${targetGid}`;
      try{if(!await openGoogleSheet(url))return;}catch{return;}
    }
    await run(async()=>{
      revealPane('excel');
      await tick();
      await excel.goToLocation({sheetId:targetGid,cell});
      const location=excel.getLocation();
      const notice='Đã đến '+(location?.sheet||targetGid)+' · '+cell;
      const page=excel.getPdfPageForCell(cell);
      if(page==null){
        tell(notice+' · Cột A của hàng này chưa có STT hợp lệ cho trang PDF.');
        return;
      }
      const sheet={id:targetGid,name:location?.sheet||targetGid};
      const linkedPdf=findSheetPdf(sheet);
      if(!pdfFile || (linkedPdf&&linkedPdf.id!==activePdfEntryId)){
        if(!await openLinkedSheetPdf(sheet)){
          tell(notice+' · Chưa chọn tệp PDF.');
          return;
        }
      }
      revealPane('pdf');
      await tick();
      const total=pdf.getSnapshot().total;
      if(page>total){
        tell(notice+' · STT '+page+' vượt số trang của PDF ('+total+').');
        return;
      }
      pdf.goPage(page);
      tell(notice+' · Trang PDF '+page);
    });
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
      if(reload)await replaceFile(kind,file,kind==='pdf'?activePdfEntryId:undefined);
      else await changeFile(kind,file);
      focusExcel=kind==='excel';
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
    overlayOn=false;setPaneMode('both');showCompare=true;managerVisible=false;managerSplit=42;overlaySettings={...defaultOverlay};swapped=false;split=50;steps={excel:80,pdf:160};
    excel?.resetView();pdf?.resetView();remember();menu=false;
  }
  function moveSplitter(e){
    if(!dragging)return;
    const b=container.getBoundingClientRect();
    if(draggingKind==='manager'){
      managerSplit=Math.max(22,Math.min(75,100*(b.right-e.clientX)/b.width));
    }else{
      const compareWidth=managerVisible&&showCompare?b.width*(100-managerSplit)/100:b.width;
      split=Math.max(18,Math.min(82,100*(e.clientX-b.left)/Math.max(1,compareWidth)));
    }
  }
  function endSplit(){if(dragging){dragging=false;draggingKind='';remember()}}
  function toggleTools(){editTools=!editTools;excel?.setEditTools(editTools);remember();menu=false}
  function menuAction(fn){menu=false;viewMenu=false;settingsMenu=false;fn()}
  function toggleSettingsMenu(e){
    if(settingsMenu){settingsMenu=false;return;}
    menu=false;viewMenu=false;
    settingsMenuRight=shouldAlignRight(e.currentTarget,'',216);
    settingsMenu=true;
  }
  async function findExcel(replace=false){if(!excelFile||busy||overlayEditTarget)return;revealPane('excel');await tick();await excel.find(replace);}
  function inputFocus(node){return !!node?.closest?.('input,textarea,select,[contenteditable]:not([contenteditable="false"]),[role="textbox"]')}
  function handleKey(e){
    if(focusSettingsOpen||e.isComposing||e.keyCode===229)return;
    const code=chord(e);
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
      else if(code==='Escape'&&!e.target?.matches?.('.inline-editor textarea')){
        e.preventDefault();e.stopPropagation();cancelOverlayEdit();
      }
      return;
    }
    if(dialogOpen())return;
    if(managerVisible&&(e.target?.closest?.('.manager-slot')||!showCompare||(code==='Mod+S'&&!excelFile))&&manager?.handleShortcut?.(code,e)){
      e.preventDefault();e.stopPropagation();return;
    }
    if(code==='Mod+S'&&excelFile?.liveSync){
      e.preventDefault();e.stopPropagation();void run(()=>save(false,true));return;
    }
    const input=inputFocus(e.target);
    const toolsPane=code===toolbarKeys.excel&&excelVisible?'excel':code===toolbarKeys.pdf&&pdfVisible?'pdf':null;
    if(toolsPane&&!input&&!busy&&!state.editing){
      e.preventDefault();e.stopPropagation();
      if(!e.repeat)(toolsPane==='excel'?toggleTools:togglePdfTools)();
      return;
    }
    if(!input&&!busy&&!state.editing&&!e.defaultPrevented&&pdfVisible&&e.target?.closest?.('.pdf-slot')
      &&pdf?.handleFocusShortcut(code,e.repeat)){
      e.preventDefault();e.stopPropagation();return;
    }
    const protectedFocus=!!e.target?.closest?.('.excel-slot,.sheet-switch,[role="tablist"],.menulist,button,a[href],[role="button"]');
    const scrollKey=shortcutAction(e,keymap,{input,busy,editing:state.editing,pdfVisible,pdfLoaded:!!pdfFile,excelVisible,protectedFocus});
    if(scrollKey){
      e.preventDefault();e.stopPropagation();
      if(scrollKey==='overlayRowDec'||scrollKey==='overlayRowInc'){
        stepOverlayFirstRow(scrollKey==='overlayRowInc'?1:-1);
        return;
      }
      const which=scrollKey.startsWith('pdf')?'pdf':'excel';
      if(scrollKey==='pdfPrev'||scrollKey==='pdfNext')turnPdfPage(scrollKey==='pdfPrev'?-1:1);
      else if(scrollKey==='pdfFirst'||scrollKey==='pdfLast')pdf?.goPage(scrollKey==='pdfFirst'?1:pageInfo.total);
      else if(scrollKey==='pdfFilePrev'||scrollKey==='pdfFileNext'){
        if(!e.repeat)switchPdfFile(scrollKey==='pdfFileNext');
      }
      else if(scrollKey==='pdfRotate'){
        if(!e.repeat)pdf?.rotate(180);
      }
      else if(paneVisible(paneMode,which))(which==='pdf'?pdf:excel)?.scrollByPx(steps[which]*(scrollKey.endsWith('Up')?-1:1));
      return;
    }
    if(nativeFullscreen&&!input&&e.key==='Escape'){e.preventDefault();fullscreen();return}
    if((menu||viewMenu||settingsMenu)&&e.key==='Escape'){menu=false;viewMenu=false;settingsMenu=false;e.preventDefault();return}
    if(code==='Mod+A'&&!input&&!busy&&excelFile&&e.target?.closest?.('.excel-slot')){
      e.preventDefault();e.stopPropagation();excel.selectAll();excel.focusGrid();return;
    }
    const fn={
      'Mod+O':()=>open('excel'),'Mod+Shift+O':()=>open('pdf'),'Mod+S':()=>run(()=>save(false,true)),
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
      split=Math.max(18,Math.min(82,Number(s.split)||50));swapped=s.swapped===true;editTools=s.editTools!==false;enterDown=true;
      managerSplit=Math.max(22,Math.min(75,Number(s.managerSplit)||42));
      const savedLayout=normalizeWorkspaceLayout(s);
      showCompare=savedLayout.showCompare;managerVisible=savedLayout.managerVisible;
      overlaySettings=normalizeOverlay(s.overlaySettings);
      pdfPagePosition=normalizePagePosition(s.pdfPagePosition);
      pdfPageDirection=['up','down'].includes(s.pdfPageDirection)?s.pdfPageDirection:null;
      pdfDark=s.pdfDark===true;
      theme=normalizeTheme(s.theme);
      continuousPdf=s.continuousPdf===true;
      autoPairFiles=s.autoPairFiles===true;
      focusBoxes=normalizeFocusBoxes(s.focusBoxes);
      focusProgress=normalizeFocusProgress(s.focusProgress);
      manualGoogleSave=s.manualGoogleSave===true;
      pdfToolsCollapsed=s.pdfToolsCollapsed===true;
      excelZoom=typeof s.excelZoom==='number'&&Number.isFinite(s.excelZoom)&&s.excelZoom>=0.25&&s.excelZoom<=5?s.excelZoom:1;
      excel.setEditTools?.(editTools);
      setPaneMode(normalizePaneMode(s.paneMode));
      excel.setZoomPercent(excelZoom*100);
    }catch{}
    applyDocumentTheme(theme);
    viewPrefsReady=true;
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
        await windowApi.setTheme?.(theme).catch(()=>{});
        const unlisten=await windowApi.onCloseRequested(async e=>{
          e.preventDefault();if(closing||busy||dialogOpen())return;if(overlayEditTarget){tell('Nhận sửa hoặc hủy ô chữ nổi trước khi đóng.');return;}
          closing=true;busy=true;try{if(await guard('đóng ứng dụng'))await windowApi.destroy()}catch(err){error(err)}finally{closing=false;busy=false}
        });
        if(alive)closeListener=unlisten;else unlisten();
      }catch(err){error(err)}
    })();
    return ()=>{alive=false;disposeTools();closeListener?.();document.removeEventListener('keydown',handleKey,true)};
  });
  $: document.title=(unsaved?'● ':'')+(excelFile?.name||'Đối chiếu Excel')+' · '+(pdfFile?.name||'PDF');
</script>

<svelte:window on:blur={endSplit} on:pointerdown={e=>{if(menu&&!e.target.closest('.options'))menu=false;if(viewMenu&&!e.target.closest('.view-menu-wrap'))viewMenu=false;if(settingsMenu&&!e.target.closest('.settings-menu-wrap'))settingsMenu=false;}}/>
<main inert={focusSettingsOpen}>
  <nav class="global" aria-label="Thanh công cụ chính" inert={!!overlayEditTarget}>
    {#each ['excel','pdf'] as kind}
      {@const name=kind==='excel'?'Excel':'PDF'}
      {@const file=kind==='excel'?excelFile:pdfFile}
      <button class="open" on:click={()=>open(kind)} disabled={busy} title={kind==='excel'?mod+'+O':mod+'+Shift+O'}>{file?'Đổi':'Mở'} {name}</button>
      {#if kind==='excel'}
        <button class="gsheet-btn" type="button" on:click={()=>gsheetDialog.open()} disabled={busy} aria-haspopup="dialog" title="Quản lý liên kết Google Sheet">Google Sheet</button>
        <button class="gsheet-btn" class:view-active={managerVisible} type="button" on:click={toggleManagerPane} disabled={busy} aria-pressed={managerVisible} title="Bật/tắt trang Quản lý Google Sheets song song">Quản lý Sheet</button>
      {/if}
    {/each}
    <div class="view-menu-wrap">
      <button class:view-active={viewMenu||paneMode!=='both'||managerVisible} aria-haspopup="menu" aria-expanded={viewMenu} on:click={()=>{viewMenu=!viewMenu;menu=false;settingsMenu=false;}}>View ▾</button>
      {#if viewMenu}<div class="menulist view-menulist" role="group" aria-label="Hiển thị">
        {#each ['excel','pdf'] as kind}
          {@const name=kind==='excel'?'Excel':'PDF'}
          {@const file=kind==='excel'?excelFile:pdfFile}
          {@const shown=showCompare&&paneVisible(paneMode,kind)}
          <button aria-pressed={shown}
            disabled={busy||(shown&&activePanes.length<=1)||(shown&&kind==='excel'&&state.editing)}
            title={shown?(activePanes.length<=1?'Phải giữ ít nhất một khung đang hiện':'Ẩn khung, giữ tài liệu đang mở'):file?'Hiện lại tài liệu đang mở':'Hiện khung và chọn tệp'}
            on:click={()=>{viewMenu=false;togglePane(kind);}}>
            <span>{shown?'Ẩn '+name:file?'Hiện '+name:'Mở '+name}</span><span>{shown?'✓':''}</span>
          </button>
        {/each}
        <button aria-pressed={managerVisible}
          disabled={busy||(managerVisible&&activePanes.length<=1)}
          title={managerVisible?'Ẩn khung Quản lý Sheet':'Hiện khung Quản lý Sheet song song'}
          on:click={()=>{viewMenu=false;toggleManagerPane();}}>
          <span>{managerVisible?'Ẩn Quản lý Sheet':'Hiện Quản lý Sheet'}</span><span>{managerVisible?'✓':''}</span>
        </button>
        {#if managerVisible}
          <hr/>
          <button disabled={busy||(showCompare&&state.editing)} on:click={()=>{viewMenu=false;toggleManagerSolo();}}>
            <span>{showCompare?'Chỉ xem Quản lý Sheet':'Hiện lại Excel / PDF'}</span><span></span>
          </button>
        {/if}
      </div>{/if}
    </div>
    <i></i>{#if excelFile?.liveSync&&googleConflict}
      <button class="sync-pill conflict" disabled={busy} title={liveSyncState.error}
        on:click={()=>show(googleConflictDialog)}>Xử lý xung đột ({liveSyncState.conflicts.length})</button>
    {:else if excelFile?.liveSync&&liveSyncState.manual}
      <span class="sync-pill manual" class:syncing={liveSyncState.status==='syncing'} class:error={liveSyncState.status==='error'}
        title={liveSyncState.error||'Nhấn '+mod+'+S để gửi bản nháp lên Google Sheet'} role="status">
        {liveSyncState.status==='syncing'?'Đang lưu…':liveSyncState.status==='error'?'Lỗi đồng bộ · '+mod+'+S':liveSyncState.drafts>0?liveSyncState.drafts+' ô chờ · '+mod+'+S':'Google Sheet · Lưu thủ công'}
      </span>
    {:else if excelFile?.liveSync}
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
      <button class="icon-tool" class:dirty-save={unsaved} on:click={()=>run(()=>save(false))} disabled={busy||!excelFile} title={'Lưu ('+mod+'+S)'} aria-label="Lưu">
        <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M3 2.5H11.2L13.5 4.8V13A.5.5 0 0 1 13 13.5H3A.5.5 0 0 1 2.5 13V3A.5.5 0 0 1 3 2.5Z"/>
          <path d="M5 2.5V6H10.2V2.5"/><rect x="4.8" y="9" width="6.4" height="4.5"/>
        </svg>{#if unsaved}<span class="save-dot" aria-hidden="true"></span>{/if}
      </button><button class="icon-tool" on:click={()=>run(()=>save(true))} disabled={busy||!excelFile} title={'Lưu bản sao ('+mod+'+Shift+S)'} aria-label="Lưu bản sao">
        <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M3 2.5H10.5L12.5 4.5V8M3 2.5A.5.5 0 0 0 2.5 3V13A.5.5 0 0 0 3 13.5H7.5"/>
          <path d="M4.8 2.5V5.5H9.5V2.5"/><path d="M4.8 13.5V9H8"/>
          <path d="M12 9.5V14.5M9.5 12H14.5"/>
        </svg>
      </button>
    {/if}
    <datalist id="px-presets">{#each [20,40,80,100,160,250,400,800] as v}<option value={v}></option>{/each}</datalist>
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
    <div class="theme-switch" role="group" aria-label="Chế độ giao diện">
      <button type="button" aria-pressed={theme==='light'} title="Giao diện sáng" on:click={()=>setTheme('light')}>
        <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" aria-hidden="true">
          <circle cx="8" cy="8" r="3"/>
          <path d="M8 1.5V3M8 13V14.5M1.5 8H3M13 8H14.5M3.4 3.4L4.5 4.5M11.5 11.5L12.6 12.6M12.6 3.4L11.5 4.5M4.5 11.5L3.4 12.6"/>
        </svg>
        <span>Sáng</span>
      </button>
      <button type="button" aria-pressed={theme==='dark'} title="Giao diện tối" on:click={()=>setTheme('dark')}>
        <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M13.2 10.2A5.5 5.5 0 0 1 5.8 2.8A5.7 5.7 0 1 0 13.2 10.2Z"/>
        </svg>
        <span>Tối</span>
      </button>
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
          <button disabled={busy||!!state.editing} on:click={showFocusSettings}>Thiết lập Focus Box</button>
          <button aria-pressed={theme==='dark'} on:click={()=>{settingsMenu=false;toggleTheme();}}
            title="Chuyển toàn bộ giao diện ứng dụng giữa chế độ sáng và tối">
            <span>Giao diện tối</span><span>{theme==='dark'?'✓':''}</span>
          </button>
          <button aria-pressed={autoPairFiles} disabled={busy} on:click={toggleAutoPairFiles}
            title="Khi mở hoặc đổi tệp, tự tìm tệp Excel hoặc PDF cùng tên.">
            <span>Tự mở cặp Excel / PDF</span><span>{autoPairFiles?'✓':''}</span>
          </button>
          <button aria-pressed={manualGoogleSave} disabled={busy} on:click={toggleManualGoogleSave}
            title={'Giữ nội dung ô trên máy đến khi nhấn '+mod+'+S'}>
            <span>Lưu Google Sheet thủ công</span><span>{manualGoogleSave?'✓':''}</span>
          </button>
          {#if excelFile?.liveSync&&liveSyncState.drafts>0}
            <button disabled={busy} on:click={()=>show(discardGoogleDialog)}>Bỏ bản nháp Google Sheet…</button>
          {/if}
          <hr/>
          <div class="setting-section">Tốc độ cuộn (px)</div>
          {#each ['excel','pdf'] as kind}
            <label class="setting-row">
              <span>{kind==='excel'?'Excel px':'PDF px'}</span>
              <input aria-label={kind+' pixel mỗi nấc'} type="text" inputmode="decimal" list="px-presets" value={steps[kind]}
                on:change={e=>adjust(kind,e.currentTarget)} on:keydown={e=>{if(e.key==='Enter')e.currentTarget.blur()}}/>
            </label>
          {/each}
        </div>
      {/if}
    </div>
  </nav>
  {#if restoreNotice}<div class="restore-notice" role="status"><span>{restoreNotice}</span><button aria-label="Đóng thông báo mở lại tệp" on:click={()=>restoreNotice=''}>Đóng</button></div>{/if}
  {#if !excelVisible}<div class="sheet-switch" inert={busy||!!overlayEditTarget}>
    <button aria-label="Tab trước" title="Tab Excel trước" disabled={!excelFile||state.sheetIndex<=0} on:click={()=>run(()=>excel.stepSheet(-1))}>‹ Trước</button>
    <SheetTabs sheets={state.sheets||[]} activeId={state.sheetId||''} disabled={!excelFile||state.frozen} reorderable={state.canReorderSheets===true} dark={theme==='dark'} onselect={id=>excel.selectSheet(id)} onmenu={id=>excel.sheetMenu(id)} onmove={(id,index)=>excel.moveSheet(id,index)} onmarkblack={state.canReorderSheets?id=>excel.markSheetBlack(id):null}/>
    <button title="Tìm sheet (Ctrl+G)" disabled={!excelFile||state.frozen} on:click={()=>excel.findSheet()}>{state.sheetCount?state.sheetIndex+1:0}/{state.sheetCount||0} ▾</button>
    <button aria-label="Tab sau" title="Tab Excel sau" disabled={!excelFile||state.sheetIndex>=state.sheetCount-1} on:click={()=>run(()=>excel.stepSheet(1))}>Sau ›</button>
  </div>{/if}
  <div class="panes" bind:this={container} style:grid-template-columns={panesColumns}>
    <div class="excel-slot" class:parked={!excelVisible} bind:this={excelSlot} inert={!excelVisible||busy||!!overlayEditTarget}
      style:grid-column={workspacePaneColumn(activePanes,'excel')} style:--park-width={parked.excel.width+'px'} style:--park-height={parked.excel.height+'px'}><ExcelPane bind:this={excel} ontoggletools={toggleTools} scrollStep={steps.excel} {enterDown} {overlayRow} dark={theme==='dark'} onstate={v=>{state=v;if(v.status)tell(v.status)}} onoverlay={v=>overlaySnapshot=v} onzoomchange={v=>{excelZoom=v;remember()}}/></div>
    {#if paneMode==='both'}<div class="splitter" class:parked={!showCompare} style:grid-column="2" inert={!!overlayEditTarget||!showCompare} role="separator" aria-label="Độ rộng hai khung" aria-orientation="vertical" aria-valuemin={18} aria-valuemax={82} aria-valuenow={Math.round(split)} tabindex="0"
      on:pointerdown={e=>{e.currentTarget.setPointerCapture(e.pointerId);dragging=true;draggingKind='compare'}}
      on:pointermove={moveSplitter} on:pointerup={endSplit} on:lostpointercapture={endSplit}
      on:dblclick={()=>{split=50;remember()}} on:keydown={e=>{if(['ArrowLeft','ArrowRight'].includes(e.key)){split=Math.max(18,Math.min(82,split+(e.key==='ArrowLeft'?-2:2)));remember();e.preventDefault()}}}></div>{/if}
    <div class="pdf-slot" class:parked={!pdfVisible} bind:this={pdfSlot} inert={!pdfVisible}
      style:grid-column={workspacePaneColumn(activePanes,'pdf')} style:--park-width={parked.pdf.width+'px'} style:--park-height={parked.pdf.height+'px'}><PdfPane toolsCollapsed={pdfToolsCollapsed} ontoggletools={togglePdfTools} onpresets={showPositionPresets} pageKeys={keymap} {pdfDark} ontoggledark={togglePdfDark} {pdfPagePosition} onpositionchange={changePdfPagePosition} onpagedirection={rememberPdfPageDirection} paneActive={pdfVisible} bind:this={pdf} scrollStep={steps.pdf} onmessage={tell} {overlayOn} canOverlay={!!excelFile&&!!pdfFile} ontoggleoverlay={toggleOverlay} {overlaySettings} {overlay} overlayMaxCol={overlaySnapshot?.model?.maxCol||1} onpage={v=>pageInfo=v} onoverlaychange={changeOverlay} onoverlayedit={openOverlayEdit} overlaySnapshot={pairingSheet?null:overlaySnapshot} overlayBusy={busy} editTarget={overlayEditTarget} saving={overlaySaving} editError={overlayError} onmoveoverlay={moveOverlay} onapply={saveOverlayEdit} oncancel={cancelOverlayEdit} folderName={pdfFolder?.name||''} folderEntries={pdfFolder?.entries||[]} activeFolderEntryId={activePdfEntryId} loadingEntryId={loadingPdfEntryId} onopenfolder={openPdfFolder} onselectentry={selectPdfFolderEntry} onrefreshfolder={refreshFolder} onstepfile={switchPdfFile} {focusBoxes} {focusProgress} {canJumpFocusProgress} {canMarkFocusProgress} onfocuschange={v=>{focusActive=v;}} onjumpprogress={jumpToFocusProgress} onmarkprogress={markFocusProgress} onfocussettings={showFocusSettings} {continuousPdf} sheetPairAvailable={!!excelFile&&!!state.sheetId} ontogglecontinuous={toggleContinuousPdf} onpairpdf={chooseSheetPdf} onturnpage={turnPdfPage}/></div>
    {#if managerVisible && showCompare}<div class="splitter" style:grid-column={String(activePanes.indexOf('manager')*2)} inert={!!overlayEditTarget} role="separator" aria-label="Độ rộng khung Quản lý Sheet" aria-orientation="vertical" aria-valuemin={22} aria-valuemax={75} aria-valuenow={Math.round(managerSplit)} tabindex="0"
      on:pointerdown={e=>{e.currentTarget.setPointerCapture(e.pointerId);dragging=true;draggingKind='manager'}}
      on:pointermove={moveSplitter} on:pointerup={endSplit} on:lostpointercapture={endSplit}
      on:dblclick={()=>{managerSplit=42;remember()}} on:keydown={e=>{if(['ArrowLeft','ArrowRight'].includes(e.key)){managerSplit=Math.max(22,Math.min(75,managerSplit+(e.key==='ArrowLeft'?2:-2)));remember();e.preventDefault()}}}></div>{/if}
    <div class="manager-slot" class:parked={!managerVisible} bind:this={managerSlot} inert={!managerVisible||busy||!!overlayEditTarget}
      style:grid-column={workspacePaneColumn(activePanes,'manager')} style:--park-width={parked.manager.width+'px'} style:--park-height={parked.manager.height+'px'}><SheetManagerPane bind:this={manager} dark={theme==='dark'} activeSpreadsheetUrl={excelFile?.liveSync?excelFile.url:''} onopenaccount={()=>gsheetDialog.open()} onopentabinexcel={async (url,tabId)=>{if(excelFile?.liveSync&&tabId&&url.includes('/d/'+excelFile.spreadsheetId+'/')&&state.sheets?.some(s=>s.id===String(tabId))){revealPane('excel');await tick();await excel?.selectSheet?.(String(tabId));}else{await openGoogleSheet(url);}}} onjumptoerror={jumpToAuditError} onreloadspreadsheet={sid=>{if(excelFile?.liveSync&&excelFile?.spreadsheetId===sid)void excel?.reloadGoogleSheet?.(false);}} onstatus={tell}/></div>
  </div>
  <footer><span class="lamp" class:dirty={unsaved}></span><span class="status" role="status" title={footerStatus}>{unsaved?'Chưa lưu · ':''}{footerStatus}</span>
    {#if pdfPageDirection}
      {@const up=pdfPageDirection==='up'}
      <span class="pdf-direction" role="status" title={'Hướng chuyển trang PDF gần nhất · '+(up?'Trang trước':'Trang sau')+' ('+readable(up?keymap.pdfPrev:keymap.pdfNext)+')'}>
        <span class="direction-arrow" aria-hidden="true">{up?'↑':'↓'}</span>
        <span>PDF · {up?'Lên':'Xuống'}</span>
      </span>
    {/if}
    <b>R5.5 · Desktop</b></footer>
</main>
{#if focusSettingsOpen}
  <FocusBoxSettings boxes={focusBoxes} initialFile={pdfFile} initialPage={focusSamplePage} onsave={saveFocusSettings} oncancel={closeFocusSettings}/>
{/if}
<dialog bind:this={leave} on:cancel={e=>{e.preventDefault();decide('cancel')}}><h2>Lưu các ô đã sửa?</h2>
  <p><strong>{excelFile?.name||'Bảng Excel'}</strong> có thay đổi. Bạn đang {dirtyChoice?.action||'rời bảng'}.</p>
  <div class="dialog-buttons"><button on:click={()=>decide('cancel')}>Quay lại</button><button on:click={()=>decide('discard')}>Bỏ thay đổi</button><button class="primary" on:click={()=>decide('save')}>Lưu rồi tiếp tục</button></div>
</dialog>
<dialog bind:this={discardGoogleDialog} aria-labelledby="discard-google-title">
  <h2 id="discard-google-title">Bỏ bản nháp Google Sheet?</h2>
  <p>{liveSyncState.drafts} ô đang chờ gửi sẽ bị xóa khỏi bản nháp trên máy.</p>
  <div class="dialog-buttons"><button on:click={()=>discardGoogleDialog.close()}>Giữ bản nháp</button><button on:click={discardGoogleDrafts}>Bỏ bản nháp</button></div>
</dialog>
<dialog class="google-conflict-dialog" bind:this={googleConflictDialog} aria-labelledby="google-conflict-title"
  on:close={()=>{googleConflictError=''}}>
  {#if googleConflict}
    <h2 id="google-conflict-title">Ô {googleConflict.address} trong “{googleConflict.sheetName}”</h2>
    <p>{liveSyncState.conflicts.length} ô cần chọn giá trị. Ứng dụng sẽ gửi các bản nháp đã chọn sau khi xử lý xong.</p>
    <dl class="google-conflict-values">
      <div><dt>Trên Google Sheet</dt><dd>{googleConflict.remote || '(trống)'}</dd></div>
      <div><dt>Bản nháp trên máy</dt><dd>{googleConflict.local || '(trống)'}</dd></div>
    </dl>
    {#if googleConflictError}<p role="alert">{googleConflictError}</p>{/if}
    <div class="dialog-buttons">
      <button disabled={busy} on:click={()=>googleConflictDialog.close()}>Để sau</button>
      <button disabled={busy} on:click={()=>resolveGoogleDraftConflict(false)}>Dùng giá trị Google Sheet</button>
      <button disabled={busy} class="primary" on:click={()=>resolveGoogleDraftConflict(true)}>Dùng bản nháp</button>
    </div>
  {/if}
</dialog>
<dialog class="preferences" bind:this={prefs} on:close={()=>{recording='';keyIssue=''}}><h2>Phím tắt thao tác nhanh</h2><p class="pref-lead">Chọn phím bên phải rồi nhấn phím hoặc tổ hợp mới để gán.</p>
  {#each Object.entries(labels) as [id,label]}
    {#if id==='pdfPrev'}<div class="page-key-note"><strong>Chuyển trang PDF</strong><button on:click={useSinglePageKeys}>Dùng F7 / F8</button></div>{#if keyIssue&&!recording}<p class="key-alert" role="alert">{keyIssue}</p>{/if}{/if}
      {#if id==='pdfFilePrev'}<div class="page-key-note"><strong>Chuyển tệp PDF</strong></div>{/if}
      {#if id==='pdfRotate'}<div class="page-key-note"><strong>Xoay PDF</strong></div>{/if}
    {#if id==='overlayRowDec'}<div class="page-key-note"><strong>Chữ nổi PDF (Từ hàng)</strong></div>{/if}
    <div class="keyrow"><span>{label}</span><div class="binding-controls"><button aria-label={'Đổi phím '+label} on:click={()=>{recording=id;keyIssue=''}}>{recording===id?'Nhấn phím mới…':readable(draft[id]||defaultKeys[id])}</button>{#if recording===id}<button class="cancel-recording" on:click={()=>{recording='';keyIssue=''}}>Hủy gán</button>{/if}</div></div>
    {#if keyIssue&&recording===id}<p class="key-alert" role="alert">{keyIssue}</p>{/if}
  {/each}
  <p class="preference-hint">Tạm ngưng khi nhập liệu, sửa ô hoặc mở hộp thoại. Phím đơn ưu tiên dùng ở khung PDF.</p>
  <div class="dialog-buttons"><button on:click={()=>{draft={...defaultKeys};recording='';keyIssue=''}}>Phím mặc định</button><button on:click={()=>prefs.close()}>Hủy</button><button class="primary" on:click={acceptKeys}>Lưu phím</button></div>
</dialog>
<dialog bind:this={help}><h2>Đối chiếu Excel và PDF</h2>
  <p>Mở Excel và PDF. Nút Ẩn/Hiện riêng từng khung cho phép xem một hoặc cả hai tài liệu; khung còn lại tự mở rộng. Nếu chưa mở tệp, nút Mở sẽ cho chọn tệp. Ẩn không đóng tài liệu. Tên sheet và số trang chọn độc lập.</p>
  <p>Ứng dụng nhớ tệp Excel và PDF được mở thành công gần nhất, tự mở lại khi khởi động. Mỗi tệp Excel mở lại đúng sheet bạn xem lần cuối nếu sheet đó còn trong bảng. Nếu tệp đã chuyển hoặc xóa, chọn lại tệp bằng nút Mở/Đổi.</p>
  <dl><dt>{mod}+O / {mod}+Shift+O</dt><dd>Mở Excel / mở PDF</dd><dt>{mod}+G</dt><dd>Tìm tên sheet</dd><dt>Enter / F2</dt><dd>Sửa ô đang chọn</dd><dt>{mod}+F / {mod}+H</dt><dd>Tìm / thay thế trong bảng</dd><dt>{mod}+A, {mod}+C</dt><dd>Chọn và sao chép toàn bộ sheet đang mở</dd><dt>Shift+Space / Ctrl+Space</dt><dd>Chọn cả hàng / chọn cả cột</dd><dt>{mod}+D</dt><dd>Điền từ hàng trên vào ô hoặc cả hàng đã chọn</dd><dt>{mod}+S / {mod}+Shift+S</dt><dd>Lưu file gốc / lưu bản sao</dd></dl>
  <p>Để dùng chữ nổi, mở cả hai tệp, chọn sheet đúng, chọn cột và hàng bắt đầu. Kéo trực tiếp ô chữ để di chuyển. Nhấp phải rồi kéo tay nắm ở mép phải để đổi chiều rộng. Nhấp đúp vào ô chữ để sửa, rồi nhấn Enter để nhận sửa.</p>
  <p>Lưu nhiều bộ vị trí chữ nổi: chọn “Vị trí đã lưu” trên thanh chữ nổi hoặc trong Tùy chọn. Nhập tên và lưu vị trí hiện tại. Chọn “Dùng lại” để áp dụng bộ đã lưu; các bộ vẫn còn sau khi mở lại ứng dụng.</p>
  <p>Nhấp tên tab để chuyển sheet. Nhấp đúp để đổi màu tab thành đen. Nhấp phải để mở các thao tác khác. Ctrl+G tìm nhanh theo tên. Trong thanh tab, dùng ←/→ hoặc Home/End để chọn sheet.</p>
  <p>Thư mục PDF: bấm “Thư mục PDF” ở chân khung PDF (hoặc trong Tùy chọn) để liệt kê toàn bộ file PDF thành các tab ngang; mỗi file chỉ tải khi bạn bấm chọn tab.</p>
  <p>Dùng nhóm nút “Tệp” trên thanh công cụ PDF để mở tệp trước hoặc sau theo tên trong thư mục của PDF đang xem. Phím tắt là {readable(keymap.pdfFilePrev)} và {readable(keymap.pdfFileNext)}.</p>
  <p>Thanh công cụ PDF hiển thị trang hiện tại và tổng số trang. Dùng ↑/↓ hoặc nhập số trang rồi nhấn Enter. Cuộn đến chỗ muốn dừng, chọn “Vị trí dừng” → “Lưu vị trí hiện tại” để dùng lại vị trí đó khi chuyển trang. Chọn “Đặt lại về đầu trang” để khôi phục cách cuộn mặc định.</p>
  <p>Chuyển trang PDF: trang trước {readable(keymap.pdfPrev)}, trang sau {readable(keymap.pdfNext)}, trang đầu {readable(keymap.pdfFirst)}, trang cuối {readable(keymap.pdfLast)}. Xoay nhanh PDF 180°: {readable(keymap.pdfRotate)}. Tăng/giảm “Từ hàng” chữ nổi: {readable(keymap.overlayRowDec)} / {readable(keymap.overlayRowInc)}. Đổi tổ hợp trong “Phím tắt”.</p>
  <p>Bật “Liên tục” để đi qua các PDF theo thứ tự sheet khi chuyển hết trang. App ghép theo tên hoặc nhớ tệp bạn chọn qua nút “Ghép PDF”.</p>
  <p>Focus Box: khi bật Focus Box, ứng dụng tự động ghi và hiển thị tên tệp Excel cùng vị trí ô cuối cùng đã đứng để lần sau mở lại vẫn tiếp tục được.</p>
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
<SheetPdfPicker bind:this={sheetPdfPicker}/>
<GoogleSheetDialog bind:this={gsheetDialog} onopen={openGoogleSheet} onchanged={()=>{manager?.refreshLinks?.();void manager?.refreshAuth?.();}}/>

<style>
  .pdf-direction{display:inline-flex;align-items:center;gap:5px;flex:none;margin-left:auto;padding:1px 6px;border-radius:4px;background:var(--blue-badge-bg);color:var(--blue-soft-text);font-weight:600;white-space:nowrap}
  .direction-arrow{font-size:14px;line-height:1}
  .pdf-direction+b{margin-left:0}
  .restore-notice{display:flex;align-items:center;gap:12px;padding:7px 10px;background:var(--warn-bg);color:var(--warn-text);border-bottom:1px solid var(--warn-border);font-size:12px}.restore-notice span{flex:1;min-width:0;overflow-wrap:anywhere}.restore-notice button{flex:none}
  .panes{position:relative;overflow:hidden}
  .icon-tool{position:relative;display:inline-flex;align-items:center;justify-content:center;width:28px;height:27px;padding:0}
  .theme-switch{display:inline-flex;align-items:center;border:1px solid var(--border-default);border-radius:5px;background:var(--bg-elevated);overflow:hidden}
  .theme-switch button{display:inline-flex;align-items:center;gap:4px;height:25px;padding:0 7px;border:0;border-radius:0;background:transparent;color:var(--text-secondary);font-size:12px}
  .theme-switch button+button{border-left:1px solid var(--border-subtle)}
  .theme-switch button:hover:enabled{background:var(--bg-hover);color:var(--text-primary)}
  .theme-switch button[aria-pressed="true"]{background:var(--blue-soft-bg);color:var(--blue-soft-text);font-weight:600}
  @media (max-width:720px){.theme-switch span{display:none}.theme-switch button{padding:0 6px}}
  .save-dot{position:absolute;top:3px;right:3px;width:5px;height:5px;border-radius:50%;background:var(--warn-dot)}
  .view-menu-wrap,.settings-menu-wrap{position:relative}
  .view-menulist{left:0;right:auto;width:185px}
  .settings-menulist{left:0;right:auto;width:210px;padding:6px}
  .settings-menulist.align-right{left:auto;right:0}
  .setting-section{font-size:11px;font-weight:600;color:var(--text-muted);padding:3px 6px}
  .setting-row{justify-content:space-between;padding:4px 6px;font-size:12.5px}
  .setting-row input{width:76px;height:26px;text-align:right}
  .view-active{color:var(--green-soft-text);background:var(--green-soft-bg);border-color:var(--green-soft-border);font-weight:600}
  /* Park the existing pane instead of display:none/unmount. Keep its real dimensions
     and scroll range; inert prevents pointer and keyboard interaction. */
  .panes>.parked{position:absolute;inset:0 auto auto 0;width:var(--park-width);height:var(--park-height);visibility:hidden;pointer-events:none;overflow:hidden}
  /* A modal sheet picker may be opened from the visible PDF navigation. */
  .panes>.parked :global(dialog[open]){visibility:visible;pointer-events:auto}
  .gsheet-btn{font-size:12px;color:var(--green-pill-text);border-color:var(--green-btn-border);background:var(--green-btn-bg)}
  .sync-pill{font-size:12px;color:var(--green-pill-text);background:var(--green-pill-bg);border-color:var(--green-pill-border);font-weight:600}
  .sync-pill.manual{padding:3px 8px;border:1px solid var(--blue-manual-border);border-radius:4px;background:var(--blue-manual-bg);color:var(--blue-manual-text);white-space:nowrap}
  .sync-pill.syncing,.sync-pill.conflict{color:var(--warn-text);background:var(--warn-bg);border-color:var(--warn-border)}
  .sync-pill.error{color:var(--danger-text);background:var(--danger-bg);border-color:var(--danger-border)}
  .google-conflict-dialog{width:580px;max-width:calc(100vw - 72px)}
  .google-conflict-values{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px}
  .google-conflict-values dt{margin-bottom:5px;font-weight:600}
  .google-conflict-values dd{margin:0;padding:8px;max-height:12rem;overflow:auto;white-space:pre-wrap;overflow-wrap:anywhere;border:1px solid var(--border-control);border-radius:4px;background:var(--bg-elevated)}
  .google-conflict-dialog .dialog-buttons{flex-wrap:wrap}
  .sheet-switch{display:flex;align-items:center;gap:5px;padding:3px 7px;background:var(--sheet-tabline-switch-bg);border-bottom:1px solid var(--sheet-tabline-switch-border);min-width:0}.sheet-switch>button{flex:none}
  .preferences{max-height:90dvh;overflow:auto}.pref-lead{margin:4px 0 12px;color:var(--text-secondary)}.preference-hint{color:var(--text-muted);font-size:12px;margin:12px 0 0}
  .preferences .keyrow{flex-wrap:wrap;column-gap:12px}.binding-controls{display:flex;align-items:center;gap:6px;margin-left:auto}.preferences .cancel-recording{min-width:0;font-size:11px;padding-inline:7px}
  .key-alert{margin:4px 0 8px;padding:6px 10px;border-radius:5px;background:var(--alert-bg);border:1px solid var(--alert-border);color:var(--alert-text);font-size:12px;font-weight:600}
  .page-key-note{display:flex;align-items:center;justify-content:space-between;gap:12px;border-top:1px solid var(--border-divider);margin-top:12px;padding:12px 0 4px;font-size:12px}.page-key-note button{flex:none;color:var(--green-soft-text)}
</style>
