<script>
  import {onMount, tick} from 'svelte';
  import ExcelPane from './lib/ExcelPane.svelte';
  import PdfPane from './lib/PdfPane.svelte';
  import SheetTabs from './lib/SheetTabs.svelte';
  import OverlayPresets from './lib/OverlayPresets.svelte';
  import GoogleSheetDialog from './lib/GoogleSheetDialog.svelte';
  import ExcelUploadDialog from './lib/ExcelUploadDialog.svelte';
  import {choose,readExcel,saveExcel,closeFile,reopen,rememberDocument,forgetDocument,restoreDocuments,selectPdfFolder,refreshPdfFolder,openPdfEntry,savePdfProgress} from './lib/files.js';
  import {findMatchingPdf,findMatchingSheet,resolvePdfEntryStatus} from './lib/pdf/pdf-folder.js';
  import {countDoneSheets} from './lib/sheet-done.js';
  import {QUICK_COMMENT_CLEAR,QUICK_COMMENT_PRESETS,normalizeQuickComment} from './lib/quick-comment.js';
  import {rememberRecentSheet} from './lib/gsheet-url.js';
  import {loadRememberedDocuments} from './lib/restore-files.js';
  import {defaultOverlay,normalizeOverlay,overlayTarget,overlayColumns,overlayRow as rowOfPage,shiftToRow,pageForRow,assertOverlayEdit} from './lib/text-overlay.js';
  import {shiftKey,loadShiftStore,saveShiftStore,withShifts} from './lib/overlay-shifts.js';
  import {chord,defaultKeys,validShortcut,isPdfPageAction,isReloadKey,normalizeKeymap,shortcutAction,stepValue} from './lib/keys.js';
  import {normalizePaneMode,paneVisible,showPaneMode,hidePaneMode,paneColumn,paneSize} from './lib/pane-layout.js';
  import {Tooltip} from 'bits-ui';
  import Ribbon from './lib/ui/Ribbon.svelte';
  import ToolButton from './lib/ui/ToolButton.svelte';
  import ToolMenu from './lib/ui/ToolMenu.svelte';
  import ToolPopover from './lib/ui/ToolPopover.svelte';
  import ZoomSlider from './lib/ui/ZoomSlider.svelte';
  import {closePopups} from './lib/ui/popups.js';
  import {HomeIcon,AuditIcon,CloudIcon,EditBarIcon,ExcelIcon,FindFileIcon,FindSheetIcon,FolderIcon,FormatCatalogIcon,FullscreenIcon,HelpIcon,InfoIcon,KeyboardIcon,MarksIcon,MissingIcon,OverlayIcon,PdfIcon,PinIcon,PositionsIcon,PrintIcon,RedoIcon,ReloadIcon,ReplaceIcon,ResetIcon,SaveCopyIcon,SaveIcon,SearchIcon,SerialIcon,SettingsIcon,SortIcon,SplitIcon,SwapPanesIcon,TabColorIcon,UndoIcon,UploadIcon} from './lib/ui/icons.js';
  import SelectMenu from './lib/ui/SelectMenu.svelte';
  import {createIntegrationHub} from './lib/services/connector-registry.js';
  import {registerWorkspaceTools} from './lib/services/register-workspace-tools.js';
  const STEP_PRESETS=[20,40,80,100,160,250,400,800].map(v=>({value:String(v),label:String(v)}));
  const ZOOM_PRESETS=[25,50,75,90,100,125,200,500];
  const RIBBON_TABS = [
    {id:'home',label:'Trang chủ',icon:HomeIcon},
    {id:'format',label:'Định dạng',icon:EditBarIcon},
    {id:'compare',label:'Đối chiếu',icon:SwapPanesIcon},
    {id:'records',label:'Công cụ hồ sơ',icon:FolderIcon},
    {id:'view',label:'Hiển thị',icon:SplitIcon}
  ];
  const integrationHub=createIntegrationHub();
  export function getIntegrationHub(){return integrationHub;}
  let excel, pdf, excelFile=null, pdfFile=null, pdfFolder=null, activePdfEntryId='', loadingPdfEntryId='', state={}, busy=false, status='Mở Excel và PDF để bắt đầu đối chiếu.';
  let split=50, swapped=false, steps={excel:80,pdf:160}, keymap={...defaultKeys}, editTools=true, excelZoom=1, autoMatchSheet=true;
  let suppressPdfAutoMatchSheetId='', queuedAutoPdfSheet=null;
  let quickHighlightColor='#ff0000';
  let quickComment=normalizeQuickComment();
  function changeQuickComment(patch){
    quickComment=normalizeQuickComment({...quickComment,...patch});
    if(!remember())tell('Không lưu được cài đặt comment nhanh trên máy.');
  }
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
  let theme = 'light';
  $: document.documentElement.dataset.theme = theme;
  let ribbonTab='home', ribbonCollapsed=false, sidebarCompact=window.innerWidth < 1050, formatHost=null;
  function updateExcelState(next){
    const prevSheetId=state.sheetId||'';
    const sheetChanged=!!prevSheetId&&!!next.sheetId&&next.sheetId!==prevSheetId;
    // Editing/cursor updates must not invalidate the PDF folder's list of sheet matches.
    if(sheetTabs!==next.sheets)sheetTabs=next.sheets;
    if(next.status&&next.status!==state.status)tell(next.status);
    state=next;
    if(sheetChanged){
      if(suppressPdfAutoMatchSheetId&&next.sheetId===suppressPdfAutoMatchSheetId){
        suppressPdfAutoMatchSheetId='';
        return;
      }
      suppressPdfAutoMatchSheetId='';
      if(autoMatchSheet&&next.sheet&&pdfFolder?.entries?.length){
        syncPdfForSheet(next.sheet,{reveal:false,announce:true});
      }
    }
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
    try{await excel.toggleOverlayHighlight(target,quickHighlightColor,quickComment);}catch(e){error(e);}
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
  let container, prefs, leave, help, about, gsheetDialog, uploadDialog, dirtyChoice, leaveSaving=false, leaveError='', recording='', draft={}, keyIssue='', dragging=false;
  const labels={excelUp:'Cuộn Excel lên',excelDown:'Cuộn Excel xuống',pdfUp:'Cuộn PDF lên',pdfDown:'Cuộn PDF xuống',pdfPrev:'PDF: trang trước',pdfNext:'PDF: trang sau',pdfFirst:'PDF: trang đầu',pdfLast:'PDF: trang cuối',overlayRowDec:'Trang này: lùi 1 hàng',overlayRowInc:'Trang này: tiến 1 hàng',overlayToggle:'Bật / tắt chữ nổi'};
  const apple=/Mac|iPhone|iPad/.test(navigator.platform||'');
  const mod=apple?'⌘':'Ctrl';
  let windowApi, closeListener, closing=false, alive=true, nativeFullscreen=false;
  let marksDialog, marks=[];
  let positionPresets;
  function showPositionPresets(){
    if(busy||overlayEditTarget||state.editing)return;
    positionPresets.open(overlaySettings);
  }
  const tell=message=>{status=String(message)};
  function error(e){tell(e?.message||e)}
  function remember(){try{localStorage.setItem('doi-chieu.view.v5',JSON.stringify({steps,keymap,split,swapped,editTools,enterDown,overlaySettings,paneMode,excelZoom,quickHighlightColor,quickComment,autoMatchSheet,ribbonTab,ribbonCollapsed,sidebarCompact,theme}));return true;}catch{return false;}}
  function readable(s){return s.split('+').map(key=>({Mod:mod,Alt:apple?'⌥':'Alt',Space:'Space',Plus:'[+]',ArrowUp:'↑',ArrowDown:'↓',ArrowLeft:'←',ArrowRight:'→'})[key]||key).join('+')}
  function adjust(kind,text){steps={...steps,[kind]:stepValue(text,steps[kind])};remember()}
  function dialogOpen(){return !!document.querySelector('dialog[open]')}
  function show(d){closePopups();if(!d.open)d.showModal()}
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
    closePopups();if(busy||overlayEditTarget)return;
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
      suppressPdfAutoMatchSheetId=matched.id;
      excel.selectSheet(matched.id);
      if(announce)tell('Đã khớp sheet “'+matched.name+'” theo '+pdfName);
    }else if(announce){
      tell('Đang ở đúng sheet “'+matched.name+'” khớp với '+pdfName);
    }
    return matched;
  }
  function syncPdfForSheet(sheetName,{reveal=false,announce=true}={}){
    if(!sheetName||!pdfFolder?.entries?.length||overlayEditTarget)return null;
    const matched=findMatchingPdf(sheetName,pdfFolder.entries);
    if(!matched)return null;
    if(matched.id===activePdfEntryId&&pdfFile){
      if(reveal)revealPane('pdf');
      return matched;
    }
    if(busy){
      queuedAutoPdfSheet={sheetId:state.sheetId,sheetName};
      return matched;
    }
    selectPdfFolderEntry(matched,{syncSheet:false,reveal,sourceSheet:announce?sheetName:''});
    return matched;
  }
  async function findPdfForSheet(sheetName=state.sheet){
    if(busy||overlayEditTarget)return;
    const targetName=String(sheetName||state.sheet||'').trim();
    if(!pdfFolder){
      const folder=await openPdfFolder();
      if(!folder)return;
    }
    if(!pdfFolder?.entries?.length){
      tell('Thư mục “'+(pdfFolder?.name||'')+'” chưa có file PDF nào.');
      return;
    }
    const matched=targetName?findMatchingPdf(targetName,pdfFolder.entries):null;
    if(matched&&(matched.id!==activePdfEntryId||!pdfFile)){
      await selectPdfFolderEntry(matched,{syncSheet:false,reveal:true,sourceSheet:targetName});
      return;
    }
    revealPane('pdf');
    await tick();
    if(matched&&matched.id===activePdfEntryId&&pdfFile){
      tell('Đang mở đúng PDF khớp tab “'+targetName+'”: '+matched.name+'.');
    }else if(targetName){
      tell('Chưa có PDF trùng khớp hẳn với tab “'+targetName+'” — chọn trong thư mục.');
    }
    pdf?.findPdfFile(targetName);
  }
  function toggleAutoMatchSheet(){
    autoMatchSheet=!autoMatchSheet;
    remember();
    if(autoMatchSheet&&pdfFile){
      const matched=syncSheetForPdf(pdfFile.name,true);
      if(!matched&&excelFile)tell('Đã bật tự khớp hai chiều giữa sheet và PDF (chưa có sheet khớp tên hiện tại).');
    }else if(autoMatchSheet&&state.sheet&&pdfFolder?.entries?.length){
      const matched=syncPdfForSheet(state.sheet,{reveal:false,announce:true});
      if(!matched)tell('Đã bật tự khớp hai chiều giữa sheet và PDF.');
    }else{
      tell(autoMatchSheet?'Đã bật tự khớp hai chiều giữa sheet và PDF.':'Đã tắt tự khớp hai chiều giữa sheet và PDF.');
    }
  }
  function applyPdfFolder(folder){
    if(!folder){pdfFolder=null;activePdfEntryId='';return;}
    pdfFolder={name:folder.name,entries:folder.entries||[]};
    activePdfEntryId=folder.activeEntryId||'';
  }
  async function openPdfFolder(){
    let openedFolder=null;
    await run(async()=>{
      const folder=await selectPdfFolder(pdfFile?.id||null);
      if(!folder)return;
      openedFolder=folder;
      applyPdfFolder(folder);
      revealPane('pdf');
      tell(folder.entries.length
        ?'Đã mở thư mục PDF “'+folder.name+'” ('+folder.entries.length+' file) — chọn tab ở thanh dưới để tải.'
        :'Thư mục “'+folder.name+'” không có file PDF nào.');
    });
    return openedFolder;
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
  async function selectPdfFolderEntry(entry,{syncSheet=true,reveal=true,sourceSheet=''}={}){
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
        if(reveal)revealPane('pdf');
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
      if(syncSheet){
        const matched=syncSheetForPdf(entry.name);
        if(matched)tell('Đã mở '+entry.name+' · Tự khớp sheet “'+matched.name+'”');
      }else if(sourceSheet){
        tell('Tab “'+sourceSheet+'” · Đã mở PDF khớp: '+entry.name);
      }
    }
    const pending=queuedAutoPdfSheet;
    queuedAutoPdfSheet=null;
    if(pending&&pending.sheetId===state.sheetId&&autoMatchSheet&&pdfFolder?.entries?.length){
      syncPdfForSheet(pending.sheetName,{reveal:false,announce:true});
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
    closePopups();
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
    try{
      const w=(await import('@tauri-apps/api/window')).getCurrentWindow();nativeFullscreen=!await w.isFullscreen();await w.setFullscreen(nativeFullscreen);
    }catch(e){error(e)}
  }
  function reset(){
    overlayOn=false;setPaneMode('both');overlaySettings={...defaultOverlay};swapped=false;split=50;steps={excel:80,pdf:160};
    excel?.resetView();pdf?.resetView();remember();
  }
  function moveSplitter(e){
    if(!dragging)return;
    const b=container.getBoundingClientRect();
    split=Math.max(18,Math.min(82,100*(e.clientX-b.left)/b.width));
  }
  function endSplit(){if(dragging){dragging=false;remember()}}
  function toggleTools(){editTools=!editTools;excel?.setEditTools(editTools);remember()}
  $: recordsReady=!!excelFile&&!busy&&!state.frozen;
  function openGoogleDialog(){gsheetDialog.open(excelFile?.liveSync?excelFile.url:'')}
  async function openCatalogTool(kind,quick=false){
    if(!excelFile||busy||overlayEditTarget)return;
    if(quick){revealPane('excel');await tick();}
    try{await excel.openCatalogTool(kind,excelFile.serial_key,quick);}
    catch(e){error(e);}
  }
  async function quickFormatCatalog(){
    if(!excelFile||busy||overlayEditTarget)return;
    if(!state.canFormatCatalog){
      tell(state.editReason||'Không thể format nhanh sheet đang mở.');
      return;
    }
    revealPane('excel');
    await tick();
    const sheetName=state.sheet||'';
    tell(sheetName?'Đang format nhanh sheet “'+sheetName+'”…':'Đang format nhanh sheet hiện tại…');
    try{
      const res=await excel.quickFormatCatalog();
      if(!res)return;
      if(res.ok)tell(res.message);
      else error(res.message);
    }catch(e){error(e);}
  }
  async function openSheetFinder(){
    if(!recordsReady||overlayEditTarget)return;
    revealPane('excel');
    await tick();
    try{await excel.findSheet();}catch(e){error(e);}
  }
  async function findFolio(){
    if(!recordsReady||overlayEditTarget)return;
    revealPane('excel');
    await tick();
    try{await excel.findFolio();}catch(e){error(e);}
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
    // Menu và popover đang mở tự xử lý phím điều hướng; tổ hợp Ctrl/Alt và phím F vẫn dùng được.
    if(!e.ctrlKey&&!e.metaKey&&!e.altKey&&!/^F\d+$/.test(e.key)&&(e.target?.closest?.('.ui-popup')||(code==='Escape'&&document.querySelector('.ui-popup'))))return;
    if(dialogOpen())return;
    const input=inputFocus(e.target);
    const protectedFocus=!!e.target?.closest?.('.excel-slot,.sheet-switch,[role="tablist"],[role="slider"],.cell-tools,.ui-popup,button,a[href],[role="button"]');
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
    if(code==='Mod+A'&&!input&&!busy&&excelFile&&e.target?.closest?.('.excel-slot,.format-host')){
      e.preventDefault();e.stopPropagation();excel.selectAll();excel.focusGrid();return;
    }
    if(code==='Mod+Alt+F'||(!e.getModifierState?.('AltGraph')&&(e.ctrlKey||e.metaKey)&&e.altKey&&!e.shiftKey&&e.code==='KeyF')){
      e.preventDefault();e.stopPropagation();
      if(!busy){closePopups();quickFormatCatalog();}
      return;
    }
    const fn={
      'Mod+O':()=>open('excel'),'Mod+Shift+O':()=>open('pdf'),'Mod+S':()=>saveCurrent(),
      'Mod+Shift+S':()=>saveCurrent(true),'Mod+F':()=>findExcel(false),'Mod+H':()=>findExcel(true),
      'Mod+G':openSheetFinder,'F5':()=>open('excel',true),'Shift+F5':()=>open('pdf',true),
      'Mod+Shift+R':reset,'F11':fullscreen,'F1':()=>show(help),
      'Mod+F1':()=>{ribbonCollapsed=!ribbonCollapsed;remember();}
    }[code];
    if(fn){e.preventDefault();e.stopPropagation();if(!busy){closePopups();fn();}}
  }
  onMount(()=>{
    try{
      const s=JSON.parse(localStorage.getItem('doi-chieu.view.v5')||'{}');
      theme = s.theme === 'dark' ? 'dark' : 'light';
      steps={excel:stepValue(s.steps?.excel,80),pdf:stepValue(s.steps?.pdf,160)};
      keymap=normalizeKeymap(s.keymap);
      split=Math.max(18,Math.min(82,Number(s.split)||50));swapped=s.swapped===true;editTools=s.editTools!==false;enterDown=true;autoMatchSheet=s.autoMatchSheet!==false;
      overlaySettings=normalizeOverlay(s.overlaySettings);
      if(typeof s.quickHighlightColor==='string' && /^#[0-9a-f]{6}$/i.test(s.quickHighlightColor))quickHighlightColor=s.quickHighlightColor.toLowerCase();
      quickComment=normalizeQuickComment(s.quickComment);
      excelZoom=typeof s.excelZoom==='number'&&Number.isFinite(s.excelZoom)&&s.excelZoom>=0.25&&s.excelZoom<=5?s.excelZoom:1;
      if(RIBBON_TABS.some(tab=>tab.id===s.ribbonTab))ribbonTab=s.ribbonTab;
      ribbonCollapsed=s.ribbonCollapsed===true;
      if(typeof s.sidebarCompact==='boolean')sidebarCompact=s.sidebarCompact;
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

<svelte:window on:blur={endSplit}/>
<Tooltip.Provider delayDuration={450} skipDelayDuration={250} ignoreNonKeyboardFocus disableHoverableContent>
<main class:compact={sidebarCompact}>
  <Ribbon tabs={RIBBON_TABS} bind:compact={sidebarCompact}
    sheets={sheetTabs} documentKey={excelFile?.spreadsheetId||excelFile?.id} sheetId={state.sheetId} doneCount={doneSheetCount} {pageInfo}
    disabled={!recordsReady} onselect={id=>excel.selectSheet(id)} onfind={openSheetFinder}
    onaudit={()=>openCatalogTool('highlights')} {mod} bind:value={ribbonTab} bind:collapsed={ribbonCollapsed} collapseKey={mod+'+F1'} inert={!!overlayEditTarget} onchange={remember}>
    {#snippet quick()}
      {#if excelFile?.liveSync}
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
        <ToolButton label="Lưu" shortcut={mod+'+S'} icon={SaveIcon} disabled={busy||!excelFile} onclick={()=>saveCurrent()}>{#if unsaved}<span class="save-dot" aria-hidden="true"></span>{/if}</ToolButton>
        <ToolButton label="Lưu bản sao" shortcut={mod+'+Shift+S'} icon={SaveCopyIcon} disabled={busy||!excelFile} onclick={()=>saveCurrent(true)}/>
      {/if}
      <ToolButton label="Hoàn tác" shortcut={mod+'+Z'} icon={UndoIcon} disabled={busy||!excelFile||!state.canUndo} onclick={()=>excel?.undo()}/>
      <ToolButton label="Làm lại" shortcut={mod+'+Y'} icon={RedoIcon} disabled={busy||!excelFile||!state.canRedo} onclick={()=>excel?.redo()}/>
    {/snippet}
    {#snippet panel(id)}
      {#if id==='home'}
        <div class="ui-group">
          <span class="ui-split">
            <ToolButton label={(excelFile?'Đổi':'Mở')+' Excel'} text shortcut={mod+'+O'} icon={ExcelIcon} disabled={busy} onclick={()=>open('excel')}/>
            <ToolMenu arrow label="Lệnh khác cho Excel" disabled={busy} items={[
              {label:'Mở Google Sheet…',icon:CloudIcon,onselect:openGoogleDialog},
              {label:'Tải lại Excel',icon:ReloadIcon,shortcut:'F5',disabled:!excelFile,onselect:()=>open('excel',true)}
            ]}/>
          </span>
          <ToolButton label="Mở Google Sheet…" text="Google Sheet" hint="Mở và sửa trực tiếp từ đường link" icon={CloudIcon} disabled={busy} onclick={openGoogleDialog}/>
          <ToolButton label="Đẩy Excel lên Google Sheet…" text="Đẩy Excel lên…" hint={excelFile?.liveSync?'Mỗi file Excel thành một tab, tự báo file trùng tên':'Hãy mở Google Sheet trước, file sẽ được đẩy vào bảng đang mở'} icon={UploadIcon} disabled={busy||!!state.editing||!excelFile?.liveSync} onclick={()=>{closePopups();uploadDialog.open();}}/>
          <span class="ui-split">
            <ToolButton label={(pdfFile?'Đổi':'Mở')+' PDF'} text shortcut={mod+'+Shift+O'} icon={PdfIcon} disabled={busy} onclick={()=>open('pdf')}/>
            <ToolMenu arrow label="Lệnh khác cho PDF" disabled={busy} items={[
              {label:'Mở thư mục PDF…',icon:FolderIcon,onselect:openPdfFolder},
              {label:'Tìm file PDF'+(pdfFolder?.entries?.length?' ('+pdfFolder.entries.length+')':''),icon:FindFileIcon,disabled:!pdfFolder?.entries?.length,onselect:()=>pdf?.findPdfFile()},
              {label:'Tải lại PDF',icon:ReloadIcon,shortcut:'Shift+F5',disabled:!pdfFile,onselect:()=>open('pdf',true)}
            ]}/>
          </span>
        </div>
        <div class="ui-group">
          <ToolButton label="Tìm sheet" text shortcut={mod+'+G'} icon={FindSheetIcon} disabled={!excelFile||busy} onclick={openSheetFinder}/>
          <ToolButton label="Thay thế" text shortcut={mod+'+H'} icon={ReplaceIcon} disabled={!excelFile||busy} onclick={()=>findExcel(true)}/>
        </div>
      {:else if id==='format'}
        <div class="format-host" class:off={!excelVisible} bind:this={formatHost} inert={!excelVisible||busy||!!overlayEditTarget}></div>
        {#if !editTools}<ToolButton label="Hiện thanh sửa Excel" text icon={EditBarIcon} onclick={toggleTools}/>{/if}
      {:else if id==='compare'}
        <div class="ui-group">
          <ToolButton label="Chữ nổi" text shortcut={readable(keymap.overlayToggle)} hint="Hiện nội dung Excel cạnh bản scan" icon={OverlayIcon} pressed={overlayOn} disabled={busy||!excelFile||!pdfFile} onclick={toggleOverlay}/>
          <ToolButton label="Vị trí chữ nổi đã lưu" text icon={PositionsIcon} disabled={busy||!!state.editing} onclick={showPositionPresets}/>
        </div>
        <div class="ui-group">
          <ToolButton label="Dò số tờ" class="primary-tool" text icon={SearchIcon} disabled={!recordsReady} onclick={findFolio}/>
          <ToolButton label="Ghim ô và trang hiện tại" text="Ghim ô và trang" icon={PinIcon} disabled={!excelFile||!pdfFile||busy} onclick={addMark}/>
          <ToolButton label="Mốc đối chiếu" text={'Mốc đối chiếu ('+marks.length+')'} icon={MarksIcon} disabled={!marks.length} onclick={()=>{markError='';show(marksDialog)}}/>
        </div>
      {:else if id==='records'}
        <div class="ui-group">
          <ToolButton label="Quét nhanh sheet này" class="primary-tool" text icon={SearchIcon} hint="Kiểm tra nhanh trên sheet có tên bắt đầu bằng số (theo loại hồ sơ đã chọn)" disabled={!recordsReady||!/^\d/.test(state.sheet||'')} onclick={()=>openCatalogTool('highlights',true)}/>
          <ToolButton label="Kiểm tra lỗi hồ sơ…" text icon={AuditIcon} disabled={!recordsReady} onclick={()=>openCatalogTool('highlights')}/>
        </div>
        <div class="ui-group">
          <ToolButton label="Đánh lại STT hàng loạt…" text="Đánh lại STT…" icon={SerialIcon} disabled={!recordsReady} onclick={()=>openCatalogTool('serials')}/>
          <ToolButton label="Báo cáo tập bị thiếu…" text="Tập bị thiếu…" icon={MissingIcon} disabled={!recordsReady} onclick={()=>openCatalogTool('missingVolumes')}/>
        </div>
        <div class="ui-group">
          <ToolButton label="Chuẩn hóa định dạng mục lục…" text="Chuẩn hóa…" shortcut={mod+'+Alt+F'} hint={state.editReason||'Mở Chuẩn hóa & lưu cấu hình · Nhấn '+mod+'+Alt+F để format nhanh sheet đang mở theo cấu hình đã lưu'} icon={FormatCatalogIcon}
            disabled={!excelFile||busy||!state.canFormatCatalog} onclick={()=>openCatalogTool('catalogFormat')}/>
          <ToolButton label="Sắp xếp tất cả tab…" text="Sắp xếp tab…" icon={SortIcon} disabled={!recordsReady||!state.canReorderSheets} onclick={()=>openCatalogTool('sortTabs')}/>
          <ToolButton label="Đổi màu tab hàng loạt…" text="Đổi màu tab…" hint={state.canReorderSheets?'Đổi màu nhiều tab cùng lúc hoặc đổi nhanh từ màu này sang màu khác':'Không thể đổi màu tab trên bảng chỉ đọc'} icon={TabColorIcon} disabled={!recordsReady||!state.canReorderSheets} onclick={()=>openCatalogTool('batchTabColor')}/>
        </div>
        <div class="ui-group">
          <ToolButton label="In 2 mặt…" text hint="Lọc sheet theo màu tab, xuất PDF A4 và chèn trang trắng sau hồ sơ lẻ trang" icon={PrintIcon} disabled={!recordsReady} onclick={()=>openCatalogTool('duplexPrint')}/>
        </div>
      {:else}
        <div class="ui-group">
          {#each ['excel','pdf'] as kind}
            {@const name=kind==='excel'?'Excel':'PDF'}
            {@const shown=paneVisible(paneMode,kind)}
            <ToolButton label={'Khung '+name} text icon={kind==='excel'?ExcelIcon:PdfIcon} pressed={shown}
              disabled={busy||(shown&&paneMode!=='both')||(shown&&kind==='excel'&&!!state.editing)}
              hint={shown?(paneMode!=='both'?'Phải giữ ít nhất một khung đang hiện':'Ẩn khung, giữ tài liệu đang mở'):(kind==='excel'?excelFile:pdfFile)?'Hiện lại tài liệu đang mở':'Hiện khung và chọn tệp'}
              onclick={()=>togglePane(kind)}/>
          {/each}
        </div>
        <div class="ui-group">
          <ToolButton label="Hoán đổi hai khung" text icon={SwapPanesIcon} disabled={paneMode!=='both'} onclick={()=>{swapped=!swapped;remember()}}/>
          <ToolButton label="Chia đều hai khung" text="Chia đều" icon={SplitIcon} disabled={paneMode!=='both'} onclick={()=>{split=50;remember()}}/>
        </div>
        <div class="ui-group">
          <ToolButton label="Thanh sửa Excel" text icon={EditBarIcon} pressed={editTools} onclick={toggleTools}/>
          <ToolButton label="Đặt lại bố cục và chữ nổi" text="Đặt lại bố cục" shortcut={mod+'+Shift+R'} icon={ResetIcon} disabled={busy} onclick={reset}/>
          <ToolButton label="Toàn màn hình" text shortcut="F11" icon={FullscreenIcon} onclick={fullscreen}/>
        </div>
      {/if}
    {/snippet}
    {#snippet end()}
      <button class="global-search" aria-label="Tìm trong Excel" disabled={!excelFile||busy} on:click={()=>findExcel(false)}>
        <SearchIcon class="ui-icon" aria-hidden="true"/><span>Tìm trong Excel</span><kbd>{mod}+F</kbd>
      </button>
      <ToolPopover label="Cài đặt" icon={SettingsIcon} align="end">
        <div class="settings">
          <div class="setting-row">
            <span>Giao diện</span>
            <div class="theme-choice" role="group" aria-label="Giao diện">
              {#each [['light', 'Sáng'], ['dark', 'Tối']] as [id, label]}
                <button type="button" aria-pressed={theme === id} on:click={() => {
                  theme = id;
                  if (!remember()) tell('Không lưu được giao diện trên máy.');
                }}>{label}</button>
              {/each}
            </div>
          </div>
          <hr/>
          <label class="setting-row">
            <span>Màu đánh dấu ô</span>
            <input type="color" value={quickHighlightColor} on:change={e=>{
              quickHighlightColor=e.currentTarget.value;
              if(!remember())tell('Không lưu được màu đánh dấu ô trên máy.');
            }}/>
          </label>
          <label class="setting-row">
            <span>Comment nhanh khi đánh dấu</span>
            <input type="checkbox" checked={quickComment.on} on:change={e=>changeQuickComment({on:e.currentTarget.checked})}/>
          </label>
          {#if quickComment.on}
            <label class="setting-row">
              <span>Chữ / icon</span>
              <SelectMenu editable size="sm" width="140px" align="right" ariaLabel="Nội dung comment nhanh"
                value={quickComment.text} options={QUICK_COMMENT_PRESETS} onchange={text=>changeQuickComment({text})}/>
            </label>
            <label class="setting-row">
              <span>Khi bỏ dấu</span>
              <SelectMenu size="sm" width="140px" align="right" ariaLabel="Comment nhanh khi bỏ dấu"
                value={quickComment.clear} options={QUICK_COMMENT_CLEAR} onchange={clear=>changeQuickComment({clear})}/>
            </label>
            <p class="setting-hint">Excel trên máy dùng ghi chú ô, không có Resolve nên bỏ dấu sẽ xóa ghi chú nhanh.</p>
          {/if}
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
      </ToolPopover>
      <ToolMenu label="Trợ giúp" icon={HelpIcon} caret={false} align="end" items={[
        {label:'Hướng dẫn',icon:HelpIcon,shortcut:'F1',onselect:()=>show(help)},
        {label:'Phím tắt…',icon:KeyboardIcon,onselect:showKeys},
        {label:'Thông tin phiên bản',icon:InfoIcon,onselect:()=>show(about)}
      ]}/>
    {/snippet}
  </Ribbon>
  {#if restoreNotice}<div class="restore-notice" role="status"><span>{restoreNotice}</span><button aria-label="Đóng thông báo mở lại tệp" on:click={()=>restoreNotice=''}>Đóng</button></div>{/if}
  {#if !excelVisible}<div class="sheet-switch" inert={busy||!!overlayEditTarget}>
    <button aria-label="Tab trước" title="Tab Excel trước" disabled={!excelFile||state.sheetIndex<=0} on:click={()=>run(()=>excel.stepSheet(-1))}>‹ Trước</button>
    <SheetTabs sheets={state.sheets||[]} activeId={state.sheetId||''} disabled={!excelFile||state.frozen} reorderable={state.canReorderSheets===true} onselect={id=>excel.selectSheet(id)} onmenu={id=>excel.sheetMenu(id)} onmove={(id,index)=>excel.moveSheet(id,index)} onmarkblack={state.canReorderSheets?id=>excel.markSheetBlack(id):null}/>
    <button title={'Tìm sheet (Ctrl+G)'+(doneSheetCount>0?' · Đã xong '+doneSheetCount+'/'+state.sheetCount+' (tab đen)':'')} disabled={!excelFile||state.frozen} on:click={openSheetFinder}>{state.sheetCount?state.sheetIndex+1:0}/{state.sheetCount||0}{doneSheetCount>0?' · '+doneSheetCount+'✓':''} ▾</button>
    <button aria-label="Tab sau" title="Tab Excel sau" disabled={!excelFile||state.sheetIndex>=state.sheetCount-1} on:click={()=>run(()=>excel.stepSheet(1))}>Sau ›</button>
  </div>{/if}
  <div class="panes" bind:this={container} style:grid-template-columns={paneMode==='both'?split+'fr 7px '+(100-split)+'fr':'minmax(0,1fr)'}>
    <div class="excel-slot" class:parked={!excelVisible} bind:this={excelSlot} inert={!excelVisible||busy||!!overlayEditTarget}
      style:grid-column={paneColumn(paneMode,'excel',swapped)} style:--park-width={parked.excel.width+'px'} style:--park-height={parked.excel.height+'px'}><ExcelPane bind:this={excel} toolbarHost={formatHost} localDocId={excelFile&&!excelFile.liveSync?excelFile.id:''} scrollStep={steps.excel} {enterDown} {overlayRow} {overlayCols} onstate={updateExcelState} onoverlay={v=>overlaySnapshot=v} onzoomchange={v=>{excelZoom=v;remember()}}
        pdfFolderName={pdfFolder?.name||''} pdfFolderEntries={pdfFolder?.entries||[]} {activePdfEntryId} onfindpdf={findPdfForSheet}
        onopenexcel={()=>open('excel')} onopengoogle={openGoogleDialog}
        onauditjump={followAuditIssue} oncheckcatalog={()=>openCatalogTool('highlights')} onshowexcel={()=>revealPane('excel')}/></div>
    <!-- svelte-ignore a11y_no_noninteractive_tabindex a11y_no_noninteractive_element_interactions -->
    {#if paneMode==='both'}<div class="splitter" inert={!!overlayEditTarget} role="separator" aria-label="Độ rộng hai khung" aria-orientation="vertical" aria-valuemin={18} aria-valuemax={82} aria-valuenow={Math.round(split)} tabindex="0"
      on:pointerdown={e=>{e.currentTarget.setPointerCapture(e.pointerId);dragging=true}}
      on:pointermove={moveSplitter} on:pointerup={endSplit} on:lostpointercapture={endSplit}
      on:dblclick={()=>{split=50;remember()}} on:keydown={e=>{if(['ArrowLeft','ArrowRight'].includes(e.key)){split=Math.max(18,Math.min(82,split+(e.key==='ArrowLeft'?-2:2)));remember();e.preventDefault()}}}></div>{/if}
    <div class="pdf-slot" class:parked={!pdfVisible} bind:this={pdfSlot} inert={!pdfVisible}
      style:grid-column={paneColumn(paneMode,'pdf',swapped)} style:--park-width={parked.pdf.width+'px'} style:--park-height={parked.pdf.height+'px'}><PdfPane onopenpdf={()=>open('pdf')} onpresets={showPositionPresets} pageKeys={keymap} paneActive={pdfVisible} bind:this={pdf} scrollStep={steps.pdf} onmessage={tell} {overlayOn} canOverlay={!!excelFile&&!!pdfFile} ontoggleoverlay={toggleOverlay} overlaySettings={overlayView} {overlay} onrow={setOverlayRow} onresetrows={resetOverlayRows} onlocate={locateSelectedRow} highlightColor={quickHighlightColor} overlayMaxCol={overlaySnapshot?.model?.maxCol||1} onpage={v=>pageInfo=v} onoverlaychange={changeOverlay} onoverlayedit={openOverlayEdit} onoverlayhighlight={highlightOverlayCell} {overlaySnapshot} overlayBusy={busy} editTarget={overlayEditTarget} draft={overlayDraft} saving={overlaySaving} editError={overlayError} onmoveoverlay={moveOverlay} ondraft={v=>{draftLatest=v;}} onapply={saveOverlayEdit} oncancel={cancelOverlayEdit} folderName={pdfFolder?.name||''} folderEntries={pdfFolder?.entries||[]} activeFolderEntryId={activePdfEntryId} loadingEntryId={loadingPdfEntryId} {autoMatchSheet} hasExcel={!!excelFile} sheets={sheetTabs} isLiveSheet={!!excelFile?.liveSync} onopenfolder={openPdfFolder} onselectentry={selectPdfFolderEntry} onrefreshfolder={refreshFolder} ontoggleautomatch={toggleAutoMatchSheet} ontoggledone={toggleEntryDone}/></div>
  </div>
  <footer class="statusbar"><span class="lamp" class:dirty={unsaved}></span><span class="status" role="status" title={status}>{unsaved?'Chưa lưu · ':''}{status}</span>
    {#if state.sheet}<span class="cell-location" title={'Sheet '+state.sheet+' · Ô '+state.cell}>{state.sheet} · {state.cell}</span>{/if}
    {#if excelVisible}<ZoomSlider percent={Math.round(excelZoom*100)} presets={ZOOM_PRESETS} disabled={!excelFile} onchange={pct=>excel?.setZoomPercent(pct)} oncomplete={()=>excel?.focusGrid()}/>{/if}</footer>
</main>
</Tooltip.Provider>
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
  <p>Giao diện mặc định là Sáng. Chọn Cài đặt → Giao diện → Sáng hoặc Tối. Ứng dụng nhớ lựa chọn trên máy. Dùng nút ở góc trên bên trái để thu gọn thanh bên.</p>
  <p>Mở Excel và PDF ở tab Trang chủ. Trong tab Hiển thị, bật/tắt Khung Excel và Khung PDF để xem một hoặc cả hai tài liệu; khung còn lại tự mở rộng. Nhấp đúp tab hoặc nhấn {mod}+F1 để thu gọn ribbon. Nếu chưa mở tệp, nút Mở sẽ cho chọn tệp. Ẩn không đóng tài liệu. Tên sheet và số trang chọn độc lập.</p>
  <p>Ứng dụng nhớ tệp Excel và PDF được mở thành công gần nhất, tự mở lại khi khởi động. Nếu tệp đã chuyển hoặc xóa, chọn lại tệp bằng nút Mở/Đổi.</p>
  <dl><dt>{mod}+O / {mod}+Shift+O</dt><dd>Mở Excel / mở PDF</dd><dt>{mod}+G</dt><dd>Tìm tên sheet</dd><dt>Enter / F2</dt><dd>Sửa ô đang chọn</dd><dt>{mod}+F / {mod}+H</dt><dd>Tìm / thay thế trong bảng</dd><dt>{mod}+Alt+F</dt><dd>Format nhanh sheet đang mở theo cấu hình đã lưu trong Chuẩn hóa</dd><dt>{mod}+A, {mod}+C</dt><dd>Chọn và sao chép toàn bộ sheet đang mở</dd><dt>Shift+Space / Ctrl+Space</dt><dd>Chọn cả hàng / chọn cả cột</dd><dt>{mod}+D</dt><dd>Điền từ hàng trên vào ô hoặc cả hàng đã chọn</dd><dt>{mod}+S / {mod}+Shift+S</dt><dd>Lưu file gốc / lưu bản sao</dd></dl>
  <p>Chữ nổi ({readable(keymap.overlayToggle)}): mở cả hai tệp, chọn sheet và các cột cần dò. Chọn “Bảng dò” để chữ nằm dưới bản scan. Cuộn PDF để đổi hàng; dùng nút Sửa, Đánh dấu hoặc nhấp đúp chữ.</p>
  <p>Văn bản nhiều trang: ở trang nối tiếp bấm − ({readable(keymap.overlayRowDec)}) để giữ hàng trên. Các trang sau tự dời theo; app nhớ riêng cho từng sheet và tệp PDF.</p>
  <p>Lưu nhiều bộ vị trí chữ nổi: chọn Tùy chỉnh → “Vị trí đã lưu” trên thanh chữ nổi hoặc trong tab Đối chiếu. Nhập tên và lưu vị trí hiện tại. Chọn “Dùng lại” để áp dụng bộ đã lưu; các bộ vẫn còn sau khi mở lại ứng dụng.</p>
  <p>Nhấp tên tab để chuyển sheet. Nhấp đúp để đổi màu tab thành đen. Nhấp phải để mở các thao tác khác. Ctrl+G tìm nhanh theo tên. Trong thanh tab, dùng ←/→ hoặc Home/End để chọn sheet.</p>
  <p>Vào Công cụ hồ sơ → Đánh lại STT hàng loạt để xem trước các ô cột A cần sửa, từ A5 trên từng tab có tên bắt đầu bằng số. Nhấp vào tên tab để xem từng ô. Nút Khôi phục STT mở bản sao lưu gần nhất trên máy.</p>
  <p>Chọn Kiểm tra lỗi ở thanh bên, sau đó chọn loại hồ sơ: Văn bản đi (không có cột H: quét nhanh A, B, C, F hoặc chuyên sâu A–G) hoặc Tư pháp hộ tịch (có thêm cột H · Hồ sơ kèm theo: quét nhanh A, B, C, F, H hoặc chuyên sâu A–H). Chọn sheet, cột rồi bấm Quét.</p>
  <p>Lọc theo cột, ô trống, mục cần đối chiếu hoặc gõ để tìm. Dùng “Chép gợi ý” sau khi đối chiếu với PDF. Các ô có thể tô (A, B, C, F và cột H ở loại Tư pháp hộ tịch) được tích sẵn. Xem lại lựa chọn trước khi bấm Tô đỏ. Với bảng chỉ đọc, bạn có thể xem từng lỗi và chép danh sách.</p>
  <p>Bấm vào một lỗi hoặc “Sửa lần lượt” để sửa ngay trong bảng. Danh sách dưới bảng tự cập nhật sau mỗi lần sửa. Bấm “Lỗi tiếp” để sang lỗi tiếp theo khớp bộ lọc, kể cả ở sheet khác. Nếu gặp lỗi đọc dữ liệu, bấm “Thử lại” để cập nhật kết quả. Đang bật Chữ nổi đúng hồ sơ thì PDF mở theo trang của hàng có lỗi.</p>
  <p>Khi có quyền ghi Google Sheets, bấm Tạo tab Report sau khi quét để lưu toàn bộ kết quả vào một tab mới. Tên tab có ngày giờ tạo báo cáo theo giờ Việt Nam. Bấm Mở tab Report để xem.</p>
  <p>Trên Google Sheets, vào Công cụ hồ sơ → Sắp xếp tất cả tab. Xem thứ tự mới theo số hộp, hồ sơ và số phụ rồi bấm Áp dụng. Tab chữ lên đầu, tab ẩn giữ nguyên vị trí.</p>
  <p>Thư mục PDF: bấm “Thư mục PDF” ở chân khung PDF (hoặc mũi tên cạnh nút Mở PDF) để liệt kê toàn bộ file PDF thành các tab ngang; mỗi file chỉ tải khi bạn bấm chọn tab.</p>
  <p>Chuyển trang PDF: trang trước {readable(keymap.pdfPrev)}, trang sau {readable(keymap.pdfNext)}, trang đầu {readable(keymap.pdfFirst)}, trang cuối {readable(keymap.pdfLast)}. Chỉnh hàng khớp với trang đang xem: {readable(keymap.overlayRowDec)} / {readable(keymap.overlayRowInc)}. Đổi tổ hợp trong Trợ giúp (?) → Phím tắt.</p>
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
<ExcelUploadDialog bind:this={uploadDialog} currentId={excelFile?.liveSync?excelFile.spreadsheetId:''} currentName={excelFile?.liveSync?excelFile.name:''}
  onlogin={openGoogleDialog} onrefresh={()=>excel.reloadGoogleSheet()} onstatus={tell}/>

<style>
  .global-search{display:flex;align-items:center;gap:8px;width:clamp(188px,19vw,300px);height:28px;margin-right:8px;background:var(--ui-surface);color:var(--ui-muted);border:1px solid var(--ui-border);border-radius:6px}
  .global-search kbd{margin-left:auto}
  .global-search:disabled{opacity:.75}
  @media(max-width:690px){.global-search{width:auto;padding:4px}.global-search span,.global-search kbd{display:none}}
  .restore-notice{display:flex;align-items:center;gap:12px;padding:7px 10px;background:var(--ui-warm-soft);color:var(--ui-warm);border-bottom:1px solid var(--ui-border-strong);font-size:var(--fs)}.restore-notice span{flex:1;min-width:0;overflow-wrap:anywhere}.restore-notice button{flex:none}
  .panes{position:relative;overflow:hidden}
  .save-dot{width:6px;height:6px;margin-left:-3px;border-radius:50%;background:var(--ui-warm)}
  .format-host.off{opacity:.45}
  .settings{display:grid;box-sizing:border-box;width:260px;padding:6px}
  .theme-choice{display:flex;gap:2px;border:1px solid var(--ui-border);border-radius:6px;padding:2px;background:var(--ui-ribbon)}
  .theme-choice button{min-width:54px;border-color:transparent;background:transparent;color:var(--ui-muted)}
  .theme-choice button:hover{background:var(--ui-hover)}
  .theme-choice button[aria-pressed="true"]{background:var(--ui-accent-soft);border-color:var(--ui-accent-line);color:var(--ui-accent-hover);font-weight:600}
  .setting-section{font-size:var(--fs-small);font-weight:600;color:var(--ui-muted);padding:3px 6px}
  .setting-row{display:flex;align-items:center;gap:4px;justify-content:space-between;padding:4px 6px;font-size:var(--fs)}
  .setting-row input{width:76px;height:26px;text-align:right}
  .setting-row input[type="checkbox"]{width:auto;height:auto;margin:0}
  .setting-hint{margin:0;padding:2px 6px 4px;font-size:var(--fs-small);line-height:1.35;color:var(--ui-muted);white-space:normal}
  .setting-row input[type="color"]{width:38px;padding:2px;cursor:pointer}
  /* Park the existing pane instead of display:none/unmount. Keep its real dimensions
     and scroll range; inert prevents pointer and keyboard interaction. */
  .panes>.parked{position:absolute;inset:0 auto auto 0;width:var(--park-width);height:var(--park-height);visibility:hidden;pointer-events:none;overflow:hidden}
  /* A modal sheet picker may be opened from the visible PDF navigation. */
  .panes>.parked :global(dialog[open]){visibility:visible;pointer-events:auto}
  .sync-pill{height:24px;padding:0 8px;font-size:var(--fs);color:var(--ui-success);background:var(--ui-success-soft);border-color:var(--ui-border-strong);font-weight:600}
  .sync-pill.syncing{color:var(--ui-warm);background:var(--ui-warm-soft);border-color:var(--ui-border-strong)}
  .sync-pill.error{color:var(--ui-danger);background:var(--ui-danger-soft);border-color:var(--ui-border-strong)}
  .sheet-switch{display:flex;align-items:center;gap:5px;padding:3px 7px;background:var(--ui-ribbon);border-bottom:1px solid var(--ui-border);min-width:0}.sheet-switch>button{flex:none}
  .preferences{max-height:90dvh;overflow:auto}.pref-lead{margin:4px 0 12px;color:var(--ui-muted)}.preference-hint{color:var(--ui-muted);font-size:var(--fs);margin:12px 0 0}
  .preferences .keyrow{flex-wrap:wrap;column-gap:12px}.binding-controls{display:flex;align-items:center;gap:6px;margin-left:auto}.preferences .cancel-recording{min-width:0;font-size:var(--fs-small);padding-inline:7px}
  .key-alert{margin:4px 0 8px;padding:6px 10px;border-radius:5px;background:var(--ui-danger-soft);border:1px solid var(--ui-border-strong);color:var(--ui-danger);font-size:var(--fs);font-weight:600}
  .page-key-note{display:flex;align-items:center;justify-content:space-between;gap:12px;border-top:1px solid var(--ui-border);margin-top:12px;padding:12px 0 4px;font-size:var(--fs)}.page-key-note button{flex:none;color:var(--ui-accent)}
</style>
