<script>
  import {onMount, tick} from 'svelte';
  import ExcelPane from './lib/ExcelPane.svelte';
  import PdfPane from './lib/PdfPane.svelte';
  import SheetTabs from './lib/SheetTabs.svelte';
  import SheetSidebar from './lib/excel/SheetSidebar.svelte';
  import OverlayPresets from './lib/OverlayPresets.svelte';
  import GoogleSheetsDialog from './lib/GoogleSheetsDialog.svelte';
  import DailyReportDialog from './lib/DailyReportDialog.svelte';
  import {DAILY_REPORT_STORAGE_KEY,LAST_CHECK_DATE_KEY,todayKey,formatDateVi,normalizeDailyReport,upsertDailyEntry,toggleDailyEntry,updateDailyEntry,removeDailyEntry,clearDailyDate,serializeDailyReportTxt,parseDailyReportTxt,mergeDailyReports} from './lib/daily-report.js';
  import {stripBookExt} from './lib/pdf/pdf-folder.js';
  import {choose,readExcel,saveExcel,saveExcelForce,closeFile,reopen,rememberDocument,restoreDocuments,selectPdfFolder,refreshPdfFolder,openPdfParentFolder,openPdfEntry,selectExcelFolder,refreshExcelFolder,openExcelParentFolder,openExcelEntry,readDailyReportLog,writeDailyReportLog,selectDailyReportLog,importDailyReportLog,gsheetOpen,gsheetReopen,gsheetClose,gsheetRememberTab,gsheetRememberActive,gsheetReadSheet,gsheetSave,gsheetPushSheets,gsheetSaveCopy} from './lib/files.js';
  import {findMatchingPdf,findMatchingSheet,stepPdfEntry} from './lib/pdf/pdf-folder.js';
  import {createGoogleSheetProvider} from './lib/services/google-sheet-provider.js';
  import {WorkbookClient} from './lib/workbook-client.js';
  import {suggestPushTabName} from './lib/sheet-push.js';
  import {loadRememberedDocuments} from './lib/restore-files.js';
  import {defaultOverlay,normalizeOverlay,overlayTarget,overlayRowTarget,assertOverlayEdit} from './lib/text-overlay.js';
  import PdfPinDialog from './lib/pdf/PdfPinDialog.svelte';
  import {loadAllPdfPins,saveAllPdfPins,getPdfPins,upsertPdfPin,removePdfPin,clearPdfPins,resolvePinSegment,applyPinFirstRow,updateSegmentFirstRow} from './lib/pdf/pdf-pins.js';
  import {chord,defaultKeys,defaultGridNav,validShortcut,isPdfPageAction,normalizeKeymap,normalizeGridNav,shortcutAction,stepValue,formatShortcut} from './lib/keys.js';
  import {normalizePaneMode,paneVisible,showPaneMode,hidePaneMode,paneColumn,paneSize} from './lib/pane-layout.js';
  import {shouldAlignRight} from './lib/ui/popover.js';
  import {createIntegrationHub} from './lib/services/connector-registry.js';
  import {registerWorkspaceTools} from './lib/services/register-workspace-tools.js';
  const integrationHub=createIntegrationHub();
  export function getIntegrationHub(){return integrationHub;}
  let excel, pdf, excelFile=null, pdfFile=null, pdfFolder=null, activePdfEntryId='', loadingPdfEntryId='', syncPdfWithSheet=false, pdfSwitchSerial=0, lastSyncedSheet='', excelFolder=null, activeExcelEntryId='', loadingExcelEntryId='', excelSwitchSerial=0, state={}, busy=false, status='Mở Excel và PDF để bắt đầu đối chiếu.';
  let split=50, swapped=false, steps={excel:80,pdf:160}, keymap={...defaultKeys}, gridNav={...defaultGridNav}, gsheetRealtime=true, editTools=true;
  let overlayOn=false, overlaySettings={...defaultOverlay}, overlaySnapshot=null, pageInfo={page:0,total:0}, lastFollowKey='', lastPinJumpSig='';
  let pdfPinsMap={}, pdfPinDialog, pdfPinsEnabled=true;
  let overlayEditTarget=null, overlayDraft='', overlayError='', overlaySaving=false;
  let paneMode='both', excelSlot, pdfSlot, sidebarOpen=false;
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
      if(kind==='pdf'&&!pdfFile&&pdfFolder)return;
      if(!(kind==='excel'?excelFile:pdfFile))await open(kind);
    }
  }
  function revealPane(kind){setPaneMode(showPaneMode(paneMode,kind));}
  $: savedPdfPins=(pdfPinsMap,pdfFile,getPdfPins(pdfPinsMap,pdfFile));
  $: activePdfPins=pdfPinsEnabled?savedPdfPins:[];
  $: currentPinSegment=activePdfPins.length&&pageInfo.page>0
    ?resolvePinSegment(activePdfPins,pageInfo.page,overlaySettings.firstRow)
    :null;
  $: effectiveOverlaySettings=activePdfPins.length&&pageInfo.page>0
    ?applyPinFirstRow(overlaySettings,activePdfPins,pageInfo.page)
    :overlaySettings;
  $: overlay=overlayTarget(overlaySnapshot,pageInfo,effectiveOverlaySettings);
  $: followTarget=overlayOn&&effectiveOverlaySettings.followRow&&!overlayEditTarget
    ?overlayRowTarget(overlaySnapshot,pageInfo,effectiveOverlaySettings)
    :null;
  $: followKey=followTarget
    ?`${excelFile?.id||''}|${followTarget.sheetId}|${pdfFile?.id||''}|${followTarget.row}|${followTarget.cols.join(',')}`
    :'';
  $: if(followKey!==lastFollowKey){
    lastFollowKey=followKey;
    if(followTarget&&excel)excel.followOverlayRow(followTarget);
  }
  $: {
    const pinSig=pdfFile&&currentPinSegment&&overlayOn
      ?`${pdfFile.id}|${currentPinSegment.firstRow}`
      :'';
    if(pinSig!==lastPinJumpSig){
      const prev=lastPinJumpSig;
      lastPinJumpSig=pinSig;
      if(pinSig&&prev&&prev.startsWith(pdfFile.id+'|')){
        tell(`📌 Trang ${pageInfo.page} (${currentPinSegment.exactPin?'đang ghim':'theo mốc ghim'}): Từ hàng nhảy → ${currentPinSegment.firstRow}`);
      }
    }
  }
  function persistPdfPins(nextMap){
    try{pdfPinsMap=saveAllPdfPins(localStorage,nextMap);return true;}
    catch{pdfPinsMap=nextMap;tell('Đã cập nhật mốc ghim nhưng chưa lưu được vào bộ nhớ máy.');return false;}
  }
  function openPdfPinDialog(){
    menu=false;viewMenu=false;settingsMenu=false;
    if(!pdfFile||busy||overlayEditTarget||state.editing)return;
    pdfPinDialog?.open(pageInfo.page||1);
  }
  function handleSavePdfPin(pin){
    if(!pdfFile)return;
    const nextMap=upsertPdfPin(pdfPinsMap,pdfFile,pin);
    persistPdfPins(nextMap);
    tell(`📌 Đã ghim trang ${pin.page}: trước → Từ hàng ${pin.beforeFirstRow}, ${pin.mode==='after'?'sau':'từ'} trang ${pin.page} → Từ hàng ${pin.afterFirstRow}.`);
  }
  function handleDeletePdfPin(pinId){
    if(!pdfFile)return;
    persistPdfPins(removePdfPin(pdfPinsMap,pdfFile,pinId));
    tell('Đã xóa mốc ghim trang PDF.');
  }
  function handleClearPdfPins(){
    if(!pdfFile)return;
    persistPdfPins(clearPdfPins(pdfPinsMap,pdfFile));
    tell('Đã xóa toàn bộ mốc ghim trang của file PDF này.');
  }
  function changeOverlay(patch){
    if(patch&&Object.keys(patch).length===1&&Object.hasOwn(patch,'firstRow')&&activePdfPins.length>0&&pdfFile){
      const next=normalizeOverlay({...effectiveOverlaySettings,firstRow:patch.firstRow}).firstRow;
      persistPdfPins(updateSegmentFirstRow(pdfPinsMap,pdfFile,pageInfo.page||1,next));
      return true;
    }
    overlaySettings=normalizeOverlay({...overlaySettings,...patch});
    return remember();
  }
  function stepOverlayFirstRow(delta){
    const base=effectiveOverlaySettings.firstRow;
    const next=normalizeOverlay({...effectiveOverlaySettings,firstRow:base+delta}).firstRow;
    if(next===base)return;
    changeOverlay({firstRow:next});
    tell('Từ hàng chữ nổi: '+next);
  }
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
  async function markOverlayCell(target,color=quickCellColor){
    if(!target||busy||overlaySaving)return;
    const editing=overlayEditTarget===target;
    overlaySaving=true;
    try{
      const updated=await excel.toggleCellFillAt(target,color);
      if(editing&&overlayEditTarget===target)overlayEditTarget={...target,model:updated.model};
      tell('Đã cập nhật màu ô '+target.address+'.');
    }catch(e){if(editing)overlayError=String(e?.message||e);else error(e);}
    finally{overlaySaving=false;}
  }
  async function saveOverlayEdit(){
    if(overlaySaving||!overlayEditTarget)return false;
    overlaySaving=true;overlayError='';const target=overlayEditTarget;
    try{await excel.editOverlayCell(target,overlayDraft);overlayEditTarget=null;tell('Đã sửa '+target.sheet+' · '+target.address+' ↔ trang '+target.page+(excelFile?.kind==='google'?(gsheetRealtime?' (tự động đồng bộ Google Sheets).':' (Ctrl+S để lưu Google Sheets).'):' (Ctrl+S để lưu Excel).'));return true;}
    catch(e){overlayError=String(e?.message||e);return false;}finally{overlaySaving=false;}
  }
  async function saveInlineAndFile(copy=false){if(await saveOverlayEdit())await run(()=>save(copy));}
  let enterDown=true;
  $: unsaved=!!state.dirty||!!overlayEditTarget;
  let container, prefs, leave, saveErrDialog, help, about, menu=false, viewMenu=false, settingsMenu=false, settingsMenuRight=false, dirtyChoice, saveErrInfo=null, recording='', draft={}, navDraft={}, keyIssue='', dragging=false, prefGroup='all', prefQuery='';
  const quickTabPalette=[['Đen','#000000'],['Đỏ','#FF0000'],['Cam','#FF9900'],['Vàng','#FFFF00'],['Xanh lá','#00B050'],['Xanh dương','#0070C0'],['Tím','#7030A0'],['Hồng','#FF66A6'],['Xám','#A6A6A6']];
  let quickTabColor='#000000', quickTabColorDraft='#000000';
  let quickCellColor='#FFFF00', quickCellColorDraft='#FFFF00';
  const labels={excelUp:'Cuộn Excel lên',excelDown:'Cuộn Excel xuống',pdfUp:'Cuộn PDF lên',pdfDown:'Cuộn PDF xuống',pdfPrev:'PDF: trang trước',pdfNext:'PDF: trang sau',pdfFirst:'PDF: trang đầu',pdfLast:'PDF: trang cuối',pdfRotate:'PDF: xoay 90°',pdfZoomIn:'PDF: phóng to',pdfZoomOut:'PDF: thu nhỏ',pdfInvert:'PDF: đảo màu âm bản',pdfMagnifier:'PDF: bật / tắt kính lúp',pdfFilePrev:'Thư mục PDF: file trước',pdfFileNext:'Thư mục PDF: file sau',pdfFileMark:'Thư mục PDF: đánh dấu tab đang xem',excelFilePrev:'Thư mục Excel: file trước',excelFileNext:'Thư mục Excel: file sau',excelFileMark:'Thư mục Excel: đánh dấu tab đang xem',sheetPrev:'Excel/Sheets: tab trước',sheetNext:'Excel/Sheets: tab sau',tabColorMark:'Excel/Sheets: tô / bỏ màu tab nhanh',tabColorClear:'Excel/Sheets: xóa màu tab',tabColorNoReport:'Excel/Sheets: tô / bỏ màu tab không ghi báo cáo',cellFillMark:'Excel/Chữ nổi: tô / bỏ màu ô nhanh',cellFillClear:'Excel/Chữ nổi: xóa màu ô',dailyReportOpen:'Báo cáo: mở danh sách theo ngày',dailyCheckRaSoat:'Báo cáo: check Rà soát file đang xem',dailyCheckDay:'Báo cáo: check Đẩy file đang xem',focusExcel:'Focus: chỉ màn Excel / 2 màn',focusPdf:'Focus: chỉ màn PDF / 2 màn',focusToggle:'Focus: màn đang đứng / 2 màn',toggleDarkMode:'Giao diện: bật / tắt Dark mode',overlayRowDec:'Từ hàng: giảm 1',overlayRowInc:'Từ hàng: tăng 1',overlayPinPage:'Chữ nổi: ghim trang PDF bị trùng'};
  Object.assign(labels,{overlaySelectNext:'Chữ nổi: chọn ô tiếp theo',overlaySelectPrev:'Chữ nổi: chọn ô trước'});
  const navLabels={cellUp:'Ô lên',cellDown:'Ô xuống',cellLeft:'Ô trái',cellRight:'Ô phải'};
  const prefGroups=[
    {id:'all',label:'Tất cả'},
    {id:'pdf',label:'PDF & Trang'},
    {id:'overlay',label:'Chữ nổi & Tô ô'},
    {id:'excel',label:'Bảng tính & Tab'},
    {id:'report',label:'Báo cáo & Khung'}
  ];
  function shortcutGroupFor(id){
    if(id.startsWith('pdf')||id==='overlayPinPage')return 'pdf';
    if(id.startsWith('overlay')||id.startsWith('cellFill'))return 'overlay';
    if(id.startsWith('excel')||id.startsWith('sheet')||id.startsWith('tabColor'))return 'excel';
    return 'report';
  }
  function foldText(s){
    return String(s||'').toLocaleLowerCase('vi').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d');
  }
  $: visibleLabelEntries=Object.entries(labels).filter(([id,label])=>{
    if(prefGroup!=='all'&&shortcutGroupFor(id)!==prefGroup)return false;
    const q=foldText(prefQuery.trim());
    if(!q)return true;
    return foldText(label).includes(q)||foldText(readable(draft[id])).includes(q);
  });
  $: visibleNavEntries=Object.entries(navLabels).filter(([id,label])=>{
    if(prefGroup!=='all'&&prefGroup!=='excel')return false;
    const q=foldText(prefQuery.trim());
    if(!q)return true;
    return foldText(label).includes(q)||foldText(readable(navDraft[id])).includes(q)||foldText('dieu huong o wasd').includes(q);
  });
  const apple=/Mac|iPhone|iPad/.test(navigator.platform||'');
  const mod=apple?'⌘':'Ctrl';
  const readable=s=>formatShortcut(s,apple);
  let windowApi, closeListener, resizeListener, closing=false, alive=true, nativeFullscreen=false, chromeHidden=false, darkMode=false;
  function setTheme(next){
    darkMode=Boolean(next);
    if(typeof document!=='undefined')document.documentElement.dataset.theme=darkMode?'dark':'light';
    try{localStorage.setItem('doi-chieu.theme.v1',darkMode?'dark':'light');}catch{}
  }
  function toggleDarkMode(){
    setTheme(!darkMode);
    tell(darkMode?'Đã bật giao diện tối (Dark mode).':'Đã chuyển về giao diện sáng.');
  }
  let marksDialog, marks=[];
  let positionPresets, gsheetsDialog, dailyReportDialog, newDayDialog;
  let dailyReport={}, dailyLogPath='', dailyLogWriteQueue=Promise.resolve(), newDayFromDate='';
  function syncDailyLogFile(next){
    const text=serializeDailyReportTxt(next);
    dailyLogWriteQueue=dailyLogWriteQueue
      .then(()=>writeDailyReportLog(text))
      .then(path=>{if(path)dailyLogPath=path;})
      .catch(e=>{tell('Chưa ghi được file log .txt: '+String(e?.message||e));});
    return dailyLogWriteQueue;
  }
  function persistDailyReport(next,writeDisk=true){
    dailyReport=next;
    try{localStorage.setItem(DAILY_REPORT_STORAGE_KEY,JSON.stringify(next));}catch{}
    try{localStorage.setItem(LAST_CHECK_DATE_KEY,todayKey());}catch{}
    if(writeDisk)syncDailyLogFile(next);
  }
  function hasSavedTabMarks(){
    try{
      const p=JSON.parse(localStorage.getItem('doi-chieu.pdfMarks.v1')||'{}');
      const e=JSON.parse(localStorage.getItem('doi-chieu.excelMarks.v1')||'{}');
      return Object.values(p).some(m=>m&&Object.keys(m).length>0)||Object.values(e).some(m=>m&&Object.keys(m).length>0);
    }catch{return false;}
  }
  function resetAllTabMarks(){
    excel?.clearAllExcelMarks?.();
    pdf?.clearAllPdfMarks?.();
    try{
      localStorage.removeItem('doi-chieu.pdfMarks.v1');
      localStorage.removeItem('doi-chieu.excelMarks.v1');
    }catch{}
    if(newDayDialog?.open)newDayDialog.close();
    tell('Đã reset các dấu check tab để bắt đầu ngày mới (lịch sử log .txt vẫn được giữ nguyên).');
  }
  async function initDailyLogFromDisk(){
    try{
      const today=todayKey();
      let prevDate='';
      try{prevDate=localStorage.getItem(LAST_CHECK_DATE_KEY)||'';}catch{}
      const data=await readDailyReportLog();
      if(data){
        dailyLogPath=data.path||'';
        const diskReport=parseDailyReportTxt(data.text||'');
        const merged=mergeDailyReports(dailyReport,diskReport);
        const diskSerialized=serializeDailyReportTxt(diskReport);
        const mergedSerialized=serializeDailyReportTxt(merged);
        persistDailyReport(merged,mergedSerialized!==diskSerialized);
      }
      try{localStorage.setItem(LAST_CHECK_DATE_KEY,today);}catch{}
      if(prevDate&&prevDate!==today&&hasSavedTabMarks()&&newDayDialog&&!newDayDialog.open){
        newDayFromDate=prevDate;
        newDayDialog.showModal();
      }
    }catch{}
  }
  async function chooseDailyLogFile(createNew){
    try{
      const data=await selectDailyReportLog(createNew);
      if(!data)return;
      dailyLogPath=data.path||'';
      const diskReport=parseDailyReportTxt(data.text||'');
      const merged=mergeDailyReports(dailyReport,diskReport);
      persistDailyReport(merged,true);
      tell('Đã chọn file log .txt: '+dailyLogPath);
    }catch(e){error(e);}
  }
  async function importDailyLogFile(){
    try{
      const data=await importDailyReportLog();
      if(!data)return;
      const incoming=parseDailyReportTxt(data.text||'');
      const count=Object.values(incoming).reduce((sum,arr)=>sum+arr.length,0);
      if(!count){tell('File .txt được chọn chưa có dòng báo cáo hợp lệ.');return;}
      const merged=mergeDailyReports(dailyReport,incoming);
      persistDailyReport(merged,true);
      tell(`Đã nhập ${count} mục từ file .txt và lưu vào log hiện tại.`);
    }catch(e){error(e);}
  }
  function activeReportItem(kind){
    if(kind==='excel'){
      if(excelFile?.kind==='google'){
        const tabName=state.sheet||excelFile.name;
        return {code:tabName,fileName:tabName,folder:excelFile.name||'',sourceKind:'google'};
      }
      const entry=excelFolder?.entries?.find(e=>e.id===activeExcelEntryId);
      if(entry)return {code:stripBookExt(entry.name),fileName:entry.name,folder:excelFolder.name||'',sourceKind:'excel'};
      if(excelFile)return {code:stripBookExt(excelFile.name),fileName:excelFile.name,folder:excelFolder?.name||'',sourceKind:'excel'};
      return null;
    }
    const entry=pdfFolder?.entries?.find(e=>e.id===activePdfEntryId);
    if(entry)return {code:stripBookExt(entry.name),fileName:entry.name,folder:pdfFolder.name||'',sourceKind:'pdf'};
    if(pdfFile)return {code:stripBookExt(pdfFile.name),fileName:pdfFile.name,folder:pdfFolder?.name||'',sourceKind:'pdf'};
    return null;
  }
  $: activeExcelReportItem=(excelFile,excelFolder,activeExcelEntryId,state.sheet,activeReportItem('excel'));
  $: activePdfReportItem=(pdfFile,pdfFolder,activePdfEntryId,activeReportItem('pdf'));
  $: todayReportCount=(dailyReport[todayKey()]||[]).length;
  function checkCurrentFile(category){
    const target=category==='day'?(activePdfReportItem||activeExcelReportItem):(activeExcelReportItem||activePdfReportItem);
    if(!target){tell('Chưa mở file nào để đánh check.');return;}
    const dateKey=todayKey();
    const vbCount=target.sourceKind!=='pdf'?(excel?.countActiveSheetRecords?.(5)??null):null;
    const res=toggleDailyEntry(dailyReport,dateKey,{...target,category,vbCount});
    persistDailyReport(res.report);
    if(res.checked){
      if(category==='day'){pdf?.ensureActivePdfMarked?.('info');}
      else{excel?.ensureActiveExcelMarked?.('done');}
    }
    const label=category==='day'?'Đẩy':'Rà soát';
    tell(res.checked
      ?`Đã check ${label} “${target.code}”${vbCount?` (${vbCount} VB)`:''} cho ngày ${formatDateVi(dateKey)}.`
      :`Đã bỏ check ${label} “${target.code}” khỏi ngày ${formatDateVi(dateKey)}.`);
  }
  function handleTabMarkChange(category,info){
    if(!info?.name)return;
    const dateKey=todayKey();
    const folder=info.folder||'';
    if(info.marked){
      const isCurrentExcel=category==='ra_soat'&&excelFile&&excelFile.kind!=='google'&&info.fileName===excelFile.name;
      const vbCount=isCurrentExcel?(excel?.countActiveSheetRecords?.(5)??null):null;
      const res=upsertDailyEntry(dailyReport,dateKey,{
        code:info.name,
        fileName:info.fileName||info.name,
        folder,
        category,
        sourceKind:category==='day'?'pdf':'excel',
        vbCount
      });
      persistDailyReport(res.report);
    }else{
      const list=dailyReport[dateKey]||[];
      const existing=list.find(e=>e.category===category&&e.folder.toLowerCase()===folder.toLowerCase()&&e.code.toLowerCase()===info.name.toLowerCase());
      if(existing)persistDailyReport(removeDailyEntry(dailyReport,dateKey,existing.id));
    }
  }
  function handleSheetTabMark(info){
    if(!info?.name)return;
    const dateKey=todayKey();
    const folder=excelFile?.name||excelFolder?.name||'';
    if(info.marked){
      const res=upsertDailyEntry(dailyReport,dateKey,{
        code:info.name,
        fileName:info.name,
        folder,
        category:'ra_soat',
        sourceKind:excelFile?.kind==='google'?'google':'excel',
        vbCount:info.vbCount
      });
      persistDailyReport(res.report);
      tell(`Đã ghi nhận rà soát tab “${info.name}” (${info.vbCount} VB từ hàng 5) vào báo cáo ngày ${formatDateVi(dateKey)}.`);
    }else{
      const list=dailyReport[dateKey]||[];
      const existing=list.find(e=>e.category==='ra_soat'&&e.folder.toLowerCase()===folder.toLowerCase()&&e.code.toLowerCase()===info.name.toLowerCase());
      if(existing)persistDailyReport(removeDailyEntry(dailyReport,dateKey,existing.id));
    }
  }
  async function scanMarkedSheetsForReport(dateKey=todayKey()){
    const items=await excel?.collectMarkedSheets?.(5);
    if(!items?.length){
      tell('Chưa có tab sheet nào được tô màu đánh dấu trong bảng đang mở.');
      return;
    }
    const folder=excelFile?.name||excelFolder?.name||'';
    const sourceKind=excelFile?.kind==='google'?'google':'excel';
    let next=dailyReport;
    let totalVb=0;
    for(const item of items){
      totalVb+=item.vbCount||0;
      next=upsertDailyEntry(next,dateKey,{
        code:item.name,
        fileName:item.name,
        folder,
        category:'ra_soat',
        sourceKind,
        vbCount:item.vbCount
      }).report;
    }
    persistDailyReport(next);
    tell(`Đã quét ${items.length} tab sheet có đánh dấu (${totalVb} VB từ hàng 5) vào ngày ${formatDateVi(dateKey)}.`);
  }
  function openDailyReport(){
    menu=false;viewMenu=false;settingsMenu=false;
    if(busy||overlayEditTarget)return;
    dailyReportDialog?.open(todayKey());
  }
  function showGoogleSheets(mode='open'){
    menu=false;viewMenu=false;settingsMenu=false;
    if(busy||overlayEditTarget||state.editing)return;
    gsheetsDialog?.showDialog(mode);
  }
  $: activeGoogleGid=excelFile?.kind==='google'?(state.sheetId?.startsWith?.('gid:')?Number(state.sheetId.slice(4)):excel?.getActiveGid?.()??excelFile.activeGid??null):null;
  $: currentGoogleUrl=excelFile?.kind==='google'
    ?('https://docs.google.com/spreadsheets/d/'+excelFile.spreadsheetId+'/edit'+(Number.isInteger(activeGoogleGid)?'#gid='+activeGoogleGid:''))
    :'';
  function showPositionPresets(){
    menu=false;
    if(busy||overlayEditTarget||state.editing)return;
    positionPresets.open(overlaySettings);
  }
  const tell=message=>{status=String(message)};
  function error(e){tell(e?.message||e)}
  function remember(){try{localStorage.setItem('doi-chieu.view.v5',JSON.stringify({steps,keymap,split,swapped,editTools,enterDown,overlaySettings,paneMode}));return true;}catch{return false;}}
  function rememberPdfSync(){try{localStorage.setItem('doi-chieu.pdfSync.v1',syncPdfWithSheet?'1':'0');}catch{}}
  function rememberGridNav(){try{localStorage.setItem('doi-chieu.gridNav.v1',JSON.stringify(gridNav));}catch{}}
  function rememberQuickTabColor(){try{localStorage.setItem('doi-chieu.quickTabColor.v1',quickTabColor);}catch{}}
  function rememberQuickCellColor(){try{localStorage.setItem('doi-chieu.quickCellColor.v1',quickCellColor);}catch{}}
  function adjust(kind,input){const n=stepValue(input.value,steps[kind]);steps={...steps,[kind]:n};input.value=n;remember()}
  function dialogOpen(){return !!document.querySelector('dialog[open]')}
  function show(d){menu=false;viewMenu=false;settingsMenu=false;if(!d.open)d.showModal()}
  function showKeys(){draft={...keymap};navDraft={...gridNav};quickTabColorDraft=quickTabColor;quickCellColorDraft=quickCellColor;prefGroup='all';prefQuery='';recording='';keyIssue='';show(prefs)}
  function acceptKeys(){keymap={...draft};gridNav={...navDraft};quickTabColor=quickTabColorDraft||'#000000';quickCellColor=quickCellColorDraft||'#FFFF00';remember();rememberGridNav();rememberQuickTabColor();rememberQuickCellColor();prefs.close();excel?.focusGrid()}
  function focusPane(kind){
    if(busy||overlayEditTarget)return;
    if(paneMode===kind){setPaneMode('both');tell('Đã hiện lại cả 2 màn.');return;}
    if(state.editing){tell('Nhận hoặc hủy ô Excel đang sửa trước khi chuyển màn.');return;}
    setPaneMode(kind);
    tell(kind==='excel'?'Đang focus màn Excel (bấm lại để hiện 2 màn).':'Đang focus màn PDF (bấm lại để hiện 2 màn).');
  }
  function toggleActivePaneFocus(){
    if(paneMode!=='both'){focusPane(paneMode);return;}
    const inPdf=!!document.activeElement?.closest?.('.pdf-slot');
    focusPane(inPdf?'pdf':'excel');
  }
  function useWasdNavKeys(){
    recording='';
    const usedByOther=Object.values(draft).some(key=>['W','S','A','D'].includes(key));
    if(usedByOther){
      keyIssue='Một trong các phím W, S, A, D đang dùng cho lệnh khác. Hãy đổi lệnh đó trước.';return;
    }
    navDraft={...defaultGridNav};keyIssue='';
  }
  function clearNavKeys(){recording='';navDraft={cellUp:'',cellDown:'',cellLeft:'',cellRight:''};keyIssue='';}
  function useSinglePageKeys(){
    recording='';
    if([...Object.entries(draft),...Object.entries(navDraft)].some(([id,key])=>!['pdfPrev','pdfNext'].includes(id)&&['F7','F8'].includes(key))){
      keyIssue='F7 hoặc F8 đang dùng cho lệnh khác. Chọn phím khác hoặc đổi lệnh đang dùng trước.';return;
    }
    draft={...draft,pdfPrev:'F7',pdfNext:'F8'};keyIssue='';
  }
  function chooseLeave(action){if(!unsaved&&!excel?.hasPendingChanges?.())return Promise.resolve('discard');
    return new Promise(resolve=>{dirtyChoice={action,resolve};show(leave)})}
  function decide(value){leave.close();const saved=dirtyChoice;dirtyChoice=null;saved?.resolve(value)}
  async function save(copy=false,forceOverwrite=false){
    if(!excelFile)return false;
    if(excelFile.kind==='google'){
      if(!copy){
        const res=await excel.saveRemote();
        integrationHub.bridge.emit('workspace:saved',{name:excelFile.name,copy:false,remote:true});
        tell('Đã lưu lên Google Sheets “'+excelFile.name+'”'+(res?.appliedRequests?' ('+res.appliedRequests+' cập nhật).':'.'));
        return true;
      }
      const gbytes=await excel.exportBytes();
      try{
        const gres=await gsheetSaveCopy(excelFile.name,gbytes);
        if(!gres){tell('Đã hủy lưu bản sao.');return false;}
        integrationHub.bridge.emit('workspace:saved',{name:gres.name,copy:true});
        tell('Đã lưu bản sao Excel '+gres.name);
        return true;
      }finally{excel.finishExport?.()}
    }
    const bytes=await excel.exportBytes();
    try {
      const result=forceOverwrite?await saveExcelForce(excelFile,bytes):await saveExcel(excelFile,bytes,copy);
      if(!result){tell('Đã hủy lưu.');return false}
      if(!copy)await excel.markSaved();
      integrationHub.bridge.emit('workspace:saved',{name:result.name,copy});
      tell((copy?'Đã lưu bản sao ':'Đã lưu file gốc ')+result.name+(result.backup?' · Đã tạo bản sao lưu.':''));
      return true;
    }catch(e){
      const msg=String(e?.message||e);
      if(!copy&&!forceOverwrite){
        saveErrInfo={message:msg,external:msg.includes('thay đổi bên ngoài')};
        show(saveErrDialog);
      }
      throw e;
    }finally{excel.finishExport?.()}
  }
  async function resolveSaveErr(action){
    saveErrDialog?.close();
    saveErrInfo=null;
    if(action==='overwrite')await run(()=>save(false,true));
    else if(action==='copy')await run(()=>save(true,false));
    else if(action==='reload'){
      const old=excelFile;
      if(!old)return;
      await run(async()=>{
        const file=await reopen(old);
        await loadFile('excel',file);
        await closeFile(old).catch(()=>{});
        await rememberDocument(file).catch(()=>{});
      });
    }
  }
  async function guard(action){
    const answer=await chooseLeave(action);
    if(answer==='cancel')return false;
    if(answer==='save')return save(false);
    return true;
  }
  async function run(fn){
    menu=false;viewMenu=false;settingsMenu=false;if(busy||overlayEditTarget)return;
    busy=true;try{await fn()}catch(e){error(e)}finally{busy=false}
  }
  async function loadFile(kind,file,options={}){
    if(kind==='google'){
      const meta=file?.sessionId&&Array.isArray(file.sheets)
        ?file
        :await gsheetOpen(file.url||file.spreadsheetId,file.gid??null);
      try{
        if(options.signal?.aborted)throw Error('Đã hủy khôi phục Google Sheets.');
        await excel.loadProvider(createGoogleSheetProvider(),meta.title,meta,options);
      }catch(e){
        await closeFile({kind:'google',sessionId:meta.sessionId}).catch(()=>{});
        throw e;
      }
      excelFile={
        kind:'google',
        id:meta.sessionId,
        sessionId:meta.sessionId,
        spreadsheetId:meta.spreadsheetId,
        name:meta.title,
        url:meta.url,
        activeGid:meta.activeGid
      };
      tell('Đã mở Google Sheets “'+meta.title+'” ('+meta.sheets.filter(s=>s.visible!==false).length+' tab).');
      integrationHub.bridge.emit('excel:loaded',{name:meta.title,kind:'google',spreadsheetId:meta.spreadsheetId});
      return;
    }
    if(kind==='excel'){
      const bytes=await readExcel(file.id);
      await excel.load(bytes,file.name,file.documentKey||'');
      excelFile=file;tell('Đã mở '+file.name);
      integrationHub.bridge.emit('excel:loaded',{name:file.name});
    }else{await pdf.load(file);pdfFile=file;integrationHub.bridge.emit('pdf:loaded',{name:file.name});}
  }
  async function openGoogleFromDialog(urlOrId,options={}){
    let focusExcel=false;
    if(!(await guard('đổi sang Google Sheets')))return false;
    if(options.signal?.aborted)throw Error('Đã hủy mở Google Sheets.');
    const old=excelFile;
    options.onProgress?.('Đang kết nối và tải danh sách tab…');
    const meta=await gsheetOpen(urlOrId,null,false);
    try{
      if(options.signal?.aborted)throw Error('Đã hủy mở Google Sheets.');
      options.onProgress?.('Đang tải nội dung tab; bảng lớn có thể mất thêm thời gian…');
      await loadFile('google',meta,options);
      focusExcel=true;
    }catch(e){
      await closeFile({kind:'google',sessionId:meta.sessionId}).catch(()=>{});
      throw e;
    }
    revealPane('excel');
    activeExcelEntryId='';
    marks=[];
    try{await gsheetRememberActive(meta.sessionId,meta.activeGid??null);}
    catch(e){restoreNotice='Đã mở bảng nhưng chưa lưu được bảng gần đây: '+String(e?.message||e);}
    if(old&&old.id!==meta.sessionId)await closeFile(old).catch(()=>{});
    if(focusExcel){await tick();excel.focusGrid();}
  }
  async function pushChunkedToGoogle(targetUrlOrId,sheets,overwrite,catalogFormat,onProgress,totalLabelCount=sheets.length,pushedSoFar=0){
    const CHUNK_SIZE=15;
    let firstRes=null;
    const allTabs=[];
    for(let i=0;i<sheets.length;i+=CHUNK_SIZE){
      const chunk=sheets.slice(i,i+CHUNK_SIZE);
      onProgress?.({phase:'push',current:Math.min(pushedSoFar+i+chunk.length,totalLabelCount),total:totalLabelCount,name:chunk.map(s=>s.name).join(', ')});
      const res=await gsheetPushSheets(targetUrlOrId,chunk,overwrite,catalogFormat);
      if(!firstRes)firstRes=res;
      allTabs.push(...(res?.pushedTabs||[]));
    }
    return firstRes?{...firstRes,pushedTabs:allTabs}:null;
  }
  async function pushToGoogleFromDialog({targetUrlOrId,scope,tabName,selectedIds=[],folderEntryIds=[],overwrite,catalogFormat,onProgress}){
    if(scope==='folder'){
      const pickedIds=new Set(folderEntryIds||[]);
      const entries=(excelFolder?.entries||[]).filter(e=>pickedIds.has(e.id));
      if(!entries.length)throw Error('Hãy chọn ít nhất 1 file Excel trong thư mục để đẩy.');
      let firstRes=null;
      const allTabs=[];
      const client=new WorkbookClient();
      try{
        for(let i=0;i<entries.length;i++){
          const entry=entries[i];
          onProgress?.({phase:'read',current:i+1,total:entries.length,name:entry.name});
          let doc=null;
          try{
            doc=await openExcelEntry(entry.id);
            const bytes=await readExcel(doc.id);
            const wbInfo=await client.open(bytes);
            const visibleSheets=(wbInfo?.sheets||[]).filter(s=>s.visible!==false);
            const payloads=[];
            for(const s of visibleSheets){
              const sh=await client.sheet(s.id);
              payloads.push({
                name:suggestPushTabName(entry.name,sh.name,visibleSheets.length),
                color:sh.color||s.color||'',
                maxRow:Math.max(1,sh.maxRow||1),
                maxCol:Math.max(1,sh.maxCol||1),
                cells:sh.cells||{},
                widths:sh.widths||{},
                heights:sh.heights||{},
                merges:sh.merges||[]
              });
            }
            if(!payloads.length)continue;
            const res=await pushChunkedToGoogle(targetUrlOrId,payloads,overwrite,catalogFormat,(p)=>{
              onProgress?.({phase:'push',current:i+1,total:entries.length,name:`${entry.name} (${p.name})`});
            },entries.length,i);
            if(!firstRes)firstRes=res;
            allTabs.push(...(res?.pushedTabs||[]));
          }finally{
            if(doc)await closeFile(doc).catch(()=>{});
          }
        }
      }finally{
        client.close();
      }
      if(!firstRes)throw Error('Không đọc được sheet nào từ các file đã chọn.');
      const finalRes={...firstRes,pushedTabs:allTabs};
      tell('Đã đẩy '+finalRes.pushedTabs.length+' tab từ '+entries.length+' file Excel lên Google Sheets “'+finalRes.spreadsheetTitle+'”.');
      return finalRes;
    }
    const sheets=await excel.exportSheetsForPush(scope,tabName,selectedIds);
    const res=await pushChunkedToGoogle(targetUrlOrId,sheets,overwrite,catalogFormat,onProgress);
    tell('Đã đẩy '+res.pushedTabs.length+' tab lên Google Sheets “'+res.spreadsheetTitle+'”.');
    return res;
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
    if(!entry||overlayEditTarget)return;
    if(entry.id===activePdfEntryId&&pdfFile&&!loadingPdfEntryId)return;
    const token=++pdfSwitchSerial;
    const prevEntryId=activePdfEntryId;
    activePdfEntryId=entry.id;
    loadingPdfEntryId=entry.id;
    let file=null;
    try{
      file=await openPdfEntry(entry.id);
      if(token!==pdfSwitchSerial){
        await closeFile(file).catch(()=>{});
        return;
      }
      const old=pdfFile;
      await loadFile('pdf',file);
      if(token!==pdfSwitchSerial){
        await closeFile(file).catch(()=>{});
        return;
      }
      revealPane('pdf');
      marks=[];
      if(syncPdfWithSheet&&excelFile&&state.sheets?.length){
        const matchedSheet=findMatchingSheet(entry.name,state.sheets);
        if(matchedSheet&&matchedSheet.id!==state.sheetId){
          lastSyncedSheet=matchedSheet.name;
          excel?.selectSheet(matchedSheet.id);
        }
      }
      if(old&&old.id!==file.id)closeFile(old).catch(()=>{});
      rememberDocument(file).catch(e=>{
        restoreNotice='Đã mở tệp nhưng chưa nhớ được cho lần sau: '+String(e?.message||e);
      });
    }catch(e){
      if(file&&pdfFile?.id!==file.id)closeFile(file).catch(()=>{});
      if(token===pdfSwitchSerial){
        activePdfEntryId=prevEntryId;
        if(!String(e?.message||e).includes('Lượt mở PDF đã thay đổi'))error(e);
      }
    }finally{
      if(token===pdfSwitchSerial)loadingPdfEntryId='';
    }
  }
  function stepPdfFolder(delta){
    if(!pdfFolder?.entries?.length||busy||overlayEditTarget)return;
    const target=stepPdfEntry(pdfFolder.entries,activePdfEntryId,delta);
    if(target)selectPdfFolderEntry(target);
  }
  async function openQuickPdfFinder(){
    if(busy||overlayEditTarget)return;
    if(!pdfFolder?.entries?.length&&pdfFile?.id){
      const folder=await openPdfParentFolder(pdfFile.id).catch(()=>null);
      if(folder)applyPdfFolder(folder);
    }
    if(pdfFolder?.entries?.length){
      revealPane('pdf');
      await tick();
      pdf?.findPdfFile();
    }else{
      await openPdfFolder();
    }
  }
  function applyExcelFolder(folder){
    if(!folder){excelFolder=null;activeExcelEntryId='';return;}
    excelFolder={name:folder.name,entries:folder.entries||[]};
    activeExcelEntryId=folder.activeEntryId||'';
  }
  async function openExcelFolder(){
    await run(async()=>{
      const folder=await selectExcelFolder(excelFile?.kind!=='google'?excelFile?.id||null:null);
      if(!folder)return;
      applyExcelFolder(folder);
      revealPane('excel');
      tell(folder.entries.length
        ?'Đã mở thư mục Excel “'+folder.name+'” ('+folder.entries.length+' file) — chọn tab ở thanh dưới để tải.'
        :'Thư mục “'+folder.name+'” không có file Excel nào.');
    });
  }
  async function refreshExcelFolderList(){
    if(!excelFolder)return;
    await run(async()=>{
      const folder=await refreshExcelFolder(excelFile?.kind!=='google'?excelFile?.id||null:null);
      if(!folder)return;
      applyExcelFolder(folder);
      tell('Đã làm mới thư mục “'+folder.name+'” · '+folder.entries.length+' file Excel.');
    });
  }
  async function selectExcelFolderEntry(entry){
    if(!entry||overlayEditTarget||busy)return;
    if(entry.id===activeExcelEntryId&&excelFile&&excelFile.kind!=='google'&&!loadingExcelEntryId)return;
    if(!(await guard('đổi Excel')))return;
    const token=++excelSwitchSerial;
    const prevEntryId=activeExcelEntryId;
    activeExcelEntryId=entry.id;
    loadingExcelEntryId=entry.id;
    let file=null;
    let focusExcel=false;
    try{
      file=await openExcelEntry(entry.id);
      if(token!==excelSwitchSerial){
        await closeFile(file).catch(()=>{});
        return;
      }
      const old=excelFile;
      await loadFile('excel',file);
      if(token!==excelSwitchSerial){
        await closeFile(file).catch(()=>{});
        return;
      }
      revealPane('excel');
      marks=[];
      focusExcel=true;
      if(old&&old.id!==file.id)closeFile(old).catch(()=>{});
      rememberDocument(file).catch(e=>{
        restoreNotice='Đã mở tệp nhưng chưa nhớ được cho lần sau: '+String(e?.message||e);
      });
    }catch(e){
      if(file&&excelFile?.id!==file.id)closeFile(file).catch(()=>{});
      if(token===excelSwitchSerial){
        activeExcelEntryId=prevEntryId;
        error(e);
      }
    }finally{
      if(token===excelSwitchSerial)loadingExcelEntryId='';
    }
    if(focusExcel){await tick();excel?.focusGrid();}
  }
  function stepExcelFolder(delta){
    if(!excelFolder?.entries?.length||busy||overlayEditTarget)return;
    const target=stepPdfEntry(excelFolder.entries,activeExcelEntryId,delta);
    if(target)selectExcelFolderEntry(target);
  }
  async function openQuickExcelFinder(){
    if(busy||overlayEditTarget)return;
    if(!excelFolder?.entries?.length&&excelFile?.kind!=='google'&&excelFile?.id){
      const folder=await openExcelParentFolder(excelFile.id).catch(()=>null);
      if(folder)applyExcelFolder(folder);
    }
    if(excelFolder?.entries?.length){
      revealPane('excel');
      await tick();
      excel?.findExcelFile();
    }else{
      await openExcelFolder();
    }
  }
  function toggleSyncPdfWithSheet(){
    syncPdfWithSheet=!syncPdfWithSheet;
    rememberPdfSync();
    if(syncPdfWithSheet&&state.sheet&&pdfFolder?.entries?.length){
      lastSyncedSheet=state.sheet;
      const matched=findMatchingPdf(state.sheet,pdfFolder.entries);
      if(matched&&matched.id!==activePdfEntryId)selectPdfFolderEntry(matched);
      else tell(matched?'Đã bật đồng bộ PDF theo sheet.':'Đã bật đồng bộ PDF theo sheet (chưa có PDF trùng tên “'+state.sheet+'”).');
    }else{
      tell(syncPdfWithSheet?'Đã bật tự động chuyển PDF theo tên sheet.':'Đã tắt tự động chuyển PDF theo tên sheet.');
    }
  }
  $: if(syncPdfWithSheet&&state.sheet&&state.sheet!==lastSyncedSheet&&pdfFolder?.entries?.length&&!busy&&!overlayEditTarget){
    lastSyncedSheet=state.sheet;
    const matched=findMatchingPdf(state.sheet,pdfFolder.entries);
    if(matched&&matched.id!==activePdfEntryId)selectPdfFolderEntry(matched);
  }
  $: if(!syncPdfWithSheet&&state.sheet)lastSyncedSheet=state.sheet;
  function toggleSidebar(next){
    sidebarOpen=typeof next==='boolean'?next:!sidebarOpen;
    try{localStorage.setItem('doi-chieu.sidebarOpen.v1',sidebarOpen?'1':'0');}catch{}
  }
  async function restoreLastFiles(){
    await run(async()=>{
      try{
        const result=await loadRememberedDocuments({restore:restoreDocuments,load:loadFile,close:closeFile,onPdfFolder:applyPdfFolder,onExcelFolder:applyExcelFolder});
        if(!pdfFolder&&pdfFile?.id){
          const sibling=await openPdfParentFolder(pdfFile.id).catch(()=>null);
          if(sibling)applyPdfFolder(sibling);
        }
        if(!excelFolder&&excelFile?.kind!=='google'&&excelFile?.id){
          const sibling=await openExcelParentFolder(excelFile.id).catch(()=>null);
          if(sibling)applyExcelFolder(sibling);
        }
        // Keep the saved pane layout, unless its only visible file could not open.
        if(result.loaded.length&&!result.loaded.some(kind=>paneVisible(paneMode,kind)))revealPane(result.loaded[0]);
        restoreNotice=result.warnings.length?result.warnings.join(' ')+' Hãy chọn lại tệp bằng nút Mở/Đổi Excel hoặc PDF.':'';
        if(result.loaded.length)tell('Đã mở lại tệp lần trước: '+result.loaded.map(kind=>kind==='pdf'?pdfFile.name:excelFile.name).join(' · '));
        else if(pdfFolder?.entries?.length&&!restoreNotice)tell('Đã nhớ thư mục PDF “'+pdfFolder.name+'” ('+pdfFolder.entries.length+' file) — chọn tab ở thanh dưới để tải.');
        else if(restoreNotice)tell('Không mở lại được tệp lần trước. Hãy chọn tệp để tiếp tục.');
      }catch(e){
        restoreNotice='Không khôi phục được tệp lần trước: '+String(e?.message||e)+'. Bạn vẫn có thể chọn tệp để mở.';
        tell(restoreNotice);
      }
    });
  }
  async function open(kind,reload=false) {
    if(reload&&kind==='excel'&&excelFile?.kind==='google'){
      let focusGrid=false;
      await run(async()=>{
        if(!(await guard('tải lại Google Sheets')))return;
        const old=excelFile;
        const gid=excel.getActiveGid();
        const meta=await gsheetReopen(old.sessionId,gid);
        await loadFile('google',meta);
        focusGrid=true;
        marks=[];
        if(old.sessionId!==meta.sessionId)await closeFile(old).catch(()=>{});
      });
      if(focusGrid){await tick();excel.focusGrid();}
      return;
    }
    let focusExcel=false;
    await run(async()=>{
      const old=kind==='excel'?excelFile:pdfFile;
      if(reload&&!old)return;
      if(kind==='excel'&&!(await guard(reload?'tải lại Excel':'đổi Excel')))return;
      const file=reload?await reopen(old):await choose(kind);
      if(!file)return;
      try{
        await loadFile(kind,file);focusExcel=kind==='excel';
      }catch(e){await closeFile(file).catch(()=>{});throw e}
      if(kind==='pdf'&&!reload){
        let updated=null;
        if(pdfFolder){
          updated=await refreshPdfFolder(file.id).catch(()=>null);
        }
        if(updated?.activeEntryId){
          applyPdfFolder(updated);
        }else{
          const sibling=await openPdfParentFolder(file.id).catch(()=>null);
          if(sibling)applyPdfFolder(sibling);
          else if(updated)applyPdfFolder(updated);
          else activePdfEntryId='';
        }
      }
      if(kind==='excel'&&!reload){
        let updated=null;
        if(excelFolder){
          updated=await refreshExcelFolder(file.id).catch(()=>null);
        }
        if(updated?.activeEntryId){
          applyExcelFolder(updated);
        }else{
          const sibling=await openExcelParentFolder(file.id).catch(()=>null);
          if(sibling)applyExcelFolder(sibling);
          else if(updated)applyExcelFolder(updated);
          else activeExcelEntryId='';
        }
      }
      revealPane(kind);
      marks=[];
      await closeFile(old).catch(()=>{});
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
  async function setFullscreen(next){
    menu=false;viewMenu=false;settingsMenu=false;
    try{
      const w=windowApi||(await import('@tauri-apps/api/window')).getCurrentWindow();
      const target=typeof next==='boolean'?next:!await w.isFullscreen();
      await w.setFullscreen(target);
      nativeFullscreen=await w.isFullscreen().catch(()=>target);
      if(!nativeFullscreen)chromeHidden=false;
      tell(nativeFullscreen?'Đã bật chế độ toàn màn hình (F11 hoặc Esc để thoát).':'Đã thoát chế độ toàn màn hình.');
    }catch(e){error(e)}
  }
  function fullscreen(){return setFullscreen();}
  function toggleChrome(){
    menu=false;viewMenu=false;settingsMenu=false;
    chromeHidden=!chromeHidden;
    tell(chromeHidden?'Đã ẩn thanh công cụ (Shift+F11 hoặc Esc để hiện lại).':'Đã hiện lại thanh công cụ.');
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
  function toggleGsheetRealtime(){
    gsheetRealtime=!gsheetRealtime;
    try{localStorage.setItem('doi-chieu.gsheetRealtime.v1',gsheetRealtime?'1':'0');}catch{}
    tell(gsheetRealtime?'Đã bật đồng bộ trực tiếp Google Sheets (tự lưu & cập nhật mỗi 5 giây).':'Đã tắt đồng bộ trực tiếp Google Sheets (nhấn Ctrl+S để lưu thủ công).');
  }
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
    if(e.isComposing||(e.keyCode===229&&!e.altKey&&!e.ctrlKey&&!e.metaKey))return;
    const code=chord(e);
    if(prefs?.open&&recording){
      if(!code)return;
      e.preventDefault();e.stopPropagation();
      const isNav=Object.hasOwn(navLabels,recording);
      if(code==='Escape'&&!isPdfPageAction(recording)){recording='';return}
      const allDrafts=[...Object.entries(draft),...Object.entries(navDraft)];
      if(allDrafts.some(([k,v])=>k!==recording&&v&&v===code)){
        keyIssue='Phím này đã gán cho lệnh khác. Chọn phím khác hoặc đổi lệnh đang dùng trước.';return;
      }
      if(!validShortcut(recording,code)){
        keyIssue='Không đọc được phím này hoặc phím không hợp lệ.';return;
      }
      if(isNav)navDraft={...navDraft,[recording]:code};
      else draft={...draft,[recording]:code};
      recording='';keyIssue='';return;
    }
    if(overlayEditTarget){
      if(code==='Mod+S'||code==='Mod+Shift+S'){e.preventDefault();e.stopPropagation();saveInlineAndFile(code==='Mod+Shift+S');}
      else if(code==='Escape'){e.preventDefault();e.stopPropagation();cancelOverlayEdit();}
      else if(keymap.cellFillMark&&code===keymap.cellFillMark){e.preventDefault();e.stopPropagation();markOverlayCell(overlayEditTarget,quickCellColor);}
      else if(keymap.cellFillClear&&code===keymap.cellFillClear){e.preventDefault();e.stopPropagation();markOverlayCell(overlayEditTarget,'');}
      else if(keymap.tabColorMark&&code===keymap.tabColorMark){e.preventDefault();e.stopPropagation();excel?.toggleActiveSheetColor(quickTabColor);}
      else if(keymap.tabColorClear&&code===keymap.tabColorClear){e.preventDefault();e.stopPropagation();excel?.clearActiveSheetColor();}
      else if(keymap.tabColorNoReport&&code===keymap.tabColorNoReport){e.preventDefault();e.stopPropagation();excel?.toggleActiveSheetColor(quickTabColor,{report:false});}
      return;
    }
    if(dialogOpen())return;
    const input=inputFocus(e.target);
    const protectedFocus=!!e.target?.closest?.('.excel-slot,.sheet-switch,[role="tablist"],.cell-tools,.menulist,button,a[href],[role="button"]');
    const scrollKey=shortcutAction(e,keymap,{input,busy,editing:state.editing,pdfVisible,pdfLoaded:!!pdfFile,excelVisible,protectedFocus});
    if(scrollKey?.startsWith('overlaySelect')&&e.target?.closest?.('.excel-slot')&&Object.values(gridNav).includes(code))return;
    if(scrollKey){
      e.preventDefault();e.stopPropagation();
      if(scrollKey==='overlaySelectNext'||scrollKey==='overlaySelectPrev'){
        if(!pdf?.selectOverlayCell(scrollKey==='overlaySelectPrev'?-1:1))tell('Không có chữ nổi có thể sửa trên trang hiện tại.');
        return;
      }
      if(scrollKey==='overlayRowDec'||scrollKey==='overlayRowInc'){
        stepOverlayFirstRow(scrollKey==='overlayRowInc'?1:-1);
        return;
      }
      if(scrollKey==='overlayPinPage'){
        openPdfPinDialog();
        return;
      }
      if(scrollKey==='pdfFilePrev'||scrollKey==='pdfFileNext'){
        stepPdfFolder(scrollKey==='pdfFileNext'?1:-1);
        return;
      }
      if(scrollKey==='pdfFileMark'){
        const res=pdf?.toggleActivePdfMark?.();
        tell(res?(res.marked?'Đã đánh dấu xong tab PDF “'+res.name+'”.':'Đã bỏ đánh dấu tab PDF “'+res.name+'”.'):'Chưa chọn file PDF trong thư mục để đánh dấu.');
        return;
      }
      if(scrollKey==='excelFilePrev'||scrollKey==='excelFileNext'){
        stepExcelFolder(scrollKey==='excelFileNext'?1:-1);
        return;
      }
      if(scrollKey==='excelFileMark'){
        const res=excel?.toggleActiveExcelMark?.();
        tell(res?(res.marked?'Đã đánh dấu xong tab Excel “'+res.name+'”.':'Đã bỏ đánh dấu tab Excel “'+res.name+'”.'):'Chưa chọn file Excel trong thư mục để đánh dấu.');
        return;
      }
      if(scrollKey==='dailyReportOpen'){openDailyReport();return;}
      if(scrollKey==='dailyCheckRaSoat'){checkCurrentFile('ra_soat');return;}
      if(scrollKey==='dailyCheckDay'){checkCurrentFile('day');return;}
      if(scrollKey==='pdfMagnifier'){pdf?.toggleMagnifier();return;}
      if(scrollKey==='pdfInvert'){pdf?.toggleInvertScan();return;}
      if(scrollKey==='pdfRotate'){pdf?.rotate();return;}
      if(scrollKey==='pdfZoomIn'){pdf?.zoomBy(1.15);return;}
      if(scrollKey==='pdfZoomOut'){pdf?.zoomBy(1/1.15);return;}
      if(scrollKey==='sheetPrev'){excel?.stepActiveSheet(-1);return;}
      if(scrollKey==='sheetNext'){excel?.stepActiveSheet(1);return;}
      if(scrollKey==='tabColorMark'){excel?.toggleActiveSheetColor(quickTabColor);return;}
      if(scrollKey==='tabColorClear'){excel?.clearActiveSheetColor();return;}
      if(scrollKey==='tabColorNoReport'){excel?.toggleActiveSheetColor(quickTabColor,{report:false});return;}
      if(scrollKey==='cellFillMark'){excel?.toggleActiveCellFill(quickCellColor);return;}
      if(scrollKey==='cellFillClear'){excel?.clearActiveCellFill();return;}
      if(scrollKey==='focusExcel'){focusPane('excel');return;}
      if(scrollKey==='focusPdf'){focusPane('pdf');return;}
      if(scrollKey==='focusToggle'){toggleActivePaneFocus();return;}
      if(scrollKey==='toggleDarkMode'){toggleDarkMode();return;}
      const which=scrollKey.startsWith('pdf')?'pdf':'excel';
      const page={pdfPrev:pageInfo.page-1,pdfNext:pageInfo.page+1,pdfFirst:1,pdfLast:pageInfo.total}[scrollKey];
      if(page!==undefined)pdf?.goPage(page);
      else if(paneVisible(paneMode,which))(which==='pdf'?pdf:excel)?.scrollByPx(steps[which]*(scrollKey.endsWith('Up')?-1:1));
      return;
    }
    if((nativeFullscreen||chromeHidden)&&!input&&e.key==='Escape'){
      e.preventDefault();
      if(nativeFullscreen)setFullscreen(false);
      else toggleChrome();
      return;
    }
    if((menu||viewMenu||settingsMenu)&&e.key==='Escape'){menu=false;viewMenu=false;settingsMenu=false;e.preventDefault();return}
    if(code==='Mod+A'&&!input&&!busy&&excelFile&&e.target?.closest?.('.excel-slot')){
      e.preventDefault();e.stopPropagation();excel.selectAll();excel.focusGrid();return;
    }
    const fn={
      'Mod+O':()=>open('excel'),'Mod+Alt+O':()=>showGoogleSheets('open'),'Mod+Shift+O':()=>open('pdf'),'Mod+S':()=>run(()=>save(false)),
      'Mod+Shift+S':()=>run(()=>save(true)),'Mod+F':()=>findExcel(false),'Mod+H':()=>findExcel(true),
      'Mod+G':()=>excel?.findSheet(),'Mod+Shift+B':()=>toggleSidebar(),'Mod+Shift+G':openQuickPdfFinder,'Mod+Shift+E':openQuickExcelFinder,'Mod+Alt+M':()=>excel?.openComments(),'F5':()=>open('excel',true),'Shift+F5':()=>open('pdf',true),
      'Mod+Shift+R':reset,'F11':fullscreen,'Shift+F11':toggleChrome,'F1':()=>show(help)
    }[code];
    if(fn){e.preventDefault();e.stopPropagation();if(!busy)fn();}
  }
  onMount(()=>{
    try{
      const s=JSON.parse(localStorage.getItem('doi-chieu.view.v5')||'{}');
      steps={excel:stepValue(s.steps?.excel,80),pdf:stepValue(s.steps?.pdf,160)};
      keymap=normalizeKeymap(s.keymap);
      split=Math.max(18,Math.min(82,Number(s.split)||50));swapped=s.swapped===true;editTools=s.editTools!==false;enterDown=true;
      syncPdfWithSheet=localStorage.getItem('doi-chieu.pdfSync.v1')==='1';
      gsheetRealtime=localStorage.getItem('doi-chieu.gsheetRealtime.v1')!=='0';
      try{dailyReport=normalizeDailyReport(JSON.parse(localStorage.getItem(DAILY_REPORT_STORAGE_KEY)||'null'));}catch{dailyReport={};}
      try{pdfPinsMap=loadAllPdfPins(localStorage);}catch{pdfPinsMap={};}
      try{gridNav=normalizeGridNav(JSON.parse(localStorage.getItem('doi-chieu.gridNav.v1')||'null'));}catch{gridNav={...defaultGridNav};}
      try{const savedColor=localStorage.getItem('doi-chieu.quickTabColor.v1');if(savedColor)quickTabColor=savedColor;}catch{}
      try{const savedCellColor=localStorage.getItem('doi-chieu.quickCellColor.v1');if(savedCellColor)quickCellColor=savedCellColor;}catch{}
      try{setTheme(localStorage.getItem('doi-chieu.theme.v1')==='dark');}catch{}
      try{sidebarOpen=localStorage.getItem('doi-chieu.sidebarOpen.v1')==='1';}catch{}
      overlaySettings=normalizeOverlay(s.overlaySettings);
      excel.setEditTools?.(editTools);
      setPaneMode(normalizePaneMode(s.paneMode));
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
    initDailyLogFromDisk();
    (async()=>{
      try {
        const {getCurrentWindow}=await import('@tauri-apps/api/window');if(!alive)return;
        windowApi=getCurrentWindow();
        nativeFullscreen=await windowApi.isFullscreen().catch(()=>false);
        const unlistenResize=await windowApi.onResized(async()=>{
          if(!alive||!windowApi)return;
          try{
            const fs=await windowApi.isFullscreen();
            if(fs!==nativeFullscreen){nativeFullscreen=fs;if(!fs)chromeHidden=false;}
          }catch{}
        });
        if(alive)resizeListener=unlistenResize;else unlistenResize();
        const unlisten=await windowApi.onCloseRequested(async e=>{
          e.preventDefault();if(closing||busy||dialogOpen())return;if(overlayEditTarget){tell('Nhận sửa hoặc hủy ô chữ nổi trước khi đóng.');return;}
          closing=true;busy=true;try{if(await guard('đóng ứng dụng'))await windowApi.destroy()}catch(err){error(err)}finally{closing=false;busy=false}
        });
        if(alive)closeListener=unlisten;else unlisten();
      }catch(err){error(err)}
    })();
    return ()=>{alive=false;disposeTools();closeListener?.();resizeListener?.();document.removeEventListener('keydown',handleKey,true)};
  });
  $: document.title=(unsaved?'● ':'')+(excelFile?(excelFile.kind==='google'?'[Sheets] '+excelFile.name:excelFile.name):'Đối chiếu Excel')+' · '+(pdfFile?.name||'PDF');
</script>

<svelte:window on:blur={endSplit} on:pointerdown={e=>{if(menu&&!e.target.closest('.options'))menu=false;if(viewMenu&&!e.target.closest('.view-menu-wrap'))viewMenu=false;if(settingsMenu&&!e.target.closest('.settings-menu-wrap'))settingsMenu=false;}}/>
<main class:chrome-hidden={chromeHidden} class:is-fullscreen={nativeFullscreen}>
  {#if chromeHidden}
    <div class="fullscreen-float" role="toolbar" aria-label="Điều khiển toàn màn hình" inert={!!overlayEditTarget}>
      <button on:click={toggleChrome} title="Hiện lại thanh công cụ (Shift+F11)">Hiện thanh công cụ</button>
      {#if nativeFullscreen}
        <button on:click={()=>setFullscreen(false)} title="Thoát toàn màn hình (F11 / Esc)">Thoát toàn màn hình</button>
      {/if}
    </div>
  {/if}
  <nav class="global" aria-label="Thanh công cụ chính" inert={!!overlayEditTarget}>
    <button class="icon-tool" class:view-active={sidebarOpen} on:click={()=>toggleSidebar()}
      title={(sidebarOpen?'Thu gọn danh sách sheet':'Mở thanh danh sách & tiến độ sheet')+' ('+mod+'+Shift+B)'}
      aria-label="Thanh danh sách sheet"
      aria-pressed={sidebarOpen}>
      <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <rect x="2" y="2.5" width="12" height="11" rx="1.5"/>
        <path d="M6 2.5V13.5"/>
      </svg>
    </button>
    {#each ['excel','pdf'] as kind}
      {@const name=kind==='excel'?'Excel':'PDF'}
      {@const file=kind==='excel'?(excelFile?.kind==='google'?null:excelFile):pdfFile}
      <button class="open" on:click={()=>open(kind)} disabled={busy} title={kind==='excel'?mod+'+O':mod+'+Shift+O'}>{file?'Đổi':'Mở'} {name}</button>
      {#if kind==='excel'}
        <button class="open gsheets-btn" class:gsheets-active={excelFile?.kind==='google'} on:click={()=>showGoogleSheets('open')} disabled={busy} title={'Mở hoặc quản lý Google Sheets ('+mod+'+Alt+O)'}>
          {excelFile?.kind==='google'?'Sheets: Đổi':'Google Sheets'}
        </button>
        <button class="open gsheets-push-btn" on:click={()=>showGoogleSheets('push')} disabled={busy||(!excelFile&&!excelFolder?.entries?.length)} title="Đẩy 1 hoặc nhiều sheet / file Excel lên link Google Sheets đích">
          Đẩy Sheet
        </button>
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
        <hr/>
        <button aria-pressed={sidebarOpen} on:click={()=>{viewMenu=false;toggleSidebar();}}>
          <span>Thanh danh sách sheet</span><kbd>{mod}+Shift+B</kbd>
        </button>
        <hr/>
        <button aria-pressed={nativeFullscreen} on:click={fullscreen}>
          <span>{nativeFullscreen?'Thoát toàn màn hình':'Toàn màn hình'}</span><kbd>F11</kbd>
        </button>
        <button aria-pressed={chromeHidden} on:click={toggleChrome}>
          <span>{chromeHidden?'Hiện thanh công cụ':'Ẩn thanh công cụ'}</span><kbd>Shift+F11</kbd>
        </button>
      </div>{/if}
    </div>
    <i></i><button class="icon-tool" class:dirty-save={unsaved} on:click={()=>run(()=>save(false))} disabled={busy||!excelFile} title={'Lưu ('+mod+'+S)'} aria-label="Lưu">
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
    <datalist id="px-presets">{#each [20,40,80,100,160,250,400,800] as v}<option value={v}></option>{/each}</datalist>
    <div class="options"><button aria-haspopup="menu" aria-expanded={menu} on:click={()=>{menu=!menu;viewMenu=false;settingsMenu=false;}}>Tùy chọn ▾</button>
      {#if menu}<div class="menulist" role="group" aria-label="Tùy chọn">
        <div class="menu-group-label">Thư mục &amp; Tìm kiếm</div>
        <button disabled={busy} on:click={()=>menuAction(openExcelFolder)}>Mở thư mục Excel…</button>
        {#if excelFolder?.entries?.length}<button disabled={busy} on:click={()=>menuAction(openQuickExcelFinder)}>Tìm nhanh file Excel ({excelFolder.entries.length}) <kbd>{mod}+Shift+E</kbd></button>{/if}
        <button disabled={busy} on:click={()=>menuAction(openPdfFolder)}>Mở thư mục PDF…</button>
        {#if pdfFolder?.entries?.length}<button disabled={busy} on:click={()=>menuAction(openQuickPdfFinder)}>Tìm nhanh file PDF ({pdfFolder.entries.length}) <kbd>{mod}+Shift+G</kbd></button>{/if}
        <button disabled={!excelFile||busy} on:click={()=>menuAction(()=>excel.findSheet())}>Tìm sheet <kbd>{mod}+G</kbd></button>
        <button disabled={!excelFile||busy} on:click={()=>menuAction(()=>findExcel(false))}>Tìm trong bảng <kbd>{mod}+F</kbd></button>
        <button disabled={!excelFile||busy} on:click={()=>menuAction(()=>findExcel(true))}>Tìm &amp; thay thế <kbd>{mod}+H</kbd></button>
        <hr/><div class="menu-group-label">Báo cáo &amp; Đối chiếu</div>
        <button disabled={busy||(!excelFile&&!pdfFile)} on:click={()=>menuAction(()=>checkCurrentFile('ra_soat'))}>Check Rà soát file đang xem <kbd>{readable(keymap.dailyCheckRaSoat)}</kbd></button>
        <button disabled={busy||(!excelFile&&!pdfFile)} on:click={()=>menuAction(()=>checkCurrentFile('day'))}>Check Đẩy file đang xem <kbd>{readable(keymap.dailyCheckDay)}</kbd></button>
        <button disabled={!excelFile||!pdfFile||busy} on:click={addMark}>Ghim ô và trang hiện tại</button>
        <button disabled={!marks.length} on:click={()=>{markError='';show(marksDialog)}}>Mốc đối chiếu ({marks.length})</button>
        <button disabled={!pdfFile||busy} on:click={openPdfPinDialog}>Ghim trang PDF bị trùng… <kbd>{readable(keymap.overlayPinPage)}</kbd></button>
        <button disabled={busy||!!state.editing} on:click={showPositionPresets}>Vị trí chữ nổi đã lưu…</button>
        <hr/><div class="menu-group-label">Bố cục &amp; Dữ liệu</div>
        <button on:click={toggleTools}>{editTools?'Ẩn':'Hiện'} thanh sửa Excel</button>
        {#if paneMode==='both'}
          <button on:click={()=>{swapped=!swapped;remember();menu=false}}>Hoán đổi hai khung</button>
          <button on:click={()=>{split=50;remember();menu=false}}>Chia đều hai khung</button>
        {/if}
        <button disabled={busy} on:click={reset}>Đặt lại bố cục và chữ nổi</button>
        <button disabled={!excelFile||busy} on:click={()=>open('excel',true)}>Tải lại {excelFile?.kind==='google'?'Google Sheets':'Excel'} <kbd>F5</kbd></button>
        <button disabled={!pdfFile||busy} on:click={()=>open('pdf',true)}>Tải lại PDF <kbd>Shift+F5</kbd></button>
        <hr/>
        <button on:click={()=>show(help)}>Hướng dẫn <kbd>F1</kbd></button><button on:click={()=>show(about)}>Thông tin phiên bản</button>
      </div>{/if}
    </div>
    <button class="report-btn" class:has-items={todayReportCount>0} on:click={openDailyReport} disabled={busy} title={'Báo cáo các file đã check theo ngày ('+readable(keymap.dailyReportOpen)+')'}>
      Báo cáo{todayReportCount?` (${todayReportCount})`:''}
    </button>
    <button class="icon-tool" class:view-active={darkMode} on:click={toggleDarkMode}
      title={(darkMode?'Tắt Dark mode (chuyển sáng)':'Bật giao diện tối (Dark mode)')+(keymap.toggleDarkMode?' ('+readable(keymap.toggleDarkMode)+')':'')}
      aria-label={darkMode?'Chuyển giao diện sáng':'Bật giao diện tối'}
      aria-pressed={darkMode}>
      {#if darkMode}
        <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <circle cx="8" cy="8" r="3"/><path d="M8 1.5v1.5M8 13v1.5M1.5 8H3M13 8h1.5M3.4 3.4l1.1 1.1M11.5 11.5l1.1 1.1M12.6 3.4l-1.1 1.1M4.5 11.5l-1.1 1.1"/>
        </svg>
      {:else}
        <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M13.2 9.8A5.5 5.5 0 0 1 6.2 2.8 5.5 5.5 0 1 0 13.2 9.8Z"/>
        </svg>
      {/if}
    </button>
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
          <button aria-pressed={darkMode} on:click={()=>{settingsMenu=false;toggleDarkMode();}}><span>Giao diện tối (Dark mode)</span><span>{darkMode?'✓':''}</span></button>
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
    <button class="icon-tool" class:view-active={nativeFullscreen} on:click={fullscreen}
      title={nativeFullscreen?'Thoát toàn màn hình (F11 / Esc)':'Toàn màn hình (F11)'}
      aria-label={nativeFullscreen?'Thoát toàn màn hình':'Toàn màn hình'}
      aria-pressed={nativeFullscreen}>
      {#if nativeFullscreen}
        <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M6 2.5V6H2.5M10 2.5V6H13.5M6 13.5V10H2.5M10 13.5V10H13.5"/>
        </svg>
      {:else}
        <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M2.5 6V2.5H6M13.5 6V2.5H10M2.5 10V13.5H6M13.5 10V13.5H10"/>
        </svg>
      {/if}
    </button>
  </nav>
  {#if restoreNotice}<div class="restore-notice" role="status"><span>{restoreNotice}</span><button aria-label="Đóng thông báo mở lại tệp" on:click={()=>restoreNotice=''}>Đóng</button></div>{/if}
  {#if !excelVisible}<div class="sheet-switch" inert={busy||!!overlayEditTarget}>
    <button aria-label="Tab trước" title="Tab Excel trước" disabled={!excelFile||state.sheetIndex<=0} on:click={()=>run(()=>excel.stepSheet(-1))}>‹ Trước</button>
    <SheetTabs sheets={state.sheets||[]} commentCounts={state.commentCounts||{}} activeId={state.sheetId||''} disabled={!excelFile||state.frozen} reorderable={state.canReorderSheets===true} onselect={id=>excel.selectSheet(id)} onmenu={id=>excel.sheetMenu(id)} onmove={(id,index)=>excel.moveSheet(id,index)}/>
    <button title="Tìm sheet (Ctrl+G)" disabled={!excelFile||state.frozen} on:click={()=>excel.findSheet()}>{state.sheetCount?state.sheetIndex+1:0}/{state.sheetCount||0} ▾</button>
    <button aria-label="Tab sau" title="Tab Excel sau" disabled={!excelFile||state.sheetIndex>=state.sheetCount-1} on:click={()=>run(()=>excel.stepSheet(1))}>Sau ›</button>
  </div>{/if}
  <div class="workspace">
    <SheetSidebar
      open={sidebarOpen}
      sheets={state.sheets||[]}
      activeId={state.sheetId||''}
      commentCounts={state.commentCounts||{}}
      disabled={!excelFile||busy||!!state.frozen}
      pdfPage={pageInfo.page||0}
      pdfTotal={pageInfo.total||0}
      onselect={id=>{revealPane('excel');excel?.selectSheet(id);}}
      ondblclick={id=>excel?.toggleSheetColorById(id,quickTabColor)}
      onmenu={id=>excel?.sheetMenu(id)}
      onaction={act=>{revealPane('excel');if(act==='audit')excel?.openAuditDialog();else if(act==='batchColor')excel?.openBatchTabColor();else if(act==='format')excel?.openFormatSelection();}}
      onclose={()=>toggleSidebar(false)}
    />
    <div class="panes" bind:this={container} style:grid-template-columns={paneMode==='both'?split+'fr 7px '+(100-split)+'fr':'minmax(0,1fr)'}>
    <div class="excel-slot" class:parked={!excelVisible} bind:this={excelSlot} inert={!excelVisible||busy||!!overlayEditTarget}
      style:grid-column={paneColumn(paneMode,'excel',swapped)} style:--park-width={parked.excel.width+'px'} style:--park-height={parked.excel.height+'px'}><ExcelPane bind:this={excel} documentId={excelFile?.kind==='google'?'':excelFile?.id||''} scrollStep={steps.excel} navKeys={gridNav} realtimeSync={gsheetRealtime} overlayEditing={!!overlayEditTarget} focused={paneMode==='excel'} {quickTabColor} onfocuspane={()=>focusPane('excel')} onrealtimetoggle={toggleGsheetRealtime} {enterDown} onstate={v=>{state=v;if(v.status)tell(v.status)}} onoverlay={v=>overlaySnapshot=v} folderName={excelFolder?.name||''} folderEntries={excelFolder?.entries||[]} activeFolderEntryId={activeExcelEntryId} loadingEntryId={loadingExcelEntryId} excelFileKeys={keymap} onopenfolder={openExcelFolder} onselectentry={selectExcelFolderEntry} onrefreshfolder={refreshExcelFolderList} onmarkchange={info=>handleTabMarkChange('ra_soat',info)} onsheetmark={handleSheetTabMark} onpushsheets={()=>showGoogleSheets('push')}/></div>
    {#if paneMode==='both'}<div class="splitter" inert={!!overlayEditTarget} role="separator" aria-label="Độ rộng hai khung" aria-orientation="vertical" aria-valuemin={18} aria-valuemax={82} aria-valuenow={Math.round(split)} tabindex="0"
      on:pointerdown={e=>{e.currentTarget.setPointerCapture(e.pointerId);dragging=true}}
      on:pointermove={moveSplitter} on:pointerup={endSplit} on:lostpointercapture={endSplit}
      on:dblclick={()=>{split=50;remember()}} on:keydown={e=>{if(['ArrowLeft','ArrowRight'].includes(e.key)){split=Math.max(18,Math.min(82,split+(e.key==='ArrowLeft'?-2:2)));remember();e.preventDefault()}}}></div>{/if}
    <div class="pdf-slot" class:parked={!pdfVisible} bind:this={pdfSlot} inert={!pdfVisible}
      style:grid-column={paneColumn(paneMode,'pdf',swapped)} style:--park-width={parked.pdf.width+'px'} style:--park-height={parked.pdf.height+'px'}><PdfPane onpresets={showPositionPresets} onopenpin={openPdfPinDialog} pdfPins={activePdfPins} {currentPinSegment} pageKeys={keymap} paneActive={pdfVisible} focused={paneMode==='pdf'} onfocuspane={()=>focusPane('pdf')} bind:this={pdf} scrollStep={steps.pdf} onmessage={tell} {overlayOn} canOverlay={!!excelFile&&!!pdfFile} ontoggleoverlay={toggleOverlay} overlaySettings={effectiveOverlaySettings} {overlay} overlayMaxCol={overlaySnapshot?.model?.maxCol||1} onpage={v=>pageInfo=v} onoverlaychange={changeOverlay} onoverlayedit={openOverlayEdit} onoverlaymark={markOverlayCell} overlayMarkColor={quickCellColor} {overlaySnapshot} overlayBusy={busy} editTarget={overlayEditTarget} draft={overlayDraft} saving={overlaySaving} editError={overlayError} onmoveoverlay={moveOverlay} ondraft={v=>overlayDraft=v} onapply={saveOverlayEdit} oncancel={cancelOverlayEdit} folderName={pdfFolder?.name||''} folderEntries={pdfFolder?.entries||[]} activeFolderEntryId={activePdfEntryId} loadingEntryId={loadingPdfEntryId} {syncPdfWithSheet} onopenfolder={openPdfFolder} onselectentry={selectPdfFolderEntry} onrefreshfolder={refreshFolder} onsynctoggle={toggleSyncPdfWithSheet} onmarkchange={info=>handleTabMarkChange('day',info)}/></div>
    </div>
  </div>
  <footer><span class="lamp" class:dirty={unsaved}></span><span class="status" role="status" title={status}>{unsaved?'Chưa lưu · ':''}{status}</span>
    <span class="foot-meta">
      {#if state.sheet}<span class="foot-pill" title="Sheet và ô đang chọn">{state.sheet}{state.cell?' · '+state.cell:''}</span>{/if}
      {#if pageInfo.total>0}<span class="foot-pill" title="Trang PDF đang xem">PDF {pageInfo.page}/{pageInfo.total}</span>{/if}
      <b>R5.5 · Desktop</b>
    </span>
  </footer>
</main>
<dialog bind:this={leave} on:cancel={e=>{e.preventDefault();decide('cancel')}}><h2>Lưu các ô đã sửa?</h2>
  <p><strong>{excelFile?.name||'Bảng Excel'}</strong> có thay đổi. Bạn đang {dirtyChoice?.action||'rời bảng'}.</p>
  <div class="dialog-buttons"><button on:click={()=>decide('cancel')}>Quay lại</button><button on:click={()=>decide('discard')}>Bỏ thay đổi</button><button class="primary" on:click={()=>decide('save')}>Lưu rồi tiếp tục</button></div>
</dialog>
<dialog bind:this={saveErrDialog} on:cancel={()=>{saveErrInfo=null}}><h2>Không thể lưu {excelFile?.name||'Excel'}</h2>
  <p>{saveErrInfo?.message||'Không ghi được tệp Excel.'}</p>
  <div class="dialog-buttons">
    <button on:click={()=>resolveSaveErr('close')}>Đóng</button>
    {#if saveErrInfo?.external}
      <button on:click={()=>resolveSaveErr('reload')}>Tải lại từ đĩa</button>
    {/if}
    <button on:click={()=>resolveSaveErr('copy')}>Lưu bản sao…</button>
    {#if saveErrInfo?.external}
      <button class="primary" on:click={()=>resolveSaveErr('overwrite')}>Lưu đè file gốc</button>
    {/if}
  </div>
</dialog>
<dialog class="preferences" bind:this={prefs} on:close={()=>{recording='';keyIssue=''}}>
  <div class="pref-head">
    <div>
      <h2>Phím tắt thao tác nhanh</h2>
      <p class="pref-lead">Chọn phím bên phải rồi nhấn phím hoặc tổ hợp mới để gán.</p>
    </div>
    <button type="button" class="pref-close-x" aria-label="Đóng" on:click={()=>prefs.close()}>✕</button>
  </div>
  <div class="pref-toolbar">
    <input class="pref-search" type="search" bind:value={prefQuery} placeholder="Tìm nhanh lệnh hoặc phím tắt (vd: ghim, âm bản, Alt+C)…" aria-label="Tìm nhanh phím tắt"/>
    <div class="pref-tabs" role="tablist" aria-label="Nhóm phím tắt">
      {#each prefGroups as grp (grp.id)}
        <button type="button" role="tab" aria-selected={prefGroup===grp.id} class:active={prefGroup===grp.id} on:click={()=>{prefGroup=grp.id;}}>{grp.label}</button>
      {/each}
    </div>
  </div>
  <div class="pref-scroll">
    {#each visibleLabelEntries as [id,label] (id)}
      {#if id==='pdfPrev'&&!prefQuery.trim()}<div class="page-key-note"><strong>Chuyển trang &amp; thao tác PDF</strong><button type="button" on:click={useSinglePageKeys}>Dùng F7 / F8</button></div>{#if keyIssue&&!recording}<p class="key-alert" role="alert">{keyIssue}</p>{/if}{/if}
      {#if id==='pdfFilePrev'&&!prefQuery.trim()}<div class="page-key-note"><strong>Chuyển file PDF trong thư mục</strong></div>{/if}
      {#if id==='excelFilePrev'&&!prefQuery.trim()}<div class="page-key-note"><strong>Chuyển file Excel trong thư mục</strong></div>{/if}
      {#if id==='sheetPrev'&&!prefQuery.trim()}
        <div class="page-key-note"><strong>Tab trang tính &amp; màu tab nhanh</strong></div>
        <div class="quick-color-row">
          <span>Màu tab khi bấm phím tắt:</span>
          <div class="quick-swatches" role="radiogroup" aria-label="Chọn màu tab nhanh">
            {#each quickTabPalette as [cname,chex]}
              <button
                type="button"
                class="swatch-btn"
                class:selected={quickTabColorDraft.toUpperCase()===chex}
                style:background={chex}
                title={cname}
                aria-label={'Màu tab '+cname}
                aria-checked={quickTabColorDraft.toUpperCase()===chex}
                role="radio"
                on:click={()=>{quickTabColorDraft=chex;}}
              ></button>
            {/each}
          </div>
        </div>
      {/if}
      {#if id==='cellFillMark'&&!prefQuery.trim()}
        <div class="page-key-note"><strong>Tô màu ô nhanh (Excel / Chữ nổi)</strong></div>
        <div class="quick-color-row">
          <span>Màu nền ô khi bấm phím tắt:</span>
          <div class="quick-swatches" role="radiogroup" aria-label="Chọn màu ô nhanh">
            {#each quickTabPalette as [cname,chex]}
              <button
                type="button"
                class="swatch-btn"
                class:selected={quickCellColorDraft.toUpperCase()===chex}
                style:background={chex}
                title={cname}
                aria-label={'Màu ô '+cname}
                aria-checked={quickCellColorDraft.toUpperCase()===chex}
                role="radio"
                on:click={()=>{quickCellColorDraft=chex;}}
              ></button>
            {/each}
          </div>
        </div>
      {/if}
      {#if id==='dailyReportOpen'&&!prefQuery.trim()}<div class="page-key-note"><strong>Báo cáo đã check theo ngày</strong></div>{/if}
      {#if id==='focusExcel'&&!prefQuery.trim()}<div class="page-key-note"><strong>Focus vào 1 màn</strong></div>{/if}
      {#if id==='overlayRowDec'&&!prefQuery.trim()}<div class="page-key-note"><strong>Chữ nổi PDF (Từ hàng)</strong></div>{/if}
      <div class="keyrow"><span>{label}</span><div class="binding-controls"><button type="button" aria-label={'Đổi phím '+label} on:click={()=>{recording=id;keyIssue=''}}>{recording===id?'Nhấn phím mới…':(draft[id]?readable(draft[id]):'Đã tắt')}</button>{#if recording===id}<button type="button" class="cancel-recording" on:click={()=>{recording='';keyIssue=''}}>Hủy gán</button>{:else if draft[id]}<button type="button" class="cancel-recording" on:click={()=>{draft={...draft,[id]:''};keyIssue='';}}>Tắt</button>{/if}</div></div>
      {#if keyIssue&&recording===id}<p class="key-alert" role="alert">{keyIssue}</p>{/if}
    {/each}
    {#if visibleNavEntries.length}
      <div class="page-key-note"><strong>Điều hướng ô bảng tính (Sheets / Excel)</strong><div class="binding-controls"><button type="button" on:click={useWasdNavKeys}>Dùng W/S/A/D</button><button type="button" on:click={clearNavKeys}>Tắt cả 4</button></div></div>
      {#each visibleNavEntries as [id,label] (id)}
        <div class="keyrow"><span>{label}</span><div class="binding-controls"><button type="button" aria-label={'Đổi phím '+label} on:click={()=>{recording=id;keyIssue=''}}>{recording===id?'Nhấn phím mới…':(navDraft[id]?readable(navDraft[id]):'Đã tắt')}</button>{#if recording===id}<button type="button" class="cancel-recording" on:click={()=>{recording='';keyIssue=''}}>Hủy gán</button>{:else if navDraft[id]}<button type="button" class="cancel-recording" on:click={()=>{navDraft={...navDraft,[id]:''};keyIssue='';}}>Tắt</button>{/if}</div></div>
        {#if keyIssue&&recording===id}<p class="key-alert" role="alert">{keyIssue}</p>{/if}
      {/each}
    {/if}
    {#if !visibleLabelEntries.length&&!visibleNavEntries.length}
      <p class="pref-empty">Không tìm thấy phím tắt phù hợp với từ khóa.</p>
    {/if}
  </div>
  <p class="preference-hint">Tạm ngưng khi nhập liệu, sửa ô hoặc mở hộp thoại. Phím mũi tên luôn điều hướng được ô; tắt W/S/A/D nếu muốn gõ chữ trực tiếp vào ô.</p>
  <div class="dialog-buttons"><button type="button" on:click={()=>{draft={...defaultKeys};navDraft={...defaultGridNav};recording='';keyIssue=''}}>Phím mặc định</button><button type="button" on:click={()=>prefs.close()}>Hủy</button><button type="button" class="primary" on:click={acceptKeys}>Lưu phím</button></div>
</dialog>
<dialog bind:this={help}><h2>Đối chiếu Excel và PDF</h2>
  <p>Mở Excel và PDF. Nút Ẩn/Hiện riêng từng khung cho phép xem một hoặc cả hai tài liệu; khung còn lại tự mở rộng. Nếu chưa mở tệp, nút Mở sẽ cho chọn tệp. Ẩn không đóng tài liệu. Tên sheet và số trang chọn độc lập.</p>
  <p>Ứng dụng nhớ tệp Excel và PDF được mở thành công gần nhất, tự mở lại khi khởi động. Nếu tệp đã chuyển hoặc xóa, chọn lại tệp bằng nút Mở/Đổi.</p>
  <dl><dt>{mod}+O / {mod}+Alt+O / {mod}+Shift+O</dt><dd>Mở Excel / mở Google Sheets / mở PDF</dd><dt>{mod}+G</dt><dd>Tìm tên sheet</dd><dt>Enter / F2</dt><dd>Sửa ô đang chọn</dd><dt>{mod}+F / {mod}+H</dt><dd>Tìm / thay thế trong bảng</dd><dt>{mod}+A, {mod}+C</dt><dd>Chọn và sao chép toàn bộ sheet đang mở</dd><dt>Shift+Space / Ctrl+Space</dt><dd>Chọn cả hàng / chọn cả cột</dd><dt>{mod}+D</dt><dd>Điền từ hàng trên vào ô hoặc cả hàng đã chọn</dd><dt>{mod}+S / {mod}+Shift+S</dt><dd>Lưu trực tiếp (file gốc hoặc Google Sheets) / lưu bản sao .xlsx</dd><dt>F11 / Shift+F11</dt><dd>Bật/tắt toàn màn hình (Esc để thoát) / ẩn hoặc hiện thanh công cụ</dd></dl>
  <p>Google Sheets: bấm “Google Sheets” trên thanh công cụ để kết nối qua tệp khóa Service Account (.json), dán liên kết Google Sheets (hỗ trợ mở thẳng tab theo #gid=...), xem/sửa kèm Chữ nổi trên PDF, lưu trực tiếp bằng Ctrl+S hoặc đẩy sheet từ Excel đang mở lên Google Sheets.</p>
  <p>Chữ nổi: mở cả hai tệp, chọn sheet đúng, chọn cột và hàng bắt đầu. Cuộn PDF để đổi nội dung chữ (khi bật “Trỏ hàng”, bảng tính bên trái tự trỏ và cuộn tới hàng đang kiểm tra); nhấp đúp chữ để sửa ô tương ứng. Bấm “📌 Ghim trang” ({readable(keymap.overlayPinPage)}) để ghim trang bị scan trùng tờ và tự nhảy Từ hàng khi xem trước/sau trang mốc.</p>
  <p>Lưu nhiều bộ vị trí chữ nổi: chọn “Vị trí đã lưu” trên thanh chữ nổi hoặc trong Tùy chọn. Nhập tên và lưu vị trí hiện tại. Chọn “Dùng lại” để áp dụng bộ đã lưu; các bộ vẫn còn sau khi mở lại ứng dụng.</p>
  <p>Thanh sheet hiển thị các tab, có thể cuộn ngang; nhấp để chuyển sheet, nhấp phải để mở thao tác. Ctrl+G tìm nhanh theo tên. Trong thanh tab, dùng ←/→ hoặc Home/End để chọn sheet.</p>
  <p>Thư mục PDF: bấm “Thư mục PDF” ở chân khung PDF (hoặc trong Tùy chọn) để liệt kê toàn bộ file PDF thành các tab ngang; mỗi file chỉ tải khi bạn bấm chọn tab.</p>
  <p>Chuyển trang PDF: trang trước {readable(keymap.pdfPrev)}, trang sau {readable(keymap.pdfNext)}, trang đầu {readable(keymap.pdfFirst)}, trang cuối {readable(keymap.pdfLast)}. Tăng/giảm “Từ hàng” chữ nổi: {readable(keymap.overlayRowDec)} / {readable(keymap.overlayRowInc)}. Đổi tổ hợp trong “Phím tắt”.</p>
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
<PdfPinDialog
  bind:this={pdfPinDialog}
  pdfName={pdfFile?.name||''}
  currentPage={pageInfo.page||1}
  totalPages={pageInfo.total||0}
  currentFirstRow={effectiveOverlaySettings.firstRow}
  pins={savedPdfPins}
  enabled={pdfPinsEnabled}
  ontoggleenabled={value=>{pdfPinsEnabled=value;}}
  onsavepin={handleSavePdfPin}
  ondeletepin={handleDeletePdfPin}
  onclearpins={handleClearPdfPins}
  onjump={p=>pdf?.goPage?.(p)}
/>
<DailyReportDialog
  bind:this={dailyReportDialog}
  report={dailyReport}
  logPath={dailyLogPath}
  activeExcel={activeExcelReportItem}
  activePdf={activePdfReportItem}
  reportKeys={keymap}
  oncheck={(dateKey,category,item)=>{const res=upsertDailyEntry(dailyReport,dateKey,{...item,category});persistDailyReport(res.report);}}
  onupdate={(dateKey,entryId,patch)=>persistDailyReport(updateDailyEntry(dailyReport,dateKey,entryId,patch))}
  onremove={(dateKey,entryId)=>persistDailyReport(removeDailyEntry(dailyReport,dateKey,entryId))}
  onclearday={(dateKey)=>persistDailyReport(clearDailyDate(dailyReport,dateKey))}
  onselectlog={chooseDailyLogFile}
  onimportlog={importDailyLogFile}
  onscanmarked={scanMarkedSheetsForReport}
  onresettabmarks={resetAllTabMarks}
  onnotice={tell}
/>
<dialog bind:this={newDayDialog} aria-label="Đã sang ngày mới">
  <h2>Đã sang ngày mới ({formatDateVi(todayKey())})</h2>
  <p>Các dấu check tab trên thanh thư mục từ ngày <strong>{formatDateVi(newDayFromDate)}</strong> vẫn đang được đánh dấu. Bạn có muốn reset (xóa) các dấu check tab cũ để bắt đầu check ngày hôm nay không?</p>
  <p><small>Lưu ý: Lịch sử báo cáo các ngày trước trong file log <code>.txt</code> vẫn được giữ nguyên.</small></p>
  <div class="dialog-buttons">
    <button on:click={()=>newDayDialog?.close()}>Giữ dấu cũ</button>
    <button class="primary" on:click={resetAllTabMarks}>Reset dấu check tab</button>
  </div>
</dialog>
<GoogleSheetsDialog
  bind:this={gsheetsDialog}
  hasWorkbook={!!excelFile}
  activeSourceKind={excelFile?.kind||'local'}
  {currentGoogleUrl}
  currentGoogleTitle={excelFile?.kind==='google'?excelFile.name:''}
  activeSheetName={state.sheet||''}
  activeSheetId={state.sheetId||''}
  sheetCount={state.sheetCount||0}
  sheets={state.sheets||[]}
  folderEntries={excelFolder?.entries||[]}
  activeFolderEntryId={activeExcelEntryId}
  workbookName={excelFile?.name||''}
  onopen={openGoogleFromDialog}
  onpush={pushToGoogleFromDialog}
  onmessage={tell}
/>

<style>
  .restore-notice{display:flex;align-items:center;gap:12px;padding:7px 10px;background:#fff3df;color:#85561c;border-bottom:1px solid #e6cd9d;font-size:12px}.restore-notice span{flex:1;min-width:0;overflow-wrap:anywhere}.restore-notice button{flex:none}
  .panes{position:relative;overflow:hidden}
  .icon-tool{position:relative;display:inline-flex;align-items:center;justify-content:center;width:28px;height:27px;padding:0}
  .save-dot{position:absolute;top:3px;right:3px;width:5px;height:5px;border-radius:50%;background:#ca8b27}
  .view-menu-wrap,.settings-menu-wrap{position:relative}
  .view-menulist{left:0;right:auto;width:215px}
  .chrome-hidden>.global,.chrome-hidden>footer,.is-fullscreen>footer{display:none}
  .fullscreen-float{position:fixed;top:6px;right:10px;z-index:80;display:flex;gap:5px;padding:4px 6px;background:rgba(241,245,247,.92);border:1px solid #b7c6d1;border-radius:6px;box-shadow:0 3px 14px rgba(24,57,75,.18);opacity:.48;transition:opacity .15s ease}
  .fullscreen-float:hover,.fullscreen-float:focus-within{opacity:1}
  .fullscreen-float button{font-size:12px;padding:2px 8px}
  .settings-menulist{left:0;right:auto;width:210px;padding:6px}
  .settings-menulist.align-right{left:auto;right:0}
  .setting-section{font-size:11px;font-weight:600;color:#52667a;padding:3px 6px}
  .setting-row{justify-content:space-between;padding:4px 6px;font-size:12.5px}
  .setting-row input{width:76px;height:26px;text-align:right}
  .view-active{color:#235d49;background:#e8f1ed;border-color:#adc8bb;font-weight:650}
  .gsheets-btn{color:#1f5c46;border-color:#acc8ba}
  .gsheets-push-btn{color:#174f78;border-color:#adc5da;background:#f3f8fc}
  .gsheets-push-btn:hover:not(:disabled){background:#e5f0f9;border-color:#84b0d4}
  .gsheets-active{background:#dff0e6;border-color:#7fb098;color:#184f3b;font-weight:650}
  .report-btn{height:27px;padding:0 9px;font-size:12px;color:#1f4f73;border-color:#b8cbda}
  .report-btn.has-items{background:#e2effa;border-color:#84b4d8;color:#165685;font-weight:650}
  /* Park the existing pane instead of display:none/unmount. Keep its real dimensions
     and scroll range; inert prevents pointer and keyboard interaction. */
  .panes>.parked{position:absolute;inset:0 auto auto 0;width:var(--park-width);height:var(--park-height);visibility:hidden;pointer-events:none;overflow:hidden}
  /* A modal sheet picker may be opened from the visible PDF navigation. */
  .panes>.parked :global(dialog[open]){visibility:visible;pointer-events:auto}
  .sheet-switch{display:flex;align-items:center;gap:5px;padding:2px 7px;background:#eef4f1;border-bottom:1px solid #cddad3;min-width:0}.sheet-switch>button{flex:none}
  .preferences{width:min(680px,94vw);max-width:94vw;max-height:90dvh;padding:16px 20px;overflow:hidden}.preferences[open]{display:flex;flex-direction:column}.pref-head{display:flex;align-items:flex-start;justify-content:space-between;gap:12px}.pref-head h2{margin:0}.pref-close-x{width:28px;height:28px;min-height:28px;padding:0;border-color:transparent;background:transparent}.pref-lead{margin:2px 0 10px;color:#4a6070;font-size:12px}.pref-toolbar{display:flex;flex-direction:column;gap:8px;padding-bottom:10px;border-bottom:1px solid #e1e8ed}.pref-search{width:100%;height:31px;padding:4px 9px}.pref-tabs{display:flex;flex-wrap:wrap;gap:4px}.pref-tabs button{min-height:25px;padding:2px 9px;font-size:12px;border-radius:999px;background:#f4f7fa}.pref-tabs button.active{background:#e2effa;border-color:#84b4d8;color:#165685;font-weight:600}.pref-scroll{flex:1 1 auto;min-height:140px;overflow:auto;padding-right:4px;margin:6px 0}.pref-empty{text-align:center;color:#6b7d8b;padding:18px 0}.preference-hint{color:#718491;font-size:12px;margin:6px 0 0}
  .preferences .keyrow{flex-wrap:wrap;column-gap:12px}.binding-controls{display:flex;align-items:center;gap:6px;margin-left:auto}.preferences .cancel-recording{min-width:0;font-size:11px;padding-inline:7px}
  .key-alert{margin:4px 0 8px;padding:6px 10px;border-radius:5px;background:#fef2f2;border:1px solid #fecaca;color:#b91c1c;font-size:12px;font-weight:600}
  .page-key-note{display:flex;align-items:center;justify-content:space-between;gap:12px;border-top:1px solid #e1e8ed;margin-top:12px;padding:12px 0 4px;font-size:12px}.page-key-note button{flex:none;color:#35654d}
  .quick-color-row{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:4px 0 8px;font-size:12px;color:#4a6070;flex-wrap:wrap}
  .quick-swatches{display:flex;align-items:center;gap:5px;flex-wrap:wrap}
  .swatch-btn{width:20px;height:20px;padding:0;border-radius:4px;border:2px solid #cbd5de;cursor:pointer}
  .swatch-btn.selected{border-color:#1f74b0;box-shadow:0 0 0 2px #b6d7f0;transform:scale(1.08)}
</style>
