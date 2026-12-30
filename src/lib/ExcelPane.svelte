<script>
  import { afterUpdate, onDestroy, tick } from 'svelte';
  import { assertOverlayEdit, overlayFollowColumn, planOverlayMark } from './text-overlay.js';
  import SheetTabs from './SheetTabs.svelte';
  import { countSheetComments } from './comment-counts.js';
  import { COMMENT_PINS_KEY, readCommentPins, toggleCommentPin, pinnedCommentsByCell } from './comment-pins.js';
  import ExcelFileTabs from './excel/ExcelFileTabs.svelte';
  import { countSheetRecordsFromRow } from './daily-report.js';
  import { notifySheetColorChange } from './sheet-color-report.js';
  import ExcelFormatBar from './excel/ExcelFormatBar.svelte';
  import AxisContextMenu from './excel/AxisContextMenu.svelte';
  import ExcelDialogs from './excel/ExcelDialogs.svelte';
  import CellAnnotationUI from './excel/CellAnnotationUI.svelte';
  import CatalogAuditDialog from './excel/CatalogAuditDialog.svelte';
  import BatchTabColorDialog from './excel/BatchTabColorDialog.svelte';
  import {planRedAuditComments} from './audit-comments.js';
  import SheetSortDialog from './excel/SheetSortDialog.svelte';
  import FolioLookupDialog from './excel/FolioLookupDialog.svelte';
  import MissingVolumesDialog from './excel/MissingVolumesDialog.svelte';
  import DuplexPrintDialog from './excel/DuplexPrintDialog.svelte';
  import CatalogFormatSelectionDialog from './excel/CatalogFormatSelectionDialog.svelte';
  import {createOrderBackup,restoreOrder,readOrderBackup,writeOrderBackup} from './tab-order-recovery.js';
  import { auditDocumentKey } from './catalog-audit-ignore.js';
  import { buildSttRenumberChanges, buildClearFillChanges } from './catalog-audit.js';
  import { isCatalogCodeTab } from './catalog-format-plan.js';
  import { selectPushTargetSheets } from './sheet-push.js';
  import { sortCatalogSheetIds } from './sheet-sort.js';
  import { clampMenuPosition } from './ui/popover.js';
  import { assertSheetProvider, createLocalSheetProvider } from './services/sheet-provider.js';
  import { defaultGridNav, gridNavDirection, formatShortcut } from './keys.js';
  import {
    editorMove, dragSize, hiddenColSpans, allHiddenCols, adjacentHiddenCols,
    canHideCols, visibleColStep, firstVisibleCol, movedSelectionRange, dropIndexForOffset
  } from './interaction.js';
  import { cellEditValue } from './cell-edit-value.js';
  import { DisplayHeights, fixedDisplayRows } from './display-heights.js';
  import { measureGoogleRows } from './google-display-heights.js';
  import { googleBorders } from './google-borders.js';
  import { rangeTSV } from './clipboard-range.js';
  import {
    LEFT, TOP, LIMIT, addr, letters, position, box, inside, selectedPoints, offsets, indexAt,
    mergeIndex, intersectMerges, expandMergedRange, visibleCells, fromTSV, fillPlan, adjacentFillEnd, sheetMatches
  } from './grid-model.js';

  export let enterDown = true;
  export let scrollStep = 80, navKeys = defaultGridNav, realtimeSync = true, overlayEditing = false, focused = false, quickTabColor = '#000000', onfocuspane = null, onrealtimetoggle = () => {}, onstate = () => {}, onoverlay = () => {};
  export let folderName = '', folderEntries = [], activeFolderEntryId = '', loadingEntryId = '';
  export let excelFileKeys = {excelFilePrev:'Alt+Shift+ArrowUp',excelFileNext:'Alt+Shift+ArrowDown',excelFileMark:'Alt+E'};
  export let onopenfolder = () => {}, onselectentry = () => {}, onrefreshfolder = () => {}, onmarkchange = () => {}, onsheetmark = () => {}, onpushsheets = null;
  export let providerFactory = createLocalSheetProvider;
  export let documentId='';
  let book, model=null, info={sheets:[]}, fileName='', sheetId='', status='Chưa mở Excel';
  let orderBackupKey='';
  let providerLoadToken=0;
  let recoveryRecords=[], recoveryDialog;
  function showRecovery(){if(recoveryDialog&&!recoveryDialog.open)recoveryDialog.showModal();}
  function discardRecovery(item){
    if(!window.confirm('Chỉ xóa bản lưu trên máy này sau khi đã đối chiếu và khôi phục xong. Bạn muốn xóa bản này?'))return;
    try{localStorage.removeItem(item.key);recoveryRecords=recoveryRecords.filter(record=>record.key!==item.key);}
    catch(error){status='Không thể xóa bản khôi phục: '+(error?.message||error);}
  }
  function persistDraft(value){
    if(book?.kind!=='google'||!editingAt)return;
    try{book.saveRecoveryDraft({sheetId,sheetName:model?.name||'',address:addr(editingAt.r,editingAt.c),value,original:cellEditValue(cellOf(editingAt.r,editingAt.c),true)});}
    catch(error){status=error.message;syncState='error';syncError=error.message;}
  }
  function clearRecoveryDraft(){try{book?.saveRecoveryDraft?.(null);}catch(error){status=error.message;syncState='error';syncError=error.message;}}
  let auditOpen=false, sortOpen=false, folioOpen=false, missingVolumesOpen=false, printOpen=false, formatSelectionOpen=false, batchTabColorOpen=false, catalogMenuOpen=false;
  let auditQuick=false;
  export function openAuditDialog(quick=false){return openAudit(quick);}
  export function openBatchTabColor(){if(book&&!frozen&&!working&&!tabReason)batchTabColorOpen=true;}
  export function openFormatSelection(){if(book&&!frozen&&!working&&!info.readOnly&&codeTabCount)formatSelectionOpen=true;}
  export function toggleSheetColorById(id,color=quickTabColor){
    if(!id||!book||frozen||working)return;
    const cur=info.sheets.find(s=>s.id===id)?.color||'';
    const next=cur.toUpperCase()===String(color).toUpperCase()?'':color;
    return fire(mutateSheet(id,'color',next,{keepSelection:true,focus:false,report:true}));
  }
  let printBook=null, printDocumentId='';
  async function prepareDuplexPrint(){
    if(!book||book!==printBook||frozen||working||syncInFlight)throw Error('Bảng tính đang bận hoặc đã thay đổi. Hãy thử lại.');
    await syncDraft();await tail;
    if(book!==printBook||dirty||pending>0||book.pendingOps?.length)throw Error('Hãy lưu hoặc đồng bộ tất cả thay đổi trước khi xuất PDF.');
  }
  function openDuplexPrint(){
    catalogMenuOpen=false;
    if(!book||!sheetId||working||frozen||syncInFlight)return;
    printBook=book;printDocumentId=documentId;printOpen=true;
  }
  async function openFolioLookup(){
    catalogMenuOpen=false;
    if(!book||!model||frozen||working)return;
    await syncDraft();await tail;
    folioOpen=true;
  }
  async function restorePreviousSheetOrder(){
    catalogMenuOpen=false;
    if(!book||!sheetId||working||frozen||syncInFlight)return;
    if(tabReason)throw Error(tabReason);
    const currentBook=book,backup=readOrderBackup(localStorage,orderBackupKey);
    await syncDraft();await tail;
    if(book!==currentBook)throw Error('Bảng tính đã thay đổi. Hãy thử lại.');
    const before=await currentBook.info();
    const ids=restoreOrder(backup,before.sheets);
    if(await ask(`Khôi phục thứ tự của ${ids.length} tab như trước lần sắp xếp gần nhất?`,'confirm')===null)return;
    if(book!==currentBook)throw Error('Bảng tính đã thay đổi. Hãy thử lại.');
    await applySheetOrder(ids,{direction:'restore',restoreBackup:backup});
  }
  function openSortDialog(){
    catalogMenuOpen=false;
    if(!book||!sheetId||working||frozen||syncInFlight)return;
    if(tabReason){status=tabReason;return;}
    sortOpen=true;
  }
  async function openAudit(quick=false){
    if(!book||frozen)return;
    await syncDraft();
    await tail;
    auditQuick=quick;auditOpen=true;
  }
  async function jumpToAuditIssue(target){
    auditOpen=false;
    await tick();
    try{await goToLocation({sheetId:target.sheetId,cell:target.address});}
    catch(error){brief(error);}
  }
  async function highlightAuditIssues(targets,markTabRed=false){
    if(!book||frozen||working||syncInFlight)throw Error('Bảng tính đang bận hoặc đang đồng bộ. Hãy thử lại.');
    if(info.readOnly)throw Error('Workbook có chữ ký số và đang ở chế độ chỉ đọc.');
    if(!Array.isArray(targets)||!targets.length)return {tabMarked:false};
    const batches=targets
      .filter(t=>t?.sheetId&&Array.isArray(t.changes)&&t.changes.length>0)
      .map(t=>({id:t.sheetId,changes:t.changes}));
    if(!batches.length)return {tabMarked:false};
    const currentBook=book;
    const canMarkTab=Boolean(markTabRed&&!info.structLocked);
    working=true;pending++;
    try{
      await syncDraft();
      await tail;
      if(book!==currentBook||syncInFlight)throw Error('Bảng đang đồng bộ hoặc đã thay đổi. Hãy thử lại.');
      frozen=true;
      await serial(async()=>{
        let chunk=[],chunkCount=0;
        for(const b of batches){
          if(b.changes.length>LIMIT){
            if(chunk.length){state(await currentBook.editMany(chunk));chunk=[];chunkCount=0;}
            for(let i=0;i<b.changes.length;i+=LIMIT){
              state(await currentBook.editMany([{id:b.id,changes:b.changes.slice(i,i+LIMIT)}]));
            }
            continue;
          }
          if(chunkCount+b.changes.length>LIMIT){
            state(await currentBook.editMany(chunk));
            chunk=[];chunkCount=0;
          }
          chunk.push(b);
          chunkCount+=b.changes.length;
        }
        if(chunk.length)state(await currentBook.editMany(chunk));
        if(canMarkTab){
          for(const b of batches){
            const sh=info.sheets.find(s=>s.id===b.id);
            if(sh&&String(sh.color||'').toUpperCase()!=='#FF0000'){
              state(await currentBook.sheetAction(b.id,'color','#FF0000'));
            }
          }
          info=await currentBook.info();
        }
        hits=[];queryVersion++;
        if(sheetId)model=await currentBook.sheet(sheetId);
      });
      const totalCells=batches.reduce((sum,b)=>sum+b.changes.length,0);
      status=`Đã bôi đỏ ${totalCells} ô lỗi trên ${batches.length} sheet${canMarkTab?' và đổi màu tab đỏ':''}. `+
        (currentBook.kind==='google'
          ?(realtimeSync?'Đang đồng bộ Google Sheets.':'Nhấn Ctrl+S để lưu Google Sheets.')
          :'Ctrl+Z để hoàn tác; Ctrl+S để lưu.');
      return {tabMarked:canMarkTab};
    }finally{
      working=false;pending--;frozen=false;
    }
  }
  async function renumberAuditStt(targetIds,onProgress=null){
    if(!book||frozen||working||syncInFlight)throw Error('Bảng tính đang bận hoặc đang đồng bộ. Hãy thử lại.');
    if(info.readOnly)throw Error('Workbook có chữ ký số và đang ở chế độ chỉ đọc.');
    const ids=(Array.isArray(targetIds)?targetIds:[])
      .filter(id=>{const s=info.sheets.find(x=>x.id===id&&x.visible!==false);return s&&isCatalogCodeTab(s.name);});
    if(!ids.length)return {updatedSheetCount:0,updatedCellCount:0,processedIds:[],warnings:[]};
    const currentBook=book;
    working=true;pending++;
    try{
      await syncDraft();
      await tail;
      if(book!==currentBook||syncInFlight)throw Error('Bảng đang đồng bộ hoặc đã thay đổi. Hãy thử lại.');
      if(currentBook.kind==='google'&&dirty)throw Error('Hãy đồng bộ các thay đổi Google Sheets trước khi đánh lại STT hàng loạt.');
      frozen=true;
      let res={updatedSheetCount:0,updatedCellCount:0,warnings:[]};
      await serial(async()=>{
        remember();
        if(currentBook.kind==='google'){
          res=await currentBook.renumberSttMany(ids,onProgress);
          state(res);
        }else{
          const batches=[];
          const warnings=[];
          for(let i=0;i<ids.length;i++){
            const id=ids[i];
            const meta=info.sheets.find(s=>s.id===id);
            onProgress?.({phase:'read',current:i+1,total:ids.length,name:meta?.name||''});
            const sh=id===sheetId&&model?model:await currentBook.sheet(id);
            if(sh.protected){warnings.push(`${sh.name}: đang được bảo vệ, bỏ qua.`);continue;}
            const changes=buildSttRenumberChanges(sh);
            if(changes.length)batches.push({id,changes});
          }
          let chunk=[],chunkCount=0,cellCount=0;
          for(const b of batches){
            if(chunkCount+b.changes.length>LIMIT&&chunk.length){
              state(await currentBook.editMany(chunk));chunk=[];chunkCount=0;
            }
            chunk.push(b);chunkCount+=b.changes.length;cellCount+=b.changes.length;
          }
          if(chunk.length)state(await currentBook.editMany(chunk));
          res={updatedSheetCount:batches.length,updatedCellCount:cellCount,warnings};
        }
        hits=[];queryVersion++;
        if(sheetId)model=await currentBook.sheet(sheetId);
      });
      status=`Đã đánh lại STT (Cột A) cho ${res.updatedSheetCount} sheet có số (${res.updatedCellCount} ô). `+
        (currentBook.kind==='google'?'Đã cập nhật Google Sheets.':'Ctrl+Z để hoàn tác; Ctrl+S để lưu.');
      return {...res,processedIds:ids};
    }catch(error){brief(error);throw error;}
    finally{working=false;pending--;frozen=false;}
  }
  async function clearAuditCellFills(targetIds,options={},onProgress=null){
    if(!book||frozen||working||syncInFlight)throw Error('Bảng tính đang bận hoặc đang đồng bộ. Hãy thử lại.');
    if(info.readOnly)throw Error('Workbook có chữ ký số và đang ở chế độ chỉ đọc.');
    const ids=[...new Set((Array.isArray(targetIds)?targetIds:[]).filter(id=>info.sheets.some(x=>x.id===id&&x.visible!==false)))];
    if(!ids.length)return {updatedSheetCount:0,clearedCellCount:0,warnings:[]};
    const mode=options?.mode==='all'?'all':'red';
    const currentBook=book;
    working=true;pending++;
    try{
      await syncDraft();
      await tail;
      if(book!==currentBook||syncInFlight)throw Error('Bảng đang đồng bộ hoặc đã thay đổi. Hãy thử lại.');
      if(currentBook.kind==='google'&&!(await flushGooglePendingForFormat(currentBook))){
        throw Error('Hãy đồng bộ các thay đổi Google Sheets trước khi bỏ màu ô hàng loạt.');
      }
      frozen=true;
      let res={updatedSheetCount:0,clearedCellCount:0,warnings:[]};
      await serial(async()=>{
        remember();
        const batches=[];
        const warnings=[];
        for(let i=0;i<ids.length;i++){
          const id=ids[i];
          const meta=info.sheets.find(s=>s.id===id);
          onProgress?.({phase:'read',current:i+1,total:ids.length,name:meta?.name||''});
          const sh=id===sheetId&&model?model:await currentBook.sheet(id);
          if(sh.protected){warnings.push(`${sh.name}: đang được bảo vệ, bỏ qua.`);continue;}
          const changes=buildClearFillChanges(sh,{mode,columns:options?.columns||null});
          if(changes.length)batches.push({id,changes});
        }
        let chunk=[],chunkCount=0,cellCount=0;
        for(let i=0;i<batches.length;i++){
          const b=batches[i];
          if(chunkCount+b.changes.length>LIMIT&&chunk.length){
            state(await currentBook.editMany(chunk));chunk=[];chunkCount=0;
          }
          chunk.push(b);chunkCount+=b.changes.length;cellCount+=b.changes.length;
        }
        if(chunk.length){
          onProgress?.({phase:'write',current:batches.length,total:batches.length,name:''});
          state(await currentBook.editMany(chunk));
        }
        if(currentBook.kind==='google'&&batches.length&&realtimeSync&&!sortConflict&&typeof currentBook.flushRemote==='function'){
          const flushed=await currentBook.flushRemote();
          state(flushed);
          lastSyncAt=formatClock();
          syncState=currentBook.recoveryWarning?'error':'synced';
          syncError=currentBook.recoveryWarning||'';
        }
        res={updatedSheetCount:batches.length,clearedCellCount:cellCount,warnings};
        hits=[];queryVersion++;
        if(sheetId)model=await currentBook.sheet(sheetId);
      });
      const label=mode==='red'?'ô màu đỏ lỗi':'tất cả màu nền ô';
      status=res.clearedCellCount>0
        ?`Đã bỏ ${label} tại ${res.clearedCellCount} ô trên ${res.updatedSheetCount} sheet. `+(currentBook.kind==='google'?'Đã cập nhật Google Sheets.':'Ctrl+Z để hoàn tác; Ctrl+S để lưu.')
        :`Không tìm thấy ${label} trong các tab đã chọn.`;
      return res;
    }catch(error){brief(error);throw error;}
    finally{working=false;pending--;frozen=false;}
  }
  async function setAuditColumnsVisible(targetIds,cols,visible,onProgress=null){
    if(!book||frozen||working||syncInFlight)throw Error('Bảng tính đang bận hoặc đang đồng bộ. Hãy thử lại.');
    if(info.readOnly)throw Error('Workbook có chữ ký số và đang ở chế độ chỉ đọc.');
    const validCols=[...new Set((Array.isArray(cols)?cols:[]).map(Number).filter(c=>Number.isInteger(c)&&c>=1&&c<=512))];
    const ids=[...new Set((Array.isArray(targetIds)?targetIds:[]).filter(id=>info.sheets.some(x=>x.id===id&&x.visible!==false)))];
    if(!ids.length||!validCols.length)return {updatedSheetCount:0,updatedColumnCount:0,updatedSheets:[],warnings:[]};
    const show=Boolean(visible);
    const currentBook=book;
    working=true;pending++;
    try{
      await syncDraft();
      await tail;
      if(book!==currentBook||syncInFlight)throw Error('Bảng đang đồng bộ hoặc đã thay đổi. Hãy thử lại.');
      if(currentBook.kind==='google'&&dirty)throw Error('Hãy đồng bộ các thay đổi Google Sheets trước khi ẩn/hiện cột hàng loạt.');
      frozen=true;
      let res={updatedSheetCount:0,updatedColumnCount:0,updatedSheets:[],warnings:[]};
      await serial(async()=>{
        remember();
        res=await currentBook.setColumnsVisibleMany(ids,validCols,show,onProgress);
        state(res);
        if(currentBook.kind==='google'&&show&&sheetId&&(res.updatedSheets||[]).includes(sheetId)){
          await currentBook.refreshSheetFromRemote?.(sheetId);
        }
        hits=[];queryVersion++;
        if(sheetId)model=await currentBook.sheet(sheetId);
      });
      const colLabel=validCols.map(c=>letters(c)).join(', ');
      status=`Đã ${show?'hiện':'ẩn'} cột ${colLabel} trên ${res.updatedSheetCount??0} sheet. `+
        (currentBook.kind==='google'?'Đã cập nhật Google Sheets.':'Ctrl+Z để hoàn tác; Ctrl+S để lưu.');
      return res;
    }catch(error){brief(error);throw error;}
    finally{working=false;pending--;frozen=false;}
  }
  async function applySheetOrder(orderedIds, meta = {}){
    catalogMenuOpen=false;
    if(!book||!sheetId||working||frozen||syncInFlight)return;
    if(tabReason){status=tabReason;return;}
    const currentBook=book;
    working=true;pending++;
    try{
      await syncDraft();
      await tail;
      if(book!==currentBook||syncInFlight)throw Error('Bảng đang đồng bộ hoặc đã thay đổi. Hãy thử lại.');
      frozen=true;
      await serial(async()=>{
        const before=await currentBook.info();
        const beforeTabs=before.sheets.filter(s=>s.visible!==false&&s.worksheet!==false);
        const visibleBefore=beforeTabs.map(s=>s.id);
        if(meta.restoreBackup)restoreOrder(meta.restoreBackup,before.sheets);
        const backup=meta.restoreBackup?null:createOrderBackup(beforeTabs,orderedIds);
        if(orderedIds.length===visibleBefore.length&&orderedIds.every((id,index)=>id===visibleBefore[index])){
          status='Các tab đã theo thứ tự này.';
          return;
        }
        remember();
        state(await currentBook.sheetAction(sheetId,'sort',orderedIds));
        const backedUp=!backup||writeOrderBackup(localStorage,orderBackupKey,backup);
        info=await currentBook.info();
        await setSheet(sheetId);
        hits=[];queryVersion++;
        const label=meta.direction==='restore'?'khôi phục thứ tự cũ':meta.direction==='desc'?'giảm dần':meta.direction==='reverse'?'đảo ngược':meta.direction==='custom'?'theo thứ tự tùy chỉnh':'chuẩn mục lục';
        status=`Đã sắp xếp tab (${label}). `+
          (currentBook.kind==='google'&&realtimeSync?'Đang đồng bộ Google Sheets.':'Nhấn Ctrl+S để lưu.')+
          (!backedUp?' Không lưu được bản sao thứ tự cũ trên máy.':'');
      });
      focusGrid();
    }catch(error){brief(error);throw error;}
    finally{working=false;pending--;frozen=false;}
  }
  async function sortSheets(direction){
    if(!book)return;
    const before=await book.info();
    const ids=sortCatalogSheetIds(before.sheets,{direction,textPlacement:'start'});
    return applySheetOrder(ids,{direction,textPlacement:'start'}).catch(()=>{});
  }
  let dirty=false, canUndo=false, canRedo=false, pending=0, frozen=false, tools=true;
  let cell={r:1,c:1}, anchor=cell, extras=[], region=box(cell,cell), selected={}, draft='', editMode='';
  let selectionMode='cells';
  let editingAt=null, input, bar, port, formatBar, dialogs, fileTabs;
  export function findExcelFile(){fileTabs?.openFinder();}
  export function toggleActiveExcelMark(){return fileTabs?.toggleActiveMark()??null;}
  export function ensureActiveExcelMarked(markId='done'){return fileTabs?.ensureActiveMarked(markId)??null;}
  export function clearAllExcelMarks(){fileTabs?.clearAllSavedMarks?.();}
  export function stepActiveSheet(delta){return fire(stepSheet(delta));}
  export function toggleActiveSheetColor(color='#000000',{report=true}={}){
    if(!sheetId||!book){status='Chưa mở bảng Excel hoặc Google Sheets.';return;}
    if(frozen||working)return;
    const cur=info.sheets.find(s=>s.id===sheetId)?.color||'';
    const next=cur.toUpperCase()===String(color).toUpperCase()?'':color;
    return fire(mutateSheet(sheetId,'color',next,{keepSelection:true,focus:true,report}));
  }
  export function clearActiveSheetColor(){
    if(!sheetId||!book){status='Chưa mở bảng Excel hoặc Google Sheets.';return;}
    if(frozen||working)return;
    return fire(mutateSheet(sheetId,'color','',{keepSelection:true,focus:true}));
  }
  export function toggleActiveCellFill(color='#FFFF00'){
    if(!ready())return;
    const cur=selected.style?.fill||'';
    const next=cur.toUpperCase()===String(color).toUpperCase()?'':color;
    const label=addr(cell.r,cell.c);
    fire((async()=>{
      await syncDraft();
      await queueEdit(sheetId,points().map(p=>({...p,format:{fill:next}})));
      status=(next?'Đã tô màu ô ':'Đã xóa màu ô ')+label+'.';
    })());
  }
  export function clearActiveCellFill(){
    if(!ready())return;
    const label=addr(cell.r,cell.c);
    fire((async()=>{
      await syncDraft();
      await queueEdit(sheetId,points().map(p=>({...p,format:{fill:''}})));
      status='Đã xóa màu ô '+label+'.';
    })());
  }
  export async function toggleCellFillAt(target,color='#FFFF00'){
    const snapshot={model,sheetId,workbook:book,editable:!!book&&!!model&&!frozen&&!pending&&!editMode&&!info.readOnly&&!model?.protected};
    const change=planOverlayMark(target,snapshot,color),sid=target.sheetId,key=target.address;
    await syncDraft();
    await queueEdit(sid,[change]);
    status=(change.format.fill?'Đã tô màu ô ':'Đã xóa màu ô ')+key+'.';
    return {model,sheetId,workbook:book};
  }
  export function countActiveSheetRecords(startRow=5){return model?countSheetRecordsFromRow(model.cells,startRow):0;}
  export async function collectMarkedSheets(startRow=5){
    if(!book)return [];
    await syncDraft();
    const marked=info.sheets.filter(s=>s.visible!==false&&!!s.color);
    const out=[];
    for(const s of marked){
      const sh=s.id===sheetId&&model?model:await book.sheet(s.id);
      out.push({sheetId:s.id,name:s.name,color:s.color,vbCount:countSheetRecordsFromRow(sh?.cells,startRow)});
    }
    return out;
  }
  let zoom=1, width=0, height=0, sx=0, sy=0;
  const zoomPresets=[25,50,75,90,100,125,200,500];
  let wrapModes=new Map();
  $: currentWrapMode=selected.style?.wrap?'wrap':(wrapModes.get(sheetId+':'+addr(cell.r,cell.c))||'clip');
  let fontChoice='Calibri', fontSize='11';
  let views=new Map(), tail=Promise.resolve(), mergeTable=[], drag=null, fillEnd=0;
  let askLabel='', askValue='', askKind='', settle, asking=false, modal='', query='', replacement='', scope='sheet';
  let matchCase=false,whole=false,hits=[],hitIndex=-1,findInfo='',matchSheet=0,working=false,queryVersion=0;
  let resizeDrag=null, resizeGuide=null, moveDrag=null, moveGuide=null, fixedRows=new Map(), gridFrame=0, dragPoint=null, fillCopyKey=false;
  let searchRegion,searchId, moreFor='';
  let tabForm='',tabValue='',tabError='';
  const tabPalette=[['Đen','#000000'],['Đỏ','#FF0000'],['Cam','#FF9900'],['Vàng','#FFFF00'],['Xanh lá','#00B050'],['Xanh dương','#0070C0'],['Tím','#7030A0'],['Hồng','#FF66A6'],['Xám','#A6A6A6']];
  $: menuSheet=info.sheets.find(s=>s.id===moreFor);
  $: tabReason=info.readOnly?'Workbook có chữ ký số và đang ở chế độ chỉ đọc.':info.structLocked?'Cấu trúc workbook đang được bảo vệ.':'';
  let rowError='', axisMenu=null;
  let noteOpen=false, noteTarget=null, noteDraft='', noteBusy=false, noteError='';
  let commentsOpen=false, comments=[], commentsLoading=false, commentsError='';
  let commentsRevision=0, commentsRequest=0;
  let pinnedCommentIds=readCommentPins(localStorage);
  $: pinnedCells=pinnedCommentsByCell(comments,pinnedCommentIds,sheetId,model?.name);
  function togglePin(id){
    pinnedCommentIds=toggleCommentPin(pinnedCommentIds,id);
    try{localStorage.setItem(COMMENT_PINS_KEY,JSON.stringify([...pinnedCommentIds]));}
    catch{status='Không thể ghi nhớ trạng thái ghim trên máy này.';}
  }
  let hoverNote=null;
  let syncState='idle', syncError='', sortConflict=false, lastSyncAt='', syncInFlight=false, pushTimer=null, pollTimer=null, pollDelay=5000, pollTicks=0;
  $: isGoogleBook=book?.kind==='google';
  $: if(!isGoogleBook){stopRealtimeTimers();syncState='idle';syncError='';lastSyncAt='';}
  $: if(isGoogleBook&&realtimeSync&&dirty&&!editMode&&!frozen&&!working&&!sortConflict){scheduleAutoPush();}
  $: if(isGoogleBook&&realtimeSync){ensurePollScheduled();}else{clearPollTimer();}
  $: if(!model||frozen){axisMenu=null;hoverNote=null;}
  $: commentCells=new Set(
    (comments||[])
      .filter(c=>!c.resolved&&c.cell&&(!c.sheet||c.sheet.trim().toLowerCase()===String(model?.name||'').trim().toLowerCase()))
      .map(c=>c.cell.toUpperCase())
  );
  $: openCommentCount=(comments||[]).filter(c=>!c.resolved).length;
  // Old Drive comments have a text tag rather than a real Sheets cell anchor.
  // Keep them in the panel but don't present them as native Sheets tab counts.
  $: commentCounts=countSheetComments(info.sheets,isGoogleBook?comments.filter(c=>String(c.id||'').startsWith('sheets:')):comments);
  $: rowReason=info.readOnly?'Workbook có chữ ký số và đang ở chế độ chỉ đọc.':
    model?.protected?'Sheet đang được bảo vệ.':
    selectionMode==='columns'||selectionMode==='sheet'||extras.length?'Chọn một ô hoặc các hàng liền nhau bằng số hàng ở mép trái để chèn hoặc xóa.':'';
  $: colReason=info.readOnly?'Workbook có chữ ký số và đang ở chế độ chỉ đọc.':
    model?.protected?'Sheet đang được bảo vệ.':
    selectionMode==='rows'||selectionMode==='sheet'||extras.length?'Chọn một ô hoặc các cột liền nhau bằng tên cột ở mép trên để chèn hoặc xóa.':'';
  const cellOf=(r,c)=>model?.cells[addr(r,c)]||{};
  const empty={cells:[],rows:[],cols:[]};
  const clamp=(v,min,max)=>Math.max(min,Math.min(max,v));

  $: region=selectionMode==='sheet' ? {r1:1,c1:1,r2:nr,c2:nc}
    : selectionMode==='rows' ? {r1:Math.min(anchor.r,cell.r),c1:1,r2:Math.max(anchor.r,cell.r),c2:nc}
    : selectionMode==='columns' ? {r1:1,c1:Math.min(anchor.c,cell.c),r2:nr,c2:Math.max(anchor.c,cell.c)}
    : (cell.r===anchor.r&&cell.c===anchor.c ? box(anchor,cell) : expandMergedRange(box(anchor,cell),mergeTable,nr,nc));
  $: extraKeys=new Set(extras.map(p=>addr(p.r,p.c)));
  $: selected=model?.cells[addr(cell.r,cell.c)]||{};
  $: if(!editMode) draft=cellEditValue(selected,isGoogleBook);
  $: fontChoice=selected.style?.font||'Calibri';
  $: fontSize=String(selected.style?.size||11);
  $: nr=Math.min(100000,Math.max(1,model?.maxRow||1));
  $: nc=Math.min(512,Math.max(1,model?.maxCol||1));
  $: hiddenSpans=model?hiddenColSpans(nc,model.widths):[];
  $: allHidden=model?allHiddenCols(nc,model.widths):[];
  $: adjacentHidden=model?adjacentHiddenCols(nc,model.widths,region.c1,region.c2):[];
  $: canHideSelectedCols=model?canHideCols(nc,model.widths,Array.from({length:region.c2-region.c1+1},(_,i)=>region.c1+i)):false;
  $: scale=zoom;
  $: xs=offsets(nc,model?.widths,80,scale);
  let heightLayout, heightModel, heightScale, heightAuto, heightKind, autoExpandRows=false, ys=new Float64Array(2);
  $: configureHeights(model,nr,scale,autoExpandRows,book?.kind);
  $: mergeTable=mergeIndex(model?.merges);
  $: intersectingMerges=model?intersectMerges(mergeTable,region.r1,region.r2,region.c1,region.c2):[];
  $: exactMerged=intersectingMerges.length===1&&intersectingMerges[0].r1===region.r1&&intersectingMerges[0].c1===region.c1&&intersectingMerges[0].r2===region.r2&&intersectingMerges[0].c2===region.c2;
  $: canMerge=!!model&&!frozen&&!info.readOnly&&!model.protected&&selectionMode==='cells'&&!extras.length&&(region.r2>region.r1||region.c2>region.c1)&&!exactMerged;
  $: canUnmerge=!!model&&!frozen&&!info.readOnly&&!model.protected&&!extras.length&&intersectingMerges.length>0;
  $: outline=selectionMode==='cells' && region.r1===region.r2 && region.c1===region.c2
    ? expandMergedRange(region,mergeTable,nr,nc) : region;
  $: view=model?visibleCells(xs,ys,mergeTable,sx,sy,width,height):empty;
  $: sheetOptions=sheetMatches(info.sheets,query);
  $: codeTabCount=(info.sheets||[]).filter(s=>isCatalogCodeTab(s.name)).length;
  $: onstate({dirty:dirty||pending>0||!!editMode&&draft!==String(selected.raw??''),sheet:model?.name||'',cell:model?addr(cell.r,cell.c):'',status,canUndo,canRedo,editing:!!editMode,sheetIndex:info.sheets.findIndex(s=>s.id===sheetId),sheetCount:info.sheets.length,sheets:info.sheets,commentCounts,sheetId,frozen,canReorderSheets:!info.readOnly&&!info.structLocked});
  $: onoverlay({model, sheetId, workbook:book, editable:!!book&&!!model&&!frozen&&!pending&&!editMode&&!info.readOnly&&!model?.protected});
  $: editBox=editMode==='cell' ? editRect(cell,mergeTable,xs,ys) : '';
  $: activeIndex=info.sheets.findIndex(s=>s.id===sheetId);
  function topAnchor(axis,top){
    const r=indexAt(axis,top), h=axis[r]-axis[r-1];
    return {r, fraction:h?clamp((top-axis[r-1])/h,0,1):0};
  }
  function anchorOffset(axis,at){
    if(!at) return 0;
    const r=Math.min(at.r,axis.length-1);
    return axis[r-1]+(axis[r]-axis[r-1])*at.fraction;
  }
  function installHeights(next,at){
    const dest=anchorOffset(next,at);
    const before=port?.scrollTop??sy;
    ys=next;sy=before;
    tick().then(()=>{
      // Apply after the scrollable surface has its new height. A later
      // navigation or batch of measurements takes precedence.
      if(port && ys===next && Math.abs(port.scrollTop-before)<1){
        port.scrollTop=dest;sy=port.scrollTop;
      }
    });
  }
  function configureHeights(sheet, rows, factor, auto, kind){
    if (heightModel === sheet && heightScale === factor && heightAuto===auto && heightKind===kind && heightLayout.base.length === rows+1) return;
    if (kind!=='google' && sheet && heightModel && heightModel.id===sheet.id && heightScale===factor && heightAuto===auto && heightKind===kind && heightLayout.base.length===rows+1 &&
        JSON.stringify(heightModel.widths)===JSON.stringify(sheet.widths) &&
        JSON.stringify(heightModel.heights)===JSON.stringify(sheet.heights) &&
        JSON.stringify(heightModel.merges)===JSON.stringify(sheet.merges)) {
      let changed=false;
      for (const key of heightLayout.cells.keys()) {
        const address=key.startsWith('dc-')?key.slice(3):key;
        const before=heightModel.cells?.[address],after=sheet.cells?.[address];
        if (JSON.stringify([before?.text,before?.style])!==JSON.stringify([after?.text,after?.style])) {
          heightLayout.cells.delete(key);changed=true;
        }
      }
      heightModel=sheet;
      if(changed)installHeights(heightLayout.offsets(),topAnchor(ys,port?.scrollTop??sy));
      return;
    }
    const at=heightModel && heightModel.id===sheet?.id ? topAnchor(ys,port?.scrollTop??sy) : null;
    heightModel=sheet; heightScale=factor; heightAuto=auto; heightKind=kind;
    const fixed=fixedDisplayRows(sheet?.heights,fixedRows.get(sheet?.id));
    heightLayout=new DisplayHeights(rows,sheet?.heights,factor,fixed);
    if(kind==='google' && sheet)measureGoogleRows(sheet,heightLayout,factor,document.createElement('canvas').getContext('2d'));
    installHeights(heightLayout.offsets(),at);
  }
  afterUpdate(()=>{
    if(!autoExpandRows || !port || !model || !heightLayout) return;
    const cells=port.querySelectorAll('.cell-value');
    let changed=false;
    for(const label of cells){
      const node=label.parentElement;
      // The inner span is never flex-shrunk. It is laid out by the actual
      // WebView using the same font, width, zoom and wrapping as the user sees.
      const required=label.getBoundingClientRect().height+5; // 2px per edge + bottom rule
      if(heightLayout.measure(node.id,Number(node.getAttribute('aria-rowindex')),Number(node.dataset.endrow),required)) changed=true;
    }
    if(!changed) return;
    installHeights(heightLayout.offsets(),topAnchor(ys,port.scrollTop));
  });

  function editRect(p,mt,xx,yy){
    const m=intersectMerges(mt,p.r,p.r,p.c,p.c)[0]||{r1:p.r,r2:p.r,c1:p.c,c2:p.c};
    return rect(m.r1,m.c1,m.r2,m.c2,xx,yy);
  }
  function rect(r,c,r2,c2,xx,yy){
    return 'left:'+(LEFT+xx[c-1])+'px;top:'+(TOP+yy[r-1])+'px;width:'+(xx[Math.min(xx.length-1,c2)]-xx[c-1])+'px;height:'+(yy[Math.min(yy.length-1,r2)]-yy[r-1])+'px;';
  }
  function styles(s={},factor=1,mode='',hasText=false){
    const hex=x=>/^#[0-9a-f]{6}$/i.test(x||'')?x:'';
    const family=String(s.font||'Calibri').replace(/[^\p{L}\p{N} _-]/gu,'').slice(0,100);
    const align=['left','center','right'].includes(s.align)?s.align:'left';
    const bg=hex(s.fill)||(hasText?'white':'transparent');
    const wrapCss=mode==='overflow'?'white-space:pre;overflow:visible;':mode==='clip'?'white-space:pre;overflow:hidden;':'white-space:pre-wrap;overflow:hidden;';
    return 'font-family:"'+family+'",Arial,sans-serif;font-size:'+clamp((s.size||11)*4/3*factor,4,200)+'px;'+
      (s.bold?'font-weight:700;':'')+(s.italic?'font-style:italic;':'')+(s.underline?'text-decoration:underline;':'')+
      'color:'+(hex(s.color)||'#222e3c')+';background-color:'+bg+';text-align:'+align+';'+
      'justify-content:'+({top:'flex-start',center:'center',bottom:'flex-end'}[s.valign]||'center')+';'+wrapCss+googleBorders(s.borders);
  }
  function brief(err){status=err?.message||String(err);findInfo=status;}
  function fire(task){Promise.resolve(task).catch(brief);}
  function serial(fn){const op=tail.then(fn);tail=op.catch(brief);return op;}
  function state(s){if(!s)return;dirty=!!s.dirty;canUndo=!!s.canUndo;canRedo=!!s.canRedo;}
  function ready(){if(!model||frozen) return false;if(info.readOnly||model.protected){status='Workbook hoặc sheet đang ở chế độ chỉ đọc.';return false;}return true;}
  function syncDraft(){if(!editMode)return Promise.resolve();return commitEdit();}
  function remember(){if(model)views.set(sheetId,{cell,anchor,extras,selectionMode,zoom,sx:port?.scrollLeft||0,top:topAnchor(ys,port?.scrollTop||0)});}
  async function setSheet(id,loaded,restore=true){
    const next=loaded||await book.sheet(id);
    model=next;sheetId=id;editMode='';editingAt=null;
    if(next.color)info={...info,sheets:info.sheets.map(s=>s.id===id?{...s,color:next.color}:s)};
    const v=(restore&&views.get(id))||{};
    const inBounds=p=>({r:clamp(p.r,1,next.maxRow),c:clamp(p.c,1,next.maxCol)});
    const fallbackCell={r:1,c:firstVisibleCol(next.maxCol,next.widths,1)};
    cell=inBounds(v.cell||fallbackCell);anchor=inBounds(v.anchor||cell);extras=(v.extras||[]).filter(p=>p.r<=next.maxRow&&p.c<=next.maxCol);
    selectionMode=v.selectionMode||'cells';zoom=v.zoom||1;
    await tick();if(port){port.scrollLeft=v.sx||0;port.scrollTop=anchorOffset(ys,v.top);sy=port.scrollTop;}status=next.name;
  }
  export async function load(bytes,name,documentKey='') {
    return loadProvider(assertSheetProvider(providerFactory()),name,bytes,{documentKey});
  }
  export async function loadProvider(provider,name,source=undefined,options={}) {
    await tail;
    if(options.signal?.aborted)throw Error('Đã hủy khôi phục Google Sheets.');
    const candidate=assertSheetProvider(provider);
    const token=++providerLoadToken;
    const abort=()=>{if(token===providerLoadToken){providerLoadToken++;frozen=false;}candidate.close();};
    options.signal?.addEventListener('abort',abort,{once:true});
    frozen=true;
    try{
      const data=source!==undefined?await candidate.open(source):await candidate.info();
      if(options.signal?.aborted||token!==providerLoadToken)throw Error('Đã hủy khôi phục Google Sheets.');
      const id=data.active||data.sheets[0]?.id;
      if(!id)throw Error('Workbook không có sheet hiển thị.');
      const first=await candidate.sheet(id);
      if(options.signal?.aborted||token!==providerLoadToken)throw Error('Đã hủy khôi phục Google Sheets.');
      options.onReady?.();
      options.signal?.removeEventListener('abort',abort);
      const old=book;book=candidate;info=data;views=new Map();fixedRows=new Map();wrapModes=new Map();fileName=name;state({});
      orderBackupKey=candidate.kind==='google'&&candidate.spreadsheetId?'google:'+candidate.spreadsheetId:options.documentKey?'file:'+options.documentKey:'';
      recoveryRecords=candidate.previousRecovery||[];
      stopRealtimeTimers();syncState=candidate.kind==='google'?'synced':'idle';syncError='';sortConflict=false;lastSyncAt='';pollDelay=5000;pollTicks=0;
      comments=[];commentsError='';noteOpen=false;commentsOpen=false;hoverNote=null;
      await setSheet(id,first,false);old?.close();hits=[];
      if(recoveryRecords.length)await tick().then(showRecovery);
      fire(loadComments(true));
      return true;
    }catch(e){if(book!==candidate)candidate.close();throw e;}finally{options.signal?.removeEventListener('abort',abort);if(token===providerLoadToken)frozen=false;}
  }
  export function getSnapshot(){
    return model?{
      fileName,sheetId,sheetName:model.name,providerKind:book?.kind||'local',
      sheets:info.sheets.map(s=>({id:s.id,name:s.name})),
      cell:{...cell,address:addr(cell.r,cell.c)},
      region:{...region},selectionMode,maxRow:model.maxRow,maxCol:model.maxCol,
      dirty:hasPendingChanges(),readOnly:!!(info.readOnly||model.protected)
    }:null;
  }
  export async function readSheetData(targetSheetId=sheetId){
    if(!book)return null;
    await syncDraft();
    const id=targetSheetId||sheetId;
    if(!id||!info.sheets.some(s=>s.id===id))throw Error('Không tìm thấy sheet yêu cầu.');
    const sh=id===sheetId&&model?model:await book.sheet(id);
    return {id:sh.id||id,name:sh.name,maxRow:sh.maxRow,maxCol:sh.maxCol,cells:structuredClone(sh.cells),merges:structuredClone(sh.merges||[])};
  }
  export async function applyCellEdits(changes,targetSheetId=sheetId){
    if(!ready())throw Error('Workbook hoặc sheet đang bận hoặc chỉ đọc.');
    const id=targetSheetId||sheetId;
    if(!info.sheets.some(s=>s.id===id))throw Error('Không tìm thấy sheet đích.');
    if(!Array.isArray(changes)||!changes.length)return {updated:0};
    await syncDraft();
    await queueEdit(id,changes);
    return {updated:changes.length,sheetId:id};
  }
  export async function exportBytes(){
    if(!book||frozen) throw Error('Chưa có Excel sẵn sàng lưu.');
    await syncDraft();await tail;
    if(editMode)throw Error('Cần nhận hoặc hủy nội dung ô đang sửa trước khi lưu.');
    frozen=true;try{return await book.exportBytes(sheetId);}catch(e){frozen=false;throw e;}
  }
  export async function saveRemote(){
    if(!book||frozen||typeof book.saveRemote!=='function')throw Error('Bảng tính hiện tại không hỗ trợ lưu trực tuyến.');
    await syncDraft();await tail;
    if(editMode)throw Error('Cần nhận hoặc hủy nội dung ô đang sửa trước khi lưu.');
    frozen=true;
    try{
      const result=await book.saveRemote();
      state(await book.markSaved(false));
      status=book.recoveryWarning||'Đã lưu lên Google Sheets: '+fileName;
      return result;
    }catch(error){
      if(error?.code==='STALE_SORT'){sortConflict=true;syncState='error';syncError=error.message;}
      throw error;
    }finally{frozen=false;}
  }
  export async function exportSheetsForPush(mode='active',overrideName='',selectedIds=[]){
    if(!book||frozen)throw Error('Chưa có bảng tính nào đang mở để đẩy lên Google Sheets.');
    await syncDraft();await tail;
    if(editMode)throw Error('Cần nhận hoặc hủy nội dung ô đang sửa trước khi đẩy.');
    const targets=selectPushTargetSheets(info.sheets,{mode,activeId:sheetId,selectedIds});
    if(!targets.length)throw Error(mode==='selected'?'Hãy chọn ít nhất 1 sheet để đẩy lên Google Sheets.':'Không tìm thấy sheet để đẩy.');
    const out=[];
    for(const s of targets){
      const sh=s.id===sheetId&&model?model:await book.sheet(s.id);
      const tabName=mode==='active'&&String(overrideName||'').trim()?String(overrideName).trim():sh.name;
      out.push({
        name:tabName,
        color:sh.color||s.color||'',
        maxRow:Math.max(1,sh.maxRow||1),
        maxCol:Math.max(1,sh.maxCol||1),
        cells:structuredClone(sh.cells||{}),
        widths:{...(sh.widths||{})},
        heights:{...(sh.heights||{})},
        merges:structuredClone(sh.merges||[])
      });
    }
    return out;
  }
  export function getActiveGid(){
    if(!book||book.kind!=='google')return null;
    if(typeof sheetId==='string'&&sheetId.startsWith('gid:')){
      const n=Number(sheetId.slice(4));
      if(Number.isInteger(n))return n;
    }
    const found=book.sheets?.find?.(s=>s.id===sheetId);
    return Number.isInteger(found?.gid)?found.gid:null;
  }
  export async function markSaved(keepHistory=false,name=fileName){state(await book.markSaved(keepHistory));fileName=name;status='Đã lưu '+fileName;}
  export function finishExport(){frozen=false;}
  export function hasPendingChanges(){return dirty||!!pending||!!editMode&&draft!==String(selected.raw??'');}
  export async function editOverlayCell(target,value){
    // Never retarget an overlay edit to the current selection or a different sheet.
    await tail;
    const snapshot={model,sheetId,workbook:book,editable:!!book&&!!model&&!frozen&&!pending&&!editMode&&!info.readOnly&&!model?.protected};
    assertOverlayEdit(target,snapshot);
    if(String(value)===target.raw)return;
    // Overlay edits are literal text; escape Excel's formula/apostrophe convention.
    const literal=/^[=']/.test(value)?"'"+value:value;
    await queueEdit(target.sheetId,[{r:target.row,c:target.col,value:literal}]);
    status='Đã sửa '+target.address+' · '+model.name;
  }
  export function getLocation(){return model?{sheetId,sheet:model.name,cell:addr(cell.r,cell.c)}:null;}
  export async function goToLocation(location){
    const p=position(String(location?.cell||'')),id=location?.sheetId;
    if(!book||!p||!info.sheets.some(s=>s.id===id))throw Error('Sheet hoặc địa chỉ của mốc không còn trong workbook.');
    if(frozen)throw Error('Đang lưu Excel. Thử lại sau khi lưu.');
    await syncDraft();await serial(async()=>{
      if(id!==sheetId){remember();await setSheet(id);}
      if(p.r>model.maxRow||p.c>model.maxCol)throw Error('Địa chỉ mốc nằm ngoài phạm vi sheet.');
      select(canonical(p.r,p.c));await tick();reveal(cell);focusGrid();
    });
  }
  let followSerial=0;
  export async function followOverlayRow(target){
    const token=++followSerial;
    await tail;
    if(token!==followSerial||!target||!model||frozen||working||editMode||drag)return false;
    if(target.sheetId&&target.sheetId!==sheetId)return false;
    const r=clamp(target.row,1,nr);
    const c=overlayFollowColumn(target.cols,cell.c,nc);
    const p=canonical(r,c);
    select(p);
    await tick();
    if(token!==followSerial||!model||sheetId!==(target.sheetId||sheetId))return false;
    reveal(cell);
    return true;
  }
  export function focusGrid(){port?.focus({preventScroll:true});}
  export function openComments(){if(model&&!frozen)fire(openCommentsPanel());}
  export function openNote(){if(model&&!frozen)fire(openNoteEditor());}
  export function setEditTools(value){fire(syncDraft());tools=!!value;}
  export function scrollByPx(d){if(port)port.scrollTop+=d;}
  export function fitWidth(){setZoomPercent(100);}
  export function zoomBy(f){if(Number.isFinite(f)&&f>0){zoom=clamp(scale*f,.25,5);}}
  export function setZoomPercent(pct){if(Number.isFinite(pct)&&pct>0){zoom=clamp(pct/100,.25,5);}}
  export function resetView(){setZoomPercent(100);if(port){port.scrollTop=0;port.scrollLeft=0;}}
  function formatClock(){
    const d=new Date();
    return [d.getHours(),d.getMinutes(),d.getSeconds()].map(n=>String(n).padStart(2,'0')).join(':');
  }
  function clearPushTimer(){if(pushTimer){clearTimeout(pushTimer);pushTimer=null;}}
  function clearPollTimer(){if(pollTimer){clearTimeout(pollTimer);pollTimer=null;}}
  function stopRealtimeTimers(){clearPushTimer();clearPollTimer();}
  function scheduleAutoPush(delay=1000){
    clearPushTimer();
    if(!book||book.kind!=='google'||!realtimeSync)return;
    pushTimer=setTimeout(()=>{pushTimer=null;fire(runAutoPush());},delay);
  }
  function ensurePollScheduled(){
    if(pollTimer||!book||book.kind!=='google'||!realtimeSync)return;
    pollTimer=setTimeout(()=>{pollTimer=null;fire(runAutoPoll());},pollDelay);
  }
  async function runAutoPush(){
    const currentBook=book;
    if(!currentBook||currentBook.kind!=='google'||!realtimeSync||!dirty||editMode||frozen||working||syncInFlight||sortConflict)return;
    syncInFlight=true;syncState='saving';syncError='';let sortFrozen=false;
    try{
      await tail;
      if(book!==currentBook||!realtimeSync||editMode||frozen)return;
      if(currentBook.hasPendingSort?.()){frozen=true;sortFrozen=true;}
      const res=await currentBook.flushRemote();
      if(book!==currentBook)return;
      state(res);
      lastSyncAt=formatClock();
      pollDelay=5000;
      syncState=currentBook.recoveryWarning?'error':'synced';
      if(currentBook.recoveryWarning)syncError=currentBook.recoveryWarning;
      if(res.remaining>0&&realtimeSync)scheduleAutoPush(600);
    }catch(e){
      if(book!==currentBook)return;
      syncState='error';
      syncError=e?.message||String(e);
      if(e?.code==='STALE_SORT'){sortConflict=true;status=syncError;}
      if(syncError.includes('429'))pollDelay=Math.min(30000,pollDelay*2);
    }finally{
      if(sortFrozen&&book===currentBook)frozen=false;
      syncInFlight=false;
    }
  }
  async function waitForSyncIdle(current,timeoutMs=12000){
    const started=Date.now();
    let notified=false;
    while(syncInFlight&&book===current){
      if(!notified){notified=true;status='Đang đồng bộ Google Sheets, chờ hoàn tất để định dạng…';}
      if(Date.now()-started>=timeoutMs)return false;
      await new Promise(resolve=>setTimeout(resolve,50));
    }
    return book===current&&!syncInFlight;
  }
  async function flushGooglePendingForFormat(current){
    if(current.kind!=='google'||(!dirty&&!current.pendingOps?.length))return true;
    if(!realtimeSync||sortConflict||typeof current.flushRemote!=='function'){
      return false;
    }
    status='Đang đồng bộ thay đổi trước khi định dạng…';
    for(let i=0;i<6;i++){
      const res=await current.flushRemote();
      state(res);
      if(!res.remaining&&!res.dirty){
        lastSyncAt=formatClock();
        syncState=current.recoveryWarning?'error':'synced';
        if(current.recoveryWarning)syncError=current.recoveryWarning;
        return true;
      }
    }
    return !dirty&&!(current.pendingOps?.length);
  }
  async function runAutoPoll(force=false){
    const currentBook=book, currentSheetId=sheetId;
    if(!currentBook||currentBook.kind!=='google'||(!realtimeSync&&!force)){return;}
    const blocked=!force&&(document.hidden||syncInFlight||dirty||pending>0||!!editMode||overlayEditing||!!modal||asking||frozen||working||!!drag||noteOpen||!currentSheetId);
    if(blocked){
      if(realtimeSync)ensurePollScheduled();
      return;
    }
    if(syncInFlight){if(realtimeSync)ensurePollScheduled();return;}
    syncInFlight=true;let sortFrozen=false;
    if(force)syncState='pulling';
    try{
      if(dirty&&typeof currentBook.flushRemote==='function'){
        if(currentBook.hasPendingSort?.()){frozen=true;sortFrozen=true;}
        const pushed=await currentBook.flushRemote();
        if(sortFrozen&&book===currentBook){frozen=false;sortFrozen=false;}
        if(book!==currentBook)return;
        state(pushed);
      }
      if(!dirty&&!overlayEditing&&!modal&&currentSheetId&&typeof currentBook.refreshSheetFromRemote==='function'){
        const res=await currentBook.refreshSheetFromRemote(currentSheetId);
        if(book!==currentBook||overlayEditing)return;
        if(res.changed&&sheetId===currentSheetId){
          if(res.info)info=res.info;
          if(res.sheet){
            model=res.sheet;
            cell={r:clamp(cell.r,1,model.maxRow),c:clamp(cell.c,1,model.maxCol)};
            anchor={r:clamp(anchor.r,1,model.maxRow),c:clamp(anchor.c,1,model.maxCol)};
          }
          lastSyncAt=formatClock();
          status='Đã cập nhật thay đổi từ Google Sheets ('+lastSyncAt+').';
        }else if(!res.skipped){
          lastSyncAt=formatClock();
        }
      }
      pollTicks++;
      if((force||pollTicks%3===0)&&book===currentBook){
        fire(loadComments(true));
      }
      pollDelay=5000;
      syncState='synced';
      syncError='';
    }catch(e){
      if(book!==currentBook)return;
      syncState='error';
      syncError=e?.message||String(e);
      if(e?.code==='STALE_SORT'){sortConflict=true;status=syncError;}
      pollDelay=Math.min(30000,pollDelay*2);
    }finally{
      if(sortFrozen&&book===currentBook)frozen=false;
      syncInFlight=false;
      if(book===currentBook&&realtimeSync)ensurePollScheduled();
    }
  }
  export function syncNow(){if(book?.kind==='google')fire(runAutoPoll(true));}
  function onWindowFocus(){
    if(book?.kind==='google'&&realtimeSync&&!document.hidden&&!syncInFlight&&!editMode&&!overlayEditing&&!modal&&!asking&&!working){
      clearPollTimer();
      pollTimer=setTimeout(()=>{pollTimer=null;fire(runAutoPoll(false));},350);
    }
  }
  onDestroy(()=>{stopRealtimeTimers();book?.close();settle?.(null);cancelAnimationFrame(gridFrame);});

  export function selectSheet(id){changeSheet(id,false);}
  export function sheetMenu(id){fire(openTabMenu(id));}
  export async function moveSheet(id,index){
    if(frozen||!book||working||!Number.isInteger(index)||index<0||index>=info.sheets.length)return false;
    const from=info.sheets.findIndex(s=>s.id===id);
    if(from<0||from===index)return false;
    if(tabReason){status=tabReason;return false;}
    return mutateSheet(id,'move',index,{keepSelection:true,focus:false});
  }
  function changeSheet(id,focus=true){if(frozen||!book||!id||id===sheetId||!info.sheets.some(s=>s.id===id))return;
    fire((async()=>{await syncDraft();await serial(async()=>{remember();await setSheet(id);});
      if(focus)focusGrid();})());
  }
  export async function stepSheet(delta){
    if(frozen||!book)return false;
    await syncDraft();
    if(frozen)return false;
    frozen=true;
    try{return await serial(async()=>{
      const i=info.sheets.findIndex(s=>s.id===sheetId), next=i+Math.sign(delta);
      if(i<0||next<0||next>=info.sheets.length)return false;
      remember();await setSheet(info.sheets[next].id);return true;
    });}finally{frozen=false;}
  }
  function queueEdit(id,changes){
    if(!changes.length)return Promise.resolve();
    if(changes.length>LIMIT)return Promise.reject(Error('Mỗi thao tác tối đa 50.000 ô.'));
    pending++;
    return serial(async()=>{
      const result=await book.edit(id,changes);state(result);hits=[];queryVersion++;
      if(sheetId===id){
        if(result.cells){
          const nextCells={...model.cells};
          for(const [k,v] of Object.entries(result.cells)){if(v) nextCells[k]=v;else delete nextCells[k];}
          let maxRow=model.maxRow, maxCol=model.maxCol;
          for(const p of changes){maxRow=Math.max(maxRow,p.r);maxCol=Math.max(maxCol,p.c);}
          model={...model,cells:nextCells,maxRow,maxCol};
        }else model=await book.sheet(id);
      }
    }).finally(()=>{pending--;});
  }
  export function commitEdit(){
    if(!editMode||!editingAt)return Promise.resolve();
    const id=sheetId,p=editingAt,v=draft,old=cellEditValue(cellOf(p.r,p.c),isGoogleBook);
    editMode='';editingAt=null;
    if(old===v){clearRecoveryDraft();return Promise.resolve();}
    return queueEdit(id,[{...p,value:v}]).then(()=>{if(!editMode)clearRecoveryDraft();}).catch(e=>{if(sheetId===id&&!editMode){
      select(p);editingAt=p;editMode='cell';draft=v;tick().then(()=>input?.focus());
    }throw e;});
  }
  function startEdit(value,where='cell'){
    if(!ready())return;
    editingAt={...cell};draft=value??cellEditValue(cellOf(cell.r,cell.c),isGoogleBook);editMode=where;
    if(value!==undefined)persistDraft(draft);
    if(where==='cell')tick().then(()=>{if(input){input.focus();input.selectionStart=input.selectionEnd=input.value.length;}});
  }
  function canonical(r,c){const m=intersectMerges(mergeTable,r,r,c,c)[0];return m?{r:m.r1,c:m.c1}:{r,c};}
  export function selectAll(){
    if(!model||frozen)return;
    selectionMode='sheet';extras=[];anchor={r:1,c:1};cell=anchor;
    status='Đã chọn toàn bộ sheet '+model.name+'. Nhấn Ctrl+C hoặc ⌘C để sao chép.';
  }
  function selectRow(r,extend=false){
    if(!extend || selectionMode!=='rows')anchor={r,c:1};
    selectionMode='rows';extras=[];cell={r,c:1};
  }
  function selectColumn(c,extend=false){
    if(!extend || selectionMode!=='columns')anchor={r:cell.r,c};
    selectionMode='columns';extras=[];cell={r:anchor.r,c};
  }
  function select(p,extend=false,extra=false){
    selectionMode='cells';
    if(extra) {
      try {extras=[...extras,...selectedPoints(region)].filter(x=>x.r!==p.r||x.c!==p.c);}
      catch(error){brief(error);extras=[];}
    } else if(!extend)extras=[];
    if(!extend)anchor=p;
    cell=p;
  }
  function revealColumn(c){
    const l=xs[c-1],r=xs[c];
    if(l<port.scrollLeft)port.scrollLeft=l;else if(r>port.scrollLeft+width-LEFT)port.scrollLeft=Math.max(l-width+LEFT+1,r-width+LEFT);
  }
  function reveal(p){
    if(!port)return;
    revealColumn(p.c);
    const t=ys[p.r-1],b=ys[p.r];
    if(t<port.scrollTop)port.scrollTop=t;else if(b>port.scrollTop+height-TOP)port.scrollTop=Math.max(t-height+TOP+1,b-height+TOP);
    sx=port.scrollLeft;sy=port.scrollTop;
  }
  function move(dr,dc,extend=false){
    const m=intersectMerges(mergeTable,cell.r,cell.r,cell.c,cell.c)[0];
    const r=clamp((dr>0&&m?m.r2:cell.r)+dr,1,nr);
    const fromCol=dc>0&&m?m.c2:cell.c;
    const c=dc?visibleColStep(nc,model?.widths,fromCol,dc):cell.c;
    const p=canonical(r,c);select(p,extend);reveal(p);
  }
  function editorKey(e){
    if(e.isComposing)return;
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();clearRecoveryDraft();editingAt=null;editMode='';draft=cellEditValue(selected,isGoogleBook);focusGrid();}
    else if(e.key==='Enter'&&e.altKey&&editMode==='cell'){e.preventDefault();const t=e.currentTarget;t.setRangeText('\n',t.selectionStart,t.selectionEnd,'end');draft=t.value;}
    else if(e.key==='Enter'||e.key==='Tab'){e.preventDefault();e.stopPropagation();const [dr,dc]=editorMove(e.key,e.shiftKey,enterDown);
      fire(commitEdit().then(()=>{if(dr||dc)move(dr,dc);focusGrid();}));}
    else if(e.key==='ArrowRight'&&!(e.shiftKey||e.ctrlKey||e.altKey||e.metaKey)&&e.currentTarget.selectionStart===draft.length){e.preventDefault();e.currentTarget.setSelectionRange(0,0);}
  }
  function points(){
    const pts=selectedPoints(region,extras);
    return pts.filter(p=>{const m=canonical(p.r,p.c);return m.r===p.r&&m.c===p.c;});
  }
  function applyWrapMode(mode){
    if(!ready())return;
    const pts=points(), next=new Map(wrapModes);
    let needFormat=false;
    for(const p of pts){
      const key=sheetId+':'+addr(p.r,p.c);
      if(mode==='wrap'){next.delete(key);if(!cellOf(p.r,p.c).style?.wrap)needFormat=true;}
      else{next.set(key,mode);if(cellOf(p.r,p.c).style?.wrap)needFormat=true;}
    }
    wrapModes=next;
    if(needFormat)format({wrap:mode==='wrap'});
    focusGrid();
  }
  async function applyMerge(mode){
    if(!ready()||extras.length)return;
    if(mode==='merge'&&(selectionMode!=='cells'||(region.r1===region.r2&&region.c1===region.c2)||exactMerged))return;
    if(mode==='unmerge'&&!intersectingMerges.length)return;
    const id=sheetId, q={...region};
    await syncDraft();
    working=true;pending++;frozen=true;
    try{
      await serial(async()=>{
        state(await book.merge(id,q,mode));
        hits=[];queryVersion++;
        if(id===sheetId){
          model=await book.sheet(id);
          if(mode==='merge')select({r:q.r1,c:q.c1});
          else if(selectionMode==='cells'){anchor={r:q.r1,c:q.c1};cell={r:q.r2,c:q.c2};}
          await tick();reveal(cell);
          status=(mode==='merge'?'Đã gộp vùng ':'Đã hủy gộp vùng ')+addr(q.r1,q.c1)+':'+addr(q.r2,q.c2)+'. Ctrl+Z / ⌘Z để hoàn tác.';
        }
      });
      focusGrid();
    }finally{pending--;frozen=false;working=false;}
  }
  function format(patch){if(!ready())return;fire((async()=>{await syncDraft();await queueEdit(sheetId,points().map(p=>({...p,format:patch})));})());}
  async function history(redo){
    if(frozen||!book)return;await syncDraft();return serial(async()=>{
      remember();state(await (redo?book.redo():book.undo()));info=await book.info();
      if(sortConflict&&!book.hasPendingSort?.()){sortConflict=false;syncError='';syncState='idle';}
      await setSheet(info.sheets.some(s=>s.id===sheetId)?sheetId:info.active||info.sheets[0].id);
      await loadComments(true);
      hits=[];queryVersion++;focusGrid();
    });
  }
  export function undo(){return history(false);}
  export function redo(){return history(true);}

  function copy(e,cut=false){
    if(!model||editMode||!e.clipboardData)return;
    try{
      if(extras.length)throw Error('Chọn một vùng liên tục để sao chép.');
      const clearing=cut&&ready()?points().map(p=>({...p,value:''})):null;
      const text=rangeTSV(model.cells,region,selectionMode==='sheet');
      e.preventDefault();e.clipboardData.setData('text/plain',text);
      if(clearing)fire(queueEdit(sheetId,clearing));
      else status='Đã sao chép '+(selectionMode==='sheet'?'toàn bộ nội dung sheet '+model.name:
        'vùng '+addr(region.r1,region.c1)+':'+addr(region.r2,region.c2))+'.';
    }catch(err){brief(err);}
  }
  function paste(e){
    if(editMode||!ready()||!e.clipboardData)return;e.preventDefault();
    try{
      const changes=[], start=selectionMode==='columns'?{r:1,c:region.c1}:cell;
      for(const [i,row] of fromTSV(e.clipboardData.getData('text/plain')).entries()){
        for(const [j,value] of row.entries()){
          const r=start.r+i,c=start.c+j,p=canonical(r,c);
          if(r>100000||c>512)throw Error('Vùng dán vượt giới hạn 100.000 hàng hoặc 512 cột.');
          if(r!==p.r||c!==p.c){if(value)throw Error('Vùng dán có ô gộp. Chọn vùng khác để giữ đủ dữ liệu.');continue;}
          changes.push({r,c,value});
        }
      }fire(queueEdit(sheetId,changes));
    }catch(err){brief(err);}
  }
  function gridKey(e){
    if(e.target!==port||!model||editMode||e.isComposing||frozen)return;
    const mod=e.ctrlKey||e.metaKey,k=e.key.toLowerCase(),arrows={arrowup:[-1,0],arrowdown:[1,0],arrowleft:[0,-1],arrowright:[0,1]};
    const nav=gridNavDirection(e,navKeys);
    if(nav){e.preventDefault();move(...nav.delta,nav.extend);return;}
    if(mod&&e.altKey&&k==='m'){e.preventDefault();openCommentsPanel();return;}
    if(e.altKey)return;
    if(!mod&&e.shiftKey&&k==='f2'){e.preventDefault();openNoteEditor();return;}
    if(mod&&k==='a'){e.preventDefault();selectAll();return;}
    if(mod&&!e.shiftKey&&k===' '){e.preventDefault();selectColumn(cell.c);return;}
    if(!mod&&e.shiftKey&&k===' '){e.preventDefault();selectRow(cell.r);return;}
    if(selectionMode==='rows'&&!mod&&e.shiftKey&&['arrowup','arrowdown'].includes(k)){
      e.preventDefault();selectRow(clamp(cell.r+arrows[k][0],1,nr),true);reveal(cell);return;
    }
    if(selectionMode==='columns'&&!mod&&e.shiftKey&&['arrowleft','arrowright'].includes(k)){
      e.preventDefault();selectColumn(visibleColStep(nc,model?.widths,cell.c,k==='arrowright'?1:-1),true);
      revealColumn(cell.c);return;
    }
    if(!mod&&arrows[k]){e.preventDefault();move(...arrows[k],e.shiftKey);return;}
    if(mod&&['pageup','pagedown'].includes(k)){e.preventDefault();const idx=info.sheets.findIndex(s=>s.id===sheetId);changeSheet(info.sheets[clamp(idx+(k==='pagedown'?1:-1),0,info.sheets.length-1)].id);return;}
    if(mod&&['z','y','b','i','u','d'].includes(k)){e.preventDefault();if(k==='z'||k==='y')fire(history(k==='y'||e.shiftKey));
      else if(k==='d')fire(fillDown());else {const prop={b:'bold',i:'italic',u:'underline'}[k];format({[prop]:!selected.style?.[prop]});}return;}
    if(mod)return;
    if(k==='f2'||k==='enter'){e.preventDefault();startEdit();}
    else if(k==='tab'){e.preventDefault();move(0,e.shiftKey?-1:1);}
    else if(k==='delete'||k==='backspace'){if(ready()){e.preventDefault();fire((async()=>queueEdit(sheetId,points().map(p=>({...p,value:''}))))());}}
    else if(k==='escape'){clearDrag();}
    else if(e.key.length===1){e.preventDefault();startEdit(e.key);}
  }
  function hit(e){
    const b=port.getBoundingClientRect(),x=e.clientX-b.left-LEFT,y=e.clientY-b.top-TOP;
    return canonical(indexAt(ys,Math.max(0,y+port.scrollTop)),indexAt(xs,Math.max(0,x+port.scrollLeft)));
  }
  function beginResize(e,handle){
    if(!ready())return;
    e.preventDefault();e.stopPropagation();if(editMode)fire(syncDraft());focusGrid();
    const kind=handle.dataset.kind,n=Number(handle.dataset.index),axis=kind==='rows'?ys:xs;
    const indices=selectionMode=== (kind==='rows'?'rows':'columns') && (kind==='rows'?n>=region.r1&&n<=region.r2:n>=region.c1&&n<=region.c2)
      ? Array.from({length:kind==='rows'?region.r2-region.r1+1:region.c2-region.c1+1},(_,i)=>i+(kind==='rows'?region.r1:region.c1)):[n];
    resizeDrag={kind,n,indices,start:kind==='rows'?e.clientY:e.clientX,size:(axis[n]-axis[n-1])/scale,scale,id:sheetId,edge:kind==='rows'?TOP+axis[n]:LEFT+axis[n]};
    resizeGuide={kind,edge:resizeDrag.edge};drag='resize';port.setPointerCapture(e.pointerId);
  }
  function resizeMotion(e){
    const d=resizeDrag;if(!d)return;
    const delta=(d.kind==='rows'?e.clientY:e.clientX)-d.start;
    d.value=dragSize(d.kind,d.size,delta,d.scale);
    resizeGuide={kind:d.kind,edge:d.edge+(d.value-d.size)*d.scale};
  }
  function clearDrag(){drag=null;fillEnd=0;fillCopyKey=false;resizeDrag=null;resizeGuide=null;moveDrag=null;moveGuide=null;dragPoint=null;cancelAnimationFrame(gridFrame);gridFrame=0;}
  async function applyResize(d){
    if(!d||d.value===undefined||!ready()||d.id!==sheetId)return;
    const vals=Object.fromEntries(d.indices.map(n=>[n,d.value]));
    await syncDraft();await serial(async()=>{
      state(await book.layout(d.id,{[d.kind]:vals}));
      if(d.kind==='rows'){const rows=fixedRows.get(d.id)||new Map();d.indices.forEach(n=>rows.set(n,d.value));fixedRows.set(d.id,rows);}
      else {zoom=scale;}
      model=await book.sheet(d.id);
    });
  }
  async function autoFitCol(colIndex){
    if(!ready()||!model)return;
    const ctx=document.createElement('canvas').getContext('2d');
    if(!ctx)return;
    let maxW=48;
    for(const [ref,content] of Object.entries(model.cells)){
      const p=position(ref);
      if(!p||p.c!==colIndex||!content?.text)continue;
      const merged=intersectMerges(mergeTable,p.r,p.r,p.c,p.c)[0];
      if(merged&&merged.c2>merged.c1)continue;
      const style=content.style||{}, px=(Number(style.size)||11)*4/3;
      const family=String(style.font||'Calibri').replace(/["\\]/g,'');
      ctx.font=(style.italic?'italic ':'')+(style.bold?'bold ':'')+px+'px "'+family+'"';
      for(const line of String(content.text).split('\n')){
        maxW=Math.max(maxW,Math.ceil(ctx.measureText(line).width+16));
      }
    }
    const widthPx=Math.min(520,Math.max(44,maxW));
    await syncDraft();await serial(async()=>{
      state(await book.layout(sheetId,{cols:{[colIndex]:widthPx}}));
      model=await book.sheet(sheetId);
    });
    status='Đã tự căn độ rộng cột '+letters(colIndex)+' ('+widthPx+'px).';
  }
  async function moveAxis(kind,start,count,target){
    const col=kind==='cols', reason=col?colReason:rowReason;
    if(!ready()||working)return;
    if(reason){status=reason;return;}
    const id=sheetId, noun=col?'cột':'hàng';
    working=true;pending++;frozen=true;rowError='';
    status='Đang di chuyển '+noun+'…';
    try{
      await syncDraft();
      await serial(async()=>{
        const result=await (col?book.cols(id,{action:'move',start,count,dest:target}):book.rows(id,{action:'move',start,count,dest:target}));
        state(result);hits=[];queryVersion++;
        if(id===sheetId){
          model=await book.sheet(id);
          const moved=movedSelectionRange(start,count,target);
          const pick=col?selectColumn:selectRow;
          pick(moved.start);
          if(moved.end>moved.start)pick(moved.end,true);
          await tick();reveal(col?{r:1,c:moved.start}:{r:moved.start,c:1});
          status='Đã di chuyển '+count+' '+noun+'. Ctrl+Z / ⌘Z để hoàn tác.';
        }
      });
      focusGrid();
    }catch(error){
      rowError=error?.message||String(error);status=rowError;
    }finally{pending--;frozen=false;working=false;}
  }
  function down(e){
    if(frozen||!model||e.button!==0||e.target===input||e.target?.closest('textarea'))return;
    const handle=e.target.closest('.resize-handle');if(handle){beginResize(e,handle);return;}
    if(e.target.closest('.hidden-col-btn'))return;
    const heading=e.target.closest('.rowhead,.colhead');
    if(heading || e.target.closest('.corner')){
      e.preventDefault();if(editMode)fire(syncDraft());focusGrid();
      if(heading){
        if(heading.dataset.col){
          const c=Number(heading.dataset.col);
          const alreadySelected=selectionMode==='columns'&&c>=region.c1&&c<=region.c2;
          if(ready()&&!e.shiftKey&&(alreadySelected||e.altKey)){
            if(!alreadySelected)selectColumn(c);
            const from=alreadySelected?region.c1:c,count=alreadySelected?region.c2-region.c1+1:1;
            moveDrag={kind:'cols',from,count,current:c,startPos:e.clientX,moved:false,target:from,noop:true};
            drag='move-axis';
          }else{
            selectColumn(c,e.shiftKey);drag='columns';
          }
        }else{
          const r=Number(heading.dataset.row);
          const alreadySelected=selectionMode==='rows'&&r>=region.r1&&r<=region.r2;
          if(ready()&&!e.shiftKey&&(alreadySelected||e.altKey)){
            if(!alreadySelected)selectRow(r);
            const from=alreadySelected?region.r1:r,count=alreadySelected?region.r2-region.r1+1:1;
            moveDrag={kind:'rows',from,count,current:r,startPos:e.clientY,moved:false,target:from,noop:true};
            drag='move-axis';
          }else{
            selectRow(r,e.shiftKey);drag='rows';
          }
        }
        port.setPointerCapture?.(e.pointerId);
      }
      else selectAll();
      return;
    }
    if(!e.target.closest('.data,.knob'))return;
    const p=hit(e),fill=!!e.target.closest('.knob');e.preventDefault();
    if(editMode)fire(syncDraft());focusGrid();
    if(!fill)select(p,e.shiftKey,e.ctrlKey||e.metaKey);
    drag=fill?'fill':'range';fillEnd=0;fillCopyKey=!!(e.ctrlKey||e.metaKey);port.setPointerCapture?.(e.pointerId);
  }
  function dragging(e){
    if(!drag||!port?.hasPointerCapture?.(e.pointerId))return;
    if(drag==='resize'){resizeMotion(e);return;}
    if(drag==='fill')fillCopyKey=!!(e.ctrlKey||e.metaKey);
    dragPoint={clientX:e.clientX,clientY:e.clientY,pointerId:e.pointerId};
    extendDrag();
    if(!gridFrame)gridFrame=requestAnimationFrame(scrollGridDrag);
  }
  function extendDrag(){
    if(!dragPoint||!drag||drag==='resize')return false;
    const e=dragPoint,b=port.getBoundingClientRect();
    const x=e.clientX-b.left,y=e.clientY-b.top;
    let dx=0,dy=0;
    if(drag==='columns'||drag==='range'||(drag==='move-axis'&&moveDrag?.kind==='cols')){
      if(x>b.width-14)dx=Math.max(4,Math.min(45,(x-b.width+14)/3+4));
      else if(x<LEFT)dx=-Math.max(4,Math.min(45,(LEFT-x)/3+4));
    }
    if(drag==='rows'||drag==='range'||drag==='fill'||(drag==='move-axis'&&moveDrag?.kind==='rows')){
      if(y>b.height-14)dy=Math.max(4,Math.min(45,(y-b.height+14)/3+4));
      else if(y<TOP)dy=-Math.max(4,Math.min(45,(TOP-y)/3+4));
    }
    if(dx)port.scrollLeft+=dx;if(dy)port.scrollTop+=dy;
    if(drag==='move-axis'&&moveDrag){
      const col=moveDrag.kind==='cols';
      const pointerPos=col?e.clientX:e.clientY;
      if(!moveDrag.moved&&Math.abs(pointerPos-moveDrag.startPos)>=6)moveDrag.moved=true;
      if(moveDrag.moved){
        const pos=col?Math.max(0,x-LEFT+port.scrollLeft):Math.max(0,y-TOP+port.scrollTop);
        const drop=dropIndexForOffset(col?xs:ys,pos,moveDrag.from,moveDrag.count,col?nc:nr);
        moveDrag.target=drop.dest;moveDrag.noop=drop.noop;
        moveGuide=drop.noop?null:{kind:moveDrag.kind,edge:(col?LEFT:TOP)+drop.edge};
      }
      return !!(dx||dy);
    }
    if(drag==='columns')selectColumn(indexAt(xs,Math.max(0,x-LEFT+port.scrollLeft)),true);
    else if(drag==='rows')selectRow(indexAt(ys,Math.max(0,y-TOP+port.scrollTop)),true);
    else {const p=hit(e);if(drag==='fill')fillEnd=Math.min(model.maxRow,Math.max(p.r,region.r2));else cell=p;}
    return !!(dx||dy);
  }
  function scrollGridDrag(){
    gridFrame=0;
    if(dragPoint&&port?.hasPointerCapture?.(dragPoint.pointerId)&&extendDrag())gridFrame=requestAnimationFrame(scrollGridDrag);
  }
  function up(e){
    const d=drag,end=fillEnd,copyOnly=fillCopyKey||!!(e?.ctrlKey||e?.metaKey),resize=resizeDrag,moveOp=moveDrag;clearDrag();
    if(port?.hasPointerCapture?.(e.pointerId))port.releasePointerCapture(e.pointerId);
    if(d==='fill'&&end>region.r2)fire(fillDown(end,!copyOnly,true));
    if(d==='resize')fire(applyResize(resize));
    if(d==='move-axis'&&moveOp){
      if(moveOp.moved&&!moveOp.noop)fire(moveAxis(moveOp.kind,moveOp.from,moveOp.count,moveOp.target));
      else if(!moveOp.moved)(moveOp.kind==='cols'?selectColumn:selectRow)(moveOp.current);
    }
  }
  function autoFillKnob(e){
    if(!ready()||selectionMode!=='cells')return;
    const end=adjacentFillEnd(model,region);
    if(end<=region.r2){status='Không có ô trống liền kề phía dưới để tự động kéo dữ liệu.';return;}
    const copyOnly=!!(e?.ctrlKey||e?.metaKey);
    fire(fillDown(end,!copyOnly,true));
  }
  async function fillDown(end=region.r2,series=false,fromDrag=false){
    if(!ready())return;
    const q={...region};
    if(!fromDrag&&!series){if(q.r1===q.r2){if(q.r1===1)return;q.r1--;}q.r2=q.r1;}
    const changes=fillPlan(model,q,end,series).filter(p=>String(cellOf(p.r,p.c).raw??'')!==p.value);
    if(!changes.length)return;
    if(changes.some(p=>{const a=canonical(p.r,p.c);return a.r!==p.r||a.c!==p.c;}))throw Error('Vùng điền có ô gộp.');
    if(fromDrag && changes.some(p=>String(cellOf(p.r,p.c).raw??'')!=='')&&await ask('Thay giá trị trong '+changes.length+' ô?','confirm')===null)return;
    await queueEdit(sheetId,changes);
    if(fromDrag){
      select({r:region.r1,c:region.c1});
      select({r:end,c:region.c2},true);
      status=(series?'Đã kéo chuỗi dữ liệu ':'Đã sao chép dữ liệu ')+'tới hàng '+end+'.';
    }
  }
  function wheel(e){
    if(!model)return;e.preventDefault();
    if(e.ctrlKey||e.metaKey){zoomBy(e.deltaY<0?1.1:1/1.1);return;}
    let delta=e.shiftKey?(e.deltaX||e.deltaY):e.deltaY;
    let d=e.deltaMode===1?delta/3:e.deltaMode===2?Math.sign(delta)*5:Math.abs(delta)>=80?Math.sign(delta):delta/100;
    if(e.shiftKey)port.scrollLeft+=d*scrollStep;
    else{port.scrollTop+=d*scrollStep;if(e.deltaX)port.scrollLeft+=e.deltaX;}
  }
  function ask(label,kind='text',value=''){
    asking=true;askLabel=label;askKind=kind;askValue=String(value);dialogs?.showAsker();
    return new Promise(resolve=>settle=resolve);
  }
  function resolveAsk(ok){const f=settle;settle=null;asking=false;dialogs?.closeAsker();f?.(ok?askValue:null);}
  export async function findSheet(){if(!book||frozen)return;await syncDraft();modal='sheets';query='';matchSheet=0;await dialogs?.showLookup(true);}
  export async function find(replace=false){if(!book||frozen)return;await syncDraft();searchRegion={...region};searchId=sheetId;
    modal=replace?'replace':'find';query='';replacement='';hits=[];hitIndex=-1;findInfo='';await dialogs?.showLookup(true);}
  function closeLookup(){queryVersion++;dialogs?.closeLookupDialog();modal='';focusGrid();}
  function invalidate(){hits=[];hitIndex=-1;findInfo='';queryVersion++;}
  function regexFor(s){const escaped=String(s||'').normalize('NFC').replace(/[.*+?^${}()|[\]\\]/g,'\\$&');return new RegExp(whole?'^'+escaped+'$':escaped,matchCase?'g':'gi');}
  async function collect(){
    const version=queryVersion, re=regexFor(query), out=[];
    let subset=scope==='all'?info.sheets:info.sheets.filter(s=>s.id===searchId);
    if(scope==='all'&&book?.kind==='google'&&typeof book.loadedSheetIds==='function'){
      const loaded=new Set(book.loadedSheetIds());
      loaded.add(sheetId);
      subset=info.sheets.filter(s=>loaded.has(s.id));
    }
    for(const s of subset){
      const sh=s.id===sheetId?model:await book.sheet(s.id);
      if(version!==queryVersion)throw Error('Đã thay đổi điều kiện tìm.');
      const matches=[];
      for(const [key,v] of Object.entries(sh.cells)){
        if(v.formula)continue;
        const val=String(v.raw??v.text??'').normalize('NFC');
        if(!val)continue;
        const p=position(key);if(!p||scope==='selection'&&!inside(searchRegion,p.r,p.c))continue;
        re.lastIndex=0;if(re.test(val))matches.push({...p,id:s.id,raw:val});
        if(matches.length+out.length>LIMIT)throw Error('Quá 50.000 kết quả. Thu hẹp phạm vi tìm.');
      }
      matches.sort((a,b)=>a.r-b.r||a.c-b.c);out.push(...matches);
    }
    return out;
  }
  async function searchRun(mode){
    if(working||!query)return;working=true;
    try{
      if(!hits.length)hits=await collect();
      if(!hits.length){findInfo='Không tìm thấy ô phù hợp.';return;}
      if(mode==='all'||mode==='one'){
        if(mode==='one'&&hitIndex<0){
          hitIndex=0;
          const first=hits[0];
          if(first.id!==sheetId){remember();await setSheet(first.id);}
          select(first);reveal(first);
        }
        const targets=mode==='all'?hits:[hits[hitIndex]];
        if(mode==='all'&&await ask('Thay nội dung tại '+targets.length+' ô?','confirm')===null)return;
        const batches=new Map();for(const h of targets){if(!batches.has(h.id))batches.set(h.id,[]);batches.get(h.id).push({r:h.r,c:h.c,value:h.raw.replace(regexFor(query),()=>replacement)});}
        await serial(async()=>{
          state(await book.editMany([...batches].map(([id,changes])=>({id,changes}))));
          model=await book.sheet(sheetId);
        });
        hits=[];hitIndex=-1;findInfo='Đã thay '+targets.length+' ô.'+(book?.kind==='google'&&realtimeSync?' Đang tự động đồng bộ lên Google Sheets…':'');return;
      }
      hitIndex=hitIndex<0?(mode==='prev'?hits.length-1:0):(hitIndex+(mode==='prev'?-1:1)+hits.length)%hits.length;
      const h=hits[hitIndex];if(h.id!==sheetId){remember();await setSheet(h.id);}
      select(h);reveal(h);findInfo=(hitIndex+1)+' / '+hits.length+' · '+model.name+' · '+addr(h.r,h.c);
    }catch(e){brief(e);}finally{working=false;}
  }
  async function openTabMenu(id=sheetId,form=''){
    if(!id||!book||frozen||working)return;
    await syncDraft();await tail;
    moreFor=id;tabForm='';tabError='';modal='tab';
    if(!dialogs?.isLookupOpen())await dialogs?.showLookup(false);
    if(form)selectTabForm(form);
  }
  function selectTabForm(form){
    const s=info.sheets.find(s=>s.id===moreFor);
    if(!s)return;
    tabError='';tabForm=form;
    if(form==='clone'){
      const names=new Set(info.sheets.map(item=>item.name.toLowerCase()));
      let n=1;
      do{
        const suffix=n===1?' (sao)':' (sao '+n+')';
        tabValue=s.name.slice(0,31-suffix.length)+suffix;n++;
      }while(names.has(tabValue.toLowerCase()));
    }else if(form==='color')tabValue=s.color||'#00B050';
    else if(form==='move')tabValue=info.sheets.indexOf(s)+1;
    else tabValue=s.name;
    dialogs?.focusTabInput();
  }
  async function submitTabForm(){
    const value=tabForm==='move'?Number(tabValue)-1:typeof tabValue==='string'?tabValue.trim():tabValue;
    await mutateSheet(moreFor,tabForm,value);
  }
  async function mutateSheet(id,action,value,{keepSelection=false,focus=true,report=true}={}){
    if(working||frozen||!book||!id)return;
    const previous=info.sheets.findIndex(s=>s.id===id);
    if(previous<0)return;
    const oldName=info.sheets[previous].name;
    tabError='';working=true;pending++;frozen=true;
    try{
      await syncDraft();
      await serial(async()=>{
        remember();state(await book.sheetAction(id,action,value));info=await book.info();
        const active=keepSelection?sheetId:action==='clone'?info.active:action==='delete'?
          (sheetId!==id?sheetId:info.sheets[Math.min(previous,info.sheets.length-1)].id):id;
        await setSheet(active);hits=[];queryVersion++;
      });
      if(book.kind!=='google')await loadComments(true);
      await notifySheetColorChange({action,report,book,id,sheetId,model,sheets:info.sheets,oldName,value,onmark:onsheetmark});
      status={rename:'Đã đổi tên sheet thành '+model.name,clone:'Đã tạo bản sao '+model.name,
        delete:'Đã xóa sheet '+oldName,color:(value?'Đã tô màu tab ':'Đã xóa màu tab ')+oldName,
        move:'Đã chuyển '+oldName+' đến vị trí '+(Number(value)+1)}[action]+'.';
      if(action==='color'&&!report)status+=' Không thay đổi báo cáo.';
      if(dialogs?.isLookupOpen())closeLookup();else if(focus)focusGrid();
      return true;
    }catch(e){
      tabError=e?.message||String(e);status=tabError;
      if(!dialogs?.isLookupOpen()){moreFor=id;tabForm='';modal='tab';await dialogs?.showLookup(false);}
      return false;
    }finally{working=false;pending--;frozen=false;}
  }
  function catalogRowHeights(sheet){
    const widths=[46,140,100,310,110,75,70], sizes={};
    const ctx=document.createElement('canvas').getContext('2d');
    if(!ctx)throw Error('Không thể đo chiều cao chữ trên thiết bị này.');
    for(const [address,content] of Object.entries(sheet.cells)){
      const p=position(address);if(!p||p.r<4||p.c>7||!content.text||sheet.heights?.[p.r]===0)continue;
      const merged=(sheet.merges||[]).find(m=>p.r>=m.r1&&p.r<=m.r2&&p.c>=m.c1&&p.c<=m.c2);
      if(merged&&(merged.r1!==p.r||merged.c1!==p.c||merged.r2!==p.r))continue;
      const end=Math.min(7,merged?.c2||p.c), width=widths.slice(p.c-1,end).reduce((a,b)=>a+b,0)-9;
      ctx.font=(content.style?.italic?'italic ':'')+(p.r===4?'bold ':'')+'20px "Times New Roman"';
      let lines=0;
      for(const line of String(content.text).split('\n')){
        lines++;let used=0;
        for(const word of line.split(/(\s+)/)){
          const w=ctx.measureText(word).width;if(used>0&&used+w>width){lines++;used=0;}
          if(w>width){const n=Math.ceil(w/width)-1;lines+=n;used=w-n*width;}else used+=w;
        }
      }
      sizes[p.r]=Math.min(545,Math.max(sizes[p.r]||30,sheet.heights?.[p.r]||0,Math.ceil(lines*24.4+7)));
    }
    return sizes;
  }
  async function formatCatalog(){
    catalogMenuOpen=false;
    if(!book||!sheetId||frozen){status='Chưa mở trang tính để định dạng.';return;}
    if(!ready())return;
    if(working){status='Đang xử lý thao tác khác, hãy chờ hoàn tất rồi thử lại.';return;}
    const current=book,id=sheetId;
    if(syncInFlight&&!(await waitForSyncIdle(current))){status='Google Sheets đang đồng bộ quá lâu. Hãy thử lại sau vài giây.';return;}
    if(book!==current||sheetId!==id){status='Trang tính đã thay đổi. Hãy thử lại.';return;}
    if(current.kind==='google'&&await ask('Định dạng mục lục cho tab Google Sheets hiện tại? Sau khi đồng bộ, thao tác này không thể hoàn tác trong ứng dụng.','confirm')===null)return;
    if(book!==current||sheetId!==id){status='Trang tính đã thay đổi. Hãy thử lại.';return;}
    if(syncInFlight&&!(await waitForSyncIdle(current))){status='Google Sheets đang đồng bộ. Hãy thử lại sau vài giây.';return;}
    if(working){status='Đang xử lý thao tác khác. Hãy thử lại.';return;}
    working=true;pending++;
    try{
      await syncDraft();await tail;
      if(book!==current||id!==sheetId)throw Error('Trang tính đã thay đổi. Hãy thử lại.');
      frozen=true;
      await serial(async()=>{
        if(current.kind==='google'&&!(await flushGooglePendingForFormat(current))){
          throw Error('Hãy nhấn Ctrl+S để đồng bộ các thay đổi Google Sheets trước khi định dạng.');
        }
        const sheet=await current.sheet(id),heights=catalogRowHeights(sheet);
        const result=await current.formatCatalog(id,heights);state(result);model=await current.sheet(id);
        let syncedNow=false;
        if(current.kind==='google'&&realtimeSync&&!sortConflict&&typeof current.flushRemote==='function'){
          status='Đang lưu định dạng mục lục lên Google Sheets…';
          const flushed=await current.flushRemote();
          state(flushed);
          lastSyncAt=formatClock();
          syncState=current.recoveryWarning?'error':'synced';
          syncError=current.recoveryWarning||'';
          syncedNow=!flushed.remaining&&!flushed.dirty;
        }
        const extraWarn=result.warnings.filter(w=>!/không thể hoàn tác/i.test(w));
        status=(current.kind==='google'
          ?(syncedNow?'Đã định dạng mục lục và đồng bộ lên Google Sheets.':'Đã định dạng mục lục cục bộ; nhấn Ctrl+S để lưu lên Google Sheets.')
          :'Đã định dạng mục lục. Ctrl+Z để hoàn tác; Ctrl+S để lưu.')+(extraWarn.length?' · '+extraWarn.join(' '):'');
      });
      focusGrid();
    }catch(error){brief(error);}finally{working=false;pending--;frozen=false;}
  }
  async function formatAllCatalogTabs(chosenIds=null,confirmed=false,options={}){
    catalogMenuOpen=false;
    if(!book||frozen){const message='Bảng tính đang bận hoặc chưa sẵn sàng.';if(confirmed)throw Error(message);status=message;return;}
    if(info.readOnly){const message='Workbook có chữ ký số và đang ở chế độ chỉ đọc.';if(confirmed)throw Error(message);status=message;return;}
    if(working){const message='Đang xử lý thao tác khác, hãy chờ hoàn tất.';if(confirmed)throw Error(message);status=message;return;}
    const current=book;
    if(syncInFlight&&!(await waitForSyncIdle(current))){const message='Google Sheets đang đồng bộ quá lâu. Hãy thử lại.';if(confirmed)throw Error(message);status=message;return;}
    const chosen=chosenIds?new Set(chosenIds):null;
    const targets=(info.sheets||[]).filter(s=>isCatalogCodeTab(s.name)&&(!chosen||chosen.has(s.id)));
    if(!targets.length||chosen&&targets.length!==chosen.size){const message='Không tìm thấy đủ tab đã chọn. Hãy tải lại và chọn lại.';if(confirmed)throw Error(message);status=message;return;}
    if(current.kind==='google'&&dirty&&(!realtimeSync||sortConflict||typeof current.flushRemote!=='function')){
      const message='Hãy lưu hoặc đồng bộ các thay đổi Google Sheets trước khi định dạng.';if(confirmed)throw Error(message);status=message;return;
    }
    const promptMsg=current.kind==='google'
      ?`Định dạng toàn bộ ${targets.length} tab có mã trên Google Sheets (bỏ qua tab chữ)? Sau khi đồng bộ không thể hoàn tác trong ứng dụng.`
      :`Định dạng toàn bộ ${targets.length} tab có mã (bỏ qua tab chữ)? Có thể nhấn Ctrl+Z để hoàn tác.`;
    if(!confirmed&&await ask(promptMsg,'confirm')===null)return;
    if(book!==current){const message='Bảng tính đã thay đổi.';if(confirmed)throw Error(message);status=message;return;}
    if(syncInFlight&&!(await waitForSyncIdle(current))){const message='Google Sheets đang đồng bộ. Hãy thử lại.';if(confirmed)throw Error(message);status=message;return;}
    if(working){const message='Đang xử lý thao tác khác. Hãy thử lại.';if(confirmed)throw Error(message);status=message;return;}
    working=true;pending++;
    try{
      await syncDraft();await tail;
      if(book!==current||syncInFlight)throw Error('Bảng tính đã thay đổi hoặc đang đồng bộ. Hãy thử lại.');
      frozen=true;
      await serial(async()=>{
        let result;
    if(current.kind==='google'){
          if(!(await flushGooglePendingForFormat(current))){
            throw Error('Hãy nhấn Ctrl+S để lưu hoặc đồng bộ các thay đổi Google Sheets trước khi định dạng.');
          }
          const formatOpts={
            blackText:options.blackText===true,
            whiteBackground:options.whiteBackground===true,
            clearNotes:options.clearNotes===true,
            extraCols:options.extraCols||''
          };
          result=await current.formatCatalogMany(targets.map(t=>t.id),p=>{
            status=p.phase==='read'
              ?`Đang đọc tab ${p.current}/${p.total} (${p.name})…`
              :`Đang lưu định dạng ${p.current}/${p.total} tab lên Google Sheets…`;
          },formatOpts);
          lastSyncAt=formatClock();
          syncState='synced';
          syncError='';
        }else{
          const items=[];
          for(let i=0;i<targets.length;i++){
            const t=targets[i];
            status=`Đang chuẩn bị định dạng ${i+1}/${targets.length} (${t.name})…`;
            const sh=t.id===sheetId&&model?model:await current.sheet(t.id);
            items.push({
              id:t.id,
              rows:catalogRowHeights(sh),
              blackText:options.blackText===true,
              whiteBackground:options.whiteBackground===true,
              clearNotes:options.clearNotes===true,
              extraCols:options.extraCols||''
            });
          }
          result=await current.formatCatalogMany(items);
        }
        state(result);
        model=await current.sheet(sheetId);
        const warnText=result.warnings?.length?` · Lưu ý: ${result.warnings.slice(0,3).join(' ')}${result.warnings.length>3?` (+${result.warnings.length-3})`:''}`:'';
        status=(current.kind==='google'
          ?`Đã định dạng ${result.formattedCount}/${targets.length} tab có mã lên Google Sheets.`
          :`Đã định dạng ${result.formattedCount}/${targets.length} tab có mã. Ctrl+Z để hoàn tác; Ctrl+S để lưu.`)+warnText;
      });
      focusGrid();
    }catch(error){brief(error);if(confirmed)throw error;}finally{working=false;pending--;frozen=false;}
  }
  async function applyBatchTabColors(sheetIds,color){
    if(!book||frozen||working||syncInFlight)throw Error('Bảng tính đang bận hoặc đang đồng bộ.');
    if(tabReason)throw Error(tabReason);
    const current=book;
    working=true;pending++;
    try{
      await syncDraft();await tail;
      if(book!==current||syncInFlight)throw Error('Bảng đang đồng bộ hoặc đã thay đổi.');
      if(current.kind==='google'&&!(await flushGooglePendingForFormat(current))){
        throw Error('Hãy lưu hoặc đồng bộ các thay đổi Google Sheets trước khi đổi màu tab.');
      }
      frozen=true;
      let res={updatedIds:[],unchangedIds:[],warnings:[]};
      await serial(async()=>{
        remember();
        res=await current.setTabColorsMany(sheetIds,color);
        state(res);
        info=await current.info();
        if(sheetId)model=await current.sheet(sheetId);
      });
      status=`Đã cập nhật màu cho ${(res.updatedIds||[]).length} tab. `+
        (current.kind==='google'?'Đã đồng bộ Google Sheets.':'Ctrl+Z để hoàn tác; Ctrl+S để lưu.');
      return res;
    }catch(error){brief(error);throw error;}
    finally{working=false;pending--;frozen=false;}
  }
  async function setHiddenCols(cols,visible){
    if(!ready()||working)return;
    const validCols=[...new Set((cols||[]).map(Number).filter(c=>Number.isInteger(c)&&c>=1&&c<=nc))];
    if(!validCols.length)return;
    const show=Boolean(visible);
    if(!show&&!canHideCols(nc,model?.widths,validCols)){
      status='Cần giữ ít nhất 1 cột hiển thị trong sheet.';return;
    }
    const current=book, id=sheetId;
    working=true;pending++;
    try{
      await syncDraft();await tail;
      if(book!==current||sheetId!==id)return;
      if(current.kind==='google'&&!(await flushGooglePendingForFormat(current))){
        throw Error('Hãy lưu hoặc đồng bộ Google Sheets trước khi ẩn/hiện cột.');
      }
      frozen=true;
      await serial(async()=>{
        const res=await current.setColumnsVisibleMany([id],validCols,show);
        state(res);
        if(current.kind==='google'&&show&&typeof current.refreshSheetFromRemote==='function'){
          await current.refreshSheetFromRemote(id);
        }
        model=await current.sheet(id);
        if(!show&&validCols.includes(cell.c)){
          const nextCol=firstVisibleCol(nc,model?.widths,cell.c);
          select({r:cell.r,c:nextCol});
        }
      });
      const label=validCols.length===1?letters(validCols[0]):`${letters(validCols[0])}–${letters(validCols[validCols.length-1])}`;
      status=`Đã ${show?'hiện':'ẩn'} cột ${label}. `+(current.kind==='google'?'Đã cập nhật Google Sheets.':'Ctrl+Z để hoàn tác.');
      axisMenu=null;focusGrid();
    }catch(error){brief(error);}
    finally{working=false;pending--;frozen=false;}
  }
  async function fitRowHeights(){
    if(!ready())return;
    const target = new Set(points().map(p=>p.r)), sizes={};
    const ctx = document.createElement('canvas').getContext('2d');
    if(!ctx)throw Error('Không đọc được kích thước chữ trên thiết bị này.');
    for(const [ref,content] of Object.entries(model.cells)){
      const p=position(ref);
      if(!p||!target.has(p.r)||!content.text)continue;
      const merged=intersectMerges(mergeTable,p.r,p.r,p.c,p.c)[0];
      if(merged&&(merged.r1!==p.r||merged.c1!==p.c||merged.r1!==merged.r2))continue;
      const width=(xs[Math.min(nc,merged?.c2||p.c)]-xs[p.c-1])/scale-9;
      if(width<=0)continue;
      const style=content.style||{}, px=(Number(style.size)||11)*4/3;
      const family=String(style.font||'Calibri').replace(/["\\]/g,'');
      ctx.font=(style.italic?'italic ':'')+(style.bold?'bold ':'')+px+'px "'+family+'"';
      let lines=0;
      for(const line of String(content.text).split('\n')){
        lines++;
        if(!style.wrap)continue;
        let current=0;
        for(const word of line.split(/(\s+)/)){
          const w=ctx.measureText(word).width;
          if(current>0&&current+w>width){lines++;current=0;}
          if(w>width){const over=Math.ceil(w/width)-1;lines+=over;current=w-over*width;}
          else current+=w;
        }
      }
      sizes[p.r]=Math.min(545,Math.max(sizes[p.r]||16,Math.ceil(lines*px*1.22+5)));
    }
    if(Object.keys(sizes).length){
      await serial(async()=>{state(await book.layout(sheetId,{rows:sizes}));model=await book.sheet(sheetId);});
      status='Đã tự giãn chiều cao '+Object.keys(sizes).length+' hàng theo nội dung.';
    }else{
      status='Các hàng đang chọn chưa có nội dung để tự giãn.';
    }
  }
  async function resizeDim(kind){
    if(!ready())return;const n=Number(await ask(kind==='rows'?'Chiều cao hàng (px)':'Chiều rộng cột (px)','text',kind==='rows'?model.heights?.[cell.r]??24:model.widths?.[cell.c]??80));
    if(!Number.isFinite(n)||n<=0)return;
    const vals={};for(const p of points())vals[kind==='rows'?p.r:p.c]=n;
    await serial(async()=>{state(await book.layout(sheetId,{[kind]:vals}));model=await book.sheet(sheetId);});
  }
  async function showAxisMenu(kind,e,isCell=false){
    if(!model||frozen)return;
    const cls=kind==='col'?'.col-menu-trigger':'.row-menu-trigger';
    const trigger=e?.currentTarget?.closest?.(cls);
    if(axisMenu?.kind===kind&&trigger){axisMenu=null;return;}
    const b=trigger?trigger.getBoundingClientRect():null;
    const rawX=b?b.left:(e?.clientX??120), rawY=b?b.bottom+4:(e?.clientY??120);
    formatBar?.closePopups();
    await syncDraft();rowError='';
    const reason=kind==='col'?colReason:rowReason;
    const menuH=(isCell?(selected.note?132:102):0)+(reason?176:146);
    const pos=clampMenuPosition(rawX,rawY,250,menuH,window.innerWidth,window.innerHeight,6);
    axisMenu={kind,cell:isCell,...pos};
  }
  async function loadComments(silent=false){
    if(!book||typeof book.listComments!=='function'){comments=[];return;}
    const currentBook=book;
    const revision=commentsRevision,request=++commentsRequest;
    if(!silent){commentsLoading=true;commentsError='';}
    try{
      const list=await currentBook.listComments();
      if(book===currentBook&&revision===commentsRevision&&request===commentsRequest)comments=Array.isArray(list)?list:[];
    }catch(e){
      if(!silent&&book===currentBook)commentsError=e?.message||String(e);
    }finally{
      if(!silent&&book===currentBook)commentsLoading=false;
    }
  }
  async function openNoteEditor(){
    if(!model||frozen)return;
    axisMenu=null;hoverNote=null;
    await syncDraft();
    const p=canonical(cell.r,cell.c);
    const cur=model.cells[addr(p.r,p.c)]||{};
    noteTarget={r:p.r,c:p.c,address:addr(p.r,p.c),hasExisting:!!cur.note};
    noteDraft=cur.note||'';
    noteError='';
    noteOpen=true;
  }
  async function saveNote(text){
    if(!noteTarget||!ready())return;
    noteBusy=true;noteError='';
    const clean=String(text??'').trimEnd();
    try{
      await queueEdit(sheetId,[{r:noteTarget.r,c:noteTarget.c,note:clean}]);
      status=(clean?'Đã lưu ghi chú ô ':'Đã xóa ghi chú ô ')+noteTarget.address+'.';
      noteOpen=false;noteTarget=null;focusGrid();
    }catch(e){
      noteError=e?.message||String(e);
    }finally{
      noteBusy=false;
    }
  }
  async function deleteCellNote(){
    if(!model||frozen||!ready())return;
    axisMenu=null;hoverNote=null;
    const target=noteTarget||{...canonical(cell.r,cell.c),address:addr(cell.r,cell.c)};
    noteBusy=true;noteError='';
    try{
      await queueEdit(sheetId,[{r:target.r,c:target.c,note:''}]);
      status='Đã xóa ghi chú ô '+target.address+'.';
      noteOpen=false;noteTarget=null;focusGrid();
    }catch(e){
      noteError=e?.message||String(e);
      if(!noteOpen)brief(e);
    }finally{
      noteBusy=false;
    }
  }
  async function openCommentsPanel(){
    if(!model||frozen)return;
    axisMenu=null;hoverNote=null;
    await syncDraft();
    commentsOpen=true;
    await loadComments(false);
  }
  async function handleAddComment(payload){
    if(!book||!model)return false;
    commentsError='';
    try{
      if(book.kind==='google'){
        const created=await book.addComment(payload);
        commentsRevision++;
        if(created)comments=[created,...comments];
        status='Đã thêm nhận xét cho ô '+payload.cell+'.';
      }else{
        const res=await book.commentAction(sheetId,{action:'add',...payload});
        commentsRevision++;
        state(res);
        comments=res.comments||[];
        status='Đã thêm nhận xét cho ô '+payload.cell+' (Ctrl+S để lưu Excel).';
      }
      return true;
    }catch(e){
      commentsError=e?.message||String(e);
      return false;
    }
  }
  async function commentAuditRedCells(targets,onprogress=()=>{}){
    if(!book||frozen||working||info.readOnly)throw Error('Bảng tính chưa sẵn sàng chỉnh sửa.');
    const current=book;await syncDraft();await tail;
    const existing=typeof current.listComments==='function'?await current.listComments():[];
    const jobs=[];let skipped=0;
    for(const target of targets){
      const plan=planRedAuditComments(target,await current.sheet(target.sheetId),existing);
      skipped+=plan.skipped;jobs.push(...plan.jobs);
    }
    let created=0;working=true;pending++;
    try{
      for(const job of jobs){
        if(book!==current)throw Error('Bảng tính đã thay đổi.');
        onprogress({current:created+1,total:jobs.length});
        if(current.kind==='google')await current.addComment(job);
        else state(await current.commentAction(job.sheetId,{action:'add',...job}));
        commentsRevision++;
        created++;
      }
      await loadComments(true);
      return {created,skipped};
    }catch(e){throw Error(`Đã thêm ${created}/${jobs.length} nhận xét trước khi dừng: ${e?.message||e}`);}
    finally{working=false;pending--;}
  }
  async function handleReplyComment({commentId,content,action}){
    if(!book||!model)return false;
    commentsError='';
    try{
      if(book.kind==='google'){
        const rep=await book.replyComment({commentId,content,action:action==='reply'?'':action});
        commentsRevision++;
        comments=comments.map(c=>{
          if(c.id!==commentId)return c;
          const nextReplies=rep?[...(c.replies||[]),rep]:(c.replies||[]);
          const nextResolved=action==='resolve'?true:action==='reopen'?false:c.resolved;
          return {...c,resolved:nextResolved,replies:nextReplies};
        });
      }else{
        const target=comments.find(c=>c.id===commentId);
        const targetSheetId=target?.sheetId||sheetId;
        const res=await book.commentAction(targetSheetId,{action,commentId,content});
        commentsRevision++;
        state(res);
        comments=res.comments||[];
      }
      return true;
    }catch(e){
      commentsError=e?.message||String(e);
      return false;
    }
  }
  async function handleDeleteComment(commentId){
    if(!book||!model)return false;
    commentsError='';
    try{
      if(book.kind==='google'){
        await book.deleteComment(commentId);
        commentsRevision++;
        comments=comments.filter(c=>c.id!==commentId);
      }else{
        const target=comments.find(c=>c.id===commentId);
        const targetSheetId=target?.sheetId||sheetId;
        const res=await book.commentAction(targetSheetId,{action:'delete',commentId});
        commentsRevision++;
        state(res);
        comments=res.comments||[];
      }
      status='Đã xóa nhận xét.';
      return true;
    }catch(e){
      commentsError=e?.message||String(e);
      return false;
    }
  }
  async function handleJumpComment(item){
    if(!item?.cell)return;
    const p=position(item.cell);
    if(!p)return;
    const targetSheet=item.sheetId
      ? info.sheets.find(s=>s.id===item.sheetId)
      : item.sheet
        ? info.sheets.find(s=>s.name.trim().toLowerCase()===item.sheet.trim().toLowerCase())
        : info.sheets.find(s=>s.id===sheetId);
    if(targetSheet&&targetSheet.id!==sheetId){
      remember();
      await setSheet(targetSheet.id);
    }
    select(canonical(clamp(p.r,1,model.maxRow),clamp(p.c,1,model.maxCol)));
    await tick();
    reveal(cell);
    commentsOpen=false;
    focusGrid();
  }
  function gridContext(e){
    const target=e.target.closest('.colhead,.rowhead,.data');
    if(!target||frozen||!model)return;
    e.preventDefault();
    if(target.classList.contains('colhead')){
      const c=Number(target.dataset.col);
      if(!(selectionMode==='columns'&&c>=region.c1&&c<=region.c2))selectColumn(c);
      fire(showAxisMenu('col',e,false));
      return;
    }
    const r=Number(target.dataset.row||target.getAttribute('aria-rowindex'));
    const c=Number(target.getAttribute('aria-colindex'));
    if(target.classList.contains('data')){
      if(selectionMode==='columns'&&c>=region.c1&&c<=region.c2){
        fire(showAxisMenu('col',e,false));
        return;
      }
      if(!((selectionMode==='rows'&&r>=region.r1&&r<=region.r2)||
        (selectionMode==='cells'&&!extras.length&&c&&inside(region,r,c)))){
        select(canonical(r,c));
      }
      fire(showAxisMenu('row',e,true));
      return;
    }
    if(!(selectionMode==='rows'&&r>=region.r1&&r<=region.r2))selectRow(r);
    fire(showAxisMenu('row',e,false));
  }
  async function handleAxisMove(kind,dir){
    const col=kind==='col', reason=col?colReason:rowReason;
    if(reason||working||!ready())return;
    const lo=col?region.c1:region.r1, hi=col?region.c2:region.r2, count=hi-lo+1, max=col?nc:nr;
    axisMenu=null;
    if(dir===-1){
      if(lo<=1)return;
      return moveAxis(col?'cols':'rows',lo,count,lo-1);
    }
    if(dir===1){
      if(hi>=max)return;
      return moveAxis(col?'cols':'rows',lo,count,hi+2);
    }
    const raw=await ask(col?`Chuyển cột tới vị trí (vd: C hoặc 3, tối đa ${max})`:`Chuyển hàng tới vị trí (1–${max})`,'text',col?letters(lo):String(lo));
    if(raw===null)return;
    const trimmed=String(raw).trim();
    if(!trimmed)return;
    let targetIndex=Number(trimmed);
    if(col&&/^[A-Za-z]+$/.test(trimmed)){
      targetIndex=position(trimmed.toUpperCase()+'1')?.c??0;
    }
    if(!Number.isInteger(targetIndex)||targetIndex<1||targetIndex>max){
      status=`Vị trí ${col?'cột':'hàng'} không hợp lệ (1–${max}).`;return;
    }
    const dest=targetIndex>hi?Math.min(max+1,targetIndex+1):targetIndex;
    if(dest>=lo&&dest<=hi+1)return;
    return moveAxis(col?'cols':'rows',lo,count,dest);
  }
  async function changeAxis(kind,action){
    const col=kind==='col', reason=col?colReason:rowReason;
    if(reason||working||!ready())return;
    const id=sheetId, q={...region};
    const lo=col?q.c1:q.r1, hi=col?q.c2:q.r2, count=hi-lo+1;
    const start=action==='after'?hi+1:lo, before=action==='after'?hi:lo;
    const noun=col?'cột':'hàng';
    working=true;pending++;frozen=true;rowError='';
    status=(action==='delete'?'Đang xóa ':'Đang chèn ')+noun+'…';
    try {
      await serial(async()=>{
        const opts=col?{action:action==='delete'?'delete':'insert',start,count,templateCol:before}
          :{action:action==='delete'?'delete':'insert',start,count,templateRow:before};
        const result=await (col?book.cols(id,opts):book.rows(id,opts));
        state(result);hits=[];queryVersion++;
        if(id===sheetId){
          model=await book.sheet(id);
          const max=col?model.maxCol:model.maxRow, pick=col?selectColumn:selectRow;
          pick(Math.min(start,max));
          if(action!=='delete')pick(Math.min(start+count-1,max),true);
          await tick();reveal(col?{r:1,c:Math.min(start,max)}:{r:Math.min(start,max),c:1});
          status=(action==='delete'?'Đã xóa ':'Đã chèn ')+count+' '+noun+'. Ctrl+Z / ⌘Z để hoàn tác.';
        }
      });
      axisMenu=null;focusGrid();
    } catch(error) {
      rowError=error?.message||String(error);status=rowError;
    } finally {pending--;frozen=false;working=false;}
  }
  function lookupKey(e,isSearchInput){
    if(e.key==='Escape' && !working){e.preventDefault();closeLookup();return;}
    if(modal==='sheets'){
      if(e.key==='ArrowDown'||e.key==='ArrowUp'){e.preventDefault();matchSheet=clamp(matchSheet+(e.key==='ArrowDown'?1:-1),0,Math.max(0,sheetOptions.length-1));}
      if(e.key==='Enter'){e.preventDefault();const s=sheetOptions[matchSheet];if(s){closeLookup();changeSheet(s.id);}}
    }else if(e.key==='Enter'&&isSearchInput){e.preventDefault();fire(searchRun(e.shiftKey?'prev':'next'));}
  }
</script>

<svelte:window on:focus={onWindowFocus} on:pointerdown={e=>{if(axisMenu&&!e.target.closest('.row-menu,.row-menu-trigger,.col-menu-trigger'))axisMenu=null;if(catalogMenuOpen&&!e.target.closest('.catalog-tools'))catalogMenuOpen=false;}} on:keydown={e=>{if(e.key==='Escape'&&(axisMenu||catalogMenuOpen)){axisMenu=null;catalogMenuOpen=false;e.stopPropagation();}}} on:blur={()=>{axisMenu=null;catalogMenuOpen=false;}}/>

<section class="excel-pane" class:google={isGoogleBook} class:moving-axis={drag==='move-axis'&&moveDrag?.moved} aria-label="Đối chiếu bảng Excel">
  <header class="pane-head">
    <strong title={fileName}>{fileName||'EXCEL'}</strong>
    <div class="catalog-tools">
      <button type="button" disabled={!model||frozen||working} aria-haspopup="menu" aria-expanded={catalogMenuOpen} on:click={()=>catalogMenuOpen=!catalogMenuOpen}>Công cụ mục lục ▾</button>
      {#if catalogMenuOpen}<div class="catalog-menu" role="menu" aria-label="Công cụ mục lục">
        <div class="catalog-group-label">Kiểm tra &amp; Tra cứu</div>
        <button type="button" role="menuitem" on:click={()=>{catalogMenuOpen=false;fire(openAudit());}}>Rà soát mục lục…</button>
        <button type="button" role="menuitem" disabled={!model||frozen||working} on:click={()=>{catalogMenuOpen=false;fire(openAudit(true));}}>Quét nhanh sheet này (A, B, C, F)…</button>
        <button type="button" role="menuitem" disabled={!model||frozen||working} on:click={()=>fire(openFolioLookup())}>Dò số tờ trong sheet…</button>
        <button type="button" role="menuitem" disabled={!info.sheets.length||frozen||working} on:click={()=>{catalogMenuOpen=false;missingVolumesOpen=true;}}>Kiểm tra số hồ sơ theo tên tab…</button>
        <hr/><div class="catalog-group-label">Định dạng &amp; Hiển thị</div>
        <button type="button" role="menuitem" disabled={!!info.readOnly||!!model?.protected||frozen||working} title={model?.protected?'Sheet hiện tại đang được bảo vệ':info.readOnly?'Workbook chỉ đọc':'Định dạng mục lục của tab đang mở'} on:click={()=>fire(formatCatalog())}>Format tab hiện tại…</button>
        <button type="button" role="menuitem" disabled={!!info.readOnly||frozen||working||!codeTabCount} on:click={()=>{catalogMenuOpen=false;formatSelectionOpen=true;}}>Format các tab đã chọn…</button>
        <button type="button" role="menuitem" disabled={!!info.readOnly||frozen||working||!codeTabCount} title="Định dạng toàn bộ các tab có mã theo chuẩn mục lục (bỏ qua tab chữ)" on:click={()=>fire(formatAllCatalogTabs())}>Format toàn bộ tab có mã ({codeTabCount})…</button>
        <button type="button" role="menuitem" disabled={!!tabReason||!info.sheets.length||frozen||working} title={tabReason||'Đổi màu hàng loạt nhiều tab theo màu hiện có hoặc chọn thủ công'} on:click={()=>{catalogMenuOpen=false;batchTabColorOpen=true;}}>Đổi màu tab hàng loạt…</button>
        <button type="button" role="menuitemcheckbox" aria-checked={autoExpandRows} title="Tự giãn hàng để hiển thị nội dung dài" on:click={()=>{autoExpandRows=!autoExpandRows;catalogMenuOpen=false;}}>{autoExpandRows?'✓ ':''}Tự giãn hàng hiển thị</button>
        <hr/><div class="catalog-group-label">Sắp xếp tab</div>
        <button type="button" role="menuitem" disabled={!!tabReason||info.sheets.length<2||syncInFlight} title={tabReason||'Mở bảng xem trước sắp xếp tab, giữ tab chữ DANH MỤC và chỉnh tay thứ tự'} on:click={openSortDialog}>Sắp xếp tab nâng cao…</button>
        <button type="button" role="menuitem" disabled={!!tabReason||!orderBackupKey||info.sheets.length<2||syncInFlight} title="Khôi phục thứ tự trước lần sắp xếp gần nhất nếu danh sách tab chưa đổi" on:click={()=>fire(restorePreviousSheetOrder())}>Khôi phục thứ tự tab trước đó…</button>
        <button type="button" role="menuitem" disabled={!!tabReason||info.sheets.length<2||syncInFlight} title={tabReason||'Giữ tab chữ ở đầu và sắp xếp tab mã tăng dần tự nhiên; giữ vị trí tab ẩn'} on:click={()=>fire(sortSheets('asc'))}>Sắp xếp nhanh (Chữ đầu · Mã tăng)</button>
        <button type="button" role="menuitem" disabled={!!tabReason||info.sheets.length<2||syncInFlight} title={tabReason||'Giữ tab chữ ở đầu và sắp xếp tab mã giảm dần; giữ vị trí tab ẩn'} on:click={()=>fire(sortSheets('desc'))}>Sắp xếp nhanh (Chữ đầu · Mã giảm)</button>
        <hr/><div class="catalog-group-label">In &amp; Đồng bộ</div>
        <button type="button" role="menuitem" disabled={!model||frozen||working||syncInFlight} on:click={openDuplexPrint}>Xuất PDF in hai mặt…</button>
        {#if onpushsheets}<button type="button" role="menuitem" disabled={frozen||working||syncInFlight} title="Đẩy 1 hoặc nhiều sheet lên link Google Sheets đích" on:click={()=>{catalogMenuOpen=false;onpushsheets();}}>Đẩy lên link Sheet…</button>{/if}
      </div>{/if}
    </div>
    {#if isGoogleBook}
      <div class="live-wrap">
        {#if recoveryRecords.length}<button type="button" on:click={showRecovery} title="Xem dữ liệu lưu cục bộ từ phiên trước">Khôi phục ({recoveryRecords.length})</button>{/if}
        <button
          type="button"
          class="live-pill"
          class:live-on={realtimeSync && syncState !== 'error'}
          class:live-busy={realtimeSync && (syncState === 'saving' || syncState === 'pulling')}
          class:live-err={syncState === 'error'}
          aria-pressed={realtimeSync}
          title={syncState === 'error'
            ? 'Lỗi đồng bộ: ' + syncError + ' · Bấm để bật/tắt trực tiếp'
            : realtimeSync
              ? 'Đồng bộ trực tiếp Google Sheets đang bật (tự lưu & cập nhật mỗi 5s' + (lastSyncAt ? ' · Lần cuối ' + lastSyncAt : '') + '). Bấm để tắt.'
              : 'Đồng bộ trực tiếp đang tắt. Bấm để bật tự lưu và cập nhật trực tiếp.'}
          on:click={onrealtimetoggle}
        >
          <span class="live-dot" aria-hidden="true"></span>
          <span>
            {syncState === 'error'
              ? 'Lỗi đồng bộ'
              : !realtimeSync
                ? 'Trực tiếp: Tắt'
                : syncState === 'saving'
                  ? 'Đang lưu…'
                  : syncState === 'pulling'
                    ? 'Đang tải…'
                    : 'Trực tiếp'}
          </span>
        </button>
        <button
          type="button"
          class="live-refresh"
          disabled={syncInFlight || frozen}
          title="Đồng bộ Google Sheets ngay"
          aria-label="Đồng bộ Google Sheets ngay"
          on:click={() => syncNow()}
        >↻</button>
      </div>
    {/if}
    {#if onfocuspane}
      <button
        type="button"
        class="focus-pane-btn"
        class:active={focused}
        aria-pressed={focused}
        title={focused ? 'Thoát Focus, hiện lại cả 2 màn' : 'Focus toàn bộ màn hình cho bảng Excel'}
        on:click={onfocuspane}
      >{focused ? '◫ 2 màn' : '⛶ Focus'}</button>
    {/if}
  </header>
  {#if tools}
    <ExcelFormatBar
      bind:this={formatBar}
      disabled={!model||frozen}
      editDisabled={!!info.readOnly||!!model?.protected}
      selectedStyle={selected.style||{}}
      bind:fontChoice
      bind:fontSize
      {currentWrapMode}
      {exactMerged}
      {canMerge}
      {canUnmerge}
      {canUndo}
      {canRedo}
      axisMenuKind={axisMenu?.kind||''}
      hasNote={!!selected.note}
      {openCommentCount}
      {scale}
      {zoomPresets}
      onformat={format}
      onwrapmode={applyWrapMode}
      onmerge={mode=>fire(applyMerge(mode))}
      onfilldown={()=>fire(fillDown())}
      onresizedim={kind=>fire(resizeDim(kind))}
      onfitrows={()=>fire(fitRowHeights())}
      onundo={()=>fire(undo())}
      onredo={()=>fire(redo())}
      onaxismenu={(kind,e)=>fire(showAxisMenu(kind,e))}
      oncomment={()=>fire(openCommentsPanel())}
      onnote={()=>fire(openNoteEditor())}
      onzoompercent={pct=>setZoomPercent(pct)}
      onfocusgrid={focusGrid}
    />
    <div class="formula">
      <output>{model?addr(cell.r,cell.c):'—'}</output>
      <input aria-label="Nội dung ô đang chọn" bind:this={bar} value={draft}
        disabled={!model||frozen||model.protected||info.readOnly}
        on:focus={()=>startEdit(undefined,'bar')} on:input={e=>{draft=e.currentTarget.value;persistDraft(draft);}}
        on:keydown={editorKey} on:blur={()=>{if(editMode==='bar')fire(commitEdit());}}>
    </div>
  {/if}
  <div class="body">
    {#if !model}
      <div class="empty"><span class="sheet-icon" aria-hidden="true">▦</span><b>Mở bảng Excel để đối chiếu</b><span>Chọn “Mở Excel” trên thanh công cụ.</span><small>.xlsx · .xlsm</small></div>
    {/if}
    <!-- svelte-ignore a11y_no_noninteractive_tabindex -->
    <div class="port" role="grid" aria-label="Bảng ô Excel" aria-rowcount={nr} aria-colcount={nc}
      aria-activedescendant={model?'dc-'+addr(cell.r,cell.c):undefined} tabindex={model?0:-1} bind:this={port}
      bind:clientWidth={width} bind:clientHeight={height}
      on:scroll={()=>{sx=port.scrollLeft;sy=port.scrollTop;}}
      on:wheel|nonpassive={wheel} on:keydown={gridKey}
      on:copy={e=>copy(e)} on:cut={e=>copy(e,true)} on:paste={paste}
      on:contextmenu={gridContext} on:pointerdown={down} on:pointermove={dragging} on:pointerup={up}
      on:lostpointercapture={clearDrag} on:pointercancel={clearDrag}
      on:dblclick={e=>{if(e.target===port||e.target.closest('.data')){select(hit(e));startEdit();}}}>
      {#if model}
        <div class="space" style={'width:'+(LEFT+xs[nc])+'px;height:'+(TOP+ys[nr])+'px;'}>
          {#each view.cells as p (p.r+':'+p.c)}
            {@const cellKey=addr(p.r,p.c)}
            {@const value=model.cells[cellKey]}
            {@const active=cell.r===p.r&&cell.c===p.c}
            {@const extra=extraKeys.has(cellKey)}
            {@const chosen=inside(region,p.r,p.c)||extra}
            {@const wrapMode=value?.style?.wrap?'wrap':(wrapModes.get(sheetId+':'+cellKey)||'')}
            {@const hasComment=commentCells.has(cellKey)}
            <div role="gridcell" tabindex="-1" id={'dc-'+cellKey} aria-rowindex={p.r} aria-colindex={p.c}
              aria-selected={chosen} data-endrow={p.r2} class="data" class:active class:extra class:selected-row={selectionMode==='cells'&&region.r1===region.r2&&region.c1===region.c2&&p.r===cell.r}
              class:filling={drag==='fill'&&p.r>region.r2&&p.r<=fillEnd&&p.c>=region.c1&&p.c<=region.c2}
              on:pointerenter={e=>{if(value?.note&&!drag&&!editMode){const b=e.currentTarget.getBoundingClientRect();const pos=clampMenuPosition(b.right+6,b.top,260,120,window.innerWidth,window.innerHeight,8);hoverNote={address:cellKey,text:value.note,...pos};}}}
              on:pointerleave={()=>{if(hoverNote?.address===cellKey)hoverNote=null;}}
              style={rect(p.r,p.c,p.r2,p.c2,xs,ys)+styles(value?.style,scale,wrapMode,!!value?.text)}><span class="cell-value">{value?.text??''}</span>{#if hasComment}<span class="comment-mark" title="Ô có nhận xét (Ctrl+Alt+M)" aria-hidden="true"></span>{:else if value?.note}<span class="note-mark" aria-hidden="true"></span>{/if}{#if hasComment&&value?.note}<span class="note-dot" aria-hidden="true"></span>{/if}</div>
          {/each}
          {#each view.cells as p (p.r+':'+p.c)}
            {@const pinned=pinnedCells[addr(p.r,p.c)]}
            {#if pinned?.length}
              <div class="pinned-comments" style={'left:'+(LEFT+xs[p.c-1])+'px;top:'+(TOP+ys[p.r2])+'px;'} title={pinned.map(c=>c.text).join('\n\n')}>
                <strong>📌 {addr(p.r,p.c)}</strong>
                {#each pinned as item (item.id)}<div class="pinned-comment">{item.text}</div>{/each}
              </div>
            {/if}
          {/each}
          <div aria-hidden="true" class="selection-outline" style={rect(outline.r1,outline.c1,outline.r2,outline.c2,xs,ys)}></div>
          {#if !editMode && selectionMode==='cells' && !info.readOnly && !model.protected}
            <span class="knob" role="presentation" title="Kéo xuống để tăng chuỗi số/ký hiệu · Giữ Ctrl+kéo để chép y nguyên · Nhấp đúp để điền hết ô trống dưới" style={'left:'+(LEFT+xs[outline.c2]-5)+'px;top:'+(TOP+ys[outline.r2]-5)+'px;'} on:dblclick|stopPropagation={autoFillKnob}></span>
          {/if}
          {#if drag==='fill' && fillEnd>region.r2}
            {@const fillPreview=fillPlan(model,region,fillEnd,!fillCopyKey)}
            {@const lastFill=fillPreview[fillPreview.length-1]}
            {#if lastFill}
              <div class="fill-preview" aria-hidden="true" style={'left:'+(LEFT+xs[region.c2]+8)+'px;top:'+(TOP+ys[fillEnd]-22)+'px;'}>
                {fillCopyKey?'Chép: ':'→ '}{lastFill.value||'(trống)'}
              </div>
            {/if}
          {/if}
          <div class="column-headers">
            {#each view.cols as c (c)}
              {@const colSelected=selectionMode==='columns'&&region.c1<=c&&c<=region.c2}
              <div class="colhead" role="columnheader" data-col={c} title={colSelected?'Kéo để di chuyển cột '+letters(c)+' · Chuột phải để thao tác':'Chọn cột '+letters(c)+' · Giữ Alt+kéo để di chuyển nhanh · Chuột phải để thao tác'} aria-selected={colSelected} class:hilite={region.c1<=c&&c<=region.c2} class:movable={!info.readOnly&&!model?.protected&&colSelected} class:drag-moving={drag==='move-axis'&&moveDrag?.moved&&moveDrag.kind==='cols'&&c>=moveDrag.from&&c<moveDrag.from+moveDrag.count} style={'left:'+(LEFT+xs[c-1])+'px;top:0;width:'+(xs[c]-xs[c-1])+'px;height:'+TOP+'px;'}>{letters(c)}<span role="presentation" class="resize-handle col-resize" data-kind="cols" data-index={c} title="Kéo để chỉnh chiều rộng cột · Nhấp đúp để tự căn" on:dblclick|stopPropagation={()=>fire(autoFitCol(c))}></span></div>
            {/each}
            {#each hiddenSpans as span (span.start+':'+span.end)}
              {@const spanCols=Array.from({length:span.end-span.start+1},(_,i)=>span.start+i)}
              <button type="button" class="hidden-col-btn" style={'left:'+(LEFT+xs[span.start-1])+'px;'}
                title={'Hiện cột đang ẩn: '+(span.start===span.end?letters(span.start):letters(span.start)+'–'+letters(span.end))}
                aria-label={'Hiện cột '+(span.start===span.end?letters(span.start):letters(span.start)+'–'+letters(span.end))}
                on:click|stopPropagation={()=>fire(setHiddenCols(spanCols,true))}>↔</button>
            {/each}
          </div>
          <div class="row-headers">
            {#each view.rows as r (r)}
              {@const rowSelected=selectionMode==='rows'&&region.r1<=r&&r<=region.r2}
              <div class="rowhead" role="rowheader" data-row={r} title={rowSelected?'Kéo để di chuyển hàng '+r+' · Chuột phải để thao tác':'Chọn hàng '+r+' · Giữ Alt+kéo để di chuyển nhanh · Chuột phải để thao tác'} class:hilite={region.r1<=r&&r<=region.r2} class:movable={!info.readOnly&&!model?.protected&&rowSelected} class:drag-moving={drag==='move-axis'&&moveDrag?.moved&&moveDrag.kind==='rows'&&r>=moveDrag.from&&r<moveDrag.from+moveDrag.count} style={'left:0;top:'+(TOP+ys[r-1])+'px;width:'+LEFT+'px;height:'+(ys[r]-ys[r-1])+'px;'}>{r}<span role="presentation" class="resize-handle row-resize" data-kind="rows" data-index={r} title="Kéo để chỉnh chiều cao hàng · Nhấp đúp để tự giãn" on:dblclick|stopPropagation={()=>{selectRow(r);fire(fitRowHeights());}}></span></div>
            {/each}
          </div>
          <div class="corner-anchor"><div class="corner" title="Chọn toàn bộ sheet" style={'left:0;top:0;width:'+LEFT+'px;height:'+TOP+'px;'}></div></div>
          {#if resizeGuide}<div class="resize-guide" class:horizontal={resizeGuide.kind==='rows'} style={resizeGuide.kind==='rows'?'top:'+resizeGuide.edge+'px;left:'+sx+'px;width:'+width+'px':'left:'+resizeGuide.edge+'px;top:'+sy+'px;height:'+height+'px'}></div>{/if}
          {#if drag==='move-axis'&&moveDrag?.moved}<div class="move-source" aria-hidden="true" style={moveDrag.kind==='rows'?rect(moveDrag.from,1,moveDrag.from+moveDrag.count-1,nc,xs,ys):rect(1,moveDrag.from,nr,moveDrag.from+moveDrag.count-1,xs,ys)}></div>{/if}
          {#if moveGuide}<div class="move-guide" class:horizontal={moveGuide.kind==='rows'} style={moveGuide.kind==='rows'?'top:'+moveGuide.edge+'px;left:'+sx+'px;width:'+width+'px':'left:'+moveGuide.edge+'px;top:'+sy+'px;height:'+height+'px'}></div>{/if}
          {#if editMode==='cell'}
            <textarea aria-label={'Sửa ô '+addr(cell.r,cell.c)} bind:this={input} bind:value={draft}
              disabled={frozen} style={editBox+styles(selected.style,scale,'wrap',true)} on:keydown={editorKey} on:input={e=>persistDraft(e.currentTarget.value)}
              on:blur={()=>{if(editMode==='cell')fire(commitEdit());}}></textarea>
          {/if}
        </div>
      {/if}
    </div>
  </div>
  <div class="tabline">
    <button title="Tìm tab" class="counter" on:click={()=>fire(findSheet())} disabled={!info.sheets.length}>{info.sheets.length} sheet</button>
    <button
      type="button"
      class="quick-tab-color-btn"
      disabled={!sheetId||!book||frozen||working}
      title={'Tô / bỏ màu tab nhanh'+(excelFileKeys.tabColorMark?' ('+formatShortcut(excelFileKeys.tabColorMark)+')':'')}
      aria-label="Tô hoặc bỏ màu tab nhanh"
      on:click={()=>toggleActiveSheetColor(quickTabColor)}
    ><span class="quick-color-dot" style:background={quickTabColor}></span></button>
    <button title="Sheet trước" aria-label="Sheet trước" disabled={frozen||activeIndex<=0} on:click={()=>fire(stepSheet(-1))}>‹</button>
    <SheetTabs sheets={info.sheets} {commentCounts} activeId={sheetId} disabled={frozen} reorderable={!tabReason} onselect={id=>changeSheet(id,false)} onmenu={id=>fire(openTabMenu(id))} ondblclicktab={id=>toggleSheetColorById(id,quickTabColor)} onmove={moveSheet}/>
    <button title="Sheet sau" aria-label="Sheet sau" disabled={frozen||activeIndex<0||activeIndex>=info.sheets.length-1} on:click={()=>fire(stepSheet(1))}>›</button>
  </div>
  <div class="file-tabline" class:source-hidden={isGoogleBook}>
    <ExcelFileTabs
      bind:this={fileTabs}
      {folderName}
      entries={folderEntries}
      activeId={activeFolderEntryId}
      loadingId={loadingEntryId}
      disabled={frozen}
      fileKeys={excelFileKeys}
      {onopenfolder}
      onrefresh={onrefreshfolder}
      onselect={onselectentry}
      {onmarkchange}
    />
  </div>
</section>

{#if auditOpen}
  <CatalogAuditDialog open={auditOpen} initialQuick={auditQuick}
    documentKey={auditDocumentKey({spreadsheetId:info.spreadsheetId,fileName})}
    sheets={info.sheets} activeSheetId={sheetId} activeSheetName={model?.name||''}
    editDisabled={!!info.readOnly} isLiveSync={isGoogleBook}
    onreadsheet={readSheetData} onjump={jumpToAuditIssue} onhighlight={highlightAuditIssues} oncommenterrors={commentAuditRedCells} onrenumberstt={renumberAuditStt} oncolumnvisibility={setAuditColumnsVisible} onclearfills={clearAuditCellFills} onclose={()=>auditOpen=false}/>
{/if}

{#if sortOpen}
  <SheetSortDialog open={sortOpen}
    sheets={info.sheets}
    isGoogle={isGoogleBook}
    onapply={applySheetOrder}
    onclose={()=>sortOpen=false}/>
{/if}

{#if folioOpen}
  <FolioLookupDialog sheet={model} onjump={row=>goToLocation({sheetId,cell:'F'+row})} onclose={()=>folioOpen=false}/>
{/if}

{#if missingVolumesOpen}
  <MissingVolumesDialog sheets={info.sheets} onclose={()=>missingVolumesOpen=false}/>
{/if}

{#if printOpen}
  <DuplexPrintDialog book={printBook} documentId={printDocumentId} activeSheetId={sheetId}
    prepare={prepareDuplexPrint} isCurrent={()=>book===printBook&&documentId===printDocumentId}
    onclose={()=>{printOpen=false;printBook=null;}}/>
{/if}

{#if formatSelectionOpen}
  <CatalogFormatSelectionDialog sheets={info.sheets} activeSheetId={sheetId} isGoogle={isGoogleBook}
    onapply={(ids,options)=>formatAllCatalogTabs(ids,true,options)} onclose={()=>formatSelectionOpen=false}/>
{/if}

<BatchTabColorDialog
  open={batchTabColorOpen}
  {fileName}
  liveSync={isGoogleBook}
  readOnly={!!info.readOnly}
  disabledReason={tabReason}
  sheets={info.sheets}
  onapply={applyBatchTabColors}
  onclose={()=>batchTabColorOpen=false}
/>

<AxisContextMenu
  {axisMenu}
  {region}
  {colReason}
  {rowReason}
  {rowError}
  {status}
  {working}
  hasNote={!!selected.note}
  cellAddr={model?addr(cell.r,cell.c):''}
  canAnnotate={!!model&&!frozen&&!info.readOnly&&!model.protected}
  editDisabled={!!info.readOnly||!!model?.protected||frozen}
  canHideCols={canHideSelectedCols}
  {adjacentHidden}
  {allHidden}
  canMovePrev={axisMenu?.kind==='col'?region.c1>1:region.r1>1}
  canMoveNext={axisMenu?.kind==='col'?region.c2<nc:region.r2<nr}
  onaction={(kind,action)=>fire(changeAxis(kind,action))}
  onhidecols={cols=>fire(setHiddenCols(cols,false))}
  onshowcols={cols=>fire(setHiddenCols(cols,true))}
  onmoveaxis={(kind,dir)=>fire(handleAxisMove(kind,dir))}
  oncomment={()=>fire(openCommentsPanel())}
  onnote={()=>fire(openNoteEditor())}
  ondeletenote={()=>fire(deleteCellNote())}
/>

{#if hoverNote&&!noteOpen&&!commentsOpen&&!axisMenu}
  <div class="note-preview" role="tooltip" style:left={hoverNote.x+'px'} style:top={hoverNote.y+'px'}>
    <div class="note-preview-head">Ghi chú · {hoverNote.address}</div>
    <div class="note-preview-body">{hoverNote.text}</div>
  </div>
{/if}

<CellAnnotationUI
  {noteOpen}
  noteCell={noteTarget?.address||''}
  bind:noteDraft
  noteHasExisting={!!noteTarget?.hasExisting}
  {noteBusy}
  {noteError}
  {commentsOpen}
  {comments}
  {commentsLoading}
  {commentsError}
  {pinnedCommentIds}
  sheetName={model?.name||''}
  cellAddr={model?addr(cell.r,cell.c):''}
  cellText={selected.text||''}
  readOnly={!!(info.readOnly||model?.protected)}
  isGoogle={book?.kind==='google'}
  onclosenote={()=>{noteOpen=false;noteTarget=null;focusGrid();}}
  oncommitnote={text=>fire(saveNote(text))}
  ondeletenote={()=>fire(deleteCellNote())}
  onclosecomments={()=>{commentsOpen=false;focusGrid();}}
  onrefreshcomments={()=>fire(loadComments(false))}
  onaddcomment={handleAddComment}
  onreplycomment={handleReplyComment}
  ondeletecomment={handleDeleteComment}
  onjumpcomment={item=>fire(handleJumpComment(item))}
  ontogglepin={togglePin}
/>

<ExcelDialogs
  bind:this={dialogs}
  {modal}
  {working}
  {info}
  isGoogle={isGoogleBook}
  {sheetOptions}
  bind:matchSheet
  bind:query
  bind:replacement
  bind:scope
  bind:matchCase
  bind:whole
  {findInfo}
  {menuSheet}
  {tabForm}
  bind:tabValue
  {tabError}
  {tabReason}
  {tabPalette}
  {askLabel}
  {askKind}
  bind:askValue
  oncloselookup={closeLookup}
  onlookupkey={lookupKey}
  onselectsheet={id=>{closeLookup();changeSheet(id);}}
  onselecttabform={selectTabForm}
  onsubmittab={()=>fire(submitTabForm())}
  oncleartabcolor={()=>fire(mutateSheet(moreFor,'color',''))}
  onbacktab={()=>{tabForm='';tabError='';}}
  oninvalidate={invalidate}
  onsearch={mode=>fire(searchRun(mode))}
  onresolveask={resolveAsk}
/>

<dialog bind:this={recoveryDialog} aria-label="Dữ liệu khôi phục trên máy">
  <h2>Dữ liệu chưa xác nhận từ phiên trước</h2>
  <p>Hãy đối chiếu với Google Sheets trước khi nhập lại. Một số thay đổi có thể đã được Google nhận dù lần lưu báo lỗi; ứng dụng không tự gửi lại.</p>
  {#each recoveryRecords as item (item.key)}
    <details>
      <summary>{item.record.updatedAt} · {item.record.ops?.length||0} thao tác {item.record.draft?'· có ô đang nhập':''} {item.record.state==='sending'?'· kết quả gửi chưa xác định':''}</summary>
      <textarea aria-label="Dữ liệu khôi phục" readonly rows="8" style="width:100%;min-width:min(600px,75vw)">{JSON.stringify(item.record,null,2)}</textarea>
      <button type="button" on:click={()=>discardRecovery(item)}>Xóa bản này sau khi đối chiếu</button>
    </details>
  {/each}
  <form method="dialog"><button>Đóng</button></form>
</dialog>

<style>
  .excel-pane{container-type:inline-size;height:100%;min-width:0;min-height:0;display:flex;flex-direction:column;overflow:hidden;color:#252b32;background:#fff;font:13px "Segoe UI",system-ui,sans-serif}
  .pane-head,.formula,.tabline{display:flex;gap:5px;align-items:center;min-width:0;padding:2px 7px;border-bottom:1px solid #e0e3e6;background:#f8f8f9;flex:none}
  .pane-head strong{font:600 12px "Segoe UI",system-ui,sans-serif;flex:1 1 auto;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#303940}
  .catalog-tools{position:relative;flex:none}
  .catalog-menu{position:absolute;top:calc(100% + 4px);left:0;z-index:35;display:grid;min-width:255px;max-height:min(76vh,520px);overflow-y:auto;padding:5px;background:#fff;border:1px solid #cbd5de;border-radius:7px;box-shadow:0 8px 24px #1c283e26}
  .catalog-menu hr{border:0;border-top:1px solid #e2e8ed;margin:3px 0;width:100%}
  .catalog-group-label{padding:4px 9px 2px;font-size:10.5px;font-weight:700;color:#5c7282;letter-spacing:.02em}
  .catalog-menu button{text-align:left;border:0;background:transparent;height:auto;padding:6px 9px;border-radius:5px}
  .live-wrap{margin-left:auto;display:inline-flex;align-items:center;gap:4px;flex:none}
  .focus-pane-btn{margin-left:0;flex:none;height:22px;padding:0 8px;border-radius:999px;font-size:11px;font-weight:600;border:1px solid #cbd5de;background:#fff;color:#365268}
  .live-wrap + .focus-pane-btn{margin-left:4px}
  .focus-pane-btn.active{background:#e2effa;border-color:#84b4d8;color:#165685}
  .live-pill{display:inline-flex;align-items:center;gap:5px;height:22px;padding:0 8px;border-radius:999px;font-size:11px;font-weight:600;border:1px solid #cbd5de;background:#fff;color:#52667a}
  .live-pill.live-on{background:#e7f6ee;border-color:#96cfb1;color:#1b6142}
  .live-pill.live-busy{background:#e8f2fb;border-color:#99c2e6;color:#1b5583}
  .live-pill.live-err{background:#fef2f2;border-color:#f5b5b5;color:#a6261b}
  .live-dot{width:7px;height:7px;border-radius:50%;background:#9aa9b8;flex:none}
  .live-on .live-dot{background:#1d9b5f}
  .live-busy .live-dot{background:#2474b5;animation:live-pulse 1s ease-in-out infinite}
  .live-err .live-dot{background:#c53030}
  .live-refresh{height:22px;width:24px;padding:0;font-size:12px;border-radius:999px;display:inline-flex;align-items:center;justify-content:center}
  @keyframes live-pulse{0%,100%{opacity:1}50%{opacity:.35}}
  button,input,textarea{font:inherit;color:inherit;box-sizing:border-box}
  button,.formula input{min-width:0;background:white;border:1px solid #cbd5de;border-radius:4px;padding:3px 7px;height:27px}
  button{cursor:pointer;white-space:nowrap}
  button:hover:not(:disabled){background:#e6f0f7;border-color:#8aa8bf}
  button:disabled{opacity:.5;cursor:default}
  .formula output{width:55px;text-align:center;font-variant-numeric:tabular-nums;font-weight:600;color:#31557b}.formula input{flex:1}
  .body{position:relative;flex:1;min-height:0;background:#eef2f5}.port{position:absolute;inset:0;overflow:auto;overflow-anchor:none;outline:none;overscroll-behavior:contain}
  .space{position:relative;user-select:none;touch-action:none;background:white}.data,.rowhead,.colhead,.corner,.knob,.space textarea{position:absolute;box-sizing:border-box}
  .column-headers{position:sticky;top:0;width:100%;height:0;z-index:3}
  .row-headers{position:sticky;left:0;width:0;height:0;z-index:3}
  .corner-anchor{position:sticky;top:0;left:0;width:0;height:0;z-index:4}
  .data{display:flex;flex-direction:column;overflow:hidden;overflow-wrap:anywhere;border-right:1px solid #d4dbe3;border-bottom:1px solid #d4dbe3;padding:2px 4px;line-height:1.22}
  .excel-pane.google .data{padding-left:2px;padding-right:2px}
  .note-mark,.comment-mark{position:absolute;top:0;right:0;width:0;height:0;border-style:solid;border-width:0 8px 8px 0;pointer-events:none}
  .note-mark{border-color:transparent #1e293b transparent transparent}
  .comment-mark{border-color:transparent #f59e0b transparent transparent}
  .note-dot{position:absolute;top:9px;right:1px;width:4px;height:4px;border-radius:50%;background:#1e293b;pointer-events:none}
  .note-preview{position:fixed;z-index:70;max-width:280px;max-height:220px;overflow:auto;padding:7px 9px;background:#fffdf0;border:1px solid #d7c78a;border-radius:6px;box-shadow:0 6px 20px rgba(24,42,58,.18);pointer-events:none;font:12px/1.4 "Segoe UI",system-ui,sans-serif;color:#233547}
  .note-preview-head{font-size:11px;font-weight:700;color:#6b5c22;margin-bottom:3px}
  .note-preview-body{white-space:pre-wrap;overflow-wrap:anywhere}
  .pinned-comments{position:absolute;z-index:2;pointer-events:none;width:200px;max-height:130px;overflow:hidden;box-sizing:border-box;padding:5px 8px;border:1px solid #d5a64b;border-radius:4px;background:#fff8df;box-shadow:0 3px 9px #26384a33;color:#423517;font:12px/1.35 "Segoe UI",system-ui,sans-serif}
  .pinned-comments strong{display:block;font-size:11px;color:#805800}
  .pinned-comment{white-space:pre-wrap;overflow-wrap:anywhere}.pinned-comment+.pinned-comment{margin-top:4px;border-top:1px solid #ead8a4;padding-top:4px}
  .cell-value{display:block;flex:none;min-width:0;white-space:inherit;overflow-wrap:inherit}
  .data.selected-row{box-shadow:inset 0 0 0 100vmax #579cea18}.data.extra{box-shadow:inset 0 0 0 100vmax #2173461c}
  .selection-outline{position:absolute;z-index:1;box-sizing:border-box;pointer-events:none;border:2px solid #216b47;background:#2173461c}
  .rowhead,.colhead,.corner{display:grid;place-items:center;border-right:1px solid #c4cfd9;border-bottom:1px solid #c4cfd9;background:#eff3f7;color:#627288;font:11px system-ui;z-index:2}
  .rowhead.hilite,.colhead.hilite{background:#d4e8df;color:#20533d;font-weight:bold}.corner{z-index:3;cursor:cell}.rowhead,.colhead{cursor:pointer;user-select:none}
  .rowhead.movable,.colhead.movable{cursor:grab}
  .rowhead.drag-moving,.colhead.drag-moving{background:#dbeafe;color:#1d4ed8}
  .excel-pane.moving-axis,.excel-pane.moving-axis .port,.excel-pane.moving-axis .rowhead,.excel-pane.moving-axis .colhead{cursor:grabbing !important}
  .move-source{position:absolute;z-index:3;pointer-events:none;background:rgba(37,99,235,.09);outline:1px dashed #2563eb;outline-offset:-1px}
  .resize-handle{position:absolute;z-index:4;touch-action:none}.col-resize{right:0;top:0;bottom:0;width:7px;cursor:col-resize}.row-resize{bottom:0;left:0;right:0;height:7px;cursor:row-resize}.resize-handle:hover{background:#24764c55}.resize-guide{position:absolute;z-index:5;pointer-events:none;width:2px;background:#217346}.resize-guide.horizontal{height:2px}
  .move-guide{position:absolute;z-index:6;pointer-events:none;width:3px;background:#1d4ed8;box-shadow:0 0 0 1px rgba(255,255,255,.7)}.move-guide.horizontal{height:3px;width:auto}
  .hidden-col-btn{position:absolute;top:2px;transform:translateX(-50%);z-index:5;min-width:16px;height:16px;padding:0 3px;border-radius:999px;border:1px solid #93b4d0;background:#e8f2fc;color:#1d4ed8;font-size:10px;line-height:1;display:inline-flex;align-items:center;justify-content:center;cursor:pointer;box-shadow:0 1px 3px rgba(0,0,0,.15)}
  .hidden-col-btn:hover{background:#dbeafe;border-color:#2563eb}
  .knob{width:8px;height:8px;background:#267455;border:1px solid #fff;z-index:1;cursor:crosshair}.data.filling{outline:1px dashed #278460;outline-offset:-1px}
  .fill-preview{position:absolute;z-index:7;pointer-events:none;padding:2px 7px;border-radius:5px;background:#1e293b;color:#fff;font:600 11.5px/1.3 "Segoe UI",system-ui,sans-serif;white-space:nowrap;box-shadow:0 3px 10px rgba(0,0,0,.22)}
  .space textarea{padding:1px 4px;z-index:2;resize:none;min-width:50px;min-height:26px;line-height:1.22;border:2px solid #267455;outline:none;user-select:text}
  .empty{position:absolute;inset:0;display:flex;justify-content:center;align-items:center;flex-direction:column;gap:7px;color:#60748b;font-size:13px}.empty b{color:#35495e;font-size:16px}.sheet-icon{font-size:38px;color:#558877}.empty small{letter-spacing:.08em}
  .tabline{border-top:1px solid #d6dfe6;border-bottom:0;padding:3px 5px;gap:4px}
  .quick-tab-color-btn{flex:none;width:24px;height:24px;padding:0;display:inline-flex;align-items:center;justify-content:center}
  .quick-color-dot{width:12px;height:12px;border-radius:3px;border:1px solid #94a3b8}
  .file-tabline{display:flex;align-items:center;min-width:0;padding:3px 6px;border-top:1px solid #d6dfe6;background:#f4f7fa;flex:none}
  /* Keep its finder dialog available to keyboard shortcuts while hiding the strip. */
  .file-tabline.source-hidden{display:block;position:absolute;width:0;height:0;overflow:visible;visibility:hidden;padding:0;border:0}
  .file-tabline.source-hidden :global(dialog[open]){visibility:visible}
  .counter{flex:none;font-size:11px}
</style>
