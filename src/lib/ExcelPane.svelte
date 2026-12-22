<script>
  import { afterUpdate, onDestroy, tick } from 'svelte';
  import { assertOverlayEdit } from './text-overlay.js';
  import SheetTabs from './SheetTabs.svelte';
  import ExcelFormatBar from './excel/ExcelFormatBar.svelte';
  import AxisContextMenu from './excel/AxisContextMenu.svelte';
  import ExcelDialogs from './excel/ExcelDialogs.svelte';
  import { clampMenuPosition } from './ui/popover.js';
  import { assertSheetProvider, createLocalSheetProvider } from './services/sheet-provider.js';
  import { editorMove, dragSize } from './interaction.js';
  import { DisplayHeights, fixedDisplayRows, GOOGLE_DEFAULT_ROW_HEIGHT } from './display-heights.js';
  import { googleCellBorders } from './gsheet-borders.js';
  import { excelCellPresentation } from './theme.js';
  import { rangeTSV } from './clipboard-range.js';
  import { rememberWorkbookSheet, workbookStartSheet } from './restore-files.js';
  import { GoogleSheetClient } from './gsheet-client.js';
  import { googleSheetDraftStore } from './gsheet-drafts.js';
  import { parseInternalHyperlink } from './manager/report-sheet.js';
  import * as gsheetApi from './gsheet-api.js';
  import {
    LEFT, TOP, LIMIT, addr, letters, position, box, inside, selectedPoints, offsets, indexAt, scrollTopForRow,
    mergeIndex, intersectMerges, expandMergedRange, visibleCells, fromTSV, fillPlan, sheetMatches, matchCellText,
    pdfPageFromRow,
  } from './grid-model.js';

  export let enterDown = true;
  export let overlayRow = 0;
  export let dark = false;
  export let scrollStep = 80, onstate = () => {}, onoverlay = () => {}, onzoomchange = () => {};
  export let providerFactory = createLocalSheetProvider;
  export let ontoggletools = () => {};
  let book, model=null, info={sheets:[]}, fileName='', workbookKey='', sheetId='', status='Chưa mở Excel';
  let dirty=false, canUndo=false, canRedo=false, pending=0, frozen=false, tools=true;
  let syncState={status:'synced',pending:0,error:'',lastSyncedAt:0};
  let cell={r:1,c:1}, anchor=cell, extras=[], region=box(cell,cell), selected={}, draft='', editMode='';
  let selectionMode='cells';
  let editingAt=null, input, bar, port, formatBar, dialogs;
  let zoom=1, width=0, height=0, sx=0, sy=0;
  const zoomPresets=[25,50,75,90,100,125,200,500];
  let wrapModes=new Map();
  $: defaultStyle=info.liveSync?model?.defaultStyle||{}:{};
  $: defaultWrap=info.liveSync?defaultStyle.wrapMode||'overflow':'';
  $: currentWrapMode=selected.style?.wrapMode||(selected.style?.wrap?'wrap':wrapModes.get(sheetId+':'+addr(cell.r,cell.c)))||defaultWrap||'clip';
  let fontChoice='Times New Roman', fontSize='15';
  let views=new Map(), tail=Promise.resolve(), mergeTable=[], drag=null, fillEnd=0;
  let askLabel='', askValue='', askKind='', settle, modal='', query='', replacement='', scope='sheet';
  let matchCase=false,whole=false,hits=[],hitIndex=-1,findInfo='',matchSheet=0,working=false,queryVersion=0;
  let resizeDrag=null, resizeGuide=null, fixedRows=new Map(), gridFrame=0, dragPoint=null;
  let searchRegion,searchId, moreFor='';
  let tabForm='',tabValue='',tabError='';
  $: menuSheet=info.sheets.find(s=>s.id===moreFor);
  $: tabReason=info.liveSync&&syncState.metadataUncertain?'Hãy tải lại Google Sheet trước khi thao tác sheet.':info.readOnly?'Workbook có chữ ký số và đang ở chế độ chỉ đọc.':info.structLocked?'Cấu trúc workbook đang được bảo vệ.':'';
  let rowError='', axisMenu=null;
  $: if(!model||frozen)axisMenu=null;
  $: editReason=info.liveSync&&syncState.metadataUncertain?'Hãy tải lại Google Sheet trước khi chỉnh sửa.':
    info.readOnly?'Workbook đang ở chế độ chỉ đọc.':model?.protected?'Sheet đang được bảo vệ.':'';
  $: editDisabled=!model||frozen||!!editReason;
  $: rowReason=editReason||(selectionMode==='columns'||selectionMode==='sheet'||extras.length?'Chọn một ô hoặc các hàng liền nhau bằng số hàng ở mép trái để chèn hoặc xóa.':'');
  $: colReason=editReason||(selectionMode==='rows'||selectionMode==='sheet'||extras.length?'Chọn một ô hoặc các cột liền nhau bằng tên cột ở mép trên để chèn hoặc xóa.':'');
  const cellOf=(r,c)=>model?.cells[addr(r,c)]||{};
  const empty={cells:[],rows:[],cols:[]};
  const clamp=(v,min,max)=>Math.max(min,Math.min(max,v));

  $: region=selectionMode==='sheet' ? {r1:1,c1:1,r2:nr,c2:nc}
    : selectionMode==='rows' ? {r1:Math.min(anchor.r,cell.r),c1:1,r2:Math.max(anchor.r,cell.r),c2:nc}
    : selectionMode==='columns' ? {r1:1,c1:Math.min(anchor.c,cell.c),r2:nr,c2:Math.max(anchor.c,cell.c)}
    : (cell.r===anchor.r&&cell.c===anchor.c ? box(anchor,cell) : expandMergedRange(box(anchor,cell),mergeTable,nr,nc));
  $: extraKeys=new Set(extras.map(p=>addr(p.r,p.c)));
  $: selected=model?.cells[addr(cell.r,cell.c)]||{};
  $: selectedLink=selected?.formula?parseInternalHyperlink(selected.raw):null;
  $: if(!editMode) draft=String(selected.raw??'');
  $: selectedStyle={...defaultStyle,...selected.style};
  $: fontChoice=selectedStyle.font||'Times New Roman';
  $: fontSize=String(selectedStyle.size||15);
  $: nr=Math.min(100000,Math.max(1,model?.maxRow||1));
  $: nc=Math.min(512,Math.max(1,model?.maxCol||1));
  $: scale=zoom;
  $: xs=offsets(nc,model?.widths,80,scale);
  let heightLayout, heightModel, heightScale, ys=new Float64Array(2);
  let indexedMerges, mergeLookup=[];
  const gridWindow={};
  let measurementVersion=0, lastMeasurementVersion=-1, measuredView;
  $: invalidateMeasurements(model,heightLayout,wrapModes);
  function invalidateMeasurements(){measurementVersion++;}
  let pendingOverlayRow;
  $: pendingOverlayRow=overlayRow;
  $: configureHeights(model,nr,scale,info.liveSync);
  $: mergeTable=getMergeLookup(model?.merges);
  function getMergeLookup(merges){
    if(merges!==indexedMerges){indexedMerges=merges;mergeLookup=mergeIndex(merges);}
    return mergeLookup;
  }
  $: intersectingMerges=model?intersectMerges(mergeTable,region.r1,region.r2,region.c1,region.c2):[];
  $: exactMerged=intersectingMerges.length===1&&intersectingMerges[0].r1===region.r1&&intersectingMerges[0].c1===region.c1&&intersectingMerges[0].r2===region.r2&&intersectingMerges[0].c2===region.c2;
  $: canMerge=!editDisabled&&selectionMode==='cells'&&!extras.length&&(region.r2>region.r1||region.c2>region.c1)&&!exactMerged;
  $: canUnmerge=!editDisabled&&!extras.length&&intersectingMerges.length>0;
  $: outline=selectionMode==='cells' && region.r1===region.r2 && region.c1===region.c2
    ? expandMergedRange(region,mergeTable,nr,nc) : region;
  $: view=model?visibleCells(xs,ys,mergeTable,sx,sy,width,height,gridWindow):empty;
  $: sheetOptions=sheetMatches(info.sheets,query);
  $: onstate({dirty:dirty||pending>0||!!editMode&&draft!==String(selected.raw??''),fileName:model?fileName:'',workbookKey:model?(workbookKey||info.spreadsheetId||''):'',sheet:model?.name||'',cell:model?addr(cell.r,cell.c):'',status,canUndo,canRedo,editing:!!editMode,sheetIndex:info.sheets.findIndex(s=>s.id===sheetId),sheetCount:info.sheets.length,sheets:info.sheets,sheetId,frozen,canReorderSheets:!info.readOnly&&!info.structLocked&&!(info.liveSync&&syncState.metadataUncertain),liveSync:!!info.liveSync,syncState});
  $: onoverlay({model, sheetId, workbook:book, editable:!!book&&!!model&&!frozen&&!pending&&!editMode&&!info.readOnly&&!model?.protected&&!(info.liveSync&&syncState.metadataUncertain)});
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
    ys=next;sy=dest;
    tick().then(()=>{
      // Apply after the scrollable surface has its new height. A later
      // navigation or batch of measurements takes precedence.
      if(port && ys===next && Math.abs(sy-dest)<1){
        port.scrollTop=dest;sy=port.scrollTop;
      }
    });
  }
  function configureHeights(sheet, rows, factor, liveSync){
    if (heightModel === sheet && heightScale === factor && heightLayout.base.length === rows+1) return;
    const at=heightModel && heightModel.id===sheet?.id ? topAnchor(ys,sy) : null;
    heightModel=sheet; heightScale=factor;
    const fixed=fixedDisplayRows(sheet?.heights,fixedRows.get(sheet?.id),liveSync);
    heightLayout=new DisplayHeights(rows,sheet?.heights,factor,fixed,liveSync?GOOGLE_DEFAULT_ROW_HEIGHT:24);
    installHeights(heightLayout.base,at);
  }
  afterUpdate(()=>{
    if(!port || !model || !heightLayout) return;
    if(view!==measuredView||measurementVersion!==lastMeasurementVersion){
      measuredView=view;lastMeasurementVersion=measurementVersion;
      const cells=port.querySelectorAll('.cell-value');
      let changed=false;
      for(const label of cells){
        const node=label.parentElement;
        // Measure the rendered text only when the cells or their layout change.
        const required=label.textContent?label.getBoundingClientRect().height+4+(node.offsetHeight-node.clientHeight):0;
        if(heightLayout.measure(node.id,Number(node.getAttribute('aria-rowindex')),Number(node.dataset.endrow),required))changed=true;
      }
      if(changed){installHeights(heightLayout.offsets(),topAnchor(ys,sy));return;}
    }
    if(!pendingOverlayRow || frozen || editMode || port.clientHeight<=TOP) return;
    const previous=port.scrollTop;
    const next=scrollTopForRow(ys,pendingOverlayRow,previous,port.clientHeight-TOP);
    if(Math.abs(next-previous)>0.5) {
      port.scrollTop=next;
      sy=port.scrollTop;
      // A newly visible wrapped row may be measured on the next render.
      if(sy!==previous) return;
    }
    pendingOverlayRow=0;
  });

  function editRect(p,mt,xx,yy){
    const m=intersectMerges(mt,p.r,p.r,p.c,p.c)[0]||{r1:p.r,r2:p.r,c1:p.c,c2:p.c};
    return rect(m.r1,m.c1,m.r2,m.c2,xx,yy);
  }
  function rect(r,c,r2,c2,xx,yy){
    return 'left:'+(LEFT+xx[c-1])+'px;top:'+(TOP+yy[r-1])+'px;width:'+(xx[Math.min(xx.length-1,c2)]-xx[c-1])+'px;height:'+(yy[Math.min(yy.length-1,r2)]-yy[r-1])+'px;';
  }
  function styles(cellStyle={},factor=1,mode='',hasText=false,defaults={},isDark=false){
    const s={...defaults,...cellStyle};
    const family=String(s.font||'Calibri').replace(/[^\p{L}\p{N} _-]/gu,'').slice(0,100);
    const align=['left','center','right'].includes(s.align)?s.align:'left';
    const {background:bg,color}=excelCellPresentation(cellStyle,defaults,hasText,isDark);
    const wrapCss=mode==='overflow'?'white-space:pre;overflow:visible;':mode==='clip'?'white-space:pre;overflow:hidden;':'white-space:pre-wrap;overflow:hidden;';
    return 'font-family:"'+family+'",Arial,sans-serif;font-size:'+clamp((s.size||11)*4/3*factor,4,200)+'px;'+
      (s.bold?'font-weight:700;':'')+(s.italic?'font-style:italic;':'')+(s.underline?'text-decoration:underline;':'')+
      'color:'+color+';background-color:'+bg+';text-align:'+align+';'+
      'justify-content:'+({top:'flex-start',center:'center',bottom:'flex-end'}[s.valign]||'center')+';'+wrapCss;
  }
  function brief(err){status=err?.message||String(err);findInfo=status;}
  function fire(task){Promise.resolve(task).catch(brief);}
  function serial(fn){const op=tail.then(fn);tail=op.catch(brief);return op;}
  function state(s){if(!s)return;dirty=!!s.dirty;canUndo=!!s.canUndo;canRedo=!!s.canRedo;}
  function ready(){if(!model||frozen) return false;if(info.liveSync&&syncState.metadataUncertain){status='Hãy tải lại Google Sheet trước khi sửa nội dung.';return false;}if(info.readOnly||model.protected){status='Workbook hoặc sheet đang ở chế độ chỉ đọc.';return false;}return true;}
  function syncDraft(){if(!editMode)return Promise.resolve();return commitEdit();}
  function remember(){if(model)views.set(sheetId,{cell,anchor,extras,selectionMode,sx:port?.scrollLeft||0,top:topAnchor(ys,port?.scrollTop||0)});}
  async function setSheet(id,loaded,restore=true){
    const switchingSheet=id!==sheetId || !restore;
    const next=loaded||await book.sheet(id);
    book?.setActiveSheet?.(id);
    model=next;sheetId=id;editMode='';editingAt=null;
    if(next.color)info={...info,sheets:info.sheets.map(s=>s.id===id?{...s,color:next.color}:s)};
    const v=(restore&&views.get(id))||{};
    const inBounds=p=>({r:clamp(p.r,1,next.maxRow),c:clamp(p.c,1,next.maxCol)});
    cell=inBounds(v.cell||{r:1,c:1});anchor=inBounds(v.anchor||cell);extras=(v.extras||[]).filter(p=>p.r<=next.maxRow&&p.c<=next.maxCol);
    selectionMode=v.selectionMode||'cells';
    await tick();if(port){port.scrollLeft=v.sx||0;port.scrollTop=anchorOffset(ys,v.top);sy=port.scrollTop;}status=next.name;
    rememberWorkbookSheet(workbookKey,id,next.name);
    if(switchingSheet)pendingOverlayRow=overlayRow;
  }
  export async function load(bytes,name,key='',openOptions) {
    return loadProvider(providerFactory(),name,bytes,key,openOptions);
  }
  export async function loadProvider(provider,name,source=undefined,key='',openOptions) {
    const candidate=assertSheetProvider(provider);
    await tail;
    frozen=true;
    try{
      const data=source===undefined?await candidate.info():await candidate.open(source,openOptions);
      const id=workbookStartSheet(data,key);
      if(!id)throw Error('Workbook không có sheet hiển thị.');
      const first=await candidate.sheet(id);
      const old=book;book=candidate;info=data;views=new Map();fixedRows=new Map();wrapModes=new Map();fileName=name;workbookKey=key;syncState={status:'synced',pending:0,error:'',lastSyncedAt:0};state({});
      await setSheet(id,first,false);old?.close();hits=[];return true;
    }catch(e){if(book!==candidate)candidate.close();throw e;}finally{frozen=false;}
  }
  export async function loadGoogleSheet(url,{onSyncState,manualSave=false}={}) {
    await tail;
    const candidate=new GoogleSheetClient(gsheetApi,{
      pollMs:0,
      manualSave,
      draftStore:googleSheetDraftStore,
      onSyncState:s=>{if(candidate===book)syncState=s;onSyncState?.(s);},
      getEditingCell:()=>editMode&&editingAt?{sheetId,address:addr(editingAt.r,editingAt.c)}:null,
      onRemoteUpdate:(id,patch,updatedSheet,historyState)=>{
        if(candidate!==book||id!==sheetId||!model)return;
        if(updatedSheet){
          if(Math.min(100000,updatedSheet.maxRow)!==nr)fixedRows.delete(id);
          model=updatedSheet;
          const inBounds=p=>({r:clamp(p.r,1,model.maxRow),c:clamp(p.c,1,model.maxCol)});
          cell=inBounds(cell);anchor=inBounds(anchor);
          extras=extras.filter(p=>p.r<=model.maxRow&&p.c<=model.maxCol);
          const tab=info.sheets.find(s=>s.id===id);
          if(tab&&tab.color!==model.color)info={...info,sheets:info.sheets.map(s=>s.id===id?{...s,color:model.color}:s)};
          state(historyState);
          hits=[];queryVersion++;
          return;
        }
        if(!patch)return;
        for(const [k,v] of Object.entries(patch)){
          if(v){
            model.cells[k]=v;
            const p=position(k);
            if(p){model.maxRow=Math.max(model.maxRow,p.r);model.maxCol=Math.max(model.maxCol,p.c);}
          }else delete model.cells[k];
        }
        model=model;
      }
    });
    frozen=true;
    try{
      const data=await candidate.open(url);
      const id=data.active||data.sheets[0]?.id;
      if(!id)throw Error('Google Sheet không có tab hiển thị.');
      const first=await candidate.sheet(id);
      const old=book;book=candidate;info=data;views=new Map();fixedRows=new Map();wrapModes=new Map();fileName=data.name||'Google Sheet';workbookKey='';syncState=candidate.getSyncState();state(data);
      await setSheet(id,first,false);old?.close();hits=[];
      if(first.truncated)status='Đã mở '+fileName+' (giới hạn hiển thị 100.000 hàng × 512 cột).';
      return {spreadsheetId:data.spreadsheetId,name:fileName,url,liveSync:true};
    }catch(e){if(book!==candidate)candidate.close();throw e;}finally{frozen=false;}
  }
  export async function retryGoogleSync(){
    if(!book?.liveSync)return false;
    await syncDraft();
    return serial(async()=>{
      try{
        await book.retryFailed();
        await book.pollNow();
        const result=book.getSyncState();
        if(result.status==='error')throw Error(result.error);
        return true;
      }
      catch(error){
        if(book.getSyncState().status==='conflict')return false;
        throw error;
      }
      finally{state(await book.info());}
    });
  }
  export function resolveGoogleDraftConflict(conflict,keepDraft){
    return serial(async()=>{
      await book.resolveDraftConflict(conflict,keepDraft);
      state(await book.info());
    });
  }
  export async function setGoogleManualSave(enabled){
    if(!book?.liveSync)return;
    await syncDraft();
    return serial(async()=>{await book.setManualSave(enabled);state(await book.info());});
  }
  export async function keepGoogleDraft(){
    await syncDraft();
    await tail;
  }
  export async function reloadGoogleSheet(discardDrafts=false){
    if(!book?.liveSync||frozen)return false;
    await syncDraft();
    frozen=true;
    try{
      const result=await serial(async()=>{
        remember();
        const reloaded=await book.reload({discardDrafts});
        info=reloaded.info;
        state(info);
        await setSheet(reloaded.sheet.id,reloaded.sheet,true);
        hits=[];queryVersion++;
        return true;
      });
      status='Đã tải lại Google Sheet '+fileName;
      return result;
    }finally{frozen=false;}
  }
  export function getSnapshot(){
    return model?{
      fileName,sheetId,sheetName:model.name,providerKind:book?.kind||(book?.liveSync?'gsheet':'local'),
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
  export async function markSaved(keepHistory=false,name=fileName){state(await book.markSaved(keepHistory));fileName=name;status='Đã lưu '+fileName;}
  export function finishExport(){frozen=false;}
  export function hasPendingChanges(){return dirty||!!pending||!!editMode&&draft!==String(selected.raw??'');}
  export async function editOverlayCell(target,value){
    // Never retarget an overlay edit to the current selection or a different sheet.
    await tail;
    const snapshot={model,sheetId,workbook:book,editable:!!book&&!!model&&!frozen&&!pending&&!editMode&&!info.readOnly&&!model?.protected&&!(info.liveSync&&syncState.metadataUncertain)};
    assertOverlayEdit(target,snapshot);
    if(String(value)===target.raw)return;
    // Overlay edits are literal text; escape Excel's formula/apostrophe convention.
    const literal=/^[=']/.test(value)?"'"+value:value;
    await queueEdit(target.sheetId,[{r:target.row,c:target.col,value:literal}]);
    status='Đã sửa '+target.address+' · '+model.name;
  }
  export function getLocation(){return model?{sheetId,sheet:model.name,cell:addr(cell.r,cell.c)}:null;}
  export function getPdfPageForCell(address){return pdfPageFromRow(model?.cells,address);}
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
  export function focusGrid(){port?.focus({preventScroll:true});}
  export function setEditTools(value){fire(syncDraft());tools=!!value;}
  export function scrollByPx(d){if(port)port.scrollTop+=d;}
  export function fitWidth(){setZoomPercent(100);}
  export function zoomBy(f){if(Number.isFinite(f)&&f>0)setZoomPercent(zoom*f*100);}
  export function setZoomPercent(pct){if(Number.isFinite(pct)&&pct>0){zoom=clamp(pct/100,.25,5);onzoomchange(zoom);}}
  export function resetView(){setZoomPercent(100);if(port){port.scrollTop=0;port.scrollLeft=0;}}
  onDestroy(()=>{book?.close();settle?.(null);cancelAnimationFrame(gridFrame);});

  export function selectSheet(id){changeSheet(id,false);}
  export function sheetMenu(id){fire(openTabMenu(id));}
  export function markSheetBlack(id){
    const sheet=info.sheets.find(s=>s.id===id);
    if(!sheet||sheet.color==='#000000'||tabReason)return;
    return mutateSheet(id,'color','#000000',{keepSelection:true,focus:false});
  }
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
  export async function stepSheet(delta,expectedId){
    if(frozen||!book)return false;
    await syncDraft();
    if(frozen)return false;
    frozen=true;
    try{return await serial(async()=>{
      const i=info.sheets.findIndex(s=>s.id===sheetId), next=i+Math.sign(delta);
      if(i<0||next<0||next>=info.sheets.length)return false;
      const id=info.sheets[next].id;
      if(expectedId&&id!==expectedId)return false;
      remember();await setSheet(id);return true;
    });}finally{frozen=false;}
  }
  function queueEdit(id,changes,resolveFormat=null){
    if(!changes.length)return Promise.resolve();
    if(changes.length>LIMIT)return Promise.reject(Error('Mỗi thao tác tối đa 50.000 ô.'));
    pending++;
    return serial(async()=>{
      if(resolveFormat){
        const format=await resolveFormat();
        for(const change of changes)change.format=format;
      }
      const result=await book.edit(id,changes);state(result);hits=[];queryVersion++;
      if(sheetId===id){
        if(result.cells){
          for(const [k,v] of Object.entries(result.cells)){if(v) model.cells[k]=v;else delete model.cells[k];}
          for(const p of changes){model.maxRow=Math.max(model.maxRow,p.r);model.maxCol=Math.max(model.maxCol,p.c);}
          model=model;
        }else model=await book.sheet(id);
      }
    }).finally(()=>{pending--;});
  }
  export function commitEdit(){
    if(!editMode||!editingAt)return Promise.resolve();
    const id=sheetId,p=editingAt,v=draft,old=String(cellOf(p.r,p.c).raw??'');
    editMode='';editingAt=null;
    if(old===v)return Promise.resolve();
    return queueEdit(id,[{...p,value:v}]).catch(e=>{if(sheetId===id&&!editMode){
      select(p);editingAt=p;editMode='cell';draft=v;tick().then(()=>input?.focus());
    }throw e;});
  }
  function startEdit(value,where='cell'){
    if(!ready())return;
    editingAt={...cell};draft=value??String(cellOf(cell.r,cell.c).raw??'');editMode=where;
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
  }
  function move(dr,dc,extend=false){
    const m=intersectMerges(mergeTable,cell.r,cell.r,cell.c,cell.c)[0];
    const r=clamp((dr>0&&m?m.r2:cell.r)+dr,1,nr),c=clamp((dc>0&&m?m.c2:cell.c)+dc,1,nc);
    const p=canonical(r,c);select(p,extend);reveal(p);
  }
  function editorKey(e){
    if(e.isComposing)return;
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();editingAt=null;editMode='';draft=String(selected.raw??'');focusGrid();}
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
    if(info.liveSync){format({wrapMode:mode});focusGrid();return;}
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
    const id=sheetId, q=info.liveSync&&mode==='unmerge'&&region.r1===region.r2&&region.c1===region.c2
      ? {...intersectingMerges[0]} : {...region};
    working=true;pending++;frozen=true;
    try{
      await syncDraft();
      await serial(async()=>{
        if(info.liveSync&&mode==='merge'){
          const anchorRef=addr(q.r1,q.c1);
          const losesContent=Object.entries(model.cells).some(([ref,value])=>{
            if(ref===anchorRef||String(value.raw??'')==='')return false;
            const p=position(ref);
            return p&&inside(q,p.r,p.c);
          });
          if(losesContent&&await ask('Gộp vùng này và xóa nội dung ở các ô ngoài '+anchorRef+'?','confirm')===null)return;
        }
        state(await book.merge(id,q,mode));
        hits=[];queryVersion++;
        if(id===sheetId){
          model=await book.sheet(id);
          if(mode==='merge')select({r:q.r1,c:q.c1});
          else if(selectionMode==='cells'){anchor={r:q.r1,c:q.c1};cell={r:q.r2,c:q.c2};}
          await tick();reveal(cell);
          status=(mode==='merge'?'Đã gộp vùng ':'Đã hủy gộp vùng ')+addr(q.r1,q.c1)+':'+addr(q.r2,q.c2)+(info.liveSync?'.':'. Ctrl+Z / ⌘Z để hoàn tác.');
        }
      });
      focusGrid();
    }finally{pending--;frozen=false;working=false;}
  }
  function format(patch,toggleField){
    if(!ready())return;
    fire((async()=>{
      const id=sheetId, changes=points().map(p=>({...p,format:patch}));
      const ref=addr(cell.r,cell.c);
      const toggle=info.liveSync&&toggleField?async()=>{
        const sheet=await book.sheet(id);
        const current=sheet.cells[ref]?.style?.[toggleField]??sheet.defaultStyle?.[toggleField];
        return {[toggleField]:!current};
      }:null;
      await syncDraft();
      try{await queueEdit(id,changes,toggle);}
      catch(error){if(id===sheetId)model=model;throw error;}
    })());
  }
  async function history(redo){
    if(frozen||!book)return;await syncDraft();return serial(async()=>{
      remember();state(await (redo?book.redo():book.undo()));info=await book.info();
      await setSheet(info.sheets.some(s=>s.id===sheetId)?sheetId:info.active||info.sheets[0].id);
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
    const mod=e.ctrlKey||e.metaKey,k=e.key.toLowerCase(),dir={arrowup:[-1,0],w:[-1,0],arrowdown:[1,0],s:[1,0],arrowleft:[0,-1],a:[0,-1],arrowright:[0,1],d:[0,1]};
    if(e.altKey)return;
    if(mod&&k==='a'){e.preventDefault();selectAll();return;}
    if(mod&&!e.shiftKey&&k===' '){e.preventDefault();selectColumn(cell.c);return;}
    if(!mod&&e.shiftKey&&k===' '){e.preventDefault();selectRow(cell.r);return;}
    if(selectionMode==='rows'&&!mod&&e.shiftKey&&['arrowup','arrowdown'].includes(k)){
      e.preventDefault();selectRow(clamp(cell.r+dir[k][0],1,nr),true);reveal(cell);return;
    }
    if(selectionMode==='columns'&&!mod&&e.shiftKey&&['arrowleft','arrowright'].includes(k)){
      e.preventDefault();selectColumn(clamp(cell.c+dir[k][1],1,nc),true);
      revealColumn(cell.c);return;
    }
    if(!mod&&dir[k]){e.preventDefault();move(...dir[k],e.shiftKey);return;}
    if(mod&&['pageup','pagedown'].includes(k)){e.preventDefault();const idx=info.sheets.findIndex(s=>s.id===sheetId);changeSheet(info.sheets[clamp(idx+(k==='pagedown'?1:-1),0,info.sheets.length-1)].id);return;}
    if(mod&&['z','y','b','i','u','d'].includes(k)){e.preventDefault();if(k==='z'||k==='y')fire(history(k==='y'||e.shiftKey));
      else if(k==='d')fire(fillDown());else {const prop={b:'bold',i:'italic',u:'underline'}[k];format({[prop]:!selectedStyle[prop]},prop);}return;}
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
  function clearDrag(){drag=null;fillEnd=0;resizeDrag=null;resizeGuide=null;dragPoint=null;cancelAnimationFrame(gridFrame);gridFrame=0;}
  async function applyLayout(id,options,fixHeight=false){
    pending++;
    try{
      await syncDraft();
      await serial(async()=>{
        state(await book.layout(id,options));
        if(fixHeight){
          const rows=fixedRows.get(id)||new Map();
          for(const [index,size] of Object.entries(options.rows))rows.set(Number(index),size);
          fixedRows.set(id,rows);
        }
        if(options.autoRows){
          const rows=fixedRows.get(id);
          for(const row of options.autoRows)rows?.delete(row);
        }
        if(id===sheetId)model=await book.sheet(id);
      });
    }finally{pending--;}
  }
  async function applyResize(d){
    if(!d||d.value===undefined||!ready()||d.id!==sheetId)return;
    const vals=Object.fromEntries(d.indices.map(n=>[n,d.value]));
    await applyLayout(d.id,{[d.kind]:vals},d.kind==='rows');
  }
  function down(e){
    if(frozen||!model||e.button!==0||e.target===input||e.target?.closest('textarea'))return;
    const handle=e.target.closest('.resize-handle');if(handle){beginResize(e,handle);return;}
    const heading=e.target.closest('.rowhead,.colhead');
    if(heading || e.target.closest('.corner')){
      e.preventDefault();if(editMode)fire(syncDraft());focusGrid();
      if(heading){
        if(heading.dataset.col){selectColumn(Number(heading.dataset.col),e.shiftKey);drag='columns';}
        else {selectRow(Number(heading.dataset.row),e.shiftKey);drag='rows';}
        port.setPointerCapture?.(e.pointerId);
      }
      else selectAll();
      return;
    }
    if(!e.target.closest('.data,.knob'))return;
    const p=hit(e),fill=!!e.target.closest('.knob');e.preventDefault();
    if(editMode)fire(syncDraft());focusGrid();
    if(!fill)select(p,e.shiftKey,e.ctrlKey||e.metaKey);
    drag=fill?'fill':'range';fillEnd=0;port.setPointerCapture?.(e.pointerId);
  }
  function dragging(e){
    if(!drag||!port?.hasPointerCapture?.(e.pointerId))return;
    if(drag==='resize'){resizeMotion(e);return;}
    dragPoint={clientX:e.clientX,clientY:e.clientY,pointerId:e.pointerId};
    extendDrag();
    if(!gridFrame)gridFrame=requestAnimationFrame(scrollGridDrag);
  }
  function extendDrag(){
    if(!dragPoint||!drag||drag==='resize')return false;
    const e=dragPoint,b=port.getBoundingClientRect();
    const x=e.clientX-b.left,y=e.clientY-b.top;
    let dx=0,dy=0;
    if(drag==='columns'||drag==='range'){
      if(x>b.width-14)dx=Math.max(4,Math.min(45,(x-b.width+14)/3+4));
      else if(x<LEFT)dx=-Math.max(4,Math.min(45,(LEFT-x)/3+4));
    }
    if(drag==='rows'||drag==='range'||drag==='fill'){
      if(y>b.height-14)dy=Math.max(4,Math.min(45,(y-b.height+14)/3+4));
      else if(y<TOP)dy=-Math.max(4,Math.min(45,(TOP-y)/3+4));
    }
    if(dx)port.scrollLeft+=dx;if(dy)port.scrollTop+=dy;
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
    const d=drag,end=fillEnd,resize=resizeDrag;clearDrag();
    if(port?.hasPointerCapture?.(e.pointerId))port.releasePointerCapture(e.pointerId);
    if(d==='fill'&&end>region.r2)fire(fillDown(end,true));
    if(d==='resize')fire(applyResize(resize));
  }
  async function fillDown(end=region.r2,series=false){
    if(!ready())return;
    const q={...region};
    if(!series){if(q.r1===q.r2){if(q.r1===1)return;q.r1--;}q.r2=q.r1;}
    const changes=fillPlan(model,q,end,series).filter(p=>String(cellOf(p.r,p.c).raw??'')!==p.value);
    if(!changes.length)return;
    if(changes.some(p=>{const a=canonical(p.r,p.c);return a.r!==p.r||a.c!==p.c;}))throw Error('Vùng điền có ô gộp.');
    if(series && changes.some(p=>String(cellOf(p.r,p.c).raw??'')!=='')&&await ask('Thay giá trị trong '+changes.length+' ô?','confirm')===null)return;
    await queueEdit(sheetId,changes);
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
    askLabel=label;askKind=kind;askValue=String(value);dialogs?.showAsker();
    return new Promise(resolve=>settle=resolve);
  }
  function resolveAsk(ok){const f=settle;settle=null;dialogs?.closeAsker();f?.(ok?askValue:null);}
  export async function findSheet(){if(!book||frozen)return;await syncDraft();modal='sheets';query='';matchSheet=0;await dialogs?.showLookup(true);}
  export async function find(replace=false){if(!book||frozen)return;await syncDraft();searchRegion={...region};searchId=sheetId;
    modal=replace?'replace':'find';query='';replacement='';hits=[];hitIndex=-1;findInfo='';await dialogs?.showLookup(true);}
  function closeLookup(){queryVersion++;dialogs?.closeLookupDialog();modal='';focusGrid();}
  function invalidate(){hits=[];hitIndex=-1;findInfo='';queryVersion++;}
  function regexFor(s){const escaped=s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');return new RegExp(whole?'^'+escaped+'$':escaped,matchCase?'g':'gi');}
  async function collect(){
    const version=queryVersion, re=regexFor(query), out=[];
    const subset=scope==='all'?info.sheets:info.sheets.filter(s=>s.id===searchId);
    const range=scope==='selection'?searchRegion:null;
    for(const s of subset){
      const matches=typeof book.search==='function'
        ? await book.search(s.id,re,range,LIMIT-out.length)
        : collectFromGrid(s.id,s.id===sheetId?model:await book.sheet(s.id),re,range,LIMIT-out.length);
      if(version!==queryVersion)throw Error('Đã thay đổi điều kiện tìm.');
      out.push(...matches);
    }
    return out;
  }
  function collectFromGrid(id,sheet,pattern,range,limit){
    const matches=[];
    for(const address in sheet.cells){
      const {raw,formula}=sheet.cells[address];
      const match=matchCellText(pattern,address,raw,formula,range);
      if(!match)continue;
      if(matches.length>=limit)throw Error('Quá 50.000 kết quả. Thu hẹp phạm vi tìm.');
      matches.push({...match,id});
    }
    return matches.sort((a,b)=>a.r-b.r||a.c-b.c);
  }
  async function searchRun(mode){
    if(working||!query)return;working=true;
    try{
      if(!hits.length)hits=await collect();
      if(!hits.length){findInfo='Không tìm thấy ô phù hợp.';return;}
      if(mode==='all'||mode==='one'){
        if(mode==='one'&&hitIndex<0){findInfo='Chọn Tìm tiếp để xem ô trước khi thay.';return;}
        const targets=mode==='all'?hits:[hits[hitIndex]];
        if(mode==='all'&&await ask('Thay nội dung tại '+targets.length+' ô?','confirm')===null)return;
        const batches=new Map();for(const h of targets){if(!batches.has(h.id))batches.set(h.id,[]);batches.get(h.id).push({r:h.r,c:h.c,value:h.raw.replace(regexFor(query),()=>replacement)});}
        await serial(async()=>{
          state(await book.editMany([...batches].map(([id,changes])=>({id,changes}))));
          model=await book.sheet(sheetId);
        });
        hits=[];hitIndex=-1;findInfo='Đã thay '+targets.length+' ô.';return;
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
  async function mutateSheet(id,action,value,{keepSelection=false,focus=true}={}){
    if(working||frozen||!book||!id)return;
    const previous=info.sheets.findIndex(s=>s.id===id);
    if(previous<0)return;
    const oldName=info.sheets[previous].name;
    tabError='';working=true;pending++;frozen=true;
    let sheetActionApplied=false;
    try{
      await syncDraft();
      await serial(async()=>{
        remember();state(await book.sheetAction(id,action,value));sheetActionApplied=true;info=await book.info();
        const active=keepSelection?sheetId:action==='clone'?info.active:action==='delete'?
          (sheetId!==id?sheetId:info.sheets[Math.min(previous,info.sheets.length-1)].id):id;
        await setSheet(info.liveSync && action!=='clone' && action!=='delete' ? sheetId : active);hits=[];queryVersion++;
      });
      status={rename:'Đã đổi tên sheet thành '+value,clone:'Đã tạo bản sao '+model.name,
        delete:'Đã xóa sheet '+oldName,color:'Đã cập nhật màu tab '+oldName,
        move:'Đã chuyển '+oldName+' đến vị trí '+(Number(value)+1)}[action]+'.';
      if(dialogs?.isLookupOpen())closeLookup();else if(focus)focusGrid();
      return true;
    }catch(e){
      tabError=info.liveSync&&sheetActionApplied?'Đã thực hiện thao tác sheet, nhưng không tải lại được dữ liệu. Hãy tải lại Google Sheet để kiểm tra.':e?.message||String(e);status=tabError;
      if(!dialogs?.isLookupOpen()){moreFor=id;tabForm='';modal='tab';await dialogs?.showLookup(false);}
      return false;
    }finally{working=false;pending--;frozen=false;}
  }
  function selectedDimensions(kind){
    const rows=kind==='rows', start=rows?region.r1:region.c1, end=rows?region.r2:region.c2;
    const indices=new Set(Array.from({length:end-start+1},(_,i)=>start+i));
    for(const p of extras)indices.add(rows?p.r:p.c);
    return Array.from(indices);
  }
  async function fitRowHeights(){
    if(!ready())return;
    const id=sheetId;
    if(info.liveSync){
      await applyLayout(id,{autoRows:selectedDimensions('rows')});
      return;
    }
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
    if(Object.keys(sizes).length)await applyLayout(id,{rows:sizes});
  }
  async function resizeDim(kind){
    if(!ready())return;
    const id=sheetId, indices=selectedDimensions(kind);
    const n=Number(await ask(kind==='rows'?'Chiều cao hàng (px)':'Chiều rộng cột (px)','text',kind==='rows'?model.heights?.[cell.r]??24:model.widths?.[cell.c]??80));
    if(!Number.isFinite(n)||n<=0)return;
    const vals=Object.fromEntries(indices.map(i=>[i,info.liveSync?Math.max(1,Math.round(n)):n]));
    await applyLayout(id,{[kind]:vals},info.liveSync&&kind==='rows');
  }
  async function showAxisMenu(kind,e){
    if(!model||frozen)return;
    const cls=kind==='col'?'.col-menu-trigger':'.row-menu-trigger';
    const trigger=e?.currentTarget?.closest?.(cls);
    if(axisMenu?.kind===kind&&trigger){axisMenu=null;return;}
    const b=trigger?trigger.getBoundingClientRect():null;
    const rawX=b?b.left:(e?.clientX??120), rawY=b?b.bottom+4:(e?.clientY??120);
    formatBar?.closePopups();
    await syncDraft();rowError='';
    const reason=kind==='col'?colReason:rowReason;
    const pos=clampMenuPosition(rawX,rawY,220,reason?176:146,window.innerWidth,window.innerHeight,6);
    axisMenu={kind,...pos};
  }
  function gridContext(e){
    const target=e.target.closest('.colhead,.rowhead,.data');
    if(!target||frozen||!model)return;
    e.preventDefault();
    if(target.classList.contains('colhead')){
      const c=Number(target.dataset.col);
      if(!(selectionMode==='columns'&&c>=region.c1&&c<=region.c2))selectColumn(c);
      fire(showAxisMenu('col',e));
      return;
    }
    const r=Number(target.dataset.row||target.getAttribute('aria-rowindex'));
    const c=Number(target.getAttribute('aria-colindex'));
    if(target.classList.contains('data')&&selectionMode==='columns'&&c>=region.c1&&c<=region.c2){
      fire(showAxisMenu('col',e));
      return;
    }
    if(!((selectionMode==='rows'&&r>=region.r1&&r<=region.r2)||
      (selectionMode==='cells'&&!extras.length&&c&&inside(region,r,c))))selectRow(r);
    fire(showAxisMenu('row',e));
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
        if(info.liveSync&&!col)fixedRows.delete(id);
        state(result);hits=[];queryVersion++;
        if(id===sheetId){
          model=await book.sheet(id);
          const max=col?model.maxCol:model.maxRow, pick=col?selectColumn:selectRow;
          pick(Math.min(start,max));
          if(action!=='delete')pick(Math.min(start+count-1,max),true);
          await tick();reveal(col?{r:1,c:Math.min(start,max)}:{r:Math.min(start,max),c:1});
          status=(action==='delete'?'Đã xóa ':'Đã chèn ')+count+' '+noun+(info.liveSync?'.':'. Ctrl+Z / ⌘Z để hoàn tác.');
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

<svelte:window on:pointerdown={e=>{if(axisMenu&&!e.target.closest('.row-menu,.row-menu-trigger,.col-menu-trigger'))axisMenu=null;}} on:keydown={e=>{if(e.key==='Escape'&&axisMenu){axisMenu=null;e.stopPropagation();}}} on:blur={()=>{axisMenu=null;}}/>

<section class="excel-pane" aria-label="Đối chiếu bảng Excel">
  <header class="pane-head">
    <strong title={fileName}>{fileName||'EXCEL'}</strong>
    <button class="tools-toggle" type="button" aria-expanded={tools}
      title={(tools?'Thu gọn':'Hiện')+' tiện ích Excel (Alt+Shift+E)'}
      aria-label={(tools?'Thu gọn':'Hiện')+' tiện ích Excel'}
      disabled={!!editMode} on:click={ontoggletools}>{tools?'Thu gọn':'Hiện tiện ích'}</button>
  </header>
  {#if tools}
    <ExcelFormatBar
      bind:this={formatBar}
      disabled={editDisabled}
      {selectedStyle}
      bind:fontChoice
      bind:fontSize
      {currentWrapMode}
      {exactMerged}
      {canMerge}
      {canUnmerge}
      {canUndo}
      {canRedo}
      axisMenuKind={axisMenu?.kind||''}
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
      onzoompercent={pct=>setZoomPercent(pct)}
      onfocusgrid={focusGrid}
    />
    <div class="formula">
      <output>{model?addr(cell.r,cell.c):'—'}</output>
      <input aria-label="Nội dung ô đang chọn" bind:this={bar} value={draft}
        disabled={editDisabled}
        on:focus={()=>startEdit(undefined,'bar')} on:input={e=>draft=e.currentTarget.value}
        on:keydown={editorKey} on:blur={()=>{if(editMode==='bar')fire(commitEdit());}}>
      {#if selectedLink && info.sheets.some(s=>s.id===selectedLink.sheetId)}
        <button type="button" class="link-jump" title={'Đi tới ô '+selectedLink.cell} on:click={()=>fire(goToLocation(selectedLink))}>Đi tới {selectedLink.cell} ↗</button>
      {/if}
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
      on:dblclick={e=>{if(e.target===port||e.target.closest('.data')){const pt=hit(e);select(pt);const cv=model?.cells?.[addr(pt.r,pt.c)];const link=cv?.formula?parseInternalHyperlink(cv.raw):null;if(link&&info.sheets.some(s=>s.id===link.sheetId)){fire(goToLocation(link));return;}startEdit();}}}>
      {#if model}
        <div class="space" class:hide-gridlines={info.liveSync&&model.hideGridlines} style={'width:'+(LEFT+xs[nc])+'px;height:'+(TOP+ys[nr])+'px;'}>
          {#each view.cells as p (p.r+':'+p.c)}
            {@const value=model.cells[addr(p.r,p.c)]}
            {@const active=cell.r===p.r&&cell.c===p.c}
            {@const extra=extraKeys.has(addr(p.r,p.c))}
            {@const chosen=inside(region,p.r,p.c)||extra}
            {@const wrapMode=value?.style?.wrapMode||(value?.style?.wrap?'wrap':wrapModes.get(sheetId+':'+addr(p.r,p.c)))||defaultWrap}
            {@const borders=info.liveSync?googleCellBorders(model.cells,p,scale,dark):''}
            <div role="gridcell" id={'dc-'+addr(p.r,p.c)} aria-rowindex={p.r} aria-colindex={p.c}
              aria-selected={chosen} data-endrow={p.r2} class="data" class:active class:extra class:selected-row={selectionMode==='cells'&&region.r1===region.r2&&region.c1===region.c2&&p.r===cell.r}
              class:filling={drag==='fill'&&p.r>region.r2&&p.r<=fillEnd&&p.c>=region.c1&&p.c<=region.c2}
              style={rect(p.r,p.c,p.r2,p.c2,xs,ys)+styles(value?.style,scale,wrapMode,!!value?.text,defaultStyle,dark)+borders}><span class="cell-value">{value?.text??''}</span></div>
          {/each}
          <div aria-hidden="true" class="selection-outline" style={rect(outline.r1,outline.c1,outline.r2,outline.c2,xs,ys)}></div>
          {#if !editMode && selectionMode==='cells' && !info.readOnly && !model.protected}
            <span class="knob" title="Kéo xuống để điền" style={'left:'+(LEFT+xs[outline.c2]-5)+'px;top:'+(TOP+ys[outline.r2]-5)+'px;'}></span>
          {/if}
          {#each view.cols as c (c)}
            <div class="colhead" role="columnheader" data-col={c} title={'Chọn cột '+letters(c)+' · Chuột phải để chèn hoặc xóa'} aria-selected={selectionMode==='columns'&&region.c1<=c&&c<=region.c2} class:hilite={region.c1<=c&&c<=region.c2} style={'left:'+(LEFT+xs[c-1])+'px;top:'+sy+'px;width:'+(xs[c]-xs[c-1])+'px;height:'+TOP+'px;'}>{letters(c)}<span class="resize-handle col-resize" data-kind="cols" data-index={c} title="Kéo để chỉnh chiều rộng cột"></span></div>
          {/each}
          {#each view.rows as r (r)}
            <div class="rowhead" role="rowheader" data-row={r} title={'Chọn hàng '+r+' · Chuột phải để chèn hoặc xóa'} class:hilite={region.r1<=r&&r<=region.r2} style={'left:'+sx+'px;top:'+(TOP+ys[r-1])+'px;width:'+LEFT+'px;height:'+(ys[r]-ys[r-1])+'px;'}>{r}<span class="resize-handle row-resize" data-kind="rows" data-index={r} title="Kéo để chỉnh chiều cao hàng"></span></div>
          {/each}
          <div class="corner" title="Chọn toàn bộ sheet" style={'left:'+sx+'px;top:'+sy+'px;width:'+LEFT+'px;height:'+TOP+'px;'}></div>
          {#if resizeGuide}<div class="resize-guide" class:horizontal={resizeGuide.kind==='rows'} style={resizeGuide.kind==='rows'?'top:'+resizeGuide.edge+'px;left:'+sx+'px;width:'+width+'px':'left:'+resizeGuide.edge+'px;top:'+sy+'px;height:'+height+'px'}></div>{/if}
          {#if editMode==='cell'}
            <textarea aria-label={'Sửa ô '+addr(cell.r,cell.c)} bind:this={input} bind:value={draft}
              disabled={frozen} style={editBox+styles(selected.style,scale,'wrap',true,defaultStyle,dark)} on:keydown={editorKey}
              on:blur={()=>{if(editMode==='cell')fire(commitEdit());}}></textarea>
          {/if}
        </div>
      {/if}
    </div>
  </div>
  <div class="tabline">
    <button title="Tìm tab" class="counter" on:click={()=>fire(findSheet())} disabled={!info.sheets.length}>{info.sheets.length} sheet</button>
    <button title="Sheet trước" aria-label="Sheet trước" disabled={frozen||activeIndex<=0} on:click={()=>fire(stepSheet(-1))}>‹</button>
    <SheetTabs sheets={info.sheets} activeId={sheetId} disabled={frozen} reorderable={!tabReason} {dark} onselect={id=>changeSheet(id,false)} onmenu={id=>fire(openTabMenu(id))} onmove={moveSheet} onmarkblack={tabReason?null:markSheetBlack}/>
    <button title="Sheet sau" aria-label="Sheet sau" disabled={frozen||activeIndex<0||activeIndex>=info.sheets.length-1} on:click={()=>fire(stepSheet(1))}>›</button>
  </div>
</section>

<AxisContextMenu
  {axisMenu}
  {region}
  {colReason}
  {rowReason}
  {rowError}
  {status}
  {working}
  onaction={(kind,action)=>fire(changeAxis(kind,action))}
/>

<ExcelDialogs
  bind:this={dialogs}
  {modal}
  {working}
  {info}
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

<style>
  .excel-pane{container-type:inline-size;height:100%;min-width:0;min-height:0;display:flex;flex-direction:column;overflow:hidden;color:var(--text-strong);background:var(--bg-pane);font:13px system-ui,sans-serif}
  .pane-head,.formula,.tabline{display:flex;gap:5px;align-items:center;min-width:0;padding:5px 7px;border-bottom:1px solid var(--border-subtle);background:var(--bg-bar);flex:none}
  .pane-head strong{font:700 12px system-ui,sans-serif;letter-spacing:.03em;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--text-excel-heading)}
  .tools-toggle{margin-left:auto;flex:none;font-size:12px}
  button,input,textarea{font:inherit;color:inherit;box-sizing:border-box}
  button,.formula input{min-width:0;background:var(--bg-elevated);border:1px solid var(--border-control);border-radius:4px;padding:3px 7px;height:27px}
  .formula input{background:var(--bg-input)}
  button{cursor:pointer;white-space:nowrap}
  button:hover:not(:disabled){background:var(--bg-hover-strong);border-color:var(--border-hover-strong)}
  button:disabled{opacity:.5;cursor:default}
  .formula output{width:55px;text-align:center;font-variant-numeric:tabular-nums;font-weight:600;color:var(--text-heading)}.formula input{flex:1}
  .link-jump{flex:none;color:var(--blue-soft-text);background:var(--blue-soft-bg);border-color:var(--blue-soft-border);font-weight:600}
  .body{position:relative;flex:1;min-height:0;background:var(--bg-excel-well)}.port{position:absolute;inset:0;overflow:auto;overflow-anchor:none;outline:none;overscroll-behavior:contain}
  .space{position:relative;user-select:none;touch-action:none;background:var(--sheet-canvas-bg)}.data,.rowhead,.colhead,.corner,.knob,.space textarea{position:absolute;box-sizing:border-box}
  .data{display:flex;flex-direction:column;overflow:hidden;overflow-wrap:anywhere;border-right:1px solid var(--sheet-gridline);border-bottom:1px solid var(--sheet-gridline);padding:2px 4px;line-height:1.22}
  .hide-gridlines .data{border-color:transparent}
  .cell-value{display:block;flex:none;min-width:0;white-space:inherit;overflow-wrap:inherit}
  .data.selected-row{box-shadow:inset 0 0 0 100vmax var(--sheet-row-tint)}.data.extra{box-shadow:inset 0 0 0 100vmax var(--sheet-selection-bg)}
  .selection-outline{position:absolute;z-index:1;box-sizing:border-box;pointer-events:none;border:2px solid var(--sheet-selection-border);background:var(--sheet-selection-bg)}
  .rowhead,.colhead,.corner{display:grid;place-items:center;border-right:1px solid var(--sheet-head-border);border-bottom:1px solid var(--sheet-head-border);background:var(--sheet-head-bg);color:var(--sheet-head-text);font:11px system-ui;z-index:2}
  .rowhead.hilite,.colhead.hilite{background:var(--sheet-head-hilite-bg);color:var(--sheet-head-hilite-text);font-weight:bold}.corner{z-index:3;cursor:cell}.rowhead,.colhead{cursor:pointer;user-select:none}
  .resize-handle{position:absolute;z-index:4;touch-action:none}.col-resize{right:0;top:0;bottom:0;width:7px;cursor:col-resize}.row-resize{bottom:0;left:0;right:0;height:7px;cursor:row-resize}.resize-handle:hover{background:var(--sheet-resize-hover)}.resize-guide{position:absolute;z-index:5;pointer-events:none;width:2px;background:var(--sheet-resize-guide)}.resize-guide.horizontal{height:2px}
  .knob{width:8px;height:8px;background:var(--sheet-knob-bg);border:1px solid var(--sheet-knob-border);z-index:1;cursor:crosshair}.data.filling{outline:1px dashed var(--sheet-fill-outline);outline-offset:-1px}
  .space textarea{padding:1px 4px;z-index:2;resize:none;min-width:50px;min-height:26px;line-height:1.22;border:2px solid var(--sheet-knob-bg);outline:none;user-select:text}
  .empty{position:absolute;inset:0;display:flex;justify-content:center;align-items:center;flex-direction:column;gap:7px;color:var(--text-empty);font-size:13px}.empty b{color:var(--text-empty-title);font-size:16px}.sheet-icon{font-size:38px;color:var(--green-soft-text)}.empty small{letter-spacing:.08em}
  .tabline{border-top:1px solid var(--border-subtle);border-bottom:0;padding:7px 5px 3px;gap:4px}
  .counter{flex:none;font-size:11px}
</style>
