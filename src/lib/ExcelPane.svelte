<script>
  import {ExcelIcon,PdfIcon} from './ui/icons.js';
  import {findMatchingPdf} from './pdf/pdf-folder.js';
  export let onopenexcel, onopengoogle;
  export let pdfFolderName='', pdfFolderEntries=[], activePdfEntryId='', onfindpdf=()=>{};
  import { afterUpdate, onDestroy, tick } from 'svelte';
  import { assertOverlayEdit, overlayHighlightFormat, overlayHighlightBoxes } from './text-overlay.js';
  import SheetTabs from './SheetTabs.svelte';
  import ExcelFormatBar from './excel/ExcelFormatBar.svelte';
  import AxisContextMenu from './excel/AxisContextMenu.svelte';
  import ExcelDialogs from './excel/ExcelDialogs.svelte';
  import CommentDialogs from './excel/CommentDialogs.svelte';
  let ToolDialog=null, catalogTask=null, catalogDocked=false, quickStart=false;
  let SortTabsDialog=null;
  let MissingVolumesDialog=null;
  let overlayEditing=false;
  export function setOverlayEditing(v){overlayEditing=!!v;}
  import { isQuickText, planQuickComment } from './quick-comment.js';
  import { countSheetComments, isRedCellColor, cellCommentSummary, applyReviewerPrefix } from './cell-comments.js';
  import { clampMenuPosition } from './ui/popover.js';
  import { closePopups } from './ui/popups.js';
  import { assertSheetProvider, createLocalSheetProvider } from './services/sheet-provider.js';
  import {
    editorMove, dragSize, isColHidden, hiddenColSpans, allHiddenCols, adjacentHiddenCols,
    canHideCols, visibleColStep, firstVisibleCol, dropIndexForOffset, movedSelectionRange
  } from './interaction.js';
  import { DisplayHeights, fixedDisplayRows, GOOGLE_DEFAULT_ROW_HEIGHT } from './display-heights.js';
  import { googleCellBorders } from './gsheet-borders.js';
  import { cellEditValue } from './cell-edit-value.js';
  import { rangeTSV } from './clipboard-range.js';
  import {wrappedLines,rowPixels} from './text-lines.js';
  import {createLocalTabSort} from './local-tab-sort.js';
  import CatalogFormatDialog from './CatalogFormatDialog.svelte';
  import { loadCatalogFormatOptions, normalizeCatalogFormatOptions, quickCatalogFormatStatus } from './catalog-format.js';
  let catalogDialog;
  let tabSort=null;
  import DuplexPrintDialog from './DuplexPrintDialog.svelte';
  let duplexDialog;
  import BatchTabColorDialog from './excel/BatchTabColorDialog.svelte';
  let batchColorDialog;
  import { GoogleSheetClient } from './gsheet-client.js';
  import * as gsheetApi from './gsheet-api.js';
  import { exportLocalExcelPdfs, cancelLocalExcelPdf } from './files.js';
  import { isBlackTabColor, isSheetDone, countDoneSheets, summarizeSheetColors, filterSheetTabs } from './sheet-done.js';
  import {
    LEFT as EXCEL_LEFT, TOP, LIMIT, addr, letters, position, box, inside, selectedPoints, offsets, indexAt, scrollTopForRow,
    mergeIndex, intersectMerges, expandMergedRange, visibleCells, fromTSV, fillPlan, sheetMatches
  } from './grid-model.js';

  export let enterDown = true;
  export let overlayRow = 0;
  export let overlayCols = [];
  export let scrollStep = 80, onstate = () => {}, onoverlay = () => {}, onzoomchange = () => {};
  export let localDocId = '';
  /** Vùng trên ribbon nhận thanh định dạng; trạng thái và lệnh vẫn thuộc về khung Excel. */
  export let toolbarHost = null;
  export let providerFactory = createLocalSheetProvider;
  export let oncheckcatalog = () => {}, onshowexcel = () => {}, onauditjump = () => {};
  let book, model=null, info={sheets:[]}, fileName='', sheetId='', status='Chưa mở Excel';
  let dirty=false, canUndo=false, canRedo=false, pending=0, frozen=false, tools=true;
  let syncState={status:'synced',pending:0,error:'',lastSyncedAt:0};
  let cell={r:1,c:1}, anchor=cell, extras=[], region=box(cell,cell), selected={}, draft='', editMode='';
  let selectionMode='cells';
  let editingAt=null, input, bar, port, dialogs, commentDialogs;
  let zoom=1, width=0, height=0, sx=0, sy=0;
  let wrapModes=new Map();
  $: defaultStyle=info.liveSync?model?.defaultStyle||{}:{};
  $: defaultWrap=info.liveSync?defaultStyle.wrapMode||'overflow':'';
  $: currentWrapMode=selected.style?.wrapMode||(selected.style?.wrap?'wrap':wrapModes.get(sheetId+':'+addr(cell.r,cell.c)))||defaultWrap||'clip';
  let fontChoice='Times New Roman', fontSize='15';
  let views=new Map(), tail=Promise.resolve(), mergeTable=[], drag=null, fillEnd=0;
  let askLabel='', askValue='', askKind='', askDetail='', settle, modal='', query='', replacement='', scope='sheet';
  let matchCase=false,whole=false,hits=[],hitIndex=-1,findInfo='',matchSheet=0,sheetStatusFilter='all',working=false,queryVersion=0;
  let resizeDrag=null, resizeGuide=null, resizePreview=null, moveDrag=null, moveGuide=null, fixedRows=new Map(), gridFrame=0, dragPoint=null;
  let searchRegion,searchId, moreFor='';
  let tabForm='',tabValue='',tabError='';
  $: menuSheet=info.sheets.find(s=>s.id===moreFor);
  $: tabReason=info.liveSync&&syncState.metadataUncertain?'Hãy tải lại Google Sheet trước khi thao tác sheet.':info.readOnly?'Workbook có chữ ký số và đang ở chế độ chỉ đọc.':info.structLocked?'Cấu trúc workbook đang được bảo vệ.':'';
  let rowError='', axisMenu=null;
  let commentModal='', noteTarget=null, noteDraft='', noteError='', hoverNote=null;
  let reviewerName=(()=>{try{return localStorage.getItem('doi-chieu.reviewerName')||'';}catch{return '';}})();
  function setReviewerName(val){reviewerName=String(val||'');try{localStorage.setItem('doi-chieu.reviewerName',reviewerName);}catch{}}
  $: if(!model||frozen)axisMenu=null;
  $: if(!model||frozen||editMode||drag||axisMenu||commentModal||modal)hoverNote=null;
  $: editReason=info.liveSync&&syncState.metadataUncertain?'Hãy tải lại Google Sheet trước khi chỉnh sửa.':
    info.readOnly?'Workbook đang ở chế độ chỉ đọc.':model?.protected?'Sheet đang được bảo vệ.':'';
  $: editDisabled=!model||frozen||!!editReason;
  $: canFormatCatalog=!editDisabled;
  $: canEditNote=!!model&&!frozen&&!editReason&&!!info.liveSync;
  $: noteReadOnlyReason=!info.liveSync?'Hiện chỉ hỗ trợ thêm/trả lời/Resolve cmt trực tiếp trên Google Sheet (Excel cục bộ chỉ xem cmt có sẵn).':editReason;
  // Value and formatting patches preserve notes. Only a new sheet snapshot
  // (also supplied on remote note changes) needs a fresh count.
  let countedModel, noteCounts={total:0,open:0};
  $: if(countedModel!==model){
    countedModel=model;
    noteCounts=countSheetComments(model);
  }
  $: activeAnchor=model?canonical(cell.r,cell.c):{r:1,c:1};
  $: selectedHasNote=!!(model&&cellCommentSummary(cellOf(activeAnchor.r,activeAnchor.c)).hasAny);
  $: rowReason=editReason||(selectionMode==='columns'||selectionMode==='sheet'||extras.length?'Chọn một ô hoặc các hàng liền nhau bằng số hàng ở mép trái để chèn hoặc xóa.':'');
  $: colReason=editReason||(selectionMode==='rows'||selectionMode==='sheet'||extras.length?'Chọn một ô hoặc các cột liền nhau bằng tên cột ở mép trên để chèn hoặc xóa.':'');
  // Keep edits waiting their turn visible without mutating the provider's undo baseline.
  let queuedCells=new Map();
  const cellOf=(r,c)=>queuedCells.get(sheetId+':'+addr(r,c))||model?.cells[addr(r,c)]||{};
  const empty={cells:[],rows:[],cols:[]};
  const clamp=(v,min,max)=>Math.max(min,Math.min(max,v));

  $: region=selectionMode==='sheet' ? {r1:1,c1:1,r2:nr,c2:nc}
    : selectionMode==='rows' ? {r1:Math.min(anchor.r,cell.r),c1:1,r2:Math.max(anchor.r,cell.r),c2:nc}
    : selectionMode==='columns' ? {r1:1,c1:Math.min(anchor.c,cell.c),r2:nr,c2:Math.max(anchor.c,cell.c)}
    : (cell.r===anchor.r&&cell.c===anchor.c ? box(anchor,cell) : expandMergedRange(box(anchor,cell),mergeTable,nr,nc));
  $: extraKeys=new Set(extras.map(p=>addr(p.r,p.c)));
  $: selected=queuedCells.get(sheetId+':'+addr(cell.r,cell.c))||model?.cells[addr(cell.r,cell.c)]||{};
  $: if(!editMode) draft=cellEditValue(selected,info.liveSync);
  $: selectedStyle={...defaultStyle,...selected.style};
  $: fontChoice=selectedStyle.font||'Times New Roman';
  $: fontSize=String(selectedStyle.size||15);
  $: nr=Math.min(100000,Math.max(1,model?.maxRow||1));
  $: nc=Math.min(512,Math.max(1,model?.maxCol||1));
  $: scale=zoom;
  // Google Sheets web: row headers 46px, default column 100px, default row 21px.
  const GOOGLE_LEFT=46, GOOGLE_DEFAULT_COL_WIDTH=100;
  let LEFT=EXCEL_LEFT;
  $: LEFT=info.liveSync?GOOGLE_LEFT:EXCEL_LEFT;
  $: defaultColWidth=model?.defaultColWidth||(info.liveSync?GOOGLE_DEFAULT_COL_WIDTH:80);
  $: effectiveWidths=(resizePreview?.kind==='cols'&&model)
    ? {...(model.widths||{}),...Object.fromEntries(resizePreview.indices.map(i=>[i,resizePreview.value]))}
    : model?.widths;
  $: xs=offsets(nc,effectiveWidths,defaultColWidth,scale);
  $: hiddenSpans=model?hiddenColSpans(nc,effectiveWidths):[];
  $: visibleHiddenSpans=hiddenSpans.filter(span=>{
    const x=xs[span.start-1];
    return x>=sx-28&&x<=sx+width+28;
  });
  $: allHiddenColList=model?allHiddenCols(nc,model.widths):[];
  $: adjacentHiddenColList=model?adjacentHiddenCols(nc,model.widths,region.c1,region.c2):[];
  $: selectedVisibleCols=(()=>{
    if(!model)return [];
    const out=[];
    for(let c=region.c1;c<=region.c2;c++)if(!isColHidden(model.widths,c))out.push(c);
    return out;
  })();
  $: canHideSelectedCols=!!(model&&selectedVisibleCols.length>0&&canHideCols(nc,model.widths,selectedVisibleCols));
  let heightLayout, heightModel, heightScale, heightFixedGen=-1, fixedRowsGen=0, ys=new Float64Array(2);
  let modelGen=0, measuredLayout=null, measuredView=null, measuredGen=-1, measuredCells=new Map();
  let pendingRevealRow;
  $: pendingRevealRow=overlayRow;
  $: configureHeights(model,nr,scale,info.liveSync,fixedRowsGen);
  $: mergeTable=mergeIndex(model?.merges);
  $: intersectingMerges=model?intersectMerges(mergeTable,region.r1,region.r2,region.c1,region.c2):[];
  $: exactMerged=intersectingMerges.length===1&&intersectingMerges[0].r1===region.r1&&intersectingMerges[0].c1===region.c1&&intersectingMerges[0].r2===region.r2&&intersectingMerges[0].c2===region.c2;
  $: canMerge=!editDisabled&&selectionMode==='cells'&&!extras.length&&(region.r2>region.r1||region.c2>region.c1)&&!exactMerged;
  $: canUnmerge=!editDisabled&&!extras.length&&intersectingMerges.length>0;
  $: outline=selectionMode==='cells' && region.r1===region.r2 && region.c1===region.c2
    ? expandMergedRange(region,mergeTable,nr,nc) : region;
  $: overlayOutlines=model&&overlayRow>=1&&overlayRow<=nr
    ? overlayHighlightBoxes(overlayRow,overlayCols,model.merges,nr,nc).filter(b=>xs[b.c2]>xs[b.c1-1]&&ys[b.r2]>ys[b.r1-1])
    : [];
  $: view=model?visibleCells(xs,ys,mergeTable,sx,sy,width,height):empty;
  $: doneSheetCount=countDoneSheets(info.sheets);
  $: sheetColorStats=summarizeSheetColors(info.sheets);
  $: matchedTabPdf=model&&pdfFolderEntries?.length?findMatchingPdf(model.name,pdfFolderEntries):null;
  $: matchedTabPdfOpen=!!(matchedTabPdf&&matchedTabPdf.id===activePdfEntryId);
  $: menuSheetPdf=menuSheet&&pdfFolderEntries?.length?findMatchingPdf(menuSheet.name,pdfFolderEntries):null;
  $: sheetOptions=filterSheetTabs(info.sheets,query,sheetStatusFilter,sheetMatches);
  $: hasChanges=(info.liveSync?syncState.pending>0:dirty)||pending>0||!!editMode&&draft!==cellEditValue(selected,info.liveSync);
  $: onstate({
    dirty:hasChanges,sheet:model?.name||'',cell:model?addr(cell.r,cell.c):'',
    status,canUndo,canRedo,editing:!!editMode,
    sheetIndex:info.sheets.findIndex(s=>s.id===sheetId),sheetCount:info.sheets.length,
    sheets:info.sheets,sheetId,frozen,canFormatCatalog,editReason,
    canReorderSheets:!info.readOnly&&!info.structLocked&&!(info.liveSync&&syncState.metadataUncertain),
    liveSync:!!info.liveSync,syncState
  });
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
  function configureHeights(sheet, rows, factor, liveSync, fixedGen){
    if (heightModel === sheet && heightScale === factor && heightFixedGen === fixedGen && heightLayout.base.length === rows+1) return;
    const at=heightModel && heightModel.id===sheet?.id ? topAnchor(ys,sy) : null;
    heightModel=sheet; heightScale=factor; heightFixedGen=fixedGen;
    const fixed=fixedDisplayRows(sheet?.heights,fixedRows.get(sheet?.id),liveSync);
    heightLayout=new DisplayHeights(rows,sheet?.heights,factor,fixed,sheet?.defaultRowHeight||(liveSync?GOOGLE_DEFAULT_ROW_HEIGHT:24));
    installHeights(heightLayout.base,at);
  }
  afterUpdate(()=>{
    if(!port || !model || !heightLayout) return;
    if(measuredLayout!==heightLayout || measuredGen!==modelGen){
      measuredCells.clear();
      measuredLayout=heightLayout;
      measuredGen=modelGen;
      measuredView=null;
    }
    if(measuredView!==view){
      measuredView=view;
      if(measuredCells.size>5000) measuredCells.clear();
      const cells=port.querySelectorAll('.cell-value');
      let changed=false;
      for(const label of cells){
        const node=label.parentElement;
        if(!label.firstChild){
          measuredCells.delete(node.id);
          if(heightLayout.cells.delete(node.id)) changed=true;
          continue;
        }
        const first=Number(node.getAttribute('aria-rowindex'));
        const last=Number(node.dataset.endrow);
        if(first===last && heightLayout.fixedRows.has(first)) continue;
        const text=label.textContent;
        const cellWidth=node.style.width;
        const prev=measuredCells.get(node.id);
        if(prev && prev.text===text && prev.first===first && prev.last===last && prev.width===cellWidth) continue;
        // The inner span is never flex-shrunk. It is laid out by the actual
        // WebView using the same font, width, zoom and wrapping as the user sees.
        const required=label.getBoundingClientRect().height+Math.max(2,6*scale)+(node.offsetHeight-node.clientHeight);
        measuredCells.set(node.id,{text,first,last,width:cellWidth});
        if(heightLayout.measure(node.id,first,last,required)) changed=true;
      }
      if(changed) {
        installHeights(heightLayout.offsets(),topAnchor(ys,sy));
        return;
      }
    }
    if(!pendingRevealRow || frozen || editMode || port.clientHeight<=TOP) return;
    const previous=port.scrollTop;
    const next=scrollTopForRow(ys,pendingRevealRow,previous,port.clientHeight-TOP);
    if(Math.abs(next-previous)>0.5) {
      port.scrollTop=next;
      sy=port.scrollTop;
      // A newly visible wrapped row may be measured on the next render.
      if(sy!==previous) return;
    }
    pendingRevealRow=0;
  });

  function editRect(p,mt,xx,yy){
    const m=intersectMerges(mt,p.r,p.r,p.c,p.c)[0]||{r1:p.r,r2:p.r,c1:p.c,c2:p.c};
    return rect(m.r1,m.c1,m.r2,m.c2,xx,yy);
  }
  function rect(r,c,r2,c2,xx,yy){
    return 'left:'+(LEFT+xx[c-1])+'px;top:'+(TOP+yy[r-1])+'px;width:'+(xx[Math.min(xx.length-1,c2)]-xx[c-1])+'px;height:'+(yy[Math.min(yy.length-1,r2)]-yy[r-1])+'px;';
  }
  const EMPTY_STYLE=Object.freeze({});
  let styleCacheScale=-1, styleCacheDefaults=null, styleCacheGen=-1, styleCacheLive=false, styleCache=new Map();
  function styles(cellStyle=EMPTY_STYLE,factor=1,mode='',hasText=false,defaults=EMPTY_STYLE){
    const live=!!info.liveSync;
    if(styleCacheScale!==factor || styleCacheDefaults!==defaults || styleCacheGen!==modelGen || styleCacheLive!==live){
      styleCacheScale=factor;styleCacheDefaults=defaults;styleCacheGen=modelGen;styleCacheLive=live;styleCache=new Map();
    }
    let byStyle=styleCache.get(cellStyle);
    if(!byStyle){
      if(styleCache.size>2000) styleCache.clear();
      byStyle=new Map();
      styleCache.set(cellStyle,byStyle);
    }
    const variant=mode+(hasText?'|1':'|0');
    const cached=byStyle.get(variant);
    if(cached!==undefined) return cached;
    const s={...defaults,...cellStyle};
    const hex=x=>/^#[0-9a-f]{6}$/i.test(x||'')?x:'';
    // Google Sheets defaults: Arial 10, black text, bottom aligned (Excel view keeps Calibri 11, centred).
    const family=String(s.font||(live?'Arial':'Calibri')).replace(/[^\p{L}\p{N} _-]/gu,'').slice(0,100);
    const align=['left','center','right'].includes(s.align)?s.align:'left';
    const bg=hex(cellStyle.fill)||(hasText?hex(defaults.fill)||'white':'transparent');
    const wrapCss=mode==='overflow'?'white-space:pre;overflow:visible;':mode==='clip'?'white-space:pre;overflow:hidden;':'white-space:pre-wrap;overflow:hidden;';
    const css='font-family:"'+family+'",Arial,sans-serif;font-size:'+clamp((s.size||(live?10:11))*4/3*factor,4,200)+'px;'+
      (s.bold?'font-weight:700;':'')+(s.italic?'font-style:italic;':'')+(s.underline?'text-decoration:underline;':'')+
      'color:'+(hex(s.color)||'#000000')+';background-color:'+bg+';text-align:'+align+';'+
      'justify-content:'+({top:'flex-start',center:'center',bottom:'flex-end'}[s.valign]||(live?'flex-end':'center'))+';'+wrapCss;
    byStyle.set(variant,css);
    return css;
  }
  function brief(err){status=err?.message||String(err);findInfo=status;}
  function fire(task){Promise.resolve(task).catch(brief);}
  function serial(fn){const op=tail.then(fn);tail=op.catch(brief);return op;}
  function state(s){if(!s)return;dirty=!!s.dirty;canUndo=!!s.canUndo;canRedo=!!s.canRedo;}
  function ready(){if(!model||frozen) return false;if(info.liveSync&&syncState.metadataUncertain){status='Hãy tải lại Google Sheet trước khi sửa nội dung.';return false;}if(info.readOnly||model.protected){status='Workbook hoặc sheet đang ở chế độ chỉ đọc.';return false;}return true;}
  let committing=null, navigationId=0;
  function syncDraft(){return editMode?commitEdit():committing||Promise.resolve();}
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
    if(switchingSheet)pendingRevealRow=overlayRow;
  }
  export async function load(bytes,name) {
    return loadProvider(assertSheetProvider(providerFactory()),name,bytes);
  }
  export async function loadProvider(provider,name,source=undefined) {
    await tail;
    const candidate=assertSheetProvider(provider);
    frozen=true;
    try{
      const data=source!==undefined?await candidate.open(source):await candidate.info();
      const id=data.active||data.sheets[0]?.id;
      if(!id)throw Error('Workbook không có sheet hiển thị.');
      const first=await candidate.sheet(id);
      clearCatalogTool();
      const old=book;book=candidate;info=data;views=new Map();fixedRows=new Map();wrapModes=new Map();fileName=name;syncState={status:'synced',pending:0,error:'',lastSyncedAt:0};state({});
      await setSheet(id,first,false);old?.close();hits=[];return true;
    }catch(e){if(book!==candidate)candidate.close();throw e;}finally{frozen=false;}
  }
  export async function loadGoogleSheet(url,{onSyncState}={}) {
    await tail;
    const candidate=new GoogleSheetClient(gsheetApi,{
      pollMs:1200,
      fastFallbackEvery:6,
      idlePollMs:15000,
      readRefillMs:6000,
      tabCheckGapMs:15000,
      writeDebounceMs:180,
      prefetchTabs:true,
      shouldDeferPoll:()=>overlayEditing||!!editMode||pending>0||frozen,
      onSyncState:s=>{
        if(candidate!==book)return;
        syncState=s;onSyncState?.(s);
        // The client mutates its shared cells before waiting on the network.
        // Show optimistic values and any permission rollback immediately.
        if(candidate.activeEdits && model){modelGen++;model=model;}
      },
      getEditingCell:()=>editMode&&editingAt?{sheetId,address:addr(editingAt.r,editingAt.c)}:null,
      onRemoteUpdate:(id,patch,updatedSheet,historyState,remoteSheets)=>{
        if(candidate!==book||!model)return;
        if(remoteSheets){
          info={...info,sheets:remoteSheets};
          if(!updatedSheet)state(historyState);
        }
        if(id!==sheetId)return;
        if(updatedSheet){
          if(Math.min(100000,updatedSheet.maxRow)!==nr)fixedRows.delete(id);
          model=updatedSheet;
          modelGen++;
          const inBounds=p=>({r:clamp(p.r,1,model.maxRow),c:clamp(p.c,1,model.maxCol)});
          cell=inBounds(cell);anchor=inBounds(anchor);
          extras=extras.filter(p=>p.r<=model.maxRow&&p.c<=model.maxCol);
          if(!remoteSheets){
            const tab=info.sheets.find(s=>s.id===id);
            if(tab&&tab.color!==model.color)info={...info,sheets:info.sheets.map(s=>s.id===id?{...s,color:model.color}:s)};
          }
          state(historyState);
          hits=[];queryVersion++;
          return;
        }
        if(!patch||!Object.keys(patch).length)return;
        for(const [k,v] of Object.entries(patch)){
          if(v){
            model.cells[k]=v;
            const p=position(k);
            if(p){model.maxRow=Math.max(model.maxRow,p.r);model.maxCol=Math.max(model.maxCol,p.c);}
          }else delete model.cells[k];
        }
        modelGen++;
        model=model;
        if(historyState)state(historyState);
      }
    });
    frozen=true;
    try{
      const data=await candidate.open(url);
      const id=data.active||data.sheets[0]?.id;
      if(!id)throw Error('Google Sheet không có tab hiển thị.');
      const first=await candidate.sheet(id);
      clearCatalogTool();
      const old=book;book=candidate;info=data;views=new Map();fixedRows=new Map();wrapModes=new Map();fileName=data.name||'Google Sheet';syncState=candidate.getSyncState();state({});
      await setSheet(id,first,false);old?.close();hits=[];
      if(first.truncated)status='Đã mở '+fileName+' (giới hạn hiển thị 100.000 hàng × 512 cột).';
      return {spreadsheetId:data.spreadsheetId,name:fileName,url,liveSync:true};
    }catch(e){if(book!==candidate)candidate.close();throw e;}finally{frozen=false;}
  }
  export async function retryGoogleSync(refresh=false){
    const target=book;
    if(!target?.liveSync)return false;
    // A blur or Enter may already have queued the last draft before Ctrl+S.
    const wasEditing=editMode&&(document.activeElement===input||document.activeElement===bar);
    const commit=syncDraft();
    if(wasEditing)focusGrid();
    await commit;
    await tail;
    if(target!==book||editMode||pending)return false;
    if(refresh&&target.metadataUncertain&&!target.failedQueue?.length&&!target.structureBusy){
      return reloadGoogleSheet();
    }
    await target.retryFailed();
    if(target!==book||hasPendingChanges())return false;
    // Only the explicit sync button requests a refresh. Reads never hold up saving.
    if(refresh){
      if(syncState.status==='error')await target.pollSmart({bypassRevision:true,forceFull:true});
      else fire(target.pollSmart({bypassRevision:true}));
    }
    return true;
  }
  export async function reloadGoogleSheet(){
    if(!book?.liveSync||frozen)return false;
    await syncDraft();
    frozen=true;
    try{
      const result=await serial(async()=>{
        remember();
        const reloaded=await book.reload();
        info=reloaded.info;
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
  export function hasPendingChanges(){return (info.liveSync?syncState.pending>0:dirty)||!!pending||!!editMode&&draft!==cellEditValue(selected,info.liveSync);}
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
  /** quick: cấu hình comment nhanh; bỏ trống hoặc tắt thì chỉ tô/xóa màu như trước. */
  export async function toggleOverlayHighlight(target,color,quick=null){
    const change={r:target.row,c:target.col}, id=target.sheetId, source=book, live=info.liveSync;
    let extra='', noteError='';
    const local=async()=>{
      const marked=!!change.format.fill;
      const result=await source.markCell(id,{...change,note:marked?{add:applyReviewerPrefix(quick.text,reviewerName)}:{remove:quick.used}});
      noteError=result.noteError;
      if(result.noted)extra=marked?' và ghi chú “'+quick.text+'”':' và ghi chú nhanh';
      else if(marked&&!noteError&&!isQuickText(model.cells[target.address]?.note,quick.used))extra=' (ô đã có ghi chú khác, giữ nguyên)';
      return result;
    };
    const remote=async()=>{
      const marked=!!change.format.fill;
      const ops=planQuickComment((await source.sheet(id)).cells[target.address],change,marked,quick,reviewerName);
      if(!ops.length)return source.edit(id,[change]);
      status='Đang cập nhật màu và comment ô '+target.address+'…';
      const result=await source.markCell(id,{...change},ops);
      noteError=result.commentError;
      if(!noteError)extra=marked?' và comment “'+quick.text+'”':ops.every(op=>op.kind==='delete')?' và comment nhanh':', đã Resolve comment nhanh';
      return result;
    };
    await queueEdit(target.sheetId,[change],()=>overlayHighlightFormat(target,{
      model,sheetId,workbook:book,editable:ready()&&!editMode
    },color),quick?.on?(live?remote:local):null);
    status=(change.format.fill?'Đã tô màu ô ':'Đã xóa màu nền ô ')+target.address+extra+' · '+target.sheet;
    if(noteError)throw Error((change.format.fill?'Đã tô màu ô '+target.address+' nhưng chưa thêm được comment: ':'Đã xóa màu ô '+target.address+' nhưng chưa gỡ được comment: ')+noteError);
  }
  export async function goToLocation(location){
    const p=position(String(location?.cell||'')),id=location?.sheetId;
    if(!book||!p||!info.sheets.some(s=>s.id===id))throw Error('Sheet hoặc địa chỉ của mốc không còn trong workbook.');
    if(frozen)throw Error('Đang lưu Excel. Thử lại sau khi lưu.');
    const request=++navigationId,source=book;
    const current=()=>request===navigationId&&source===book&&!editMode;
    await syncDraft();
    return serial(async()=>{
      if(!current())return false;
      if(id!==sheetId){
        const next=await source.sheet(id);
        if(!current())return false;
        remember();await setSheet(id,next);
      }
      if(p.r>model.maxRow||p.c>model.maxCol)throw Error('Địa chỉ mốc nằm ngoài phạm vi sheet.');
      select(canonical(p.r,p.c));
      // Follow the destination through any height changes from newly visible wrapped cells.
      revealColumn(cell.c);
      sx=port.scrollLeft;
      pendingRevealRow=cell.r;
      await tick();focusGrid();
      return true;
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
    if(!sheet||isSheetDone(sheet)||tabReason)return;
    return mutateSheet(id,'color','#000000',{keepSelection:true,focus:false});
  }
  export async function moveSheet(id,index){
    if(frozen||!book||working||!Number.isInteger(index)||index<0||index>=info.sheets.length)return false;
    const from=info.sheets.findIndex(s=>s.id===id);
    if(from<0||from===index)return false;
    if(tabReason){status=tabReason;return false;}
    return mutateSheet(id,'move',index,{keepSelection:true,focus:false});
  }
  async function navigateSheet(id,focus){
    if(frozen||!book||!id||!info.sheets.some(s=>s.id===id))return false;
    const request=++navigationId,source=book;
    if(id===sheetId)return false;
    await syncDraft();
    // A different click or a new draft wins over a slow, earlier tab load.
    const current=()=>request===navigationId&&source===book&&!editMode;
    return serial(async()=>{
      if(!current())return false;
      status='Đang mở tab '+info.sheets.find(s=>s.id===id).name+'…';
      const next=await source.sheet(id);
      if(!current())return false;
      remember();await setSheet(id,next);
      if(focus)focusGrid();
      return true;
    });
  }
  function changeSheet(id,focus=true){fire(navigateSheet(id,focus));}
  export async function stepSheet(delta){
    const i=info.sheets.findIndex(s=>s.id===sheetId);
    return i<0?false:navigateSheet(info.sheets[i+Math.sign(delta)]?.id,false);
  }
  // write: thay lệnh ghi mặc định, vẫn trong cùng hàng đợi.
  function queueEdit(id,changes,resolveFormat=null,write=null){
    if(!changes.length)return Promise.resolve();
    if(changes.length>LIMIT)return Promise.reject(Error('Mỗi thao tác tối đa 50.000 ô.'));
    pending++;
    return serial(async()=>{
      if(resolveFormat){
        const format=await resolveFormat();
        for(const change of changes)change.format=format;
      }
      const result=await (write?write():book.edit(id,changes));state(result);hits=[];queryVersion++;
      if(sheetId===id){
        if(result.cells){
          for(const [k,v] of Object.entries(result.cells)){if(v) model.cells[k]=v;else delete model.cells[k];}
          for(const p of changes){model.maxRow=Math.max(model.maxRow,p.r);model.maxCol=Math.max(model.maxCol,p.c);}
          modelGen++;
          model=model;
        }else model=await book.sheet(id);
      }
    }).finally(()=>{pending--;});
  }
  export function commitEdit(){
    if(!editMode||!editingAt)return Promise.resolve();
    const id=sheetId,p=editingAt,v=draft,old=cellOf(p.r,p.c);
    editMode='';editingAt=null;
    if(cellEditValue(old,info.liveSync)===v)return committing||Promise.resolve();
    const key=id+':'+addr(p.r,p.c),raw=v.startsWith("'")?v.slice(1):v;
    const preview={...old,raw,text:raw,formula:v.startsWith('=')&&v.length>1};
    queuedCells.set(key,preview);queuedCells=queuedCells;
    const op=queueEdit(id,[{...p,value:v}]).catch(e=>{
      if(sheetId===id&&!editMode&&queuedCells.get(key)===preview){
        select(p);editingAt=p;editMode='cell';draft=v;tick().then(()=>input?.focus());
      }
      throw e;
    }).finally(()=>{
      if(queuedCells.get(key)===preview){queuedCells.delete(key);queuedCells=queuedCells;}
      if(committing===op)committing=null;
    });
    committing=op;
    return op;
  }
  function startEdit(value,where='cell'){
    if(!ready())return;
    navigationId++;
    if(status.startsWith('Đang mở tab '))status=model.name;
    editingAt={...cell};draft=value??cellEditValue(cellOf(cell.r,cell.c),info.liveSync);editMode=where;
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
    const start=xs[c-1],end=xs[c],available=port.clientWidth-LEFT;
    if(start<port.scrollLeft || end-start>available)port.scrollLeft=start;
    else if(end>port.scrollLeft+available)port.scrollLeft=end-available;
  }
  function reveal(p){
    if(!port)return;
    revealColumn(p.c);
    port.scrollTop=scrollTopForRow(ys,p.r,port.scrollTop,port.clientHeight-TOP);
  }
  function move(dr,dc,extend=false){
    const m=intersectMerges(mergeTable,cell.r,cell.r,cell.c,cell.c)[0];
    const r=clamp((dr>0&&m?m.r2:cell.r)+dr,1,nr);
    const baseCol=dc>0&&m?m.c2:cell.c;
    const c=dc!==0?visibleColStep(nc,model?.widths,baseCol,dc):clamp(baseCol,1,nc);
    const p=canonical(r,c);select(p,extend);reveal(p);
  }
  function editorKey(e){
    if(e.isComposing)return;
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();editingAt=null;editMode='';draft=cellEditValue(selected,info.liveSync);focusGrid();}
    else if(e.key==='Enter'&&e.altKey&&editMode==='cell'){e.preventDefault();const t=e.currentTarget;t.setRangeText('\n',t.selectionStart,t.selectionEnd,'end');draft=t.value;}
    else if(e.key==='Enter'||e.key==='Tab'){e.preventDefault();e.stopPropagation();const [dr,dc]=editorMove(e.key,e.shiftKey,enterDown);
      fire(commitEdit());
      if(dr||dc)move(dr,dc);
      focusGrid();}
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
    modelGen++;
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
      e.preventDefault();selectColumn(visibleColStep(nc,model?.widths,cell.c,dir[k][1]),true);
      revealColumn(cell.c);return;
    }
    if(!mod&&e.shiftKey&&k==='f2'){e.preventDefault();fire(openNoteEditor(cell.r,cell.c));return;}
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
  function handleIndices(kind,n){
    return selectionMode===(kind==='rows'?'rows':'columns') && (kind==='rows'?n>=region.r1&&n<=region.r2:n>=region.c1&&n<=region.c2)
      ? Array.from({length:kind==='rows'?region.r2-region.r1+1:region.c2-region.c1+1},(_,i)=>i+(kind==='rows'?region.r1:region.c1)):[n];
  }
  function beginResize(e,handle){
    if(!ready())return;
    e.preventDefault();e.stopPropagation();if(editMode)fire(syncDraft());focusGrid();
    const kind=handle.dataset.kind,n=Number(handle.dataset.index),axis=kind==='rows'?ys:xs;
    const indices=handleIndices(kind,n);
    const size=Math.round((axis[n]-axis[n-1])/scale);
    const initialWidths=Object.fromEntries(indices.map(i=>[i,(axis[i]-axis[i-1])/scale]));
    resizeDrag={kind,n,indices,initialWidths,start:kind==='rows'?e.clientY:e.clientX,size,scale,id:sheetId,edge:kind==='rows'?TOP+axis[n]:LEFT+axis[n]};
    resizeGuide={kind,edge:resizeDrag.edge,label:(kind==='rows'?'Cao: ':'Rộng: ')+size+' px'};
    resizePreview=null;
    drag='resize';port.setPointerCapture(e.pointerId);
  }
  function resizeMotion(e){
    const d=resizeDrag;if(!d)return;
    const delta=(d.kind==='rows'?e.clientY:e.clientX)-d.start;
    d.value=dragSize(d.kind,d.size,delta,d.scale);
    if(d.kind==='cols'){
      resizePreview={kind:'cols',indices:d.indices,value:d.value};
      let totalDelta=0;
      for(const i of d.indices)if(i<=d.n)totalDelta+=(d.value-d.initialWidths[i])*d.scale;
      resizeGuide={kind:'cols',edge:d.edge+totalDelta,label:'Rộng: '+d.value+' px'};
    }else{
      resizeGuide={kind:d.kind,edge:d.edge+(d.value-d.size)*d.scale,label:'Cao: '+d.value+' px'};
    }
  }
  function beginMoveDrag(e,kind,start,count,clicked,immediate=false){
    moveDrag={kind,start,count,clicked,originX:e.clientX,originY:e.clientY,active:immediate,id:sheetId,dest:start,noop:true,edge:0};
    moveGuide=null;
    drag=immediate?'move':'move-pending';
    dragPoint={clientX:e.clientX,clientY:e.clientY,pointerId:e.pointerId};
    port.setPointerCapture?.(e.pointerId);
    if(immediate)updateMoveTarget(e);
  }
  function formatMoveLabel(kind,start,count,dest,noop){
    const end=start+count-1;
    const src=kind==='cols'
      ?(count===1?'cột '+letters(start):'các cột '+letters(start)+'–'+letters(end))
      :(count===1?'hàng '+start:'các hàng '+start+'–'+end);
    if(noop)return 'Giữ nguyên '+src;
    const max=kind==='cols'?nc:nr;
    const target=dest>max?'cuối bảng':'trước '+(kind==='cols'?'cột '+letters(dest):'hàng '+dest);
    return 'Chuyển '+src+' → '+target;
  }
  function updateMoveTarget(e){
    const mv=moveDrag;if(!mv||!port)return;
    const b=port.getBoundingClientRect();
    const pos=mv.kind==='cols'
      ? Math.max(0,e.clientX-b.left-LEFT+port.scrollLeft)
      : Math.max(0,e.clientY-b.top-TOP+port.scrollTop);
    const axis=mv.kind==='cols'?xs:ys, max=mv.kind==='cols'?nc:nr;
    const drop=dropIndexForOffset(axis,pos,mv.start,mv.count,max);
    mv.dest=drop.dest;mv.noop=drop.noop;mv.edge=(mv.kind==='cols'?LEFT:TOP)+drop.edge;
    moveGuide={kind:mv.kind,edge:mv.edge,noop:mv.noop,label:formatMoveLabel(mv.kind,mv.start,mv.count,mv.dest,mv.noop)};
  }
  function clearDrag(){drag=null;fillEnd=0;resizeDrag=null;resizeGuide=null;resizePreview=null;moveDrag=null;moveGuide=null;dragPoint=null;cancelAnimationFrame(gridFrame);gridFrame=0;}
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
          fixedRowsGen++;
        }
        if(options.autoRows){
          const rows=fixedRows.get(id);
          for(const row of options.autoRows)rows?.delete(row);
          fixedRowsGen++;
        }
        if(id===sheetId)model=await book.sheet(id);
      });
    }finally{pending--;}
  }
  async function applyResize(d,preview=null){
    try{
      if(!d||d.value===undefined||!ready()||d.id!==sheetId)return;
      const vals=Object.fromEntries(d.indices.map(n=>[n,d.value]));
      await applyLayout(d.id,{[d.kind]:vals},d.kind==='rows');
    }finally{
      if(preview&&resizePreview===preview)resizePreview=null;
    }
  }
  function down(e){
    if(frozen||!model||e.button!==0||e.target===input||e.target?.closest('textarea'))return;
    if(e.target.closest('.hidden-col-btn'))return;
    const handle=e.target.closest('.resize-handle');if(handle){beginResize(e,handle);return;}
    const grip=e.target.closest('.axis-grip');
    const heading=e.target.closest('.rowhead,.colhead');
    if(heading || e.target.closest('.corner')){
      e.preventDefault();if(editMode)fire(syncDraft());focusGrid();
      if(heading){
        if(heading.dataset.col){
          const c=Number(heading.dataset.col);
          const inSelected=selectionMode==='columns'&&c>=region.c1&&c<=region.c2;
          if(grip&&!e.shiftKey&&ready()){
            if(!inSelected)selectColumn(c);
            beginMoveDrag(e,'cols',inSelected?region.c1:c,inSelected?region.c2-region.c1+1:1,c,true);
            return;
          }
          if(inSelected&&!e.shiftKey&&ready()){
            beginMoveDrag(e,'cols',region.c1,region.c2-region.c1+1,c,false);
            return;
          }
          selectColumn(c,e.shiftKey);drag='columns';
        }else{
          const r=Number(heading.dataset.row);
          const inSelected=selectionMode==='rows'&&r>=region.r1&&r<=region.r2;
          if(grip&&!e.shiftKey&&ready()){
            if(!inSelected)selectRow(r);
            beginMoveDrag(e,'rows',inSelected?region.r1:r,inSelected?region.r2-region.r1+1:1,r,true);
            return;
          }
          if(inSelected&&!e.shiftKey&&ready()){
            beginMoveDrag(e,'rows',region.r1,region.r2-region.r1+1,r,false);
            return;
          }
          selectRow(r,e.shiftKey);drag='rows';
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
    drag=fill?'fill':'range';fillEnd=0;port.setPointerCapture?.(e.pointerId);
  }
  function dragging(e){
    if(drag&&port?.hasPointerCapture?.(e.pointerId)){
      if(drag==='resize'){resizeMotion(e);return;}
      if(drag==='move-pending'){
        if(Math.hypot(e.clientX-moveDrag.originX,e.clientY-moveDrag.originY)<5)return;
        moveDrag.active=true;drag='move';
      }
      dragPoint={clientX:e.clientX,clientY:e.clientY,pointerId:e.pointerId};
      extendDrag();
      if(!gridFrame)gridFrame=requestAnimationFrame(scrollGridDrag);
      return;
    }
    if(drag||editMode||axisMenu||commentModal||modal||!model){if(hoverNote)hoverNote=null;return;}
    const cellEl=e.target?.closest?.('.data');
    if(!cellEl){if(hoverNote)hoverNote=null;return;}
    const r=Number(cellEl.getAttribute('aria-rowindex')), c=Number(cellEl.getAttribute('aria-colindex'));
    const value=cellOf(r,c);
    if(!value?.comments?.length&&!(typeof value?.note==='string'&&value.note.trim())){if(hoverNote)hoverNote=null;return;}
    const address=addr(r,c);
    if(hoverNote&&hoverNote.address===address)return;
    const summary=cellCommentSummary(value);
    if(!summary.hasAny){if(hoverNote)hoverNote=null;return;}
    const boxRect=cellEl.getBoundingClientRect();
    const pos=clampMenuPosition(boxRect.right+6,boxRect.top,280,145,window.innerWidth,window.innerHeight,8);
    hoverNote={address,...summary,x:pos.x,y:pos.y,isRedFill:isRedCellColor(value?.style?.fill)};
  }
  function extendDrag(){
    if(!dragPoint||!drag||drag==='resize'||drag==='move-pending')return false;
    const e=dragPoint,b=port.getBoundingClientRect();
    const x=e.clientX-b.left,y=e.clientY-b.top;
    let dx=0,dy=0;
    if(drag==='columns'||drag==='range'||(drag==='move'&&moveDrag?.kind==='cols')){
      if(x>b.width-14)dx=Math.max(4,Math.min(45,(x-b.width+14)/3+4));
      else if(x<LEFT)dx=-Math.max(4,Math.min(45,(LEFT-x)/3+4));
    }
    if(drag==='rows'||drag==='range'||drag==='fill'||(drag==='move'&&moveDrag?.kind==='rows')){
      if(y>b.height-14)dy=Math.max(4,Math.min(45,(y-b.height+14)/3+4));
      else if(y<TOP)dy=-Math.max(4,Math.min(45,(TOP-y)/3+4));
    }
    if(dx)port.scrollLeft+=dx;if(dy)port.scrollTop+=dy;
    if(drag==='move')updateMoveTarget(e);
    else if(drag==='columns')selectColumn(indexAt(xs,Math.max(0,x-LEFT+port.scrollLeft)),true);
    else if(drag==='rows')selectRow(indexAt(ys,Math.max(0,y-TOP+port.scrollTop)),true);
    else {const p=hit(e);if(drag==='fill')fillEnd=Math.min(model.maxRow,Math.max(p.r,region.r2));else cell=p;}
    return !!(dx||dy);
  }
  function scrollGridDrag(){
    gridFrame=0;
    if(dragPoint&&port?.hasPointerCapture?.(dragPoint.pointerId)&&extendDrag())gridFrame=requestAnimationFrame(scrollGridDrag);
  }
  function up(e){
    const d=drag,end=fillEnd,resize=resizeDrag,mv=moveDrag,preview=d==='resize'&&resize?.value!==undefined?resizePreview:null;
    clearDrag();
    if(preview)resizePreview=preview;
    if(port?.hasPointerCapture?.(e.pointerId))port.releasePointerCapture(e.pointerId);
    if(d==='fill'&&end>region.r2)fire(fillDown(end,true));
    if(d==='resize')fire(applyResize(resize,preview));
    if(d==='move-pending'&&mv){
      if(mv.kind==='cols')selectColumn(mv.clicked);
      else selectRow(mv.clicked);
    }
    if(d==='move'&&mv&&!mv.noop)fire(moveAxis(mv.kind,mv.start,mv.count,mv.dest));
  }
  async function fillDown(end=region.r2,series=false){
    if(!ready())return;
    const q={...region};
    if(!series){if(q.r1===q.r2){if(q.r1===1)return;q.r1--;}q.r2=q.r1;}
    const changes=fillPlan(model,q,end,series).filter(p=>String(cellOf(p.r,p.c).raw??'')!==p.value.replace(/^'/,''));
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
  function resolveAsk(ok){const f=settle;settle=null;askDetail='';dialogs?.closeAsker();f?.(ok?askValue:null);}
  export async function findFolio(){
    if(!model||frozen)return;
    await syncDraft();
    modal='folio';
    await dialogs?.showLookup(true);
  }
  function jumpToFolio(row){
    const target=canonical(row,6);
    select(target);reveal(target);closeLookup();
  }
  export async function findSheet(){if(!book||frozen)return;await syncDraft();modal='sheets';query='';sheetStatusFilter='all';matchSheet=0;await dialogs?.showLookup(true);}
  export async function find(replace=false){if(!book||frozen)return;await syncDraft();searchRegion={...region};searchId=sheetId;
    modal=replace?'replace':'find';query='';replacement='';hits=[];hitIndex=-1;findInfo='';await dialogs?.showLookup(true);}
  function closeLookup(){queryVersion++;dialogs?.closeLookupDialog();modal='';focusGrid();}
  function invalidate(){hits=[];hitIndex=-1;findInfo='';queryVersion++;}
  function regexFor(s){const escaped=s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');return new RegExp(whole?'^'+escaped+'$':escaped,matchCase?'g':'gi');}
  async function collect(){
    const version=queryVersion, re=regexFor(query), out=[];
    const subset=scope==='all'?info.sheets:info.sheets.filter(s=>s.id===searchId);
    for(const s of subset){
      const sh=s.id===sheetId?model:await book.sheet(s.id);
      if(version!==queryVersion)throw Error('Đã thay đổi điều kiện tìm.');
      const matches=[];
      for(const [key,v] of Object.entries(sh.cells)){
        if(v.formula||!v.raw)continue;
        const p=position(key);if(!p||scope==='selection'&&!inside(searchRegion,p.r,p.c))continue;
        re.lastIndex=0;if(re.test(String(v.raw)))matches.push({...p,id:s.id,raw:String(v.raw),quote:!!v.textValue});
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
        if(mode==='one'&&hitIndex<0){findInfo='Chọn Tìm tiếp để xem ô trước khi thay.';return;}
        const targets=mode==='all'?hits:[hits[hitIndex]];
        if(mode==='all'&&await ask('Thay nội dung tại '+targets.length+' ô?','confirm')===null)return;
        const batches=new Map();for(const h of targets){if(!batches.has(h.id))batches.set(h.id,[]);batches.get(h.id).push({r:h.r,c:h.c,value:(v=>h.quote&&v?"'"+v:v)(h.raw.replace(regexFor(query),()=>replacement))});}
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
        delete:'Đã xóa sheet '+oldName,color:isBlackTabColor(value)?'Đã đánh dấu xong (tab đen) '+oldName:value?'Đã cập nhật màu tab '+oldName:'Đã bỏ màu tab '+oldName,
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
  async function fitRowHeightsFor(indices){
    if(!ready()||!indices?.length)return;
    const id=sheetId;
    if(info.liveSync){
      await applyLayout(id,{autoRows:indices});
      return;
    }
    const target=new Set(indices), sizes={};
    const ctx=document.createElement('canvas').getContext('2d');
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
      const lines=wrappedLines(content.text,width,s=>ctx.measureText(s).width,!!style.wrap);
      sizes[p.r]=Math.max(sizes[p.r]||16,rowPixels(lines,px));
    }
    const manualRows=fixedRows.get(id);
    if(manualRows){
      let released=false;
      for(const r of indices)if(manualRows.delete(r))released=true;
      if(released)fixedRowsGen++;
    }
    if(Object.keys(sizes).length)await applyLayout(id,{rows:sizes});
  }
  async function fitRowHeights(){
    if(!ready())return;
    const indices=info.liveSync?selectedDimensions('rows'):[...new Set(points().map(p=>p.r))];
    await fitRowHeightsFor(indices);
  }
  async function fitColWidths(indices){
    if(!ready()||!indices?.length)return;
    const id=sheetId;
    if(info.liveSync){
      await applyLayout(id,{autoCols:indices});
      return;
    }
    const target=new Set(indices), sizes={};
    const ctx=document.createElement('canvas').getContext('2d');
    if(!ctx)throw Error('Không đọc được kích thước chữ trên thiết bị này.');
    for(const [ref,content] of Object.entries(model.cells)){
      const p=position(ref);
      if(!p||!target.has(p.c)||!content.text)continue;
      const merged=intersectMerges(mergeTable,p.r,p.r,p.c,p.c)[0];
      if(merged&&merged.c1!==merged.c2)continue;
      const style=content.style||{}, px=(Number(style.size)||11)*4/3;
      const family=String(style.font||'Calibri').replace(/["\\]/g,'');
      ctx.font=(style.italic?'italic ':'')+(style.bold?'bold ':'')+px+'px "'+family+'"';
      let longest=0;
      for(const line of String(content.text).split('\n'))longest=Math.max(longest,ctx.measureText(line).width);
      sizes[p.c]=Math.max(sizes[p.c]||36,Math.min(560,Math.ceil(longest+18)));
    }
    for(const c of indices)if(!sizes[c])sizes[c]=defaultColWidth;
    await applyLayout(id,{cols:sizes});
  }
  async function setHiddenCols(mode,cols){
    if(!ready()||working)return;
    const list=[...new Set((cols||[]).map(Number))].filter(c=>Number.isInteger(c)&&c>=1&&c<=nc);
    if(!list.length)return;
    const id=sheetId;
    working=true;rowError='';
    try{
      await applyLayout(id,mode==='hide'?{hideCols:list}:{showCols:list});
      if(id===sheetId&&model){
        if(mode==='hide'){
          const nextCol=firstVisibleCol(nc,model.widths,Math.min(nc,Math.max(...list)+1));
          if(selectionMode==='columns')selectColumn(nextCol);
          else if(isColHidden(model.widths,cell.c))select(canonical(cell.r,nextCol));
          revealColumn(cell.c);
        }else{
          const lo=Math.min(...list), hi=Math.max(...list);
          selectColumn(lo);
          if(hi>lo)selectColumn(hi,true);
          revealColumn(lo);
        }
        const label=list.length===1?'cột '+letters(list[0]):list.length+' cột';
        status=(mode==='hide'?'Đã ẩn ':'Đã hiện ')+label+(info.liveSync?'.':'. Ctrl+Z / ⌘Z để hoàn tác.');
      }
      axisMenu=null;focusGrid();
    }catch(err){
      rowError=err?.message||String(err);status=rowError;
    }finally{working=false;}
  }
  async function moveAxis(kind,start,count,dest){
    if(!ready()||working)return;
    const col=kind==='cols', noun=col?'cột':'hàng', id=sheetId;
    working=true;pending++;frozen=true;rowError='';
    status='Đang di chuyển '+noun+'…';
    try{
      await syncDraft();
      await serial(async()=>{
        const opts={action:'move',start,count,dest};
        const result=await (col?book.cols(id,opts):book.rows(id,opts));
        if(info.liveSync&&!col)fixedRows.delete(id);
        state(result);hits=[];queryVersion++;
        if(id===sheetId){
          model=await book.sheet(id);
          const range=movedSelectionRange(start,count,dest);
          const pick=col?selectColumn:selectRow;
          pick(range.start);
          if(range.end>range.start)pick(range.end,true);
          await tick();reveal(col?{r:cell.r,c:range.start}:{r:range.start,c:cell.c});
          status='Đã di chuyển '+(count===1?'1 ':count+' ')+noun+(info.liveSync?'.':'. Ctrl+Z / ⌘Z để hoàn tác.');
        }
      });
      focusGrid();
    }catch(err){
      status=err?.message||String(err);
    }finally{pending--;frozen=false;working=false;}
  }
  // Chuẩn hóa mục lục 01-01: sheet đang mở hoặc "từ tab … đến tab …" (kiểm tra trước, rồi mới ghi).
  function openCatalogFormat(){
    if(!ready())return;
    fire(catalogDialog?.show());
  }
  export async function quickFormatCatalog(customOptions=null){
    if(!book||!model||working||frozen)return null;
    if(overlayEditing)throw Error('Hãy hoàn tất ô chữ nổi đang sửa trước khi format nhanh.');
    if(!ready())throw Error(status||'Không thể format nhanh sheet đang mở.');
    const tab=info.sheets.find(s=>s.id===sheetId)||{id:sheetId,name:model.name};
    const opts=customOptions?normalizeCatalogFormatOptions(customOptions):loadCatalogFormatOptions();
    working=true;axisMenu=null;hoverNote=null;
    status='Đang format nhanh sheet “'+tab.name+'”…';
    try{
      const out=await runCatalogFormat([tab],{apply:true,options:opts});
      const result=out?.results?.[0];
      const msg=quickCatalogFormatStatus(tab.name,result,!!info.liveSync);
      status=msg.text;
      if(msg.ok && out?.results?.some(r=>r.status==='ok') && !out.info){
        const warn=info.liveSync
          ? 'Đã ghi lên Google nhưng chưa tải lại được dữ liệu. Hãy tải lại Google Sheet trước khi sửa tiếp.'
          : 'Đã chuẩn hóa nhưng chưa hiển thị lại được sheet đang mở. Hãy chuyển sang sheet khác rồi quay lại.';
        status=warn;
        return {ok:false,message:warn,result};
      }
      tick().then(focusGrid);
      return {ok:msg.ok,message:msg.text,result};
    }catch(err){
      const text=err?.message||String(err);
      status=text;
      throw err;
    }finally{
      working=false;
    }
  }
  async function runCatalogFormat(tabs,{apply,options,onProgress,isCancelled}){
    const target=book;
    if(!target?.formatCatalogTabs)throw Error('Chưa mở Google Sheet hoặc tệp Excel.');
    if(!info.liveSync)await syncDraft();
    if(!apply)return target.formatCatalogTabs(tabs,{apply:false,options,onProgress,isCancelled});
    await syncDraft();
    frozen=true;pending++;
    try{
      return await serial(async()=>{
        remember();
        const out=await target.formatCatalogTabs(tabs,{apply:true,options,onProgress,isCancelled});
        if(!target.liveSync&&target===book&&out.results.some(r=>r.status==='ok')){
          state(await book.info());
          out.info=await book.info();out.sheet=await book.sheet(sheetId);
        }
        if(target===book&&out.info&&out.sheet){
          info=out.info;
          fixedRows.clear();
          fixedRowsGen++;
          await setSheet(out.sheet.id||sheetId,out.sheet,true);
          hits=[];queryVersion++;
        }
        const ok=out.results.filter(r=>r.status==='ok').length;
        status='Đã chuẩn hóa '+ok+'/'+out.results.length+' sheet mục lục.'+(!target.liveSync&&ok?' Nhấn Ctrl+S để lưu Excel.':'');
        return out;
      });
    }finally{pending--;frozen=false;}
  }
  // In 2 mặt: mở hộp thoại lọc tab theo màu, xuất PDF và chèn trang trắng cho hồ sơ lẻ trang (Google Sheet & Excel cục bộ).
  function openDuplexPrint(){
    if(!model){status='Hãy mở tệp Excel hoặc Google Sheet trước khi in 2 mặt.';return;}
    if(!info.liveSync&&!localDocId){status='Không xác định được tệp Excel cục bộ đang mở.';return;}
    fire(duplexDialog?.show());
  }
  function openBatchTabColor(options={}){
    if(!model){status='Hãy mở tệp Excel hoặc Google Sheet trước khi đổi màu tab.';return;}
    if(tabReason){status=tabReason;return;}
    fire(batchColorDialog?.show(options));
  }
  async function loadBatchTabColorList(){
    if(!book)return [];
    if(info.liveSync){
      const res=await gsheetApi.gsheetPrintTabs(info.spreadsheetId);
      return res?.tabs||[];
    }
    return book.printTabs();
  }
  async function applyBatchTabColors(items,targetColor){
    const target=book;
    if(!target?.setTabColors)throw Error('Chưa mở Google Sheet hoặc tệp Excel.');
    if(tabReason)throw Error(tabReason);
    await syncDraft();
    frozen=true;pending++;
    try{
      return await serial(async()=>{
        const res=await target.setTabColors(items,targetColor);
        if(target===book){
          info=await book.info();
          state(info);
          const currentTab=info.sheets.find(s=>s.id===sheetId);
          if(model&&currentTab)model={...model,color:currentTab.color};
          const count=res?.updated?.length||0;
          if(count){
            status=(targetColor?'Đã đổi màu ':'Đã bỏ màu ')+count+' tab.'+(info.liveSync?'':' Nhấn Ctrl+S để lưu Excel.');
          }
        }
        return res;
      });
    }finally{pending--;frozen=false;}
  }
  async function prepareDuplexPrint(){
    await syncDraft();
    await tail;
    if(info.liveSync){
      await book?.flushWrites?.();
      if(hasPendingChanges())throw Error('Còn nội dung chưa đồng bộ lên Google Sheet. Hãy đồng bộ xong rồi xuất PDF.');
    }
  }
  async function afterDuplexPrint(){
    if(info.liveSync){
      await book?.refreshTabs?.();
    }else if(book){
      info=await book.info();
      state(info);
    }
  }
  $: duplexApi = info.liveSync ? gsheetApi : {
    gsheetPrintTabs: async () => ({
      name: fileName.replace(/\.(xlsx|xlsm)$/i, '') || 'Excel',
      tabs: await book.printTabs(),
    }),
    exportLocalBatch: async (selected, onProgress, concurrency = 4, isCancelled = () => false) => {
      const overrideBytes = dirty ? await book.exportBytes(sheetId) : null;
      // Rust xóa cờ dừng khi bắt đầu, nên lệnh Dừng bấm trong lúc chuẩn bị phải được chặn tại đây.
      if (isCancelled()) throw Error('Đã dừng theo yêu cầu.');
      return exportLocalExcelPdfs(localDocId, selected.map(t => t.name), overrideBytes, onProgress, concurrency);
    },
    cancelLocalExport: () => cancelLocalExcelPdf(),
    gsheetClearTabColors: async (_id, items) => {
      if (info.readOnly) return { cleared: [], kept: items.map(i => i.name), skipped: [] };
      return book.clearTabColors(items);
    },
    savePdfFile: (bytes, name) => gsheetApi.savePdfFile(bytes, name),
  };
  async function resizeDim(kind){
    if(!ready())return;
    const id=sheetId, indices=selectedDimensions(kind);
    const n=Number(await ask(kind==='rows'?'Chiều cao hàng (px)':'Chiều rộng cột (px)','text',kind==='rows'?model.heights?.[cell.r]??(model.defaultRowHeight||(info.liveSync?GOOGLE_DEFAULT_ROW_HEIGHT:24)):model.widths?.[cell.c]??defaultColWidth));
    if(!Number.isFinite(n)||n<=0)return;
    const vals=Object.fromEntries(indices.map(i=>[i,info.liveSync?Math.max(1,Math.round(n)):n]));
    await applyLayout(id,{[kind]:vals},kind==='rows');
  }
  async function showAxisMenu(kind,e,cellTarget=null){
    if(!model||frozen)return;
    const cls=kind==='col'?'.col-menu-trigger':'.row-menu-trigger';
    const trigger=e?.currentTarget?.closest?.(cls);
    if(axisMenu?.kind===kind&&trigger&&!cellTarget){axisMenu=null;return;}
    const x=e?.clientX??120, y=e?.clientY??120;
    const anchor=trigger||{getBoundingClientRect:()=>new DOMRect(x,y,0,0)};
    closePopups();
    await syncDraft();rowError='';
    axisMenu={kind,cellTarget,anchor};
  }
  function mountIn(node,target){
    const update=host=>{if(host&&node.parentNode!==host)host.replaceChildren(node);};
    update(target);
    return {update,destroy(){node.remove();}};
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
    if(target.classList.contains('data')){
      const p=canonical(r,c);
      if(selectionMode==='columns'&&c>=region.c1&&c<=region.c2){
        fire(showAxisMenu('col',e));
        return;
      }
      if(!((selectionMode==='rows'&&r>=region.r1&&r<=region.r2)||
        (selectionMode==='cells'&&!extras.length&&inside(region,r,c))))select(p);
      const summary=cellCommentSummary(cellOf(p.r,p.c));
      const openThreads=summary.threads.filter(t=>t.status!=='RESOLVED');
      const ownThreads=summary.threads.filter(t=>t.headPost?.author?.me);
      const cellTarget={
        r:p.r,c:p.c,address:addr(p.r,p.c),
        hasAny:summary.hasAny,
        singleOpenThreadId:summary.threads.length===1&&openThreads.length===1?openThreads[0].commentId:'',
        singleOwnThreadId:summary.threads.length===1&&ownThreads.length===1?ownThreads[0].commentId:'',
        legacyOnly:!summary.threads.length&&!!summary.note,
        canEdit:canEditNote
      };
      fire(showAxisMenu('row',e,cellTarget));
      return;
    }
    if(!((selectionMode==='rows'&&r>=region.r1&&r<=region.r2)))selectRow(r);
    fire(showAxisMenu('row',e));
  }
  async function openNoteEditor(r=cell.r,c=cell.c){
    if(!model||frozen)return;
    axisMenu=null;hoverNote=null;
    await syncDraft();
    const p=canonical(r,c), address=addr(p.r,p.c), value=cellOf(p.r,p.c), summary=cellCommentSummary(value);
    if(!canEditNote&&!summary.hasAny){status=noteReadOnlyReason;return;}
    noteTarget={r:p.r,c:p.c,address,cellText:String(value?.text??''),isRedFill:isRedCellColor(value?.style?.fill)};
    noteDraft='';noteError='';commentModal='note';
    await commentDialogs?.openEditor();
  }
  async function openNoteList(){
    if(!model||frozen)return;
    axisMenu=null;hoverNote=null;noteError='';
    await syncDraft();
    commentModal='notes';
    await commentDialogs?.openList();
  }
  function closeCommentDialog(){
    commentDialogs?.closeDialog();
    commentModal='';noteTarget=null;noteDraft='';noteError='';
    focusGrid();
  }
  async function runCommentOp(op,successMsg){
    if(!canEditNote||working)return false;
    const id=sheetId;
    working=true;pending++;frozen=true;noteError='';
    try{
      await syncDraft();
      await serial(async()=>{
        state(await book.comment(id,op));
        if(id===sheetId)model=await book.sheet(id);
      });
      status=successMsg;
      return true;
    }catch(err){
      noteError=err?.message||String(err);status=noteError;
      return false;
    }finally{working=false;pending--;frozen=false;}
  }
  async function insertComment(){
    if(!noteTarget||!noteDraft.trim())return;
    const content=applyReviewerPrefix(noteDraft,reviewerName);
    if(await runCommentOp({kind:'insert',r:noteTarget.r,c:noteTarget.c,content},'Đã đăng cmt ô '+noteTarget.address+'.')){
      noteDraft='';
    }
  }
  async function replyComment(commentId,content){
    const text=applyReviewerPrefix(content,reviewerName);
    await runCommentOp({kind:'reply',commentId,content:text},'Đã gửi trả lời cmt.');
  }
  async function resolveComment(commentId,resolve=true){
    axisMenu=null;
    await runCommentOp({kind:resolve?'resolve':'reopen',commentId},resolve?'Đã đánh dấu Resolve cmt.':'Đã mở lại cmt.');
  }
  async function updateCommentPost(commentId,postId,content){
    await runCommentOp({kind:'update',commentId,postId,content},'Đã cập nhật nội dung cmt.');
  }
  async function deleteCommentThread(commentId){
    axisMenu=null;
    await runCommentOp({kind:'delete',commentId},'Đã xóa bình luận.');
  }
  async function deleteCommentReply(commentId,postId){
    await runCommentOp({kind:'deleteReply',commentId,postId},'Đã xóa phản hồi.');
  }
  async function deleteTargetFromMenu(target){
    axisMenu=null;
    if(!target)return;
    if(target.singleOwnThreadId){
      await deleteCommentThread(target.singleOwnThreadId);
    }else if(target.legacyOnly){
      await clearLegacyNote(target);
    }
  }
  async function clearLegacyNote(target){
    if(!target||!canEditNote||working)return;
    const id=sheetId;
    working=true;pending++;frozen=true;noteError='';
    try{
      await syncDraft();
      await serial(async()=>{
        state(await book.note(id,{r:target.r,c:target.c,note:null}));
        if(id===sheetId)model=await book.sheet(id);
      });
      status='Đã xóa ghi chú cũ ô '+target.address+'.';
    }catch(err){
      noteError=err?.message||String(err);status=noteError;
    }finally{working=false;pending--;frozen=false;}
  }
  async function jumpToComment(item){
    closeCommentDialog();
    select({r:item.r,c:item.c});
    await tick();reveal(cell);focusGrid();
    status='Ô '+item.address+(item.preview?' · '+item.preview:'');
  }
  export async function openCatalogTool(kind,fileKey,quick=false){
    if(!book||working||frozen)return;
    if(!['serials','highlights','sortTabs','missingVolumes','duplexPrint','catalogFormat','batchTabColor'].includes(kind))
      throw Error('Không nhận diện được công cụ hồ sơ. Hãy tải lại ứng dụng.');
    const source=book;
    const key=info.liveSync?info.spreadsheetId:fileKey;
    if(!key)throw Error('Không xác định được bảng. Hãy mở lại tệp.');
    // Opening the preview must never submit a draft or retry a failed write.
    await committing;
    await tail;
    if(book!==source||working||frozen)return;
    if(pending||editMode||overlayEditing)throw Error('Hãy hoàn tất ô đang sửa trước khi xử lý hồ sơ.');
    if(kind==='catalogFormat'){
      openCatalogFormat();
      return;
    }
    if(kind==='duplexPrint'){
      openDuplexPrint();
      return;
    }
    if(kind==='batchTabColor'){
      openBatchTabColor();
      return;
    }
    if(kind==='sortTabs'&&tabReason)throw Error(tabReason);
    working=true;frozen=true;axisMenu=null;hoverNote=null;
    if(kind==='highlights'&&catalogDocked&&!quick){
      catalogDocked=false;
      return;
    }
    try{
      if(kind==='missingVolumes'){
        const {default:Dialog}=await import('./excel/MissingVolumesDialog.svelte');
        if(source!==book)throw Error('Bảng đang mở đã thay đổi.');
        MissingVolumesDialog=Dialog;
        return;
      }
      if(kind==='sortTabs'){
        const {default:Dialog}=await import('./excel/SortTabsDialog.svelte');
        if(source!==book)throw Error('Bảng đang mở đã thay đổi.');
        tabSort=info.liveSync
          ? {preview:()=>source.previewTabSort(),restore:()=>source.previewTabRestore(),backupAt:()=>source.tabSortBackupAt(),apply:report=>source.applyTabSort(report)}
          : createLocalTabSort(source,key);
        SortTabsDialog=Dialog;
        return;
      }
      const docKey=(info.liveSync?'google:':'excel:')+key;
      const [{default:Dialog},tool]=kind==='highlights'
        ? await Promise.all([import('./excel/HighlightIssuesDialog.svelte'),import('./catalog-highlights.js')])
        : await Promise.all([import('./excel/SerialNumberDialog.svelte'),import('./serial-numbers.js')]);
      if(source!==book)throw Error('Bảng đang mở đã thay đổi.');
      quickStart=quick;
      catalogTask=kind==='highlights'
        ? tool.createHighlightTask(source,docKey,()=>sheetId)
        : tool.createSerialTask(source,docKey,undefined,()=>sheetId);
      catalogDocked=false;
      ToolDialog=Dialog;
    }catch(e){working=false;frozen=false;throw e;}
  }
  function applyTabSort(report){
    return serial(async()=>{
      const count=await tabSort.apply(report);
      info=await book.info();
      state(info);hits=[];queryVersion++;
      model=await book.sheet(sheetId);
      status=(report.restoreAt?'Đã khôi phục':'Đã sắp xếp')+(info.liveSync?' và xác minh thứ tự tab trên Google Sheets. ':' thứ tự tab. ')+count+' tab đổi vị trí.'+(info.liveSync?'':' Nhấn Ctrl+S để lưu Excel.');
    });
  }
  function closeTabSort(){
    SortTabsDialog=null;working=false;frozen=false;
    tick().then(focusGrid);
  }
  function closeMissingVolumes(){
    MissingVolumesDialog=null;working=false;frozen=false;
    tick().then(focusGrid);
  }
  function createIssueReport(){
    return serial(async()=>{
      const created=await catalogTask.createReport();
      info=await book.info();
      state(info);hits=[];queryVersion++;
      status='Đã tạo tab '+created.name+' trên Google Sheets.';
      return created;
    });
  }
  function openIssueReport(id){
    closeCatalogTool();
    onshowexcel();
    changeSheet(id);
  }
  async function applyCatalogTool(report,options){
    return serial(async()=>{
      try{
        const result=await catalogTask.apply(report,options);
        const applied=result.rows.filter(t=>t.status==='applied');
        const count=applied.reduce((sum,t)=>sum+t.changes.length,0);
        const summary=catalogTask.restorePreview
          ? (report.restore?'Đã khôi phục ':'Đã đánh lại ')+count+' ô STT'
          : (report.mode==='clear'?'Đã bỏ nền đỏ ':'Đã bôi đỏ ')+count+' ô';
        status=summary+' trên '+applied.length+' tab.'+
          (!info.liveSync&&count?' Nhấn Ctrl+S để lưu Excel.':'');
        return result;
      }finally{
        info=await book.info();
        state(info);hits=[];queryVersion++;
        if(!syncState.metadataUncertain){
          model=await book.sheet(sheetId);
          modelGen++;
        }
      }
    });
  }
  async function clearCatalogBackgrounds(options){
    return serial(async()=>{
      try {
        const result=await catalogTask.clearAll(options);
        status=result.message;
        return result;
      } finally {
        info=await book.info(); state(info); hits=[]; queryVersion++;
        if(!syncState.metadataUncertain){model=await book.sheet(sheetId); modelGen++;}
      }
    });
  }
  function clearCatalogTool(){
    ToolDialog=null;catalogTask=null;catalogDocked=false;SortTabsDialog=null;MissingVolumesDialog=null;
  }
  function closeCatalogTool(){
    if(!catalogDocked){working=false;frozen=false;}
    clearCatalogTool();
    tick().then(focusGrid);
  }
  async function jumpToAuditIssue(target){
    if(!book||!target||catalogDocked&&(working||frozen||overlayEditing))return false;
    if(!info.sheets.some(t=>t.id===target.sheetId&&t.name===target.sheetName))
      throw Error('Tab đã đổi tên hoặc không còn trong danh sách. Hãy tải lại bảng.');
    const fromDialog = !catalogDocked;
    if(fromDialog){
      catalogDocked=true;working=false;frozen=false;
      onshowexcel();
      await tick();
    }
    let moved = false;
    try {
      moved = await goToLocation({sheetId:target.sheetId,cell:target.address});
      if(!moved) return false;
      status=target.sheetName+' · '+target.address+' · '+target.message;
      await tick();onauditjump(target);
      return true;
    } finally {
      if(!moved && fromDialog && catalogTask) {
        catalogDocked=false;working=true;frozen=true;
      }
    }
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
    }else if(modal!=='folio'&&e.key==='Enter'&&isSearchInput){e.preventDefault();fire(searchRun(e.shiftKey?'prev':'next'));}
  }
</script>

<svelte:window on:pointerdown={()=>book?.notifyActivity?.()} on:keydown={()=>book?.notifyActivity?.()} on:focus={()=>{book?.onWindowFocus?.();}}/>
<svelte:document on:visibilitychange={()=>{if(!document.hidden)book?.onWindowFocus?.();}}/>

<section class="excel-pane" aria-label="Đối chiếu bảng Excel">
  <header class="pane-head">
    <strong title={fileName}>{fileName||'EXCEL'}</strong>
  </header>
  {#if tools}<div hidden={!toolbarHost} use:mountIn={toolbarHost}>
    <ExcelFormatBar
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
      {selectedHasNote}
      noteCount={noteCounts.total}
      openNoteCount={noteCounts.open}
      canOpenNotes={!!model&&!frozen}
      axisMenuKind={axisMenu?.kind||''}
      onformat={format}
      onwrapmode={applyWrapMode}
      onmerge={mode=>fire(applyMerge(mode))}
      onfilldown={()=>fire(fillDown())}
      onresizedim={kind=>fire(resizeDim(kind))}
      onfitrows={()=>fire(fitRowHeights())}
      onundo={()=>fire(undo())}
      onredo={()=>fire(redo())}
      onaxismenu={(kind,e)=>fire(showAxisMenu(kind,e))}
      oncomment={()=>fire(openNoteEditor(cell.r,cell.c))}
      oncommentlist={()=>fire(openNoteList())}
    />
  </div>{/if}
  {#if tools && model}
    <div class="formula">
      <output class="name-box">{model?addr(cell.r,cell.c):'—'}</output>
      <div class="formula-box">
        <span class="fx" aria-hidden="true">fx</span>
        <input aria-label="Nội dung ô đang chọn" bind:this={bar} value={draft}
          disabled={editDisabled}
          on:focus={()=>startEdit(undefined,'bar')} on:input={e=>draft=e.currentTarget.value}
          on:keydown={editorKey} on:blur={()=>{if(editMode==='bar')fire(commitEdit());}}>
      </div>
    </div>
  {/if}
  <div class="body">
    {#if !model}
      <div class="doc-start">
        <ExcelIcon aria-hidden="true" />
        <b>Mục lục hồ sơ</b>
        <p>Chọn tệp .xlsx, .xlsm hoặc mở liên kết Google Sheets.</p>
        <div class="actions">
          <button on:click={onopenexcel}>Mở Excel</button>
          <button on:click={onopengoogle}>Mở Google Sheet</button>
        </div>
      </div>
    {/if}
    <!-- svelte-ignore a11y_no_noninteractive_tabindex -->
    <div class="port" role="grid" aria-label="Bảng ô Excel" aria-rowcount={nr} aria-colcount={nc}
      aria-activedescendant={model?'dc-'+addr(cell.r,cell.c):undefined} tabindex={model?0:-1} bind:this={port}
      bind:clientWidth={width} bind:clientHeight={height}
      on:scroll={()=>{sx=port.scrollLeft;sy=port.scrollTop;if(hoverNote)hoverNote=null;}}
      on:wheel|nonpassive={wheel} on:keydown={gridKey}
      on:copy={e=>copy(e)} on:cut={e=>copy(e,true)} on:paste={paste}
      on:contextmenu={gridContext} on:pointerdown={down} on:pointermove={dragging} on:pointerleave={()=>(hoverNote=null)} on:pointerup={up}
      on:lostpointercapture={clearDrag} on:pointercancel={clearDrag}
      on:dblclick={e=>{
        const handle=e.target.closest('.resize-handle');
        if(handle&&ready()){
          e.preventDefault();e.stopPropagation();
          const kind=handle.dataset.kind, n=Number(handle.dataset.index);
          const indices=handleIndices(kind,n);
          fire(kind==='cols'?fitColWidths(indices):fitRowHeightsFor(indices));
          return;
        }
        if(e.target===port||e.target.closest('.data')){select(hit(e));startEdit();}
      }}>
      {#if model}
        <div class="space" class:gsheet={!!info.liveSync} class:hide-gridlines={!!model.hideGridlines} class:moving-axis={drag==='move'} style={`width:${LEFT+xs[nc]}px;height:${TOP+ys[nr]}px;--cell-pad-y:${Math.max(0.5,+(3*scale).toFixed(2))}px;--cell-pad-x:${Math.max(0.5,+(3*scale).toFixed(2))}px;`}>
          {#each view.cells as p (p.r+':'+p.c)}
            {@const key=addr(p.r,p.c)}
            {@const value=queuedCells.get(sheetId+':'+key)||model.cells[key]}
            {@const cmt=value&&(value.comments?.length||value.note)?cellCommentSummary(value):null}
            {@const active=cell.r===p.r&&cell.c===p.c}
            {@const extra=extraKeys.has(key)}
            {@const chosen=inside(region,p.r,p.c)||extra}
            {@const wrapMode=value?.style?.wrapMode||(value?.style?.wrap?'wrap':wrapModes.get(sheetId+':'+key))||defaultWrap}
            {@const borders=googleCellBorders(model.cells,p,scale)}
            <div role="gridcell" id={'dc-'+key} aria-rowindex={p.r} aria-colindex={p.c}
              aria-selected={chosen} data-endrow={p.r2} class="data" class:active class:extra class:has-note={!!cmt?.hasOpen} class:has-resolved-note={!!cmt?.onlyResolved} class:selected-row={selectionMode==='cells'&&region.r1===region.r2&&region.c1===region.c2&&p.r===cell.r} class:overlay-row={overlayRow>0&&p.r<=overlayRow&&overlayRow<=p.r2}
              class:filling={drag==='fill'&&p.r>region.r2&&p.r<=fillEnd&&p.c>=region.c1&&p.c<=region.c2}
              style={rect(p.r,p.c,p.r2,p.c2,xs,ys)+styles(value?.style,scale,wrapMode,!!value?.text,defaultStyle)+borders}><span class="cell-value">{value?.text??''}</span></div>
          {/each}
          {#each overlayOutlines as box (box.key)}
            <div aria-hidden="true" class="overlay-cell-outline" style={rect(box.r1,box.c1,box.r2,box.c2,xs,ys)}></div>
          {/each}
          <div aria-hidden="true" class="selection-outline" style={rect(outline.r1,outline.c1,outline.r2,outline.c2,xs,ys)}></div>
          {#if !editMode && selectionMode==='cells' && !info.readOnly && !model.protected}
            <span class="knob" title="Kéo xuống để điền" style={'left:'+(LEFT+xs[outline.c2]-5)+'px;top:'+(TOP+ys[outline.r2]-5)+'px;'}></span>
          {/if}
          {#each view.cols as c (c)}
            {@const colW=xs[c]-xs[c-1]}
            {@const colSel=selectionMode==='columns'&&region.c1<=c&&c<=region.c2}
            {@const colDragging=drag==='move'&&moveDrag?.kind==='cols'&&c>=moveDrag.start&&c<moveDrag.start+moveDrag.count}
            <div class="colhead" role="columnheader" data-col={c}
              title={colSel&&!editDisabled?'Kéo để đổi vị trí cột · Chuột phải để ẩn/chèn/xóa':'Chọn cột '+letters(c)+' · Kéo viền để chỉnh rộng · Chuột phải để ẩn/chèn/xóa'}
              aria-selected={colSel} class:hilite={region.c1<=c&&c<=region.c2} class:draggable={colSel&&!editDisabled} class:dragging-source={colDragging}
              style={'left:'+(LEFT+xs[c-1])+'px;top:'+sy+'px;width:'+colW+'px;height:'+TOP+'px;'}>
              {#if !editDisabled&&colW>=34}<span class="axis-grip col-grip" title={'Kéo để đổi vị trí cột '+letters(c)} aria-hidden="true"></span>{/if}
              <span class="head-label">{letters(c)}</span>
              <span class="resize-handle col-resize" data-kind="cols" data-index={c} title="Kéo để chỉnh chiều rộng cột · Nhấp đúp để tự vừa"></span>
            </div>
          {/each}
          {#each visibleHiddenSpans as span (span.start+':'+span.end)}
            {@const rawX=LEFT+xs[span.start-1]}
            {@const btnLeft=span.start===1?LEFT+2:span.end===nc?Math.max(LEFT+2,rawX-20):rawX-10}
            {@const spanLabel=span.start===span.end?'cột '+letters(span.start):'các cột '+letters(span.start)+'–'+letters(span.end)}
            <button type="button" class="hidden-col-btn"
              title={'Hiện '+spanLabel+' (nhấp để hiện lại)'}
              aria-label={'Hiện '+spanLabel}
              disabled={editDisabled||working}
              style={'left:'+btnLeft+'px;top:'+(sy+2)+'px;'}
              on:pointerdown|stopPropagation
              on:click|stopPropagation={()=>fire(setHiddenCols('show',Array.from({length:span.end-span.start+1},(_,i)=>span.start+i)))}>
              <svg viewBox="0 0 16 12" width="14" height="10" aria-hidden="true">
                {#if span.start>1}<path d="M6 2.2 2.2 6 6 9.8" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>{/if}
                {#if span.end<nc}<path d="M10 2.2 13.8 6 10 9.8" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>{/if}
              </svg>
            </button>
          {/each}
          {#each view.rows as r (r)}
            {@const rowH=ys[r]-ys[r-1]}
            {@const rowSel=selectionMode==='rows'&&region.r1<=r&&r<=region.r2}
            {@const rowDragging=drag==='move'&&moveDrag?.kind==='rows'&&r>=moveDrag.start&&r<moveDrag.start+moveDrag.count}
            <div class="rowhead" role="rowheader" data-row={r}
              title={rowSel&&!editDisabled?'Kéo để đổi vị trí hàng · Chuột phải để chèn/xóa':'Chọn hàng '+r+' · Kéo viền để chỉnh cao · Chuột phải để chèn/xóa'}
              class:hilite={region.r1<=r&&r<=region.r2} class:overlay-row={overlayRow===r} class:draggable={rowSel&&!editDisabled} class:dragging-source={rowDragging}
              style={'left:'+sx+'px;top:'+(TOP+ys[r-1])+'px;width:'+LEFT+'px;height:'+rowH+'px;'}>
              {#if !editDisabled&&rowH>=20}<span class="axis-grip row-grip" title={'Kéo để đổi vị trí hàng '+r} aria-hidden="true"></span>{/if}
              <span class="head-label">{r}</span>
              <span class="resize-handle row-resize" data-kind="rows" data-index={r} title="Kéo để chỉnh chiều cao hàng · Nhấp đúp để tự vừa"></span>
            </div>
          {/each}
          <div class="corner" title="Chọn toàn bộ sheet" style={'left:'+sx+'px;top:'+sy+'px;width:'+LEFT+'px;height:'+TOP+'px;'}></div>
          {#if resizeGuide}
            <div class="resize-guide" class:horizontal={resizeGuide.kind==='rows'} style={resizeGuide.kind==='rows'?'top:'+resizeGuide.edge+'px;left:'+sx+'px;width:'+width+'px':'left:'+resizeGuide.edge+'px;top:'+sy+'px;height:'+height+'px'}></div>
            {#if resizeGuide.label}
              <div class="drag-badge" style={resizeGuide.kind==='rows'?'left:'+(sx+LEFT+8)+'px;top:'+Math.max(sy+TOP+4,resizeGuide.edge-24)+'px':'left:'+Math.min(sx+width-96,resizeGuide.edge+8)+'px;top:'+(sy+TOP+6)+'px'}>{resizeGuide.label}</div>
            {/if}
          {/if}
          {#if moveGuide}
            <div class="move-guide" class:horizontal={moveGuide.kind==='rows'} class:noop={moveGuide.noop} style={moveGuide.kind==='rows'?'top:'+(moveGuide.edge-1)+'px;left:'+sx+'px;width:'+width+'px':'left:'+(moveGuide.edge-1)+'px;top:'+sy+'px;height:'+height+'px'}></div>
            <div class="drag-badge move-badge" class:noop={moveGuide.noop} style={moveGuide.kind==='rows'?'left:'+(sx+LEFT+8)+'px;top:'+Math.max(sy+TOP+4,moveGuide.edge-26)+'px':'left:'+Math.max(sx+LEFT+4,Math.min(sx+width-180,moveGuide.edge+8))+'px;top:'+(sy+TOP+6)+'px'}>{moveGuide.label}</div>
          {/if}
          {#if editMode==='cell'}
            <textarea aria-label={'Sửa ô '+addr(cell.r,cell.c)} bind:this={input} bind:value={draft}
              disabled={frozen} style={editBox+styles(selected.style,scale,'wrap',true,defaultStyle)} on:keydown={editorKey}
              on:blur={()=>{if(editMode==='cell')fire(commitEdit());}}></textarea>
          {/if}
        </div>
      {/if}
    </div>
  </div>
  {#if SortTabsDialog}
    <svelte:component this={SortTabsDialog} {fileName} liveSync={!!info.liveSync} onscan={tabSort.preview}
      onrestore={tabSort.restore} getBackupAt={tabSort.backupAt}
      onapply={applyTabSort} onclose={closeTabSort}/>
  {/if}
  {#if MissingVolumesDialog}
    <svelte:component this={MissingVolumesDialog} {fileName} liveSync={!!info.liveSync}
      onscan={async()=>info.liveSync ? (await book.previewTabSort()).before : (await book.info()).sheets}
      onclose={closeMissingVolumes}/>
  {/if}
  {#if ToolDialog && catalogTask}
    {#key catalogTask}
    <svelte:component this={ToolDialog}
      {fileName} liveSync={!!info.liveSync}
      activeSheetName={model?.name||''}
      currentSheetId={sheetId}
      sheets={info.sheets}
      {...(catalogTask.restorePreview ? {onrestorePreview:catalogTask.restorePreview,onreplan:catalogTask.replan}
        : {quickStart,readOnly:!!info.readOnly,onjump:jumpToAuditIssue,docked:catalogDocked,onexpand:oncheckcatalog,
          model,syncing:pending>0||!!editMode||(!!info.liveSync&&(syncState.pending>0||syncState.status!=='synced')),
          onrefresh:catalogTask.refresh,onreport:createIssueReport,onopenreport:openIssueReport,onclear:clearCatalogBackgrounds})}
      onscan={catalogTask.scan} onapply={applyCatalogTool} onclose={closeCatalogTool}
    />
    {/key}
  {/if}
  <div class="tabline">
    <button title={sheetColorStats.total>0?'Tìm tab · '+sheetColorStats.coloredCount+'/'+sheetColorStats.total+' có màu · '+sheetColorStats.uncoloredCount+' chưa xong':'Tìm tab'} class="counter" on:click={()=>fire(findSheet())} disabled={!info.sheets.length}>{sheetColorStats.coloredCount>0?sheetColorStats.uncoloredCount+' chưa xong':info.sheets.length+' sheet'}</button>
    <button title="Sheet trước" aria-label="Sheet trước" disabled={frozen||activeIndex<=0} on:click={()=>fire(stepSheet(-1))}>‹</button>
    <SheetTabs sheets={info.sheets} activeId={sheetId} disabled={frozen} reorderable={!tabReason} onselect={id=>changeSheet(id,false)} onmenu={id=>fire(openTabMenu(id))} onmove={moveSheet} onmarkblack={tabReason?null:markSheetBlack}/>
    <button title="Sheet sau" aria-label="Sheet sau" disabled={frozen||activeIndex<0||activeIndex>=info.sheets.length-1} on:click={()=>fire(stepSheet(1))}>›</button>
    <button type="button" class="pdf-match-btn" class:has-match={!!matchedTabPdf&&!matchedTabPdfOpen} class:is-open={matchedTabPdfOpen}
      disabled={frozen||!model}
      title={!model?'Mở Excel để tìm PDF theo tab':matchedTabPdfOpen?'Đang mở PDF khớp tab “'+model.name+'”: '+matchedTabPdf.name+' · Nhấp để tìm PDF khác trong thư mục':matchedTabPdf?'Mở PDF khớp tab “'+model.name+'”: '+matchedTabPdf.name:pdfFolderName?'Tìm file PDF cho tab “'+model.name+'” trong thư mục “'+pdfFolderName+'”':'Chọn thư mục PDF để tìm và mở file khớp với tab “'+model.name+'”'}
      on:click={()=>onfindpdf(model?.name||'')}>
      <PdfIcon class="mini-pdf-icon" aria-hidden="true"/>
      <span>{matchedTabPdfOpen?'PDF ✓':matchedTabPdf?'Mở PDF':'Tìm PDF'}</span>
    </button>
  </div>
</section>

<AxisContextMenu
  {axisMenu}
  {region}
  {colReason}
  {rowReason}
  {editReason}
  {rowError}
  {status}
  {working}
  canHideCols={canHideSelectedCols}
  adjacentHidden={adjacentHiddenColList}
  allHidden={allHiddenColList}
  restore={port}
  onclose={()=>(axisMenu=null)}
  onaction={(kind,action)=>fire(changeAxis(kind,action))}
  onhidecols={()=>fire(setHiddenCols('hide',selectedVisibleCols))}
  onshowcols={cols=>fire(setHiddenCols('show',cols))}
  oncomment={target=>fire(openNoteEditor(target.r,target.c))}
  onresolvecomment={(id,res)=>fire(resolveComment(id,res))}
  ondeletecomment={target=>fire(deleteTargetFromMenu(target))}
/>

<CommentDialogs
  bind:this={commentDialogs}
  modal={commentModal}
  {working}
  {model}
  sheetName={model?.name||''}
  {canEditNote}
  {noteReadOnlyReason}
  {reviewerName}
  {noteTarget}
  bind:noteDraft
  {noteError}
  onclose={closeCommentDialog}
  onreviewerchange={setReviewerName}
  oninsertcomment={()=>fire(insertComment())}
  onreplycomment={(id,txt)=>fire(replyComment(id,txt))}
  onresolvecomment={(id,res)=>fire(resolveComment(id,res))}
  onupdatepost={(cid,pid,txt)=>fire(updateCommentPost(cid,pid,txt))}
  ondeletecomment={cid=>fire(deleteCommentThread(cid))}
  ondeletereply={(cid,pid)=>fire(deleteCommentReply(cid,pid))}
  onclearlegacynote={target=>fire(clearLegacyNote(target))}
  onjump={item=>fire(jumpToComment(item))}
  oneditcell={item=>fire(openNoteEditor(item.r,item.c))}
/>

{#if hoverNote}
  <div class="note-preview" role="tooltip" style:left={hoverNote.x+'px'} style:top={hoverNote.y+'px'}>
    <div class="note-preview-head">
      <strong>Cmt · {hoverNote.address}</strong>
      <span class="note-preview-status" class:resolved={hoverNote.onlyResolved}>{hoverNote.onlyResolved?'✓ Đã Resolve':'Đang mở'}</span>
      {#if hoverNote.isRedFill}<span class="note-preview-red">Ô tô đỏ</span>{/if}
    </div>
    {#if hoverNote.primaryAuthor}
      <div class="note-preview-meta">{hoverNote.primaryAuthor}{#if hoverNote.primaryTime} · {hoverNote.primaryTime}{/if}</div>
    {/if}
    <p>{hoverNote.primaryText}</p>
    {#if hoverNote.primaryReplyCount>0||hoverNote.totalCount>1}
      <div class="note-preview-foot">
        {#if hoverNote.primaryReplyCount>0}+{hoverNote.primaryReplyCount} trả lời{/if}
        {#if hoverNote.primaryReplyCount>0&&hoverNote.totalCount>1} · {/if}
        {#if hoverNote.totalCount>1}{hoverNote.totalCount} luồng cmt{/if}
      </div>
    {/if}
  </div>
{/if}

{#if model}
  <CatalogFormatDialog
    bind:this={catalogDialog}
    spreadsheetId={info.liveSync?(info.spreadsheetId||''):localDocId}
    liveSync={!!info.liveSync}
    api={duplexApi}
    currentSheetId={sheetId}
    run={runCatalogFormat}
    onopensheet={selectSheet}
    onquickformat={opts=>fire(quickFormatCatalog(opts))}
  />
{/if}
{#if model}
  <DuplexPrintDialog
    bind:this={duplexDialog}
    spreadsheetId={info.liveSync?(info.spreadsheetId||''):localDocId}
    liveSync={!!info.liveSync}
    readOnly={!!info.readOnly}
    api={duplexApi}
    prepare={prepareDuplexPrint}
    onchanged={afterDuplexPrint}
  />
{/if}
{#if model}
  <BatchTabColorDialog
    bind:this={batchColorDialog}
    spreadsheetId={info.liveSync?(info.spreadsheetId||''):localDocId}
    {fileName}
    liveSync={!!info.liveSync}
    readOnly={!!info.readOnly}
    disabledReason={tabReason}
    loadTabList={loadBatchTabColorList}
    applyColors={applyBatchTabColors}
  />
{/if}

<ExcelDialogs
  bind:this={dialogs}
  {modal}
  {working}
  {info}
  {sheetOptions}
  {model}
  onfolio={jumpToFolio}
  {doneSheetCount}
  {sheetColorStats}
  bind:sheetStatusFilter
  bind:matchSheet
  bind:query
  bind:replacement
  bind:scope
  bind:matchCase
  bind:whole
  {findInfo}
  {menuSheet}
  {menuSheetPdf}
  hasPdfFolder={!!pdfFolderName}
  onfindpdf={name=>{closeLookup();onfindpdf(name);}}
  {tabForm}
  bind:tabValue
  {tabError}
  {tabReason}
  {askLabel}
  {askDetail}
  {askKind}
  bind:askValue
  oncloselookup={closeLookup}
  onlookupkey={lookupKey}
  onselectsheet={id=>{closeLookup();changeSheet(id);}}
  onselecttabform={selectTabForm}
  onsubmittab={()=>fire(submitTabForm())}
  oncleartabcolor={()=>fire(mutateSheet(moreFor,'color',''))}
  onbatchcolor={opts=>{closeLookup();openBatchTabColor(opts);}}
  ontogglesheetdone={()=>fire(mutateSheet(moreFor,'color',isSheetDone(menuSheet)?'':'#000000',{keepSelection:true,focus:false}))}
  onbacktab={()=>{tabForm='';tabError='';}}
  oninvalidate={invalidate}
  onsearch={mode=>fire(searchRun(mode))}
  onresolveask={resolveAsk}
/>

<style>
  .excel-pane{container-type:inline-size;height:100%;min-width:0;min-height:0;display:flex;flex-direction:column;overflow:hidden;color:var(--ui-text);background:var(--ui-ribbon);font: inherit}
  .pane-head,.formula,.tabline{display:flex;gap:5px;align-items:center;min-width:0;padding:4px 8px;border-bottom:1px solid var(--ui-border,#e1e5eb);background:var(--ui-ribbon,#f3f4f6);flex:none}
  .pane-head{padding:3px 12px;min-height:38px}
  .pane-head strong{font-weight:600;font-size:var(--fs);letter-spacing:.03em;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--ui-muted,#52667a)}
  button,input,textarea{font:inherit;color:inherit;box-sizing:border-box}
  button,.formula input{min-width:0;background:var(--ui-surface);border:1px solid var(--ui-border-strong);border-radius:4px;padding:3px 7px;height:27px}
  button{cursor:pointer;white-space:nowrap}
  button:hover:not(:disabled){background:var(--ui-hover);border-color:var(--ui-accent-line)}
  button:disabled{opacity:.5;cursor:default}
  .formula{gap:6px}
  .formula .name-box{font-family:var(--mono-font);display:grid;place-items:center;min-width:68px;height:26px;padding:0 6px;border:1px solid var(--ui-border,#e1e5eb);border-radius:5px;background:var(--ui-surface);font-size:var(--fs-mono);font-variant-numeric:tabular-nums;font-weight:600;color:var(--ui-text,#213444)}
  .formula-box{flex:1;min-width:0;display:flex;align-items:center;height:26px;background:var(--ui-surface);border:1px solid var(--ui-border,#e1e5eb);border-radius:5px;overflow:hidden}
  .formula-box:focus-within{border-color:var(--ui-accent,#107c41)}
  .formula-box .fx{flex:none;display:grid;place-items:center;height:100%;padding:0 8px;font-style:italic;font-weight:600;font-size:var(--fs-head);color:var(--ui-muted,#52667a);border-right:1px solid var(--ui-border);user-select:none}
  .formula .formula-box input{flex:1;height:100%;border:0;border-radius:0;background:transparent;padding:0 8px;outline:0}
  .body{position:relative;flex:1;min-height:0;background:var(--ui-canvas)}.port{position:absolute;inset:0;overflow:auto;overflow-anchor:none;outline:none;overscroll-behavior:contain}
  .space{font-size-adjust:none;color-scheme:light;color:#000;position:relative;user-select:none;touch-action:none;background:white}.data,.rowhead,.colhead,.corner,.knob,.space textarea{position:absolute;box-sizing:border-box}
  .data{position:absolute;box-sizing:border-box;display:flex;flex-direction:column;overflow:hidden;overflow-wrap:anywhere;border-right:1px solid #e2e3e3;border-bottom:1px solid #e2e3e3;padding:var(--cell-pad-y,3px) var(--cell-pad-x,3px);line-height:1.15}
  .data.has-note::after{content:"";position:absolute;top:0;right:0;width:0;height:0;border-top:8px solid #d97706;border-left:8px solid transparent;pointer-events:none}
  .data.has-resolved-note::after{content:"";position:absolute;top:0;right:0;width:0;height:0;border-top:8px solid #16a34a;border-left:8px solid transparent;pointer-events:none}
  .note-preview{position:fixed;z-index:45;max-width:280px;padding:7px 9px;border:1px solid var(--ui-border-strong);border-radius:7px;background:var(--ui-warm-soft);color:var(--ui-text);box-shadow:var(--ui-shadow);pointer-events:none;font: inherit}
  .note-preview-head{display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin-bottom:3px;font-size:var(--fs-small);color:var(--ui-warm)}
  .note-preview-status{padding:0 5px;border-radius:999px;background:var(--ui-warm-soft);color:var(--ui-warm);font-weight:600}
  .note-preview-status.resolved{background:var(--ui-success-soft);color:var(--ui-success)}
  .note-preview-red{padding:0 5px;border-radius:999px;background:var(--ui-danger-soft);color:var(--ui-danger);font-weight:600}
  .note-preview-meta,.note-preview-foot{font-size:var(--fs-small);color:var(--ui-warm);margin-bottom:2px}
  .note-preview-foot{margin-top:3px;margin-bottom:0}
  .note-preview p{margin:0;white-space:pre-wrap;overflow-wrap:anywhere}
  .hide-gridlines .data{border-color:transparent}
  /* Google Sheets web look: light gridlines, 3px side padding, grey headers, blue selection. */
  .space.gsheet .data{border-color:#e2e3e3;padding:var(--cell-pad-y,3px) var(--cell-pad-x,3px);line-height:1.15}
  .space.gsheet.hide-gridlines .data{border-color:transparent}
  .space.gsheet .rowhead,.space.gsheet .colhead,.space.gsheet .corner{background:#f8f9fa;color:#444746;border-color:#c4c7c5}
  .space.gsheet .rowhead.hilite,.space.gsheet .colhead.hilite{background:#d3e3fd;color:#041e49;font-weight:600}
  .space.gsheet .selection-outline{border-color:#1a73e8;background:#1a73e81a;box-shadow:none}
  .space.gsheet .knob{background:#1a73e8}
  .space.gsheet textarea{border-color:#1a73e8;padding:var(--cell-pad-y,3px) var(--cell-pad-x,3px);line-height:1.15}
  .cell-value{display:block;flex:none;min-width:0;white-space:inherit;overflow-wrap:inherit}
  .data.selected-row{background-image:linear-gradient(0deg,#3b82f618,#3b82f618)}.data.overlay-row{background-image:linear-gradient(0deg,#ff7a2614,#ff7a2614)}.data.extra{background-image:linear-gradient(0deg,#2173461c,#2173461c)}
  @keyframes overlay-glow-in{0%{box-shadow:0 0 0 2px #fb923c99,0 0 16px #f97316aa}100%{box-shadow:0 0 0 1px #fb923c66,0 0 10px #f9731666}}
  .overlay-cell-outline{position:absolute;z-index:1;box-sizing:border-box;pointer-events:none;border:2px solid #ea580c;background:#ff7a2614;box-shadow:0 0 0 1px #fb923c66,0 0 10px #f9731666;animation:overlay-glow-in .28s ease-out}
  .selection-outline{position:absolute;z-index:1;box-sizing:border-box;pointer-events:none;border:2px solid #107c41;background:#107c4110;box-shadow:none}
  .rowhead,.colhead,.corner{display:grid;place-items:center;border-right:1px solid #dde2e8;border-bottom:1px solid #dde2e8;background:#f7f8fa;color:#5f6b7a;font-size:var(--fs-small);font-family:var(--ui-font);z-index:2}
  .colhead.hilite{background:var(--ui-success-soft);color:var(--ui-success);font-weight:600;box-shadow:inset 0 -2px 0 #107c41}.rowhead.hilite{background:var(--ui-success-soft);color:var(--ui-success);font-weight:600;box-shadow:inset -2px 0 0 #107c41}.rowhead.overlay-row{background:#ffe5d0;color:#b83b0a;font-weight:bold;box-shadow:inset 3px 0 0 #ea580c}.corner{z-index:3;cursor:cell}.rowhead,.colhead{cursor:pointer;user-select:none}
  .colhead.draggable,.rowhead.draggable{cursor:grab}.space.moving-axis,.space.moving-axis *{cursor:grabbing!important}
  .colhead.dragging-source,.rowhead.dragging-source{opacity:.52;background:#d8e9df}
  .space.gsheet .colhead.dragging-source,.space.gsheet .rowhead.dragging-source{background:#c2d7fa}
  .head-label{pointer-events:none;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:100%;padding:0 2px}
  .axis-grip{position:absolute;z-index:3;cursor:grab;opacity:0;transition:opacity .12s ease;background-image:radial-gradient(currentColor 1px,transparent 1px);background-size:3px 3px}
  .col-grip{left:2px;top:5px;bottom:5px;width:6px}.row-grip{left:2px;top:4px;bottom:4px;width:6px}
  .colhead:hover .axis-grip,.rowhead:hover .axis-grip,.colhead.draggable .axis-grip,.rowhead.draggable .axis-grip{opacity:.55}
  .axis-grip:hover{opacity:1!important}
  .resize-handle{position:absolute;z-index:4;touch-action:none}.col-resize{right:0;top:0;bottom:0;width:9px;max-width:45%;cursor:col-resize}.row-resize{bottom:0;left:0;right:0;height:7px;max-height:45%;cursor:row-resize}
  .resize-handle::after{content:"";position:absolute;opacity:0;transition:opacity .1s ease;background:#107c41}
  .space.gsheet .resize-handle::after{background:#1a73e8}
  .col-resize::after{right:0;top:0;bottom:0;width:2px}.row-resize::after{bottom:0;left:0;right:0;height:2px}
  .resize-handle:hover{background:#107c4128}.space.gsheet .resize-handle:hover{background:#1a73e824}
  .resize-handle:hover::after{opacity:1}
  .resize-guide{position:absolute;z-index:7;pointer-events:none;width:2px;background:#107c41}.resize-guide.horizontal{height:2px}
  .space.gsheet .resize-guide{background:#1a73e8}
  .move-guide{position:absolute;z-index:8;pointer-events:none;width:3px;background:#107c41;box-shadow:0 0 0 1px #ffffffaa}.move-guide.horizontal{height:3px}
  .space.gsheet .move-guide{background:#1a73e8}
  .move-guide.noop{opacity:.38}
  .drag-badge{position:absolute;z-index:9;pointer-events:none;padding:2px 7px;border-radius:4px;background:#107c41;color:#fff;font-size:11px;font-weight:600;white-space:nowrap;box-shadow:0 2px 6px rgba(0,0,0,.18)}
  .space.gsheet .drag-badge{background:#1a73e8}
  .drag-badge.noop{background:#5f6b7a}
  .hidden-col-btn{position:absolute;z-index:6;width:20px;height:20px;min-width:0;padding:0;display:grid;place-items:center;border-radius:4px;border:1px solid #9aa9b8;background:#ffffff;color:#107c41;box-shadow:0 1px 3px rgba(0,0,0,.14);cursor:pointer}
  .space.gsheet .hidden-col-btn{color:#1a73e8}
  .hidden-col-btn:hover:not(:disabled){background:#e6f4ec;border-color:#107c41}
  .space.gsheet .hidden-col-btn:hover:not(:disabled){background:#e8f0fe;border-color:#1a73e8}
  .hidden-col-btn:disabled{opacity:.45;cursor:default}
  .knob{width:7px;height:7px;background:#107c41;border:1.5px solid #fff;z-index:1;cursor:crosshair}.data.filling{outline:1px dashed #107c41;outline-offset:-1px}
  .space textarea{padding:var(--cell-pad-y,3px) var(--cell-pad-x,3px);z-index:2;resize:none;min-width:50px;min-height:26px;line-height:1.15;border:2px solid #107c41;outline:none;user-select:text}
  .doc-start{position:absolute;inset:0;z-index:1}
  .tabline{border-top:1px solid var(--ui-border,#e1e5eb);border-bottom:0;padding:2px 6px;gap:4px;background:var(--ui-ribbon,#f3f4f6)}
  .tabline>button{background:transparent;border-color:transparent;height:24px;padding:0 6px}
  .tabline>button:hover:not(:disabled){background:var(--ui-hover,#e8ecf1);border-color:transparent}
  .tabline>.pdf-match-btn{flex:none;display:inline-flex;align-items:center;gap:4px;font-size:var(--fs-small);padding:0 7px;border:1px solid var(--ui-border,#e1e5eb);background:var(--ui-surface);color:var(--ui-muted,#52667a)}
  .tabline>.pdf-match-btn :global(.mini-pdf-icon){width:14px;height:14px;flex:none}
  .tabline>.pdf-match-btn.has-match{border-color:var(--ui-accent-line);background:var(--ui-accent-soft);color:var(--ui-accent-hover);font-weight:600}
  .tabline>.pdf-match-btn.is-open{border-color:var(--ui-border-strong);background:var(--ui-success-soft);color:var(--ui-success);font-weight:600}
  .tabline>.pdf-match-btn:hover:not(:disabled){border-color:var(--ui-accent-line);background:var(--ui-hover)}
  .counter{flex:none;font-size:var(--fs-small);color:var(--ui-muted,#52667a)}
</style>
