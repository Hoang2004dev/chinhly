<script>
  import { afterUpdate, onDestroy, tick } from 'svelte';
  import {assertOverlayEdit} from './text-overlay.js';
  import SheetTabs from './SheetTabs.svelte';
  import { editorMove, dragSize } from './interaction.js';
  import { DisplayHeights } from './display-heights.js';
  import { rangeTSV } from './clipboard-range.js';
  import { WorkbookClient } from './workbook-client.js';
  import { GoogleSheetClient } from './gsheet-client.js';
  import * as gsheetApi from './gsheet-api.js';
  import {
    LEFT, TOP, LIMIT, addr, letters, position, box, inside, selectedPoints, offsets, indexAt,
    mergeIndex, intersectMerges, expandMergedRange, visibleCells, fromTSV, fillPlan, sheetMatches
  } from './grid-model.js';

  export let enterDown = false;
  export let scrollStep = 80, onstate = () => {}, onoverlay = () => {};
  let book, model=null, info={sheets:[]}, fileName='', sheetId='', status='Chưa mở Excel';
  let dirty=false, canUndo=false, canRedo=false, pending=0, frozen=false, tools=true;
  let syncState={status:'synced',pending:0,error:'',lastSyncedAt:0};
  let cell={r:1,c:1}, anchor=cell, extras=[], region=box(cell,cell), selected={}, draft='', editMode='';
  let selectionMode='cells';
  let editingAt=null, input, bar, port, editorMenu, lookup, asker, askInput, lookupInput;
  let zoom=1, autoFit=true, width=0, height=0, sx=0, sy=0;
  let fontChoice='Times New Roman', fontSize='15';
  let views=new Map(), tail=Promise.resolve(), mergeTable=[], drag=null, fillEnd=0;
  let askLabel='', askValue='', askKind='', settle, modal='', query='', replacement='', scope='sheet';
  let matchCase=false,whole=false,hits=[],hitIndex=-1,findInfo='',matchSheet=0,working=false,queryVersion=0;
  let resizeDrag=null, resizeGuide=null, fixedRows=new Map(), gridFrame=0, dragPoint=null;
  let searchRegion,searchId, searchSheet, moreFor='';
  let tabForm='',tabValue='',tabError='',tabInput;
  const tabPalette=[['Đỏ','#FF0000'],['Cam','#FF9900'],['Vàng','#FFFF00'],['Xanh lá','#00B050'],['Xanh dương','#0070C0'],['Tím','#7030A0'],['Hồng','#FF66A6'],['Xám','#A6A6A6']];
  $: menuSheet=info.sheets.find(s=>s.id===moreFor);
  $: tabReason=info.liveSync?'Chế độ Google Sheet chỉ hỗ trợ sửa nội dung ô.':info.readOnly?'Workbook có chữ ký số và đang ở chế độ chỉ đọc.':info.structLocked?'Cấu trúc workbook đang được bảo vệ.':'';
  let rowError='';
  $: rowReason=info.liveSync?'Chế độ Google Sheet chỉ hỗ trợ sửa nội dung ô.':
    info.readOnly?'Workbook có chữ ký số và đang ở chế độ chỉ đọc.':
    model?.protected?'Sheet đang được bảo vệ.':
    selectionMode==='columns'||selectionMode==='sheet'||extras.length?'Chọn một ô hoặc các hàng liền nhau bằng số hàng ở mép trái để chèn hoặc xóa.':'';
  const cellOf=(r,c)=>model?.cells[addr(r,c)]||{};
  const empty={cells:[],rows:[],cols:[]};
  const clamp=(v,min,max)=>Math.max(min,Math.min(max,v));

  $: region=selectionMode==='sheet' ? {r1:1,c1:1,r2:nr,c2:nc}
    : selectionMode==='rows' ? {r1:Math.min(anchor.r,cell.r),c1:1,r2:Math.max(anchor.r,cell.r),c2:nc}
    : selectionMode==='columns' ? {r1:1,c1:Math.min(anchor.c,cell.c),r2:nr,c2:Math.max(anchor.c,cell.c)}
    : (cell.r===anchor.r&&cell.c===anchor.c ? box(anchor,cell) : expandMergedRange(box(anchor,cell),mergeTable,nr,nc));
  $: extraKeys=new Set(extras.map(p=>addr(p.r,p.c)));
  $: selected=model?.cells[addr(cell.r,cell.c)]||{};
  $: if(!editMode) draft=String(selected.raw??'');
  $: fontChoice=selected.style?.font||'Times New Roman';
  $: fontSize=String(selected.style?.size||15);
  $: nr=Math.min(100000,Math.max(1,model?.maxRow||1));
  $: nc=Math.min(512,Math.max(1,model?.maxCol||1));
  $: baseWidth=Array.from({length: Math.min(512,Math.max(1,model?.maxCol||1))},(_,i)=>model?.widths?.[i+1]??80).reduce((a,b)=>a+b,0);
  $: scale=autoFit ? clamp((width-LEFT-2)/Math.max(1,baseWidth),0.3,2) : zoom;
  $: xs=offsets(nc,model?.widths,80,scale);
  let heightLayout, heightModel, heightScale, ys=new Float64Array(2);
  $: configureHeights(model,nr,scale);
  $: mergeTable=mergeIndex(model?.merges);
  $: outline=selectionMode==='cells' && region.r1===region.r2 && region.c1===region.c2
    ? expandMergedRange(region,mergeTable,nr,nc) : region;
  $: view=model?visibleCells(xs,ys,mergeTable,sx,sy,width,height):empty;
  $: sheetOptions=sheetMatches(info.sheets,query);
  $: onstate({dirty:dirty||pending>0||!!editMode&&draft!==String(selected.raw??''),sheet:model?.name||'',cell:model?addr(cell.r,cell.c):'',status,canUndo,canRedo,editing:!!editMode,sheetIndex:info.sheets.findIndex(s=>s.id===sheetId),sheetCount:info.sheets.length,sheets:info.sheets,sheetId,frozen,canReorderSheets:!info.readOnly&&!info.structLocked&&!info.liveSync,liveSync:!!info.liveSync,syncState});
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
    ys=next;sy=dest;
    tick().then(()=>{
      // Apply after the scrollable surface has its new height. A later
      // navigation or batch of measurements takes precedence.
      if(port && ys===next && Math.abs(sy-dest)<1){
        port.scrollTop=dest;sy=port.scrollTop;
      }
    });
  }
  function configureHeights(sheet, rows, factor){
    if (heightModel === sheet && heightScale === factor && heightLayout.base.length === rows+1) return;
    const at=heightModel && heightModel.id===sheet?.id ? topAnchor(ys,sy) : null;
    heightModel=sheet; heightScale=factor;
    const fixed=new Set([...(fixedRows.get(sheet?.id)||[])].filter(([r,v])=>Math.abs((sheet?.heights?.[r]??-1)-v)<1).map(([r])=>r));
    heightLayout=new DisplayHeights(rows,sheet?.heights,factor,fixed);
    installHeights(heightLayout.base,at);
  }
  afterUpdate(()=>{
    if(!port || !model || !heightLayout) return;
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
    installHeights(heightLayout.offsets(),topAnchor(ys,sy));
  });

  function editRect(p,mt,xx,yy){
    const m=intersectMerges(mt,p.r,p.r,p.c,p.c)[0]||{r1:p.r,r2:p.r,c1:p.c,c2:p.c};
    return rect(m.r1,m.c1,m.r2,m.c2,xx,yy);
  }
  function rect(r,c,r2,c2,xx,yy){
    return 'left:'+(LEFT+xx[c-1])+'px;top:'+(TOP+yy[r-1])+'px;width:'+(xx[Math.min(xx.length-1,c2)]-xx[c-1])+'px;height:'+(yy[Math.min(yy.length-1,r2)]-yy[r-1])+'px;';
  }
  function styles(s={},factor=1){
    const hex=x=>/^#[0-9a-f]{6}$/i.test(x||'')?x:'';
    const family=String(s.font||'Calibri').replace(/[^\p{L}\p{N} _-]/gu,'').slice(0,100);
    const align=['left','center','right'].includes(s.align)?s.align:'left';
    return 'font-family:"'+family+'",Arial,sans-serif;font-size:'+clamp((s.size||11)*4/3*factor,4,200)+'px;'+
      (s.bold?'font-weight:700;':'')+(s.italic?'font-style:italic;':'')+(s.underline?'text-decoration:underline;':'')+
      'color:'+(hex(s.color)||'#222e3c')+';background-color:'+(hex(s.fill)||'white')+';text-align:'+align+';'+
      'justify-content:'+({top:'flex-start',center:'center',bottom:'flex-end'}[s.valign]||'center')+';white-space:'+(s.wrap?'pre-wrap':'pre')+';';
  }
  function brief(err){status=err?.message||String(err);findInfo=status;}
  function fire(task){Promise.resolve(task).catch(brief);}
  function serial(fn){const op=tail.then(fn);tail=op.catch(brief);return op;}
  function state(s){if(!s)return;dirty=!!s.dirty;canUndo=!!s.canUndo;canRedo=!!s.canRedo;}
  function ready(){if(!model||frozen) return false;if(info.readOnly||model.protected){status='Workbook hoặc sheet đang ở chế độ chỉ đọc.';return false;}return true;}
  function syncDraft(){if(!editMode)return Promise.resolve();return commitEdit();}
  function remember(){if(model)views.set(sheetId,{cell,anchor,extras,selectionMode,zoom,autoFit,sx:port?.scrollLeft||0,top:topAnchor(ys,port?.scrollTop||0)});}
  async function setSheet(id,loaded,restore=true){
    book?.setActiveSheet?.(id);
    const next=loaded||await book.sheet(id);
    model=next;sheetId=id;editMode='';editingAt=null;
    if(next.color)info={...info,sheets:info.sheets.map(s=>s.id===id?{...s,color:next.color}:s)};
    const v=(restore&&views.get(id))||{};
    const inBounds=p=>({r:clamp(p.r,1,next.maxRow),c:clamp(p.c,1,next.maxCol)});
    cell=inBounds(v.cell||{r:1,c:1});anchor=inBounds(v.anchor||cell);extras=(v.extras||[]).filter(p=>p.r<=next.maxRow&&p.c<=next.maxCol);
    selectionMode=v.selectionMode||'cells';zoom=v.zoom||1;autoFit=v.autoFit??true;
    await tick();if(port){port.scrollLeft=v.sx||0;port.scrollTop=anchorOffset(ys,v.top);sy=port.scrollTop;}status=next.name;
  }
  export async function load(bytes,name) {
    await tail;
    const candidate=new WorkbookClient();
    frozen=true;
    try{
      const data=await candidate.open(bytes);
      const id=data.active||data.sheets[0]?.id;
      if(!id)throw Error('Workbook không có sheet hiển thị.');
      const first=await candidate.sheet(id);
      const old=book;book=candidate;info=data;views=new Map();fixedRows=new Map();fileName=name;syncState={status:'synced',pending:0,error:'',lastSyncedAt:0};state({});
      await setSheet(id,first,false);old?.close();hits=[];return true;
    }catch(e){if(book!==candidate)candidate.close();throw e;}finally{frozen=false;}
  }
  export async function loadGoogleSheet(url,{onSyncState}={}) {
    await tail;
    const candidate=new GoogleSheetClient(gsheetApi,{
      pollMs:4000,
      onSyncState:s=>{syncState=s;onSyncState?.(s);},
      getEditingCell:()=>editMode&&editingAt?{sheetId,address:addr(editingAt.r,editingAt.c)}:null,
      onRemoteUpdate:(id,patch)=>{
        if(id!==sheetId||!model||!patch)return;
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
      const old=book;book=candidate;info=data;views=new Map();fixedRows=new Map();fileName=data.name||'Google Sheet';syncState=candidate.getSyncState();state({});
      await setSheet(id,first,false);old?.close();hits=[];
      if(first.truncated)status='Đã mở '+fileName+' (giới hạn hiển thị 100.000 hàng × 512 cột).';
      return {spreadsheetId:data.spreadsheetId,name:fileName,url,liveSync:true};
    }catch(e){if(book!==candidate)candidate.close();throw e;}finally{frozen=false;}
  }
  export async function retryGoogleSync(){
    if(!book?.liveSync)return false;
    await syncDraft();
    return book.retryFailed();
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
  export function focusGrid(){port?.focus({preventScroll:true});}
  export function setEditTools(value){fire(syncDraft());tools=!!value;}
  export function scrollByPx(d){if(port)port.scrollTop+=d;}
  export function fitWidth(){autoFit=true;}
  export function zoomBy(f){if(Number.isFinite(f)&&f>0){zoom=clamp(scale*f,.25,4);autoFit=false;}}
  export function resetView(){autoFit=true;if(port){port.scrollTop=0;port.scrollLeft=0;}}
  onDestroy(()=>{book?.close();settle?.(null);cancelAnimationFrame(gridFrame);});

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
  function format(patch){if(!ready())return;if(info.liveSync){status='Chế độ Google Sheet chỉ hỗ trợ sửa nội dung ô.';return;}fire((async()=>{await syncDraft();await queueEdit(sheetId,points().map(p=>({...p,format:patch})));})());}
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
    if(info.liveSync){status='Chế độ Google Sheet chỉ hỗ trợ sửa nội dung ô.';return;}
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
  async function applyResize(d){
    if(!d||d.value===undefined||!ready()||d.id!==sheetId)return;
    const vals=Object.fromEntries(d.indices.map(n=>[n,d.value]));
    await syncDraft();await serial(async()=>{
      state(await book.layout(d.id,{[d.kind]:vals}));
      if(d.kind==='rows'){const rows=fixedRows.get(d.id)||new Map();d.indices.forEach(n=>rows.set(n,d.value));fixedRows.set(d.id,rows);}
      else {zoom=scale;autoFit=false;}
      model=await book.sheet(d.id);
    });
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
    askLabel=label;askKind=kind;askValue=String(value);asker.showModal();
    tick().then(()=>{askInput?.focus();askInput?.select?.();});
    return new Promise(resolve=>settle=resolve);
  }
  function resolveAsk(ok){const f=settle;settle=null;asker.close();f?.(ok?askValue:null);}
  export async function findSheet(){if(!book||frozen)return;await syncDraft();modal='sheets';query='';matchSheet=0;lookup.showModal();await tick();lookupInput?.focus();}
  export async function find(replace=false){if(!book||frozen)return;await syncDraft();searchRegion={...region};searchId=sheetId;
    modal=replace?'replace':'find';query='';replacement='';hits=[];hitIndex=-1;findInfo='';lookup.showModal();await tick();lookupInput?.focus();}
  function closeLookup(){queryVersion++;lookup.close();modal='';focusGrid();}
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
        re.lastIndex=0;if(re.test(String(v.raw)))matches.push({...p,id:s.id,raw:String(v.raw)});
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
    if(!lookup.open)lookup.showModal();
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
    tick().then(()=>{tabInput?.focus();tabInput?.select?.();});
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
    try{
      await syncDraft();
      await serial(async()=>{
        remember();state(await book.sheetAction(id,action,value));info=await book.info();
        const active=keepSelection?sheetId:action==='clone'?info.active:action==='delete'?
          (sheetId!==id?sheetId:info.sheets[Math.min(previous,info.sheets.length-1)].id):id;
        await setSheet(active);hits=[];queryVersion++;
      });
      status={rename:'Đã đổi tên sheet thành '+model.name,clone:'Đã tạo bản sao '+model.name,
        delete:'Đã xóa sheet '+oldName,color:'Đã cập nhật màu tab '+oldName,
        move:'Đã chuyển '+oldName+' đến vị trí '+(Number(value)+1)}[action]+'.';
      if(lookup.open)closeLookup();else if(focus)focusGrid();
      return true;
    }catch(e){
      tabError=e?.message||String(e);status=tabError;
      if(!lookup.open){moreFor=id;tabForm='';modal='tab';lookup.showModal();}
      return false;
    }finally{working=false;pending--;frozen=false;}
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
    if(Object.keys(sizes).length)await serial(async()=>{state(await book.layout(sheetId,{rows:sizes}));model=await book.sheet(sheetId);});
  }
  async function resizeDim(kind){
    if(!ready())return;const n=Number(await ask(kind==='rows'?'Chiều cao hàng (px)':'Chiều rộng cột (px)','text',kind==='rows'?model.heights?.[cell.r]??24:model.widths?.[cell.c]??80));
    if(!Number.isFinite(n)||n<=0)return;
    const vals={};for(const p of points())vals[kind==='rows'?p.r:p.c]=n;
    await serial(async()=>{state(await book.layout(sheetId,{[kind]:vals}));model=await book.sheet(sheetId);});
  }
  async function showRowMenu(){
    if(!model||frozen)return;
    await syncDraft();rowError='';modal='rows';lookup.showModal();
  }
  function rowContext(e){
    const target=e.target.closest('.rowhead,.data');
    if(!target||frozen||!model)return;
    e.preventDefault();
    const r=Number(target.dataset.row||target.getAttribute('aria-rowindex'));
    const c=Number(target.getAttribute('aria-colindex'));
    if(!((selectionMode==='rows'&&r>=region.r1&&r<=region.r2)||
      (selectionMode==='cells'&&!extras.length&&c&&inside(region,r,c))))selectRow(r);
    fire(showRowMenu());
  }
  async function changeRows(action){
    if(rowReason||working||!ready())return;
    const id=sheetId, q={...region}, count=q.r2-q.r1+1;
    const start=action==='below'?q.r2+1:q.r1;
    const before=action==='below'?q.r2:q.r1;
    working=true;pending++;frozen=true;rowError='';
    status=action==='delete'?'Đang xóa hàng…':'Đang chèn hàng…';
    try {
      await serial(async()=>{
        const result=await book.rows(id,{action:action==='delete'?'delete':'insert',start,count,templateRow:before});
        state(result);hits=[];queryVersion++;
        if(id===sheetId){
          model=await book.sheet(id);
          selectRow(Math.min(start,model.maxRow));
          if(action!=='delete')selectRow(Math.min(start+count-1,model.maxRow),true);
          await tick();reveal({r:Math.min(start,model.maxRow),c:1});
          status=(action==='delete'?'Đã xóa ':'Đã chèn ')+count+' hàng. Ctrl+Z / ⌘Z để hoàn tác.';
        }
      });
      closeLookup();
    } catch(error) {
      rowError=error?.message||String(error);status=rowError;
    } finally {pending--;frozen=false;working=false;}
  }
  function lookupKey(e){
    if(e.key==='Escape' && !working){e.preventDefault();closeLookup();return;}
    if(modal==='sheets'){
      if(e.key==='ArrowDown'||e.key==='ArrowUp'){e.preventDefault();matchSheet=clamp(matchSheet+(e.key==='ArrowDown'?1:-1),0,Math.max(0,sheetOptions.length-1));}
      if(e.key==='Enter'){e.preventDefault();const s=sheetOptions[matchSheet];if(s){closeLookup();changeSheet(s.id);}}
    }else if(e.key==='Enter'&&e.target===lookupInput){e.preventDefault();fire(searchRun(e.shiftKey?'prev':'next'));}
  }
</script>

<section class="excel-pane" aria-label="Đối chiếu bảng Excel">
  <header class="pane-head">
    <strong title={fileName}>{fileName||'EXCEL'}</strong>
    <div class="group zoom">
      <button title="Thu nhỏ Excel" on:click={()=>zoomBy(1/1.15)}>−</button>
      <button title="Vừa chiều rộng bảng" aria-pressed={autoFit} on:click={fitWidth}>{autoFit?'Vừa rộng':Math.round(scale*100)+'%'}</button>
      <button title="Phóng to Excel" on:click={()=>zoomBy(1.15)}>+</button>
    </div>
    <button disabled={!model||frozen} on:click={()=>fire(findSheet())}>Tìm sheet…</button>
  </header>
  {#if tools}
    <div class="formatbar" aria-label="Định dạng Excel">
      <input class="fontname" aria-label="Phông chữ" list="dc-fonts" bind:value={fontChoice} on:change={()=>fontChoice&&format({font:fontChoice})} disabled={!model||frozen||info.liveSync}>
      <datalist id="dc-fonts"><option>Times New Roman</option><option>Arial</option><option>Calibri</option><option>Cambria</option><option>Aptos</option></datalist>
      <input class="size" aria-label="Cỡ chữ" type="number" min="4" max="96" bind:value={fontSize} on:change={()=>Number(fontSize)>0&&format({size:Number(fontSize)})} disabled={!model||frozen||info.liveSync}>
      <div class="group">
        {#each [['B','bold','Đậm'],['I','italic','Nghiêng'],['U','underline','Gạch chân']] as item}
          <button title={info.liveSync?'Không hỗ trợ trên Google Sheet':item[2]} class:pressed={selected.style?.[item[1]]} on:click={()=>format({[item[1]]:!selected.style?.[item[1]]})} disabled={!model||frozen||info.liveSync}><span class={item[1]}>{item[0]}</span></button>
        {/each}
      </div>
      <div class="group aligns">
        {#each [['Tr','left','Căn trái'],['Gi','center','Căn giữa'],['Ph','right','Căn phải']] as item}
          <button title={info.liveSync?'Không hỗ trợ trên Google Sheet':item[2]} class:pressed={selected.style?.align===item[1]} on:click={()=>format({align:item[1]})} disabled={!model||frozen||info.liveSync}>{item[0]}</button>
        {/each}
      </div>
      <button aria-label="Thao tác hàng" title={info.liveSync?'Không hỗ trợ trên Google Sheet':'Chèn hoặc xóa hàng đã chọn'} disabled={!model||frozen||info.liveSync} on:click={()=>fire(showRowMenu())}>Hàng ▾</button>
      <button aria-label="Thêm công cụ Excel" on:click={()=>{modal='tools';lookup.showModal();}} disabled={!model||frozen||info.liveSync}>⋯</button>
    </div>
    <div class="formula">
      <output>{model?addr(cell.r,cell.c):'—'}</output>
      <input aria-label="Nội dung ô đang chọn" bind:this={bar} value={draft}
        disabled={!model||frozen||model.protected||info.readOnly}
        on:focus={()=>startEdit(undefined,'bar')} on:input={e=>draft=e.currentTarget.value}
        on:keydown={editorKey} on:blur={()=>{if(editMode==='bar')fire(commitEdit());}}>
    </div>
  {/if}
  <div class="body">
    {#if !model}
      <div class="empty"><span class="sheet-icon" aria-hidden="true">▦</span><b>Mở bảng Excel để đối chiếu</b><span>Chọn “Mở Excel…” trên thanh công cụ.</span><small>.xlsx · .xlsm</small></div>
    {/if}
    <!-- svelte-ignore a11y_no_noninteractive_tabindex -->
    <div class="port" role="grid" aria-label="Bảng ô Excel" aria-rowcount={nr} aria-colcount={nc}
      aria-activedescendant={model?'dc-'+addr(cell.r,cell.c):undefined} tabindex={model?0:-1} bind:this={port}
      bind:clientWidth={width} bind:clientHeight={height}
      on:scroll={()=>{sx=port.scrollLeft;sy=port.scrollTop;}}
      on:wheel|nonpassive={wheel} on:keydown={gridKey}
      on:copy={e=>copy(e)} on:cut={e=>copy(e,true)} on:paste={paste}
      on:contextmenu={rowContext} on:pointerdown={down} on:pointermove={dragging} on:pointerup={up}
      on:lostpointercapture={clearDrag} on:pointercancel={clearDrag}
      on:dblclick={e=>{if(e.target===port||e.target.closest('.data')){select(hit(e));startEdit();}}}>
      {#if model}
        <div class="space" style={'width:'+(LEFT+xs[nc])+'px;height:'+(TOP+ys[nr])+'px;'}>
          {#each view.cells as p (p.r+':'+p.c)}
            {@const value=model.cells[addr(p.r,p.c)]}
            {@const active=cell.r===p.r&&cell.c===p.c}
            {@const extra=extraKeys.has(addr(p.r,p.c))}
            {@const chosen=inside(region,p.r,p.c)||extra}
            <div role="gridcell" id={'dc-'+addr(p.r,p.c)} aria-rowindex={p.r} aria-colindex={p.c}
              aria-selected={chosen} data-endrow={p.r2} class="data" class:active class:extra class:selected-row={selectionMode==='cells'&&region.r1===region.r2&&region.c1===region.c2&&p.r===cell.r}
              class:filling={drag==='fill'&&p.r>region.r2&&p.r<=fillEnd&&p.c>=region.c1&&p.c<=region.c2}
              style={rect(p.r,p.c,p.r2,p.c2,xs,ys)+styles(value?.style,scale)}><span class="cell-value">{value?.text??''}</span></div>
          {/each}
          <div aria-hidden="true" class="selection-outline" style={rect(outline.r1,outline.c1,outline.r2,outline.c2,xs,ys)}></div>
          {#if !editMode && selectionMode==='cells' && !info.readOnly && !model.protected}
            <span class="knob" title="Kéo xuống để điền" style={'left:'+(LEFT+xs[outline.c2]-5)+'px;top:'+(TOP+ys[outline.r2]-5)+'px;'}></span>
          {/if}
          {#each view.cols as c (c)}
            <div class="colhead" role="columnheader" data-col={c} title={'Chọn cột '+letters(c)} aria-selected={selectionMode==='columns'&&region.c1<=c&&c<=region.c2} class:hilite={region.c1<=c&&c<=region.c2} style={'left:'+(LEFT+xs[c-1])+'px;top:'+sy+'px;width:'+(xs[c]-xs[c-1])+'px;height:'+TOP+'px;'}>{letters(c)}<span class="resize-handle col-resize" data-kind="cols" data-index={c} title="Kéo để chỉnh chiều rộng cột"></span></div>
          {/each}
          {#each view.rows as r (r)}
            <div class="rowhead" role="rowheader" data-row={r} title={'Chọn hàng '+r+' · Chuột phải để chèn hoặc xóa'} class:hilite={region.r1<=r&&r<=region.r2} style={'left:'+sx+'px;top:'+(TOP+ys[r-1])+'px;width:'+LEFT+'px;height:'+(ys[r]-ys[r-1])+'px;'}>{r}<span class="resize-handle row-resize" data-kind="rows" data-index={r} title="Kéo để chỉnh chiều cao hàng"></span></div>
          {/each}
          <div class="corner" title="Chọn toàn bộ sheet" style={'left:'+sx+'px;top:'+sy+'px;width:'+LEFT+'px;height:'+TOP+'px;'}></div>
          {#if resizeGuide}<div class="resize-guide" class:horizontal={resizeGuide.kind==='rows'} style={resizeGuide.kind==='rows'?'top:'+resizeGuide.edge+'px;left:'+sx+'px;width:'+width+'px':'left:'+resizeGuide.edge+'px;top:'+sy+'px;height:'+height+'px'}></div>{/if}
          {#if editMode==='cell'}
            <textarea aria-label={'Sửa ô '+addr(cell.r,cell.c)} bind:this={input} bind:value={draft}
              disabled={frozen} style={editBox+styles(selected.style,scale)} on:keydown={editorKey}
              on:blur={()=>{if(editMode==='cell')fire(commitEdit());}}></textarea>
          {/if}
        </div>
      {/if}
    </div>
  </div>
  <div class="tabline">
    <button title="Tìm sheet" class="counter" on:click={()=>fire(findSheet())} disabled={!info.sheets.length}>{info.sheets.length} sheet</button>
    <button title="Sheet trước" aria-label="Sheet trước" disabled={frozen||activeIndex<=0} on:click={()=>fire(stepSheet(-1))}>‹</button>
    <SheetTabs sheets={info.sheets} activeId={sheetId} disabled={frozen} reorderable={!tabReason} onselect={id=>changeSheet(id,false)} onmenu={id=>fire(openTabMenu(id))} onmove={moveSheet}/>
    <button title="Sheet sau" aria-label="Sheet sau" disabled={frozen||activeIndex<0||activeIndex>=info.sheets.length-1} on:click={()=>fire(stepSheet(1))}>›</button>
    <button class="tab-tools" title="Thao tác sheet hiện tại" aria-haspopup="dialog" disabled={!model||frozen} on:click={()=>fire(openTabMenu())}>Sheet ▾</button>
  </div>
</section>

<dialog bind:this={lookup} class:find-dialog={modal==='find'||modal==='replace'} on:cancel={e=>{e.preventDefault();if(!working)closeLookup();}} on:keydown={lookupKey} aria-label="Công cụ Excel">
  {#if modal==='sheets'}
    <h3>Tìm và đến sheet</h3>
    <input class="search" placeholder="Nhập tên sheet…" aria-label="Tìm tên sheet" bind:this={lookupInput} bind:value={query} on:input={()=>matchSheet=0}>
    <div class="sheetlist">
      {#each sheetOptions as s,i (s.id)}
        <button class:picked={matchSheet===i} on:click={()=>{closeLookup();changeSheet(s.id);}}>{s.name}</button>
      {:else}<p>Không tìm thấy sheet.</p>{/each}
    </div>
  {:else if modal==='rows'}
    <h3>{rowReason?'Thao tác hàng':region.r1===region.r2?'Hàng '+region.r1:'Các hàng '+region.r1+'–'+region.r2}</h3>
    <div class="menu-items">
      <button disabled={!!rowReason||working} on:click={()=>fire(changeRows('above'))}>Chèn hàng phía trên</button>
      <button disabled={!!rowReason||working} on:click={()=>fire(changeRows('below'))}>Chèn hàng phía dưới</button>
      <button disabled={!!rowReason||working} on:click={()=>fire(changeRows('delete'))}>Xóa hàng đã chọn</button>
    </div>
    {#if rowError}<p class="row-error" role="alert">{rowError}</p>
    {:else if rowReason||working}<p role="status">{rowReason||status}</p>{/if}
  {:else if modal==='tab'&&menuSheet}
    <h3>Sheet {menuSheet.name}</h3>
    {#if !tabForm}
      <div class="menu-items">
        {#each [['rename','Đổi tên…'],['clone','Nhân bản…'],['move','Di chuyển…'],['color','Đổi màu tab…'],['delete','Xóa sheet…']] as act}
          <button disabled={working||!!tabReason} on:click={()=>selectTabForm(act[0])}>{act[1]}</button>
        {/each}
      </div>
    {:else}
      <form class="tab-form" on:submit|preventDefault={()=>fire(submitTabForm())}>
        {#if tabForm==='rename'||tabForm==='clone'}
          <label>{tabForm==='rename'?'Tên sheet mới':'Tên bản sao'}
            <input bind:this={tabInput} bind:value={tabValue} class="search" maxlength="31" required disabled={working}/></label>
        {:else if tabForm==='move'}
          <label>Vị trí mới (1–{info.sheets.length})
            <input bind:this={tabInput} bind:value={tabValue} class="search" type="number" min="1" max={info.sheets.length} step="1" required disabled={working}/></label>
        {:else if tabForm==='color'}
          <div class="palette" aria-label="Màu tab sheet">
            {#each tabPalette as [name,hex]}
              <button type="button" title={name} aria-label={name} style={'--swatch:'+hex} aria-pressed={String(tabValue).toUpperCase()===hex}
                disabled={working} on:click={()=>tabValue=hex}></button>
            {/each}
          </div>
          <label class="toolrow">Màu tùy chọn <input type="color" value={tabValue||'#00b050'} on:input={e=>tabValue=e.currentTarget.value} disabled={working}/></label>
          <button type="button" disabled={working} on:click={()=>fire(mutateSheet(moreFor,'color',''))}>Bỏ màu tab</button>
        {:else}
          <p>Xóa sheet <strong>{menuSheet.name}</strong> khỏi workbook?</p>
        {/if}
        <div class="tab-actions">
          <button type="button" disabled={working} on:click={()=>{tabForm='';tabError='';}}>Quay lại</button>
          <button type="submit" disabled={working||!!tabReason}>{tabForm==='delete'?'Xóa sheet':'Áp dụng'}</button>
        </div>
      </form>
    {/if}
    {#if tabError||tabReason}<p class="row-error" role="alert">{tabError||tabReason}</p>
    {:else if working}<p role="status">Đang cập nhật sheet…</p>{/if}
  {:else if modal==='tools'}
    <h3>Công cụ Excel</h3>
    <div class="menu-items">
      <div class="toolrow">Căn ngang {#each [['Trái','left'],['Giữa','center'],['Phải','right']] as a}<button on:click={()=>format({align:a[1]})}>{a[0]}</button>{/each}</div>
      <div class="toolrow">Căn dọc {#each [['Trên','top'],['Giữa','center'],['Dưới','bottom']] as a}<button on:click={()=>format({valign:a[1]})}>{a[0]}</button>{/each}</div>
      <div class="toolrow"><label>Màu chữ <input type="color" value={selected.style?.color||'#000000'} on:change={e=>format({color:e.currentTarget.value})}></label>
        <label>Màu nền <input type="color" value={selected.style?.fill||'#ffffff'} on:change={e=>format({fill:e.currentTarget.value})}></label></div>
      <button on:click={()=>format({wrap:!selected.style?.wrap})}>Bật / tắt tự xuống dòng</button>
      <button on:click={()=>{closeLookup();fire(resizeDim('cols'));}}>Chiều rộng cột…</button>
      <button on:click={()=>{closeLookup();fire(resizeDim('rows'));}}>Chiều cao hàng…</button>
      <button on:click={()=>{closeLookup();fire(fitRowHeights());}}>Khớp chiều cao các hàng đã chọn</button>
      <button on:click={()=>{closeLookup();fire(fillDown());}}>Sao chép ô trên / điền xuống</button>
      <button on:click={()=>{closeLookup();fire(undo());}} disabled={!canUndo}>Hoàn tác</button>
      <button on:click={()=>{closeLookup();fire(redo());}} disabled={!canRedo}>Làm lại</button>
    </div>
  {:else if modal==='find'||modal==='replace'}
    <div class="find-heading">
      <h3>{modal==='replace'?'Tìm và thay thế':'Tìm trong bảng Excel'}</h3>
      <p>Tìm văn bản và giá trị trong bảng tính.</p>
    </div>
    <form class="find-form" on:submit|preventDefault={()=>fire(searchRun('next'))}>
      <label class="find-field"><span>Tìm nội dung</span><input class="find-input" placeholder="Nhập nội dung cần tìm…" bind:this={lookupInput} bind:value={query} on:input={invalidate}></label>
      {#if modal==='replace'}<label class="find-field"><span>Thay bằng</span><input class="find-input" placeholder="Để trống nếu muốn xóa nội dung tìm được" bind:value={replacement}></label>{/if}
      <label class="find-field"><span>Phạm vi tìm kiếm</span><select bind:value={scope} on:change={invalidate}><option value="sheet">Sheet hiện tại</option><option value="selection">Vùng đã chọn</option><option value="all">Toàn bộ Excel</option></select></label>
      <div class="find-options">
        <label><input type="checkbox" bind:checked={matchCase} on:change={invalidate}> Phân biệt hoa/thường</label>
        <label><input type="checkbox" bind:checked={whole} on:change={invalidate}> Khớp toàn bộ ô</label>
      </div>
      <div class="find-actions"><button type="button" disabled={working||!query} on:click={()=>fire(searchRun('prev'))}>← Trước</button>
        <button class="find-primary" type="submit" disabled={working||!query}>Tìm tiếp →</button>
        {#if modal==='replace'}<button type="button" disabled={working||!query||info.readOnly} on:click={()=>fire(searchRun('one'))}>Thay ô này</button>
          <button type="button" disabled={working||!query||info.readOnly} on:click={()=>fire(searchRun('all'))}>Thay tất cả…</button>{/if}
      </div>
    </form>
    <p class="find-status" role="status" aria-live="polite">{working?'Đang xử lý…':findInfo||'Bỏ qua ô công thức. Nhấn Enter để tìm tiếp.'}</p>
  {/if}
  <footer><button disabled={working} on:click={closeLookup}>Đóng</button></footer>
</dialog>
<dialog bind:this={asker} on:cancel={e=>{e.preventDefault();resolveAsk(false);}} aria-label="Xác nhận thao tác Excel">
  <h3>{askLabel}</h3>
  <form on:submit|preventDefault={()=>resolveAsk(true)}>
    {#if askKind==='text'}<input class="search" aria-label={askLabel} bind:this={askInput} bind:value={askValue}>{/if}
    <footer><button type="button" on:click={()=>resolveAsk(false)}>Hủy</button><button type="submit">Đồng ý</button></footer>
  </form>
</dialog>
<style>
  .row-error{color:#91291a;max-width:42ch;white-space:normal}
  .excel-pane{container-type:inline-size;height:100%;min-width:0;min-height:0;display:flex;flex-direction:column;overflow:hidden;color:#203246;background:#fbfcfd;font:13px system-ui,sans-serif}
  .pane-head,.formatbar,.formula,.tabline{display:flex;gap:5px;align-items:center;min-width:0;padding:5px 7px;border-bottom:1px solid #dce3ea;background:#f8fafc;flex:none}
  .pane-head strong{font:700 12px system-ui,sans-serif;letter-spacing:.03em;max-width:26%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#365276}
  button,input,select,textarea{font:inherit;color:inherit;box-sizing:border-box}
  button,select,.formatbar input,.formula input,.search{min-width:0;background:white;border:1px solid #cbd5de;border-radius:4px;padding:3px 7px;height:27px}
  button{cursor:pointer;white-space:nowrap}
  button:hover:not(:disabled),button.pressed,.picked{background:#e6f0f7;border-color:#8aa8bf}
  button:disabled{opacity:.5;cursor:default}
  .group{display:flex;gap:1px}
  .formatbar{gap:3px;padding-block:4px;flex-wrap:wrap}.fontname{width:135px}.size{width:53px}
  .bold{font-weight:bold}.italic{font-style:italic}.underline{text-decoration:underline}.formatbar .group button{min-width:24px}
  .formula output{width:55px;text-align:center;font-variant-numeric:tabular-nums;font-weight:600;color:#31557b}.formula input{flex:1}
  .body{position:relative;flex:1;min-height:0;background:#eef2f5}.port{position:absolute;inset:0;overflow:auto;overflow-anchor:none;outline:none;overscroll-behavior:contain}
  .space{position:relative;user-select:none;touch-action:none}.data,.rowhead,.colhead,.corner,.knob,.space textarea{position:absolute;box-sizing:border-box}
  .data{display:flex;flex-direction:column;overflow:hidden;overflow-wrap:anywhere;border-right:1px solid #d4dbe3;border-bottom:1px solid #d4dbe3;padding:2px 4px;line-height:1.22}
  .cell-value{display:block;flex:none;min-width:0;white-space:pre-wrap;overflow-wrap:anywhere}
  .data.selected-row{box-shadow:inset 0 0 0 100vmax #579cea10}.data.extra{box-shadow:inset 0 0 0 100vmax #2173461c}
  .selection-outline{position:absolute;z-index:1;box-sizing:border-box;pointer-events:none;border:2px solid #216b47;background:#2173461c}
  .rowhead,.colhead,.corner{display:grid;place-items:center;border-right:1px solid #c4cfd9;border-bottom:1px solid #c4cfd9;background:#eff3f7;color:#627288;font:11px system-ui;z-index:2}
  .rowhead.hilite,.colhead.hilite{background:#d4e8df;color:#20533d;font-weight:bold}.corner{z-index:3;cursor:cell}.rowhead,.colhead{cursor:pointer;user-select:none}
  .resize-handle{position:absolute;z-index:4;touch-action:none}.col-resize{right:0;top:0;bottom:0;width:7px;cursor:col-resize}.row-resize{bottom:0;left:0;right:0;height:7px;cursor:row-resize}.resize-handle:hover{background:#24764c55}.resize-guide{position:absolute;z-index:5;pointer-events:none;width:2px;background:#217346}.resize-guide.horizontal{height:2px}
  .knob{width:8px;height:8px;background:#267455;border:1px solid #fff;z-index:1;cursor:crosshair}.data.filling{outline:1px dashed #278460;outline-offset:-1px}
  .space textarea{padding:1px 4px;z-index:2;resize:none;min-width:50px;min-height:26px;line-height:1.22;border:2px solid #267455;outline:none;user-select:text}
  .empty{position:absolute;inset:0;display:flex;justify-content:center;align-items:center;flex-direction:column;gap:7px;color:#60748b;font-size:13px}.empty b{color:#35495e;font-size:16px}.sheet-icon{font-size:38px;color:#558877}.empty small{letter-spacing:.08em}
  .tabline{border-top:1px solid #d6dfe6;border-bottom:0;padding:3px 5px;gap:4px}
  .counter{flex:none;font-size:11px}
  .tab-tools{flex:none;font-size:11px}.tab-form{display:block}.tab-actions,.palette{display:flex;gap:6px;flex-wrap:wrap}
  .tab-actions{justify-content:flex-end;margin-top:12px}
  .palette button,.palette button:hover:not(:disabled){background:var(--swatch);height:29px;width:29px;border:1px solid #253a4f50}
  .palette button[aria-pressed="true"]{outline:2px solid #244768;outline-offset:1px}
  dialog{width:min(430px,90vw);box-sizing:border-box;padding:18px;border:1px solid #bbcbd8;border-radius:9px;color:#23364a;background:white;box-shadow:0 12px 55px #23364a33;font:13px system-ui,sans-serif}
  dialog::backdrop{background:#1c283e33}dialog h3{margin:0 0 13px;font-size:16px}.search{width:100%;margin:4px 0 10px}
  .sheetlist{display:flex;flex-direction:column;max-height:45vh;overflow:auto}.sheetlist button{text-align:left;border:0}.toolrow{display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin:6px 0}
  .menu-items{display:grid;gap:4px}.menu-items>button{text-align:left}footer{display:flex;justify-content:flex-end;gap:6px;margin-top:15px}
  /* Override the global flex dialog form only for Find/Replace. */
  dialog.find-dialog{width:min(580px,92vw);max-width:92vw;max-height:90vh;overflow:auto;padding:22px 24px;border-radius:12px}
  .find-heading h3{font-size:19px;margin:0 0 4px;color:#233e52}.find-heading p{margin:0;color:#647585;font-size:12px}
  .find-form{display:grid;grid-template-columns:minmax(0,1fr);gap:13px;margin-top:20px}
  .find-field{display:grid;grid-template-columns:1fr;gap:5px;min-width:0;font-weight:600;color:#344c5e}
  .find-field input,.find-field select{width:100%;min-width:0;min-height:36px;padding:7px 10px;border-radius:6px;font-weight:400;background:#fff}
  .find-options{display:flex;flex-wrap:wrap;gap:8px 20px;padding:10px 12px;background:#f5f8fa;border:1px solid #e1e8ed;border-radius:7px}
  .find-options label{display:flex;align-items:center;gap:6px;cursor:pointer;line-height:1.4}.find-options input{margin:0;accent-color:#286d57}
  .find-actions{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}.find-actions button{min-height:35px;border-radius:6px;padding:6px 10px;white-space:normal}
  .find-actions .find-primary{background:#286d57;color:#fff;border-color:#286d57;font-weight:600}.find-actions .find-primary:hover:enabled{background:#215a49;border-color:#215a49}
  .find-status{min-height:38px;margin:14px 0 0;padding:10px 12px;background:#f0f5f6;border-radius:6px;color:#455f70;overflow-wrap:anywhere;font-size:12px}
  .find-dialog footer{background:transparent;padding:12px 0 0;border-color:#e2e8ed;margin-top:15px}.find-dialog footer button{min-width:88px;min-height:33px;border-radius:6px}
  @media(max-width:360px){dialog.find-dialog{padding:15px}.find-actions{grid-template-columns:1fr}}
  @container (max-width:540px){.aligns{display:none}.fontname{width:88px}}
</style>
