<script>
  import { afterUpdate, onDestroy, tick } from 'svelte';
  import {assertOverlayEdit} from './text-overlay.js';
  import SheetTabs from './SheetTabs.svelte';
  import ColorMenu from './ColorMenu.svelte';
  import { editorMove, dragSize } from './interaction.js';
  import { DisplayHeights } from './display-heights.js';
  import { rangeTSV } from './clipboard-range.js';
  import { WorkbookClient } from './workbook-client.js';
  import {
    LEFT, TOP, LIMIT, addr, letters, position, box, inside, selectedPoints, offsets, indexAt,
    mergeIndex, intersectMerges, expandMergedRange, visibleCells, fromTSV, fillPlan, sheetMatches
  } from './grid-model.js';

  export let enterDown = true;
  export let scrollStep = 80, onstate = () => {}, onoverlay = () => {};
  let book, model=null, info={sheets:[]}, fileName='', sheetId='', status='Chưa mở Excel';
  let dirty=false, canUndo=false, canRedo=false, pending=0, frozen=false, tools=true;
  let cell={r:1,c:1}, anchor=cell, extras=[], region=box(cell,cell), selected={}, draft='', editMode='';
  let selectionMode='cells';
  let editingAt=null, input, bar, port, editorMenu, lookup, asker, askInput, lookupInput;
  let zoom=1, zoomDraft='100%', zoomEditing=false, zoomMenu=false, zoomMenuRight=false, width=0, height=0, sx=0, sy=0;
  const zoomPresets=[25,50,75,90,100,125,200,500];
  let wrapMenu=false, wrapMenuRight=false, wrapModes=new Map();
  $: if(!model||frozen)wrapMenu=false;
  $: currentWrapMode=selected.style?.wrap?'wrap':(wrapModes.get(sheetId+':'+addr(cell.r,cell.c))||'clip');
  let fontChoice='Times New Roman', fontSize='15';
  let views=new Map(), tail=Promise.resolve(), mergeTable=[], drag=null, fillEnd=0;
  let askLabel='', askValue='', askKind='', settle, modal='', query='', replacement='', scope='sheet';
  let matchCase=false,whole=false,hits=[],hitIndex=-1,findInfo='',matchSheet=0,working=false,queryVersion=0;
  let resizeDrag=null, resizeGuide=null, fixedRows=new Map(), gridFrame=0, dragPoint=null;
  let searchRegion,searchId, searchSheet, moreFor='';
  let tabForm='',tabValue='',tabError='',tabInput;
  const tabPalette=[['Đỏ','#FF0000'],['Cam','#FF9900'],['Vàng','#FFFF00'],['Xanh lá','#00B050'],['Xanh dương','#0070C0'],['Tím','#7030A0'],['Hồng','#FF66A6'],['Xám','#A6A6A6']];
  let colorMenu='', colorMenuRight=false;
  $: if(!model||frozen)colorMenu='';
  $: activeMenuColor=(colorMenu==='color'?selected.style?.color||'#000000':selected.style?.fill||'#FFFFFF').toUpperCase();
  function toggleColorMenu(kind,e){
    if(!model||frozen)return;
    if(colorMenu===kind){colorMenu='';return;}
    const b=e.currentTarget.getBoundingClientRect(),pane=e.currentTarget.closest('.excel-pane')?.getBoundingClientRect();
    colorMenuRight=!!(b&&pane&&b.left+216>pane.right-8);
    colorMenu=kind;
  }
  function pickCellColor(kind,hex){colorMenu='';format({[kind]:hex});}
  $: menuSheet=info.sheets.find(s=>s.id===moreFor);
  $: tabReason=info.readOnly?'Workbook có chữ ký số và đang ở chế độ chỉ đọc.':info.structLocked?'Cấu trúc workbook đang được bảo vệ.':'';
  let rowError='', axisMenu=null;
  $: if(!model||frozen)axisMenu=null;
  $: rowReason=info.readOnly?'Workbook có chữ ký số và đang ở chế độ chỉ đọc.':
    model?.protected?'Sheet đang được bảo vệ.':
    selectionMode==='columns'||selectionMode==='sheet'||extras.length?'Chọn một ô hoặc các hàng liền nhau bằng số hàng ở mép trái để chèn hoặc xóa.':'';
  $: colReason=info.readOnly?'Workbook có chữ ký số và đang ở chế độ chỉ đọc.':
    model?.protected?'Sheet đang được bảo vệ.':
    selectionMode==='rows'||selectionMode==='sheet'||extras.length?'Chọn một ô hoặc các cột liền nhau bằng tên cột ở mép trên để chèn hoặc xóa.':'';
  $: axisReason=axisMenu?.kind==='col'?colReason:rowReason;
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
  $: scale=zoom;
  $: if(!zoomEditing)zoomDraft=Math.round(scale*100)+'%';
  $: xs=offsets(nc,model?.widths,80,scale);
  let heightLayout, heightModel, heightScale, ys=new Float64Array(2);
  $: configureHeights(model,nr,scale);
  $: mergeTable=mergeIndex(model?.merges);
  $: intersectingMerges=model?intersectMerges(mergeTable,region.r1,region.r2,region.c1,region.c2):[];
  $: exactMerged=intersectingMerges.length===1&&intersectingMerges[0].r1===region.r1&&intersectingMerges[0].c1===region.c1&&intersectingMerges[0].r2===region.r2&&intersectingMerges[0].c2===region.c2;
  $: canMerge=!!model&&!frozen&&!info.readOnly&&!model.protected&&selectionMode==='cells'&&!extras.length&&(region.r2>region.r1||region.c2>region.c1)&&!exactMerged;
  $: canUnmerge=!!model&&!frozen&&!info.readOnly&&!model.protected&&!extras.length&&intersectingMerges.length>0;
  $: outline=selectionMode==='cells' && region.r1===region.r2 && region.c1===region.c2
    ? expandMergedRange(region,mergeTable,nr,nc) : region;
  $: view=model?visibleCells(xs,ys,mergeTable,sx,sy,width,height):empty;
  $: sheetOptions=sheetMatches(info.sheets,query);
  $: onstate({dirty:dirty||pending>0||!!editMode&&draft!==String(selected.raw??''),sheet:model?.name||'',cell:model?addr(cell.r,cell.c):'',status,canUndo,canRedo,editing:!!editMode,sheetIndex:info.sheets.findIndex(s=>s.id===sheetId),sheetCount:info.sheets.length,sheets:info.sheets,sheetId,frozen,canReorderSheets:!info.readOnly&&!info.structLocked});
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
  function styles(s={},factor=1,mode='',hasText=false){
    const hex=x=>/^#[0-9a-f]{6}$/i.test(x||'')?x:'';
    const family=String(s.font||'Calibri').replace(/[^\p{L}\p{N} _-]/gu,'').slice(0,100);
    const align=['left','center','right'].includes(s.align)?s.align:'left';
    const bg=hex(s.fill)||(hasText?'white':'transparent');
    const wrapCss=mode==='overflow'?'white-space:pre;overflow:visible;':mode==='clip'?'white-space:pre;overflow:hidden;':'white-space:pre-wrap;overflow:hidden;';
    return 'font-family:"'+family+'",Arial,sans-serif;font-size:'+clamp((s.size||11)*4/3*factor,4,200)+'px;'+
      (s.bold?'font-weight:700;':'')+(s.italic?'font-style:italic;':'')+(s.underline?'text-decoration:underline;':'')+
      'color:'+(hex(s.color)||'#222e3c')+';background-color:'+bg+';text-align:'+align+';'+
      'justify-content:'+({top:'flex-start',center:'center',bottom:'flex-end'}[s.valign]||'center')+';'+wrapCss;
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
    cell=inBounds(v.cell||{r:1,c:1});anchor=inBounds(v.anchor||cell);extras=(v.extras||[]).filter(p=>p.r<=next.maxRow&&p.c<=next.maxCol);
    selectionMode=v.selectionMode||'cells';zoom=v.zoom||1;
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
      const old=book;book=candidate;info=data;views=new Map();fixedRows=new Map();wrapModes=new Map();fileName=name;state({});
      await setSheet(id,first,false);old?.close();hits=[];return true;
    }catch(e){if(book!==candidate)candidate.close();throw e;}finally{frozen=false;}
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
  export function fitWidth(){setZoomPercent(100);}
  export function zoomBy(f){if(Number.isFinite(f)&&f>0){zoom=clamp(scale*f,.25,5);}}
  export function setZoomPercent(pct){if(Number.isFinite(pct)&&pct>0){zoom=clamp(pct/100,.25,5);zoomMenu=false;}}
  function toggleZoomMenu(e){
    if(zoomMenu){zoomMenu=false;return;}
    const b=e.currentTarget.closest('.zoom-wrap')?.getBoundingClientRect(),pane=e.currentTarget.closest('.excel-pane')?.getBoundingClientRect();
    zoomMenuRight=!!(b&&pane&&b.left+90>pane.right-8);
    zoomMenu=true;
  }
  function commitZoom(){
    if(!zoomEditing)return;
    zoomEditing=false;
    const pct=Number(String(zoomDraft).replace(/%/g,'').trim().replace(',','.'));
    if(Number.isFinite(pct)&&pct>0)setZoomPercent(pct);
    zoomDraft=Math.round(scale*100)+'%';
  }
  function zoomInputKey(e){
    if(e.key==='Enter'){e.preventDefault();commitZoom();e.currentTarget.blur();focusGrid();}
    else if(e.key==='Escape'){e.preventDefault();e.stopPropagation();zoomEditing=false;zoomDraft=Math.round(scale*100)+'%';e.currentTarget.blur();focusGrid();}
  }
  export function resetView(){setZoomPercent(100);if(port){port.scrollTop=0;port.scrollLeft=0;}}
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
  function toggleWrapMenu(e){
    if(!model||frozen)return;
    if(wrapMenu){wrapMenu=false;return;}
    colorMenu='';zoomMenu=false;rowMenu=null;
    const b=e.currentTarget.getBoundingClientRect(),pane=e.currentTarget.closest('.excel-pane')?.getBoundingClientRect();
    wrapMenuRight=!!(b&&pane&&b.left+175>pane.right-8);
    wrapMenu=true;
  }
  function applyWrapMode(mode){
    wrapMenu=false;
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
  async function showAxisMenu(kind,e){
    if(!model||frozen)return;
    const cls=kind==='col'?'.col-menu-trigger':'.row-menu-trigger';
    const trigger=e?.currentTarget?.closest?.(cls);
    if(axisMenu?.kind===kind&&trigger){axisMenu=null;return;}
    const b=trigger?trigger.getBoundingClientRect():null;
    const rawX=b?b.left:(e?.clientX??120), rawY=b?b.bottom+4:(e?.clientY??120);
    colorMenu='';zoomMenu=false;wrapMenu=false;
    await syncDraft();rowError='';
    const reason=kind==='col'?colReason:rowReason;
    const w=220, h=reason?176:146;
    axisMenu={kind,x:Math.max(6,Math.min(rawX,window.innerWidth-w-6)),y:Math.max(6,Math.min(rawY,window.innerHeight-h-6))};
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
  function lookupKey(e){
    if(e.key==='Escape' && !working){e.preventDefault();closeLookup();return;}
    if(modal==='sheets'){
      if(e.key==='ArrowDown'||e.key==='ArrowUp'){e.preventDefault();matchSheet=clamp(matchSheet+(e.key==='ArrowDown'?1:-1),0,Math.max(0,sheetOptions.length-1));}
      if(e.key==='Enter'){e.preventDefault();const s=sheetOptions[matchSheet];if(s){closeLookup();changeSheet(s.id);}}
    }else if(e.key==='Enter'&&e.target===lookupInput){e.preventDefault();fire(searchRun(e.shiftKey?'prev':'next'));}
  }
</script>

<svelte:window on:pointerdown={e=>{if(colorMenu&&!e.target.closest('.color-picker-wrap'))colorMenu='';if(zoomMenu&&!e.target.closest('.zoom-wrap'))zoomMenu=false;if(wrapMenu&&!e.target.closest('.wrap-picker-wrap'))wrapMenu=false;if(axisMenu&&!e.target.closest('.row-menu,.row-menu-trigger,.col-menu-trigger'))axisMenu=null;}} on:keydown={e=>{if(e.key==='Escape'&&(colorMenu||zoomMenu||wrapMenu||axisMenu)){colorMenu='';zoomMenu=false;wrapMenu=false;axisMenu=null;e.stopPropagation();}}} on:blur={()=>{colorMenu='';zoomMenu=false;wrapMenu=false;axisMenu=null;}}/>

<section class="excel-pane" aria-label="Đối chiếu bảng Excel">
  <header class="pane-head">
    <strong title={fileName}>{fileName||'EXCEL'}</strong>
  </header>
  {#if tools}
    <div class="formatbar" aria-label="Định dạng Excel">
      <input class="fontname" aria-label="Phông chữ" list="dc-fonts" bind:value={fontChoice} on:change={()=>fontChoice&&format({font:fontChoice})} disabled={!model||frozen}>
      <datalist id="dc-fonts"><option>Times New Roman</option><option>Arial</option><option>Calibri</option><option>Cambria</option><option>Aptos</option></datalist>
      <input class="size" aria-label="Cỡ chữ" type="number" min="4" max="96" bind:value={fontSize} on:change={()=>Number(fontSize)>0&&format({size:Number(fontSize)})} disabled={!model||frozen}>
      <div class="group">
        {#each [['B','bold','Đậm'],['I','italic','Nghiêng'],['U','underline','Gạch chân']] as item}
          <button title={item[2]} class:pressed={selected.style?.[item[1]]} on:click={()=>format({[item[1]]:!selected.style?.[item[1]]})} disabled={!model||frozen}><span class={item[1]}>{item[0]}</span></button>
        {/each}
      </div>
      <div class="group aligns">
        {#each [
          ['left','Căn trái',[[2,14],[2,10],[2,14],[2,9]]],
          ['center','Căn giữa',[[2,14],[4,12],[2,14],[4.5,11.5]]],
          ['right','Căn phải',[[2,14],[6,14],[2,14],[7,14]]]
        ] as [align,label,lines]}
          <button title={label} aria-label={label} class:pressed={selected.style?.align===align} on:click={()=>format({align})} disabled={!model||frozen}>
            <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true">
              {#each lines as [x1,x2],i}<line {x1} {x2} y1={3+i*3.3} y2={3+i*3.3}/>{/each}
            </svg>
          </button>
        {/each}
      </div>
      <div class="group aligns">
        {#each [
          ['top','Căn trên',2.5],
          ['center','Căn giữa dọc',5],
          ['bottom','Căn dưới',7.5]
        ] as [valign,label,topY]}
          <button title={label} aria-label={label} class:pressed={selected.style?.valign===valign} on:click={()=>format({valign})} disabled={!model||frozen}>
            <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" aria-hidden="true">
              {#each [[2,14],[3.5,12.5],[2,14]] as [x1,x2],i}<line {x1} {x2} y1={topY+i*3} y2={topY+i*3}/>{/each}
            </svg>
          </button>
        {/each}
      </div>
      <div class="group icon-group color-picker-wrap">
        <button type="button" class="color-tool" class:pressed={colorMenu==='color'} title="Màu chữ" aria-label="Màu chữ" aria-expanded={colorMenu==='color'} aria-haspopup="dialog" on:click={e=>toggleColorMenu('color',e)} disabled={!model||frozen}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
            <path d="M4.8 10.5L8 2.3L11.2 10.5M5.9 7.8H10.1" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>
            <rect x="2" y="12.5" width="12" height="2.5" rx="0.5" fill={selected.style?.color||'#000000'}/>
          </svg>
        </button>
        <button type="button" class="color-tool" class:pressed={colorMenu==='fill'} title="Màu nền" aria-label="Màu nền" aria-expanded={colorMenu==='fill'} aria-haspopup="dialog" on:click={e=>toggleColorMenu('fill',e)} disabled={!model||frozen}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
            <path d="M7.5 2.5L12 7L7 12L2.5 7.5Z" stroke="currentColor" stroke-width="1.3" stroke-linejoin="round"/>
            <path d="M5.4 4.5C5.4 2.4 8.2 2.4 8.2 4.5" stroke="currentColor" stroke-width="1.2" stroke-linecap="round"/>
            <path d="M2.3 8.6C1.6 9.5 1.6 10.6 2.3 11.1C3 10.6 3 9.5 2.3 8.6Z" fill={selected.style?.fill||'#ffffff'} stroke="currentColor" stroke-width="1"/>
            <rect x="2" y="12.5" width="12" height="2.5" rx="0.5" fill={selected.style?.fill||'#ffffff'} stroke="#9aa9b8" stroke-width="0.6"/>
          </svg>
        </button>
        {#if colorMenu}
          <ColorMenu activeColor={activeMenuColor} alignRight={colorMenuRight}
            ariaLabel={colorMenu==='color'?'Chọn màu chữ':'Chọn màu nền'}
            resetLabel={colorMenu==='color'?'Màu tự động (Đen)':'Không tô (Trắng)'}
            resetColor={colorMenu==='color'?'#000000':'#FFFFFF'}
            onpick={hex=>pickCellColor(colorMenu,hex)}/>
        {/if}
      </div>
      <div class="group icon-group wrap-picker-wrap">
        <button type="button" class="wrap-trigger" class:pressed={wrapMenu||currentWrapMode==='wrap'} title="Ngắt dòng văn bản" aria-label="Ngắt dòng văn bản" aria-expanded={wrapMenu} aria-haspopup="menu" on:click={toggleWrapMenu} disabled={!model||frozen}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            {#if currentWrapMode==='overflow'}
              <line x1="2.5" y1="3" x2="2.5" y2="13"/><line x1="9.5" y1="3" x2="9.5" y2="5.6"/><line x1="9.5" y1="10.4" x2="9.5" y2="13"/>
              <line x1="4.5" y1="8" x2="14" y2="8"/><polyline points="11.8,5.8 14,8 11.8,10.2"/>
            {:else if currentWrapMode==='clip'}
              <line x1="2.5" y1="3" x2="2.5" y2="13"/><line x1="12.5" y1="3" x2="12.5" y2="13"/>
              <line x1="4.5" y1="8" x2="10.2" y2="8"/><polyline points="8.3,6 10.2,8 8.3,10"/>
            {:else}
              <line x1="2.5" y1="3.5" x2="13.5" y2="3.5"/><path d="M2.5 8H11A2.5 2.5 0 0 1 11 13H8"/><polyline points="9.8,11.2 8,13 9.8,14.8"/><line x1="2.5" y1="13" x2="5.5" y2="13"/>
            {/if}
          </svg>
          <span class="caret" aria-hidden="true">▾</span>
        </button>
        {#if wrapMenu}
          <div class="wrap-menu" class:align-right={wrapMenuRight} role="menu" aria-label="Kiểu ngắt dòng">
            <button type="button" role="menuitemradio" aria-checked={currentWrapMode==='overflow'} on:click={()=>applyWrapMode('overflow')}>
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <line x1="2.5" y1="3" x2="2.5" y2="13"/><line x1="9.5" y1="3" x2="9.5" y2="5.6"/><line x1="9.5" y1="10.4" x2="9.5" y2="13"/>
                <line x1="4.5" y1="8" x2="14" y2="8"/><polyline points="11.8,5.8 14,8 11.8,10.2"/>
              </svg>
              <span>Tràn ô (Overflow)</span>
            </button>
            <button type="button" role="menuitemradio" aria-checked={currentWrapMode==='wrap'} on:click={()=>applyWrapMode('wrap')}>
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <line x1="2.5" y1="3.5" x2="13.5" y2="3.5"/><path d="M2.5 8H11A2.5 2.5 0 0 1 11 13H8"/><polyline points="9.8,11.2 8,13 9.8,14.8"/><line x1="2.5" y1="13" x2="5.5" y2="13"/>
              </svg>
              <span>Tự xuống dòng (Wrap)</span>
            </button>
            <button type="button" role="menuitemradio" aria-checked={currentWrapMode==='clip'} on:click={()=>applyWrapMode('clip')}>
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <line x1="2.5" y1="3" x2="2.5" y2="13"/><line x1="12.5" y1="3" x2="12.5" y2="13"/>
                <line x1="4.5" y1="8" x2="10.2" y2="8"/><polyline points="8.3,6 10.2,8 8.3,10"/>
              </svg>
              <span>Cắt gọn (Clip)</span>
            </button>
          </div>
        {/if}
        <button type="button" class="icon-btn" title="Gộp ô đã chọn" aria-label="Gộp ô" class:pressed={exactMerged} on:click={()=>fire(applyMerge('merge'))} disabled={!canMerge}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <rect x="2" y="3" width="12" height="10" rx="0.8"/>
            <line x1="8" y1="3" x2="8" y2="5.2"/><line x1="8" y1="10.8" x2="8" y2="13"/>
            <polyline points="5.3,6.2 7,8 5.3,9.8"/><line x1="3.5" y1="8" x2="7" y2="8"/>
            <polyline points="10.7,6.2 9,8 10.7,9.8"/><line x1="12.5" y1="8" x2="9" y2="8"/>
          </svg>
        </button>
        <button type="button" class="icon-btn" title="Hủy gộp ô" aria-label="Hủy gộp ô" on:click={()=>fire(applyMerge('unmerge'))} disabled={!canUnmerge}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <rect x="2" y="3" width="12" height="10" rx="0.8"/>
            <line x1="8" y1="3" x2="8" y2="13"/>
            <polyline points="5.5,6.2 3.8,8 5.5,9.8"/><line x1="3.8" y1="8" x2="6.8" y2="8"/>
            <polyline points="10.5,6.2 12.2,8 10.5,9.8"/><line x1="9.2" y1="8" x2="12.2" y2="8"/>
          </svg>
        </button>
        <button type="button" class="icon-btn" title="Sao chép ô trên / điền xuống (Ctrl+D)" aria-label="Sao chép ô trên / điền xuống" on:click={()=>fire(fillDown())} disabled={!model||frozen}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <rect x="3" y="2.5" width="10" height="4" rx="0.5"/><line x1="8" y1="6.5" x2="8" y2="13.5"/><polyline points="5.5,11 8,13.5 10.5,11"/>
          </svg>
        </button>
      </div>
      <div class="group icon-group">
        <button type="button" class="icon-btn" title="Chiều rộng cột" aria-label="Chiều rộng cột" on:click={()=>fire(resizeDim('cols'))} disabled={!model||frozen}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <line x1="2.5" y1="2.5" x2="2.5" y2="13.5"/><line x1="13.5" y1="2.5" x2="13.5" y2="13.5"/>
            <line x1="4.5" y1="8" x2="11.5" y2="8"/><polyline points="6.3,6.2 4.5,8 6.3,9.8"/><polyline points="9.7,6.2 11.5,8 9.7,9.8"/>
          </svg>
        </button>
        <button type="button" class="icon-btn" title="Chiều cao hàng" aria-label="Chiều cao hàng" on:click={()=>fire(resizeDim('rows'))} disabled={!model||frozen}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <line x1="2.5" y1="2.5" x2="13.5" y2="2.5"/><line x1="2.5" y1="13.5" x2="13.5" y2="13.5"/>
            <line x1="8" y1="4.5" x2="8" y2="11.5"/><polyline points="6.2,6.3 8,4.5 9.8,6.3"/><polyline points="6.2,9.7 8,11.5 9.8,9.7"/>
          </svg>
        </button>
        <button type="button" class="icon-btn" title="Auto fix row height" aria-label="Auto fix row height" on:click={()=>fire(fitRowHeights())} disabled={!model||frozen}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <line x1="2" y1="2.5" x2="14" y2="2.5"/><line x1="2" y1="13.5" x2="14" y2="13.5"/>
            <line x1="2.5" y1="6.2" x2="7.8" y2="6.2"/><line x1="2.5" y1="9.8" x2="6.8" y2="9.8"/>
            <line x1="11.5" y1="4.2" x2="11.5" y2="11.8"/><polyline points="9.7,6 11.5,4.2 13.3,6"/><polyline points="9.7,10 11.5,11.8 13.3,10"/>
          </svg>
        </button>
      </div>
      <div class="group icon-group">
        <button title="Hoàn tác (Ctrl+Z)" aria-label="Hoàn tác" on:click={()=>fire(undo())} disabled={!model||frozen||!canUndo}>
          <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <polyline points="5.8,3.2 3,6 5.8,8.8"/><path d="M3 6H9.5A3.5 3.5 0 0 1 13 9.5A3.5 3.5 0 0 1 9.5 13H6"/>
          </svg>
        </button>
        <button title="Làm lại (Ctrl+Y)" aria-label="Làm lại" on:click={()=>fire(redo())} disabled={!model||frozen||!canRedo}>
          <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <polyline points="10.2,3.2 13,6 10.2,8.8"/><path d="M13 6H6.5A3.5 3.5 0 0 0 3 9.5A3.5 3.5 0 0 0 6.5 13H10"/>
          </svg>
        </button>
      </div>
      <button class="row-menu-trigger" class:pressed={axisMenu?.kind==='row'} aria-label="Thao tác hàng" aria-haspopup="menu" aria-expanded={axisMenu?.kind==='row'} title="Chèn hoặc xóa hàng đã chọn" disabled={!model||frozen} on:click={e=>fire(showAxisMenu('row',e))}>Hàng ▾</button>
      <button class="col-menu-trigger" class:pressed={axisMenu?.kind==='col'} aria-label="Thao tác cột" aria-haspopup="menu" aria-expanded={axisMenu?.kind==='col'} title="Chèn hoặc xóa cột đã chọn" disabled={!model||frozen} on:click={e=>fire(showAxisMenu('col',e))}>Cột ▾</button>
      <div class="zoom-wrap">
        <div class="zoom-combo">
          <input class="zoom-input" type="text" inputmode="decimal" aria-label="Mức thu phóng Excel (%)"
            bind:value={zoomDraft}
            on:focus={e=>{zoomEditing=true;zoomDraft=String(Math.round(scale*100));const el=e.currentTarget;tick().then(()=>el.select());}}
            on:blur={commitZoom}
            on:keydown={zoomInputKey}/>
          <button type="button" class="zoom-arrow" title="Chọn mức thu phóng" aria-label="Chọn mức thu phóng" aria-expanded={zoomMenu} aria-haspopup="listbox" on:click={toggleZoomMenu}>▾</button>
        </div>
        {#if zoomMenu}
          <div class="zoom-menu" class:align-right={zoomMenuRight} role="listbox" aria-label="Mức thu phóng có sẵn">
            {#each zoomPresets as pct}
              <button type="button" role="option" aria-selected={Math.round(scale*100)===pct} on:click={()=>{setZoomPercent(pct);focusGrid();}}>{pct}%</button>
            {/each}
          </div>
        {/if}
      </div>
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
            {@const value=model.cells[addr(p.r,p.c)]}
            {@const active=cell.r===p.r&&cell.c===p.c}
            {@const extra=extraKeys.has(addr(p.r,p.c))}
            {@const chosen=inside(region,p.r,p.c)||extra}
            {@const wrapMode=value?.style?.wrap?'wrap':(wrapModes.get(sheetId+':'+addr(p.r,p.c))||'')}
            <div role="gridcell" id={'dc-'+addr(p.r,p.c)} aria-rowindex={p.r} aria-colindex={p.c}
              aria-selected={chosen} data-endrow={p.r2} class="data" class:active class:extra class:selected-row={selectionMode==='cells'&&region.r1===region.r2&&region.c1===region.c2&&p.r===cell.r}
              class:filling={drag==='fill'&&p.r>region.r2&&p.r<=fillEnd&&p.c>=region.c1&&p.c<=region.c2}
              style={rect(p.r,p.c,p.r2,p.c2,xs,ys)+styles(value?.style,scale,wrapMode,!!value?.text)}><span class="cell-value">{value?.text??''}</span></div>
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
              disabled={frozen} style={editBox+styles(selected.style,scale,'wrap',true)} on:keydown={editorKey}
              on:blur={()=>{if(editMode==='cell')fire(commitEdit());}}></textarea>
          {/if}
        </div>
      {/if}
    </div>
  </div>
  <div class="tabline">
    <button title="Tìm tab" class="counter" on:click={()=>fire(findSheet())} disabled={!info.sheets.length}>{info.sheets.length} sheet</button>
    <button title="Sheet trước" aria-label="Sheet trước" disabled={frozen||activeIndex<=0} on:click={()=>fire(stepSheet(-1))}>‹</button>
    <SheetTabs sheets={info.sheets} activeId={sheetId} disabled={frozen} reorderable={!tabReason} onselect={id=>changeSheet(id,false)} onmenu={id=>fire(openTabMenu(id))} onmove={moveSheet}/>
    <button title="Sheet sau" aria-label="Sheet sau" disabled={frozen||activeIndex<0||activeIndex>=info.sheets.length-1} on:click={()=>fire(stepSheet(1))}>›</button>
  </div>
</section>

{#if axisMenu}
  {@const col=axisMenu.kind==='col'}
  <div class="row-menu" role="menu" aria-label={col?'Thao tác cột':'Thao tác hàng'} style:left={axisMenu.x+'px'} style:top={axisMenu.y+'px'}>
    <div class="row-menu-head">
      {#if col}{colReason?'Thao tác cột':region.c1===region.c2?'Cột '+letters(region.c1):'Các cột '+letters(region.c1)+'–'+letters(region.c2)}
      {:else}{rowReason?'Thao tác hàng':region.r1===region.r2?'Hàng '+region.r1:'Các hàng '+region.r1+'–'+region.r2}{/if}
    </div>
    <button type="button" role="menuitem" disabled={!!axisReason||working} on:click={()=>fire(changeAxis(axisMenu.kind,'before'))}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        {#if col}<rect x="9" y="2.5" width="4.5" height="11" rx="0.5"/><line x1="4.5" y1="2.5" x2="4.5" y2="7.5"/><path d="M2 11.5H7M4.5 9V14"/>
        {:else}<rect x="2.5" y="9" width="11" height="4.5" rx="0.5"/><line x1="2.5" y1="4.5" x2="7.5" y2="4.5"/><path d="M11.5 2V7M9 4.5H14"/>{/if}
      </svg>
      <span>{col?'Chèn cột bên trái':'Chèn hàng phía trên'}</span>
    </button>
    <button type="button" role="menuitem" disabled={!!axisReason||working} on:click={()=>fire(changeAxis(axisMenu.kind,'after'))}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        {#if col}<rect x="2.5" y="2.5" width="4.5" height="11" rx="0.5"/><line x1="11.5" y1="2.5" x2="11.5" y2="7.5"/><path d="M9 11.5H14M11.5 9V14"/>
        {:else}<rect x="2.5" y="2.5" width="11" height="4.5" rx="0.5"/><line x1="2.5" y1="11.5" x2="7.5" y2="11.5"/><path d="M11.5 9V14M9 11.5H14"/>{/if}
      </svg>
      <span>{col?'Chèn cột bên phải':'Chèn hàng phía dưới'}</span>
    </button>
    <hr/>
    <button type="button" class="danger" role="menuitem" disabled={!!axisReason||working} on:click={()=>fire(changeAxis(axisMenu.kind,'delete'))}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        {#if col}<rect x="5.5" y="2" width="5" height="8.5" rx="0.5"/><path d="M6.3 12L9.7 14.6M9.7 12L6.3 14.6"/>
        {:else}<rect x="2" y="5.5" width="8.5" height="5" rx="0.5"/><path d="M12 6.3L14.6 9.7M14.6 6.3L12 9.7"/>{/if}
      </svg>
      <span>{col?'Xóa cột đã chọn':'Xóa hàng đã chọn'}</span>
    </button>
    {#if rowError}<p class="row-menu-note err" role="alert">{rowError}</p>
    {:else if axisReason||working}<p class="row-menu-note" role="status">{axisReason||status}</p>{/if}
  </div>
{/if}

<dialog bind:this={lookup} class:find-dialog={modal==='find'||modal==='replace'} on:cancel={e=>{e.preventDefault();if(!working)closeLookup();}} on:keydown={lookupKey} aria-label="Công cụ Excel">
  {#if modal==='sheets'}
    <h3>Tìm và đến sheet</h3>
    <input class="search" placeholder="Nhập tên sheet…" aria-label="Tìm tên sheet" bind:this={lookupInput} bind:value={query} on:input={()=>matchSheet=0}>
    <div class="sheetlist">
      {#each sheetOptions as s,i (s.id)}
        <button class:picked={matchSheet===i} on:click={()=>{closeLookup();changeSheet(s.id);}}>{s.name}</button>
      {:else}<p>Không tìm thấy sheet.</p>{/each}
    </div>
  {:else if modal==='tab'&&menuSheet}
    <h3>Sheet {menuSheet.name}</h3>
    {#if !tabForm}
      <div class="menu-items">
        {#each [['rename','Đổi tên'],['clone','Nhân bản'],['move','Di chuyển'],['color','Đổi màu tab'],['delete','Xóa sheet']] as act}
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
          <button type="button" disabled={working||!query||info.readOnly} on:click={()=>fire(searchRun('all'))}>Thay tất cả</button>{/if}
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
  .pane-head strong{font:700 12px system-ui,sans-serif;letter-spacing:.03em;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#365276}
  button,input,select,textarea{font:inherit;color:inherit;box-sizing:border-box}
  button,select,.formatbar input,.formula input,.search{min-width:0;background:white;border:1px solid #cbd5de;border-radius:4px;padding:3px 7px;height:27px}
  button{cursor:pointer;white-space:nowrap}
  button:hover:not(:disabled),button.pressed,.picked{background:#e6f0f7;border-color:#8aa8bf}
  button:disabled{opacity:.5;cursor:default}
  .group{display:flex;gap:1px}
  .formatbar{gap:3px;padding-block:4px;flex-wrap:wrap}.fontname{width:135px}.size{width:53px}
  .bold{font-weight:bold}.italic{font-style:italic}.underline{text-decoration:underline}.formatbar .group>button{min-width:24px}.formatbar .icon-btn{width:27px;padding:0}.aligns button,.icon-group>button{display:inline-flex;align-items:center;justify-content:center}
  .row-menu{position:fixed;z-index:40;min-width:210px;max-width:260px;padding:4px;background:white;border:1px solid #bbcbd8;border-radius:7px;box-shadow:0 8px 26px #1c283e29;display:grid;gap:2px}
  .row-menu-head{font-size:11px;font-weight:600;color:#52667a;padding:4px 8px 3px}
  .row-menu button{display:flex;align-items:center;gap:8px;height:28px;border:0;border-radius:5px;padding:0 8px;text-align:left;font-size:12.5px}
  .row-menu button.danger:not(:disabled){color:#a1281d}.row-menu button.danger:hover:not(:disabled){background:#fdf1f0}
  .row-menu hr{border:0;border-top:1px solid #e3eaef;margin:3px 2px}
  .row-menu-note{margin:3px 6px 4px;font-size:11.5px;color:#5a6e7f;white-space:normal;line-height:1.35}.row-menu-note.err{color:#91291a}
  .color-picker-wrap,.wrap-picker-wrap{position:relative}
  .formatbar .wrap-trigger{gap:2px;padding:0 5px}
  .formatbar .wrap-trigger .caret{font-size:10px;opacity:.75}
  .wrap-menu{position:absolute;top:calc(100% + 4px);left:0;z-index:25;display:grid;gap:2px;min-width:176px;padding:4px;background:white;border:1px solid #bbcbd8;border-radius:7px;box-shadow:0 8px 24px #1c283e26}
  .wrap-menu.align-right{left:auto;right:0}
  .wrap-menu button{display:flex;align-items:center;gap:8px;height:28px;border:0;border-radius:5px;padding:0 8px;text-align:left;font-size:12.5px}
  .wrap-menu button[aria-checked="true"]{background:#e6f0f7;font-weight:600}
  .formatbar .color-tool{width:27px;padding:0}
  .formula output{width:55px;text-align:center;font-variant-numeric:tabular-nums;font-weight:600;color:#31557b}.formula input{flex:1}
  .body{position:relative;flex:1;min-height:0;background:#eef2f5}.port{position:absolute;inset:0;overflow:auto;overflow-anchor:none;outline:none;overscroll-behavior:contain}
  .space{position:relative;user-select:none;touch-action:none;background:white}.data,.rowhead,.colhead,.corner,.knob,.space textarea{position:absolute;box-sizing:border-box}
  .data{display:flex;flex-direction:column;overflow:hidden;overflow-wrap:anywhere;border-right:1px solid #d4dbe3;border-bottom:1px solid #d4dbe3;padding:2px 4px;line-height:1.22}
  .cell-value{display:block;flex:none;min-width:0;white-space:inherit;overflow-wrap:inherit}
  .data.selected-row{box-shadow:inset 0 0 0 100vmax #579cea10}.data.extra{box-shadow:inset 0 0 0 100vmax #2173461c}
  .selection-outline{position:absolute;z-index:1;box-sizing:border-box;pointer-events:none;border:2px solid #216b47;background:#2173461c}
  .rowhead,.colhead,.corner{display:grid;place-items:center;border-right:1px solid #c4cfd9;border-bottom:1px solid #c4cfd9;background:#eff3f7;color:#627288;font:11px system-ui;z-index:2}
  .rowhead.hilite,.colhead.hilite{background:#d4e8df;color:#20533d;font-weight:bold}.corner{z-index:3;cursor:cell}.rowhead,.colhead{cursor:pointer;user-select:none}
  .resize-handle{position:absolute;z-index:4;touch-action:none}.col-resize{right:0;top:0;bottom:0;width:7px;cursor:col-resize}.row-resize{bottom:0;left:0;right:0;height:7px;cursor:row-resize}.resize-handle:hover{background:#24764c55}.resize-guide{position:absolute;z-index:5;pointer-events:none;width:2px;background:#217346}.resize-guide.horizontal{height:2px}
  .knob{width:8px;height:8px;background:#267455;border:1px solid #fff;z-index:1;cursor:crosshair}.data.filling{outline:1px dashed #278460;outline-offset:-1px}
  .space textarea{padding:1px 4px;z-index:2;resize:none;min-width:50px;min-height:26px;line-height:1.22;border:2px solid #267455;outline:none;user-select:text}
  .empty{position:absolute;inset:0;display:flex;justify-content:center;align-items:center;flex-direction:column;gap:7px;color:#60748b;font-size:13px}.empty b{color:#35495e;font-size:16px}.sheet-icon{font-size:38px;color:#558877}.empty small{letter-spacing:.08em}
  .tabline{border-top:1px solid #d6dfe6;border-bottom:0;padding:3px 5px;gap:4px}
  .zoom-wrap{position:relative;flex:none;display:inline-flex;align-items:center}
  .zoom-combo{display:inline-flex;align-items:center;height:27px;background:white;border:1px solid #cbd5de;border-radius:4px;overflow:hidden}
  .zoom-combo:focus-within{outline:2px solid #2177a6;outline-offset:-1px}
  .formatbar input.zoom-input{width:46px;height:25px;border:0;border-radius:0;padding:0 3px 0 5px;text-align:right;font-size:12px;font-variant-numeric:tabular-nums;background:transparent;outline:none}
  .formatbar button.zoom-arrow{width:18px;min-width:18px;height:25px;padding:0;border:0;border-left:1px solid #e1e8ed;border-radius:0;font-size:10px}
  .zoom-menu{position:absolute;top:calc(100% + 4px);left:0;z-index:20;display:grid;min-width:82px;padding:4px;background:white;border:1px solid #bbcbd8;border-radius:6px;box-shadow:0 8px 24px #1c283e26}
  .zoom-menu.align-right{left:auto;right:0}
  .zoom-menu button{height:25px;border:0;text-align:right;font-size:12px;padding:2px 8px;font-variant-numeric:tabular-nums}
  .zoom-menu button[aria-selected="true"]{background:#e6f0f7;font-weight:600}
  .counter{flex:none;font-size:11px}
  .tab-form{display:block}.tab-actions,.palette{display:flex;gap:6px;flex-wrap:wrap}
  .tab-actions{justify-content:flex-end;margin-top:12px}
  .palette button,.palette button:hover:not(:disabled){background:var(--swatch);height:29px;width:29px;border:1px solid #253a4f50}
  .palette button[aria-pressed="true"]{outline:2px solid #244768;outline-offset:1px}
  dialog{width:min(430px,90vw);box-sizing:border-box;padding:18px;border:1px solid #bbcbd8;border-radius:9px;color:#23364a;background:white;box-shadow:0 12px 55px #23364a33;font:13px system-ui,sans-serif}
  dialog::backdrop{background:#1c283e33}dialog h3{margin:0 0 13px;font-size:16px}.search{width:100%;margin:4px 0 10px}
  .sheetlist{display:flex;flex-direction:column;max-height:45vh;overflow:auto}.sheetlist button{text-align:left;border:0}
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
  @container (max-width:540px){.fontname{width:88px}}
</style>
