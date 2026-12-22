import {addr} from './grid-model.js';

export const defaultOverlay = Object.freeze({column:0,columns:Object.freeze([]),firstRow:5,size:30,color:'#ff0000',x:4,y:5,imageOpacity:45,textOpacity:100,backgroundEnabled:true,backgroundOpacity:85,labels:true,pageStep:false,view:'float',dragMode:'cell',anchor:'page',positions:Object.freeze({})});
const integer=(v,f,min,max)=>Number.isFinite(Number(v))&&v!==null&&v!==''?Math.max(min,Math.min(max,Math.round(Number(v)))):f;
export function normalizeColumns(value){
  if(!Array.isArray(value))return [];
  const out=new Set();
  for(const item of value){
    const n=Math.trunc(Number(item));
    if(Number.isInteger(n)&&n>=1&&n<=512)out.add(n);
  }
  return [...out].sort((a,b)=>a-b);
}
/** { trang: số hàng lệch thêm, tính từ trang đó trở đi } */
export function normalizeShifts(value){
  const out={};
  if(!value||typeof value!=='object'||Array.isArray(value))return out;
  for(const [key,delta] of Object.entries(value))
    if(/^[1-9]\d{0,5}$/.test(key)&&Number.isInteger(delta)&&delta&&Math.abs(delta)<=100000)out[key]=delta;
  return out;
}
export function overlayRow(settings,page){
  let row=settings.firstRow+page-1;
  for(const [from,delta] of Object.entries(settings.shifts||{}))if(Number(from)<=page)row+=delta;
  return row;
}
/** Cho trang này khớp với hàng đã chọn; các trang sau dời theo, các trang trước giữ nguyên. */
export function shiftToRow(settings,page,row){
  const next={...settings.shifts};
  next[page]=(next[page]||0)+row-overlayRow(settings,page);
  return normalizeShifts(next);
}
export function pageForRow(settings,row,total){
  for(let page=1;page<=total;page++)if(overlayRow(settings,page)===row)return page;
  return 0;
}
export function normalizeOverlay(v={}) {
  v=v||{};
  const shifts=normalizeShifts(v.shifts);
  return {...(Object.keys(shifts).length?{shifts}:{}),view:v.view==='panel'?'panel':'float',column:integer(v.column,0,-2,512),columns:normalizeColumns(v.columns),firstRow:integer(v.firstRow,5,-100000,100000),
    size:integer(v.size,30,12,90),color:typeof v.color==='string'&&/^#[0-9a-f]{6}$/i.test(v.color)?v.color.toLowerCase():defaultOverlay.color,x:integer(v.x,4,0,85),y:integer(v.y,5,0,80),
    imageOpacity:integer(v.imageOpacity,45,0,100),textOpacity:integer(v.textOpacity,100,10,100),
    backgroundEnabled:v.backgroundEnabled!==false,backgroundOpacity:integer(v.backgroundOpacity,85,0,100),
    labels:v.labels!==false,pageStep:v.pageStep===true,dragMode:['cell','row','off'].includes(v.dragMode)?v.dragMode:'cell',anchor:v.anchor==='screen'?'screen':'page',positions:normalizePositions(v.positions)};
}
// White backing is independent of text opacity and PDF opacity.
export function overlayBackground(settings){
  const alpha=settings.backgroundEnabled?settings.backgroundOpacity/100:0;
  return {color:`rgba(255, 255, 255, ${alpha})`,padded:alpha>0};
}
export function overlayColumn(model,column){
  if(column!==0)return column;
  const n=model?.maxCol||0;
  return n>=8?8:n===2?2:n>=4?4:Math.max(1,n);
}
export function overlayTarget(snapshot,pageInfo,settings){
  const m=snapshot?.model, page=pageInfo?.page||0,total=pageInfo?.total||0;
  const prefs=normalizeOverlay(settings),row=overlayRow(prefs,page);
  const col=overlayColumn(m,prefs.column);
  const base={page,total,row,col,ready:false,editable:false,text:'',address:'',warning:'',reason:''};
  if(!m||!page||page>total)return {...base,reason:'Mở cả Excel và PDF để hiển thị chữ.'};
  const count=Math.max(0,m.maxRow-prefs.firstRow+1);
  const used=overlayRow(prefs,total)-prefs.firstRow+1;
  const warning=count===used?'':prefs.shifts
    ?`Sheet có ${count} dòng, trang cuối đang khớp dòng thứ ${used}.`
    :`Sheet có ${count} dòng, PDF có ${total} trang.`;
  const info={...base,sheet:m.name,warning,count};
  if(row<1||row>m.maxRow)return {...info,reason:'Trang này không có dòng Excel tương ứng.'};
  if(col>m.maxCol)return {...info,reason:'Cột đã chọn không có trong sheet.'};
  if(col===-1){
    const last=Math.min(m.maxCol,8);
    const values=Array.from({length:last},(_,i)=>String(m.cells[addr(row,i+1)]?.text??'')).filter(Boolean);
    return {...info,ready:true,text:values.join('\n'),address:addr(row,1)+'–'+addr(row,last),reason:'Chọn một cột để sửa trực tiếp.'};
  }
  if(col===-2){
    if(!prefs.columns.length)return {...info,reason:'Chọn ít nhất một cột trong mục Cột.'};
    const picked=prefs.columns.filter(c=>c>=1&&c<=m.maxCol);
    if(!picked.length)return {...info,reason:'Các cột đã chọn không có trong sheet.'};
    if(picked.length===1)return overlayTarget(snapshot,pageInfo,{...prefs,column:picked[0]});
    const values=picked.map(c=>String(m.cells[addr(row,c)]?.text??'')).filter(Boolean);
    return {...info,ready:true,text:values.join('\n'),address:picked.map(c=>addr(row,c)).join(', '),reason:'Nhấp đúp từng ô chữ nổi trên PDF để sửa.'};
  }
  const address=addr(row,col),cell=m.cells[address]||{};
  const merged=overlayMerge(m,row,col);
  const editable=Boolean(snapshot.editable&&!cell.formula&&!merged);
  const highlightable=Boolean(snapshot.editable&&(!merged||(row===merged.r1&&col===merged.c1)));
  return {...info,ready:true,address,text:String(cell.text??cell.raw??''),raw:String(cell.raw??''),editable,highlightable,fill:String(cell.style?.fill||''),
    reason:editable?'':cell.formula?'Ô công thức chỉ xem.':merged?'Ô gộp chỉ xem.':'Excel đang bận hoặc chỉ đọc.',
    workbook:snapshot.workbook,model:m,sheetId:snapshot.sheetId};
}
function overlayMerge(model,row,col){
  return model.merges?.find(m=>m.r1<=row&&row<=m.r2&&m.c1<=col&&col<=m.c2);
}
function assertOverlayAddress(target,snapshot){
  const m=snapshot?.model;
  if(!target||!snapshot?.editable||!m||target.workbook!==snapshot.workbook||target.model!==m||target.sheetId!==snapshot.sheetId)
    throw Error('Sheet hoặc trạng thái Excel đã thay đổi. Hãy mở lại ô cần sửa.');
  if(!Number.isInteger(target.row)||!Number.isInteger(target.col)||target.row<1||target.row>m.maxRow||target.col<1||target.col>m.maxCol||target.address!==addr(target.row,target.col))
    throw Error('Địa chỉ ô không hợp lệ.');
}
export function assertOverlayEdit(target,snapshot){
  assertOverlayAddress(target,snapshot);
  const m=snapshot.model,cell=m.cells[target.address]||{};
  if(!target.editable||cell.formula||overlayMerge(m,target.row,target.col)||String(cell.raw??'')!==target.raw)
    throw Error('Ô đã thay đổi, là ô công thức hoặc ô gộp. Hãy kiểm tra lại.');
}
export function overlayHighlightFormat(target,snapshot,color){
  assertOverlayAddress(target,snapshot);
  const merged=overlayMerge(snapshot.model,target.row,target.col);
  if(!target.highlightable||(merged&&(target.row!==merged.r1||target.col!==merged.c1)))
    throw Error('Hãy chọn ô đầu tiên của vùng gộp để tô màu.');
  const cell=snapshot.model.cells[target.address];
  let current=cell?.style?.fill;
  if(snapshot.workbook.liveSync){
    // Conditional formatting can hide the directly applied color.
    const entered=cell?.enteredFormat?.fill;
    const style=entered?.colorStyle??entered;
    const rgb=style?.rgbColor??entered?.legacyColor;
    if(rgb){
      current='#'+['red','green','blue'].map(k=>Math.round((rgb[k]??0)*255).toString(16).padStart(2,'0')).join('');
    }else if(!entered){
      current=null;
    }
  }
  return {fill:current?.toLowerCase()===color.toLowerCase()?null:color};
}
// Allow even the final short page to reach the same top anchor as earlier pages.
export function overlaySurfaceHeight(layout,viewHeight,enabled){
  const last=layout.pages.at(-1);
  return enabled&&last?Math.max(layout.height,last.y-12+viewHeight):layout.height;
}

// Layout preferences are page-relative, not Excel data. One reusable template per column.
export function normalizePositions(value){
  const out={};
  if(!value||typeof value!=='object'||Array.isArray(value))return out;
  for(const [key,p] of Object.entries(value)){
    if(!/^[1-9][0-9]{0,2}$/.test(key)||Number(key)>512||!p||typeof p!=='object')continue;
    if(typeof p.x!=='number'||typeof p.y!=='number'||!Number.isFinite(p.x)||!Number.isFinite(p.y))continue;
    out[key]={x:Math.min(95,Math.max(0,p.x)),y:Math.min(95,Math.max(0,p.y))};
  }
  return out;
}
export function overlayColumns(model,settings){
  if(!model?.maxCol)return [];
  const prefs=normalizeOverlay(settings), col=overlayColumn(model,prefs.column);
  if(col===-1)return Array.from({length:Math.min(8,model.maxCol)},(_,i)=>i+1);
  if(col===-2)return prefs.columns.filter(c=>c>=1&&c<=model.maxCol);
  return col>=1&&col<=model.maxCol?[col]:[];
}
// Hàng tiêu đề là hàng có “STT” ở cột A; nếu không có thì lấy hàng ngay trên hàng đầu.
export function overlayHeading(model,firstRow,col){
  const text=(r,c)=>String(model?.cells?.[addr(r,c)]?.text??'').replace(/\s+/g,' ').trim();
  let row=firstRow-1;
  for(let r=1;r<=Math.min(12,model?.maxRow||0);r++)if(/^(stt|số tt|số thứ tự)$/i.test(text(r,1))){row=r;break;}
  if(!model||row<1||overlayMerge(model,row,col))return '';
  return text(row,col);
}
// Ô chưa được đặt chỗ xếp nối tiếp theo chiều cao thật, để nội dung dài không đè lên ô sau.
export function stackOverlayCells(cells,heights,layerHeight){
  if(!(layerHeight>0))return cells;
  let next=null;
  return cells.map(c=>{
    if(!c.auto)return c;
    const y=Math.min(95,next??c.point.y),height=heights[c.col];
    next=y+(height>0?height*100/layerHeight+1:7);
    return {...c,point:{x:c.point.x,y:Math.round(y*100)/100}};
  });
}
export function overlayHighlightBoxes(row,cols,merges,maxRow,maxCol){
  if(!Number.isInteger(row)||row<1||row>maxRow||!Array.isArray(cols)||!cols.length)return [];
  const seen=new Set(), boxes=[];
  for(const rawCol of cols){
    const col=Math.trunc(Number(rawCol));
    if(!Number.isInteger(col)||col<1||col>maxCol)continue;
    const m=merges?.find(item=>item.r1<=row&&row<=item.r2&&item.c1<=col&&col<=item.c2);
    const b=m?{r1:m.r1,c1:m.c1,r2:Math.min(maxRow,m.r2),c2:Math.min(maxCol,m.c2)}:{r1:row,c1:col,r2:row,c2:col};
    const key=`${b.r1}:${b.c1}:${b.r2}:${b.c2}`;
    if(seen.has(key))continue;
    seen.add(key);
    boxes.push({key,...b});
  }
  return boxes;
}
export function overlayCells(snapshot,pageInfo,settings){
  const prefs=normalizeOverlay(settings), root=overlayTarget(snapshot,pageInfo,prefs);
  if(!root.ready)return [];
  const cols=overlayColumns(snapshot.model,prefs);
  return cols.map((col,i)=>{
    const target=overlayTarget(snapshot,pageInfo,{...prefs,column:col});
    const point=prefs.positions[col]||{x:prefs.x,y:Math.min(95,prefs.y+(cols.length>1?i*7:0))};
    return {...target,point,auto:!prefs.positions[col],heading:overlayHeading(snapshot.model,prefs.firstRow,col)};
  });
}
// Per-page memo: recompute only when the snapshot/settings identity or page changes.
export function makeOverlayMemo(){
  let snap=null,set=null,cache=new Map();
  return (snapshot,pageInfo,settings)=>{
    if(snapshot!==snap||settings!==set){snap=snapshot;set=settings;cache=new Map();}
    const key=pageInfo.page+'/'+pageInfo.total;
    let v=cache.get(key);
    if(!v){v=overlayCells(snapshot,pageInfo,settings);if(cache.size>64)cache.clear();cache.set(key,v);}
    return v;
  };
}
// Clamp the group as a unit, retaining its relative offsets.
export function moveOverlayCells(cells,columns,dx,dy){
  const group=cells.filter(c=>columns.includes(c.col));
  if(!group.length||!Number.isFinite(dx)||!Number.isFinite(dy))return {};
  const clamp=(v,min,max)=>Math.max(min,Math.min(max,v));
  dx=clamp(dx,-Math.min(...group.map(c=>c.point.x)),95-Math.max(...group.map(c=>c.point.x)));
  dy=clamp(dy,-Math.min(...group.map(c=>c.point.y)),95-Math.max(...group.map(c=>c.point.y)));
  return Object.fromEntries(group.map(c=>[c.col,{x:Math.round((c.point.x+dx)*100)/100,y:Math.round((c.point.y+dy)*100)/100}]));
}
