import {addr} from './grid-model.js';

export const defaultOverlay = Object.freeze({column:0,columns:Object.freeze([]),firstRow:5,size:30,color:'#ff0000',x:4,y:5,imageOpacity:45,textOpacity:100,backgroundEnabled:true,backgroundOpacity:85,labels:true,pageStep:false,dragMode:'cell',anchor:'page',positions:Object.freeze({})});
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
export function normalizeOverlay(v={}) {
  v=v||{};
  return {column:integer(v.column,0,-2,512),columns:normalizeColumns(v.columns),firstRow:integer(v.firstRow,5,-100000,100000),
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
function overlayContext(m,pageInfo,prefs){
  const page=pageInfo?.page||0,total=pageInfo?.total||0,row=prefs.firstRow+page-1;
  const col=overlayColumn(m,prefs.column);
  const base={page,total,row,col,ready:false,editable:false,text:'',address:'',warning:'',reason:''};
  if(!m||!page||page>total)return {...base,reason:'Mở cả Excel và PDF để hiển thị chữ.'};
  const count=Math.max(0,m.maxRow-prefs.firstRow+1);
  const warning=count!==total?`Kiểm tra ánh xạ: ${count} dòng theo phạm vi sheet / ${total} trang PDF.`:'';
  const info={...base,sheet:m.name,warning,count};
  if(row<1||row>m.maxRow)return {...info,reason:'Trang này không có dòng Excel tương ứng.'};
  if(col>m.maxCol)return {...info,reason:'Cột đã chọn không có trong sheet.'};
  return info;
}
export function overlayTarget(snapshot,pageInfo,settings){
  const m=snapshot?.model,prefs=normalizeOverlay(settings),info=overlayContext(m,pageInfo,prefs);
  if(info.reason)return info;
  const {row,col}=info;
  if(col===-1){
    const last=Math.min(m.maxCol,8);
    const values=Array.from({length:last},(_,i)=>String(m.cells[addr(row,i+1)]?.text??'')).filter(Boolean);
    return {...info,ready:true,text:values.join('\n'),address:addr(row,1)+'–'+addr(row,last),reason:'Chọn một cột để sửa trực tiếp.'};
  }
  if(col===-2){
    if(!prefs.columns.length)return {...info,reason:'Chọn ít nhất một cột trong mục Cột.'};
    const picked=prefs.columns.filter(c=>c<=m.maxCol);
    if(!picked.length)return {...info,reason:'Các cột đã chọn không có trong sheet.'};
    if(picked.length===1)return overlayCell(snapshot,info,picked[0]);
    const values=picked.map(c=>String(m.cells[addr(row,c)]?.text??'')).filter(Boolean);
    return {...info,ready:true,text:values.join('\n'),address:picked.map(c=>addr(row,c)).join(', '),reason:'Nhấp đúp từng ô chữ nổi trên PDF để sửa.'};
  }
  return overlayCell(snapshot,info,col);
}
function overlayCell(snapshot,info,col){
  const {model:m}=snapshot,{row}=info;
  const address=addr(row,col),cell=m.cells[address]||{};
  const merged=overlayMerge(m,row,col);
  const editable=Boolean(snapshot.editable&&!cell.formula&&!merged);
  const highlightable=Boolean(snapshot.editable&&(!merged||(row===merged.r1&&col===merged.c1)));
  return {...info,col,ready:true,address,text:String(cell.text??cell.raw??''),raw:String(cell.raw??''),editable,highlightable,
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
export function overlayCells(snapshot,pageInfo,settings){
  const prefs=normalizeOverlay(settings),info=overlayContext(snapshot?.model,pageInfo,prefs);
  if(info.reason)return [];
  const cols=info.col===-1
    ?Array.from({length:Math.min(8,snapshot.model.maxCol)},(_,i)=>i+1)
    :info.col===-2
      ?prefs.columns.filter(c=>c<=snapshot.model.maxCol)
      :[info.col];
  return cols.map((col,i)=>{
    const target=overlayCell(snapshot,info,col);
    const point=prefs.positions[col]||{x:prefs.x,y:Math.min(95,prefs.y+(cols.length>1?i*7:0))};
    return {...target,point};
  });
}
export const overlayCaptionHeight=20;

// Preserve the caption space at existing positions and give it back near the top edge.
function captionInset(height){return height>0?overlayCaptionHeight*100/height:0;}
export function overlayTextY(y,height){return y+Math.min(y,captionInset(height));}

// Clamp the group in rendered coordinates, retaining its relative offsets.
export function moveOverlayCells(cells,columns,dx,dy,height=0){
  const group=cells.filter(c=>columns.includes(c.col));
  if(!group.length||!Number.isFinite(dx)||!Number.isFinite(dy))return {};
  const clamp=(v,min,max)=>Math.max(min,Math.min(max,v));
  const inset=captionInset(height), tops=group.map(c=>overlayTextY(c.point.y,height));
  dx=clamp(dx,-Math.min(...group.map(c=>c.point.x)),95-Math.max(...group.map(c=>c.point.x)));
  dy=clamp(dy,-Math.min(...tops),overlayTextY(95,height)-Math.max(...tops));
  return Object.fromEntries(group.map((c,i)=>{
    const top=tops[i]+dy, y=top-Math.min(top/2,inset);
    return [c.col,{x:Math.round((c.point.x+dx)*100)/100,y:Math.round(y*100)/100}];
  }));
}
