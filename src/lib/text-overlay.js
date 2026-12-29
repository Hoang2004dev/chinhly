import {addr} from './grid-model.js';

export const defaultOverlay = Object.freeze({column:0,columns:Object.freeze([]),firstRow:5,size:30,color:'#ff0000',x:4,y:5,imageOpacity:45,textOpacity:100,backgroundEnabled:true,backgroundOpacity:85,labels:true,pageStep:false,followRow:true,dragMode:'cell',anchor:'page',displayMode:'overlay',positions:Object.freeze({})});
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
    labels:v.labels!==false,pageStep:v.pageStep===true,followRow:v.followRow!==false,dragMode:['cell','row','off'].includes(v.dragMode)?v.dragMode:'cell',anchor:v.anchor==='screen'?'screen':'page',displayMode:v.displayMode==='panel'?'panel':'overlay',positions:normalizePositions(v.positions)};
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
  const prefs=normalizeOverlay(settings),row=prefs.firstRow+page-1;
  const col=overlayColumn(m,prefs.column);
  const base={page,total,row,col,ready:false,editable:false,text:'',address:'',warning:'',reason:''};
  if(!m||!page||page>total)return {...base,reason:'Mở cả Excel và PDF để hiển thị chữ.'};
  const count=Math.max(0,m.maxRow-prefs.firstRow+1);
  const warning=count!==total?`Kiểm tra ánh xạ: ${count} dòng theo phạm vi sheet / ${total} trang PDF.`:'';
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
  const merged=(m.merges||[]).some(v=>v.r1<=row&&row<=v.r2&&v.c1<=col&&col<=v.c2);
  const editable=Boolean(snapshot.editable&&!cell.formula&&!merged);
  return {...info,ready:true,address,text:String(cell.text??cell.raw??''),raw:String(cell.raw??''),fill:String(cell.style?.fill||''),editable,
    reason:editable?'':cell.formula?'Ô công thức chỉ xem.':merged?'Ô gộp chỉ xem.':'Excel đang bận hoặc chỉ đọc.',
    workbook:snapshot.workbook,model:m,sheetId:snapshot.sheetId};
}
export function assertOverlayEdit(target,snapshot){
  const m=snapshot?.model;
  if(!target?.editable||!snapshot?.editable||!m||target.workbook!==snapshot.workbook||target.model!==m||target.sheetId!==snapshot.sheetId)
    throw Error('Sheet hoặc trạng thái Excel đã thay đổi. Hãy mở lại ô cần sửa.');
  if(!Number.isInteger(target.row)||!Number.isInteger(target.col)||target.row<1||target.row>m.maxRow||target.col<1||target.col>m.maxCol||target.address!==addr(target.row,target.col))
    throw Error('Địa chỉ ô không hợp lệ.');
  const cell=m.cells[target.address]||{};
  if(cell.formula||(m.merges||[]).some(v=>v.r1<=target.row&&target.row<=v.r2&&v.c1<=target.col&&target.col<=v.c2)||String(cell.raw??'')!==target.raw)
    throw Error('Ô đã thay đổi, là ô công thức hoặc ô gộp. Hãy kiểm tra lại.');
}
export function planOverlayMark(target,snapshot,color){
  assertOverlayEdit(target,snapshot);
  if(color!==''&&!/^#[0-9a-f]{6}$/i.test(String(color)))throw Error('Màu đánh dấu không hợp lệ.');
  const fill=String(snapshot.model.cells[target.address]?.style?.fill||'');
  return {r:target.row,c:target.col,format:{fill:fill.toUpperCase()===String(color).toUpperCase()?'':color}};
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
    out[key]={x:Math.min(100,Math.max(0,p.x)),y:Math.min(100,Math.max(0,p.y))};
  }
  return out;
}
export function overlayCells(snapshot,pageInfo,settings){
  const prefs=normalizeOverlay(settings), root=overlayTarget(snapshot,pageInfo,prefs);
  if(!root.ready)return [];
  const cols=root.col===-1
    ?Array.from({length:Math.min(8,snapshot.model.maxCol)},(_,i)=>i+1)
    :root.col===-2
      ?prefs.columns.filter(c=>c>=1&&c<=snapshot.model.maxCol)
      :[root.col];
  return cols.map((col,i)=>{
    const target=overlayTarget(snapshot,pageInfo,{...prefs,column:col});
    const point=prefs.positions[col]||{x:prefs.x,y:Math.min(100,prefs.y+(cols.length>1?i*7:0))};
    return {...target,point};
  });
}
// Clamp the group as a unit, retaining its relative offsets. `limits[col]` gives the largest
// x/y (percent) that keeps that cell fully inside the page, so cells can reach every corner.
export function moveOverlayCells(cells,columns,dx,dy,limits={}){
  const group=cells.filter(c=>columns.includes(c.col));
  if(!group.length||!Number.isFinite(dx)||!Number.isFinite(dy))return {};
  const clamp=(v,min,max)=>Math.max(min,Math.min(max,v));
  const maxX=c=>Math.min(100,Number.isFinite(limits?.[c.col]?.x)?limits[c.col].x:100);
  const maxY=c=>Math.min(100,Number.isFinite(limits?.[c.col]?.y)?limits[c.col].y:100);
  dx=clamp(dx,-Math.min(...group.map(c=>c.point.x)),Math.min(...group.map(c=>maxX(c)-c.point.x)));
  dy=clamp(dy,-Math.min(...group.map(c=>c.point.y)),Math.min(...group.map(c=>maxY(c)-c.point.y)));
  return Object.fromEntries(group.map(c=>[c.col,{x:Math.round((c.point.x+dx)*100)/100,y:Math.round((c.point.y+dy)*100)/100}]));
}
export function overlayRowTarget(snapshot,pageInfo,settings){
  const m=snapshot?.model, page=pageInfo?.page||0, total=pageInfo?.total||0;
  const prefs=normalizeOverlay(settings);
  if(!m||!page||page>total)return null;
  const row=prefs.firstRow+page-1;
  if(row<1||row>m.maxRow)return null;
  const col=overlayColumn(m,prefs.column);
  let cols=[];
  if(col===-1){
    const last=Math.min(m.maxCol,8);
    cols=Array.from({length:last},(_,i)=>i+1);
  }else if(col===-2){
    cols=prefs.columns.filter(c=>c>=1&&c<=m.maxCol);
  }else if(col>=1&&col<=m.maxCol){
    cols=[col];
  }
  return {sheetId:snapshot.sheetId,row,col,cols};
}
export function overlayFollowColumn(cols,currentCol,maxCol=1){
  const cap=Math.max(1,Number(maxCol)||1);
  const clamped=Math.max(1,Math.min(cap,Number(currentCol)||1));
  if(!Array.isArray(cols)||!cols.length)return clamped;
  if(cols.length===1)return Math.max(1,Math.min(cap,cols[0]));
  return cols.includes(clamped)?clamped:Math.max(1,Math.min(cap,cols[0]));
}
