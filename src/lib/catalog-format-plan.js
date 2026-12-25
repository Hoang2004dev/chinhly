const WIDTHS=[46,140,100,310,110,75,70];
const namePattern=/^\s*\d+[A-Za-z]?(?:[-.,_]\d+[A-Za-z]?)*(?:\s*\([^)]*\))?\s*$/u;
export function isCatalogCodeTab(name){return namePattern.test(String(name||''));}
function position(address){const m=/^([A-Z]+)([1-9]\d*)$/.exec(address);if(!m)return null;let col=0;for(const x of m[1])col=col*26+x.charCodeAt(0)-64;return {row:Number(m[2]),col};}
function populated(cell){return Boolean(cell && (cell.formula || cell.note || String(cell.raw??cell.text??'')!==''));}
export function catalogFormatPlan(sheet,{explicit=false,comments=[]}={}){
 if(!sheet||!sheet.cells)throw Error('Không có dữ liệu trang tính.');
 if(!explicit&&!isCatalogCodeTab(sheet.name))return {skipped:true,reason:'Tên tab không phải mục lục.',merges:[],warnings:[]};
 const commentCells=new Set(comments.map(c=>String(c.cell||'').toUpperCase()));
 let lastRow=4;
 for(const [address,cell] of Object.entries(sheet.cells)){const pos=position(address);if(pos && populated(cell))lastRow=Math.max(lastRow,pos.row);}
 const merges=[],warnings=[];
 for(let row=1;row<=3;row++){
  const overlaps=(sheet.merges||[]).filter(m=>m.r1<=row&&m.r2>=row&&m.c1<=7&&m.c2>=1);
  if(overlaps.some(m=>m.r1===row&&m.r2===row&&m.c1===1&&m.c2===7)&&overlaps.length===1)continue;
  let reason=overlaps.length?'vùng gộp chồng lấn':'';
  for(let col=2;col<=7&&!reason;col++){const address=String.fromCharCode(64+col)+row;if(populated(sheet.cells[address])||commentCells.has(address))reason='ô '+address+' có dữ liệu hoặc ghi chú';}
  if(reason)warnings.push('Không gộp A'+row+':G'+row+' vì '+reason+'.');
  else merges.push({r1:row,c1:1,r2:row,c2:7});
 }
 return {skipped:false,lastRow,widths:WIDTHS.slice(),merges,warnings,header:{font:'Times New Roman',size:15,bold:true,align:'center',valign:'center'},body:{font:'Times New Roman',size:15,bold:false,align:'center',valign:'center',wrap:true}};
}
