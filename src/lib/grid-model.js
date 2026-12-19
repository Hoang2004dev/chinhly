export const LEFT = 42, TOP = 24, LIMIT = 50000;
export function letters(col) {
  let s = '';
  for (; col > 0; col = Math.floor((col - 1) / 26)) s = String.fromCharCode(65 + ((col - 1) % 26)) + s;
  return s;
}
export function addr(r, c) { return letters(c) + r; }
export function position(ref) {
  const m = /^([A-Z]+)([1-9]\d*)$/.exec(ref);
  return m ? {r:Number(m[2]), c:[...m[1]].reduce((n,k)=>26*n+k.charCodeAt(0)-64,0)} : null;
}
export function pdfPageFromRow(cells, address) {
  const location = position(String(address ?? '').trim().toUpperCase());
  const numberCell = location && cells?.[addr(location.r, 1)];
  for (const value of [numberCell?.text, numberCell?.raw]) {
    const text = String(value ?? '').trim();
    if (!/^\d+(?:\.0+)?$/.test(text)) continue;
    const page = Number(text);
    if (Number.isSafeInteger(page) && page > 0) return page;
  }
  return null;
}
export function matchCellText(pattern, address, raw, formula, range) {
  if (formula || !raw) return null;
  const value = String(raw);
  pattern.lastIndex = 0;
  if (!pattern.test(value)) return null;
  const cell = position(address);
  return cell && (!range || inside(range, cell.r, cell.c)) ? { ...cell, raw: value } : null;
}
export function folded(s) {
  return s.toLocaleLowerCase('vi').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d');
}
export function sheetMatches(sheets, q) {
  const query = folded(q.trim());
  return sheets.filter(s => folded(s.name).includes(query))
    .sort((a,b) => Number(folded(b.name)===query) - Number(folded(a.name)===query));
}
export function offsets(n, sizes, base, zoom) {
  const a = new Float64Array(n + 1);
  for (let i=1;i<=n;i++) a[i] = a[i-1] + Math.max(0, (sizes?.[i] ?? base) * zoom);
  return a;
}
export function indexAt(a, x) {
  let lo=1,hi=a.length-1;
  while(lo<hi){const m=(lo+hi)>>1;if(a[m]<=x)lo=m+1;else hi=m;}
  return lo;
}
// Row offsets start just below the fixed column headers.
export function scrollTopForRow(offsets, row, currentTop, bodyHeight) {
  const start = offsets[row - 1], end = offsets[row];
  if (start == null || end == null || end <= start || bodyHeight <= 0) return currentTop;
  if (start < currentTop || end - start > bodyHeight) return start;
  return Math.max(currentTop, end - bodyHeight);
}
export const box=(a,b)=>({r1:Math.min(a.r,b.r),r2:Math.max(a.r,b.r),c1:Math.min(a.c,b.c),c2:Math.max(a.c,b.c)});
export function inside(q,r,c){return q && q.r1<=r && r<=q.r2 && q.c1<=c && c<=q.c2;}
export function selectedPoints(region, extras = []) {
  if((region.r2-region.r1+1)*(region.c2-region.c1+1)+extras.length>LIMIT) throw Error('Mỗi thao tác tối đa 50.000 ô.');
  const out=[];
  for(let r=region.r1;r<=region.r2;r++) for(let c=region.c1;c<=region.c2;c++) out.push({r,c});
  return [...out,...extras.filter(p=>!inside(region,p.r,p.c))];
}
export function mergeIndex(merges) {
  let end=0;
  return [...(merges||[])].sort((a,b)=>a.r1-b.r1).map(m=>({m,end:end=Math.max(end,m.r2)}));
}
export function intersectMerges(index,r1,r2,c1,c2) {
  let lo=0, hi=index.length;
  while(lo<hi){let m=(lo+hi)>>1;if(index[m].end<r1)lo=m+1;else hi=m;}
  const result=[];
  for(let i=lo;i<index.length && index[i].m.r1<=r2;i++){
    const m=index[i].m;
    if(m.r2>=r1 && m.c1<=c2 && m.c2>=c1) result.push(m);
  }
  return result;
}
export function expandMergedRange(region, index, rows, cols) {
  let {r1,r2,c1,c2}=region;
  while (true) {
    const matches=intersectMerges(index,r1,r2,c1,c2);
    let grew=false;
    for (const m of matches) {
      const bottom=Math.min(rows,m.r2),right=Math.min(cols,m.c2);
      if (m.r1>=r1 && bottom<=r2 && m.c1>=c1 && right<=c2) continue;
      r1=Math.min(r1,m.r1); r2=Math.max(r2,bottom);
      c1=Math.min(c1,m.c1); c2=Math.max(c2,right);
      grew=true;
    }
    if (!grew) return {r1,r2,c1,c2};
  }
}
function visibleIndices(axis, start, end) {
  const indices = [];
  for (let index = start; index <= end;) {
    if (axis[index] > axis[index-1]) {
      indices.push(index++);
    } else {
      const next = indexAt(axis, axis[index]);
      if (next === index) break;
      index = next;
    }
  }
  return indices;
}

export function visibleCells(xs,ys,merges,sx,sy,w,h,cache){
  if(!w||!h)return {cells:[],rows:[],cols:[]};
  const r1=indexAt(ys,sy),c1=indexAt(xs,sx);
  const r2=Math.min(ys.length-1,indexAt(ys,sy+h)+1),c2=Math.min(xs.length-1,indexAt(xs,sx+w)+1);
  if(cache&&cache.xs===xs&&cache.ys===ys&&cache.merges===merges&&
      cache.r1===r1&&cache.r2===r2&&cache.c1===c1&&cache.c2===c2)return cache.view;
  const rows=visibleIndices(ys,r1,r2),cols=visibleIndices(xs,c1,c2),cells=[];
  const merged=intersectMerges(merges,r1,r2,c1,c2);
  const covered=merged.length?new Set():null;
  const stride=xs.length;
  for(const m of merged){
    cells.push({r:m.r1,c:m.c1,r2:m.r2,c2:m.c2});
    for(const r of rows)if(r>=m.r1&&r<=m.r2)
      for(const c of cols)if(c>=m.c1&&c<=m.c2)covered.add(r*stride+c);
  }
  for(const r of rows)for(const c of cols)if(!covered?.has(r*stride+c))cells.push({r,c,r2:r,c2:c});
  const view={cells,rows,cols};
  if(cache)Object.assign(cache,{xs,ys,merges,r1,r2,c1,c2,view});
  return view;
}
export function toTSV(matrix) {
 return matrix.map(row=>row.map(v=>/[\t\r\n"]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v).join('\t')).join('\n');
}
export function fromTSV(text) {
 const rows=[];let row=[],value='',quoted=false,ended=false,count=0;
 const push=()=>{if(++count>LIMIT)throw Error('Vùng dán vượt 50.000 ô.');row.push(value);value='';};
 for(let i=0;i<text.length;i++){
   const ch=text[i];ended=false;
   if(quoted){if(ch==='"'){if(text[i+1]==='"'){value+='"';i++;}else quoted=false;}else value+=ch;}
   else if(ch==='"'&&!value)quoted=true;
   else if(ch==='\t')push();
   else if(ch==='\r'||ch==='\n'){if(ch==='\r'&&text[i+1]==='\n')i++;push();rows.push(row);row=[];ended=true;}
   else value+=ch;
 }
 if(quoted)throw Error('Dữ liệu có dấu ngoặc kép chưa đóng.');
 if(!ended){push();rows.push(row);}
 return rows;
}
export function fillPlan(model, source, end, series) {
 const height=source.r2-source.r1+1, width=source.c2-source.c1+1;
 if(Math.max(0,end-source.r2)*width>LIMIT)throw Error('Mỗi thao tác tối đa 50.000 ô.');
 const out=[];
 for(let c=source.c1;c<=source.c2;c++){
   const raw=r=>String(model.cells[addr(r,c)]?.raw??'');
   const x=raw(source.r1),y=raw(source.r2);
   const seq=series&&height===2&&/^\d{1,15}$/.test(x)&&/^\d{1,15}$/.test(y);
   for(let r=source.r2+1;r<=end;r++){
     const n=seq?BigInt(y)+(BigInt(y)-BigInt(x))*BigInt(r-source.r2):0n;
     let value=seq?(n<0n?'-':'')+(n<0n?-n:n).toString().padStart(/^0\d/.test(x)||/^0\d/.test(y)?Math.max(x.length,y.length):1,'0'):raw(source.r1+(r-source.r2-1)%height);
     out.push({r,c,value});
   }
 }
 return out;
}
