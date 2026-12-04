import {letters, position, toTSV} from './grid-model.js';

// Copy is read-only. The per-operation limit on editing cells does not apply here.
export function rangeTSV(cells, rect, wholeSheet=false) {
  const {r1,c1,r2,c2}=rect;
  const width=c2-c1+1, height=r2-r1+1;
  const value=cell=>String(cell?.raw??'');
  if(!wholeSheet && width*height<=50000) {
    const columns=Array.from({length:width},(_,i)=>letters(c1+i));
    return toTSV(Array.from({length:height},(_,i)=>columns.map(col=>value(cells[col+(r1+i)]))));
  }
  // Sparse worksheets may declare hundreds of unused formatted rows or columns.
  // Keep A1, interior blanks and all nonempty values, without materialising the grid.
  let bottom=wholeSheet?r1:r2, right=wholeSheet?c1:c2;
  const rows=new Map();
  for(const ref in cells) {
    const text=value(cells[ref]);
    if(!text)continue;
    const p=position(ref);
    if(!p||p.r<r1||p.r>r2||p.c<c1||p.c>c2)continue;
    const row=rows.get(p.r)??[];
    row[p.c-c1]=text;
    rows.set(p.r,row);
    bottom=Math.max(p.r,bottom);
    right=Math.max(p.c,right);
  }
  const blank='\t'.repeat(right-c1);
  const lines=[];
  for(let r=r1;r<=bottom;r++){
    const row=rows.get(r);
    if(!row){lines.push(blank);continue;}
    row.length=right-c1+1;
    lines.push(toTSV([row]));
  }
  return lines.join('\n');
}
