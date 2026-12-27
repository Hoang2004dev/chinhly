export function editorMove(key,shift,enterDown){
  return key==='Tab'?[0,shift?-1:1]:key==='Enter'&&enterDown?[shift?-1:1,0]:[0,0];
}
export function dragSize(kind,start,delta,scale){
  return Math.round(Math.max(kind==='rows'?8:12,Math.min(kind==='rows'?545:1785,start+delta/Math.max(.01,scale))));
}

export function isColHidden(widths,c){
  return widths?.[c]===0;
}

export function hiddenColSpans(nc,widths){
  const spans=[];
  let start=0;
  for(let c=1;c<=nc;c++){
    if(isColHidden(widths,c)){
      if(!start)start=c;
    }else if(start){
      spans.push({start,end:c-1});
      start=0;
    }
  }
  if(start)spans.push({start,end:nc});
  return spans;
}

export function allHiddenCols(nc,widths){
  const out=[];
  for(let c=1;c<=nc;c++)if(isColHidden(widths,c))out.push(c);
  return out;
}

export function adjacentHiddenCols(nc,widths,c1,c2){
  const lo=Math.max(1,Math.min(c1,c2)), hi=Math.min(nc,Math.max(c1,c2));
  const out=new Set();
  for(let c=lo;c<=hi;c++)if(isColHidden(widths,c))out.add(c);
  for(let c=lo-1;c>=1&&isColHidden(widths,c);c--)out.add(c);
  for(let c=hi+1;c<=nc&&isColHidden(widths,c);c++)out.add(c);
  return [...out].sort((a,b)=>a-b);
}

export function canHideCols(nc,widths,cols){
  const toHide=new Set(cols);
  let visible=0;
  for(let c=1;c<=nc;c++){
    if(!isColHidden(widths,c)&&!toHide.has(c))visible++;
  }
  return visible>=1;
}

export function visibleColStep(nc,widths,from,dir){
  const step=Math.sign(dir);
  if(!step)return from;
  for(let c=from+step;c>=1&&c<=nc;c+=step){
    if(!isColHidden(widths,c))return c;
  }
  return from;
}

export function firstVisibleCol(nc,widths,preferred=1){
  const start=Math.max(1,Math.min(nc,preferred));
  if(!isColHidden(widths,start))return start;
  for(let c=start+1;c<=nc;c++)if(!isColHidden(widths,c))return c;
  for(let c=start-1;c>=1;c--)if(!isColHidden(widths,c))return c;
  return start;
}

export function moveAxisIndex(n,start,count,dest){
  const end=start+count-1;
  if(dest>end){
    if(n>=start&&n<=end)return n+(dest-1-end);
    if(n>end&&n<dest)return n-count;
    return n;
  }
  if(n>=dest&&n<start)return n+count;
  if(n>=start&&n<=end)return n-(start-dest);
  return n;
}

export function movedSelectionRange(start,count,dest){
  const end=start+count-1;
  if(dest>end)return {start:dest-count,end:dest-1};
  if(dest<start)return {start:dest,end:dest+count-1};
  return {start,end};
}

export function dropIndexForOffset(axisOffsets,pos,start,count,max){
  let dest=max+1;
  for(let i=1;i<=max;i++){
    const a=axisOffsets[i-1], b=axisOffsets[i];
    if(b<=a)continue;
    if(pos<(a+b)/2){dest=i;break;}
  }
  const edge=axisOffsets[Math.min(max,dest-1)];
  const startEdge=axisOffsets[Math.max(0,start-1)];
  const endEdge=axisOffsets[Math.min(max,start+count-1)];
  const noop=(dest>=start&&dest<=start+count)||Math.abs(edge-startEdge)<0.5||Math.abs(edge-endEdge)<0.5;
  return {dest,noop,edge};
}
