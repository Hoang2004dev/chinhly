export function editorMove(key,shift,enterDown){
  return key==='Tab'?[0,shift?-1:1]:key==='Enter'&&enterDown?[shift?-1:1,0]:[0,0];
}
export function dragSize(kind,start,delta,scale){
  return Math.round(Math.max(kind==='rows'?8:12,Math.min(kind==='rows'?545:1785,start+delta/Math.max(.01,scale))));
}
