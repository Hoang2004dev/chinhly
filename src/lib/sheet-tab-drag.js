// Convert a gap in the original tab list into the moved sheet's final index.
export function sheetDropIndex(from,gap,count){
  if(!Number.isInteger(from)||!Number.isInteger(gap)||!Number.isInteger(count)||from<0||from>=count||gap<0||gap>count)return -1;
  return gap>from?gap-1:gap;
}
