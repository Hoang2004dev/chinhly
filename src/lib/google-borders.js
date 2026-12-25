// Accept only known border styles and numeric color components from Sheets.
export function googleBorders(borders) {
  if (!borders || typeof borders!=='object') return '';
  const css=[];
  for(const side of ['top','right','bottom','left']) {
    const edge=borders[side];if(!edge || edge.style==='NONE')continue;
    const known={SOLID:['solid',1],SOLID_MEDIUM:['solid',2],SOLID_THICK:['solid',3],DOTTED:['dotted',1],DASHED:['dashed',1],DOUBLE:['double',3]}[edge.style];
    if(!known)continue;
    const c=edge.colorStyle?.rgbColor||edge.color||{};
    const channel=x=>Math.round(Math.min(1,Math.max(0,Number.isFinite(x)?x:0))*255);
    css.push(`border-${side}:${known[1]}px ${known[0]} rgb(${channel(c.red)},${channel(c.green)},${channel(c.blue)});`);
  }
  return css.join('');
}
