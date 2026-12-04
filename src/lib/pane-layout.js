// One source of truth for visible panes. A workspace always has at least one.
export const paneKinds=['excel','pdf'];
export function normalizePaneMode(value){return ['both',...paneKinds].includes(value)?value:'both';}
export function paneVisible(mode,kind){return paneKinds.includes(kind)&&(normalizePaneMode(mode)==='both'||mode===kind);}
export function showPaneMode(mode,kind){return paneKinds.includes(kind)&&!paneVisible(mode,kind)?'both':normalizePaneMode(mode);}
export function hidePaneMode(mode,kind){return normalizePaneMode(mode)==='both'&&paneKinds.includes(kind)?(kind==='excel'?'pdf':'excel'):normalizePaneMode(mode);}
export function paneColumn(mode,kind,swapped=false){
  if(normalizePaneMode(mode)!=='both')return '1';
  return (kind==='excel')!==Boolean(swapped)?'1':'3';
}
export function paneSize(rect,previous={width:600,height:600}){
  return rect&&Number.isFinite(rect.width)&&rect.width>0&&Number.isFinite(rect.height)&&rect.height>0
    ?{width:rect.width,height:rect.height}:previous;
}
