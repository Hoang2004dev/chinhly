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

export const allPaneKinds=['excel','pdf','manager'];

export function normalizeWorkspaceLayout(saved={}){
  const paneMode=normalizePaneMode(saved?.paneMode);
  const managerVisible=saved?.managerVisible===true;
  const showCompare=saved?.showCompare!==false||!managerVisible;
  return {paneMode,showCompare,managerVisible};
}

export function activeWorkspacePanes(layout,swapped=false){
  const {paneMode,showCompare,managerVisible}=normalizeWorkspaceLayout(layout);
  const panes=[];
  if(showCompare){
    for(const kind of (swapped?['pdf','excel']:['excel','pdf'])){
      if(paneVisible(paneMode,kind))panes.push(kind);
    }
  }
  if(managerVisible)panes.push('manager');
  return panes.length?panes:['excel','pdf'];
}

export function toggleWorkspacePane(layout,kind){
  const cur=normalizeWorkspaceLayout(layout);
  if(kind==='manager'){
    if(cur.managerVisible&&!cur.showCompare)return {paneMode:cur.paneMode,showCompare:true,managerVisible:false};
    return {...cur,managerVisible:!cur.managerVisible};
  }
  if(!paneKinds.includes(kind))return cur;
  if(!cur.showCompare){
    return {paneMode:kind,showCompare:true,managerVisible:cur.managerVisible};
  }
  if(paneVisible(cur.paneMode,kind)){
    if(cur.paneMode==='both'){
      return {paneMode:hidePaneMode('both',kind),showCompare:true,managerVisible:cur.managerVisible};
    }
    if(cur.managerVisible){
      return {paneMode:cur.paneMode,showCompare:false,managerVisible:true};
    }
    return cur;
  }
  return {paneMode:showPaneMode(cur.paneMode,kind),showCompare:true,managerVisible:cur.managerVisible};
}

export function revealWorkspacePane(layout,kind){
  const cur=normalizeWorkspaceLayout(layout);
  if(kind==='manager')return {...cur,managerVisible:true};
  if(!paneKinds.includes(kind))return cur;
  if(!cur.showCompare)return {...cur,showCompare:true,paneMode:kind};
  return {...cur,showCompare:true,paneMode:showPaneMode(cur.paneMode,kind)};
}

export function paneGridColumns(panes,split=50,managerSplit=45){
  if(panes.length<=1)return 'minmax(0,1fr)';
  const clampedSplit=Math.max(18,Math.min(82,Number(split)||50));
  const clampedMgr=Math.max(22,Math.min(75,Number(managerSplit)||45));
  if(panes.length===2){
    if(panes[1]==='manager')return `${100-clampedMgr}fr 7px ${clampedMgr}fr`;
    return `${clampedSplit}fr 7px ${100-clampedSplit}fr`;
  }
  const compareShare=100-clampedMgr;
  const first=(compareShare*clampedSplit)/100;
  const second=compareShare-first;
  return `${first}fr 7px ${second}fr 7px ${clampedMgr}fr`;
}

export function workspacePaneColumn(panes,kind){
  const idx=panes.indexOf(kind);
  return idx>=0?String(idx*2+1):'1';
}
