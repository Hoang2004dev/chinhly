import {isSkippedCatalogSheet,selectCatalogSheetRange} from './catalog-audit.js';
import {colorType} from './duplex-print.js';

export function selectAuditTargets(sheets,options={}){
  const {scope='current',selectedIds=[],color='all'}=options;
  const selected=new Set(selectedIds);
  let targets=scope==='selected'
    ?sheets.filter(s=>!isSkippedCatalogSheet(s.name)&&selected.has(s.id))
    :selectCatalogSheetRange(sheets,options);
  if(scope!=='current'&&color!=='all')targets=targets.filter(s=>colorType(s.color)===color);
  return targets;
}
