export function planRedAuditComments(target, sheet, existing = []) {
  const grouped=new Map(), jobs=[];
  let skipped=0;
  for(const issue of target.issues||[]){
    if(!issue.address||!issue.message)continue;
    const messages=grouped.get(issue.address)||new Set();messages.add(issue.message);grouped.set(issue.address,messages);
  }
  for(const [cell,messages] of grouped){
    const fill=String(sheet.cells?.[cell]?.style?.fill||'').toLowerCase();
    const content=[...messages].join('\n');
    if(!['#ff0000','#ea3323'].includes(fill)||existing.some(c=>(c.sheetId===target.sheetId||c.sheet===target.sheetName)&&c.cell===cell&&c.text===content)){skipped++;continue;}
    jobs.push({sheetId:target.sheetId,sheet:target.sheetName,cell,content});
  }
  return {jobs,skipped};
}
