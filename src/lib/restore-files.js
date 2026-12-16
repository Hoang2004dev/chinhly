// Load the two remembered documents independently: a missing or invalid file must
// never stop the other pane from opening, or leave its failed native handle open.
export async function loadRememberedDocuments({restore,load,close,onPdfFolder}){
  const saved=await restore(),loaded=[],warnings=[...(saved.warnings||[])];
  const results=await Promise.all(['excel','pdf'].map(async kind=>{
    const file=saved[kind];
    if(!file)return null;
    try{await load(kind,file);return {kind};}
    catch(e){
      await close(file).catch(()=>{});
      return {warning:'Không mở lại được '+file.name+': '+String(e?.message||e)};
    }
  }));
  for(const result of results){
    if(result?.kind)loaded.push(result.kind);
    else if(result?.warning)warnings.push(result.warning);
  }
  if(onPdfFolder&&saved.pdfFolder){
    onPdfFolder({
      ...saved.pdfFolder,
      activeEntryId:loaded.includes('pdf')?(saved.pdfFolder.activeEntryId||null):null
    });
  }
  return {loaded,warnings};
}

const sheetStorageKey = workbookKey => `doi-chieu.excel-sheet.v1.${workbookKey}`;

export function workbookStartSheet(info, workbookKey, storage){
  let remembered;
  if(workbookKey)try{remembered=JSON.parse((storage??globalThis.localStorage).getItem(sheetStorageKey(workbookKey)));}catch{}
  const byName=info.sheets.find(sheet=>sheet.name===remembered?.name);
  const byId=info.sheets.find(sheet=>sheet.id===remembered?.id);
  return byName?.id||byId?.id||info.active||info.sheets[0]?.id;
}

export function rememberWorkbookSheet(workbookKey, id, name, storage){
  if(!workbookKey)return;
  try{(storage??globalThis.localStorage).setItem(sheetStorageKey(workbookKey),JSON.stringify({id,name}));}catch{}
}
