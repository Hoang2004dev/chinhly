// Load the remembered table (local Excel or Google Sheet) and PDF independently:
// a missing or offline resource must never stop the other pane from opening.
export async function loadRememberedDocuments({restore,load,close,onPdfFolder,onExcelFolder}){
  const saved=await restore(),loaded=[],warnings=[...(saved.warnings||[])];
  if(saved.googleSheet&&!saved.excel){
    const gs=saved.googleSheet;
    try{await load('google',gs);loaded.push('google');}
    catch(e){
      warnings.push('Không mở lại được Google Sheets '+(gs.title||gs.spreadsheetId||'đã nhớ')+': '+String(e?.message||e));
    }
  }
  for(const kind of ['excel','pdf']){
    const file=saved[kind];
    if(!file)continue;
    try{await load(kind,file);loaded.push(kind);}
    catch(e){
      await close(file).catch(()=>{});
      warnings.push('Không mở lại được '+file.name+': '+String(e?.message||e));
    }
  }
  if(onPdfFolder&&saved.pdfFolder){
    onPdfFolder({
      ...saved.pdfFolder,
      activeEntryId:loaded.includes('pdf')?(saved.pdfFolder.activeEntryId||null):null
    });
  }
  if(onExcelFolder&&saved.excelFolder){
    onExcelFolder({
      ...saved.excelFolder,
      activeEntryId:loaded.includes('excel')?(saved.excelFolder.activeEntryId||null):null
    });
  }
  return {loaded,warnings};
}
