// Load the remembered table (local Excel or Google Sheet) and PDF independently:
// a missing or offline resource must never stop the other pane from opening.
export async function loadRememberedDocuments({restore,load,close,onPdfFolder,onExcelFolder,googleTimeoutMs=6000,restoreTimeoutMs=6000}){
  let expired=false,restoreTimer;
  const pending=Promise.resolve().then(restore);
  pending.then(saved=>{
    if(expired)for(const file of [saved?.excel,saved?.pdf])if(file)Promise.resolve().then(()=>close(file)).catch(()=>{});
  }).catch(()=>{});
  const timeout=new Promise((_,reject)=>{restoreTimer=setTimeout(()=>{
    expired=true;reject(Error('Danh sách tệp lần trước phản hồi quá lâu.'));
  },restoreTimeoutMs);});
  let saved;
  try{saved=await Promise.race([pending,timeout]);}finally{clearTimeout(restoreTimer);}
  const loaded=[],warnings=[...(saved.warnings||[])];
  if(saved.googleSheet&&!saved.excel){
    const gs=saved.googleSheet;
    const controller=new AbortController();
    let timer;
    try{
      const timeout=new Promise((_,reject)=>{timer=setTimeout(()=>{
        controller.abort();reject(Error('Khôi phục quá lâu; hãy mở lại Sheets khi cần.'));
      },googleTimeoutMs);});
      await Promise.race([load('google',gs,{signal:controller.signal,onReady:()=>clearTimeout(timer)}),timeout]);
      loaded.push('google');
    }
    catch(e){
      warnings.push('Không mở lại được Google Sheets '+(gs.title||gs.spreadsheetId||'đã nhớ')+': '+String(e?.message||e));
    }
    finally{clearTimeout(timer);}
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
