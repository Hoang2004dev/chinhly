// Desktop IPC only. File paths and write capabilities stay in Rust.
import {invoke} from '@tauri-apps/api/core';
import {listen} from '@tauri-apps/api/event';
import {unpackPdfParts} from './duplex-print.js';
export async function choose(kind){
  if(kind!=='excel'&&kind!=='pdf')throw Error('Loại tệp không hợp lệ.');
  return invoke('select_'+kind);
}
export async function readExcel(id){return new Uint8Array(await invoke('read_excel',{id}));}
// Các file Excel chờ đẩy lên Google Sheet: [{id,name,size}], hoặc null nếu người dùng hủy.
export async function selectExcelBatch(folder){return invoke('select_excel_batch',{folder});}
export async function readExcelBatchFile(id){return new Uint8Array(await invoke('read_excel_batch_file',{id}));}
export async function readRange(id,start,end){return new Uint8Array(await invoke('read_pdf_range',{id,start,end}));}
export async function saveExcel(file,bytes,copy){return invoke('save_excel',bytes,{headers:{'x-document-id':file.id,'x-save-copy':copy?'1':'0'}});}
export async function closeFile(file){if(file)await invoke('close_document',{id:file.id});}
export async function reopen(file){return invoke('reopen_document',{id:file.id});}
export async function rememberDocument(file){return invoke('remember_document',{id:file.id});}
export async function forgetDocument(kind){
  if(kind!=='excel'&&kind!=='pdf')throw Error('Loại tệp không hợp lệ.');
  return invoke('forget_document',{kind});
}
export async function restoreDocuments(){return invoke('restore_documents');}
export async function selectPdfFolder(activePdfId=null){return invoke('select_pdf_folder',{activePdfId});}
export async function refreshPdfFolder(activePdfId=null){return invoke('refresh_pdf_folder',{activePdfId});}
export async function openPdfEntry(entryId){return invoke('open_pdf_entry',{entryId});}
export async function savePdfProgress(entryId,{lastPage,totalPages,done}={}){
  return invoke('save_pdf_progress',{
    entryId,
    lastPage:lastPage??null,
    totalPages:totalPages??null,
    done:typeof done==='boolean'?done:null
  });
}
function utf8ToBase64(text){
  const bytes=new TextEncoder().encode(text);
  let bin='';
  for(const b of bytes)bin+=String.fromCharCode(b);
  return btoa(bin);
}
export async function exportLocalExcelPdfs(docId,sheetNames,overrideBytes=null,onProgress=()=>{},concurrency=4){
  const unlisten=await listen('local-duplex-progress',ev=>{
    if(ev?.payload)onProgress(ev.payload);
  });
  try{
    const body=overrideBytes instanceof Uint8Array?overrideBytes:new Uint8Array(0);
    const data=await invoke('export_local_excel_pdfs',body,{
      headers:{
        'x-document-id':String(docId||''),
        'x-sheet-names':utf8ToBase64(JSON.stringify(sheetNames)),
        'x-concurrency':String(Math.max(1,Math.min(4,Number(concurrency)||4))),
      },
    });
    return unpackPdfParts(data,sheetNames);
  }finally{
    unlisten();
  }
}
export async function cancelLocalExcelPdf(){
  return invoke('cancel_local_excel_pdf');
}
