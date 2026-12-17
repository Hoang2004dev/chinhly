// Desktop IPC only. File paths and write capabilities stay in Rust.
import {invoke} from '@tauri-apps/api/core';
export async function choose(kind){
  if(kind!=='excel'&&kind!=='pdf')throw Error('Loại tệp không hợp lệ.');
  return invoke('select_'+kind);
}
export async function readExcel(id){return new Uint8Array(await invoke('read_excel',{id}));}
export async function readRange(id,start,end){return new Uint8Array(await invoke('read_pdf_range',{id,start,end}));}
export async function saveExcel(file,bytes,copy){return invoke('save_excel',bytes,{headers:{'x-document-id':file.id,'x-save-copy':copy?'1':'0'}});}
export async function closeFile(file){if(file)await invoke('close_document',{id:file.id});}
export async function reopen(file){return invoke('reopen_document',{id:file.id});}
export async function rememberDocument(file){return invoke('remember_document',{id:file.id});}
export async function restoreDocuments(){return invoke('restore_documents');}
export async function selectPdfFolder(activePdfId=null,useActiveFolder=false){return invoke('select_pdf_folder',{activePdfId,useActiveFolder});}
export async function refreshPdfFolder(activePdfId=null){return invoke('refresh_pdf_folder',{activePdfId});}
export async function openPdfEntry(entryId){return invoke('open_pdf_entry',{entryId});}
export async function stepPdfFile(file,forward){return invoke('step_pdf_file',{id:file.id,forward});}
export async function openPairedDocument(file,current){return invoke('open_paired_document',{id:file.id,currentId:current?.id??null});}
