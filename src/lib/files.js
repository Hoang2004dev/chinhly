// Desktop IPC only. File paths, Service Account keys and write capabilities stay in Rust.
import {invoke} from '@tauri-apps/api/core';
export async function choose(kind){
  if(kind!=='excel'&&kind!=='pdf')throw Error('Loại tệp không hợp lệ.');
  return invoke('select_'+kind);
}
export async function readExcel(id){return new Uint8Array(await invoke('read_excel',{id}));}
export async function readRange(id,start,end){return new Uint8Array(await invoke('read_pdf_range',{id,start,end}));}
export async function saveExcel(file,bytes,copy){return invoke('save_excel',bytes,{headers:{'x-document-id':file.id,'x-save-copy':copy?'1':'0'}});}
export async function saveExcelForce(file,bytes){return invoke('save_excel',bytes,{headers:{'x-document-id':file.id,'x-save-copy':'0','x-force-overwrite':'1'}});}
export async function closeFile(file){
  if(!file)return;
  if(file.kind==='google'){if(file.sessionId)await invoke('gsheet_close',{sessionId:file.sessionId});return;}
  await invoke('close_document',{id:file.id});
}
export async function reopen(file){return invoke('reopen_document',{id:file.id});}
export async function rememberDocument(file){return invoke('remember_document',{id:file.id});}
export async function restoreDocuments(){return invoke('restore_documents');}
export async function selectPdfFolder(activePdfId=null){return invoke('select_pdf_folder',{activePdfId});}
export async function refreshPdfFolder(activePdfId=null){return invoke('refresh_pdf_folder',{activePdfId});}
export async function openPdfParentFolder(activePdfId){return invoke('open_pdf_parent_folder',{activePdfId});}
export async function openPdfEntry(entryId){return invoke('open_pdf_entry',{entryId});}
export async function selectExcelFolder(activeExcelId=null){return invoke('select_excel_folder',{activeExcelId});}
export async function refreshExcelFolder(activeExcelId=null){return invoke('refresh_excel_folder',{activeExcelId});}
export async function openExcelParentFolder(activeExcelId){return invoke('open_excel_parent_folder',{activeExcelId});}
export async function openExcelEntry(entryId){return invoke('open_excel_entry',{entryId});}

export async function gsheetAuthStatus(){return invoke('gsheet_auth_status');}
export async function gsheetSelectServiceAccount(){return invoke('gsheet_select_service_account');}
export async function gsheetRecentList(){return invoke('gsheet_recent_list');}
export async function gsheetOpen(urlOrId,gid=null,rememberActive=true){return invoke('gsheet_open',{urlOrId,gid,rememberActive});}
export async function gsheetRememberActive(sessionId,activeGid=null){return invoke('gsheet_remember_active',{sessionId,activeGid});}
export async function gsheetReopen(sessionId,activeGid=null){return invoke('gsheet_reopen',{sessionId,activeGid});}
export async function gsheetClose(sessionId){if(sessionId)await invoke('gsheet_close',{sessionId});}
export async function gsheetRememberTab(spreadsheetId,gid){if(spreadsheetId&&Number.isInteger(gid))await invoke('gsheet_remember_tab',{spreadsheetId,gid});}
export async function gsheetReadSheet(sessionId,gid){return invoke('gsheet_read_sheet',{sessionId,gid});}
export async function gsheetRefreshMeta(sessionId){return invoke('gsheet_refresh_meta',{sessionId});}
export async function gsheetSave(sessionId,ops){return invoke('gsheet_save',{sessionId,ops});}
export async function gsheetFormatCatalogMany(sessionId,sheetIds,options=false){
  const opts=typeof options==='boolean'?{blackText:options}:(options||{});
  return invoke('gsheet_format_catalog_many',{
    sessionId,
    sheetIds,
    blackText:opts.blackText===true,
    whiteBackground:opts.whiteBackground===true,
    clearNotes:opts.clearNotes===true,
    extraCols:opts.extraCols||null
  });
}
export async function gsheetRenumberSttMany(sessionId,sheetIds){return invoke('gsheet_renumber_stt_many',{sessionId,sheetIds});}
export async function gsheetSetColumnsVisibleMany(sessionId,sheetIds,cols,visible){return invoke('gsheet_set_columns_visible_many',{sessionId,sheetIds,cols,visible});}
export async function gsheetSetTabColorsMany(sessionId,sheetIds,color){return invoke('gsheet_set_tab_colors_many',{sessionId,sheetIds,color});}
export async function gsheetListTargetTabs(targetUrlOrId){return invoke('gsheet_list_target_tabs',{targetUrlOrId});}
export async function gsheetPushSheets(targetUrlOrId,sheets,overwrite=false,catalogFormat=false){
  return invoke('gsheet_push_sheets',{targetUrlOrId,sheets,overwrite,catalogFormat});
}
export async function gsheetSaveCopy(suggestedName,bytes){
  return invoke('gsheet_save_copy',bytes,{headers:{'x-suggested-name':encodeURIComponent(suggestedName||'google_sheets')}});
}
export async function gsheetExportPdf(sessionId,gid){return new Uint8Array(await invoke('gsheet_export_pdf',{sessionId,gid}));}
export async function beginLocalPdfExport(){return invoke('begin_local_pdf_export');}
export async function cancelLocalPdfExport(jobId){return invoke('cancel_local_pdf_export',{jobId});}
export async function finishLocalPdfExport(jobId){return invoke('finish_local_pdf_export',{jobId});}
export async function exportLocalPdfSheets(documentId,jobId,sheetNames,concurrency=2){return new Uint8Array(await invoke('export_local_pdf_sheets',{documentId,jobId,sheetNames,concurrency}));}
export async function saveDuplexPdf(bytes){return invoke('save_duplex_pdf',bytes);}
export async function gsheetListComments(sessionId){return invoke('gsheet_list_comments',{sessionId});}
export async function gsheetAddComment(sessionId,content,sheetName='',cellAddr='',quotedText=''){
  return invoke('gsheet_add_comment',{sessionId,content,sheetName,cellAddr,quotedText});
}
export async function gsheetReplyComment(sessionId,commentId,content='',action=''){
  return invoke('gsheet_reply_comment',{sessionId,commentId,content,action});
}
export async function gsheetDeleteComment(sessionId,commentId){
  return invoke('gsheet_delete_comment',{sessionId,commentId});
}
export async function readDailyReportLog(){return invoke('read_daily_report_log');}
export async function writeDailyReportLog(text){return invoke('write_daily_report_log',{text});}
export async function selectDailyReportLog(createNew=false){return invoke('select_daily_report_log',{createNew});}
export async function importDailyReportLog(){return invoke('import_daily_report_log');}
