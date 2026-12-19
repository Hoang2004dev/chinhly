// Desktop IPC for Google Sheets API v4 (all HTTP stays in Rust).
import { invoke } from '@tauri-apps/api/core';

export async function googleAuthStatus() {
  return invoke('google_auth_status');
}

export async function googleSaveServiceAccountConfig(rawInput) {
  return invoke('google_save_service_account_config', { rawInput });
}

export async function gsheetOpen(url) {
  return invoke('gsheet_open', { url });
}

export async function gsheetReadSheet(spreadsheetId, sheetId, sheetTitle) {
  return invoke('gsheet_read_sheet', { spreadsheetId, sheetId, sheetTitle });
}

export async function gsheetPollSheet(spreadsheetId, sheetTitle) {
  return invoke('gsheet_poll_sheet', { spreadsheetId, sheetTitle });
}

export async function gsheetUpdateCells(spreadsheetId, sheetTitle, changes) {
  return invoke('gsheet_update_cells', { spreadsheetId, sheetTitle, changes });
}

export function gsheetGridUpdate(spreadsheetId, sheetId, operations) {
  return invoke('gsheet_grid_update', { spreadsheetId, sheetId, operations });
}

export async function gsheetSheetAction(spreadsheetId, sheetId, action, value, targetSheetId = null) {
  return invoke('gsheet_sheet_action', { spreadsheetId, sheetId, action, value, targetSheetId });
}

export async function gsheetManagerMetadata(spreadsheetId, includeMerges = false) {
  return invoke('gsheet_manager_metadata', { spreadsheetId, includeMerges });
}

export async function gsheetManagerValuesGet(spreadsheetId, ranges, render = 'FORMULA') {
  return invoke('gsheet_manager_values_get', { spreadsheetId, ranges, render });
}

export async function gsheetManagerValuesFilter(spreadsheetId, filters, majorDimension = 'COLUMNS', render = 'FORMATTED_VALUE') {
  return invoke('gsheet_manager_values_filter', { spreadsheetId, filters, majorDimension, render });
}

export async function gsheetManagerGridGet(spreadsheetId, ranges, fields) {
  return invoke('gsheet_manager_grid_get', { spreadsheetId, ranges, fields });
}

export async function gsheetManagerBatchUpdate(spreadsheetId, requests) {
  return invoke('gsheet_manager_batch_update', { spreadsheetId, requests });
}

export async function gsheetManagerExportXlsx(spreadsheetId, defaultName) {
  return invoke('gsheet_manager_export_xlsx', { spreadsheetId, defaultName });
}

export async function saveManagerFile(defaultName, filterName, extensions, bytesOrUint8) {
  const arr = bytesOrUint8 instanceof Uint8Array ? bytesOrUint8 : new Uint8Array(bytesOrUint8);
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < arr.length; i += chunk) {
    binary += String.fromCharCode(...arr.subarray(i, i + chunk));
  }
  return invoke('save_manager_file', {
    defaultName,
    filterName,
    extensions,
    contentBase64: btoa(binary),
  });
}

export async function openGsheetInBrowser(url) {
  return invoke('open_gsheet_in_browser', { url });
}
