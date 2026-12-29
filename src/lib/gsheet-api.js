// Desktop IPC for Google Sheets API v4 (all HTTP stays in Rust).
import { invoke } from '@tauri-apps/api/core';

export async function googleAuthStatus() {
  return invoke('google_auth_status');
}

export async function googleOAuthSignIn() {
  return invoke('google_oauth_sign_in');
}

export async function googleOAuthCancel() {
  return invoke('google_oauth_cancel');
}

export async function googleOAuthSignOut() {
  return invoke('google_oauth_sign_out');
}

export async function googleSaveServiceAccountConfig(rawInput) {
  return invoke('google_save_service_account_config', { rawInput });
}

export async function gsheetOpen(url) {
  return invoke('gsheet_open', { url });
}

export function gsheetSortTabs(spreadsheetId, expected, orderedIds) {
  return invoke('gsheet_sort_tabs', { spreadsheetId, expected, orderedIds });
}

export function gsheetCreateIssueReport(spreadsheetId, report) {
  return invoke('gsheet_create_issue_report', { spreadsheetId, report });
}

export async function gsheetReadSheet(spreadsheetId, sheetId, sheetTitle) {
  return invoke('gsheet_read_sheet', { spreadsheetId, sheetId, sheetTitle });
}

export function gsheetReadSerials(spreadsheetId, tabs) {
  return invoke('gsheet_read_serials', { spreadsheetId, tabs });
}

export function gsheetWriteSerials(spreadsheetId, batches, restore = false) {
  return invoke('gsheet_write_serials', { spreadsheetId, batches, restore });
}

export function gsheetReadHighlights(spreadsheetId, tabs) {
  return invoke('gsheet_read_highlights', { spreadsheetId, tabs });
}

export function gsheetWriteHighlights(spreadsheetId, batches) {
  return invoke('gsheet_write_highlights', { spreadsheetId, batches });
}

export async function gsheetPollSheet(spreadsheetId, sheetTitle) {
  return invoke('gsheet_poll_sheet', { spreadsheetId, sheetTitle });
}

export async function gsheetFastPoll(spreadsheetId, sheetId, sheetTitle) {
  return invoke('gsheet_fast_poll', { spreadsheetId, sheetId, sheetTitle });
}

export async function gsheetCheckRevision(spreadsheetId) {
  return invoke('gsheet_check_revision', { spreadsheetId });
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

export async function gsheetFormatCatalog(spreadsheetId, sheetId, sheetTitle, options, apply) {
  return invoke('gsheet_format_catalog', { spreadsheetId, sheetId, sheetTitle, options, apply });
}

// Cả nhóm tab chỉ tốn 1 yêu cầu đọc và 1 yêu cầu ghi.
export async function gsheetFormatCatalogs(spreadsheetId, tabs, options, apply) {
  return invoke('gsheet_format_catalogs', { spreadsheetId, tabs, options, apply });
}

// Tạo một tab mới từ một file Excel. Rust từ chối nếu đã có tab cùng tên.
export function gsheetUploadExcel(spreadsheetId, upload) {
  return invoke('gsheet_upload_excel', { spreadsheetId, upload });
}

// Danh sách tên tab tối giản (gồm cả tab ẩn) để kiểm tra trùng tên nhanh khi đẩy Excel.
export async function gsheetTabNames(spreadsheetId) {
  return invoke('gsheet_tab_names', { spreadsheetId });
}

// In 2 mặt: tất cả tab (kể cả tab ẩn), xuất PDF từng tab, xóa màu tab đỏ đã in, lưu PDF đã ghép.
export async function gsheetPrintTabs(spreadsheetId) {
  return invoke('gsheet_print_tabs', { spreadsheetId });
}

export async function gsheetExportPdf(spreadsheetId, sheetId) {
  const data = await invoke('gsheet_export_pdf', { spreadsheetId, sheetId });
  return data instanceof Uint8Array ? data : new Uint8Array(data);
}

export async function gsheetClearTabColors(spreadsheetId, items) {
  return invoke('gsheet_clear_tab_colors', { spreadsheetId, items });
}

export async function gsheetBatchTabColors(spreadsheetId, items, targetColor) {
  return invoke('gsheet_batch_tab_colors', { spreadsheetId, items, targetColor });
}

export async function savePdfFile(bytes, fileName) {
  return invoke('save_pdf_file', bytes, { headers: { 'x-file-name': encodeURIComponent(fileName) } });
}
