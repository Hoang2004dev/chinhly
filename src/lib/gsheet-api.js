// Desktop IPC for Google OAuth and Google Sheets API v4 (all HTTP stays in Rust).
import { invoke } from '@tauri-apps/api/core';

export async function googleAuthStatus() {
  return invoke('google_auth_status');
}

export async function googleSaveOAuthConfig(rawInput, clientSecret = null) {
  return invoke('google_save_oauth_config', { rawInput, clientSecret });
}

export async function googleSignIn() {
  return invoke('google_sign_in');
}

export async function googleSignOut() {
  return invoke('google_sign_out');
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
