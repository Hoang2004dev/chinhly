import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, existsSync } from 'node:fs';

const read = p => readFileSync(new URL('../' + p, import.meta.url), 'utf8');

test('GoogleSheetDialog manages saved links and accepts service-account JSON without OAuth login', () => {
  assert.ok(existsSync(new URL('../src/lib/GoogleSheetDialog.svelte', import.meta.url)));
  const dlg = read('src/lib/GoogleSheetDialog.svelte');
  for (const sym of [
    'googleAuthStatus',
    'googleSaveServiceAccountConfig',
    'bind:value={configText}',
    'on:close={clearConfigInput}',
    'Thay cấu hình',
    'loadSheetLinks',
    'saveSheetLink',
    'removeSheetLink',
    'Thêm liên kết',
    'Sửa liên kết',
    'Xóa liên kết',
    'export async function open',
  ]) {
    assert.ok(dlg.includes(sym), 'Missing symbol in GoogleSheetDialog: ' + sym);
  }
  assert.doesNotMatch(dlg, /googleSaveOAuthConfig|googleSignIn|googleSignOut|GOOGLE_APPLICATION_CREDENTIALS/);
  assert.match(read('src/lib/gsheet-api.js'), /invoke\('google_save_service_account_config',\s*\{ rawInput \}\)/);
  assert.doesNotMatch(read('src/lib/gsheet-api.js'), /google_save_oauth_config|google_sign_in|google_sign_out/);
});

test('ExcelPane supports opening, reloading and polling a live Google Sheet', () => {
  const pane = read('src/lib/ExcelPane.svelte');
  for (const sym of [
    'export async function loadGoogleSheet',
    'export async function retryGoogleSync',
    'export async function reloadGoogleSheet',
    'info.liveSync',
    'getEditingCell',
    'onRemoteUpdate',
  ]) {
    assert.ok(pane.includes(sym), 'Missing symbol in ExcelPane: ' + sym);
  }
});

test('Google grid edits are wired to the registered desktop command', () => {
  assert.match(read('src/lib/gsheet-api.js'), /invoke\('gsheet_grid_update',\s*\{ spreadsheetId, sheetId, operations \}\)/);
  const desktop = read('src-tauri/src/desktop.rs');
  assert.match(desktop, /tauri::generate_handler!\[[^\]]*\bgsheet_grid_update\b/);
});

test('App.svelte mounts GoogleSheetDialog, toolbar button, live sync pill and keeps local Excel safety', () => {
  const app = read('src/App.svelte');
  for (const sym of [
    'GoogleSheetDialog',
    '>Google Sheet</button>',
    'openGoogleSheet',
    'excelFile?.liveSync',
    'retryGoogleSync',
    'reloadGoogleSheet',
    'overlayTarget',
    'saveExcel',
  ]) {
    assert.ok(app.includes(sym), 'Missing symbol in App.svelte: ' + sym);
  }
});

test('Rust Google Sheets API field masks have balanced parentheses', () => {
  const rs = read('src-tauri/src/google_sheets.rs');
  const matches = [...rs.matchAll(/"fields",\s*"([^"]+)"/g)];
  assert.ok(matches.length >= 2);
  for (const [, mask] of matches) {
    let depth = 0;
    for (const ch of mask) {
      if (ch === '(') depth++;
      else if (ch === ')') depth--;
      assert.ok(depth >= 0, 'Negative paren depth in field mask: ' + mask);
    }
    assert.equal(depth, 0, 'Unbalanced parentheses in field mask: ' + mask);
  }
});
