import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, existsSync } from 'node:fs';

const read = p => readFileSync(new URL('../' + p, import.meta.url), 'utf8');

test('GoogleSheetDialog wires auth status, OAuth JSON config, sign-in/out and recent links', () => {
  assert.ok(existsSync(new URL('../src/lib/GoogleSheetDialog.svelte', import.meta.url)));
  const dlg = read('src/lib/GoogleSheetDialog.svelte');
  for (const sym of [
    'googleAuthStatus',
    'googleSaveOAuthConfig',
    'googleSignIn',
    'googleSignOut',
    'loadRecentSheets',
    'parseGoogleSheetUrl',
    'export async function open',
  ]) {
    assert.ok(dlg.includes(sym), 'Missing symbol in GoogleSheetDialog: ' + sym);
  }
});

test('ExcelPane supports loadGoogleSheet, liveSync locks and in-place polling updates', () => {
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

test('App.svelte mounts GoogleSheetDialog, toolbar button, live sync pill and keeps local Excel safety', () => {
  const app = read('src/App.svelte');
  for (const sym of [
    'GoogleSheetDialog',
    'Mở Google Sheet…',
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
