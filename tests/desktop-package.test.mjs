import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync,existsSync} from 'node:fs';
const read=p=>readFileSync(new URL('../'+p,import.meta.url),'utf8');
const json=p=>JSON.parse(read(p));
test('desktop release is version-aligned and bundles local frontend with offline WebView2',()=>{
 const cfg=json('src-tauri/tauri.conf.json'),pkg=json('package.json'),lock=json('package-lock.json');
 assert.equal(cfg.version,pkg.version);assert.equal(lock.version,pkg.version);assert.equal(lock.packages[''].version,pkg.version);
 assert.match(read('src-tauri/Cargo.toml'),new RegExp('version = "'+pkg.version.replaceAll('.','\\.')+'"'));
 assert.ok(read('src-tauri/Cargo.lock').includes('name = "doi-chieu-excel-pdf"\nversion = "'+pkg.version+'"'));
 assert.equal(cfg.build.frontendDist,'../dist');assert.deepEqual(cfg.bundle.targets,['nsis']);assert.equal(cfg.bundle.windows.webviewInstallMode.type,'offlineInstaller');assert.equal(cfg.bundle.windows.nsis.installMode,'currentUser');
 assert.equal(json('src-tauri/online-installer.json').bundle.windows.webviewInstallMode.type,'downloadBootstrapper');
 assert.ok(cfg.app.security.csp.includes("connect-src 'self' ipc:"));
 for(const icon of cfg.bundle.icon)assert.ok(existsSync(new URL('../src-tauri/'+icon,import.meta.url)),icon);
});
test('native file security and tight WebView CSP are retained alongside Rust Google Sheets backend',()=>{
 const app=read('src/App.svelte'),rust=read('src-tauri/src/desktop.rs'),cargo=read('src-tauri/Cargo.toml'),gsApi=read('src/lib/gsheet-api.js');
 assert.doesNotMatch(app,/GoogleUploadDialog|googleDialog/);assert.doesNotMatch(rust,/tauri_plugin_opener/);assert.doesNotMatch(cargo,/tauri-plugin-opener/);
 assert.doesNotMatch(gsApi,/https:\/\/sheets\.googleapis\.com|fetch\(/);
 for(const fn of ['select_excel','select_pdf','read_excel','read_pdf_range','save_excel','close_document','reopen_document','google_auth_status','gsheet_open','gsheet_update_cells'])assert.ok(rust.includes(fn));
 assert.match(rust,/workbook_io::save/);assert.match(read('src-tauri/src/workbook_io.rs'),/verify_package/);assert.match(app,/overlayTarget/);
});
test('packaging runs tests before build and emits portable and installer checksums',()=>{
 const ps=read('scripts/build-windows.ps1');
 assert.ok(ps.indexOf("@('test')")<ps.indexOf("@('run','tauri','--','build'"));
 assert.match(ps,/--locked/);assert.match(ps,/--no-bundle/);assert.match(ps,/DoiChieuExcelPDF\.exe/);assert.match(ps,/SHA256SUMS\.txt/);assert.match(ps,/Move-Item -LiteralPath \$stage -Destination \$dest/);
});
test('desktop IPC replaces obsolete browser file access and session code',()=>{
 const app=read('src/App.svelte'), files=read('src/lib/files.js'), pdf=read('src/lib/PdfPane.svelte');
 for(const removed of ['src/lib/session.js','src/lib/file-access.js','tests/file-access.test.mjs'])assert.equal(existsSync(new URL('../'+removed,import.meta.url)),false);
 assert.doesNotMatch(app,/restoreWorkspace|localSnapshot|readSession|autoSave|prepareSave/);
 assert.doesNotMatch(files,/showOpenFilePicker|showSaveFilePicker|browserFiles|isTauri/);
 assert.doesNotMatch(pdf,/!native|sessionView/);
 assert.match(files,/invoke\('save_excel',bytes,\{headers:\{'x-document-id':file.id,'x-save-copy':copy\?'1':'0'\}\}\)/);
 assert.match(app,/if\(!copy\)await excel.markSaved\(\)/);
 assert.match(app,/await guard\('đóng ứng dụng'\)/);
});
