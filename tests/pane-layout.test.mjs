import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {normalizePaneMode,paneVisible,showPaneMode,hidePaneMode,paneColumn,paneSize} from '../src/lib/pane-layout.js';
import {layoutPages,capturePageAnchor,restorePageAnchor,pageAt} from '../src/lib/pdf-view.js';
const read=p=>readFileSync(new URL('../'+p,import.meta.url),'utf8');
test('both panes may be hidden independently; the last visible pane cannot be hidden',()=>{
 for(const kind of ['excel','pdf']){
  const other=kind==='excel'?'pdf':'excel';
  const mode=hidePaneMode('both',kind);assert.equal(mode,other);
  assert.equal(paneVisible(mode,kind),false);assert.equal(paneVisible(mode,other),true);
  assert.equal(hidePaneMode(mode,other),mode);assert.equal(showPaneMode(mode,kind),'both');
 }
 assert.equal(normalizePaneMode(undefined),'both');assert.equal(normalizePaneMode('none'),'both');assert.equal(showPaneMode('pdf','unknown'),'pdf');assert.equal(hidePaneMode('both','unknown'),'both');
});
test('single pane always occupies column one even after swapping; split position remains independent',()=>{
 for(const swapped of [true,false])for(const kind of ['excel','pdf'])assert.equal(paneColumn(kind,kind,swapped),'1');
 assert.deepEqual(['excel','pdf'].map(k=>paneColumn('both',k,false)),['1','3']);
 assert.deepEqual(['excel','pdf'].map(k=>paneColumn('both',k,true)),['3','1']);
});
test('hidden pane geometry is retained, zero measurements never replace valid dimensions',()=>{
 const before=paneSize({width:618.5,height:730});assert.deepEqual(before,{width:618.5,height:730});
 assert.equal(paneSize({width:0,height:0},before),before);assert.equal(paneSize(null,before),before);
 assert.equal(paneSize({width:Infinity,height:5},before),before);
});
test('fit-width resize roundtrips current page and position within that page',()=>{
 const first={width:595,height:842},measured=new Map([[3,{width:842,height:595}]]);
 for(const angle of [0,90,180,270])for(const probe of [12,24]){
  const a=layoutPages(8,measured,first,640,'fit',angle),b=layoutPages(8,measured,first,1280,'fit',angle);
  for(const p of a.pages)for(const frac of [0,.3,.75]){
   const y=Math.max(0,p.y+frac*p.height-probe),anchor=capturePageAnchor(a.pages,y,probe);
   assert.equal(anchor.page,p.n);
   const y2=restorePageAnchor(b.pages,anchor,probe);
   assert.equal(pageAt(b.pages,y2+probe)+1,p.n);
   assert.ok(Math.abs(restorePageAnchor(a.pages,capturePageAnchor(b.pages,y2,probe),probe)-y)<1e-7);
  }
 }
 assert.equal(capturePageAnchor([],0),null);assert.equal(restorePageAnchor([],null),null);
});
test('pane controls keep the workbook and PDF mounted, retain sheet navigation and remove old PDF-only toggle',()=>{
 const app=read('src/App.svelte'),excel=read('src/lib/ExcelPane.svelte'),pdf=read('src/lib/PdfPane.svelte');
 assert.doesNotMatch(app,/pdfOnly|pdf-only/);assert.equal((app.match(/<ExcelPane\b/g)||[]).length,1);assert.equal((app.match(/<PdfPane\b/g)||[]).length,1);
 assert.match(app,/class:parked=\{!excelVisible\}/);assert.match(app,/class:parked=\{!pdfVisible\}/);
 assert.match(app,/\.panes>\.parked\{position:absolute;[^}]*visibility:hidden/);assert.doesNotMatch(app,/\.panes>\.parked\{[^}]*display:none/);
 assert.match(app,/\{#if !excelVisible\}<div class="sheet-switch"/);assert.match(app,/\{#if paneMode==='both'\}<div class="splitter"/);
 assert.match(app,/if\(!\(kind==='excel'\?excelFile:pdfFile\)\)await open\(kind\)/);assert.match(app,/revealPane\(kind\);\n      marks=\[\]/);
 assert.match(app,/setPaneMode\(normalizePaneMode\(s.paneMode\)\)/);assert.match(app,/if\(overlayOn\)revealPane\('pdf'\)/);
 assert.match(app,/if\(paneVisible\(paneMode,which\)\)/);
 assert.match(pdf,/if\(paneActive\)planPages/);assert.match(pdf,/capturePageAnchor\(layout.pages,top,oldProbe\)/);
 assert.doesNotMatch(excel,/aria-label="Sheet hiện tại"|onsave/);assert.match(excel,/stepSheet\(-1\)/);assert.match(excel,/stepSheet\(1\)/);
});
test('fullscreen mode wires toolbar button, View menu, Shift+F11 chrome toggle and Tauri permissions',()=>{
 const app=read('src/App.svelte'),caps=read('src-tauri/capabilities/main.json');
 assert.match(caps,/core:window:allow-set-fullscreen/);assert.match(caps,/core:window:allow-is-fullscreen/);
 assert.match(app,/'F11':fullscreen/);assert.match(app,/'Shift\+F11':toggleChrome/);
 assert.match(app,/aria-pressed=\{nativeFullscreen\}/);assert.match(app,/class="fullscreen-float"/);
 assert.match(app,/windowApi\.onResized/);
});
test('format bar exposes font, size, B/I/U, alignments, text/fill color pickers and non-blocking catalog format wiring',()=>{
 const bar=read('src/lib/excel/ExcelFormatBar.svelte'),pane=read('src/lib/ExcelPane.svelte');
 assert.match(bar,/aria-label="Phông chữ"/);assert.match(bar,/aria-label="Cỡ chữ"/);
 assert.match(bar,/aria-label="Màu chữ"/);assert.match(bar,/aria-label="Màu nền"/);
 assert.match(bar,/<ColorMenu\b/);assert.match(bar,/resetColor=\{colorMenu === 'color' \? '#000000' : ''\}/);
 assert.match(pane,/fontChoice=selected\.style\?\.font\|\|'Calibri'/);
 assert.match(pane,/fontSize=String\(selected\.style\?\.size\|\|11\)/);
 assert.match(pane,/waitForSyncIdle/);assert.match(pane,/!modal\|\|asking/);
 assert.doesNotMatch(pane,/Format tab hiện tại…[\s\S]{0,160}syncInFlight/);
});
