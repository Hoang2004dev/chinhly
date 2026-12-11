import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {defaultOverlay, normalizeOverlay, overlayBackground, overlayCells} from '../src/lib/text-overlay.js';
test('legacy settings default to white backing at 85% and retain drag coordinates',()=>{
 const p=normalizeOverlay({color:'#112233',positions:{8:{x:14,y:20}}});
 assert.equal(p.backgroundEnabled,true);assert.equal(p.backgroundOpacity,85);
 assert.deepEqual(p.positions,{8:{x:14,y:20}});assert.equal(p.color,'#112233');
 assert.deepEqual(overlayBackground(p),{color:'rgba(255, 255, 255, 0.85)',padded:true});
});
test('backing is independent of text/scan opacity, handles off and extremes',()=>{
 for(const [enabled,opacity,alpha] of [[false,85,0],[true,0,0],[true,100,1],[true,38,.38]]){
  const p=normalizeOverlay({backgroundEnabled:enabled,backgroundOpacity:opacity,textOpacity:25,imageOpacity:0});
  assert.deepEqual(overlayBackground(p),{color:`rgba(255, 255, 255, ${alpha})`,padded:alpha>0});
 }
 assert.equal(normalizeOverlay({backgroundOpacity:1000}).backgroundOpacity,100);
 assert.equal(normalizeOverlay({backgroundOpacity:-1}).backgroundOpacity,0);
 assert.equal(normalizeOverlay({backgroundOpacity:'bad'}).backgroundOpacity,85);
});
test('toggle retains chosen opacity across JSON storage and resets correctly',()=>{
 const p=normalizeOverlay({backgroundEnabled:false,backgroundOpacity:37});
 const restored=normalizeOverlay(JSON.parse(JSON.stringify(p)));
 assert.deepEqual(restored,p);assert.equal(overlayBackground({...restored,backgroundEnabled:true}).color,'rgba(255, 255, 255, 0.37)');
 assert.equal(defaultOverlay.backgroundOpacity,85);
});
test('background is view-only and leaves PDF page to cell mapping intact',()=>{
 const snapshot={model:{name:'test',maxRow:5,maxCol:8,merges:[],cells:{H5:{text:'1,TLKS',raw:'1,TLKS'}}},editable:true,sheetId:'s',workbook:{}};
 const before=JSON.stringify(snapshot);const at=settings=>overlayCells(snapshot,{page:1,total:1},settings);
 assert.deepEqual(at({backgroundEnabled:false}),at({backgroundEnabled:true,backgroundOpacity:100}));assert.equal(JSON.stringify(snapshot),before);
});
test('both editable and readonly values use tight backing; text opacity separate; toolbar wired',()=>{
 const read=f=>readFileSync(new URL('../src/'+f,import.meta.url),'utf8');
 const page=read('lib/PageOverlay.svelte'),pdf=read('lib/PdfPane.svelte'),app=read('App.svelte');
 assert.equal((page.match(/style:background-color=\{backing.color\}/g)||[]).length,2);
 assert.equal((page.match(/<span style:opacity=\{settings.textOpacity\/100\}>/g)||[]).length,2);
 assert.match(page,/width:fit-content;max-width:100%/);assert.match(page,/padding:2px 4px;border-radius:3px/);
 assert.match(pdf,/backgroundEnabled:!overlaySettings.backgroundEnabled/);assert.match(pdf,/backgroundOpacity:Number\(e.currentTarget.value\)/);
 assert.match(app,/JSON.stringify\(\{steps,keymap,split,swapped,editTools,enterDown,overlaySettings,paneMode,pdfPagePosition\}\)/);
});
