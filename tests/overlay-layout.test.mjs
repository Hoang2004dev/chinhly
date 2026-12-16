import test from 'node:test';
import assert from 'node:assert/strict';
import {clampOverlayWidth,normalizeOverlay,normalizePositions,overlayCells,moveOverlayCells,assertOverlayEdit,overlayTextY} from '../src/lib/text-overlay.js';
import {readFileSync} from 'node:fs';
const s={model:{name:'Sheet 1',maxRow:6,maxCol:8,merges:[],cells:{H5:{text:'1,TLKS',raw:'1,TLKS'},H6:{text:'2,3',raw:'2,3'},D5:{text:'Trích yếu',raw:'Trích yếu'},B5:{formula:'1+2',text:'3',raw:'=1+2'}}},sheetId:'s1',workbook:{},editable:true};
const cells=(page,prefs={})=>overlayCells(s,{page,total:2},prefs);
test('row mode retains all eight columns including blanks and each exact target address',()=>{
 const a=cells(1,{column:-1});assert.equal(a.length,8);assert.deepEqual(a.map(c=>c.address),['A5','B5','C5','D5','E5','F5','G5','H5']);assert.equal(a[2].text,'');assert.equal(a[7].text,'1,TLKS');assert.equal(a[1].editable,false);assert.equal(a[7].editable,true);assert.doesNotThrow(()=>assertOverlayEdit(a[7],s));assert.equal(cells(2,{column:-1})[7].address,'H6');assert.equal(cells(3,{column:-1}).length,0);
});
test('individual drag updates only its column and preserves values across pages',()=>{
 const before=JSON.stringify(s.model);const a=cells(1,{column:-1});const patch=moveOverlayCells(a,[8],10,5);assert.deepEqual(Object.keys(patch),['8']);const prefs=normalizeOverlay({column:-1,positions:patch});const b=cells(2,prefs);assert.deepEqual(b[7].point,patch[8]);assert.equal(b[7].text,'2,3');assert.equal(b[7].address,'H6');assert.deepEqual(b[0].point,a[0].point);assert.equal(JSON.stringify(s.model),before);
});
test('row drag clamps as group and preserves relative offsets',()=>{
 const a=cells(1,{column:-1,positions:{1:{x:4,y:6},8:{x:60,y:80}}});const b=moveOverlayCells(a,a.map(c=>c.col),100,100);assert.equal(Object.keys(b).length,8);assert.equal(b[8].x,95);assert.equal(b[8].y,95);assert.equal(b[8].x-b[1].x,56);assert.equal(b[8].y-b[1].y,74);assert.deepEqual(moveOverlayCells(a,[1],NaN,4),{});
});
test('overlay text reaches the page edge while a dragged group retains its rendered spacing',()=>{
 const height=800;
 const a=cells(1,{column:-2,columns:[4,8],positions:{4:{x:2,y:1},8:{x:20,y:6}}});
 const initial=a.map(c=>overlayTextY(c.point.y,height));
 const positions=moveOverlayCells(a,[4,8],0,-100,height);
 const next=a.map(c=>overlayTextY(positions[c.col].y,height));
 assert.equal(next[0],0);
 assert.equal(next[1]-next[0],initial[1]-initial[0]);
 assert.equal(overlayTextY(5,height)*height/100,60);
 assert.deepEqual(moveOverlayCells(a,[4],0,-100,height),{4:{x:2,y:0}});
});
test('layout persists with JSON and reset; rejects invalid stored coordinates',()=>{
 const p=normalizeOverlay({dragMode:'row',anchor:'screen',positions:{8:{x:25.5,y:9},2:{x:200,y:-7},999:{x:1,y:1},bad:{x:4,y:4},3:{x:null,y:4}}});assert.deepEqual(p.positions,{2:{x:95,y:0},8:{x:25.5,y:9}});assert.deepEqual(normalizeOverlay(JSON.parse(JSON.stringify(p))),p);assert.equal(normalizeOverlay({}).anchor,'page');assert.equal(normalizeOverlay({dragMode:'bad'}).dragMode,'cell');assert.deepEqual(normalizePositions([1,2]),{});assert.deepEqual(normalizeOverlay({...p,positions:{}}).positions,{});
});
test('overlay widths round-trip by column independently of cell moves and Excel data',()=>{
 const before=JSON.stringify(s.model);
 const prefs=normalizeOverlay({column:-2,columns:[4,8],widths:{4:21.5,8:45,2:-3,5:200,6:'40',513:40}});
 assert.deepEqual(prefs.widths,{2:3,4:21.5,5:100,8:45});
 assert.deepEqual(normalizeOverlay().widths,{});
 assert.equal(clampOverlayWidth(45,95),5);
 assert.equal(clampOverlayWidth(2,95),3);
 const positions=moveOverlayCells(cells(1,prefs),[8],12,0);
 const restored=normalizeOverlay(JSON.parse(JSON.stringify({...prefs,positions})));
 assert.deepEqual(restored.widths,prefs.widths);
 assert.equal(cells(2,restored)[1].text,'2,3');
 assert.equal(JSON.stringify(s.model),before);
});
test('inline target cannot be retargeted to another worksheet or row',()=>{
 const t=cells(1,{column:-1})[7];assert.throws(()=>assertOverlayEdit(t,{...s,sheetId:'s2'}));assert.throws(()=>assertOverlayEdit({...t,row:6},s));assert.throws(()=>assertOverlayEdit(t,{...s,editable:false}));
});
test('one editor serves both overlay anchor modes and keeps the PDF mounted',()=>{
 const read=p=>readFileSync(new URL('../src/'+p,import.meta.url),'utf8');const app=read('App.svelte'),pdf=read('lib/PdfPane.svelte'),page=read('lib/PageOverlay.svelte'),excel=read('lib/ExcelPane.svelte');
 const editor=read('lib/pdf/OverlayEditor.svelte');
 assert.equal((pdf.match(/<OverlayEditor\b/g)||[]).length,1);assert.match(editor,/textarea/);assert.doesNotMatch(page,/textarea/);
 assert.match(pdf,/<div class="viewport" inert=\{!!editTarget\}/);assert.match(app,/saveInlineAndFile/);
 assert.match(page,/setPointerCapture/);assert.match(page,/on:lostpointercapture/);
 assert.match(app,/inert=\{!excelVisible\|\|busy\|\|!!overlayEditTarget\}/);
 assert.match(pdf,/overlaySettings\.anchor==='page'/);assert.match(pdf,/overlaySettings\.anchor==='screen'/);
 assert.match(excel,/<SheetTabs sheets=\{info.sheets\}/);assert.match(app,/<SheetTabs sheets=\{state.sheets\|\|\[\]\}/);
 assert.match(excel,/stepSheet\(-1\)/);assert.match(excel,/stepSheet\(1\)/);
});
