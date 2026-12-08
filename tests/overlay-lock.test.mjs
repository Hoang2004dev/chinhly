import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {normalizeOverlay,overlayCells,moveOverlayCells} from '../src/lib/text-overlay.js';
const source=readFileSync(new URL('../src/lib/PageOverlay.svelte',import.meta.url),'utf8');
const snapshot={model:{name:'test',maxRow:6,maxCol:8,merges:[],cells:{H5:{text:'1,TLKS'},H6:{text:'2,3'}}},editable:true,sheetId:'s',workbook:{}};
test('the text box itself is the drag handle; grip button and address caption are gone and locking disables dragging',()=>{
 assert.match(source,/\$: canDrag=settings\.dragMode!==\x27off\x27&&!blocked&&!editTarget/);
 assert.doesNotMatch(source,/class="grip"|cell-tools|class="caption"/);
 const values=source.split(/(?=<(?:button|div) class="value)/).slice(1).map(s=>s.slice(0,s.indexOf('</span>')));
 assert.equal(values.length,2);
 for(const v of values){assert.match(v,/class:draggable=\{canDrag\}/);assert.match(v,/on:pointerdown=\{e=>start\(e,c\)\}/);assert.match(v,/on:lostpointercapture/);}
 assert.match(source,/\.value\.draggable\{[^}]*cursor:grab[^}]*touch-action:none/);
 assert.match(source,/\.value\.readonly\.draggable\{pointer-events:auto\}/);
});
test('changing lock mode keeps every dragged point and mapped cell across anchors, labels and stored settings',()=>{
 for(const anchor of ['page','screen'])for(const labels of [true,false])for(const column of [8,-1]){
  const prefs=normalizeOverlay({anchor,labels,column});const initial=overlayCells(snapshot,{page:1,total:2},prefs);
  const positions=moveOverlayCells(initial,initial.map(c=>c.col),12.35,7.21);
  const dragged=normalizeOverlay({...prefs,positions});
  for(const page of [1,2]){
   const baseline=overlayCells(snapshot,{page,total:2},dragged);
   for(const dragMode of ['cell','row','off']){
    const p=normalizeOverlay(JSON.parse(JSON.stringify({...dragged,dragMode})));
    assert.deepEqual(p.positions,dragged.positions);
    assert.deepEqual(overlayCells(snapshot,{page,total:2},p),baseline);
   }
  }
 }
});
