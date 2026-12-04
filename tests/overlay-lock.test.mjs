import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {normalizeOverlay,overlayCells,moveOverlayCells} from '../src/lib/text-overlay.js';
const source=readFileSync(new URL('../src/lib/PageOverlay.svelte',import.meta.url),'utf8');
const snapshot={model:{name:'test',maxRow:6,maxCol:8,merges:[],cells:{H5:{text:'1,TLKS'},H6:{text:'2,3'}}},editable:true,sheetId:'s',workbook:{}};
test('grip remains in layout and is hidden and disabled rather than removed when locked or busy',()=>{
 assert.match(source,/\$: canDrag=settings\.dragMode!==\x27off\x27&&!blocked&&!editTarget/);
 const tools=source.slice(source.indexOf('<div class="cell-tools">'),source.indexOf('{#if c.editable'));
 assert.match(tools,/<button class="grip" class:grip-hidden=\{!canDrag\} disabled=\{!canDrag\}/);
 assert.doesNotMatch(tools.slice(0,tools.indexOf('<button')), /\{#if/);
 assert.match(source,/\.grip\.grip-hidden\{visibility:hidden;pointer-events:none\}/);
 assert.doesNotMatch(source,/\.grip\.grip-hidden\{[^}]*display\s*:/);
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
