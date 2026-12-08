import test from 'node:test';
import assert from 'node:assert/strict';
import {defaultOverlay,normalizeOverlay,overlayCells} from '../src/lib/text-overlay.js';
import {addPreset,loadPresets,savePresets,nextPresetName,normalizePresets,overlayPosition,presetStorageKey} from '../src/lib/overlay-presets.js';

function storage(){const data=new Map();return {getItem:key=>data.get(key)??null,setItem:(key,value)=>data.set(key,value)};}

test('multiple named positions survive reopening and remain independent from later drags',()=>{
  const settings=normalizeOverlay({positions:{1:{x:10.25,y:20},8:{x:60,y:80}},anchor:'screen',x:12,y:9});
  let presets=addPreset([],'Mẫu A',settings,'a',1000);
  settings.positions[1].x=35;
  presets=addPreset(presets,'Mẫu B',settings,'b',2000);
  assert.equal(presets[1].layout.positions[1].x,10.25);
  assert.equal(presets[0].layout.positions[1].x,35);
  const local=storage();savePresets(local,presets);
  const reopened=loadPresets(local);
  assert.deepEqual(reopened,presets);
  const applied=overlayPosition(reopened[1].layout);
  applied.positions[8].y=15;
  assert.equal(reopened[1].layout.positions[8].y,80);
  assert.equal(loadPresets(local)[1].layout.positions[8].y,80);
});

test('reusing positions replaces all coordinates while preserving mapping, display and Excel data',()=>{
  const preset=addPreset([],'Mẫu',normalizeOverlay({x:10,y:11,anchor:'screen',positions:{8:{x:30,y:40}}}),'a')[0];
  const current=normalizeOverlay({column:8,firstRow:-4,color:'#123456',size:54,dragMode:'off',positions:{2:{x:80,y:50}}});
  const restored=normalizeOverlay({...current,...overlayPosition(preset.layout)});
  for(const key of Object.keys(current).filter(k=>!['x','y','positions','anchor'].includes(k)))assert.deepEqual(restored[key],current[key],key);
  assert.deepEqual(restored.positions,{8:{x:30,y:40}});
  assert.equal(restored.anchor,'screen');
  const snapshot={model:{name:'Example',maxRow:2,maxCol:8,merges:[],cells:{H1:{raw:'Data',text:'Data'}}},editable:true,sheetId:'s',workbook:{}};
  const before=JSON.stringify(snapshot);
  assert.equal(overlayCells(snapshot,{page:6,total:7},restored)[0].address,'H1');
  assert.deepEqual(overlayCells(snapshot,{page:6,total:7},restored)[0].point,{x:30,y:40});
  assert.equal(JSON.stringify(snapshot),before);
});

test('saving a default layout clears earlier dragged coordinates when reused',()=>{
  const preset=addPreset([],'Mặc định',defaultOverlay,'a')[0];
  const applied=normalizeOverlay({...defaultOverlay,positions:{8:{x:80,y:90}},...overlayPosition(preset.layout)});
  assert.deepEqual(applied.positions,{});
  assert.equal(applied.x,4);assert.equal(applied.y,5);
});

test('preset names distinguish snapshots and reject accidental duplicate saves',()=>{
  const presets=addPreset([],'  Vị trí 1  ',{},'a');
  assert.equal(presets[0].name,'Vị trí 1');assert.equal(nextPresetName(presets),'Vị trí 2');
  assert.throws(()=>addPreset(presets,'vị TRÍ 1',{},'b'),/Tên này đã có/);
  assert.throws(()=>addPreset(presets,'   ',{},'b'),/Nhập tên/);
  assert.throws(()=>addPreset(presets,'a'.repeat(81),{},'b'),/80/);
  assert.throws(()=>addPreset(presets,'Other',{},'a'),/Mã bộ vị trí/);
  assert.equal(presets.length,1);
});

test('deleting a saved position persists without changing other positions or current settings',()=>{
  const presets=addPreset(addPreset([],'A',{x:10},'a'),'B',{x:20},'b'),local=storage();
  savePresets(local,presets);savePresets(local,presets.filter(p=>p.id!=='a'));
  assert.deepEqual(loadPresets(local),[presets[0]]);
  assert.equal(presets.length,2);
});

test('invalid saved records are filtered and coordinates normalized before use',()=>{
  const p={id:'a',name:'Valid',savedAt:NaN,layout:{x:999,anchor:'bad',positions:{8:{x:500,y:-3},999:{x:2,y:3}}}};
  const list=normalizePresets([null,{},p,p,{id:'b',name:'No layout'},{id:'c',name:' ',layout:{}}]);
  assert.equal(list.length,1);assert.equal(list[0].savedAt,0);assert.equal(list[0].layout.x,85);
  assert.equal(list[0].layout.anchor,'page');assert.deepEqual(list[0].layout.positions,{8:{x:100,y:0}});
});

test('storage failures report errors without claiming a save or destroying existing entries',()=>{
  const local=storage(),presets=addPreset([],'A',{},'a');
  assert.deepEqual(loadPresets(local),[]);savePresets(local,presets);
  const original=local.getItem(presetStorageKey);
  assert.throws(()=>savePresets({setItem(){throw Error('quota');}},[]),/quota/);
  assert.equal(local.getItem(presetStorageKey),original);
  local.setItem(presetStorageKey,'bad json');assert.throws(()=>loadPresets(local));
  local.setItem(presetStorageKey,JSON.stringify({version:99,presets:[]}));assert.throws(()=>loadPresets(local),/định dạng/);
});
