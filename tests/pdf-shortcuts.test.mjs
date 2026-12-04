import test from 'node:test';
import assert from 'node:assert/strict';
import {defaultScroll,defaultKeys,normalizeKeymap,shortcutAction,validScroll,validShortcut} from '../src/lib/keys.js';

const event=(key,extra={})=>({key,altKey:true,...extra});

test('PDF page shortcuts are distinct from scrolling and Excel sheet navigation',()=>{
  assert.equal(new Set(Object.values(defaultKeys)).size,8);
  for(const [key,action] of [['PageUp','pdfPrev'],['PageDown','pdfNext'],['Home','pdfFirst'],['End','pdfLast']]){
    assert.equal(shortcutAction(event(key),defaultKeys),action);
    assert.equal(shortcutAction(event(key,{altKey:false,ctrlKey:true}),defaultKeys),'');
    assert.equal(shortcutAction(event(key,{altKey:false}),defaultKeys),'');
  }
  assert.equal(shortcutAction(event('ArrowUp'),defaultKeys),'excelUp');
  assert.equal(shortcutAction(event('ArrowDown',{ctrlKey:true}),defaultKeys),'pdfDown');
});

test('PDF and scroll shortcuts leave typing, editing, dialogs, IME and AltGr untouched',()=>{
  for(const context of [{input:true},{busy:true},{editing:true},{dialog:true},{pdfVisible:false},{pdfLoaded:false}]){
    assert.equal(shortcutAction(event('PageDown'),defaultKeys,context),'');
  }
  for(const extra of [{isComposing:true},{keyCode:229},{getModifierState:key=>key==='AltGraph'},{defaultPrevented:true}]){
    assert.equal(shortcutAction(event('PageDown',extra),defaultKeys),'');
  }
  assert.equal(shortcutAction(event('ArrowUp'),defaultKeys,{excelVisible:false}),'');
});

test('legacy four-key preferences migrate without losing custom scroll bindings',()=>{
  const legacy={...defaultScroll,excelUp:'F7',pdfDown:'F8'};
  const keys=normalizeKeymap(legacy);
  for(const [id,key] of Object.entries(legacy))assert.equal(keys[id],key);
  assert.equal(keys.pdfNext,'Alt+PageDown');
  assert.deepEqual(normalizeKeymap(JSON.parse(JSON.stringify(keys))),keys);
  assert.deepEqual(normalizeKeymap(null),defaultKeys);
});

test('migrating conflicting or invalid preferences produces eight usable unique bindings',()=>{
  for(const saved of [{excelUp:'Alt+PageDown'},{pdfNext:'Mod+S',pdfPrev:'Mod+PageUp'},
    Object.fromEntries(Object.keys(defaultKeys).map(id=>[id,'F8']))]){
    const keys=normalizeKeymap(saved);
    assert.equal(new Set(Object.values(keys)).size,8);
    assert.ok(Object.values(keys).every(validScroll));
    assert.deepEqual(normalizeKeymap(JSON.parse(JSON.stringify(keys))),keys);
  }
  const keys=normalizeKeymap({...defaultKeys,pdfNext:'F8'});
  assert.equal(shortcutAction(event('F8',{altKey:false}),keys),'pdfNext');
  assert.equal(shortcutAction(event('PageDown'),keys),'');
});

test('shortcut settings reserve editing, selection, sheet and common system commands',()=>{
  for(const key of ['Mod+B','Mod+I','Mod+U','Mod+S','Mod+C','Mod+V','Mod+Z','Mod+D','Mod+A',
    'Mod+PageUp','Mod+PageDown','Mod+Home','Mod+Shift+End','Shift+ArrowLeft','Shift+PageDown',
    'Mod+ArrowUp','Shift+A','Alt+F4','Alt+Tab','Alt+ArrowLeft','F2','F5','F11']){
    assert.equal(validScroll(key),false,key);
  }
  for(const key of Object.values(defaultKeys))assert.equal(validScroll(key),true,key);
});

test('only previous and next PDF page actions accept a single typing or navigation key',()=>{
  for(const key of ['Q','E','7','ArrowLeft','ArrowRight','ArrowUp','ArrowDown','PageUp','PageDown']){
    for(const action of ['pdfPrev','pdfNext'])assert.equal(validShortcut(action,key),true,action+' '+key);
    for(const action of ['excelUp','excelDown','pdfUp','pdfDown','pdfFirst','pdfLast'])assert.equal(validShortcut(action,key),false,action+' '+key);
  }
  for(const key of ['Enter','Escape','Tab','Backspace','Delete','Home','End',' ','Shift+Q','Mod+S','F1','F2','F5','F11'])
    assert.equal(validShortcut('pdfNext',key),false,key);
  assert.equal(validShortcut('pdfPrev','F7'),true);assert.equal(validShortcut('pdfNext','F8'),true);
});

test('single page keys persist across restart and duplicates preserve valid bindings',()=>{
  const keys=normalizeKeymap({...defaultKeys,pdfPrev:'Q',pdfNext:'E'});
  assert.equal(keys.pdfPrev,'Q');assert.equal(keys.pdfNext,'E');
  assert.deepEqual(normalizeKeymap(JSON.parse(JSON.stringify(keys))),keys);
  assert.equal(shortcutAction(event('q',{altKey:false}),keys),'pdfPrev');
  assert.equal(shortcutAction(event('e',{altKey:false}),keys),'pdfNext');
  const duplicate=normalizeKeymap({...keys,pdfNext:'Q'});
  assert.equal(duplicate.pdfPrev,'Q');assert.equal(new Set(Object.values(duplicate)).size,8);
});

test('plain keys preserve Excel selection, sheet arrows and overlay grip movement',()=>{
  for(const key of ['Q','ArrowRight','PageDown']){
    const keys=normalizeKeymap({...defaultKeys,pdfNext:key}),e=event(key,{altKey:false});
    assert.equal(shortcutAction(e,keys),'pdfNext');
    assert.equal(shortcutAction(e,keys,{protectedFocus:true}),'');
    for(const context of [{input:true},{editing:true},{dialog:true},{busy:true},{pdfLoaded:false},{pdfVisible:false}])
      assert.equal(shortcutAction(e,keys,context),'');
    assert.equal(shortcutAction({...e,isComposing:true},keys),'');
    assert.equal(shortcutAction({...e,getModifierState:()=>true},keys),'');
  }
  const keys=normalizeKeymap({...defaultKeys,pdfPrev:'F7',pdfNext:'F8'});
  assert.equal(shortcutAction(event('F7',{altKey:false}),keys,{protectedFocus:true}),'pdfPrev');
  assert.equal(shortcutAction(event('F8',{altKey:false}),keys,{protectedFocus:true}),'pdfNext');
});
