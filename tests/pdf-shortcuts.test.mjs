import test from 'node:test';
import assert from 'node:assert/strict';
import {chord,defaultScroll,defaultPdfPages,defaultPdfFiles,defaultOverlayRow,defaultGridNav,defaultKeys,normalizeKeymap,normalizeGridNav,gridNavDirection,shortcutAction,validScroll,validShortcut,formatShortcut} from '../src/lib/keys.js';

const event=(key,extra={})=>({key,altKey:true,...extra});

test('PDF page shortcuts are distinct from scrolling and Excel sheet navigation',()=>{
  assert.equal(new Set(Object.values(defaultKeys)).size,Object.keys(defaultKeys).length);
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
    assert.equal(new Set(Object.values(keys)).size,Object.keys(defaultKeys).length);
    assert.ok(Object.entries(keys).every(([id,key])=>validShortcut(id,key)));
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

test('all PDF page actions accept recorded characters, named keys and combinations',()=>{
  for(const key of ['Q','E','7','ArrowLeft','ArrowRight','ArrowUp','ArrowDown','PageUp','PageDown',
    ',', '.', '[', ']', '/', '\\', ';', "'", '`', '~', '!', '?', '=', 'Plus','Space','Enter','Tab',
    'Escape','Backspace','Delete','Insert','Home','End','F1','F2','F5','F11','PrintScreen','Pause',
    'CapsLock','MediaPlayPause','Mod+S','Mod+Shift+?','Shift+Plus','Mod+Space','Alt+Shift+Space','Shift+Q']){
    for(const action of Object.keys(defaultPdfPages))assert.equal(validShortcut(action,key),true,action+' '+key);
  }
  for(const key of ['', ' ', '+', 'Control','Alt','Meta','Shift','Fn','Mod','Dead','Process','Unidentified',
    'Mod+','Mod+Mod+Q','Shift+Alt+Q',null,{},'Mod+Shift+\n'])
    assert.equal(validShortcut('pdfNext',key),false,key);
  for(const key of ['Q','W','ArrowUp','Mod+ArrowUp',',','.','Space','Enter','Tab','Escape','Shift+Q','Mod+S'])
    for(const action of ['excelUp','excelDown','pdfUp','pdfDown'])assert.equal(validShortcut(action,key),true,action+' '+key);
  assert.equal(shortcutAction(event('w',{altKey:false}),normalizeKeymap({...defaultKeys,excelUp:'W'})),'excelUp');
  assert.equal(shortcutAction(event('w',{altKey:false}),normalizeKeymap({...defaultKeys,excelUp:'W'}),{protectedFocus:true}),'');
  assert.equal(validShortcut('pdfPrev','F7'),true);assert.equal(validShortcut('pdfNext','F8'),true);
});

test('single page keys persist across restart and duplicates preserve valid bindings',()=>{
  const keys=normalizeKeymap({...defaultKeys,pdfPrev:'Q',pdfNext:'E'});
  assert.equal(keys.pdfPrev,'Q');assert.equal(keys.pdfNext,'E');
  assert.deepEqual(normalizeKeymap(JSON.parse(JSON.stringify(keys))),keys);
  assert.equal(shortcutAction(event('q',{altKey:false}),keys),'pdfPrev');
  assert.equal(shortcutAction(event('e',{altKey:false}),keys),'pdfNext');
  const duplicate=normalizeKeymap({...keys,pdfNext:'Q'});
  assert.equal(duplicate.pdfPrev,'Q');assert.equal(new Set(Object.values(duplicate)).size,Object.keys(defaultKeys).length);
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

test('Space and plus have unambiguous stored names, including modifier combinations',()=>{
  assert.equal(chord({key:' '}),'Space');
  assert.equal(chord({key:'Spacebar'}),'Space');
  assert.equal(chord({key:'+',ctrlKey:true}),'Mod+Plus');
  assert.equal(chord({key:'+',shiftKey:true}),'Shift+Plus');
  assert.equal(chord({key:']',ctrlKey:true,altKey:true,shiftKey:true}),'Mod+Alt+Shift+]');
  assert.equal(chord({key:'Esc'}),'Escape');
  for(const key of ['Control','Alt','Meta','Shift','Fn','AltGraph','Dead','Process','Unidentified'])assert.equal(chord({key}),'');
});

test('arbitrary PDF keys persist and dispatch after restarting without affecting text inputs',()=>{
  for(const e of [{key:' '},{key:'+'},{key:'+',shiftKey:true},{key:','},{key:']',ctrlKey:true},
    {key:'Enter'},{key:'Tab'},{key:'Escape'},{key:'Home'},{key:'Delete'},{key:'F1'},{key:'s',ctrlKey:true}]){
    const code=chord(e),keys=normalizeKeymap({...defaultKeys,pdfNext:code});
    const restored=normalizeKeymap(JSON.parse(JSON.stringify(keys)));
    assert.equal(restored.pdfNext,code);
    assert.equal(shortcutAction(e,restored),'pdfNext');
    for(const context of [{input:true},{editing:true},{dialog:true},{busy:true},{pdfLoaded:false},{pdfVisible:false}])
      assert.equal(shortcutAction(e,restored,context),'');
    assert.equal(shortcutAction(e,restored,{protectedFocus:true}),'');
  }
  const keys=normalizeKeymap({...defaultKeys,pdfPrev:'Enter',pdfNext:'Space',pdfFirst:'Home',pdfLast:'End'});
  for(const [id,key] of Object.entries({pdfPrev:'Enter',pdfNext:' ',pdfFirst:'Home',pdfLast:'End'}))
    assert.equal(shortcutAction({key},keys),id);
});

test('overriding an app command in the PDF view preserves its normal use in Excel and buttons',()=>{
  for(const e of [{key:'s',ctrlKey:true},{key:'a',ctrlKey:true},{key:'F1'},{key:'F11'},{key:'Escape'},{key:'Enter'}]){
    const keys=normalizeKeymap({...defaultKeys,pdfNext:chord(e)});
    assert.equal(shortcutAction(e,keys),'pdfNext');
    assert.equal(shortcutAction(e,keys,{protectedFocus:true}),'');
  }
});

test('overlay firstRow step shortcuts support defaults, custom keys and pane visibility',()=>{
  assert.deepEqual(defaultOverlayRow,{overlayRowDec:'Alt+9',overlayRowInc:'Alt+0'});
  assert.equal(shortcutAction(event('9'),defaultKeys),'overlayRowDec');
  assert.equal(shortcutAction(event('0'),defaultKeys),'overlayRowInc');
  assert.equal(shortcutAction(event('9'),defaultKeys,{protectedFocus:true}),'overlayRowDec');
  assert.equal(shortcutAction(event('0'),defaultKeys,{protectedFocus:true}),'overlayRowInc');
  assert.equal(shortcutAction(event('9'),defaultKeys,{pdfVisible:false}),'');
  assert.equal(shortcutAction(event('0'),defaultKeys,{pdfVisible:false}),'');
  for(const context of [{input:true},{editing:true},{dialog:true},{busy:true}]){
    assert.equal(shortcutAction(event('9'),defaultKeys,context),'');
    assert.equal(shortcutAction(event('0'),defaultKeys,context),'');
  }
  const custom=normalizeKeymap({...defaultKeys,overlayRowDec:'[',overlayRowInc:']'});
  assert.equal(shortcutAction(event('[',{altKey:false}),custom),'overlayRowDec');
  assert.equal(shortcutAction(event(']',{altKey:false}),custom),'overlayRowInc');
  assert.equal(shortcutAction(event('[',{altKey:false}),custom,{protectedFocus:true}),'');
  // Legacy 8-key settings migrate cleanly without colliding with custom bindings.
  const migrated=normalizeKeymap({...defaultScroll,...defaultPdfPages,pdfNext:'Alt+9'});
  assert.equal(migrated.pdfNext,'Alt+9');
  assert.equal(new Set(Object.values(migrated)).size,Object.keys(defaultKeys).length);
});

test('PDF folder file-switch shortcuts work across panes even before a PDF is loaded',()=>{
  assert.deepEqual(defaultPdfFiles,{pdfFilePrev:'Alt+Shift+PageUp',pdfFileNext:'Alt+Shift+PageDown',pdfFileMark:'Alt+M'});
  assert.equal(shortcutAction(event('PageUp',{shiftKey:true}),defaultKeys,{pdfLoaded:false,protectedFocus:true}),'pdfFilePrev');
  assert.equal(shortcutAction(event('PageDown',{shiftKey:true}),defaultKeys,{pdfLoaded:false,protectedFocus:true}),'pdfFileNext');
  assert.equal(shortcutAction(event('PageDown',{shiftKey:true}),defaultKeys,{pdfVisible:false}),'');
  const custom=normalizeKeymap({...defaultKeys,pdfFilePrev:'F9',pdfFileNext:'F10'});
  assert.equal(shortcutAction(event('F9',{altKey:false}),custom,{protectedFocus:true}),'pdfFilePrev');
  assert.equal(shortcutAction(event('F10',{altKey:false}),custom,{protectedFocus:true}),'pdfFileNext');
});

test('overlay selection shortcuts work only when PDF is visible and do not interrupt editing',()=>{
  const map=normalizeKeymap(defaultKeys);
  assert.equal(shortcutAction(event('j'),map,{protectedFocus:true}),'overlaySelectNext');
  assert.equal(shortcutAction(event('j',{shiftKey:true}),map,{protectedFocus:true}),'overlaySelectPrev');
  assert.equal(shortcutAction(event('j'),map,{pdfVisible:false}),'');
  assert.equal(shortcutAction(event('j'),map,{input:true}),'');
  assert.equal(shortcutAction(event('j'),map,{editing:true}),'');
});

test('grid cell navigation keys default to W/S/A/D, support custom remapping and disabling',()=>{
  assert.deepEqual(defaultGridNav,{cellUp:'W',cellDown:'S',cellLeft:'A',cellRight:'D'});
  assert.deepEqual(normalizeGridNav(null),defaultGridNav);
  assert.deepEqual(gridNavDirection({key:'w'},defaultGridNav),{delta:[-1,0],extend:false});
  assert.deepEqual(gridNavDirection({key:'s',shiftKey:true},defaultGridNav),{delta:[1,0],extend:true});
  assert.equal(gridNavDirection({key:'s',ctrlKey:true},defaultGridNav),null);
  assert.equal(gridNavDirection({key:'a',ctrlKey:true},defaultGridNav),null);
  assert.equal(gridNavDirection({key:'d',ctrlKey:true},defaultGridNav),null);
  const disabled=normalizeGridNav({cellUp:'',cellDown:'',cellLeft:'',cellRight:''});
  assert.deepEqual(disabled,{cellUp:'',cellDown:'',cellLeft:'',cellRight:''});
  assert.equal(gridNavDirection({key:'w'},disabled),null);
  const ijkl=normalizeGridNav({cellUp:'I',cellDown:'K',cellLeft:'J',cellRight:'L'});
  assert.deepEqual(gridNavDirection({key:'j'},ijkl),{delta:[0,-1],extend:false});
  assert.equal(gridNavDirection({key:'a'},ijkl),null);
  const altNav=normalizeGridNav({cellUp:'Alt+I',cellDown:'Alt+K',cellLeft:'Alt+J',cellRight:'Alt+L'});
  assert.deepEqual(gridNavDirection({key:'l',altKey:true},altNav),{delta:[0,1],extend:false});
});

test('all shortcuts can be disabled individually and new rotate/tabColor/focus shortcuts resolve',()=>{
  const disabled=normalizeKeymap({...defaultKeys,pdfRotate:'',tabColorMark:'',focusToggle:''});
  assert.equal(disabled.pdfRotate,'');
  assert.equal(disabled.tabColorMark,'');
  assert.equal(disabled.focusToggle,'');
  assert.equal(shortcutAction(event('r',{shiftKey:true}),disabled,{protectedFocus:true}),'');
  assert.equal(shortcutAction(event('c'),disabled,{protectedFocus:true}),'');
  assert.equal(shortcutAction(event('z'),disabled,{protectedFocus:true}),'');

  const full=normalizeKeymap(defaultKeys);
  assert.equal(shortcutAction(event('r',{shiftKey:true}),full,{protectedFocus:true}),'pdfRotate');
  assert.equal(shortcutAction(event('c'),full,{protectedFocus:true}),'tabColorMark');
  assert.equal(shortcutAction(event('1'),full,{pdfVisible:false,excelVisible:true,protectedFocus:true}),'focusExcel');
  assert.equal(shortcutAction(event('2'),full,{pdfVisible:true,excelVisible:false,protectedFocus:true}),'focusPdf');
  assert.equal(shortcutAction(event('z'),full,{protectedFocus:true}),'focusToggle');

  const customAlt=normalizeKeymap({...defaultKeys,tabColorMark:'Alt+/'});
  assert.equal(shortcutAction(event('/'),customAlt,{protectedFocus:true}),'tabColorMark');
  assert.equal(shortcutAction(event('c'),full,{excelVisible:false,pdfVisible:true,protectedFocus:true}),'tabColorMark');
  assert.equal(shortcutAction(event('h'),full,{excelVisible:false,pdfVisible:true,protectedFocus:true}),'cellFillMark');
});

test('tab color without report has an independent configurable shortcut',()=>{
  const legacy={...defaultKeys};delete legacy.tabColorNoReport;
  const keys=normalizeKeymap(legacy);
  assert.equal(keys.tabColorNoReport,'Alt+K');
  assert.equal(shortcutAction(event('k'),keys,{protectedFocus:true}),'tabColorNoReport');
  assert.equal(shortcutAction(event('k'),keys,{input:true}),'');
  assert.equal(shortcutAction(event('k'),keys,{editing:true}),'');
  assert.equal(shortcutAction(event('k'),keys,{dialog:true}),'');
  const custom=normalizeKeymap({...keys,tabColorNoReport:'Alt+Shift+K'});
  assert.equal(shortcutAction(event('k',{shiftKey:true}),custom,{protectedFocus:true}),'tabColorNoReport');
  assert.equal(shortcutAction(event('k'),normalizeKeymap({...keys,tabColorNoReport:''})),'');
  const collision=normalizeKeymap({...legacy,pdfInvert:'Alt+K'});
  assert.equal(collision.pdfInvert,'Alt+K');
  assert.notEqual(collision.tabColorNoReport,'Alt+K');
});

test('formatShortcut formats platform modifiers and special key names consistently',()=>{
  assert.equal(formatShortcut('',false),'Đã tắt');
  assert.equal(formatShortcut('Mod+Shift+Plus',false),'Ctrl+Shift+[+]');
  assert.equal(formatShortcut('Mod+Alt+ArrowUp',true),'⌘+⌥+↑');
  assert.equal(formatShortcut('Alt+Space',false),'Alt+Space');
});
