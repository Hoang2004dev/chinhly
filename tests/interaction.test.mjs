import test from 'node:test';
import assert from 'node:assert/strict';
import {editorMove,dragSize} from '../src/lib/interaction.js';
import {DisplayHeights} from '../src/lib/display-heights.js';
test('Enter can stay or move down; Shift Enter and Tab navigation',()=>{
  assert.deepEqual(editorMove('Enter',false,false),[0,0]);
  assert.deepEqual(editorMove('Enter',false,true),[1,0]);
  assert.deepEqual(editorMove('Enter',true,true),[-1,0]);
  assert.deepEqual(editorMove('Tab',true,true),[0,-1]);
});
test('resize converts screen delta to workbook px and clamps to Excel bounds',()=>{
  assert.equal(dragSize('cols',80,40,2),100);
  assert.equal(dragSize('rows',24,-200,1),8);
  assert.equal(dragSize('rows',24,900,1),545);
  assert.equal(dragSize('cols',80,4000,1),1785);
});
test('manually resized row stays fixed even if content wraps',()=>{
  const h=new DisplayHeights(3,{2:25},1,new Set([2]));
  h.measure('A2',2,2,100);h.measure('A3',3,3,50);
  assert.deepEqual([...h.offsets()],[0,24,49,99]);
});
test('every built-in reload shortcut is recognised so unsaved work is never dropped', async () => {
  const { isReloadKey } = await import('../src/lib/keys.js');
  for (const code of ['F5', 'Shift+F5', 'Mod+F5', 'Mod+Shift+F5', 'Mod+R', 'Mod+Shift+R']) assert.ok(isReloadKey(code), code);
  for (const code of ['R', 'Shift+R', 'Alt+R', 'F6', 'Mod+S', '']) assert.ok(!isReloadKey(code), code);
});
