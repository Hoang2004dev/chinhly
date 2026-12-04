import test from 'node:test';
import assert from 'node:assert/strict';
import {layoutPages,pageAt,wheelAmount} from '../src/lib/pdf-view.js';
import {chord,stepValue,validScroll} from '../src/lib/keys.js';
test('fit-width and independent PDF navigation handle mixed orientations',()=>{
  const size={width:600,height:800};
  const a=layoutPages(80,new Map([[2,{width:800,height:600}]]),size,628,'fit',0);
  assert.equal(a.pages[0].width,600);assert.equal(a.pages[0].height,800);
  assert.equal(a.pages[1].height,450);
  assert.equal(pageAt(a.pages,a.pages[72].y+1),72);
  assert.equal(pageAt(a.pages,1e10),79);
  const b=layoutPages(1,new Map(),size,628,1,90);
  assert.ok(Math.abs(b.pages[0].width-800*96/72)<0.001);
});
test('accelerators avoid composing and AltGr, separate platform modifiers and reserve typing keys',()=>{
  assert.equal(chord({key:'o',metaKey:true,shiftKey:true}),'Mod+Shift+O');
  assert.equal(chord({key:'ArrowDown',ctrlKey:true,altKey:true}),'Mod+Alt+ArrowDown');
  assert.equal(chord({key:'a',isComposing:true}),'');
  assert.equal(chord({key:'a',getModifierState:()=>true}),'');
  assert.equal(validScroll('Mod+S'),false);assert.equal(validScroll('X'),false);
  assert.equal(validScroll('F7'),true);assert.equal(validScroll('Alt+ArrowDown'),true);
  assert.equal(stepValue('33,5',80),33.5);assert.equal(stepValue('999999',80),80);
  assert.equal(wheelAmount({deltaMode:1,deltaY:3},160),160);
});
