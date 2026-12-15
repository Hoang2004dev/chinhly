import test from 'node:test';
import assert from 'node:assert/strict';
import {layoutPages,pageAt,wheelAmount,capturePageAnchor,normalizePagePosition,pageStopTop,pdfSurfaceHeight,nextRotation} from '../src/lib/pdf-view.js';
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
test('saved PDF stopping position transfers between page sizes and zoom levels',()=>{
  const first={width:600,height:800}, measured=new Map([[2,{width:800,height:300}]]);
  const original=layoutPages(2,measured,first,628,'fit',0);
  const saved=normalizePagePosition(capturePageAnchor(original.pages,308,24).fraction);
  const restored=normalizePagePosition(JSON.parse(JSON.stringify(saved)));
  assert.equal(restored,.4);
  for(const zoom of ['fit',1.5]){
    const {pages}=layoutPages(2,measured,first,628,zoom,0);
    for(const probe of [12,24]){
      const top=pageStopTop(pages[1],restored,probe);
      assert.equal(pageAt(pages,top+probe),1);
      assert.ok(Math.abs(capturePageAnchor(pages,top,probe).fraction-restored)<1e-10);
    }
  }
  for(const value of [undefined,null,'0.4',NaN,Infinity])assert.equal(normalizePagePosition(value),null);
  assert.equal(normalizePagePosition(-1),0);
  assert.equal(normalizePagePosition(2),1);
});
test('the last short PDF page can reach either the default or a saved stopping position',()=>{
  const layout=layoutPages(3,new Map(),{width:800,height:100},500,'fit',0);
  const last=layout.pages.at(-1), viewHeight=700;
  for(const probe of [12,24])for(const position of [null,0,.85,1]){
    const top=pageStopTop(last,position,probe);
    const maxTop=pdfSurfaceHeight(layout,viewHeight,position,probe)-viewHeight;
    assert.ok(Math.abs(maxTop-top)<1e-10);
    assert.equal(pageAt(layout.pages,top+probe),last.n-1);
    assert.ok(top+probe<last.y+last.height);
  }
  assert.equal(pageStopTop(last,null,24),last.y-12);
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
test('PDF rotation steps cleanly through 90-degree and 180-degree cycles',()=>{
  let angle=0;
  for(const expected of [90,180,270,0]){
    angle=nextRotation(angle,90);
    assert.equal(angle,expected);
  }
  assert.equal(nextRotation(0,180),180);
  assert.equal(nextRotation(180,180),0);
  assert.equal(nextRotation(90,180),270);
  assert.equal(nextRotation(270,180),90);
  assert.equal(nextRotation(90,{type:'click'}),180);
});
