import test from 'node:test';
import assert from 'node:assert/strict';
import {defaultOverlay,normalizeOverlay,overlayColumn,overlayColumns,overlayHighlightBoxes,overlayTarget,overlayCells,assertOverlayEdit,overlayHighlightFormat,overlaySurfaceHeight} from '../src/lib/text-overlay.js';
import {layoutPages,pageAt} from '../src/lib/pdf-view.js';
function fixture(){const model={name:'188-713',maxRow:7,maxCol:8,cells:{H5:{text:'1,Giấy khai sinh,4',raw:'1,Giấy khai sinh,4'},H7:{text:'1,5,TLKS',raw:'1,5,TLKS'},D5:{text:'Trích yếu',raw:'Trích yếu'}},merges:[]};return {model,workbook:{},sheetId:'s1',editable:true};}
const at=(s,page,settings=defaultOverlay,total=3)=>overlayTarget(s,{page,total},settings);
test('grip toggles the mapped cell fill using the current color, including on formulas and empty cells',()=>{
  const s=fixture(), h5=s.model.cells.H5;
  h5.formula=true;
  h5.style={fill:'#336699'};
  const target=at(s,1);
  assert.equal(target.editable,false);
  assert.deepEqual(overlayHighlightFormat(target,s,'#bbccdd'),{fill:'#bbccdd'});
  h5.style.fill='#BBCCDD';
  assert.deepEqual(overlayHighlightFormat(target,s,'#bbccdd'),{fill:null});
  assert.deepEqual(overlayHighlightFormat(at(s,2),s,'#ff0000'),{fill:'#ff0000'});
  assert.throws(()=>overlayHighlightFormat(target,{...s,editable:false},'#ff0000'));
  assert.throws(()=>overlayHighlightFormat(target,{...s,workbook:{}},'#ff0000'));
  assert.throws(()=>overlayHighlightFormat(target,{...s,sheetId:'other'},'#ff0000'));
  s.model.merges=[{r1:5,r2:5,c1:7,c2:8}];
  assert.equal(at(s,1).highlightable,false);
  assert.throws(()=>overlayHighlightFormat(target,s,'#ff0000'));
  assert.equal(at(s,1,{column:7}).highlightable,true);
});
test('Google Sheets grip toggles the directly applied fill under conditional formatting',()=>{
  const s=fixture(), h5=s.model.cells.H5;
  s.workbook.liveSync=true;
  h5.style={fill:'#ffffff'};
  assert.deepEqual(overlayHighlightFormat(at(s,1),s,'#ffffff'),{fill:'#ffffff'});
  h5.enteredFormat={fill:{colorStyle:{rgbColor:{blue:1}},legacyColor:{red:1}}};
  assert.deepEqual(overlayHighlightFormat(at(s,1),s,'#0000ff'),{fill:null});
});
test('exact page to row, empty row stays empty, preserves mixed codes',()=>{const s=fixture();assert.equal(at(s,1).text,'1,Giấy khai sinh,4');assert.equal(at(s,1).address,'H5');assert.equal(at(s,2).text,'');assert.equal(at(s,2).address,'H6');assert.equal(at(s,3).text,'1,5,TLKS');assert.equal(at(s,3).address,'H7');});
test('auto column and adjustable first row; no fallback on missing column',()=>{const s=fixture();assert.equal(overlayColumn({maxCol:2},0),2);assert.equal(overlayColumn({maxCol:7},0),4);assert.equal(at(s,1,{firstRow:7,column:8}).text,'1,5,TLKS');assert.equal(at(s,1,{column:9}).ready,false);assert.equal(at(s,1,{column:4}).text,'Trích yếu');});
test('out of bounds and row count warning',()=>{const s=fixture();assert.equal(at(s,4,defaultOverlay,4).ready,false);assert.match(at(s,1,defaultOverlay,4).warning,/3 dòng/);assert.equal(at(s,1).warning,'');});
test('whole row and read only/protected/formula/merged cells cannot edit',()=>{const s=fixture();assert.equal(at(s,1,{column:-1}).editable,false);assert.match(at(s,1,{column:-1}).text,/Trích yếu/);s.model.cells.H5.formula=true;assert.equal(at(s,1).editable,false);delete s.model.cells.H5.formula;s.model.merges=[{r1:5,r2:5,c1:7,c2:8}];assert.equal(at(s,1).editable,false);s.model.merges=[];s.editable=false;assert.equal(at(s,1).editable,false);});
test('edit locked to original workbook/sheet/model/address/raw',()=>{const s=fixture(),t=at(s,1);assert.doesNotThrow(()=>assertOverlayEdit(t,s));assert.throws(()=>assertOverlayEdit(t,{...s,sheetId:'other'}));assert.throws(()=>assertOverlayEdit(t,{...s,workbook:{}}));assert.throws(()=>assertOverlayEdit(t,{...s,model:{...s.model}}));assert.throws(()=>assertOverlayEdit({...t,address:'H6'},s));s.model.cells.H5.raw='new';assert.throws(()=>assertOverlayEdit(t,s));});
test('settings clamps invalid values and handles missing settings',()=>{assert.deepEqual(normalizeOverlay(),defaultOverlay);assert.deepEqual(normalizeOverlay(null),defaultOverlay);assert.equal(normalizeOverlay({firstRow:-4,size:300,imageOpacity:150,column:999}).firstRow,-4);assert.equal(normalizeOverlay({firstRow:-100001}).firstRow,-100000);assert.equal(normalizeOverlay({firstRow:100001}).firstRow,100000);assert.equal(normalizeOverlay({size:300}).size,90);assert.equal(normalizeOverlay({imageOpacity:150}).imageOpacity,100);assert.equal(normalizeOverlay({column:999}).column,512);});

test('negative and zero first rows persist and delay the first Excel row',()=>{
  const s=fixture();
  s.model.cells.H1={text:'First row',raw:'First row'};
  for(const firstRow of [-4,0]){
    const prefs=normalizeOverlay(JSON.parse(JSON.stringify(normalizeOverlay({firstRow:String(firstRow)}))));
    assert.equal(prefs.firstRow,firstRow);
    const total=s.model.maxRow-firstRow+1;
    for(let page=1;page<=1-firstRow;page++){
      const target=at(s,page,prefs,total);
      assert.equal(target.ready,false);
      assert.equal(target.editable,false);
      assert.equal(target.address,'');
    }
    const first=at(s,2-firstRow,prefs,total);
    assert.equal(first.address,'H1');
    assert.equal(first.text,'First row');
    assert.doesNotThrow(()=>assertOverlayEdit(first,s));
    assert.equal(at(s,total,prefs,total).address,'H7');
    assert.equal(first.warning,'');
  }
});
test('last short page can scroll to top without moving the mapping',()=>{const l=layoutPages(3,new Map(),{width:800,height:100},500,'fit',0);const h=700;assert.equal(overlaySurfaceHeight(l,h,false),l.height);const max=overlaySurfaceHeight(l,h,true)-h;assert.ok(max>=l.pages[2].y-12);assert.equal(pageAt(l.pages,max+24)+1,3);});

test('overlay color defaults to red for new and legacy preferences and rejects invalid colors',()=>{assert.equal(defaultOverlay.color,'#ff0000');assert.equal(normalizeOverlay({size:42}).color,'#ff0000');for(const color of [null,123,'red','#fff','#12345678','url(test)',''])assert.equal(normalizeOverlay({color}).color,'#ff0000');});
test('custom overlay color persists through settings JSON and never changes the workbook or mapping',()=>{const s=fixture(),before=JSON.stringify(s.model);const prefs=normalizeOverlay({color:'#00ABCC',size:45});assert.equal(prefs.color,'#00abcc');const restored=normalizeOverlay(JSON.parse(JSON.stringify(prefs)));assert.deepEqual(restored,prefs);assert.deepEqual(at(s,1,prefs),at(s,1));assert.equal(JSON.stringify(s.model),before);assert.equal(normalizeOverlay({...prefs,...defaultOverlay}).color,'#ff0000');});
test('multi-select columns render and filter only selected columns such as BCDF',()=>{
  const s=fixture();
  s.model.cells.B5={text:'Cot B',raw:'Cot B'};
  s.model.cells.C5={text:'Cot C',raw:'Cot C'};
  s.model.cells.D5={text:'Trích yếu',raw:'Trích yếu'};
  s.model.cells.F5={text:'Cot F',raw:'Cot F'};
  const prefs=normalizeOverlay({column:-2,columns:[6,2,4,3,2,999,-1]});
  assert.deepEqual(prefs.columns,[2,3,4,6]);
  const cells=overlayCells(s,{page:1,total:3},prefs);
  assert.deepEqual(cells.map(c=>c.address),['B5','C5','D5','F5']);
  assert.equal(cells.every(c=>c.editable),true);
  assert.equal(at(s,1,prefs).ready,true);
  assert.equal(at(s,1,prefs).address,'B5, C5, D5, F5');
  assert.equal(at(s,1,{column:-2,columns:[]}).ready,false);
  assert.equal(at(s,1,{column:-2,columns:[4]}).editable,true);
});

test('overlayColumns and overlayHighlightBoxes compute cell boxes and deduplicate merged cells',()=>{
  const m={maxRow:10,maxCol:8,merges:[{r1:5,c1:2,r2:6,c2:3}]};
  assert.deepEqual(overlayColumns(m,{column:-2,columns:[2,3,4,6,8]}),[2,3,4,6,8]);
  assert.deepEqual(overlayColumns(m,{column:8}),[8]);
  assert.deepEqual(overlayColumns(m,{column:-1}),[1,2,3,4,5,6,7,8]);
  const boxes=overlayHighlightBoxes(5,[2,3,4,6,8],m.merges,10,8);
  assert.deepEqual(boxes.map(b=>b.key),['5:2:6:3','5:4:5:4','5:6:5:6','5:8:5:8']);
  assert.deepEqual(overlayHighlightBoxes(0,[8],m.merges,10,8),[]);
});
