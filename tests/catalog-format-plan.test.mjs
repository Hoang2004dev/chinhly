import test from 'node:test';
import assert from 'node:assert/strict';
import {catalogFormatPlan,isCatalogCodeTab} from '../src/lib/catalog-format-plan.js';
const sheet=(data={})=>({name:'48-155-01',cells:{A1:{raw:'MỤC LỤC'},A4:{raw:'STT'},F8:{raw:'01-02'},H9:{raw:'001'}},merges:[],...data});
test('plans catalog format without modifying sheet contents or columns H+',()=>{
 const input=sheet();const before=structuredClone(input);const p=catalogFormatPlan(input);
 assert.deepEqual(input,before);assert.equal(p.lastRow,9);assert.deepEqual(p.widths,[46,140,100,310,110,75,70]);assert.equal(p.merges.length,3);assert.equal(p.body.bold,false);assert.equal(p.body.wrap,true);
});
test('does not merge cells with values, formulas, notes, comments, or overlapping merges',()=>{
 const s=sheet({cells:{B1:{formula:true},C2:{note:'keep'}},merges:[{r1:3,r2:3,c1:1,c2:4}]});
 const p=catalogFormatPlan(s,{comments:[{cell:'D1'}]});assert.equal(p.merges.length,0);assert.equal(p.warnings.length,3);
 const q=catalogFormatPlan(sheet(),{comments:[{cell:'B2'}]});assert.equal(q.merges.length,2);
});
test('ignores letter tabs unless specifically requested and leaves already merged headings alone',()=>{
 const s=sheet({name:'Tổng hợp',merges:[{r1:1,r2:1,c1:1,c2:7}]});assert.equal(catalogFormatPlan(s).skipped,true);assert.equal(catalogFormatPlan(s,{explicit:true}).merges.length,2);
});
test('isCatalogCodeTab recognizes numeric, hyphenated, dotted/comma and annotated catalog tabs while skipping text tabs',()=>{
 for(const name of ['48-155-01','6-24_1','11','1 (Hà)','48(TThaor)',' 75 (Hà)','211.1','213,1']){
  assert.equal(isCatalogCodeTab(name),true,name);
 }
 for(const name of ['DANH MỤC','Tổng hợp','Mẫu scan văn bản','Sheet1','1. Mục lục mẫu']){
  assert.equal(isCatalogCodeTab(name),false,name);
 }
});
