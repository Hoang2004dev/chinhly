import test from 'node:test';
import assert from 'node:assert/strict';
import {DisplayHeights} from '../src/lib/display-heights.js';
import {measureGoogleRows} from '../src/lib/google-display-heights.js';

const ctx={font:'',measureText:text=>({width:[...text].length*10})};
test('precomputes wrapped Google row heights while preserving explicit larger and hidden rows',()=>{
  const sheet={maxRow:5,maxCol:2,widths:{1:49,2:100},heights:{2:80,4:0},merges:[],cells:{
    A1:{text:'longwordlongword',style:{wrap:true,size:15}},
    A2:{text:'short',style:{wrap:true,size:15}},
    A3:{text:'longwordlongword',style:{wrap:false,size:15}},
    A4:{text:'longwordlongword',style:{wrap:true,size:15}}
  }};
  const rows=new DisplayHeights(5,sheet.heights,1);
  measureGoogleRows(sheet,rows,1,ctx);
  const a=rows.offsets();
  assert.ok(a[1]>24);assert.equal(a[2]-a[1],80);
  assert.equal(a[3]-a[2],24);assert.equal(a[4]-a[3],0);
});

test('uses combined merged-column width and respects fixed row sizes',()=>{
 const sheet={maxRow:3,maxCol:2,widths:{1:50,2:50},heights:{},merges:[{r1:1,r2:1,c1:1,c2:2}],cells:{
   A1:{text:'123456789',style:{wrap:true,size:15}},
   A2:{text:'123456789',style:{wrap:true,size:15}}
 }};
 const rows=new DisplayHeights(3,{},1,new Set([2]));measureGoogleRows(sheet,rows,1,ctx);
 const a=rows.offsets();assert.ok(a[1]<60);assert.equal(a[2]-a[1],24);
});
