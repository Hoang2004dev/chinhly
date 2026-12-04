import test from 'node:test';
import assert from 'node:assert/strict';
import {RenderCache,renderPlan,pageKey} from '../src/lib/pdf-cache.js';
const pause=()=>new Promise(r=>setTimeout(r,0));
test('PDF plan prioritizes visible pages and anticipates both directions',()=>{
 const pages=Array.from({length:40},(_,i)=>({n:i+1,width:600}));
 const down=renderPlan(pages,10,11,1).map(p=>p.n),up=renderPlan(pages,10,11,-1).map(p=>p.n);
 assert.deepEqual(down.slice(0,4),[11,12,13,10]);assert.deepEqual(up.slice(0,4),[11,12,10,13]);
 assert.ok(down.includes(22));assert.ok(up.includes(1));assert.equal(new Set(down).size,down.length);
 assert.notEqual(pageKey(pages[0],0),pageKey(pages[0],90));
});
test('cache deduplicates renders, reuses canvas and bounds memory',async()=>{
 let renders=0;const cache=new RenderCache(async n=>{renders++;return {n,width:10,height:10}},{limit:800,workers:2});
 const a=cache.request('1',1),b=cache.request('1',1);assert.equal(a,b);
 assert.equal(await a,await b);assert.equal((await cache.request('1',1)).n,1);assert.equal(renders,1);
 await cache.request('2',2);await cache.request('3',3);assert.ok(cache.bytes<=800);assert.equal(cache.get('1'),null);
 cache.clear();assert.equal(cache.bytes,0);
});
test('jump cancels obsolete work, visible page runs before background',async()=>{
 const calls=[];const cache=new RenderCache((n,signal)=>new Promise((resolve,reject)=>{
  calls.push(n);if(n===1){signal.addEventListener('abort',()=>reject(new Error('cancel')),{once:true});return;}
  resolve({n,width:10,height:10});
 }),{workers:1});
 const first=cache.request('1',1);await pause();cache.plan([{key:'7',args:7},{key:'8',args:8}],['7']);
 await assert.rejects(first,{name:'AbortError'});const visible=await cache.request('7',7);assert.equal(visible.n,7);await pause();assert.deepEqual(calls,[1,7,8]);cache.clear();
});
