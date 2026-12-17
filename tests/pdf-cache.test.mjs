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
const item=n=>({key:String(n),args:n,urgent:true});
const raster=n=>({n,width:10,height:10});
const dispose=v=>{v.width=0;v.height=0;};
test('rolling window immediately releases old backing stores even below byte limit',async()=>{
 const cache=new RenderCache(async n=>raster(n),{limit:100000,dispose});
 cache.plan([item(1),item(2)],['1']);const old=await cache.request('1',1);await cache.request('2',2);
 cache.plan([item(3),item(4)],['3']);await cache.request('3',3);
 assert.equal(old.width,0);assert.equal(cache.get('1'),null);assert.equal(cache.get('2'),null);cache.clear();
});
test('mounted page survives plan change until consumer detaches',async()=>{
 const cache=new RenderCache(async n=>raster(n),{dispose});
 cache.plan([item(1)],['1']);const release=cache.hold('1');const old=await cache.request('1',1);
 cache.plan([item(2)],['2']);assert.equal(old.width,10);release();assert.equal(old.width,0);assert.equal(cache.get('1'),null);cache.clear();
});
test('late result from cancelled render is destroyed, not retained',async()=>{
 let finish;const cache=new RenderCache(n=>n===1?new Promise(r=>finish=r):Promise.resolve(raster(n)),{workers:1,dispose});
 const old=cache.request('1',1);await pause();cache.plan([item(2)],['2']);await assert.rejects(old,{name:'AbortError'});
 const value=raster(1);finish(value);await cache.request('2',2);assert.equal(value.width,0);assert.equal(cache.get('1'),null);cache.clear();
});
test('entry count is bounded even when pages are tiny; clear destroys all',async()=>{
 const cache=new RenderCache(async n=>raster(n),{limit:100000,maxEntries:3,dispose});const values=[];
 for(let n=1;n<=10;n++)values.push(await cache.request(String(n),n));
 assert.equal(cache.cache.size,3);assert.equal(values[0].width,0);assert.equal(values[9].width,10);cache.clear();assert.equal(values[9].width,0);assert.equal(cache.bytes,0);
});
test('old document hold cannot unprotect same key in a new document',async()=>{
 const cache=new RenderCache(async n=>raster(n),{dispose});const releaseOld=cache.hold('1');await cache.request('1',1);cache.clear();
 const releaseNew=cache.hold('1');const v=await cache.request('1',1);cache.plan([item(2)],['2']);releaseOld();assert.equal(v.width,10);releaseNew();assert.equal(v.width,0);cache.clear();
});
test('asynchronous idle maintenance never overlaps a render',async()=>{
 let finish;const calls=[];const cache=new RenderCache(async n=>{calls.push(n);return raster(n);},{onIdle:()=>new Promise(r=>finish=r)});
 await cache.request('1',1);await pause();assert.ok(finish);const next=cache.request('2',2);await pause();assert.deepEqual(calls,[1]);finish();await next;await pause();finish();
});
test('500-page sequential scroll does not accumulate canvases or lose current page',async()=>{
 const cache=new RenderCache(async n=>raster(n),{workers:2,maxEntries:12,limit:4800,dispose});let previous;
 for(let n=1;n<=500;n++){
  const items=Array.from({length:9},(_,i)=>n-2+i).filter(k=>k>0&&k<=500).map(item);
  const release=cache.hold(String(n));cache.plan(items,[String(n)]);const page=await cache.request(String(n),n);
  await Promise.all(items.map(x=>cache.request(x.key,x.args)));previous?.();previous=release;
  assert.equal(page.width,10);assert.ok(cache.cache.size<=12);assert.ok(cache.bytes<=4800);assert.ok([...cache.cache.keys()].every(k=>Number(k)>=n-2));
 }
 previous();cache.clear();assert.equal(cache.bytes,0);
});
test('configure scales worker concurrency up and trims excess entries when toggled off',async()=>{
 const gates=[];
 const cache=new RenderCache(n=>new Promise(r=>gates.push(()=>r(raster(n)))),{workers:1,maxEntries:4,limit:10000,dispose});
 const p1=cache.request('1',1),p2=cache.request('2',2),p3=cache.request('3',3);
 await pause();assert.equal(cache.running,1);
 cache.configure({workers:3,maxEntries:6,limit:20000});
 await pause();assert.equal(cache.running,3);
 while(gates.length)gates.shift()();
 await Promise.all([p1,p2,p3]);
 assert.equal(cache.cache.size,3);
 cache.configure({workers:1,maxEntries:2,limit:800});
 assert.equal(cache.cache.size,2);assert.ok(cache.bytes<=800);
 cache.clear();
});
