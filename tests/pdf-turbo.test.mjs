import test from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {PDF_TURBO,PDF_FAST,PDF_MAX_READ_BLOCK,MiB,turboSettings,turboPlan,rasterScale,rasterBytes,readPdfBytes} from '../src/lib/pdf-turbo.js';
import {RenderCache,pageKey} from '../src/lib/pdf-cache.js';
import {layoutPages,visiblePageRange} from '../src/lib/pdf-view.js';
const pages=(count,w=600,h=850)=>Array.from({length:count},(_,i)=>({n:i+1,width:w,height:h}));
test('rolling cache lowers memory and preserves raster quality',()=>{
 assert.equal(turboSettings(undefined).cacheBytes,96*MiB);assert.equal(turboSettings(4).workers,1);assert.equal(turboSettings(16).cacheBytes,96*MiB);assert.equal(PDF_TURBO.workers,2);
 assert.equal(rasterBytes({width:600,height:850},1),600*850*4);
});
test('small scans use a rolling window, never warm every page',()=>{
 const p=turboPlan(pages(120),0,1,1,0);
 assert.equal(p.items.length,8);assert.deepEqual(p.items.slice(0,3).map(x=>x.page.n),[1,2,3]);assert.equal(p.items.filter(x=>x.urgent).length,2);
 assert.equal(new Set(p.items.map(x=>x.key)).size,p.items.length);
});
test('large documents prefetch 6 ahead and 2 behind and keep the edit target',()=>{
 const source=pages(500),p=turboPlan(source,200,201,1,0,PDF_TURBO,1,499);
 assert.ok(p.items.some(x=>x.page.n===208));assert.ok(!p.items.some(x=>x.page.n===209));assert.ok(p.items.some(x=>x.page.n===199));assert.ok(!p.items.some(x=>x.page.n===198));
 assert.ok(p.items.some(x=>x.page.n===499&&x.urgent));assert.ok(p.pinned.includes(pageKey(source[498],0)));
 const up=turboPlan(source,200,201,-1,0);assert.ok(up.items.some(x=>x.page.n===195));assert.ok(!up.items.some(x=>x.page.n===194));
 const huge=turboPlan(pages(500,3000,4500),200,201,1,0);assert.ok(huge.items.reduce((s,x)=>s+rasterBytes(x.page),0)<=PDF_TURBO.cacheBytes*.80);
});
test('continuous navigation keeps only the visible pages and one neighbor on either side',()=>{
 const layout=layoutPages(100,new Map(),{width:600,height:800},628,'fit',0);
 const current=layout.pages[39];
 const top=current.y-12;
 const [start,end]=visiblePageRange(layout.pages,top,current.y+current.height+4);
 assert.deepEqual([start,end],[39,39]);
 for(const direction of [-1,1]){
  const plan=turboPlan(layout.pages,start,end,direction,0,{...PDF_TURBO,ahead:1,behind:1});
  assert.equal(plan.items[0].page.n,40);
  assert.deepEqual(plan.items.slice(1).map(item=>item.page.n).sort(),[39,41]);
  assert.deepEqual(plan.pinned,[pageKey(current,0)]);
 }
 const [finalStart,finalEnd]=visiblePageRange(layout.pages,layout.pages[99].y,layout.height+800);
 assert.deepEqual([finalStart,finalEnd],[99,99]);
});
test('large visible pages take precedence over neighbors within the raster budget',()=>{
 const source=pages(100,1600,2160), settings=turboSettings(4);
 const plan=turboPlan(source,20,22,1,0,settings,1.5);
 assert.deepEqual(plan.items.map(item=>item.page.n),[21,22,23]);
 assert.ok(plan.items.reduce((sum,item)=>sum+rasterBytes(item.page,1.5),0)<=settings.cacheBytes);
 assert.notEqual(pageKey(source[20],0,1),pageKey(source[20],0,1.5));
});
test('bounded source reads preserve exact bytes, offset and stop on cancellation',async()=>{
 const src=Uint8Array.from({length:37},(_,i)=>i),calls=[];
 const read=async(a,b)=>{calls.push([a,b]);return src.slice(a,b)};
 assert.deepEqual(await readPdfBytes(read,3,32,{block:8}),src.slice(3,32));assert.deepEqual(calls,[[3,11],[11,19],[19,27],[27,32]]);
 let active=true;await assert.rejects(readPdfBytes(async(a,b)=>{active=false;return src.slice(a,b)},0,37,{block:8,alive:()=>active}),{name:'AbortError'});
 await assert.rejects(readPdfBytes(async()=>new Uint8Array(0),0,2),/thiếu dữ liệu/);
 await assert.rejects(readPdfBytes(read,0,4,{block:0}),/không hợp lệ/);
});
test('cache retains wanted pages ahead of old pages; farthest wanted evicted first',async()=>{
 const cache=new RenderCache(async n=>({n,width:10,height:10}),{limit:1200,workers:1});
 await cache.request('old',0);await cache.request('near',1);await cache.request('far',3);
 cache.plan([{key:'visible',args:2,urgent:true},{key:'near',args:1},{key:'far',args:3}],['visible']);
 await cache.request('visible',2);assert.equal(cache.get('old'),null);assert.ok(cache.get('near'));assert.ok(cache.get('far'));
 cache.limit=800;cache.trim();assert.equal(cache.get('far'),null);assert.ok(cache.get('near'));assert.ok(cache.get('visible'));
 cache.clear();
});
test('fast PDF mode lowers per-page raster cost, widens prefetch window and toggles cleanly',()=>{
 const normal=turboSettings(8,false),fast=turboSettings(8,true);
 assert.equal(normal.fast,false);assert.equal(fast.fast,true);assert.equal(fast.hwa,true);
 assert.ok(fast.workers>normal.workers);assert.ok(fast.ahead>normal.ahead);assert.ok(fast.maxPages>normal.maxPages);
 assert.ok(fast.continuousAhead>normal.continuousAhead);
 assert.equal(fast.readBlock,PDF_MAX_READ_BLOCK);assert.equal(PDF_FAST.fullReadBytes,24*MiB);
 const lowNormal=turboSettings(4,false),lowFast=turboSettings(4,true);
 assert.equal(lowFast.workers,2);assert.ok(lowFast.ahead>lowNormal.ahead);assert.equal(lowFast.cacheBytes,64*MiB);

 const hiDpiPage={n:1,width:900,height:1273};
 assert.ok(rasterBytes(hiDpiPage,1.5,true)<rasterBytes(hiDpiPage,1.5,false)/2);
 assert.ok(rasterBytes(hiDpiPage,1,true)<rasterBytes(hiDpiPage,1,false));
 // Small narrow viewports stay at 1x CSS scale on dpr=1 so text stays legible.
 assert.equal(rasterScale(550,778,1,true),1);
 assert.notEqual(pageKey(hiDpiPage,0,1,false),pageKey(hiDpiPage,0,1,true));

 const source=pages(100,900,1273);
 const plan=turboPlan(source,10,10,1,0,fast,1.5);
 assert.ok(plan.items.some(x=>x.page.n===23));
 assert.ok(plan.items.every(x=>x.key.endsWith(':fast')));
 assert.ok(plan.items.reduce((s,x)=>s+rasterBytes(x.page,1.5,true),0)<=fast.cacheBytes*.80);
});
test('fast PDF mode is enabled by default without a PDF toolbar button and supports 8 MiB read blocks',async()=>{
 const src=Uint8Array.from({length:20},(_,i)=>i);
 assert.deepEqual(await readPdfBytes(async(a,b)=>src.slice(a,b),0,20,{block:PDF_MAX_READ_BLOCK}),src);
 await assert.rejects(readPdfBytes(async(a,b)=>src.slice(a,b),0,4,{block:PDF_MAX_READ_BLOCK+1}),/không hợp lệ/);

 const app=readFileSync(new URL('../src/App.svelte',import.meta.url),'utf8');
 const pdf=readFileSync(new URL('../src/lib/PdfPane.svelte',import.meta.url),'utf8');
 const focus=readFileSync(new URL('../src/lib/pdf/FocusBoxSettings.svelte',import.meta.url),'utf8');
 const doc=readFileSync(new URL('../src/lib/pdf/pdf-document.js',import.meta.url),'utf8');
 assert.match(app,/let pdfPagePosition=null, pdfPageDirection=null, pdfDark=false, pdfFast=true;/);
 assert.match(app,/JSON\.stringify\(\{[^}]*\bpdfFastMode:pdfFast\b[^}]*\}\)/);
 assert.match(app,/pdfFast=s\.pdfFastMode!==false/);
 assert.match(pdf,/export let pdfFast=true;/);
 assert.doesNotMatch(pdf,/pdf-fast-toggle|ontogglefast|>Tải nhanh</);
 assert.match(focus,/export let pdfFast = true;/);
 assert.match(pdf,/cache\.configure\(/);
 assert.match(doc,/willReadFrequently:\s*false/);
 assert.match(doc,/enableHWA:\s*speed\.hwa\s*===\s*true/);
});
