// Keep the source transfer and rendered-page budgets independent.
import {renderPlan,pageKey} from './pdf-cache.js';
export const MiB=1024*1024;
export const PDF_MAX_READ_BLOCK=8*MiB;
export const PDF_TURBO=Object.freeze({
  workers:2,cacheBytes:96*MiB,maxPages:12,ahead:6,behind:2,
  continuousAhead:1,continuousBehind:1,idleCleanupPages:24,
  fullReadBytes:8*MiB,chunk:1*MiB,readBlock:4*MiB,fast:false,hwa:false
});
export const PDF_FAST=Object.freeze({
  workers:3,cacheBytes:128*MiB,maxPages:24,ahead:12,behind:4,
  continuousAhead:4,continuousBehind:2,idleCleanupPages:48,
  fullReadBytes:24*MiB,chunk:2*MiB,readBlock:8*MiB,fast:true,hwa:true
});
export function turboSettings(memoryGiB,fast=false){
  const lowMem=memoryGiB>0&&memoryGiB<=4;
  if(fast){
    return {...PDF_FAST,...(lowMem?{cacheBytes:64*MiB,workers:2,maxPages:14,ahead:6,behind:2,continuousAhead:2,continuousBehind:1,fullReadBytes:12*MiB}:{})};
  }
  // WebKitGTK commonly does not expose deviceMemory: use the bounded default.
  return {...PDF_TURBO,...(lowMem?{cacheBytes:48*MiB,workers:1,maxPages:7,ahead:3,behind:1}:{})};
}
export function rasterScale(width,height,dpr=1,fast=false){
  if(fast)return Math.min(dpr||1,1,1600/Math.max(width,height),Math.sqrt(900_000/(width*height)));
  return Math.min(dpr||1,1.5,4096/Math.max(width,height),Math.sqrt(3_500_000/(width*height)));
}
export function rasterBytes(p,dpr=1,fast=false){
  const d=rasterScale(p.width,p.height,dpr,fast);
  return Math.ceil(p.width*d)*Math.ceil(p.height*d)*4;
}
export function turboPlan(pages,start,end,direction,angle,settings=PDF_TURBO,dpr=1,editPage=0){
  if(!pages.length)return {items:[],pinned:[]};
  const fast=settings.fast===true;
  const visible=pages.slice(start,end+1);
  const adjacent=[pages[start-1],pages[end+1]].filter(Boolean);
  if(direction<0)adjacent.reverse();
  const edited=pages[editPage-1];
  const required=edited?[...visible,edited]:visible;
  const items=[],seen=new Set(),pinned=[];
  let estimated=0;
  function add(pages,budget,urgent=false){
    for(const p of pages){
      const key=pageKey(p,angle,dpr,fast);
      if(seen.has(key))continue;
      seen.add(key);
      const bytes=rasterBytes(p,dpr,fast);
      if(!urgent&&(items.length>=settings.maxPages||estimated+bytes>budget))continue;
      items.push({key,page:p,urgent});estimated+=bytes;
      if(urgent)pinned.push(key);
    }
  }
  add(required,settings.cacheBytes,true);
  add(adjacent,settings.cacheBytes);
  add(renderPlan(pages,start,end,direction,settings.ahead,settings.behind),settings.cacheBytes*.80);
  return {items,pinned};
}
export async function readPdfBytes(read,start,end,{alive=()=>true,block=PDF_TURBO.readBlock}={}){
  if(!Number.isSafeInteger(start)||!Number.isSafeInteger(end)||start<0||end<start||!Number.isSafeInteger(block)||block<1||block>PDF_MAX_READ_BLOCK)throw new Error('Khoảng đọc PDF không hợp lệ.');
  const check=()=>{if(!alive())throw new DOMException('Lượt mở PDF đã thay đổi.','AbortError');};
  check();
  if(end-start<=block){const data=await read(start,end);check();if(data.byteLength!==end-start)throw Error('Đọc PDF thiếu dữ liệu.');return data;}
  const data=new Uint8Array(end-start);
  for(let offset=start;offset<end;offset+=block){
    check();const next=Math.min(end,offset+block),bytes=await read(offset,next);check();
    if(bytes.byteLength!==next-offset)throw Error('Đọc PDF thiếu dữ liệu.');
    data.set(bytes,offset-start);
  }
  return data;
}
