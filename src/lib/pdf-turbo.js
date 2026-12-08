// Keep the source transfer and rendered-page budgets independent.
import {renderPlan,pageKey} from './pdf-cache.js';
export const MiB=1024*1024;
export const PDF_TURBO=Object.freeze({workers:2,cacheBytes:96*MiB,maxPages:12,ahead:6,behind:2,fullReadBytes:8*MiB,chunk:1*MiB,readBlock:4*MiB});
export function turboSettings(memoryGiB){
  // WebKitGTK commonly does not expose deviceMemory: use the bounded default.
  return {...PDF_TURBO,...(memoryGiB>0&&memoryGiB<=4?{cacheBytes:48*MiB,workers:1,maxPages:7,ahead:3,behind:1}:{})};
}
export function rasterScale(width,height,dpr=1){
  return Math.min(dpr||1,1.5,4096/Math.max(width,height),Math.sqrt(3_500_000/(width*height)));
}
export function rasterBytes(p,dpr=1){
  const d=rasterScale(p.width,p.height,dpr);
  return Math.ceil(p.width*d)*Math.ceil(p.height*d)*4;
}
export function turboPlan(pages,start,end,direction,angle,settings=PDF_TURBO,dpr=1,editPage=0){
  if(!pages.length)return {items:[],pinned:[]};
  const budget=settings.cacheBytes*.80;
  const visible=pages.slice(start,end+1), adjacent=pages.slice(Math.max(0,start-1),end+2);
  const edited=pages[editPage-1];
  const urgent=new Set(visible.map(p=>p.n));
  if(edited)urgent.add(edited.n);
  const pinnedPages=[...adjacent,...(edited?[edited]:[])];
  const pinned=new Set(pinnedPages.map(p=>pageKey(p,angle)));
  // Visible pages first, then mounted neighbours, then directional warm-up.
  const ordered=[...visible,...(edited?[edited]:[]),...adjacent,...renderPlan(pages,start,end,direction,settings.ahead,settings.behind)];
  const items=[],seen=new Set();let estimated=0;
  for(const p of ordered){
    const key=pageKey(p,angle);if(seen.has(key))continue;seen.add(key);
    const bytes=rasterBytes(p,dpr);
    if(!pinned.has(key)&&(items.length>=settings.maxPages||estimated+bytes>budget))continue;
    items.push({key,page:p,urgent:urgent.has(p.n)});estimated+=bytes;
  }
  return {items,pinned:[...pinned]};
}
export async function readPdfBytes(read,start,end,{alive=()=>true,block=PDF_TURBO.readBlock}={}){
  if(!Number.isSafeInteger(start)||!Number.isSafeInteger(end)||start<0||end<start||!Number.isSafeInteger(block)||block<1||block>PDF_TURBO.readBlock)throw new Error('Khoảng đọc PDF không hợp lệ.');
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
