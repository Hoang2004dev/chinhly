// Bounded, directional cache. DOM consumers hold their canvases until detached.
export function pageKey(p,rotation,dpr=1,fast=false){return `${p.n}:${Math.round(p.width)}:${rotation}:${Math.min(dpr,fast?1:1.5)}${fast?':fast':''}`;}
export function renderPlan(pages,first,last,direction=1,ahead=10,behind=4){
  if(!pages.length)return [];
  const result=[];
  for(let i=first;i<=last;i++)if(pages[i])result.push(pages[i]);
  for(let d=1;d<=Math.max(ahead,behind);d++){
    const forward=direction>=0?last+d:first-d,back=direction>=0?first-d:last+d;
    if(d<=ahead&&pages[forward])result.push(pages[forward]);
    if(d<=behind&&pages[back])result.push(pages[back]);
  }
  return result;
}
export class RenderCache{
  constructor(render,{limit=96*1024*1024,workers=2,maxEntries=12,dispose=()=>{},onIdle=()=>{}}={}){
    Object.assign(this,{render,limit,workers,maxEntries,dispose,onIdle});
    this.cache=new Map();this.jobs=new Map();this.wanted=new Map();this.pinned=new Set();this.held=new Map();
    this.running=0;this.bytes=0;this.queued=false;this.planned=false;this.idlePending=false;this.maintenance=false;
  }
  configure({limit=this.limit,workers=this.workers,maxEntries=this.maxEntries}={}){
    this.limit=limit;this.workers=workers;this.maxEntries=maxEntries;
    this.trim();this.schedule();
  }
  get(key){const e=this.cache.get(key);if(!e)return null;this.cache.delete(key);this.cache.set(key,e);return e.value;}
  hold(key){
    const held=this.held;held.set(key,(held.get(key)||0)+1);let released=false;
    return ()=>{if(released)return;released=true;const n=held.get(key)||0;if(n<=1)held.delete(key);else held.set(key,n-1);if(held===this.held){this.prune();this.trim();}};
  }
  protected(key){return this.pinned.has(key)||this.held.has(key);}
  evict(key){const e=this.cache.get(key);if(!e)return;this.cache.delete(key);this.bytes-=e.size;this.dispose(e.value);}
  request(key,args,priority=0){
    const cached=this.get(key);if(cached)return Promise.resolve(cached);
    const old=this.jobs.get(key);if(old&&!old.controller.signal.aborted){old.priority=Math.min(priority,old.priority);return old.promise;}
    const controller=new AbortController();let resolve,reject;
    const promise=new Promise((a,b)=>{resolve=a;reject=b;});promise.catch(()=>{});
    const job={key,args,priority,controller,promise,resolve,reject,started:false};this.jobs.set(key,job);this.idlePending=true;this.schedule();return promise;
  }
  plan(items,pinned){
    this.planned=true;this.wanted=new Map(items.map((x,i)=>[x.key,i]));this.pinned=new Set(pinned);
    this.prune();
    for(const job of this.jobs.values())if(this.wanted.has(job.key))job.priority=this.wanted.get(job.key);
    const urgent=items.filter(x=>x.urgent??this.pinned.has(x.key));
    const waiting=urgent.filter(x=>!this.cache.has(x.key)&&!this.jobs.get(x.key)?.started).length;
    const needed=Math.max(0,waiting-(this.workers-this.running));
    if(needed){
      const victims=[...this.jobs.values()].filter(j=>j.started&&!this.protected(j.key)).sort((a,b)=>b.priority-a.priority);
      for(const j of victims.slice(0,needed))this.cancel(j);
    }
    for(const [i,x] of items.entries()){
      // Planning is not a user access; do not refresh LRU for cached speculative pages.
      if(!this.cache.has(x.key))this.request(x.key,x.args,i).catch(()=>{});
    }
    this.trim();this.schedule();
  }
  cancel(job){job.controller.abort();if(this.jobs.get(job.key)===job)this.jobs.delete(job.key);job.reject(new DOMException('Render cancelled','AbortError'));}
  prune(){
    if(!this.planned)return;
    for(const job of this.jobs.values())if(!this.wanted.has(job.key)&&!this.protected(job.key))this.cancel(job);
    for(const key of this.cache.keys())if(!this.wanted.has(key)&&!this.protected(key))this.evict(key);
  }
  trim(){
    if(this.bytes<=this.limit&&this.cache.size<=this.maxEntries)return;
    // Old/unplanned pages first. Among retained pages prefer the closest pages;
    // Map order breaks ties by last real access (oldest first).
    const rank=k=>this.wanted.get(k)??Number.MAX_SAFE_INTEGER;
    const keys=[...this.cache.keys()].filter(k=>!this.protected(k)).sort((a,b)=>rank(b)-rank(a));
    for(const key of keys){if(this.bytes<=this.limit&&this.cache.size<=this.maxEntries)break;this.evict(key);}
  }
  schedule(){if(this.queued)return;this.queued=true;queueMicrotask(()=>{this.queued=false;this.pump();});}
  pump(){
    if(this.maintenance)return;
    while(this.running<this.workers){
      const job=[...this.jobs.values()].filter(j=>!j.started).sort((a,b)=>a.priority-b.priority)[0];
      if(!job){
        // PDF.js cleanup is asynchronous and must never overlap a render.
        if(!this.running&&this.idlePending){this.idlePending=false;this.maintenance=true;
          Promise.resolve().then(()=>this.onIdle()).catch(()=>{}).finally(()=>{this.maintenance=false;this.schedule();});}
        return;
      }
      job.started=true;this.running++;
      Promise.resolve().then(()=>{
        if(job.controller.signal.aborted)throw new DOMException('Render cancelled','AbortError');
        return this.render(job.args,job.controller.signal);
      }).then(value=>{
        if(job.controller.signal.aborted){this.dispose(value);return;}
        const size=value.width*value.height*4;
        this.evict(job.key);this.cache.set(job.key,{value,size});this.bytes+=size;
        this.prune();this.trim();job.resolve(value);
      },e=>job.reject(e)).finally(()=>{if(this.jobs.get(job.key)===job)this.jobs.delete(job.key);this.running--;this.schedule();});
    }
  }
  clear(){
    for(const j of this.jobs.values())this.cancel(j);
    for(const key of this.cache.keys())this.evict(key);
    this.wanted.clear();this.pinned.clear();this.held=new Map();this.planned=false;this.idlePending=true;this.schedule();
  }
}
