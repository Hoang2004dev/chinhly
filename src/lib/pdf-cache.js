// Bounded, prioritized render scheduler. Each key has at most one render in flight.
export function pageKey(p,rotation){return `${p.n}:${Math.round(p.width)}:${rotation}`;}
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
  constructor(render,{limit=96*1024*1024,workers=2,dispose=null}={}){
    this.render=render;this.limit=limit;this.workers=workers;this.dispose=dispose;this.cache=new Map();this.jobs=new Map();this.wanted=new Map();this.pinned=new Set();this.running=0;this.bytes=0;this.queued=false;
  }
  release(value){if(value!==undefined&&value!==null)try{this.dispose?.(value);}catch{}}
  owns(value){for(const e of this.cache.values())if(e.value===value)return true;return false;}
  get(key){const e=this.cache.get(key);if(!e)return null;this.cache.delete(key);this.cache.set(key,e);return e.value;}
  request(key,args,priority=0){
    const cached=this.get(key);if(cached)return Promise.resolve(cached);
    const old=this.jobs.get(key);if(old&&!old.controller.signal.aborted){old.priority=Math.min(priority,old.priority);return old.promise;}
    const controller=new AbortController();let resolve,reject;
    const promise=new Promise((a,b)=>{resolve=a;reject=b;});promise.catch(()=>{});
    const job={key,args,priority,controller,promise,resolve,reject,started:false};this.jobs.set(key,job);this.schedule();return promise;
  }
  plan(items,pinned){
    this.wanted=new Map(items.map((x,i)=>[x.key,i]));this.pinned=new Set(pinned);
    for(const job of this.jobs.values()){
      if(!this.wanted.has(job.key))this.cancel(job);
      else job.priority=this.wanted.get(job.key);
    }
    const waiting=items.some(x=>this.pinned.has(x.key)&&!this.cache.has(x.key)&&!this.jobs.get(x.key)?.started);
    if(waiting&&this.running>=this.workers){
      for(const job of this.jobs.values())if(job.started&&!this.pinned.has(job.key))this.cancel(job);
    }
    for(const [i,x] of items.entries())this.request(x.key,x.args,i).catch(()=>{});
    this.trim();this.schedule();
  }
  cancel(job){job.controller.abort();if(this.jobs.get(job.key)===job)this.jobs.delete(job.key);job.reject(new DOMException('Render cancelled','AbortError'));}
  trim(){
    for(const [key,e] of this.cache){if(this.bytes<=this.limit)break;if(this.pinned.has(key))continue;this.cache.delete(key);this.bytes-=e.size;this.release(e.value);}
  }
  schedule(){if(this.queued)return;this.queued=true;queueMicrotask(()=>{this.queued=false;this.pump();});}
  pump(){
    while(this.running<this.workers){
      const job=[...this.jobs.values()].filter(j=>!j.started).sort((a,b)=>a.priority-b.priority)[0];if(!job)return;
      job.started=true;this.running++;
      Promise.resolve().then(()=>this.render(job.args,job.controller.signal)).then(value=>{
        if(job.controller.signal.aborted){this.release(value);return;}
        const size=value.width*value.height*4;
        if(size<=this.limit){const old=this.cache.get(job.key);if(old){this.bytes-=old.size;if(old.value!==value)this.release(old.value);}this.cache.set(job.key,{value,size});this.bytes+=size;this.trim();}
        else{this.release(value);}
        job.resolve(value);
      },e=>job.reject(e)).finally(()=>{if(this.jobs.get(job.key)===job)this.jobs.delete(job.key);this.running--;this.schedule();});
    }
  }
  clear(){const old=[...this.cache.values()];for(const j of this.jobs.values())this.cancel(j);this.cache.clear();this.bytes=0;this.wanted.clear();this.pinned.clear();for(const e of old)this.release(e.value);}
}
