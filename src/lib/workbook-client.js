export class WorkbookClient {
  constructor(){
    this.worker=new Worker(new URL('./workbook-worker.js',import.meta.url),{type:'module'});
    this.pending=new Map();this.serial=0;
    this.worker.onmessage=({data})=>{
      const waiter=this.pending.get(data.key);if(!waiter)return;
      this.pending.delete(data.key);
      if(data.error)waiter.reject(Error(data.error));else waiter.resolve(data.result);
    };
    this.worker.onerror=ev=>this.close(ev.message||'Luồng xử lý Excel bị gián đoạn.');
    this.worker.onmessageerror=()=>this.close('Lỗi truyền dữ liệu Excel.');
  }
  call(action,...args){
    if(!this.worker)return Promise.reject(Error('Workbook đã đóng.'));
    const key=++this.serial;
    return new Promise((resolve,reject)=>{
      this.pending.set(key,{resolve,reject});
      try{this.worker.postMessage({key,action,args},[]);}
      catch(error){this.pending.delete(key);reject(error);}
    });
  }
  open(bytes){return this.call('open',bytes);}
  info(){return this.call('info');}
  sheet(id){return this.call('sheet',id);}
  edit(id,changes){return this.call('edit',id,changes);}
  markCell(id,change){return this.call('markCell',id,change);}
  editMany(batches){return this.call('editMany',batches);}
  readUpload(title){return this.call('readUpload',title);}
  readSerials(tabs){return this.call('readSerials',tabs);}
  writeSerials(batches,restore=false){return this.call('writeSerials',batches,restore);}
  readHighlights(tabs){return this.call('readHighlights',tabs);}
  writeHighlights(batches){return this.call('writeHighlights',batches);}
  formatCatalog(id,name,options,apply=false,group=''){return this.call('formatCatalog',id,name,options,apply,group);}
  rows(id,options){return this.call('rows',id,options);}
  cols(id,options){return this.call('cols',id,options);}
  merge(id,range,mode='merge'){return this.call('merge',id,range,mode);}
  layout(id,options){return this.call('layout',id,options);}
  sheetAction(id,action,value){return this.call('sheetAction',id,action,value);}
  sortTabs(before,after){return this.call('sortTabs',before,after);}
  printTabs(){return this.call('printTabs');}
  clearTabColors(items){return this.call('clearTabColors',items);}
  setTabColors(items,targetColor){return this.call('setTabColors',items,targetColor);}
  undo(){return this.call('undo');}
  redo(){return this.call('redo');}
  markSaved(keepHistory=false){return this.call('markSaved',keepHistory);}
  exportBytes(currentSheet){return this.call('exportBytes',currentSheet);}
  close(reason='Workbook đã đóng.'){
    this.worker?.terminate();this.worker=null;
    for(const {reject} of this.pending.values())reject(Error(reason));
    this.pending.clear();
  }
}
