import {WorkbookModel} from './workbook-model.js';
let model;
let chain=Promise.resolve();
const actions=new Set(['info','sheet','edit','editMany','markCell','readUpload','readSerials','writeSerials','readHighlights','writeHighlights','formatCatalog','layout','sheetAction','sortTabs','printTabs','clearTabColors','setTabColors','rows','cols','merge','undo','redo','exportBytes','markSaved']);
self.onmessage=({data})=>{
  chain=chain.then(async()=>{
    const {key,action,args}=data;
    try{
      let result;
      if(action==='open'){
        const next=new WorkbookModel();
        result=await next.open(args[0]);model=next;
      }else{
        if(!model || !actions.has(action))throw Error('Thao tác workbook không hợp lệ.');
        result=await model[action](...args);
      }
      self.postMessage({key,result},result instanceof Uint8Array?[result.buffer]:[]);
    }catch(error){self.postMessage({key,error:String(error?.message||error)});}
  });
};
