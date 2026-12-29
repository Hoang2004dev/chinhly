// Reject the UI operation immediately while allowing the underlying IPC to
// finish and clean up its own session. Never leave a late rejection unhandled.
export function cancelableOpen(signal, operation) {
  if(signal.aborted)return Promise.reject(Error('Đã hủy mở Google Sheets.'));
  return new Promise((resolve,reject)=>{
    let settled=false;
    const finish=(fn,value)=>{
      if(settled)return;
      settled=true;signal.removeEventListener('abort',abort);fn(value);
    };
    const abort=()=>finish(reject,Error('Đã hủy mở Google Sheets.'));
    signal.addEventListener('abort',abort,{once:true});
    Promise.resolve().then(()=>{if(!signal.aborted)return operation();}).then(value=>finish(resolve,value),error=>finish(reject,error));
  });
}
