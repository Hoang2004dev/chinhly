const PREFIX='doi-chieu.tab-order.backup.v2:';

export function createOrderBackup(before,after){
  if(!Array.isArray(before)||!Array.isArray(after)||before.length!==after.length||!before.length)throw Error('Danh sách tab không hợp lệ.');
  const tabs=before.map(s=>({id:String(s.id),name:String(s.name)}));
  const ids=tabs.map(s=>s.id), next=after.map(String);
  const idSet=new Set(ids);
  if(idSet.size!==ids.length||new Set(next).size!==next.length||next.some(id=>!idSet.has(id)))throw Error('Danh sách tab không khớp.');
  return {version:1,at:Date.now(),before:tabs,after:next};
}

export function restoreOrder(backup,sheets){
  if(backup?.version!==1||!Array.isArray(backup.before)||!Array.isArray(backup.after))throw Error('Không có bản sao thứ tự tab hợp lệ.');
  const visible=sheets.filter(s=>s.visible!==false&&s.worksheet!==false);
  const current=visible.map(s=>String(s.id));
  if(current.length!==backup.after.length||current.some((id,i)=>id!==backup.after[i]))throw Error('Thứ tự hoặc số lượng tab đã thay đổi sau lần sắp xếp. Hãy kiểm tra thủ công để tránh ghi đè thay đổi mới.');
  const names=new Map(visible.map(s=>[String(s.id),String(s.name)]));
  if(backup.before.some(s=>names.get(s.id)!==s.name))throw Error('Có tab đã đổi tên hoặc không còn tồn tại. Hãy kiểm tra thủ công.');
  if(new Set(backup.before.map(s=>s.id)).size!==current.length)throw Error('Bản sao thứ tự tab không hợp lệ.');
  return backup.before.map(s=>s.id);
}

export function readOrderBackup(storage,key){
  if(!key)return null;
  try{return JSON.parse(storage.getItem(PREFIX+key)||'null');}catch{return null;}
}
export function writeOrderBackup(storage,key,backup){
  if(!key)return false;
  try{storage.setItem(PREFIX+key,JSON.stringify(backup));return true;}catch{return false;}
}
