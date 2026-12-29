// Đẩy nhiều file Excel lên Google Sheet, mỗi file thành một tab.
import {runCatalogBatch} from './catalog-batch.js';

const MAX_TAB_NAME=100;

/** Tên tab là tên file bỏ phần mở rộng. */
export function tabNameOf(fileName) {
  return String(fileName||'').normalize('NFC').replace(/\.(?:xlsx|xlsm|xlsb|xls)$/i,'').trim();
}

/** Google không phân biệt hoa thường. Dấu tiếng Việt có thể được lưu theo hai cách nên phải chuẩn hóa. */
export function nameKey(name) {
  return String(name||'').normalize('NFC').trim().replace(/\s+/g,' ').toLowerCase();
}

/** Chuẩn hóa kết quả danh sách tab (chấp nhận mảng hoặc object `{ tabs: [...] }`). */
export function normalizeTabList(tabs) {
  if (Array.isArray(tabs)) return tabs;
  if (tabs && Array.isArray(tabs.tabs)) return tabs.tabs;
  return null;
}

/**
 * status: 'new' đẩy được · 'exists' đã có tab cùng tên · 'repeat' trùng file khác trong danh sách ·
 * 'invalid' không đẩy được · 'unknown' chưa đọc được danh sách tab (tabs = null).
 */
export function classifyFiles(files,tabs) {
  const list=normalizeTabList(tabs);
  const existing=new Map((list||[]).map(t=>[nameKey(t.name),t])),seen=new Map();
  return files.map(file=>{
    const tabName=tabNameOf(file.name),key=nameKey(tabName);
    const as=(status,reason='')=>({...file,tabName,status,reason});
    if(!/\.(?:xlsx|xlsm)$/i.test(file.name))return as('invalid','Định dạng cũ. Hãy mở bằng Excel và lưu lại thành .xlsx.');
    if(!key)return as('invalid','Tên file trống.');
    if([...tabName].length>MAX_TAB_NAME)return as('invalid','Tên file dài quá 100 ký tự nên không đặt làm tên tab được.');
    const tab=existing.get(key);
    if(tab)return as('exists','Google Sheet đã có tab “'+tab.name+'”'+(tab.hidden?' (đang ẩn)':'')+'.');
    if(seen.has(key))return as('repeat','Trùng tên với file “'+seen.get(key)+'” trong danh sách.');
    seen.set(key,file.name);
    return as(list?'new':'unknown');
  });
}

/** Các file từ fromId đến toId, gồm cả hai đầu; tự đảo nếu chọn ngược. */
export function filesInRange(files,fromId,toId) {
  const a=files.findIndex(f=>f.id===fromId),b=files.findIndex(f=>f.id===toId);
  return a<0||b<0?[]:files.slice(Math.min(a,b),Math.max(a,b)+1);
}

/**
 * read(id) → bytes; convert(bytes, tabName) → {tab, warnings}; send(upload) → {id, name}.
 * Chạy lần lượt từng file. Mỗi file là một lần ghi nguyên tử nên dừng lúc nào cũng không có tab dở dang.
 */
export function uploadExcelFiles({files,read,convert,send,...options}) {
  return runCatalogBatch({
    ...options,tabs:files,apply:true,
    call:async file=>{
      const {tab,warnings}=await convert(await read(file.id),file.tabName);
      const created=await send({...tab,title:file.tabName});
      return {id:created.id,name:created.name,warnings};
    },
  });
}
