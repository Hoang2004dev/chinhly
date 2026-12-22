import {normalizeShifts} from './text-overlay.js';

export const shiftStorageKey='doi-chieu.overlay-rows.v1';
const LIMIT=300;

/** Hiệu chỉnh trang–hàng chỉ đúng cho đúng một cặp sheet và tệp PDF. */
export function shiftKey(book,sheetId,pdf){
  return book?.name&&sheetId&&pdf?.name?JSON.stringify([book.name,sheetId,pdf.name,pdf.size||0]):'';
}
export function loadShiftStore(storage){
  try{
    const raw=JSON.parse(storage.getItem(shiftStorageKey)||'{}');
    if(!raw||typeof raw!=='object'||Array.isArray(raw))return {};
    return Object.fromEntries(Object.entries(raw).map(([k,v])=>[k,normalizeShifts(v)]).filter(([,v])=>Object.keys(v).length));
  }catch{return {};}
}
// Khóa vừa dùng luôn nằm cuối, nên khi đầy sẽ bỏ hồ sơ lâu không đụng tới.
export function withShifts(store,key,shifts){
  if(!key)return store;
  const {[key]:_,...rest}=store,clean=normalizeShifts(shifts);
  const entries=Object.entries(rest);
  if(Object.keys(clean).length)entries.push([key,clean]);
  return Object.fromEntries(entries.slice(-LIMIT));
}
export function saveShiftStore(storage,store){
  try{storage.setItem(shiftStorageKey,JSON.stringify(store));return true;}catch{return false;}
}
