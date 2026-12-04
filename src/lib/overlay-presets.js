import {normalizeOverlay} from './text-overlay.js';

export const presetStorageKey='doi-chieu.overlay-positions.v1';

// Only coordinates and their reference frame belong to a position preset.
export function overlayPosition(settings){
  const {x,y,anchor,positions}=normalizeOverlay(settings);
  return {x,y,anchor,positions};
}
export function normalizePresets(items){
  if(!Array.isArray(items))return [];
  const ids=new Set();
  return items.flatMap(item=>{
    if(!item||typeof item.id!=='string'||!item.id.trim()||ids.has(item.id)||
      typeof item.name!=='string'||!item.name.trim()||!item.layout||typeof item.layout!=='object'||Array.isArray(item.layout))return [];
    ids.add(item.id);
    return [{id:item.id,name:item.name.trim().slice(0,80),savedAt:Number.isFinite(item.savedAt)?item.savedAt:0,layout:overlayPosition(item.layout)}];
  });
}
export function nextPresetName(presets){
  const names=new Set(presets.map(p=>p.name));
  let n=1;
  while(names.has('Vị trí '+n))n++;
  return 'Vị trí '+n;
}
export function addPreset(presets,name,settings,id=crypto.randomUUID(),savedAt=Date.now()){
  name=String(name??'').trim();
  if(!name)throw Error('Nhập tên cho bộ vị trí cần lưu.');
  if(name.length>80)throw Error('Tên bộ vị trí tối đa 80 ký tự.');
  if(presets.some(p=>p.name.toLocaleLowerCase('vi')===name.toLocaleLowerCase('vi')))
    throw Error('Tên này đã có. Nhập tên khác để lưu thêm một bộ vị trí.');
  if(presets.some(p=>p.id===id))throw Error('Mã bộ vị trí đã tồn tại. Hãy thử lưu lại.');
  return [{id,name,savedAt,layout:overlayPosition(settings)},...presets];
}
export function loadPresets(storage){
  const raw=storage.getItem(presetStorageKey);
  if(!raw)return [];
  const data=JSON.parse(raw);
  if(data?.version!==1||!Array.isArray(data.presets))throw Error('Danh sách vị trí đã lưu không đúng định dạng.');
  return normalizePresets(data.presets);
}
export function savePresets(storage,presets){
  storage.setItem(presetStorageKey,JSON.stringify({version:1,presets:normalizePresets(presets)}));
}
