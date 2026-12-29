export const defaultScroll = {excelUp:'Alt+ArrowUp', excelDown:'Alt+ArrowDown',
  pdfUp:'Mod+Alt+ArrowUp',pdfDown:'Mod+Alt+ArrowDown'};
export const defaultPdfPages = {pdfPrev:'Alt+PageUp',pdfNext:'Alt+PageDown',pdfFirst:'Alt+Home',pdfLast:'Alt+End'};
export const defaultPdfView = {pdfRotate:'Alt+Shift+R',pdfZoomIn:'Alt+Shift+I',pdfZoomOut:'Alt+Shift+O',pdfInvert:'Alt+N'};
export const defaultPdfFiles = {pdfFilePrev:'Alt+Shift+PageUp',pdfFileNext:'Alt+Shift+PageDown',pdfFileMark:'Alt+M'};
export const defaultExcelFiles = {excelFilePrev:'Alt+Shift+ArrowUp',excelFileNext:'Alt+Shift+ArrowDown',excelFileMark:'Alt+E'};
export const defaultSheetTools = {sheetPrev:'Alt+Shift+ArrowLeft',sheetNext:'Alt+Shift+ArrowRight',tabColorMark:'Alt+C',tabColorClear:'Alt+Shift+C',tabColorNoReport:'Alt+K'};
export const defaultCellFill = {cellFillMark:'Alt+H',cellFillClear:'Alt+Shift+H'};
export const defaultDailyReport = {dailyReportOpen:'Alt+B',dailyCheckRaSoat:'Alt+R',dailyCheckDay:'Alt+D'};
export const defaultPaneFocus = {focusExcel:'Alt+1',focusPdf:'Alt+2',focusToggle:'Alt+Z',toggleDarkMode:'Alt+Shift+T'};
export const defaultOverlayRow = {overlayRowDec:'Alt+9',overlayRowInc:'Alt+0'};
export const defaultOverlaySelect = {overlaySelectNext:'Alt+J',overlaySelectPrev:'Alt+Shift+J'};
export const defaultPdfPins = {overlayPinPage:'Alt+P'};
export const defaultPdfMagnifier = {pdfMagnifier:'Alt+L'};
export const defaultGridNav = {cellUp:'W',cellDown:'S',cellLeft:'A',cellRight:'D'};
export const defaultKeys = {...defaultScroll,...defaultPdfPages,...defaultPdfView,...defaultPdfFiles,...defaultExcelFiles,...defaultSheetTools,...defaultCellFill,...defaultDailyReport,...defaultPaneFocus,...defaultOverlayRow,...defaultOverlaySelect,...defaultPdfPins,...defaultPdfMagnifier};
export const reservedKeys = new Set(['Mod+O','Mod+Alt+O','Mod+Shift+O','Mod+S','Mod+Shift+S','Mod+F','Mod+G','Mod+Shift+G','Mod+H',
  'Mod+C','Mod+X','Mod+V','Mod+Z','Mod+Y','Mod+Shift+Z','Mod+D','Mod+A','Mod+PageUp','Mod+PageDown',
  'Mod+Shift+E','Mod+Shift+R','Mod+B','Mod+I','Mod+U','Mod+W','Mod+Q','Mod+N','Mod+P','Mod+R','Mod+T',
  'Alt+F4','Alt+Tab','Alt+ArrowLeft','Alt+ArrowRight',
  'Tab','Shift+Tab','Enter','Escape','F1','F2','F5','Shift+F5','F11']);
const modifierKeys=new Set(['Control','Alt','Meta','Shift','AltGraph','OS','Super','Hyper','Fn']);
const ignoredKeys=new Set([...modifierKeys,'Mod','Dead','Process','Unidentified']);
const keyAliases={' ':'Space',Spacebar:'Space','+':'Plus',Esc:'Escape',Del:'Delete'};
export function chord(e) {
  if(e.isComposing||e.getModifierState?.('AltGraph')||typeof e.key!=='string'||!e.key)return '';
  let raw=e.key;
  if(ignoredKeys.has(raw)){
    if(!(e.altKey||e.ctrlKey||e.metaKey))return '';
    const m=/^(?:Key([A-Z])|Digit([0-9]))$/.exec(e.code||'');
    if(!m)return '';
    raw=m[1]||m[2];
  }else if(e.keyCode===229&&!(e.altKey||e.ctrlKey||e.metaKey))return '';
  const key=Object.hasOwn(keyAliases,raw)?keyAliases[raw]:([...raw].length===1?raw.toUpperCase():raw);
  return [...(e.ctrlKey||e.metaKey?['Mod']:[]),...(e.altKey?['Alt']:[]),...(e.shiftKey?['Shift']:[]),key].join('+');
}
export function validScroll(key) {
  return Boolean(key) && !reservedKeys.has(key) && /^(?:(?:Mod|Alt|Shift)\+)*(?:Arrow(?:Up|Down|Left|Right)|PageUp|PageDown|Home|End|F(?:[1-9]|1[0-9]|2[0-4])|[A-Z0-9])$/.test(key)
    && !/^(?:Mod\+)?(?:Shift\+)?(?:Arrow(?:Up|Down|Left|Right)|PageUp|PageDown|Home|End)$/.test(key)
    && !/^Shift\+[A-Z0-9]$/.test(key)
    && (key.includes('+')||/^F\d+$/.test(key));
}
export function isPdfPageAction(action){return Object.hasOwn(defaultPdfPages,action);}
function validRecordedKey(value){
  if(typeof value!=='string'||!value||value.length>128)return false;
  let key=value;
  for(const prefix of ['Mod+','Alt+','Shift+'])if(key.startsWith(prefix))key=key.slice(prefix.length);
  return Boolean(key)&&key.trim()===key&&!/[+\u0000-\u001f\u007f]/.test(key)&&!ignoredKeys.has(key);
}
export function validShortcut(action,key){
  return validRecordedKey(key);
}
// Retain valid saved bindings, including the original four-key settings.
export function normalizeKeymap(saved={}) {
  const result={},used=new Set(),ids=Object.keys(defaultKeys);
  const hasSaved=saved&&typeof saved==='object';
  for(const id of ids){
    if(hasSaved&&Object.hasOwn(saved,id)&&saved[id]===''){result[id]='';continue;}
    const key=saved?.[id];
    if(validShortcut(id,key)&&!used.has(key)){result[id]=key;used.add(key);}
  }
  for(const id of ids){
    if(Object.hasOwn(result,id))continue;
    const key=[defaultKeys[id],...Object.values(defaultKeys),'Alt+Shift+PageUp','Alt+Shift+PageDown','Alt+Shift+Home','Alt+Shift+End','Alt+Shift+ArrowUp','Alt+Shift+ArrowDown','Alt+Shift+ArrowLeft','Alt+Shift+ArrowRight','Alt+Shift+1','Alt+Shift+2','Alt+Shift+M','Alt+Shift+E','Alt+Shift+B','Alt+Shift+R','Alt+Shift+D','Alt+Shift+C','Alt+Shift+H','Alt+Shift+I','Alt+Shift+O','Alt+Shift+L','Alt+Shift+P','Alt+Shift+Z','Alt+Shift+N']
      .find(value=>value&&!used.has(value));
    result[id]=key;used.add(key);
  }
  return result;
}
export function shortcutAction(e,keymap,{input=false,busy=false,editing=false,dialog=false,pdfVisible=true,pdfLoaded=true,excelVisible=true,protectedFocus=false}={}){
  if(input||busy||editing||dialog||e.defaultPrevented||e.keyCode===229)return '';
  const code=chord(e);
  if(!code)return '';
  const action=Object.keys(defaultKeys).find(id=>keymap[id]&&keymap[id]===code)||'';
  if(!action)return '';
  const allowCustomAlt=action.startsWith('tabColor')||action.startsWith('cellFill')||action.startsWith('sheet')||action.startsWith('focus')||action.startsWith('daily')||action.startsWith('overlaySelect')||action==='toggleDarkMode';
  // Plain/reserved bindings still keep Excel grid, inputs and button actions intact when focused there.
  if(protectedFocus&&!validScroll(code)&&!(allowCustomAlt&&(code.includes('Alt+')||code.includes('Mod+'))&&!reservedKeys.has(code)))return '';
  if(action.startsWith('pdfFile')){if(!pdfVisible)return '';}
  else if(action.startsWith('excelFile')){if(!excelVisible)return '';}
  else if(action.startsWith('daily')||action.startsWith('focus')||action.startsWith('sheet')||action.startsWith('tabColor')||action.startsWith('cellFill')||action==='toggleDarkMode'){}
  else if(action.startsWith('pdf')&&(!pdfVisible||!pdfLoaded)||action.startsWith('excel')&&!excelVisible||action.startsWith('overlay')&&!pdfVisible)return '';
  return action;
}
export function normalizeGridNav(saved) {
  const result={},used=new Set(),ids=Object.keys(defaultGridNav);
  const hasSaved=saved&&typeof saved==='object';
  for(const id of ids){
    if(hasSaved&&Object.hasOwn(saved,id)){
      const raw=saved[id];
      if(raw===''){result[id]='';continue;}
      if(validRecordedKey(raw)&&!used.has(raw)){result[id]=raw;used.add(raw);continue;}
    }
    const fallback=defaultGridNav[id];
    result[id]=used.has(fallback)?'':fallback;
    if(result[id])used.add(result[id]);
  }
  return result;
}
const navDeltas={cellUp:[-1,0],cellDown:[1,0],cellLeft:[0,-1],cellRight:[0,1]};
export function gridNavDirection(e,navKeys=defaultGridNav){
  const code=chord(e);
  if(!code)return null;
  for(const [id,delta] of Object.entries(navDeltas)){
    if(navKeys?.[id]&&navKeys[id]===code)return {delta,extend:false};
  }
  if(e.shiftKey){
    const withoutShift=code.replace(/(^|\+)Shift\+/,'$1');
    if(withoutShift&&withoutShift!==code){
      for(const [id,delta] of Object.entries(navDeltas)){
        if(navKeys?.[id]&&navKeys[id]===withoutShift)return {delta,extend:true};
      }
    }
  }
  return null;
}
export function stepValue(text,fallback) {
  const n=Number(String(text).trim().replace(',','.'));
  return Number.isFinite(n)&&n>=1&&n<=5000?n:fallback;
}
const isApplePlatform=()=>typeof navigator!=='undefined'&&/Mac|iPhone|iPad/.test(navigator.platform||'');
export function formatShortcut(code,apple=isApplePlatform()) {
  if(!code)return 'Đã tắt';
  const map={Mod:apple?'⌘':'Ctrl',Alt:apple?'⌥':'Alt',Space:'Space',Plus:'[+]',ArrowUp:'↑',ArrowDown:'↓',ArrowLeft:'←',ArrowRight:'→'};
  return String(code).split('+').map(k=>map[k]||k).join('+');
}
