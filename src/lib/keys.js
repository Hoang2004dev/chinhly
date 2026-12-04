export const defaultScroll = {excelUp:'Alt+ArrowUp', excelDown:'Alt+ArrowDown',
  pdfUp:'Mod+Alt+ArrowUp',pdfDown:'Mod+Alt+ArrowDown'};
export const defaultPdfPages = {pdfPrev:'Alt+PageUp',pdfNext:'Alt+PageDown',pdfFirst:'Alt+Home',pdfLast:'Alt+End'};
export const defaultKeys = {...defaultScroll,...defaultPdfPages};
export const reservedKeys = new Set(['Mod+O','Mod+Shift+O','Mod+S','Mod+Shift+S','Mod+F','Mod+G','Mod+H',
  'Mod+C','Mod+X','Mod+V','Mod+Z','Mod+Y','Mod+Shift+Z','Mod+D','Mod+A','Mod+PageUp','Mod+PageDown',
  'Mod+Shift+R','Mod+B','Mod+I','Mod+U','Mod+W','Mod+Q','Mod+N','Mod+P','Mod+R','Mod+T',
  'Alt+F4','Alt+Tab','Alt+ArrowLeft','Alt+ArrowRight',
  'Tab','Shift+Tab','Enter','Escape','F1','F2','F5','Shift+F5','F11']);
export function chord(e) {
  if(e.isComposing||e.getModifierState?.('AltGraph')||['Control','Alt','Meta','Shift','Dead','Process'].includes(e.key))return '';
  let key=e.key.length===1?e.key.toUpperCase():e.key;
  return [...(e.ctrlKey||e.metaKey?['Mod']:[]),...(e.altKey?['Alt']:[]),...(e.shiftKey?['Shift']:[]),key].join('+');
}
export function validScroll(key) {
  return Boolean(key) && !reservedKeys.has(key) && /^(?:(?:Mod|Alt|Shift)\+)*(?:Arrow(?:Up|Down|Left|Right)|PageUp|PageDown|Home|End|F(?:[1-9]|1[0-9]|2[0-4])|[A-Z0-9])$/.test(key)
    && !/^(?:Mod\+)?(?:Shift\+)?(?:Arrow(?:Up|Down|Left|Right)|PageUp|PageDown|Home|End)$/.test(key)
    && !/^Shift\+[A-Z0-9]$/.test(key)
    && (key.includes('+')||/^F\d+$/.test(key));
}
const plainPageKey=key=>/^(?:[A-Z0-9]|Arrow(?:Up|Down|Left|Right)|PageUp|PageDown)$/.test(key);
export function validShortcut(action,key){
  return validScroll(key)||(['pdfPrev','pdfNext'].includes(action)&&plainPageKey(key));
}
// Retain valid saved bindings, including the original four-key settings.
export function normalizeKeymap(saved={}) {
  const result={},used=new Set(),ids=Object.keys(defaultKeys);
  for(const id of ids){
    const key=saved?.[id];
    if(validShortcut(id,key)&&!used.has(key)){result[id]=key;used.add(key);}
  }
  for(const id of ids){
    if(result[id])continue;
    const key=[defaultKeys[id],...Object.values(defaultKeys),'Alt+Shift+PageUp','Alt+Shift+PageDown','Alt+Shift+Home','Alt+Shift+End']
      .find(value=>!used.has(value));
    result[id]=key;used.add(key);
  }
  return result;
}
export function shortcutAction(e,keymap,{input=false,busy=false,editing=false,dialog=false,pdfVisible=true,pdfLoaded=true,excelVisible=true,protectedFocus=false}={}){
  if(input||busy||editing||dialog||e.defaultPrevented||e.keyCode===229)return '';
  const code=chord(e);
  if(!code)return '';
  const action=Object.keys(defaultKeys).find(id=>keymap[id]===code)||'';
  // Plain keys keep their normal behavior in Excel, sheet navigation and grips.
  if(protectedFocus&&plainPageKey(code))return '';
  if(action.startsWith('pdf')&&(!pdfVisible||!pdfLoaded)||action.startsWith('excel')&&!excelVisible)return '';
  return action;
}
export function stepValue(text,fallback) {
  const n=Number(String(text).trim().replace(',','.'));
  return Number.isFinite(n)&&n>=1&&n<=5000?n:fallback;
}
