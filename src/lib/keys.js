export const defaultScroll = {excelUp:'Alt+ArrowUp', excelDown:'Alt+ArrowDown',
  pdfUp:'Mod+Alt+ArrowUp',pdfDown:'Mod+Alt+ArrowDown'};
export const reservedKeys = new Set(['Mod+O','Mod+Shift+O','Mod+S','Mod+Shift+S','Mod+F','Mod+G','Mod+H',
  'Mod+C','Mod+X','Mod+V','Mod+Z','Mod+Y','Mod+Shift+Z','Mod+D','Mod+A','Mod+PageUp','Mod+PageDown',
  'Mod+Shift+R','Tab','Shift+Tab','Enter','Escape','F1','F2','F5','Shift+F5','F11']);
export function chord(e) {
  if(e.isComposing||e.getModifierState?.('AltGraph')||['Control','Alt','Meta','Shift','Dead','Process'].includes(e.key))return '';
  let key=e.key.length===1?e.key.toUpperCase():e.key;
  return [...(e.ctrlKey||e.metaKey?['Mod']:[]),...(e.altKey?['Alt']:[]),...(e.shiftKey?['Shift']:[]),key].join('+');
}
export function validScroll(key) {
  return Boolean(key) && !reservedKeys.has(key) && /^(?:(?:Mod|Alt|Shift)\+)*(?:Arrow(?:Up|Down|Left|Right)|PageUp|PageDown|Home|End|F(?:[1-9]|1[0-9]|2[0-4])|[A-Z0-9])$/.test(key)
    && (key.includes('+')||/^F\d+$/.test(key));
}
export function stepValue(text,fallback) {
  const n=Number(String(text).trim().replace(',','.'));
  return Number.isFinite(n)&&n>=1&&n<=5000?n:fallback;
}
