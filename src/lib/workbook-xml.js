import sax from 'sax';

export function parseXml(xml, {indexRows=false,literalRanges=[]}={}) {
  if (/<!DOCTYPE\b/i.test(xml)) throw Error('Tệp XML có DTD không được hỗ trợ.');
  const document = {name: '', children: []}, stack = [document];
  const parser = sax.parser(true, {strictEntities: true});
  const push = node => stack.at(-1).children.push(node);
  parser.onopentag = tag => {
    if (stack.length > 192) throw Error('Cấu trúc XML quá sâu.');
    const node = {name:tag.name, attrs:{...tag.attributes}, children:[]};
    if(indexRows && stack.length===3 && local(node)==='row' && local(stack.at(-1))==='sheetData')
      node.span={start:parser.startTagPosition-1};
    push(node); stack.push(node);
  };
  parser.onclosetag = () => {
    const node=stack.pop();
    if(node.span)node.span.end=parser.position;
  };
  parser.ontext = text => push(text);
  parser.oncdata = text => push({literal:'<![CDATA[' + text + ']]>'});
  parser.oncomment = text => push({literal:'<!--' + text + '-->'});
  parser.onprocessinginstruction = pi => {
    if (pi.name.toLowerCase() !== 'xml') push({literal:'<?' + pi.name + ' ' + pi.body + '?>'});
  };
  // Ranges from a prior full parse of the same XML are complete sibling rows.
  // Preserve them verbatim instead of rebuilding every cell tree on save.
  let cursor=0;
  for(const {start,end} of literalRanges){
    parser.write(xml.slice(cursor,start));
    parser.flush();
    push({literal:xml.slice(start,end)});
    cursor=end;
  }
  parser.write(xml.slice(cursor)).close();
  const roots = document.children.filter(n => n?.name);
  if (roots.length !== 1) throw Error('XML phải có đúng một phần tử gốc.');
  return {document, root:roots[0]};
}
const escape = s => String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
function serialize(n) {
  if (typeof n === 'string') return escape(n).replaceAll('\r','&#13;');
  if (n.literal !== undefined) return n.literal;
  const attrs = Object.entries(n.attrs).map(([k,v]) => ' ' + k + '="' + escape(v).replaceAll('"','&quot;').replaceAll('\r','&#13;').replaceAll('\n','&#10;').replaceAll('\t','&#9;') + '"').join('');
  return '<' + n.name + attrs + (n.children.length ? '>' + n.children.map(serialize).join('') + '</' + n.name + '>' : '/>');
}
export function xmlBytes({document}) {
  // XML permits literal whitespace around the root, but not character references there.
  return '<?xml version="1.0" encoding="UTF-8"?>' + document.children.map(n=>typeof n==='string'?n:serialize(n)).join('');
}
export const local = n => n?.name?.split(':').at(-1);
export const kids = (n,k) => (n?.children || []).filter(c => local(c) === k);
export const one = (n,k) => n?.children.find(c => local(c) === k);
export const val = (n,k,fallback) => n?.attrs?.[k] ?? fallback;
export const text = n => n?.children?.map(c => typeof c === 'string' ? c : c?.literal?.startsWith('<![CDATA[') ? c.literal.slice(9,-3) : '').join('') || '';
export const rich = n => n?.children?.map(c => local(c)==='t' ? text(c) : local(c)==='r' ? text(one(c,'t')) : '').join('') || '';
export function element(parent, name, attrs={}, children=[]) {
  const prefix = parent.name.includes(':') ? parent.name.split(':')[0] + ':' : '';
  return {name: prefix + name, attrs, children};
}
export function insert(parent,node,before=[]) {
  const i=parent.children.findIndex(c=>before.includes(local(c)));
  parent.children.splice(i < 0 ? parent.children.length : i,0,node);
  return node;
}
export function remove(parent,node) { parent.children=parent.children.filter(n=>n!==node); }
export function ensure(parent,k,before=[]) {return one(parent,k) || insert(parent,element(parent,k),before);}
export const clone = x => structuredClone(x);

export function ref(r,c) {
  let col='';
  for (let i=c;i>0;i=Math.floor((i-1)/26)) col=String.fromCharCode(65+(i-1)%26)+col;
  return col+r;
}
export function pos(addr) {
  const match=/^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/i.exec(addr||'');
  if (!match) throw Error('Địa chỉ ô Excel không hợp lệ: '+String(addr).slice(0,30));
  let c=0; for (const ch of match[1].toUpperCase()) c=c*26+ch.charCodeAt(0)-64;
  return [Number(match[2]),c];
}
export function rect(range) {
  const [a,b]=range.split(':'),[r1,c1]=pos(a),[r2,c2]=pos(b||a);
  return {r1,c1,r2,c2};
}
export const relFile=part=>part.replace(/([^/]+)$/,'_rels/$1.rels');
export function resolvePart(base,target) {
  if (!target || /[\\?#\x00-\x1f]/.test(target) || /^[a-z]+:/i.test(target)) throw Error('Liên kết nội bộ OOXML không hợp lệ.');
  const parts=target.startsWith('/') ? [] : base.split('/').slice(0,-1);
  for (const s of target.split('/')) {
    if (!s || s==='.') continue;
    if (s==='..') { if (!parts.length) throw Error('Đường dẫn OOXML vượt gói workbook.'); parts.pop(); }
    else parts.push(s);
  }
  return parts.join('/');
}
const afterMerges=['phoneticPr','conditionalFormatting','dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','drawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'];
export function writeMerges(root,merges){
  const existing=one(root,'mergeCells');
  if(existing)remove(root,existing);
  if(!merges?.length)return;
  const group=element(root,'mergeCells',{count:String(merges.length)});
  for(const m of merges)group.children.push(element(group,'mergeCell',{ref:ref(m.r1,m.c1)+':'+ref(m.r2,m.c2)}));
  insert(root,group,afterMerges);
}
