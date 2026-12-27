import JSZip from 'jszip';
import {colorPalette,loadTabColors,tabColor,xmlDecoder} from './tab-colors.js';
import {tabReferences,deleteCandidates,pruneSheetParts} from './workbook-tabs.js';
import {prepareClone,writeCloneTypes} from './workbook-clone.js';
import {prepareRows,prepareCols} from './workbook-rows.js';
import {readSerials,writeSerials} from './workbook-serials.js';
import {formatCatalog} from './workbook-catalog-format.js';
import {prepareQuickNote} from './workbook-quick-note.js';
import {readUpload} from './workbook-upload.js';
import {readHighlights,writeHighlights} from './workbook-highlights.js';
import {parseXml,xmlBytes,kids,one,local,val,text,rich,element,insert,ensure,remove,clone,ref,pos,rect,resolvePart,relFile,writeMerges} from './workbook-xml.js';
import {Styles,validateFormat} from './workbook-styles.js';

const MAX_ROWS=100000, MAX_COLS=512, MAX_CHANGES=50000;
const inside=(r,c,a)=>r>=a.r1 && r<=a.r2 && c>=a.c1 && c<=a.c2;
const isTrue=v=>v==='1' || v==='true';
const decodeOffice=s=>s.replace(/_x([A-Fa-f\d]{4})_/g,(_,h)=>String.fromCharCode(parseInt(h,16)));
const encodeOffice=s=>s.replace(/_(?=x[\da-f]{4}_)/gi,'_x005F_');
const pageDefaults={maxRow:1,maxCol:1};
const invalidText=/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udfff]/u;
const laterThanCalc=['oleSize','customWorkbookViews','pivotCaches','smartTagPr','smartTagTypes','webPublishing','fileRecoveryPr','webPublishObjects','extLst'];
const intersects=(a,b)=>a.r1<=b.r2 && a.r2>=b.r1 && a.c1<=b.c2 && a.c2>=b.c1;

function validValue(input) {
  const v=String(input).replace(/\r\n?/g,'\n');
  if (v.length>32767 || invalidText.test(v)) throw Error('Nội dung có ký tự không hợp lệ hoặc vượt giới hạn 32.767 ký tự/ô.');
  const formula=v.startsWith('=') && v.length>1;
  if (formula && v.length>8193) throw Error('Công thức vượt 8.192 ký tự.');
  return {value:v.startsWith("'")?v.slice(1):v,formula};
}
function namedRel(node) {return Object.keys(node.attrs).find(k=>k.endsWith(':id'));}
function columnStyles(root){
  const styles={};
  for(const col of kids(one(root,'cols'),'col')){
    if(col.attrs.style===undefined)continue;
    for(let i=Math.max(1,+col.attrs.min);i<=Math.min(MAX_COLS,+col.attrs.max);i++)styles[i]=+col.attrs.style;
  }
  return styles;
}
function untouchedRows(s){
  const spans=s.base?.rowSpans;
  if(s.rowXml||!spans)return [];
  const touched=new Set();
  for(const a of s.edits.keys())touched.add(pos(a)[0]);
  for(const key of s.sizes.keys())if(key[0]==='r')touched.add(Number(key.slice(1)));
  // A new row needs the complete list to determine its insertion point.
  for(const n of touched)if(!spans.has(n))return [];
  const ranges=[];let current;
  for(const [n,span] of spans){
    if(touched.has(n))current=null;
    else if(current)current.end=span.end;
    else {current={...span};ranges.push(current);}
  }
  return ranges;
}
// Merge sorted additions in one pass. Scanning all prior siblings per insertion
// makes both tall and wide pastes progressively slower to save.
function mergeGridChildren(parent,tag,pending){
  pending.sort(([a],[b])=>a-b);
  const children=[];let i=0,n=0;
  for(const child of parent.children){
    const name=local(child);
    if(name===tag){
      const address=child.attrs.r;
      n=address?(tag==='row'?Number(address):pos(address)[1]):n+1;
    }else if(name==='extLst')n=Infinity;
    while(i<pending.length && pending[i][0]<n)children.push(pending[i++][1]);
    children.push(child);
  }
  while(i<pending.length)children.push(pending[i++][1]);
  parent.children=children;
}
function valuesInArchive(zip) {
  const files=Object.values(zip.files);
  if (files.length>50000 || files.some(f=>f.unsafeOriginalName && f.name!==f.unsafeOriginalName))
    throw Error('Các đường dẫn trong gói Excel không hợp lệ hoặc quá nhiều thành phần.');
  const sizes=files.map(f=>f._data?.uncompressedSize || 0);
  if (sizes.some(x=>x>256*1024*1024) || sizes.reduce((a,b)=>a+b,0)>1024**3)
    throw Error('Workbook vượt giới hạn giải nén an toàn (256 MB/phần, 1 GB tổng).');
}

export class WorkbookModel {
  constructor() {
    this.sheets=[];this.originalSheets=[];this.undos=[];this.redos=[];this.version=0;
    this.rowSources=new Map(); this.rowBookXml=null;
    this.clock=0;this.saved=0;this.exported=null;
  }
  async xml(path) {return parseXml(await this.xmlText(path));}
  async xmlText(path) {
    const f=this.zip.file(path);
    if(!f) throw Error('Không tìm thấy thành phần workbook: '+path);
    const bytes=await f.async('uint8array');
    return xmlDecoder(bytes).decode(bytes);
  }
  async open(bytes) {
    // JSZip normally keeps only the last ZIP member with a duplicate name.
    // Refuse ambiguous workbooks before the original entry can be hidden.
    this.zip=new JSZip();
    const seen=new Set(), originalFile=this.zip.file;
    this.zip.file=function(name,...args){
      if(args.length){
        if(seen.has(name))throw Error('Workbook có thành phần ZIP trùng tên: '+name);
        seen.add(name);
      }
      return originalFile.call(this,name,...args);
    };
    try { await this.zip.loadAsync(bytes); } finally { delete this.zip.file; }
    valuesInArchive(this.zip);
    const pkg=await this.xml('_rels/.rels');
    const docRel=kids(pkg.root,'Relationship').find(e=>val(e,'Type','').endsWith('/officeDocument'));
    this.bookPath=resolvePart('',val(docRel,'Target'));
    const ext=kids(pkg.root,'Relationship').find(e=>val(e,'Type','').endsWith('/extended-properties') && e.attrs.TargetMode!=='External');
    this.propertiesPath=ext?resolvePart('',ext.attrs.Target):null;
    this.relsPath=relFile(this.bookPath);
    const wb=await this.xml(this.bookPath),rels=kids((await this.xml(this.relsPath)).root,'Relationship');
    this.links=new Map(rels.map(e=>[e.attrs.Id,e]));
    const linkPath=type=>{
      const rel=rels.find(e=>e.attrs.Type.endsWith('/'+type) && e.attrs.TargetMode!=='External');
      return rel && resolvePart(this.bookPath,rel.attrs.Target);
    };
    this.stylesPath=linkPath('styles');
    this.styles=new Styles(this.stylesPath?(await this.xml(this.stylesPath)).root:null);
    const themePath=linkPath('theme');
    this.palette=colorPalette(this.styles.root,themePath?(await this.xml(themePath)).root:null);
    this.styles.palette=this.palette;
    const normalFont=this.styles.fonts[0];
    this.gsheetWidthScale=/^arial$/i.test(val(one(normalFont,'name'),'val','')) && Math.abs(+val(one(normalFont,'sz'),'val',0)-10)<0.01;
    const strings=linkPath('sharedStrings');
    const items=strings?kids((await this.xml(strings)).root,'si'):[];
    this.strings=items.map(n=>decodeOffice(rich(n)));
    this.richStrings=new Set(items.flatMap((n,i)=>one(n,'r')?[i]:[]));
    this.date1904=isTrue(val(one(wb.root,'workbookPr'),'date1904'));
    this.readOnly=Object.keys(this.zip.files).some(s=>/(^|\/)_(?:xmlsignatures)\//i.test(s)) || rels.some(e=>e.attrs.Type.includes('digital-signature'));
    this.structLocked=isTrue(val(one(wb.root,'workbookProtection'),'lockStructure','0'));
    const sheetNodes=kids(one(wb.root,'sheets'),'sheet');
    for (const n of sheetNodes) {
      const id=n.attrs[namedRel(n)],rel=this.links.get(id);
      if (!rel || !id || this.sheets.some(s=>s.id===id)) throw Error('Liên kết sheet thiếu hoặc trùng.');
      const path=resolvePart(this.bookPath,rel.attrs.Target);
      this.sheets.push({id,name:n.attrs.name,originalName:n.attrs.name,visible:!['hidden','veryHidden'].includes(n.attrs.state),
        worksheet:rel.attrs.Type.endsWith('/worksheet'),node:n,path,source:path,edits:new Map(),sizes:new Map(),hiddenWidths:new Map(),color:null,merges:null});
    }
    this.originalSheets=[...this.sheets];
    const visible=this.sheets.filter(s=>s.visible && s.worksheet);
    await loadTabColors(this.zip,visible,this.palette);
    if (!visible.length) throw Error('Workbook không có worksheet hiển thị.');
    const viewIndex=Number(val(one(one(wb.root,'bookViews'),'workbookView'),'activeTab',0));
    this.active=this.sheets[viewIndex]?.visible && this.sheets[viewIndex]?.worksheet ? this.sheets[viewIndex].id : visible[0].id;
    this.nextId=1;return this.info();
  }
  status() { return {dirty:this.version!==this.saved,canUndo:this.undos.length>0,canRedo:this.redos.length>0}; }
  info() {
    return {...this.status(),active:this.active,readOnly:this.readOnly,structLocked:this.structLocked,sheets:this.sheets.filter(s=>s.visible && s.worksheet).map(s=>({id:s.id,name:s.name,color:s.color??s.base?.color??s.originalColor??''}))};
  }
  async printTabs() {
    const worksheets=this.sheets.filter(s=>s.worksheet);
    const missing=worksheets.filter(s=>s.originalColor===undefined&&s.color===null&&!s.base);
    if(missing.length)await loadTabColors(this.zip,missing,this.palette);
    return worksheets.map(s=>({
      id:s.id,
      name:s.name,
      color:s.color??s.base?.color??s.originalColor??'',
      hidden:!s.visible,
    }));
  }
  async clearTabColors(items) {
    if(this.readOnly)throw Error('Workbook đang ở chế độ chỉ đọc.');
    const worksheets=this.sheets.filter(s=>s.worksheet);
    const missing=worksheets.filter(s=>s.originalColor===undefined&&s.color===null&&!s.base);
    if(missing.length)await loadTabColors(this.zip,missing,this.palette);
    const byId=new Map(worksheets.map(s=>[s.id,s]));
    const cleared=[],kept=[],skipped=[],changes=[];
    const norm=c=>String(c||'').trim().toUpperCase();
    for(const item of items||[]){
      const s=byId.get(item.id);
      if(!s||s.name!==item.name){skipped.push(item.name);continue;}
      const cur=norm(s.color??s.base?.color??s.originalColor??'');
      if(cur!==norm(item.color)){kept.push(item.name);continue;}
      changes.push({s,old:s.color});
      cleared.push(item.name);
    }
    if(changes.length){
      this.txn(
        ()=>{for(const c of changes)c.s.color='';},
        ()=>{for(const c of changes)c.s.color=c.old;}
      );
    }
    return {cleared,kept,skipped};
  }
  async setTabColors(items,targetColor) {
    if(this.readOnly)throw Error('Workbook có chữ ký số và đang ở chế độ chỉ đọc.');
    if(this.structLocked)throw Error('Cấu trúc workbook đang được bảo vệ.');
    const target=String(targetColor||'').trim().toUpperCase();
    if(target && !/^#[\dA-F]{6}$/.test(target))throw Error('Màu tab không hợp lệ.');
    const worksheets=this.sheets.filter(s=>s.worksheet);
    const missing=worksheets.filter(s=>s.originalColor===undefined&&s.color===null&&!s.base);
    if(missing.length)await loadTabColors(this.zip,missing,this.palette);
    const byId=new Map(worksheets.map(s=>[s.id,s]));
    const updated=[],unchanged=[],kept=[],skipped=[],changes=[];
    const seen=new Set();
    const norm=c=>String(c||'').trim().toUpperCase();
    for(const item of items||[]){
      if(!item||seen.has(item.id))continue;
      seen.add(item.id);
      const s=byId.get(item.id);
      if(!s||s.name!==item.name){skipped.push(item.name);continue;}
      const cur=norm(s.color??s.base?.color??s.originalColor??'');
      if(cur!==norm(item.color)){kept.push(item.name);continue;}
      if(cur===target){unchanged.push(item.name);continue;}
      changes.push({s,old:s.color});
      updated.push(item.name);
    }
    if(changes.length){
      this.txn(
        ()=>{for(const c of changes)c.s.color=target;},
        ()=>{for(const c of changes)c.s.color=c.old;}
      );
    }
    return {updated,unchanged,kept,skipped};
  }
  get(id,includeHidden=false) {const sheet=this.sheets.find(s=>s.id===id && s.worksheet && (s.visible||includeHidden)); if (!sheet) throw Error('Không tìm thấy sheet đã chọn.');return sheet;}
  async load(s) {
    if (s.base)return s.base;
    const {root}=s.rowXml?parseXml(s.rowXml):parseXml(await this.xmlText(s.source),{indexRows:true});
    const base=this.readBase(root);
    await this.loadNotes(s,base);
    // A highlight can add a styled blank beyond the original used range.
    if(base.maxCol<8)for(const a of s.edits.keys())base.maxCol=Math.max(base.maxCol,pos(a)[1]);
    s.base=base;return base;
  }
  async loadNotes(s,base) {
    const relPath=relFile(s.path);
    const relRaw=s.noteParts?.get(relPath);
    let relDoc=relRaw?parseXml(relRaw):null;
    if(!s.noteParts?.has(relPath)&&this.zip.file(relPath))relDoc=await this.xml(relPath);
    if(!relDoc)return;
    const commentType=t=>t.endsWith('/comments');
    const threadType=t=>t.endsWith('/threadedComment');
    const attach=(address,body)=>{
      if(!address||!String(body||'').trim())return;
      const [r,c]=pos(address);
      if(r<1||c<1||r>MAX_ROWS||c>MAX_COLS)return;
      base.maxRow=Math.min(MAX_ROWS,Math.max(base.maxRow,r));
      base.maxCol=Math.min(MAX_COLS,Math.max(base.maxCol,c));
      const existing=base.cells[address]||{text:'',raw:'',formula:false,styleIndex:base.rowStyles[r]??base.columnStyles[c]??0};
      existing.note=existing.note?existing.note+'\n'+body:body;
      base.cells[address]=existing;
    };
    for(const link of kids(relDoc.root,'Relationship')){
      if(link.attrs.TargetMode==='External')continue;
      const type=link.attrs.Type||'';
      if(!commentType(type)&&!threadType(type))continue;
      const target=resolvePart(s.path,link.attrs.Target);
      const partRaw=s.noteParts?.get(target);
      let doc=partRaw?parseXml(partRaw):null;
      if(!doc&&this.zip.file(target))doc=await this.xml(target);
      if(!doc)continue;
      if(commentType(type)){
        for(const item of kids(one(doc.root,'commentList'),'comment')){
          const body=decodeOffice(rich(one(item,'text')));
          attach(item.attrs.ref,body);
        }
      }else{
        for(const item of kids(doc.root,'threadedComment')){
          const body=decodeOffice(text(one(item,'text')));
          attach(item.attrs.ref,body);
        }
      }
    }
  }
  colWidthToPx(w) {
    return this.gsheetWidthScale ? Math.max(1,Math.round(w*8-1)) : Math.max(1,Math.round(w*7+5));
  }
  pxToColWidth(px) {
    return this.gsheetWidthScale ? Math.max(0.1,(px+1)/8) : Math.max(0.1,(px-5)/7);
  }
  readBase(root) {
    if (local(root)!=='worksheet')throw Error('Phần dữ liệu không phải worksheet.');
    const tab=one(one(root,'sheetPr'),'tabColor');
    const fmtPr=one(root,'sheetFormatPr');
    const defColW=+val(fmtPr,'defaultColWidth',0);
    const defRowH=+val(fmtPr,'defaultRowHeight',0);
    const sheetView=one(one(root,'sheetViews'),'sheetView');
    const base={...pageDefaults,cells:Object.create(null),widths:{},hiddenWidths:{},heights:{},merges:[],locked:[],color:'',
      rowStyles:{},columnStyles:columnStyles(root),
      defaultColWidth:defColW>0?this.colWidthToPx(defColW):0,
      defaultRowHeight:defRowH>0?Math.round(defRowH*4/3):0,
      hideGridlines:val(sheetView,'showGridLines','1')==='0',
      protected:isTrue(val(one(root,'sheetProtection'),'sheet','0')), hasFormulas:false, structured:false};
    base.color=tabColor(tab?.attrs,this.palette);
    const dim=val(one(root,'dimension'),'ref','');
    function extend(r,c){base.maxRow=Math.min(MAX_ROWS,Math.max(base.maxRow,r));base.maxCol=Math.min(MAX_COLS,Math.max(base.maxCol,c));}
    if(dim){const a=rect(dim);extend(a.r2,a.c2);}
    for (const col of kids(one(root,'cols'),'col')) {
      const width=isTrue(col.attrs.hidden)?0:this.colWidthToPx(+val(col,'width',10));
      for(let i=Math.max(1,+col.attrs.min);i<=Math.min(MAX_COLS,+col.attrs.max);i++){
        base.widths[i]=width;
        if(!width)base.hiddenWidths[i]=+col.attrs.width>0?this.colWidthToPx(+col.attrs.width):0;
      }
    }
    for(const m of kids(one(root,'mergeCells'),'mergeCell')) {
      const a=rect(m.attrs.ref); if(a.r1<=MAX_ROWS && a.c1<=MAX_COLS){base.merges.push(a);extend(a.r2,a.c2);}
    }
    let rowNum=0,count=0,rowSpans=new Map();
    for (const row of kids(one(root,'sheetData'),'row')) {
      const n=Number(row.attrs.r);
      if(!row.span || !Number.isInteger(n) || n<=rowNum)rowSpans=null;
      else rowSpans?.set(n,row.span);
      rowNum=n||rowNum+1;let colNum=0;
      if (rowNum>MAX_ROWS){base.truncatedRows=true;continue;}
      if(row.attrs.s!==undefined)base.rowStyles[rowNum]=+row.attrs.s;
      if (row.attrs.ht || isTrue(row.attrs.hidden))base.heights[rowNum]=isTrue(row.attrs.hidden)?0:Math.round(+row.attrs.ht*4/3);
      for(const c of kids(row,'c')) {
        const address=c.attrs.r || ref(rowNum,colNum+1),[r,k]=pos(address);colNum=k;
        if(r!==rowNum)rowSpans=null;
        if(r>MAX_ROWS)base.truncatedRows=true;
        if(k>MAX_COLS && (one(c,'v') || one(c,'is')))base.truncatedCols=true;
        if(k>MAX_COLS || r>MAX_ROWS)continue;
        if (++count>1000000)throw Error('Sheet vượt giới hạn hiển thị một triệu ô có dữ liệu/định dạng.');
        const st=+val(c,'s',base.rowStyles[rowNum]??base.columnStyles[k]??0),type=val(c,'t','n'),v=text(one(c,'v')),f=one(c,'f');
        let shown;
        if(type==='s')shown=this.strings[+v]??'';
        else if(type==='inlineStr')shown=decodeOffice(rich(one(c,'is')));
        else if(type==='b')shown=v==='1'?'TRUE':'FALSE';
        else if(type==='n')shown=this.styles.number(v,st,this.date1904);
        else shown=decodeOffice(v);
        const special=f && !['','normal'].includes(val(f,'t','')); const raw=f?'='+text(f):shown;
        if(f){base.hasFormulas=true;if(special)base.locked.push(rect(val(f,'ref',address)));}
        if(c.attrs.cm || c.attrs.vm || one(c,'extLst'))base.locked.push(rect(address));
        const cell={text:f && !shown ? raw : shown,raw,formula:!!f,styleIndex:st};
        if(!f && (type==='s'?this.richStrings.has(+v):type==='inlineStr' && one(one(c,'is'),'r')))cell.rich=true;
        // Typed values for uploading. A formula without a cached result has no `result`.
        if(type==='n' && v.trim() && Number.isFinite(+v))cell.num=+v;
        if(type==='b')cell.bool=v==='1';
        if(f && (type==='str' || one(c,'v')) && (type!=='n' || v.trim()))cell.result=shown;
        // Preserve stored numbers separately from display strings like "0007".
        if(r>=5 && k<=8){
          if(r!==rowNum || address!==String.fromCharCode(64+k)+r || base.cells[address])base.invalidSerialAddress=address;
          if(f && (!v || !shown) && one(c,'v'))cell.emptyResult=true;
          if(f && k===3 && type==='n' && v.trim() && Number.isFinite(+v))cell.numericResult=true;
          if(!f && type==='n' && v.trim() && Number.isFinite(+v))cell.xlsxNumber=v;
          if(!f && !['n','s','inlineStr','str'].includes(type))cell.xlsxType=type;
        }
        base.cells[address]=cell;
        extend(r,k);
      }
    }
    if(rowSpans?.size)base.rowSpans=rowSpans;
    return base;
  }
  cell(s,a) {
    const orig=s.base.cells[a], patch=s.edits.get(a);
    let index=orig?.styleIndex;
    if(index===undefined){const [r,c]=pos(a);index=s.base.rowStyles[r]??s.base.columnStyles[c]??0;}
    const style=this.styles.display(index);
    const content=patch?.value;
    const edited=content?.numeric?this.styles.number(content.value,index,this.date1904):content?.value;
    return {text:edited??orig?.text??'',raw:edited??orig?.raw??'',formula:content?.formula??orig?.formula??false,
      style:patch?.format?{...style,...patch.format}:style,...(orig?.note?{note:orig.note}:{})};
  }
  async sheet(id) {
    const s=this.get(id),b=await this.load(s),cells=Object.create(null);
    for(const a of Object.keys(b.cells))cells[a]=this.cell(s,a);
    for(const a of s.edits.keys())if(!cells[a])cells[a]=this.cell(s,a);
    const widths={...b.widths},heights={...b.heights};
    for(const [key,v] of s.sizes){
      const dict=key[0]==='r'?heights:widths;
      if(v===null)delete dict[key.slice(1)];else dict[key.slice(1)]=v;
    }
    return {id,name:s.name,color:s.color??b.color,maxRow:b.maxRow,maxCol:b.maxCol,cells,widths,heights,merges:s.merges??b.merges,defaultColWidth:b.defaultColWidth,defaultRowHeight:b.defaultRowHeight,hideGridlines:b.hideGridlines,protected:b.protected || this.readOnly};
  }
  txn(forward,backward) {
    const act={forward,backward,before:this.version,after:++this.clock};forward();
    this.version=act.after;this.undos.push(act);this.redos=[];
    if(this.undos.length>120)this.undos.shift();
  }
  undo(){const a=this.undos.pop();if(a){a.backward();this.version=a.before;this.redos.push(a);}return this.status();}
  redo(){const a=this.redos.pop();if(a){a.forward();this.version=a.after;this.undos.push(a);}return this.status();}
  async editable(id,includeHidden=false) {
    const s=this.get(id,includeHidden);await this.load(s);
    if(this.readOnly||s.base.protected)throw Error('Workbook có chữ ký hoặc sheet được bảo vệ, chỉ được xem.');
    return s;
  }
  async prepareEdit(id,changes) {
    const s=await this.editable(id),b=s.base,delta=new Map(),previous=new Map();
    if(!Array.isArray(changes) || changes.length>MAX_CHANGES)throw Error('Mỗi lần sửa tối đa 50.000 ô.');
    for(const change of changes) {
      let {r,c}=change;
      if(!Number.isInteger(r) || !Number.isInteger(c)||r<1 || c<1 || r>b.maxRow || c>b.maxCol)throw Error('Vùng sửa vượt kích thước sheet đang xem.');
      const merged=(s.merges??b.merges).find(m=>inside(r,c,m)); if(merged){r=merged.r1;c=merged.c1;}
      const a=ref(r,c),old=s.edits.get(a),patch={...(delta.get(a)||old)};
      if('value' in change) {
        const v=validValue(change.value);
        if(b.locked.some(m=>inside(r,c,m)))throw Error('Ô nằm trong vùng công thức mảng/chia sẻ hoặc dữ liệu đặc biệt.');
        const current=this.cell(s,a);
        if(current.raw!==v.value || current.formula!==v.formula)patch.value=v;
      }
      if(change.format){validateFormat(change.format);if(!this.styles.xfs.length)throw Error('Workbook thiếu định dạng chuẩn.');
        patch.format={...patch.format,...change.format};}
      if('value' in patch || 'format' in patch){previous.set(a,old);delta.set(a,patch);}
    }
    const put=map=>{for(const [a,v] of map){if(v===undefined)s.edits.delete(a);else s.edits.set(a,v);}};
    return {s,delta,previous,put};
  }
  async edit(id,changes) {
    const {s,delta,previous,put}=await this.prepareEdit(id,changes);
    if(delta.size)this.txn(()=>put(delta),()=>put(previous));
    const cells=Object.fromEntries(Array.from(delta.keys(),a=>[a,this.cell(s,a)]));
    return {...this.status(),cells};
  }
  // Tô/bỏ màu một ô kèm ghi chú nhanh trong cùng một bước hoàn tác.
  async markCell(id,{r,c,format,note}) {
    const {s,delta,previous,put}=await this.prepareEdit(id,[{r,c,format}]);
    let patch=null,noteError='';
    try{patch=await prepareQuickNote(this,s,r,c,note);}
    catch(e){noteError=String(e?.message||e);}
    this.txn(()=>{put(delta);patch?.apply();},()=>{put(previous);patch?.revert();});
    const cells=Object.fromEntries(Array.from(delta.keys(),a=>[a,this.cell(s,a)]));
    return {...this.status(),cells,noted:!!patch,noteError};
  }
  async editMany(batches) {
    if(!Array.isArray(batches) || batches.reduce((n,b)=>n+b.changes.length,0)>MAX_CHANGES)
      throw Error('Mỗi lần sửa tối đa 50.000 ô.');
    if(new Set(batches.map(b=>b.id)).size!==batches.length)throw Error('Yêu cầu sửa chứa sheet trùng.');
    const prepared=[];
    for(const b of batches){
      const patch=await this.prepareEdit(b.id,b.changes);
      if(patch.delta.size)prepared.push(patch);
    }
    if(prepared.length)this.txn(()=>prepared.forEach(p=>p.put(p.delta)),()=>prepared.forEach(p=>p.put(p.previous)));
    return this.status();
  }
  readUpload(title) {return readUpload(this,title);}
  readSerials(tabs) {return readSerials(this,tabs);}
  writeSerials(batches,restore=false) {return writeSerials(this,batches,restore,MAX_ROWS);}
  readHighlights(tabs) {return readHighlights(this,tabs);}
  writeHighlights(batches) {return writeHighlights(this,batches,MAX_ROWS);}
  // group: các sheet cùng một lượt được gộp thành một bước hoàn tác.
  formatCatalog(id,name,options,apply=false,group='') {return formatCatalog(this,id,name,options,apply,group);}
  async rows(id,options) {return prepareRows(this,id,options);}
  async cols(id,options) {return prepareCols(this,id,options);}
  async merge(id,range,mode='merge') {
    const s=await this.editable(id), b=s.base;
    if(!['merge','unmerge'].includes(mode))throw Error('Thao tác gộp ô không hợp lệ.');
    if(!range||![range.r1,range.c1,range.r2,range.c2].every(Number.isInteger)||
       range.r1<1||range.c1<1||range.r1>range.r2||range.c1>range.c2||range.r2>b.maxRow||range.c2>b.maxCol)
      throw Error('Vùng gộp ô không hợp lệ.');
    if(b.locked.some(m=>intersects(range,m)))throw Error('Vùng chọn chứa công thức mảng/chia sẻ hoặc dữ liệu đặc biệt.');
    const current=s.merges??b.merges, oldMerges=s.merges;
    if(mode==='unmerge'){
      const next=current.filter(m=>!intersects(range,m));
      if(next.length===current.length)return this.status();
      this.txn(()=>{s.merges=next;},()=>{s.merges=oldMerges;});
      return this.status();
    }
    let {r1,c1,r2,c2}=range, expanded;
    do{
      expanded=false;
      for(const m of current)if(intersects({r1,c1,r2,c2},m)){
        if(m.r1<r1||m.c1<c1||m.r2>r2||m.c2>c2){
          r1=Math.min(r1,m.r1);c1=Math.min(c1,m.c1);r2=Math.max(r2,m.r2);c2=Math.max(c2,m.c2);expanded=true;
        }
      }
    }while(expanded);
    if(r1===r2 && c1===c2)return this.status();
    const box={r1,c1,r2,c2};
    if(current.some(m=>m.r1===r1&&m.c1===c1&&m.r2===r2&&m.c2===c2))return this.status();
    if((r2-r1+1)*(c2-c1+1)>MAX_CHANGES)throw Error('Mỗi lần sửa tối đa 50.000 ô.');
    const delta=new Map(), previous=new Map();
    const anchorRef=ref(r1,c1);
    let anchorVal=this.cell(s,anchorRef).raw;
    for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++){
      if(r===r1&&c===c1)continue;
      const a=ref(r,c), cur=this.cell(s,a);
      if(cur.raw==='')continue;
      if(anchorVal==='' && !cur.formula){
        anchorVal=cur.raw;
        previous.set(anchorRef,s.edits.get(anchorRef));
        delta.set(anchorRef,{...(s.edits.get(anchorRef)||{}),value:validValue(cur.raw)});
      }
      previous.set(a,s.edits.get(a));
      delta.set(a,{...(s.edits.get(a)||{}),value:{value:'',formula:false}});
    }
    const nextMerges=[...current.filter(m=>!intersects(box,m)),box];
    const apply=(edits,merges)=>{for(const [a,v] of edits){if(v===undefined)s.edits.delete(a);else s.edits.set(a,v);}s.merges=merges;};
    this.txn(()=>apply(delta,nextMerges),()=>apply(previous,oldMerges));
    return this.status();
  }
  async layout(id,options) {
    const s=await this.editable(id),before=[],after=[],beforeHidden=[],afterHidden=[];
    if(!s.hiddenWidths)s.hiddenWidths=new Map();
    for(const [kind,dict] of [['r',options.rows],['c',options.cols]]) {
      for (const [i,v] of Object.entries(dict||{})) {
        const n=Number(i),cap=kind==='r'?s.base.maxRow:s.base.maxCol;
        if (!Number.isInteger(n)||n<1||n>cap||!Number.isFinite(v)||v<1||v>(kind==='r'?545:1785))throw Error('Kích thước hàng/cột không hợp lệ.');
        const key=kind+n;before.push([key,s.sizes.get(key)]);after.push([key,v]);
      }
    }
    const colWidthOf=c=>s.sizes.has('c'+c)?s.sizes.get('c'+c):s.base.widths[c];
    if(Array.isArray(options.hideCols)){
      const cols=[...new Set(options.hideCols.map(Number))];
      for(const n of cols)if(!Number.isInteger(n)||n<1||n>s.base.maxCol)throw Error('Vị trí cột không hợp lệ.');
      const toHide=cols.filter(n=>colWidthOf(n)!==0);
      if(toHide.length){
        const hideSet=new Set(toHide);
        let visible=0;
        for(let c=1;c<=s.base.maxCol;c++)if(colWidthOf(c)!==0&&!hideSet.has(c))visible++;
        if(visible<1)throw Error('Phải giữ lại ít nhất một cột hiển thị.');
        for(const n of toHide){
          const key='c'+n, cur=colWidthOf(n);
          before.push([key,s.sizes.get(key)]);after.push([key,0]);
          beforeHidden.push([n,s.hiddenWidths.get(n)]);
          afterHidden.push([n,cur>0?cur:(s.base.defaultColWidth||80)]);
        }
      }
    }
    if(Array.isArray(options.showCols)){
      const cols=[...new Set(options.showCols.map(Number))];
      for(const n of cols)if(!Number.isInteger(n)||n<1||n>s.base.maxCol)throw Error('Vị trí cột không hợp lệ.');
      const toShow=cols.filter(n=>colWidthOf(n)===0);
      for(const n of toShow){
        const key='c'+n;
        const restored=s.hiddenWidths.get(n)||s.base.hiddenWidths[n]||s.base.defaultColWidth||80;
        before.push([key,s.sizes.get(key)]);after.push([key,restored]);
      }
    }
    const put=(list,hList)=>{
      for(const [key,v] of list){if(v===undefined)s.sizes.delete(key);else s.sizes.set(key,v);}
      for(const [n,v] of hList){if(v===undefined)s.hiddenWidths.delete(n);else s.hiddenWidths.set(n,v);}
    };
    if(after.length)this.txn(()=>put(after,afterHidden),()=>put(before,beforeHidden));
    return this.status();
  }
  assertStructureEditable() {
    if(this.sheets.some(sh=>!sh.worksheet)||Object.keys(this.zip.files).some(p=>
      /^(?:xl\/(?:charts\/|pivot|tables\/|externalLinks\/|activeX\/|vbaProject|model\/|connections\.|slicer)|customXml\/)/i.test(p)))
      throw Error('Workbook có macro, biểu đồ hoặc liên kết nâng cao. Hãy thực hiện thay đổi cấu trúc trong Excel.');
  }
  // Đổi thứ tự mọi tab hiển thị trong một giao dịch; tab ẩn giữ nguyên vị trí.
  async sortTabs(before,after) {
    if(this.readOnly)throw Error('Workbook có chữ ký số và đang ở chế độ chỉ đọc.');
    if(this.structLocked)throw Error('Cấu trúc workbook đang được bảo vệ.');
    this.assertStructureEditable();
    const visible=this.sheets.filter(s=>s.visible);
    if(visible.length!==before?.length||visible.some((s,i)=>s.id!==before[i].id||s.name!==before[i].name))
      throw Error('Danh sách tab đã thay đổi. Hãy đọc lại danh sách.');
    const byId=new Map(visible.map(s=>[s.id,s])), sorted=[...new Set(after)].map(id=>byId.get(id));
    if(after.length!==visible.length||sorted.length!==visible.length||sorted.includes(undefined))throw Error('Thứ tự tab không hợp lệ.');
    if(sorted.every((s,i)=>s===visible[i]))return this.status();
    let next=0;
    const oldList=this.sheets, list=oldList.map(s=>s.visible?sorted[next++]:s), oldBook=this.rowBookXml;
    const {bookXml}=await tabReferences(this,list,'move');
    this.txn(()=>{this.sheets=list;this.rowBookXml=bookXml;},()=>{this.sheets=oldList;this.rowBookXml=oldBook;});
    return this.status();
  }
  async sheetAction(id,action,value) {
    const s=this.get(id);
    if(this.readOnly)throw Error('Workbook có chữ ký số và đang ở chế độ chỉ đọc.');
    if(this.structLocked)throw Error('Cấu trúc workbook đang được bảo vệ.');
    if(action==='color') {
      if(value && !/^#[\da-f]{6}$/i.test(value))throw Error('Màu tab không hợp lệ.');
      const old=s.color;
      this.txn(()=>{s.color=value||'';},()=>{s.color=old;});return this.status();
    }
    this.assertStructureEditable();
    const oldList=[...this.sheets],oldActive=this.active;
    let list=[...this.sheets],active=oldActive,oldName=s.name,newName=s.name;
    if(['rename','clone'].includes(action)) {
      newName=String(value??'').trim();
      if(!newName || newName.length>31 || /[\\/?*:\[\]\x00-\x1f]/.test(newName)||/^'|'$/.test(newName) || /^history$/i.test(newName) ||
        list.some(t=>(action==='clone'||t!==s) && t.name.toLowerCase()===newName.toLowerCase()))
        throw Error('Tên sheet không hợp lệ hoặc đã tồn tại.');
    }
    let duplicate;
    if(action==='clone') {
      await this.load(s);
      let u;
      do{u=this.nextId++;}while(this.sheets.some(t=>t.id==='rDoiChieu'+u)||this.links.has('rDoiChieu'+u)||this.zip.file(this.bookPath.replace(/[^/]+$/,'worksheets/doi_chieu_'+u+'.xml')));
      const path=this.bookPath.replace(/[^/]+$/,'worksheets/doi_chieu_'+u+'.xml');
      const sheetId=String(Math.max(...this.sheets.map(sh=>+sh.node.attrs.sheetId),0)+1);
      const id='rDoiChieu'+u, node=clone(s.node);node.attrs.sheetId=sheetId;node.attrs[namedRel(node)]=id;
      duplicate=await prepareClone(this,s,{id,node,path,name:newName});
      list.splice(list.indexOf(s)+1,0,duplicate); active=id;
    } else if(action==='move') {
      const visible=list.filter(t=>t.visible);
      if(!Number.isInteger(value)||value<0||value>=visible.length)throw Error('Vị trí sheet không hợp lệ.');
      if(visible[value]===s)return this.status();
      const at=list.indexOf(visible[value]);list.splice(list.indexOf(s),1);list.splice(at,0,s);
    } else if(action==='delete') {
      const visible=list.filter(t=>t.visible);
      if(visible.length<=1)throw Error('Phải giữ lại ít nhất một sheet hiển thị.');
      await deleteCandidates(this,s);
      if(active===id){const i=visible.indexOf(s);active=(visible[i+1]||visible[i-1]).id;}
      list=list.filter(t=>t!==s);
    } else if(action!=='rename')throw Error('Thao tác sheet không hợp lệ.');
    if(action==='rename'&&newName===oldName)return this.status();
    const oldBook=this.rowBookXml,{changes,bookXml}=await tabReferences(this,list,action,s,newName,duplicate);
    this.txn(()=>{
      this.sheets=list;this.active=active;this.rowBookXml=bookXml;
      if(action==='rename')s.name=newName;
      for(const patch of changes)Object.assign(patch.s,patch.after);
    },()=>{
      this.sheets=oldList;this.active=oldActive;this.rowBookXml=oldBook;s.name=oldName;
      for(const patch of changes)Object.assign(patch.s,patch.before);
    });
    return this.status();
  }
  async patchSheet(s,styles) {
    const source=s.rowXml||await this.xmlText(s.source);
    const xml=parseXml(source,{literalRanges:untouchedRows(s)}),root=xml.root,data=one(root,'sheetData');
    if(!data)throw Error('Thiếu sheetData trong '+s.name+'.');
    const colStyles=columnStyles(root),dimension=one(root,'dimension');
    const range=dimension?.attrs.ref?rect(dimension.attrs.ref):null;
    const rows=new Map(),cells=new Map(),addedRows=new Map(),addedCells=new Map();let rn=0;
    for(const r of kids(data,'row')){
      rn=Number(r.attrs.r)||rn+1;rows.set(rn,r);let cn=0;
      for(const c of kids(r,'c')){const a=c.attrs.r||ref(rn,cn+1);cn=pos(a)[1];cells.set(a,c);}
    }
    function row(n) {
      if(rows.has(n))return rows.get(n);
      if(!addedRows.has(n))addedRows.set(n,element(data,'row',{r:String(n)}));
      return addedRows.get(n);
    }
    for(const [a,p] of s.edits){
      const [r,c]=pos(a);
      let cell=cells.get(a);
      if(!cell){
        const parent=row(r);cell=element(parent,'c',{r:a});
        delete parent.attrs.spans;
        if(range && !inside(r,c,range)){
          range.r1=Math.min(range.r1,r);range.c1=Math.min(range.c1,c);
          range.r2=Math.max(range.r2,r);range.c2=Math.max(range.c2,c);
          dimension.attrs.ref=ref(range.r1,range.c1)+':'+ref(range.r2,range.c2);
        }
        if(!addedCells.has(parent))addedCells.set(parent,[]);
        addedCells.get(parent).push([c,cell]);
      }
      // Bulk changes need not keep a parsed base around. Preserve the original
      // cell or inherited row/column formatting directly from the XML.
      if(p.format)cell.attrs.s=String(styles.modify(+val(cell,'s',val(row(r),'s',colStyles[c]??0)),p.format));
      if(p.value){
        const {value,formula}=p.value;
        cell.children=cell.children.filter(c=>!['f','is','v'].includes(local(c)));
        delete cell.attrs.t;
        if(formula) cell.children.unshift(element(cell,'f',{},[value.slice(1)]));
        else if(p.value.numeric)cell.children.unshift(element(cell,'v',{},[value]));
        else if(value!=='' || p.value.explicitText){
          cell.attrs.t='inlineStr';
          const inline=element(cell,'is');
          inline.children.push(element(inline,'t',{'xml:space':'preserve'},[encodeOffice(value)]));
          cell.children.unshift(inline);
        }
      }
    }
    for(const [key,v] of s.sizes){
      const idx=Number(key.slice(1));
      if(key[0]==='r'&&v===null){
        // null = tự giãn: không ghi chiều cao để Excel tự tính theo phông của máy khi mở.
        const {attrs}=row(idx);delete attrs.ht;delete attrs.customHeight;
        const defaults=one(root,'sheetFormatPr');if(defaults)delete defaults.attrs.customHeight;
        continue;
      }
      if(key[0]==='r'){
        Object.assign(row(idx).attrs,{ht:String(v*0.75),customHeight:'1',hidden:'0'}); continue;
      }
      const cols=ensure(root,'cols',['sheetData']),old=kids(cols,'col').find(n=>+n.attrs.min<=idx && idx<=+n.attrs.max);
      // 0 = ẩn cột nhưng giữ độ rộng cũ để còn hiện lại được.
      const preserved=s.hiddenWidths?.get(idx);
      const widthAttr=v?String(this.pxToColWidth(v)):preserved?String(this.pxToColWidth(preserved)):old?.attrs.width??'10';
      const attrs={min:String(idx),max:String(idx),width:widthAttr,customWidth:'1',hidden:v?'0':'1'};
      if(old){
        const middle=clone(old);Object.assign(middle.attrs,attrs);
        const range=[];
        if(+old.attrs.min<idx){const left=clone(old); left.attrs.max=String(idx-1);range.push(left);}
        range.push(middle);
        if(+old.attrs.max>idx){const right=clone(old);right.attrs.min=String(idx+1);range.push(right);}
        cols.children.splice(cols.children.indexOf(old),1,...range);
      } else {
        const i=cols.children.findIndex(n=>local(n)==='col' && +n.attrs.min>idx);
        cols.children.splice(i<0?cols.children.length:i,0,element(cols,'col',attrs));
      }
    }
    for(const [parent,pending] of addedCells)mergeGridChildren(parent,'c',pending);
    if(addedRows.size)mergeGridChildren(data,'row',[...addedRows]);
    if(s.color!==null){
      let p=one(root,'sheetPr');
      if(!p){p=element(root,'sheetPr');root.children.unshift(p);}
      const old=one(p,'tabColor');if(old)remove(p,old);
      if(s.color)p.children.unshift(element(p,'tabColor',{rgb:'FF'+s.color.slice(1)}));
    }
    if(s.merges!==null)writeMerges(root,s.merges);
    return xmlBytes(xml);
  }
  async exportBytes(currentSheet){
    if(this.readOnly)throw Error('Workbook có chữ ký số. Chỉ được xem.');
    const before={...this.zip.files};
    const wb=this.rowBookXml?parseXml(this.rowBookXml):await this.xml(this.bookPath),relDoc=await this.xml(this.relsPath),types=await this.xml('[Content_Types].xml');
    const stylesDoc=this.stylesPath?await this.xml(this.stylesPath):null,styles=new Styles(stylesDoc?.root);
    const changed=s=>s.rowXml || s.path!==s.source || s.edits.size || s.sizes.size || s.color!==null || s.merges!==null;
    const structural=this.sheets.length!==this.originalSheets.length || this.sheets.some((s,i)=>s!==this.originalSheets[i]||s.name!==s.originalName);
    const values=this.sheets.some(s=>s.rowXml || Array.from(s.edits.values()).some(p=>'value' in p));
    let bookChanged=!!this.rowBookXml,relsChanged=false,ctChanged=false;
    try {
      for(const s of this.sheets)if(changed(s))this.zip.file(s.path,await this.patchSheet(s,styles));
      for(const s of this.sheets)for(const [path,xml] of s.noteParts||[]){
        if(xml!==null)this.zip.file(path,xml);
        else{
          this.zip.remove(path);
          for(const ct of kids(types.root,'Override'))if(ct.attrs.PartName==='/'+path){remove(types.root,ct);ctChanged=true;}
        }
      }
      if(stylesDoc && styles.cache.size)this.zip.file(this.stylesPath,xmlBytes(stylesDoc));
      if(structural){
        const container=one(wb.root,'sheets');
        container.children=this.sheets.map(s=>{const n=clone(s.node);n.attrs.name=s.name;return n;});
        const views=ensure(wb.root,'bookViews',['sheets']);
        if(!one(views,'workbookView'))views.children.push(element(views,'workbookView'));
        const shown=this.sheets.some(sh=>sh.visible&&sh.id===currentSheet)?currentSheet:this.active;
        for(const view of kids(views,'workbookView')){
          const first=this.originalSheets[Number(view.attrs.firstSheet||'0')];
          view.attrs.activeTab=String(Math.max(0,this.sheets.findIndex(sh=>sh.id===shown)));
          view.attrs.firstSheet=String(this.sheets.includes(first)&&first.visible?this.sheets.indexOf(first):this.sheets.findIndex(sh=>sh.visible));
        }
        const removed=this.originalSheets.filter(s=>!this.sheets.includes(s));
        for(const s of removed){
          this.zip.remove(s.path);
          const rr=kids(relDoc.root,'Relationship').find(x=>x.attrs.Id===s.id);
          if(rr){remove(relDoc.root,rr);relsChanged=true;}
          const ct=kids(types.root,'Override').find(x=>x.attrs.PartName==='/'+s.path);
          if(ct){remove(types.root,ct);ctChanged=true;}
        }
        for(const s of this.sheets)if(s.path!==s.source){
          const source=this.originalSheets.find(sh=>sh.path===s.source);
          const sourceRel=this.links.get(source.id), baseDir=this.bookPath.split('/').slice(0,-1).join('/')+'/';
          relDoc.root.children.push(element(relDoc.root,'Relationship',{Id:s.id,Type:sourceRel.attrs.Type,Target:s.path.slice(baseDir.length)}));relsChanged=true;
          types.root.children.push(element(types.root,'Override',{PartName:'/'+s.path,ContentType:'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'}));ctChanged=true;
        }
        if(removed.length)await pruneSheetParts(this,removed,types.root);
        if(this.propertiesPath){
          const props=await this.xml(this.propertiesPath);
          const titles=one(one(props.root,'TitlesOfParts'),'vector');
          const names=kids(titles,'lpstr');
          if(names.length===this.originalSheets.length && names.every((n,i)=>text(n)===this.originalSheets[i].originalName)){
            titles.children=this.sheets.map(s=>element(titles,'lpstr',{},[s.name]));
            titles.attrs.size=String(this.sheets.length);
            const variants=kids(one(one(props.root,'HeadingPairs'),'vector'),'variant');
            for(let i=0;i+1<variants.length;i+=2){
              if(text(one(variants[i],'lpstr'))==='Worksheets' && one(variants[i+1],'i4'))
                one(variants[i+1],'i4').children=[String(this.sheets.length)];
            }
            this.zip.file(this.propertiesPath,xmlBytes(props));
          }
        }
        bookChanged=true;
      }
      for(const s of this.sheets)if(writeCloneTypes(types.root,s))ctChanged=true;
      if(values || structural){
        const calc=ensure(wb.root,'calcPr',laterThanCalc);calc.attrs.fullCalcOnLoad='1';calc.attrs.forceFullCalc='1';bookChanged=true;
        for(const r of kids(relDoc.root,'Relationship'))if(r.attrs.Type.endsWith('/calcChain')){
          const path=resolvePart(this.bookPath,r.attrs.Target);this.zip.remove(path);remove(relDoc.root,r);relsChanged=true;
          for(const ct of kids(types.root,'Override'))if(ct.attrs.PartName==='/'+path){remove(types.root,ct);ctChanged=true;}
        }
      }
      if(bookChanged)this.zip.file(this.bookPath,xmlBytes(wb));
      if(relsChanged)this.zip.file(this.relsPath,xmlBytes(relDoc));
      if(ctChanged)this.zip.file('[Content_Types].xml',xmlBytes(types));
      const out=await this.zip.generateAsync({type:'uint8array',compression:'DEFLATE',compressionOptions:{level:4}});
      this.exported=this.version;return out;
    } finally {this.zip.files=before;}
  }
  markSaved(keepHistory=false){
    if(this.exported!==this.version) throw Error('Workbook đã được sửa tiếp sau khi xuất.');
    this.saved=this.version;if(!keepHistory){this.undos=[];this.redos=[];}
    return this.status();
  }
}
