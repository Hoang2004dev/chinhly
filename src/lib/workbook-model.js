import JSZip from 'jszip';
import {colorPalette,loadTabColors,tabColor,xmlDecoder} from './tab-colors.js';
import {tabReferences,deleteCandidates,pruneSheetParts,assertSafeSheetSort} from './workbook-tabs.js';
import {prepareClone,writeCloneTypes} from './workbook-clone.js';
import {prepareRows,prepareCols} from './workbook-rows.js';
import {reorderVisibleSheets} from './sheet-sort.js';
import {readSheetAnnotations,writeSheetAnnotations} from './workbook-notes.js';
import {parseXml,xmlBytes,kids,one,local,val,text,rich,element,insert,ensure,remove,clone,ref,pos,rect,resolvePart,relFile,writeMerges} from './workbook-xml.js';
import {Styles,validateFormat} from './workbook-styles.js';
import {catalogFormatPlan} from './catalog-format-plan.js';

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
    const strings=linkPath('sharedStrings');
    this.strings=strings?kids((await this.xml(strings)).root,'si').map(n=>decodeOffice(rich(n))):[];
    this.date1904=isTrue(val(one(wb.root,'workbookPr'),'date1904'));
    this.readOnly=Object.keys(this.zip.files).some(s=>/(^|\/)_(?:xmlsignatures)\//i.test(s)) || rels.some(e=>e.attrs.Type.includes('digital-signature'));
    this.structLocked=isTrue(val(one(wb.root,'workbookProtection'),'lockStructure','0'));
    const sheetNodes=kids(one(wb.root,'sheets'),'sheet');
    for (const n of sheetNodes) {
      const id=n.attrs[namedRel(n)],rel=this.links.get(id);
      if (!rel || !id || this.sheets.some(s=>s.id===id)) throw Error('Liên kết sheet thiếu hoặc trùng.');
      const path=resolvePart(this.bookPath,rel.attrs.Target);
      this.sheets.push({id,name:n.attrs.name,originalName:n.attrs.name,visible:!['hidden','veryHidden'].includes(n.attrs.state),
        worksheet:rel.attrs.Type.endsWith('/worksheet'),node:n,path,source:path,edits:new Map(),noteEdits:new Map(),comments:null,commentsDirty:false,sizes:new Map(),color:null,merges:null});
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
    for(const sheet of this.sheets)if(sheet.worksheet)await this.load(sheet);
    return this.sheets.filter(s=>s.worksheet).map(s=>({id:s.id,name:s.name,color:s.color??s.base?.color??s.originalColor??'',visible:!!s.visible}));
  }
  get(id) {const sheet=this.sheets.find(s=>s.id===id && s.worksheet && s.visible); if (!sheet) throw Error('Không tìm thấy sheet đã chọn.');return sheet;}
  async load(s) {
    if (s.base)return s.base;
    const {root}=s.rowXml?parseXml(s.rowXml):await this.xml(s.source);
    s.base=this.readBase(root);
    const ann=await readSheetAnnotations(this,s);
    s.base.notes=ann.notes;
    s.base.comments=ann.comments;
    if(s.comments===null)s.comments=structuredClone(ann.comments);
    return s.base;
  }
  readBase(root) {
    if (local(root)!=='worksheet')throw Error('Phần dữ liệu không phải worksheet.');
    const tab=one(one(root,'sheetPr'),'tabColor');
    const base={...pageDefaults,cells:Object.create(null),widths:{},rawWidths:{},heights:{},merges:[],locked:[],color:'',
      protected:isTrue(val(one(root,'sheetProtection'),'sheet','0')), hasFormulas:false, structured:false};
    base.color=tabColor(tab?.attrs,this.palette);
    const dim=val(one(root,'dimension'),'ref','');
    function extend(r,c){base.maxRow=Math.min(MAX_ROWS,Math.max(base.maxRow,r));base.maxCol=Math.min(MAX_COLS,Math.max(base.maxCol,c));}
    if(dim){const a=rect(dim);extend(a.r2,a.c2);}
    for (const col of kids(one(root,'cols'),'col')) {
      const px=Math.max(1,Math.round(+val(col,'width',10)*7+5));
      const width=isTrue(col.attrs.hidden)?0:px;
      for(let i=Math.max(1,+col.attrs.min);i<=Math.min(MAX_COLS,+col.attrs.max);i++){
        base.widths[i]=width;
        base.rawWidths[i]=px;
      }
    }
    for(const m of kids(one(root,'mergeCells'),'mergeCell')) {
      const a=rect(m.attrs.ref); if(a.r1<=MAX_ROWS && a.c1<=MAX_COLS){base.merges.push(a);extend(a.r2,a.c2);}
    }
    let rowNum=0;let count=0;
    for (const row of kids(one(root,'sheetData'),'row')) {
      rowNum=Number(row.attrs.r)||rowNum+1;let colNum=0;
      if (rowNum>MAX_ROWS)continue;
      if (row.attrs.ht || isTrue(row.attrs.hidden))base.heights[rowNum]=isTrue(row.attrs.hidden)?0:Math.round(+row.attrs.ht*4/3);
      for(const c of kids(row,'c')) {
        const address=c.attrs.r || ref(rowNum,colNum+1),[r,k]=pos(address);colNum=k;
        if(k>MAX_COLS || r>MAX_ROWS)continue;
        if (++count>1000000)throw Error('Sheet vượt giới hạn hiển thị một triệu ô có dữ liệu/định dạng.');
        const st=+val(c,'s',val(row,'s',0)),type=val(c,'t','n'),v=text(one(c,'v')),f=one(c,'f');
        let shown;
        if(type==='s')shown=this.strings[+v]??'';
        else if(type==='inlineStr')shown=decodeOffice(rich(one(c,'is')));
        else if(type==='b')shown=v==='1'?'TRUE':'FALSE';
        else if(type==='n')shown=this.styles.number(v,st,this.date1904);
        else shown=decodeOffice(v);
        const special=f && !['','normal'].includes(val(f,'t','')); const raw=f?'='+text(f):shown;
        if(f){base.hasFormulas=true;if(special)base.locked.push(rect(val(f,'ref',address)));}
        if(c.attrs.cm || c.attrs.vm || one(c,'extLst'))base.locked.push(rect(address));
        base.cells[address]={text:f && !shown ? raw : shown,raw,formula:!!f,styleIndex:st};
        extend(r,k);
      }
    }
    return base;
  }
  cell(s,a) {
    const orig=s.base.cells[a], patch=s.edits.get(a), style=this.styles.display(orig?.styleIndex??0);
    const content=patch?.value;
    const note=s.noteEdits?.has(a)?s.noteEdits.get(a):(s.base.notes?.[a]||'');
    const out={text:content?.value??orig?.text??'',raw:content?.value??orig?.raw??'',formula:content?.formula??orig?.formula??false,
      style:patch?.format?{...style,...patch.format}:style};
    if(note)out.note=note;
    return out;
  }
  async sheet(id) {
    const s=this.get(id),b=await this.load(s),cells=Object.create(null);
    for(const a of Object.keys(b.cells))cells[a]=this.cell(s,a);
    for(const a of Object.keys(b.notes||{}))if(!cells[a])cells[a]=this.cell(s,a);
    for(const a of s.edits.keys())if(!cells[a])cells[a]=this.cell(s,a);
    for(const a of s.noteEdits?.keys()||[])if(!cells[a])cells[a]=this.cell(s,a);
    const widths={...b.widths},heights={...b.heights};
    for(const [key,v] of s.sizes)(key[0]==='r'?heights:widths)[key.slice(1)]=v;
    return {id,name:s.name,color:s.color??b.color,maxRow:b.maxRow,maxCol:b.maxCol,cells,widths,heights,merges:s.merges??b.merges,protected:b.protected || this.readOnly};
  }
  txn(forward,backward) {
    const act={forward,backward,before:this.version,after:++this.clock};forward();
    this.version=act.after;this.undos.push(act);this.redos=[];
    if(this.undos.length>120)this.undos.shift();
  }
  undo(){const a=this.undos.pop();if(a){a.backward();this.version=a.before;this.redos.push(a);}return this.status();}
  redo(){const a=this.redos.pop();if(a){a.forward();this.version=a.after;this.undos.push(a);}return this.status();}
  async editable(id) {
    const s=this.get(id);await this.load(s);
    if(this.readOnly||s.base.protected)throw Error('Workbook có chữ ký hoặc sheet được bảo vệ, chỉ được xem.');
    return s;
  }
  async prepareEdit(id,changes) {
    const s=await this.editable(id),b=s.base,delta=new Map(),previous=new Map(),noteDelta=new Map(),notePrev=new Map();
    if(!s.noteEdits)s.noteEdits=new Map();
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
      if('note' in change){
        const nextNote=String(change.note??'').replace(/\r\n?/g,'\n');
        if(nextNote.length>32767||invalidText.test(nextNote))throw Error('Ghi chú có ký tự không hợp lệ hoặc vượt giới hạn 32.767 ký tự.');
        const curNote=noteDelta.has(a)?noteDelta.get(a):(s.noteEdits.has(a)?s.noteEdits.get(a):(s.base.notes?.[a]||''));
        if(curNote!==nextNote){
          if(!notePrev.has(a))notePrev.set(a,s.noteEdits.has(a)?s.noteEdits.get(a):undefined);
          noteDelta.set(a,nextNote);
        }
      }
      if(change.format){validateFormat(change.format);if(!this.styles.xfs.length)throw Error('Workbook thiếu định dạng chuẩn.');
        patch.format={...patch.format,...change.format};}
      if('value' in patch || 'format' in patch){previous.set(a,old);delta.set(a,patch);}
    }
    const put=(map,nMap)=>{
      for(const [a,v] of map){if(v===undefined)s.edits.delete(a);else s.edits.set(a,v);}
      for(const [a,v] of nMap){if(v===undefined)s.noteEdits.delete(a);else s.noteEdits.set(a,v);}
    };
    return {s,delta,previous,noteDelta,notePrev,put};
  }
  async edit(id,changes) {
    const {s,delta,previous,noteDelta,notePrev,put}=await this.prepareEdit(id,changes);
    if(delta.size||noteDelta.size)this.txn(()=>put(delta,noteDelta),()=>put(previous,notePrev));
    const touched=new Set([...delta.keys(),...noteDelta.keys()]);
    const cells=Object.fromEntries(Array.from(touched,a=>[a,this.cell(s,a)]));
    return {...this.status(),cells};
  }
  async editMany(batches) {
    if(!Array.isArray(batches) || batches.reduce((n,b)=>n+b.changes.length,0)>MAX_CHANGES)
      throw Error('Mỗi lần sửa tối đa 50.000 ô.');
    if(new Set(batches.map(b=>b.id)).size!==batches.length)throw Error('Yêu cầu sửa chứa sheet trùng.');
    const prepared=[];
    for(const b of batches){
      const patch=await this.prepareEdit(b.id,b.changes);
      if(patch.delta.size||patch.noteDelta.size)prepared.push(patch);
    }
    if(prepared.length)this.txn(()=>prepared.forEach(p=>p.put(p.delta,p.noteDelta)),()=>prepared.forEach(p=>p.put(p.previous,p.notePrev)));
    return this.status();
  }
  async listComments() {
    const out=[];
    for(const s of this.sheets.filter(sh=>sh.visible&&sh.worksheet)){
      await this.load(s);
      for(const c of s.comments||[])out.push({...structuredClone(c),sheet:s.name,sheetId:s.id});
    }
    return out;
  }
  async commentAction(id,op) {
    const s=await this.editable(id);
    const before=structuredClone(s.comments||[]);
    const beforeDirty=s.commentsDirty;
    const next=structuredClone(before);
    const kind=op?.action;
    const now=new Date().toISOString();
    const makeId=()=>'{'+crypto.randomUUID().toUpperCase()+'}';
    let item=null;
    if(kind==='add'){
      const body=String(op.content||'').trim();
      if(!body)throw Error('Hãy nhập nội dung nhận xét.');
      const cellRef=String(op.cell||'A1').trim().toUpperCase();
      item={id:makeId(),sheet:s.name,sheetId:s.id,cell:cellRef,author:op.author||'Người dùng',text:body,time:now,resolved:false,quoted:String(op.quoted||''),replies:[]};
      next.unshift(item);
    }else if(kind==='reply'||kind==='resolve'||kind==='reopen'){
      const target=next.find(c=>c.id===op.commentId);
      if(!target)throw Error('Không tìm thấy nhận xét.');
      const body=String(op.content||'').trim();
      if(kind==='reply'&&!body)throw Error('Hãy nhập nội dung trả lời.');
      if(body)target.replies.push({id:makeId(),author:op.author||'Người dùng',text:body,time:now,action:kind==='reply'?'':kind});
      if(kind==='resolve')target.resolved=true;
      if(kind==='reopen')target.resolved=false;
      item=structuredClone(target);
    }else if(kind==='delete'){
      const idx=next.findIndex(c=>c.id===op.commentId);
      if(idx<0)throw Error('Không tìm thấy nhận xét cần xóa.');
      next.splice(idx,1);
    }else{
      throw Error('Thao tác nhận xét không hợp lệ.');
    }
    this.txn(()=>{s.comments=structuredClone(next);s.commentsDirty=true;},()=>{s.comments=structuredClone(before);s.commentsDirty=beforeDirty;});
    return {...this.status(),item,comments:await this.listComments()};
  }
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
  async _prepareFormatCatalog(id, rows = {}, options = false) {
    const opts = typeof options === 'boolean' ? { blackText: options } : (options || {});
    const blackText = opts.blackText === true;
    const whiteBackground = opts.whiteBackground === true;
    const clearNotes = opts.clearNotes === true;
    const extraCols = opts.extraCols === 'hide' || opts.extraCols === 'show' ? opts.extraCols : '';
    const s=await this.editable(id), b=s.base;
    if(b.maxCol<7 || b.maxRow<4)throw Error('Trang tính cần có ít nhất 7 cột và 4 hàng.');
    if(!this.styles.xfs.length || !this.styles.borders.length)throw Error('Workbook thiếu bảng định dạng hoặc đường viền chuẩn.');
    const sheet=await this.sheet(id);
    const plan=catalogFormatPlan(sheet,{explicit:true,comments:s.comments||[]});
    if(sheet.merges.some(m=>m.c1<=7&&m.c2>7&&m.r1<=plan.lastRow))
      throw Error('Vùng gộp giao với cột H trở đi; không thể định dạng A–G mà bảo toàn cột H.');
    const source=s.rowXml?parseXml(s.rowXml):await this.xml(s.source);
    if(plan.merges.length && (one(source.root,'hyperlinks') || one(source.root,'dataValidations') || one(source.root,'extLst') || b.locked.length)){
      plan.merges=[];
      plan.warnings.push('Không tự gộp tiêu đề vì trang tính có liên kết, kiểm tra dữ liệu hoặc cấu trúc đặc biệt.');
    }
    if(plan.lastRow>b.maxRow || plan.lastRow*7>MAX_CHANGES)throw Error('Vùng định dạng vượt giới hạn 50.000 ô.');
    if(clearNotes && b.locked.some(m=>m.c1<=7&&m.c2>=7&&m.r2>=5&&m.r1<=plan.lastRow))
      throw Error('Không thể xóa nội dung cột Ghi chú (G) vì có vùng công thức đặc biệt hoặc bị khóa.');
    const delta=new Map(),previous=new Map(),beforeSizes=new Map(),afterSizes=new Map();
    let clearedNotes = 0;
    for(let r=1;r<=plan.lastRow;r++)for(let c=1;c<=7;c++){
      const key=ref(r,c),old=s.edits.get(key),format={...(r<=4?plan.header:plan.body),wrap:true,border:r<=3?'none':'thin',...(blackText?{color:'#000000'}:{}),...(whiteBackground?{fill:'#FFFFFF'}:{})};
      const nextPatch = {...old, format:{...old?.format,...format}};
      if(clearNotes && r>=5 && c===7){
        const cur = this.cell(s, key);
        if(cur.raw !== '' || cur.text !== ''){
          nextPatch.value = {value:'', formula:false};
          clearedNotes++;
        }
      }
      previous.set(key,old);delta.set(key,nextPatch);
    }
    for(let c=1;c<=7;c++){const key='c'+c;beforeSizes.set(key,s.sizes.get(key));afterSizes.set(key,plan.widths[c-1]);}
    if(extraCols && b.maxCol >= 8){
      if(!s.unhiddenWidths)s.unhiddenWidths=new Map();
      const show = extraCols === 'show';
      for(let c=8;c<=b.maxCol;c++){
        const key='c'+c;
        const curWidth=s.sizes.has(key)?s.sizes.get(key):b.widths[c];
        if(show){
          if(curWidth===0){
            beforeSizes.set(key,s.sizes.get(key));
            afterSizes.set(key,s.unhiddenWidths.get(c)||b.rawWidths?.[c]||(c===8?96:75));
          }
        }else if(curWidth!==0){
          if(Number.isFinite(curWidth)&&curWidth>0)s.unhiddenWidths.set(c,curWidth);
          beforeSizes.set(key,s.sizes.get(key));
          afterSizes.set(key,0);
        }
      }
    }
    for(const [index,value] of Object.entries(rows)){
      const n=Number(index);if(!Number.isInteger(n)||n<4||n>plan.lastRow||!Number.isFinite(value)||value<1||value>545)throw Error('Chiều cao hàng không hợp lệ.');
      const key='r'+n;beforeSizes.set(key,s.sizes.get(key));afterSizes.set(key,value);
    }
    const previousMerges=s.merges, nextMerges=[...(s.merges??b.merges),...plan.merges];
    const apply=(edits,sizes,merges)=>{
      for(const [key,value] of edits){if(value===undefined)s.edits.delete(key);else s.edits.set(key,value);}
      for(const [key,value] of sizes){if(value===undefined)s.sizes.delete(key);else s.sizes.set(key,value);}
      s.merges=merges;
    };
    return {plan,clearedNotes,applyFwd:()=>apply(delta,afterSizes,nextMerges),applyBack:()=>apply(previous,beforeSizes,previousMerges)};
  }
  async formatCatalog(id, rows = {}, options = {}) {
    const prep=await this._prepareFormatCatalog(id, rows, options);
    this.txn(prep.applyFwd,prep.applyBack);
    return {...this.status(),clearedNotes:prep.clearedNotes,warnings:prep.plan.warnings};
  }
  async formatCatalogMany(items=[]) {
    if(this.readOnly)throw Error('Workbook có chữ ký số và đang ở chế độ chỉ đọc.');
    if(!Array.isArray(items)||!items.length)return {...this.status(),formattedCount:0,warnings:[]};
    const prepared=[],warnings=[];
    for(const item of items){
      const id=item?.id;
      const sh=this.sheets.find(x=>x.id===id&&x.worksheet&&x.visible);
      if(!sh)continue;
      try{
        const prep=await this._prepareFormatCatalog(id,item?.rows||{},item);
        prepared.push(prep);
        for(const w of prep.plan.warnings)warnings.push(`${sh.name}: ${w}`);
      }catch(e){
        warnings.push(`${sh.name}: ${String(e?.message||e)}`);
      }
    }
    if(prepared.length){
      this.txn(
        ()=>{for(const p of prepared)p.applyFwd();},
        ()=>{for(let i=prepared.length-1;i>=0;i--)prepared[i].applyBack();}
      );
    }
    return {...this.status(),formattedCount:prepared.length,warnings};
  }
  async layout(id,options) {
    const s=await this.editable(id),before=[],after=[];
    for(const [kind,dict] of [['r',options.rows],['c',options.cols]]) {
      for (const [i,v] of Object.entries(dict||{})) {
        const n=Number(i),cap=kind==='r'?s.base.maxRow:s.base.maxCol;
        if (!Number.isInteger(n)||n<1||n>cap||!Number.isFinite(v)||v<1||v>(kind==='r'?545:1785))throw Error('Kích thước hàng/cột không hợp lệ.');
        const key=kind+n;before.push([key,s.sizes.get(key)]);after.push([key,v]);
      }
    }
    const put=list=>{for(const [key,v] of list){if(v===undefined)s.sizes.delete(key);else s.sizes.set(key,v);}};
    if(after.length)this.txn(()=>put(after),()=>put(before));
    return this.status();
  }
  async setColumnsVisibleMany(ids=[],cols=[],visible=true) {
    if(this.readOnly)throw Error('Workbook có chữ ký số và đang ở chế độ chỉ đọc.');
    const colList=[...new Set((Array.isArray(cols)?cols:[]).map(Number).filter(c=>Number.isInteger(c)&&c>=1&&c<=MAX_COLS))];
    if(!Array.isArray(ids)||!ids.length||!colList.length){
      return {...this.status(),updatedSheetCount:0,updatedColumnCount:0,warnings:[]};
    }
    const show=Boolean(visible);
    const defaultColPx=c=>c===7?70:c===8?96:75;
    const ops=[],warnings=[];
    let updatedColumnCount=0;
    for(const id of ids){
      const s=this.sheets.find(x=>x.id===id&&x.worksheet&&x.visible);
      if(!s)continue;
      await this.load(s);
      if(s.base.protected){warnings.push(`${s.name}: đang được bảo vệ, bỏ qua.`);continue;}
      if(!s.unhiddenWidths)s.unhiddenWidths=new Map();
      const before=[],after=[];
      for(const c of colList){
        const key='c'+c;
        const curWidth=s.sizes.has(key)?s.sizes.get(key):s.base.widths[c];
        if(show){
          if(curWidth!==0)continue;
          const restored=s.unhiddenWidths.get(c)||s.base.rawWidths?.[c]||defaultColPx(c);
          before.push([key,s.sizes.get(key)]);
          after.push([key,restored]);
          updatedColumnCount++;
        }else{
          if(curWidth===0)continue;
          if(Number.isFinite(curWidth)&&curWidth>0)s.unhiddenWidths.set(c,curWidth);
          before.push([key,s.sizes.get(key)]);
          after.push([key,0]);
          updatedColumnCount++;
        }
      }
      if(after.length)ops.push({s,before,after});
    }
    if(ops.length){
      const put=(listKey)=>{
        for(const item of ops){
          for(const [k,v] of item[listKey]){
            if(v===undefined)item.s.sizes.delete(k);else item.s.sizes.set(k,v);
          }
        }
      };
      this.txn(()=>put('after'),()=>put('before'));
    }
    return {...this.status(),updatedSheetCount:ops.length,updatedColumnCount,warnings};
  }
  async setTabColorsMany(ids = [], color = '') {
    if (this.readOnly) throw Error('Workbook có chữ ký số và đang ở chế độ chỉ đọc.');
    if (this.structLocked) throw Error('Cấu trúc workbook đang được bảo vệ.');
    const norm = String(color || '').trim();
    if (norm && !/^#[\da-f]{6}$/i.test(norm)) throw Error('Màu tab không hợp lệ.');
    const nextColor = norm ? norm.toUpperCase() : '';
    const updatedIds = [];
    const unchangedIds = [];
    const changes = [];
    const seen = new Set();
    for (const id of Array.isArray(ids) ? ids : []) {
      if (seen.has(id)) continue;
      seen.add(id);
      const s = this.sheets.find((x) => x.id === id && x.worksheet);
      if (!s) continue;
      const prevColor = s.color ?? s.base?.color ?? s.originalColor ?? '';
      if (String(prevColor).toUpperCase() === nextColor) {
        unchangedIds.push(id);
        continue;
      }
      changes.push({ s, before: s.color, after: nextColor });
      updatedIds.push(id);
    }
    if (changes.length) {
      this.txn(
        () => { for (const ch of changes) ch.s.color = ch.after; },
        () => { for (const ch of changes) ch.s.color = ch.before; }
      );
    }
    return { ...this.status(), updatedIds, unchangedIds };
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
    if(this.sheets.some(sh=>!sh.worksheet)||Object.keys(this.zip.files).some(p=>
      /^(?:xl\/(?:charts\/|pivot|tables\/|externalLinks\/|activeX\/|vbaProject|model\/|connections\.|slicer)|customXml\/)/i.test(p)))
      throw Error('Workbook có macro, biểu đồ hoặc liên kết nâng cao. Hãy thực hiện thay đổi cấu trúc trong Excel.');
    const oldList=[...this.sheets],oldActive=this.active;
    let list=[...this.sheets],active=oldActive,oldName=s.name,newName=s.name;
    if(action==='sort') {
      list=reorderVisibleSheets(list,value);
      if(list.every((item,index)=>item===oldList[index]))return this.status();
      await assertSafeSheetSort(this);
      const oldBook=this.rowBookXml,{bookXml}=await tabReferences(this,list,'move',s,newName);
      this.txn(()=>{this.sheets=list;this.rowBookXml=bookXml;},()=>{this.sheets=oldList;this.rowBookXml=oldBook;});
      return this.status();
    }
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
    const xml=s.rowXml?parseXml(s.rowXml):await this.xml(s.source),root=xml.root,data=one(root,'sheetData');
    if(!data)throw Error('Thiếu sheetData trong '+s.name+'.');
    const rows=new Map(),cells=new Map();let rn=0;
    for(const r of kids(data,'row')){
      rn=Number(r.attrs.r)||rn+1;rows.set(rn,r);let cn=0;
      for(const c of kids(r,'c')){const a=c.attrs.r||ref(rn,cn+1);cn=pos(a)[1];cells.set(a,c);}
    }
    function row(n) {
      if(rows.has(n))return rows.get(n);
      const newRow=element(data,'row',{r:String(n)});
      const idx=data.children.findIndex(q=>local(q)==='row' && Number(q.attrs.r)>n);
      data.children.splice(idx<0?data.children.length:idx,0,newRow);rows.set(n,newRow);return newRow;
    }
    for(const [a,p] of s.edits){
      const [r,c]=pos(a);
      let cell=cells.get(a);
      if(!cell){
        const parent=row(r);cell=element(parent,'c',{r:a});
        const i=parent.children.findIndex(n=>local(n)==='extLst'||local(n)==='c' && n.attrs.r && pos(n.attrs.r)[1]>c);
        parent.children.splice(i<0?parent.children.length:i,0,cell);cells.set(a,cell);
      }
      if(p.format)cell.attrs.s=String(styles.modify(s.base.cells[a]?.styleIndex??0,p.format));
      if(p.value){
        const {value,formula}=p.value;
        cell.children=cell.children.filter(c=>!['f','is','v'].includes(local(c)));
        delete cell.attrs.t;
        if(formula) cell.children.unshift(element(cell,'f',{},[value.slice(1)]));
        else if(value!==''){
          cell.attrs.t='inlineStr';
          const inline=element(cell,'is');
          inline.children.push(element(inline,'t',{'xml:space':'preserve'},[encodeOffice(value)]));
          cell.children.unshift(inline);
        }
      }
    }
    for(const [key,v] of s.sizes){
      const idx=Number(key.slice(1));
      if(key[0]==='r'){
        Object.assign(row(idx).attrs,{ht:String(v*0.75),customHeight:'1',hidden:'0'}); continue;
      }
      const cols=ensure(root,'cols',['sheetData']),old=kids(cols,'col').find(n=>+n.attrs.min<=idx && idx<=+n.attrs.max);
      const attrs=v===0
        ?{min:String(idx),max:String(idx),width:old?.attrs.width||String(idx===7?9.33:idx===8?13:10),customWidth:old?.attrs.customWidth||'1',hidden:'1'}
        :{min:String(idx),max:String(idx),width:String(Math.max(0.1,(v-5)/7)),customWidth:'1',hidden:'0'};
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
      for(const s of this.sheets)if(s.noteEdits?.size||s.commentsDirty){
        const sheetXml=await this.xml(s.path);
        const res=await writeSheetAnnotations(this,s,sheetXml.root,relDoc,types.root);
        if(res.sheetXmlChanged)this.zip.file(s.path,xmlBytes(sheetXml));
        if(res.wbRelsChanged)relsChanged=true;
        if(res.ctChanged)ctChanged=true;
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
          writeCloneTypes(types.root,s);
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
