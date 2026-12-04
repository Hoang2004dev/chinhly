import {element,kids,local,one,pos,ref,remove,text,val,parseXml,xmlBytes} from './workbook-xml.js';
import {drawingRelationships,checkDrawingParts} from './workbook-drawings.js';
import {prepareNotes} from './workbook-notes.js';

const LAST_ROW=1048576, LAST_COL=16384;
const cell='\\$?[A-Z]{1,3}\\$?[1-9]\\d{0,6}';
const row='\\$?[1-9]\\d{0,6}';
const col='\\$?[A-Z]{1,3}';
const sheet="(?:'(?:[^']|'')+'|[\\p{L}\\p{N}_.\\\\]+)!";
const address=cell+'(?:\\s*:\\s*'+cell+')?|'+row+'\\s*:\\s*'+row+'|'+col+'\\s*:\\s*'+col;
const tokens=new RegExp('("(?:[^"]|"")*")|(?<![\\p{L}\\p{N}_.!\\\\])('+sheet+')?('+address+')(?![\\p{L}\\p{N}_.!\\\\]|\\s*\\()|'+sheet,'giu');
const hiddenStrings=/"(?:[^"]|"")*"/g;

function unsafe(reason){throw Error('Chưa thể chèn/xóa hàng an toàn: '+reason+'.');}
function shiftSpan(a,b,{start,count,action}){
  if(action==='insert')return [a>=start?a+count:a,b>=start?b+count:b];
  const end=start+count-1;
  if(b<start)return [a,b];
  if(a>end)return [a-count,b-count];
  if(a>=start && b<=end)return null;
  return [Math.min(a,start), b>end?b-count:start-1];
}
function newRow(n,op){return shiftSpan(n,n,op)?.[0];}

function transformAddress(addr,op){
  const parts=addr.split(/\s*:\s*/);
  const matches=parts.map(p=>/^(\$?[a-z]{1,3})?(\$?)(\d+)$/i.exec(p));
  if(matches.some(m=>!m))return addr; // A:A contains all rows.
  const nums=matches.map(m=>Number(m[3]));
  if(nums.some(n=>n>LAST_ROW)||matches.some(m=>m[1]&&pos(m[1]+'1')[1]>LAST_COL))return addr;
  const reverse=nums.length===2&&nums[0]>nums[1];
  const span=shiftSpan(Math.min(...nums),Math.max(...nums),op);
  if(!span)return null;
  if(span[1]>LAST_ROW){
    if(nums.includes(LAST_ROW)&&parts.length===2)span[1]=LAST_ROW;
    else unsafe('tham chiếu vượt số hàng tối đa của Excel');
  }
  if(reverse)span.reverse();
  return matches.map((m,i)=>(m[1]||'')+m[2]+span[i]).join(':');
}

export function rowFormula(formula,owner,target,op){
  // String literals, names, quoted sheet qualifiers and absolute references
  // are distinct Excel tokens. A dollar sign does not pin against row insertion.
  const plain=formula.replace(hiddenStrings,'""');
  if(owner!==target&&!plain.includes('!')&&owner!==null)return formula;
  if(/[\[\]]/.test(plain)||/(?:'[^']*:[^']*'|[\w.']+\s*:\s*[\w.']+)!/u.test(plain)||
      /:\s*(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!/u.test(plain))
    unsafe('công thức có tham chiếu ngoài, ba chiều hoặc nhiều tiền tố sheet');
  return formula.replace(tokens,(whole,string,qualifier,addr)=>{
    if(string||!addr)return whole;
    const name=qualifier?qualifier.slice(0,-1).replace(/^'|'$/g,'').replace(/''/g,"'"):owner;
    if(name===null)unsafe('tên định nghĩa toàn workbook có tham chiếu thiếu tên sheet');
    if(name.toLowerCase()!==target.toLowerCase())return whole;
    const value=transformAddress(addr,op);
    return value===null?'#REF!':(qualifier||'')+value;
  });
}

function shiftedRanges(value,op){
  return value.trim().split(/\s+/).map(addr=>transformAddress(addr,op)).filter(Boolean).join(' ');
}
function transformedEdits(s,target,op) {
  const edits=new Map();let changed=false;
  for(const [a,patch] of s.edits){
    const [r,c]=pos(a),n=s===target?newRow(r,op):r;
    if(n===undefined){changed=true;continue;}
    let updated=patch;
    if(patch.value?.formula){
      const v=rowFormula(patch.value.value,s.name,target.name,op);
      if(v!==patch.value.value){updated={...patch,value:{...patch.value,value:v}};changed=true;}
    }
    edits.set(ref(n,c),updated);
    if(n!==r)changed=true;
    if(s===target&&op.action==='insert'&&r===op.templateRow&&patch.format){
      for(let i=0;i<op.count;i++)edits.set(ref(op.start+i,c),{format:{...patch.format}});
      changed=true;
    }
  }
  return changed?edits:s.edits;
}
function transformedSizes(s,op){
  const sizes=new Map();
  for(const [key,v] of s.sizes){
    if(key[0]!=='r'){sizes.set(key,v);continue;}
    const n=newRow(Number(key.slice(1)),op);
    if(n!==undefined)sizes.set('r'+n,v);
  }
  const height=s.sizes.get('r'+op.templateRow);
  if(op.action==='insert'&&height!==undefined)
    for(let i=0;i<op.count;i++)sizes.set('r'+(op.start+i),height);
  return sizes;
}
function expandSharedFormulas(root,s,target,op){
  const groups=new Map();
  for(const row of kids(one(root,'sheetData'),'row'))for(const c of kids(row,'c')){
    const f=one(c,'f');
    if(val(f,'t')!=='shared')continue;
    const key=f.attrs.si;
    if(key===undefined||!c.attrs.r)unsafe('công thức chia sẻ thiếu địa chỉ hoặc chỉ số');
    if(!groups.has(key))groups.set(key,[]);
    groups.get(key).push({f,position:pos(c.attrs.r)});
  }
  let changed=false;
  for(const entries of groups.values()){
    const masters=entries.filter(e=>text(e.f));
    if(masters.length!==1)unsafe('nhóm công thức chia sẻ thiếu công thức gốc duy nhất');
    const {f,position:[row,col]}=masters[0], formula=text(f);
    if(s!==target && !formula.includes('!'))continue;
    // Expand shared formulas so each surviving cell can track its own references,
    // even when deleting the group's master or inserting into the group.
    if(/[\[\]]/.test(formula.replace(hiddenStrings,'""')))unsafe('công thức chia sẻ tham chiếu bảng hoặc tệp ngoài');
    const expanded=entries.map(e=>rebaseFormula(formula,e.position[0]-row,e.position[1]-col));
    if(s!==target && !expanded.some(v=>rowFormula(v,s.name,target.name,op)!==v))continue;
    if(s!==target&&['1','true'].includes(val(one(root,'sheetProtection'),'sheet','0')))unsafe('tham chiếu trên sheet được bảo vệ');
    entries.forEach(({f},i)=>{
      f.children=[expanded[i]];
      delete f.attrs.t;delete f.attrs.si;delete f.attrs.ref;
    });
    changed=true;
  }
  return changed;
}
function transformFormulas(root,s,target,op) {
  let changed=expandSharedFormulas(root,s,target,op);
  for(const r of kids(one(root,'sheetData'),'row'))for(const c of kids(r,'c')){
    const f=one(c,'f');if(!f)continue;
    const special=val(f,'t','normal')!=='normal';
    const old=text(f), next=rowFormula(old,s.name,target.name,op);
    if(special&&(s===target||next!==old))unsafe('công thức mảng hoặc bảng dữ liệu trên vùng bị tác động');
    if(next!==old){
      if(s!==target && ['1','true'].includes(val(one(root,'sheetProtection'),'sheet','0')))unsafe('tham chiếu trên sheet được bảo vệ');
      f.children=[next];
      c.children=c.children.filter(n=>local(n)!=='v');
      delete c.attrs.t;
      changed=true;
    }
  }
  return changed;
}
function template(row,n,data){
  const attrs={r:String(n)};
  for(const k of ['s','customFormat','ht','customHeight','thickTop','thickBot']){
    if(row?.attrs[k]!==undefined)attrs[k]=row.attrs[k];
  }
  const newNode=element(data,'row',attrs);let col=0;
  for(const c of kids(row,'c')){
    col=c.attrs.r?pos(c.attrs.r)[1]:col+1;
    if(c.attrs.s!==undefined)newNode.children.push(element(c,'c',{r:ref(n,col),s:c.attrs.s}));
  }
  return newNode;
}
function ruleRanges(value,op){
  const refs=[];
  for(const area of value.trim().split(/\s+/)){
    let updated=transformAddress(area,op);
    if(!updated)continue;
    if(op.action==='insert'){
      const [first,last=first]=area.split(':'), [r1,c1]=pos(first), [r2,c2]=pos(last);
      if(r1<=op.templateRow && op.templateRow<=r2){
        const [a,z=a]=updated.split(':'), lo=pos(a)[0], hi=pos(z)[0], end=op.start+op.count-1;
        if(op.start<=hi+1 && end>=lo-1)
          updated=ref(Math.min(lo,op.start),c1)+':'+ref(Math.max(hi,end),c2);
      }
    }
    refs.push(updated);
  }
  return [...new Set(refs)].join(' ');
}
function rebaseFormula(formula,dr,dc){
  if(!dr&&!dc)return formula;
  return formula.replace(tokens,(whole,string,qualifier,addr)=>{
    if(string||!addr)return whole;
    const shifted=addr.split(/\s*:\s*/).map(part=>{
      const m=/^(?:(\$?)([A-Z]{1,3}))?(?:(\$?)([0-9]+))?$/i.exec(part);
      let col=m[2]?pos(m[2]+'1')[1]:0, row=m[4]?Number(m[4]):0;
      if(col>LAST_COL||row>LAST_ROW)return part;
      if(col&&!m[1])col+=dc;
      if(row&&!m[3])row+=dr;
      if((m[2]&&(col<1||col>LAST_COL))||(m[4]&&(row<1||row>LAST_ROW)))return null;
      return (m[2]?m[1]+ref(1,col).slice(0,-1):'')+(m[4]?m[3]+row:'');
    });
    return shifted.includes(null)?'#REF!':(qualifier||'')+shifted.join(':');
  });
}
function ruleFormulas(node,transform){
  const tag=local(node);
  if(tag==='extLst' && kids(node,'ext').some(e=>e.children.some(c=>c?.name&&local(c)!=='id')))
    unsafe('quy tắc định dạng hoặc xác thực mở rộng chưa hỗ trợ');
  if(['formula','formula1','formula2','f'].includes(tag) && !node.children.some(c=>c?.name)){
    const previous=text(node), next=transform(previous);
    if(next!==previous)node.children=[next];
  }else if(tag==='cfvo' && node.attrs.type==='formula' && node.attrs.val!==undefined){
    node.attrs.val=transform(node.attrs.val);
  }else for(const child of node.children)if(child?.name)ruleFormulas(child,transform);
}
function changeRules(root,name,op){
  function update(parent,rule){
    const field=one(rule,'sqref');
    const previous=field?text(field):rule.attrs.sqref;
    if(!previous)unsafe('quy tắc thiếu địa chỉ ô');
    const updated=ruleRanges(previous,op);
    if(!updated){remove(parent,rule);return;}
    if(field)field.children=[updated];else rule.attrs.sqref=updated;
    const [r,c]=pos(previous.trim().split(/[\s:]/)[0]), [newR,newC]=pos(updated.split(/[\s:]/)[0]);
    // Relative rule formulas are evaluated from the first cell in sqref.
    // Rebase at its surviving source row, then move to an inherited blank row if needed.
    const insertedHere=op.action==='insert'&&newR>=op.start&&newR<op.start+op.count;
    const sourceR=insertedHere?op.templateRow:newR<op.start?newR:newR+(op.action==='delete'?op.count:-op.count);
    ruleFormulas(rule,f=>{
      if(/\bINDIRECT\s*\(/i.test(f.replace(hiddenStrings,'""')))unsafe('quy tắc tham chiếu động qua INDIRECT');
      const rewritten=rowFormula(rebaseFormula(f,sourceR-r,newC-c),name,name,op);
      return insertedHere?rebaseFormula(rewritten,newR-newRow(sourceR,op),0):rewritten;
    });
  }
  function validations(parent,group){
    for(const rule of kids(group,'dataValidation'))update(group,rule);
    const n=kids(group,'dataValidation').length;
    if(n)group.attrs.count=String(n);else remove(parent,group);
  }
  const standard=one(root,'dataValidations');
  if(standard)validations(root,standard);
  for(const rule of kids(root,'conditionalFormatting'))update(root,rule);
  const extList=one(root,'extLst');
  for(const ext of kids(extList,'ext')){
    for(const payload of ext.children.filter(n=>n?.name)){
      switch(local(payload)){
        case 'dataValidations':validations(ext,payload);break;
        case 'conditionalFormattings':
          for(const rule of kids(payload,'conditionalFormatting'))update(payload,rule);
          if(!kids(payload,'conditionalFormatting').length)remove(ext,payload);
          break;
        default:unsafe('sheet có phần mở rộng chưa hỗ trợ ('+local(payload)+')');
      }
    }
    if(!ext.children.some(n=>n?.name))remove(extList,ext);
  }
  if(extList&&!kids(extList,'ext').length)remove(root,extList);
  const ignored=one(root,'ignoredErrors');
  if(ignored){
    for(const rule of kids(ignored,'ignoredError')){
      rule.attrs.sqref=ruleRanges(rule.attrs.sqref,op);
      if(!rule.attrs.sqref)remove(ignored,rule);
    }
    if(one(ignored,'extLst'))unsafe('quy tắc bỏ qua lỗi mở rộng');
    if(!kids(ignored,'ignoredError').length)remove(root,ignored);
  }
}
function changeBreaks(root,op){
  const group=one(root,'rowBreaks');
  if(!group)return;
  for(const brk of kids(group,'brk')){
    // OOXML stores the zero-based row following a horizontal page break.
    const row=newRow(Number(brk.attrs.id)+1,op);
    if(row===undefined)remove(group,brk);else brk.attrs.id=String(row-1);
  }
  const breaks=kids(group,'brk');
  if(!breaks.length)remove(root,group);
  else{
    group.attrs.count=String(breaks.length);
    group.attrs.manualBreakCount=String(breaks.filter(x=>['1','true'].includes(x.attrs.man)).length);
  }
}
function changeSheetRows(root,b,op,name){
  for(const tag of ['oleObjects','controls','tableParts','pivotTableParts','protectedRanges','customSheetViews','scenarios','cellWatches'])
    if(one(root,tag))unsafe('sheet có thành phần '+tag+' cần cập nhật trong Excel');
  changeRules(root,name,op);
  changeBreaks(root,op);
  const data=one(root,'sheetData');if(!data)unsafe('sheet thiếu sheetData');
  const rows=kids(data,'row'), numbered=new Map();let rn=0;
  for(const r of rows){
    rn=Number(r.attrs.r)||rn+1;
    if(rn>100000)unsafe('sheet có dữ liệu ngoài giới hạn 100.000 dòng của bảng');
    if(numbered.has(rn))unsafe('hai dòng cùng địa chỉ');
    numbered.set(rn,r);
  }
  const seed=numbered.get(op.templateRow);
  const newRows=[];
  let width=b.maxCol;
  const max=op.action==='insert'?b.maxRow+op.count:Math.max(1,b.maxRow-op.count);
  for(const [r,node] of numbered){
    const n=newRow(r,op);
    if(n===undefined)continue;
    newRows.push(node);
    let k=0;node.attrs.r=String(n);
    for(const c of kids(node,'c')){
      k=c.attrs.r?pos(c.attrs.r)[1]:k+1;
      if(c.attrs.cm||c.attrs.vm||one(c,'extLst'))unsafe('ô chứa siêu dữ liệu đặc biệt');
      c.attrs.r=ref(n,k);width=Math.max(width,k);
    }
  }
  if(op.action==='insert'){
    for(let i=0;i<op.count;i++)newRows.push(template(seed,op.start+i,data));
    newRows.sort((a,b)=>Number(a.attrs.r)-Number(b.attrs.r));
  }
  data.children=[...newRows,...data.children.filter(n=>typeof n!=='string'&&local(n)!=='row')];
  const dim=one(root,'dimension');
  if(dim){
    const cells=dim.attrs.ref.split(':').map(pos);
    if(Math.max(...cells.map(([r])=>r))>100000)unsafe('kích thước sheet vượt giới hạn hiển thị');
    width=Math.max(width,...cells.map(([,c])=>c));
    dim.attrs.ref='A1:'+ref(max,width);
  }else{
    // A trailing empty row still counts after export and re-open.
    const node=element(root,'dimension',{ref:'A1:'+ref(max,width)});
    const index=root.children.findIndex(x=>x?.name&&local(x)!=='sheetPr');root.children.splice(index<0?0:index,0,node);
  }
  for(const group of ['mergeCells','hyperlinks']){
    const parent=one(root,group);if(!parent)continue;
    const child=group==='mergeCells'?'mergeCell':'hyperlink';
    for(const node of kids(parent,child)){
      const v=transformAddress(node.attrs.ref,op);
      if(!v || (group==='mergeCells'&&new Set(v.split(':')).size<2))remove(parent,node);
      else node.attrs.ref=v;
    }
    const count=kids(parent,child).length;
    if(!count)remove(root,parent);else if(group==='mergeCells')parent.attrs.count=String(count);
  }
  const filter=one(root,'autoFilter');
  if(filter){
    const old=filter.attrs.ref;
    if(!old)unsafe('vùng lọc chưa xác định');
    // An Excel filter header is semantic; deleting it drops the filter.
    const header=pos(old.split(':')[0])[0], value=transformAddress(old,op);
    if(!value||newRow(header,op)===undefined)remove(root,filter);else filter.attrs.ref=value;
  }
  for(const parent of [root,one(root,'autoFilter')].filter(Boolean)){
    const sort=one(parent,'sortState');if(!sort)continue;
    for(const node of [sort,...kids(sort,'sortCondition')]){
      const v=transformAddress(node.attrs.ref,op);
      if(v)node.attrs.ref=v;else {remove(parent,sort);break;}
    }
  }
  for(const view of kids(one(root,'sheetViews'),'sheetView')){
    const pane=one(view,'pane');
    for(const node of [view,pane,...kids(view,'selection')].filter(Boolean)){
      for(const key of ['topLeftCell','activeCell'])if(node.attrs[key]){
        const [r,c]=pos(node.attrs[key]);node.attrs[key]=ref(newRow(r,op)??op.start,c);
      }
      if(node.attrs.sqref)node.attrs.sqref=shiftedRanges(node.attrs.sqref,op)||node.attrs.activeCell||'A1';
    }
    if(pane&&['frozen','frozenSplit'].includes(pane.attrs.state)&&pane.attrs.ySplit){
      const old=Number(pane.attrs.ySplit);
      if(op.start<=old)pane.attrs.ySplit=String(Math.max(0,old+(op.action==='insert'?op.count:-Math.min(op.count,old-op.start+1))));
    }
  }
}
function checkOtherRules(root,owner,target,op){
  function visit(node) {
    if(!node?.name)return;
    const kind=local(node);
    if(['formula','formula1','formula2','f'].includes(kind)){
      const value=text(node);
      if(rowFormula(value,owner,target,op)!==value)
        unsafe('một quy tắc trên sheet khác tham chiếu vùng hàng đang sửa');
    }
    for(const child of node.children)visit(child);
  }
  for(const node of root.children)
    if(['conditionalFormatting','dataValidations','extLst'].includes(local(node)))visit(node);
}
function internalLinks(root,owner,target,op){
  let changed=false;
  for(const node of kids(one(root,'hyperlinks'),'hyperlink')){
    if(!node.attrs.location)continue;
    const previous=node.attrs.location,next=rowFormula(previous,owner,target,op);
    if(next!==previous){node.attrs.location=next;changed=true;}
  }
  return changed;
}
export async function prepareRows(model,id,options){
  const target=await model.editable(id), {action,start,count=1,templateRow=start}=options||{};
  const last=target.base.maxRow;
  if(!['insert','delete'].includes(action)||![start,count,templateRow].every(Number.isInteger)||
     start<1||count<1||count>50000||start>last+(action==='insert'?1:0)||
     (action==='insert' && (last+count>100000||templateRow<1||templateRow>last))||
     (action==='delete' && start+count-1>last))throw Error('Khoảng hàng không hợp lệ hoặc vượt giới hạn bảng.');
  if(Object.keys(model.zip.files).some(k=>/^xl\/(?:charts\/|pivot|slicer|externalLinks\/|vbaProject|model\/|tables\/|connections\.xml|metadata\.xml)/i.test(k)))
    unsafe('workbook có biểu đồ, bảng liên kết, pivot, macro hoặc siêu dữ liệu nâng cao');
  if(action==='insert'){
    const sourceCells=Object.keys(target.base.cells), templateCols=new Set();
    for(const a of sourceCells)if(pos(a)[0]===templateRow)templateCols.add(a);
    for(const [a,p] of target.edits)if(p.format&&pos(a)[0]===templateRow)templateCols.add(a);
    if(sourceCells.length+count*templateCols.size>1000000)
      unsafe('số ô sau khi sao chép định dạng hàng sẽ vượt một triệu ô');
  }
  const op={action,start,count,templateRow};
  const changes=[];
  for(const s of model.sheets){
    if(!s.worksheet)unsafe('workbook có sheet đặc biệt');
    const edits=transformedEdits(s,target,op);
    let next={edits};
    // Read an unvisited worksheet once to index formula/link presence; nonreferencing
    // sheets then need no parsing or rewriting, including large many-sheet indices.
    let source;
    if(s===target||s.rowXml || model.rowSources.get(s.source)!==false){
      if(s.rowXml)source=s.rowXml;
      else{
        source=await model.xmlText(s.source);
        if(!model.rowSources.has(s.source))model.rowSources.set(s.source,/<(?:[\w.-]+:)?(?:f|formula\d*|hyperlink|extLst)\b/.test(source));
      }
      if(s===target||model.rowSources.get(s.source)||s.rowXml){
        const xml=parseXml(source);
        if(s!==target)checkOtherRules(xml.root,s.name,target.name,op);
        const formulas=transformFormulas(xml.root,s,target,op);
        const links=internalLinks(xml.root,s.name,target.name,op);
        if(s===target){
          const rels=await drawingRelationships(model,s);
          await checkDrawingParts(model,s,xml.root,rels);
          next.noteParts=await prepareNotes(model,s,xml.root,rels,op);
          changeSheetRows(xml.root,s.base,op,s.name);
        }
        if(s===target||formulas||links){
          next.rowXml=xmlBytes(xml);
          next.base=(s.base || s===target) ? model.readBase(xml.root) : undefined;
          if(s===target)next.sizes=transformedSizes(s,op);
        }
      }
    }
    if(next.rowXml||s.edits!==edits){
      const before=Object.fromEntries(Object.keys(next).map(k=>[k,s[k]]));
      changes.push({s,before,after:next});
    }
  }
  const wb=model.rowBookXml?parseXml(model.rowBookXml):await model.xml(model.bookPath);
  let changedBook=false;
  for(const n of kids(one(wb.root,'definedNames'),'definedName')){
    const index=n.attrs.localSheetId;
    const owner=index===undefined?null:model.sheets[Number(index)]?.name??null;
    const old=text(n), value=rowFormula(old,owner,target.name,op);
    if(value!==old){
      if(value==='#REF!' && ['_xlnm.Print_Area','_xlnm.Print_Titles','_xlnm._FilterDatabase'].includes(n.attrs.name))
        remove(one(wb.root,'definedNames'),n);
      else n.children=[value];
      changedBook=true;
    }
  }
  const previous=model.rowBookXml,after=changedBook?xmlBytes(wb):previous;
  model.txn(()=>{for(const {s,after} of changes)Object.assign(s,after);model.rowBookXml=after;},
            ()=>{for(const {s,before} of changes)Object.assign(s,before);model.rowBookXml=previous;});
  return model.status();
}
