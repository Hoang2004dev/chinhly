import {element,kids,local,one,pos,ref,remove,text,val,parseXml,xmlBytes,writeMerges} from './workbook-xml.js';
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

function unsafe(reason,op){
  const verb=op?.action==='move'?'di chuyển':'chèn/xóa';
  throw Error('Chưa thể '+verb+' '+(op?.axis==='col'?'cột':'hàng')+' an toàn: '+reason+'.');
}
function moveIndex(n,{start,count,dest}){
  const end=start+count-1;
  if(dest>end){
    if(n>=start&&n<=end)return n+(dest-1-end);
    if(n>end&&n<dest)return n-count;
    return n;
  }
  if(n>=dest&&n<start)return n+count;
  if(n>=start&&n<=end)return n-(start-dest);
  return n;
}
function inverseMoveIndex(n,{start,count,dest}){
  const end=start+count-1;
  if(dest>end){
    const movedStart=dest-count, movedEnd=dest-1;
    if(n>=movedStart&&n<=movedEnd)return n-(dest-1-end);
    if(n>=start&&n<movedStart)return n+count;
    return n;
  }
  const movedStart=dest, movedEnd=dest+count-1;
  if(n>=movedStart&&n<=movedEnd)return n+(start-dest);
  if(n>movedEnd&&n<=end)return n-count;
  return n;
}
function shiftSpan(a,b,op){
  const {start,count,action}=op;
  if(action==='move'){
    if(a===b){const m=moveIndex(a,op);return [m,m];}
    const end=start+count-1;
    const winLo=Math.min(start,op.dest), winHi=Math.max(end,op.dest-1);
    if(b<winLo||a>winHi)return [a,b];
    if(a>=start&&b<=end)return [moveIndex(a,op),moveIndex(b,op)];
    if(op.dest>end&&a>end&&b<op.dest)return [a-count,b-count];
    if(op.dest<start&&a>=op.dest&&b<start)return [a+count,b+count];
    if(a<=winLo&&b>=winHi)return [a,b];
    unsafe('vùng tham chiếu cắt ngang ranh giới di chuyển',op);
  }
  if(action==='insert')return [a>=start?a+count:a,b>=start?b+count:b];
  const end=start+count-1;
  if(b<start)return [a,b];
  if(a>end)return [a-count,b-count];
  if(a>=start && b<=end)return null;
  return [Math.min(a,start), b>end?b-count:start-1];
}
function newIndex(n,op){return shiftSpan(n,n,op)?.[0];}
const colLetters=c=>ref(1,c).slice(0,-1);

function transformAddress(addr,op){
  const parts=addr.split(/\s*:\s*/);
  if(op.axis==='col'){
    const matches=parts.map(p=>/^(\$?)([a-z]{1,3})(\$?\d+)?$/i.exec(p));
    if(matches.some(m=>!m))return addr; // 1:1 contains all columns.
    const cols=matches.map(m=>pos(m[2]+'1')[1]);
    if(cols.some(c=>c>LAST_COL)||matches.some(m=>m[3]&&Number(m[3].slice(m[3][0]==='$'?1:0))>LAST_ROW))return addr;
    const reverse=cols.length===2&&cols[0]>cols[1];
    const span=shiftSpan(Math.min(...cols),Math.max(...cols),op);
    if(!span)return null;
    if(span[1]>LAST_COL){
      if(cols.includes(LAST_COL)&&parts.length===2)span[1]=LAST_COL;
      else unsafe('tham chiếu vượt số cột tối đa của Excel',op);
    }
    if(reverse)span.reverse();
    return matches.map((m,i)=>m[1]+colLetters(span[i])+(m[3]||'')).join(':');
  }
  const matches=parts.map(p=>/^(\$?[a-z]{1,3})?(\$?)(\d+)$/i.exec(p));
  if(matches.some(m=>!m))return addr; // A:A contains all rows.
  const nums=matches.map(m=>Number(m[3]));
  if(nums.some(n=>n>LAST_ROW)||matches.some(m=>m[1]&&pos(m[1]+'1')[1]>LAST_COL))return addr;
  const reverse=nums.length===2&&nums[0]>nums[1];
  const span=shiftSpan(Math.min(...nums),Math.max(...nums),op);
  if(!span)return null;
  if(span[1]>LAST_ROW){
    if(nums.includes(LAST_ROW)&&parts.length===2)span[1]=LAST_ROW;
    else unsafe('tham chiếu vượt số hàng tối đa của Excel',op);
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
    unsafe('công thức có tham chiếu ngoài, ba chiều hoặc nhiều tiền tố sheet',op);
  return formula.replace(tokens,(whole,string,qualifier,addr)=>{
    if(string||!addr)return whole;
    const name=qualifier?qualifier.slice(0,-1).replace(/^'|'$/g,'').replace(/''/g,"'"):owner;
    if(name===null)unsafe('tên định nghĩa toàn workbook có tham chiếu thiếu tên sheet',op);
    if(name.toLowerCase()!==target.toLowerCase())return whole;
    const value=transformAddress(addr,op);
    return value===null?'#REF!':(qualifier||'')+value;
  });
}

function shiftedRanges(value,op){
  return value.trim().split(/\s+/).map(addr=>transformAddress(addr,op)).filter(Boolean).join(' ');
}
function transformedEdits(s,target,op) {
  const edits=new Map(), colAxis=op.axis==='col', tpl=colAxis?op.templateCol:op.templateRow;
  let changed=false;
  for(const [a,patch] of s.edits){
    const [r,c]=pos(a), old=colAxis?c:r, n=s===target?newIndex(old,op):old;
    if(n===undefined){changed=true;continue;}
    let updated=patch;
    if(patch.value?.formula){
      const v=rowFormula(patch.value.value,s.name,target.name,op);
      if(v!==patch.value.value){updated={...patch,value:{...patch.value,value:v}};changed=true;}
    }
    edits.set(colAxis?ref(r,n):ref(n,c),updated);
    if(n!==old)changed=true;
    if(s===target&&op.action==='insert'&&old===tpl&&patch.format){
      for(let i=0;i<op.count;i++)edits.set(colAxis?ref(r,op.start+i):ref(op.start+i,c),{format:{...patch.format}});
      changed=true;
    }
  }
  return changed?edits:s.edits;
}
function transformedSizes(s,op){
  const prefix=op.axis==='col'?'c':'r', tpl=op.axis==='col'?op.templateCol:op.templateRow;
  const sizes=new Map();
  for(const [key,v] of s.sizes){
    if(key[0]!==prefix){sizes.set(key,v);continue;}
    const n=newIndex(Number(key.slice(1)),op);
    if(n!==undefined)sizes.set(prefix+n,v);
  }
  const size=op.action==='insert'?s.sizes.get(prefix+tpl):undefined;
  if(op.action==='insert'&&size!==undefined)
    for(let i=0;i<op.count;i++)sizes.set(prefix+(op.start+i),size);
  return sizes;
}
function transformedHiddenWidths(s,op){
  if(op.axis!=='col'||!s.hiddenWidths?.size)return s.hiddenWidths;
  const out=new Map();
  for(const [c,v] of s.hiddenWidths){
    const n=newIndex(c,op);
    if(n!==undefined)out.set(n,v);
  }
  return out;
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
      const colAxis=op.axis==='col', tpl=colAxis?op.templateCol:op.templateRow;
      if((colAxis?c1:r1)<=tpl && tpl<=(colAxis?c2:r2)){
        const [a,z=a]=updated.split(':'), p1=pos(a), p2=pos(z);
        const lo=colAxis?p1[1]:p1[0], hi=colAxis?p2[1]:p2[0], end=op.start+op.count-1;
        if(op.start<=hi+1 && end>=lo-1)
          updated=colAxis?ref(r1,Math.min(lo,op.start))+':'+ref(r2,Math.max(hi,end)):ref(Math.min(lo,op.start),c1)+':'+ref(Math.max(hi,end),c2);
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
    const colAxis=op.axis==='col', newIdx=colAxis?newC:newR, tpl=colAxis?op.templateCol:op.templateRow;
    // Relative rule formulas are evaluated from the first cell in sqref.
    // Rebase at its surviving source row/col, then move to an inherited blank row/col if needed.
    const insertedHere=op.action==='insert'&&newIdx>=op.start&&newIdx<op.start+op.count;
    const sourceIdx=insertedHere?tpl:op.action==='move'?inverseMoveIndex(newIdx,op):newIdx<op.start?newIdx:newIdx+(op.action==='delete'?op.count:-op.count);
    ruleFormulas(rule,f=>{
      if(/\bINDIRECT\s*\(/i.test(f.replace(hiddenStrings,'""')))unsafe('quy tắc tham chiếu động qua INDIRECT',op);
      const rewritten=rowFormula(rebaseFormula(f,colAxis?newR-r:sourceIdx-r,colAxis?sourceIdx-c:newC-c),name,name,op);
      if(!insertedHere)return rewritten;
      const shift=newIdx-newIndex(sourceIdx,op);
      return rebaseFormula(rewritten,colAxis?0:shift,colAxis?shift:0);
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
  const group=one(root,op.axis==='col'?'colBreaks':'rowBreaks');
  if(!group)return;
  for(const brk of kids(group,'brk')){
    // OOXML stores the zero-based index following a manual page break.
    const idx=newIndex(Number(brk.attrs.id)+1,op);
    if(idx===undefined)remove(group,brk);else brk.attrs.id=String(idx-1);
  }
  const breaks=kids(group,'brk');
  if(!breaks.length)remove(root,group);
  else{
    group.attrs.count=String(breaks.length);
    group.attrs.manualBreakCount=String(breaks.filter(x=>['1','true'].includes(x.attrs.man)).length);
  }
}
function transformColsXml(root,op){
  const colsNode=one(root,'cols');
  if(!colsNode)return;
  if(op.action==='move'){
    const end=op.start+op.count-1;
    const winLo=Math.min(op.start,op.dest), winHi=Math.max(end,op.dest-1);
    const items=[];
    for(const colNode of kids(colsNode,'col')){
      const min=Number(colNode.attrs.min), max=Number(colNode.attrs.max);
      if(!Number.isInteger(min)||!Number.isInteger(max)||min<1||max<min)continue;
      const baseAttrs={...colNode.attrs};delete baseAttrs.min;delete baseAttrs.max;
      if(max<winLo||min>winHi){
        items.push({min,max,attrs:baseAttrs});
        continue;
      }
      if(min<winLo)items.push({min,max:winLo-1,attrs:{...baseAttrs}});
      const ovLo=Math.max(min,winLo), ovHi=Math.min(max,winHi);
      for(let c=ovLo;c<=ovHi;c++){
        const nc=moveIndex(c,op);
        items.push({min:nc,max:nc,attrs:{...baseAttrs}});
      }
      if(max>winHi)items.push({min:winHi+1,max,attrs:{...baseAttrs}});
    }
    items.sort((a,b)=>a.min-b.min);
    const merged=[];
    for(const item of items){
      const prev=merged[merged.length-1];
      if(prev&&prev.max+1===item.min&&JSON.stringify(prev.attrs)===JSON.stringify(item.attrs)){
        prev.max=item.max;
      }else{
        merged.push(item);
      }
    }
    colsNode.children=merged.map(it=>element(colsNode,'col',{min:String(it.min),max:String(it.max),...it.attrs}));
    if(!colsNode.children.length)remove(root,colsNode);
    return;
  }
  const nextCols=[];
  let templateAttrs=null;
  for(const colNode of kids(colsNode,'col')){
    const min=Number(colNode.attrs.min), max=Number(colNode.attrs.max);
    if(!Number.isInteger(min)||!Number.isInteger(max)||min<1||max<min)continue;
    if(min<=op.templateCol&&op.templateCol<=max){
      templateAttrs={...colNode.attrs};delete templateAttrs.min;delete templateAttrs.max;
    }
    if(op.action==='delete'){
      const span=shiftSpan(min,max,op);
      if(span){colNode.attrs.min=String(span[0]);colNode.attrs.max=String(span[1]);nextCols.push(colNode);}
    }else if(max<op.start){
      nextCols.push(colNode);
    }else if(min>=op.start){
      colNode.attrs.min=String(min+op.count);colNode.attrs.max=String(Math.min(LAST_COL,max+op.count));
      nextCols.push(colNode);
    }else{
      colNode.attrs.max=String(Math.min(LAST_COL,max+op.count));
      nextCols.push(colNode);
    }
  }
  if(op.action==='insert'&&templateAttrs){
    const end=op.start+op.count-1;
    if(!nextCols.some(n=>Number(n.attrs.min)<=op.start&&end<=Number(n.attrs.max)))
      nextCols.push(element(colsNode,'col',{min:String(op.start),max:String(end),...templateAttrs}));
  }
  nextCols.sort((a,b)=>Number(a.attrs.min)-Number(b.attrs.min));
  if(nextCols.length)colsNode.children=nextCols;else remove(root,colsNode);
}
function changeSheetAxis(root,b,op,name){
  for(const tag of ['oleObjects','controls','tableParts','pivotTableParts','protectedRanges','customSheetViews','scenarios','cellWatches'])
    if(one(root,tag))unsafe('sheet có thành phần '+tag+' cần cập nhật trong Excel',op);
  if(op.action==='move'){
    const end=op.start+op.count-1;
    for(const node of kids(one(root,'mergeCells'),'mergeCell')){
      const [p1,p2=p1]=node.attrs.ref.split(':').map(pos);
      const lo=op.axis==='col'?Math.min(p1[1],p2[1]):Math.min(p1[0],p2[0]);
      const hi=op.axis==='col'?Math.max(p1[1],p2[1]):Math.max(p1[0],p2[0]);
      const splitsSource=(lo<op.start&&hi>=op.start)||(lo<=end&&hi>end);
      const splitsDest=lo<op.dest&&hi>=op.dest;
      if(splitsSource||splitsDest)
        throw Error(op.axis==='col'
          ?'Không thể di chuyển cột vì có ô gộp cắt ngang vị trí nguồn hoặc đích.'
          :'Không thể di chuyển hàng vì có ô gộp cắt ngang vị trí nguồn hoặc đích.');
    }
  }
  changeRules(root,name,op);
  changeBreaks(root,op);
  const data=one(root,'sheetData');if(!data)unsafe('sheet thiếu sheetData',op);
  const rows=kids(data,'row'), numbered=new Map();let rn=0;
  for(const r of rows){
    rn=Number(r.attrs.r)||rn+1;
    if(rn>100000)unsafe('sheet có dữ liệu ngoài giới hạn 100.000 dòng của bảng',op);
    if(numbered.has(rn))unsafe('hai dòng cùng địa chỉ',op);
    numbered.set(rn,r);
  }
  let maxRow=b.maxRow, maxCol=b.maxCol;
  if(op.axis==='col'){
    transformColsXml(root,op);
    maxCol=op.action==='insert'?b.maxCol+op.count:op.action==='move'?b.maxCol:Math.max(1,b.maxCol-op.count);
    for(const [r,node] of numbered){
      let k=0, seedCell=null;
      const nextCells=[];
      for(const c of kids(node,'c')){
        k=c.attrs.r?pos(c.attrs.r)[1]:k+1;
        if(op.action==='insert'&&k===op.templateCol)seedCell=c;
        if(c.attrs.cm||c.attrs.vm||one(c,'extLst'))unsafe('ô chứa siêu dữ liệu đặc biệt',op);
        const nk=newIndex(k,op);
        if(nk===undefined)continue;
        c.attrs.r=ref(r,nk);maxCol=Math.max(maxCol,nk);
        nextCells.push(c);
      }
      if(op.action==='insert'&&seedCell?.attrs.s!==undefined){
        for(let i=0;i<op.count;i++)nextCells.push(element(node,'c',{r:ref(r,op.start+i),s:seedCell.attrs.s}));
        nextCells.sort((a,b)=>pos(a.attrs.r)[1]-pos(b.attrs.r)[1]);
      }else if(op.action==='move'){
        nextCells.sort((a,b)=>pos(a.attrs.r)[1]-pos(b.attrs.r)[1]);
      }
      node.children=[...nextCells,...node.children.filter(n=>typeof n!=='string'&&local(n)!=='c')];
    }
  }else{
    const seed=numbered.get(op.templateRow);
    const newRows=[];
    maxRow=op.action==='insert'?b.maxRow+op.count:op.action==='move'?b.maxRow:Math.max(1,b.maxRow-op.count);
    for(const [r,node] of numbered){
      const n=newIndex(r,op);
      if(n===undefined)continue;
      newRows.push(node);
      let k=0;node.attrs.r=String(n);
      for(const c of kids(node,'c')){
        k=c.attrs.r?pos(c.attrs.r)[1]:k+1;
        if(c.attrs.cm||c.attrs.vm||one(c,'extLst'))unsafe('ô chứa siêu dữ liệu đặc biệt',op);
        c.attrs.r=ref(n,k);maxCol=Math.max(maxCol,k);
      }
    }
    if(op.action==='insert'){
      for(let i=0;i<op.count;i++)newRows.push(template(seed,op.start+i,data));
      newRows.sort((a,b)=>Number(a.attrs.r)-Number(b.attrs.r));
    }else if(op.action==='move'){
      newRows.sort((a,b)=>Number(a.attrs.r)-Number(b.attrs.r));
    }
    data.children=[...newRows,...data.children.filter(n=>typeof n!=='string'&&local(n)!=='row')];
  }
  const dim=one(root,'dimension');
  if(dim){
    const cells=dim.attrs.ref.split(':').map(pos);
    if(Math.max(...cells.map(([r])=>r))>100000)unsafe('kích thước sheet vượt giới hạn hiển thị',op);
    if(op.axis==='col')maxRow=Math.max(maxRow,...cells.map(([r])=>r));
    else maxCol=Math.max(maxCol,...cells.map(([,c])=>c));
    dim.attrs.ref='A1:'+ref(maxRow,maxCol);
  }else{
    // A trailing empty row still counts after export and re-open.
    const node=element(root,'dimension',{ref:'A1:'+ref(maxRow,maxCol)});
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
    if(!old)unsafe('vùng lọc chưa xác định',op);
    // An Excel filter header is semantic; deleting it drops the filter.
    const header=pos(old.split(':')[0])[0], value=transformAddress(old,op);
    if(!value||(op.axis!=='col'&&newIndex(header,op)===undefined))remove(root,filter);
    else{
      filter.attrs.ref=value;
      if(op.axis==='col'){
        const oldCol=pos(old.split(':')[0])[1], newCol=pos(value.split(':')[0])[1];
        for(const fc of kids(filter,'filterColumn')){
          const shifted=newIndex(oldCol+Number(fc.attrs.colId),op);
          if(shifted===undefined)remove(filter,fc);else fc.attrs.colId=String(shifted-newCol);
        }
      }
    }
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
        const [r,c]=pos(node.attrs[key]);
        node.attrs[key]=op.axis==='col'?ref(r,newIndex(c,op)??op.start):ref(newIndex(r,op)??op.start,c);
      }
      if(node.attrs.sqref){
        try{node.attrs.sqref=shiftedRanges(node.attrs.sqref,op)||node.attrs.activeCell||'A1';}
        catch{node.attrs.sqref=node.attrs.activeCell||'A1';}
      }
    }
    const splitAttr=op.axis==='col'?'xSplit':'ySplit';
    if(op.action!=='move'&&pane&&['frozen','frozenSplit'].includes(pane.attrs.state)&&pane.attrs[splitAttr]){
      const old=Number(pane.attrs[splitAttr]);
      if(op.start<=old)pane.attrs[splitAttr]=String(Math.max(0,old+(op.action==='insert'?op.count:-Math.min(op.count,old-op.start+1))));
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
        unsafe('một quy tắc trên sheet khác tham chiếu vùng '+(op.axis==='col'?'cột':'hàng')+' đang sửa',op);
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
async function prepareAxis(model,id,options,axis){
  const colAxis=axis==='col', target=await model.editable(id,options?.includeHidden===true);
  const {action,start,count=1,dest}=options||{};
  const tpl=colAxis?(options?.templateCol??start):(options?.templateRow??start);
  const last=colAxis?target.base.maxCol:target.base.maxRow;
  const maxLimit=colAxis?512:100000, maxCount=colAxis?512:50000;
  let op;
  if(action==='move'){
    if(![start,count,dest].every(Number.isInteger)||start<1||count<1||count>maxCount||start+count-1>last||dest<1||dest>last+1)
      throw Error('Khoảng '+(colAxis?'cột':'hàng')+' di chuyển không hợp lệ.');
    if(dest>=start&&dest<=start+count)return model.status();
    op={axis:colAxis?'col':'row',action:'move',start,count,dest};
  }else{
    if(!['insert','delete'].includes(action)||![start,count,tpl].every(Number.isInteger)||
       start<1||count<1||count>maxCount||start>last+(action==='insert'?1:0)||
       (action==='insert' && (last+count>maxLimit||tpl<1||tpl>last))||
       (action==='delete' && start+count-1>last))
      throw Error('Khoảng '+(colAxis?'cột':'hàng')+' không hợp lệ hoặc vượt giới hạn bảng.');
    op=colAxis?{axis:'col',action,start,count,templateCol:tpl}:{axis:'row',action,start,count,templateRow:tpl};
  }
  if(Object.keys(model.zip.files).some(k=>/^xl\/(?:charts\/|pivot|slicer|externalLinks\/|vbaProject|model\/|tables\/|connections\.xml|metadata\.xml)/i.test(k)))
    unsafe('workbook có biểu đồ, bảng liên kết, pivot, macro hoặc siêu dữ liệu nâng cao',op);
  if(action==='insert'){
    const sourceCells=Object.keys(target.base.cells), templateCells=new Set(), coord=colAxis?1:0;
    for(const a of sourceCells)if(pos(a)[coord]===tpl)templateCells.add(a);
    for(const [a,p] of target.edits)if(p.format&&pos(a)[coord]===tpl)templateCells.add(a);
    if(sourceCells.length+count*templateCells.size>1000000)
      unsafe('số ô sau khi sao chép định dạng '+(colAxis?'cột':'hàng')+' sẽ vượt một triệu ô',op);
  }
  const changes=[];
  for(const s of model.sheets){
    if(!s.worksheet)unsafe('workbook có sheet đặc biệt',op);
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
          if(s.merges!==null)writeMerges(xml.root,s.merges);
          changeSheetAxis(xml.root,s.base,op,s.name);
        }
        if(s===target||formulas||links){
          next.rowXml=xmlBytes(xml);
          next.base=(s.base || s===target) ? model.readBase(xml.root) : undefined;
          if(next.base)await model.loadNotes({path:s.path,noteParts:next.noteParts??s.noteParts},next.base);
          if(s===target){next.sizes=transformedSizes(s,op);next.hiddenWidths=transformedHiddenWidths(s,op);next.merges=null;}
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
export async function prepareRows(model,id,options){return prepareAxis(model,id,options,'row');}
export async function prepareCols(model,id,options){return prepareAxis(model,id,options,'col');}
