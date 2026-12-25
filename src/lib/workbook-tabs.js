import {clone,kids,local,one,parseXml,relFile,remove,resolvePart,text,xmlBytes} from './workbook-xml.js';

const sheetToken=/"(?:[^"]|"")*"|'((?:[^']|'')+)'!|(?<![#\p{L}\p{M}\p{N}_.])(\[[^\]]*\])?([\p{L}\p{M}\p{N}_.\\]+)!/gu;
const equal=(a,b)=>a.toLowerCase()===b.toLowerCase();
const threeDimensional=/(?:'[^']*:[^']*'|[\p{L}\p{N}_.'\\]+\s*:\s*[\p{L}\p{N}_.'\\]+)!/u;

function has3dReference(value){
  return threeDimensional.test(String(value||'').replace(/"(?:[^"]|"")*"/g,'""'));
}

/** Reordering sheets changes the meaning of 3-D formulas, even if their text stays unchanged. */
export async function assertSafeSheetSort(model){
  const check=value=>{if(has3dReference(value))throw Error('Workbook có tham chiếu 3 chiều giữa các sheet. Hãy sắp xếp trong Excel sau khi kiểm tra công thức.');};
  const visit=node=>{
    if(!node||typeof node!=='object')return;
    if(['f','formula','formula1','formula2','definedName'].includes(local(node)))check(text(node));
    if(local(node)==='hyperlink'&&node.attrs.location)check(node.attrs.location);
    for(const child of node.children||[])visit(child);
  };
  const wb=model.rowBookXml?parseXml(model.rowBookXml):await model.xml(model.bookPath);
  visit(wb.root);
  for(const sheet of model.sheets){
    const doc=sheet.rowXml?parseXml(sheet.rowXml):await model.xml(sheet.source);
    visit(doc.root);
    for(const patch of sheet.edits.values())if(patch.value?.formula)check(patch.value.value);
  }
}

function replaceName(value,oldName,newName){
  if(!value.includes('!'))return value;
  const plain=value.replace(/"(?:[^"]|"")*"/g,'""');
  if(threeDimensional.test(plain))
    throw Error('Tham chiếu ba chiều giữa các sheet cần cập nhật trong Excel.');
  return value.replace(sheetToken,(token,quoted,external,unquoted)=>{
    const name=quoted?.replaceAll("''","'")??unquoted;
    if(!name||external||!equal(name,oldName))return token;
    return newName===null?'#REF!':"'"+newName.replaceAll("'","''")+"'!";
  });
}
function rewriteNode(node,oldName,newName){
  let changed=false;
  const change=v=>replaceName(v,oldName,newName);
  function visit(n,parent){
    const tag=local(n);
    if(['f','formula','formula1','formula2'].includes(tag) && !n.children.some(c=>c?.name)){
      const before=text(n),after=change(before);
      if(after!==before){n.children=[after];changed=true;
        if(local(parent)==='c'&&one(parent,'v'))remove(parent,one(parent,'v'));
      }
    }
    const key=tag==='hyperlink'?'location':tag==='cfvo'&&n.attrs.type==='formula'?'val':null;
    if(key&&n.attrs[key]){
      const updated=change(n.attrs[key]);if(updated!==n.attrs[key]){n.attrs[key]=updated;changed=true;}
    }
    for(const c of n.children)if(c?.name)visit(c,n);
  }
  visit(node,null);return changed;
}
function updateNames(wb,oldList,newList,action,source,newName,duplicate){
  const group=one(wb.root,'definedNames');if(!group)return false;
  let changed=false;
  for(const n of kids(group,'definedName')){
    const index=n.attrs.localSheetId,owner=index===undefined?null:oldList[Number(index)];
    if(index!==undefined&&!owner)throw Error('Chỉ số sheet của tên định nghĩa không hợp lệ.');
    const before=text(n);
    if(owner&&!newList.includes(owner)){remove(group,n);changed=true;continue;}
    if(owner && Number(index)!==newList.indexOf(owner)){n.attrs.localSheetId=String(newList.indexOf(owner));changed=true;}
    if(action==='clone' && owner===source){
      const copy=clone(n);copy.attrs.localSheetId=String(newList.indexOf(duplicate));
      copy.children=[replaceName(before,source.name,newName)];group.children.push(copy);changed=true;
    }
    if(action==='delete'||action==='rename'){
      const after=replaceName(before,source.name,action==='delete'?null:newName);
      if(after!==before){n.children=[after];changed=true;}
    }
  }
  if(!kids(group,'definedName').length)remove(wb.root,group);
  return changed;
}
export async function tabReferences(model,list,action,source,newName,duplicate){
  const wb=model.rowBookXml?parseXml(model.rowBookXml):await model.xml(model.bookPath);
  const bookChanged=updateNames(wb,model.sheets,list,action,source,newName,duplicate);
  const bookXml=bookChanged?xmlBytes(wb):model.rowBookXml;
  const changes=[];
  if(action==='move')return {changes,bookXml};
  model.tabRefSources??=new Map();
  for(const s of action==='clone'?[duplicate]:list){
    const next={};
    let xml=s.rowXml;
    if(!xml && model.tabRefSources.get(s.source)!==false){
      xml=await model.xmlText(s.source);
      model.tabRefSources.set(s.source,/!|&#/.test(xml));
    }
    const replacement=action==='delete'?null:newName;
    if(xml&&(/!|&#/.test(xml))){
      const doc=parseXml(xml);
      if(rewriteNode(doc.root,source.name,replacement)){
        next.rowXml=xmlBytes(doc);
        if(s.base)next.base=model.readBase(doc.root);
      }
    }
    for(const [a,patch] of s.edits){
      if(!patch.value?.formula)continue;
      const value=replaceName(patch.value.value,source.name,replacement);
      if(value===patch.value.value)continue;
      (next.edits??=new Map(s.edits)).set(a,{...patch,value:{...patch.value,value}});
    }
    if(Object.keys(next).length)changes.push({s,after:next,before:Object.fromEntries(Object.keys(next).map(k=>[k,s[k]]))});
  }
  return {changes,bookXml};
}

// Only unlink worksheet-owned leaf parts. A part still named by another
// relationship is shared, and remains in the workbook.
export async function deleteCandidates(model,s){
  if(!model.originalSheets.includes(s)||s.tabChildren)return;
  const relsPath=relFile(s.path), children=[];
  if(model.zip.file(relsPath)){
    for(const link of kids((await model.xml(relsPath)).root,'Relationship')){
      if(link.attrs.TargetMode==='External')continue;
      const kind=link.attrs.Type.split('/').at(-1);
      if(!['drawing','vmlDrawing','comments','threadedComment','documenttask'].includes(kind))
        throw Error('Sheet có thành phần liên kết '+kind+' chưa hỗ trợ xóa.');
      const path=resolvePart(s.path,link.attrs.Target);
      if(!model.zip.file(path)||model.zip.file(relFile(path)))
        throw Error('Sheet có thành phần đồ họa hoặc ghi chú kèm liên kết riêng, cần xóa trong Excel.');
      if(kind==='vmlDrawing'){
        const doc=await model.xml(path);
        const allowed=doc.root.children.filter(n=>n?.name).every(n=>['shapelayout','shapetype'].includes(local(n))||
          local(n)==='shape'&&one(n,'ClientData')?.attrs.ObjectType==='Note');
        if(!allowed)throw Error('Sheet có điều khiển hoặc hình VML, cần xóa trong Excel.');
      }
      children.push(path);
    }
  }
  s.tabChildren=children;
}
export async function pruneSheetParts(model,removed,types){
  const candidates=new Set(removed.flatMap(s=>s.tabChildren||[]));
  for(const s of removed)model.zip.remove(relFile(s.path));
  if(!candidates.size)return;
  for(const path of Object.keys(model.zip.files)){
    if(!path.endsWith('.rels'))continue;
    const owner=path==='_rels/.rels'?'':path.replace(/(^|\/)\x5frels\/([^/]+)\.rels$/,'$1$2');
    for(const r of kids((await model.xml(path)).root,'Relationship')){
      if(r.attrs.TargetMode!=='External')candidates.delete(resolvePart(owner,r.attrs.Target));
    }
  }
  for(const path of candidates){
    model.zip.remove(path);
    for(const ct of kids(types,'Override'))if(ct.attrs.PartName==='/'+path)remove(types,ct);
  }
}
