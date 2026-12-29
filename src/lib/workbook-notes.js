import {drawingTarget} from './workbook-drawings.js';
import {element,kids,local,one,parseXml,pos,ref,relFile,remove,resolvePart,rich,text,xmlBytes} from './workbook-xml.js';

const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const strict='http://purl.oclc.org/ooxml/officeDocument/relationships/';
const threaded='http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const personRelType='http://schemas.microsoft.com/office/2017/10/relationships/person';
const taskType='http://schemas.microsoft.com/office/2019/04/relationships/documenttask';
const noteTypes=new Set([office+'comments',strict+'comments',threaded,taskType]);
const NS_MAIN='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL='http://schemas.openxmlformats.org/package/2006/relationships';
const NS_R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_TC='http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const elements=node=>node.children.filter(n=>n?.name);
function unsupported(reason,op){
  const verb=op?.action==='move'?'di chuyển':'chèn/xóa';
  throw Error('Chưa thể '+verb+' '+(op?.axis==='col'?'cột':'hàng')+' an toàn: '+reason+'.');
}
function moved(n,{start,count,action,dest}){
  if(action==='move'){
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
  if(n<start)return n;
  if(action==='insert')return n+count;
  return n>=start+count?n-count:null;
}
function noteRange(n,max){
  if(!/^\d+$/.test(n)||Number(n)>max)unsupported('tọa độ ghi chú không hợp lệ');
  return Number(n);
}
function relationshipPath(sheet,rel){
  if(rel.attrs.TargetMode && rel.attrs.TargetMode!=='Internal')unsupported('ghi chú có liên kết bên ngoài');
  return resolvePart(sheet.path,rel.attrs.Target);
}
async function partsArePrivate(model,sheet,paths){
  // A comment part belongs to one worksheet. Never move/remove it for two owners.
  if(sheet.path!==sheet.source){
    if(paths.some(p=>!sheet.noteParts?.has(p)))unsupported('ghi chú của bản sao có liên kết dùng chung');
    return;
  }
  if(!model.noteOwners){
    const owners=new Map();
    for(const sh of model.originalSheets){
      const path=relFile(sh.source);
      if(!model.zip.file(path))continue;
      for(const link of kids((await model.xml(path)).root,'Relationship')){
        const type=link.attrs.Type;
        if(link.attrs.TargetMode==='External'||!noteTypes.has(type)&&type!==office+'vmlDrawing'&&type!==strict+'vmlDrawing')continue;
        const part=resolvePart(sh.source,link.attrs.Target);
        owners.set(part,owners.has(part)?null:sh.source);
      }
    }
    model.noteOwners=owners;
  }
  for(const path of paths)if(model.noteOwners.get(path)!==sheet.source||model.zip.file(relFile(path)))
    unsupported('ghi chú có quan hệ dùng chung hoặc có dữ liệu đính kèm');
}
function moveRecords(doc,kind,op,refs){
  const legacy=kind==='comments';
  if(local(doc.root)!==(legacy?'comments':'ThreadedComments'))unsupported('định dạng phần ghi chú chưa hỗ trợ');
  const group=legacy?one(doc.root,'commentList'):doc.root;
  if(!group || (legacy&&elements(doc.root).some(n=>!['authors','commentList'].includes(local(n)))))unsupported('phần ghi chú có cấu trúc mở rộng');
  let changed=false;
  for(const item of elements(group)){
    if(local(item)!==(legacy?'comment':'threadedComment')||!item.attrs.ref)unsupported('ghi chú có cấu trúc hoặc địa chỉ chưa hỗ trợ',op);
    const [r,c]=pos(item.attrs.ref), old=op.axis==='col'?c:r, next=moved(old,op);
    refs.add(ref(r,c));
    if(old===next)continue;
    changed=true;
    if(next===null)remove(group,item);else item.attrs.ref=op.axis==='col'?ref(r,next):ref(next,c);
  }
  return {changed,empty:changed&&!elements(group).length};
}
function moveShape(shape,op,refs){
  const client=one(shape,'ClientData'), row=one(client,'Row'), col=one(client,'Column');
  if(client?.attrs.ObjectType!=='Note'||kids(shape,'ClientData').length!==1||!row||!col||
    elements(shape).some(n=>!['fill','stroke','shadow','path','textbox','ClientData'].includes(local(n))))
    unsupported('sheet chứa hình vẽ hoặc điều khiển VML');
  const r=noteRange(text(row),1048575)+1,c=noteRange(text(col),16383)+1;
  const colAxis=op.axis==='col', oldCoord=colAxis?c:r, nextCoord=moved(oldCoord,op);
  if(!refs.has(ref(r,c)))unsupported('ô gắn ghi chú không khớp khung ghi chú VML',op);
  if(nextCoord===null)return 'remove';
  if(nextCoord!==oldCoord)(colAxis?col:row).children=[String(nextCoord-1)];
  const anchor=one(client,'Anchor');
  if(!anchor)return nextCoord!==oldCoord;
  const old=text(anchor).trim().split(/\s*,\s*/);
  if(old.length!==8)unsupported('khung ghi chú có tọa độ chưa hỗ trợ',op);
  const a=old.map((v,i)=>noteRange(v,[16383,65535,1048575,65535][i%4]));
  if(!one(client,'MoveWithCells')||!one(client,'SizeWithCells'))
    unsupported('khung ghi chú có chế độ cố định vị trí hoặc kích thước',op);
  let changed=false;
  const limit=colAxis?16383:1048575;
  for(const i of (colAxis?[0,4]:[2,6])){
    const mapped=moved(a[i]+1,op);
    if(mapped!==a[i]+1){
      a[i]=(mapped??op.start)-1;
      if(mapped===null)a[i+1]=0;
      if(a[i]>limit)unsupported('khung ghi chú vượt số '+(colAxis?'cột':'dòng')+' tối đa',op);
      changed=true;
    }
  }
  if(changed){
    if(a[2]===a[6]&&a[7]<=a[3])a[7]=a[3]+1;
    if(a[0]===a[4]&&a[5]<=a[1])a[5]=a[1]+1;
    anchor.children=[a.join(', ')];
  }
  return changed||nextCoord!==oldCoord;
}

// Overlay only the parts whose bytes change. All overlays participate in the
// same worksheet transaction and are applied together by exportBytes().
export async function prepareNotes(model,sheet,root,relationships,op){
  const legacy=kids(root,'legacyDrawing'), relevant=relationships.filter(n=>noteTypes.has(n.attrs.Type));
  if(!legacy.length&&!relevant.length)return sheet.noteParts;
  if(legacy.length>1)unsupported('sheet có nhiều lớp ghi chú VML');
  const parts=new Map(sheet.noteParts), removed=new Set(), refs=new Set(), paths=[];
  const read=async p=>parts.has(p)?parseXml(parts.get(p)):model.xml(p);
  const update=(path,doc,result)=>{
    if(result.empty){removed.add(path);parts.set(path,null);}
    else if(result.changed)parts.set(path,xmlBytes(doc));
  };
  for(const link of relevant){
    const path=relationshipPath(sheet,link);paths.push(path);
    const doc=await read(path);
    if(link.attrs.Type===taskType){
      if(local(doc.root)!=='Tasks'||elements(doc.root).length)unsupported('sheet có tác vụ đang gắn với ghi chú');
    }else{
      update(path,doc,moveRecords(doc,link.attrs.Type===threaded?'thread':'comments',op,refs));
    }
  }
  if(legacy.length){
    const path=drawingTarget(sheet,root,legacy[0],relationships,'vmlDrawing');paths.push(path);
    const doc=await read(path);
    if(local(doc.root)!=='xml')unsupported('phần VML của sheet không phải tập hợp ghi chú');
    let changed=false;
    for(const n of elements(doc.root)){
      if(['shapelayout','shapetype'].includes(local(n)))continue;
      if(local(n)!=='shape')unsupported('sheet chứa đối tượng VML ngoài ghi chú');
      const result=moveShape(n,op,refs);
      if(result==='remove')remove(doc.root,n);
      if(result)changed=true;
    }
    const empty=!kids(doc.root,'shape').length;
    // Preserve a pre-existing blank VML part, including its type declarations.
    if(empty&&changed)remove(root,legacy[0]);
    update(path,doc,{empty:empty&&changed,changed});
  }
  if(parts.size||removed.size)await partsArePrivate(model,sheet,paths);
  if(removed.size){
    const p=relFile(sheet.path), doc=await read(p);
    for(const link of kids(doc.root,'Relationship')){
      if(link.attrs.TargetMode!=='External'&&removed.has(resolvePart(sheet.path,link.attrs.Target)))remove(doc.root,link);
    }
    parts.set(p,kids(doc.root,'Relationship').length?xmlBytes(doc):null);
  }
  return parts.size?parts:sheet.noteParts;
}

function relTargetFrom(fromPath,toPath){
  const fromDir=fromPath.split('/').slice(0,-1);
  const toParts=toPath.split('/');
  let i=0;
  while(i<fromDir.length&&i<toParts.length&&fromDir[i]===toParts[i])i++;
  return '../'.repeat(fromDir.length-i)+toParts.slice(i).join('/');
}

function freePartPath(zip,prefix,ext){
  for(let n=1;n<10000;n++){
    const candidate=prefix+n+ext;
    if(!zip.file(candidate))return candidate;
  }
  throw Error('Không tìm được tên tệp ghi chú trống trong workbook.');
}

function nextRelId(relsRoot){
  const used=new Set(kids(relsRoot,'Relationship').map(r=>r.attrs.Id));
  for(let n=1;n<100000;n++){
    const id='rId'+n;
    if(!used.has(id))return id;
  }
  return 'rId'+Date.now();
}

function ensureContentType(typesRoot,partName,contentType){
  const normalized=partName.startsWith('/')?partName:'/'+partName;
  if(kids(typesRoot,'Override').some(n=>n.attrs.PartName===normalized))return false;
  typesRoot.children.push(element(typesRoot,'Override',{PartName:normalized,ContentType:contentType}));
  return true;
}

function ensureDefaultType(typesRoot,extension,contentType){
  if(kids(typesRoot,'Default').some(n=>n.attrs.Extension?.toLowerCase()===extension.toLowerCase()))return false;
  typesRoot.children.unshift(element(typesRoot,'Default',{Extension:extension,ContentType:contentType}));
  return true;
}

function buildVmlBytes(refs){
  const shapes=refs.map((addrStr,i)=>{
    const [r,c]=pos(addrStr);
    const r0=Math.max(0,r-1), c0=Math.max(0,c-1);
    const anchor=`${c0+1}, 15, ${r0}, 10, ${c0+3}, 15, ${r0+4}, 4`;
    return `<v:shape id="_x0000_s${1025+i}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${i+1};visibility:hidden" fillcolor="infoBackground [80]" strokecolor="none [81]" o:insetmode="auto"><v:fill color2="infoBackground [80]"/><v:shadow color="none [81]" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${anchor}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r0}</x:Row><x:Column>${c0}</x:Column></x:ClientData></v:shape>`;
  }).join('');
  const xml=`<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes}</xml>`;
  return new TextEncoder().encode(xml);
}

async function readPersonsMap(model){
  const map=new Map();
  const rels=model.links?Array.from(model.links.values()):[];
  const pRel=rels.find(r=>r.attrs.Type===personRelType&&r.attrs.TargetMode!=='External');
  if(!pRel)return map;
  const pPath=resolvePart(model.bookPath,pRel.attrs.Target);
  if(!model.zip.file(pPath))return map;
  try{
    const doc=await model.xml(pPath);
    for(const p of kids(doc.root,'person')){
      if(p.attrs.id)map.set(p.attrs.id,p.attrs.displayName||p.attrs.userId||'Người dùng');
    }
  }catch{}
  return map;
}

export async function readSheetAnnotations(model,sheet){
  const notes=Object.create(null);
  const comments=[];
  const rPath=relFile(sheet.path);
  const readPart=async p=>{
    if(sheet.noteParts?.has(p)){
      const raw=sheet.noteParts.get(p);
      return raw?parseXml(raw):null;
    }
    if(!model.zip.file(p))return null;
    return model.xml(p);
  };
  const relDoc=await readPart(rPath);
  if(!relDoc)return {notes,comments};
  const links=kids(relDoc.root,'Relationship');
  const tcLink=links.find(l=>l.attrs.Type===threaded&&l.attrs.TargetMode!=='External');
  const threadedRefs=new Set();
  if(tcLink){
    const tcPath=resolvePart(sheet.path,tcLink.attrs.Target);
    const tcDoc=await readPart(tcPath);
    if(tcDoc){
      const persons=await readPersonsMap(model);
      const byId=new Map();
      const rawItems=kids(tcDoc.root,'threadedComment');
      for(const item of rawItems){
        const id=item.attrs.id||('tc-'+Math.random().toString(36).slice(2,10));
        const cellRef=(item.attrs.ref||'').toUpperCase();
        const author=persons.get(item.attrs.personId)||item.attrs.author||'Người dùng';
        const body=text(one(item,'text'));
        const time=item.attrs.dT||'';
        const resolved=item.attrs.done==='1'||item.attrs.done==='true';
        const parentId=item.attrs.parentId||'';
        if(!parentId&&cellRef){
          threadedRefs.add(cellRef);
          const entry={id,sheet:sheet.name,sheetId:sheet.id,cell:cellRef,author,text:body,time,resolved,quoted:'',replies:[]};
          byId.set(id,entry);
          comments.push(entry);
        }else if(parentId){
          const parent=byId.get(parentId);
          if(parent)parent.replies.push({id,author,text:body,time,action:''});
        }
      }
    }
  }
  const cLink=links.find(l=>(l.attrs.Type===office+'comments'||l.attrs.Type===strict+'comments')&&l.attrs.TargetMode!=='External');
  if(cLink){
    const cPath=resolvePart(sheet.path,cLink.attrs.Target);
    const cDoc=await readPart(cPath);
    if(cDoc){
      const list=one(cDoc.root,'commentList');
      for(const item of kids(list,'comment')){
        const cellRef=(item.attrs.ref||'').toUpperCase();
        if(!cellRef)continue;
        const body=rich(one(item,'text'));
        if(!body)continue;
        if(threadedRefs.has(cellRef)&&body.startsWith('[Threaded comment]'))continue;
        notes[cellRef]=body;
      }
    }
  }
  return {notes,comments};
}

const makeXmlDoc=root=>({document:{name:'',children:[root]},root});

export async function writeSheetAnnotations(model,sheet,sheetRoot,wbRelDoc,typesRoot){
  let wbRelsChanged=false, ctChanged=false, sheetXmlChanged=false;
  const rPath=relFile(sheet.path);
  let relDoc=sheet.noteParts?.has(rPath)&&sheet.noteParts.get(rPath)
    ?parseXml(sheet.noteParts.get(rPath))
    :model.zip.file(rPath)?await model.xml(rPath)
    :makeXmlDoc({name:'Relationships',attrs:{xmlns:NS_REL},children:[]});
  let relsChanged=false;
  const links=()=>kids(relDoc.root,'Relationship');

  if(sheet.noteEdits?.size){
    const mergedNotes=Object.create(null);
    for(const [k,v] of Object.entries(sheet.base?.notes||{}))if(v)mergedNotes[k]=v;
    for(const [k,v] of sheet.noteEdits){if(v)mergedNotes[k]=v;else delete mergedNotes[k];}
    const entries=Object.entries(mergedNotes).sort((a,b)=>a[0].localeCompare(b[0]));
    const cLink=links().find(l=>(l.attrs.Type===office+'comments'||l.attrs.Type===strict+'comments')&&l.attrs.TargetMode!=='External');
    const vLink=links().find(l=>(l.attrs.Type===office+'vmlDrawing'||l.attrs.Type===strict+'vmlDrawing')&&l.attrs.TargetMode!=='External');
    if(!entries.length){
      if(cLink){
        const cPath=resolvePart(sheet.path,cLink.attrs.Target);
        model.zip.remove(cPath);
        remove(relDoc.root,cLink);relsChanged=true;
        for(const ct of kids(typesRoot,'Override'))if(ct.attrs.PartName==='/'+cPath){remove(typesRoot,ct);ctChanged=true;}
      }
      if(vLink){
        const vPath=resolvePart(sheet.path,vLink.attrs.Target);
        model.zip.remove(vPath);
        remove(relDoc.root,vLink);relsChanged=true;
        for(const ld of kids(sheetRoot,'legacyDrawing')){remove(sheetRoot,ld);sheetXmlChanged=true;}
      }
    }else{
      let cPath;
      if(cLink)cPath=resolvePart(sheet.path,cLink.attrs.Target);
      else{
        cPath=freePartPath(model.zip,'xl/comments','.xml');
        const id=nextRelId(relDoc.root);
        relDoc.root.children.push(element(relDoc.root,'Relationship',{Id:id,Type:office+'comments',Target:relTargetFrom(sheet.path,cPath)}));
        relsChanged=true;
      }
      const cRoot={name:'comments',attrs:{xmlns:NS_MAIN},children:[]};
      const authors=element(cRoot,'authors');
      authors.children.push(element(authors,'author',{},['Người dùng']));
      cRoot.children.push(authors);
      const list=element(cRoot,'commentList');
      for(const [cellRef,body] of entries){
        const item=element(list,'comment',{ref:cellRef,authorId:'0'});
        const tWrap=element(item,'text');
        const rNode=element(tWrap,'r');
        rNode.children.push(element(rNode,'t',{'xml:space':'preserve'},[body]));
        tWrap.children.push(rNode);
        item.children.push(tWrap);
        list.children.push(item);
      }
      cRoot.children.push(list);
      model.zip.file(cPath,xmlBytes(makeXmlDoc(cRoot)));
      if(ensureContentType(typesRoot,cPath,'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml'))ctChanged=true;

      let vPath, vRelId;
      if(vLink){
        vPath=resolvePart(sheet.path,vLink.attrs.Target);
        vRelId=vLink.attrs.Id;
      }else{
        vPath=freePartPath(model.zip,'xl/drawings/vmlDrawing','.vml');
        vRelId=nextRelId(relDoc.root);
        relDoc.root.children.push(element(relDoc.root,'Relationship',{Id:vRelId,Type:office+'vmlDrawing',Target:relTargetFrom(sheet.path,vPath)}));
        relsChanged=true;
      }
      model.zip.file(vPath,buildVmlBytes(entries.map(([k])=>k)));
      if(ensureDefaultType(typesRoot,'vml','application/vnd.openxmlformats-officedocument.vmlDrawing'))ctChanged=true;
      if(!kids(sheetRoot,'legacyDrawing').some(ld=>Object.values(ld.attrs).includes(vRelId))){
        const rPrefix=Object.keys(sheetRoot.attrs).find(k=>sheetRoot.attrs[k]===NS_R)?.split(':')[1]||'r';
        if(!Object.values(sheetRoot.attrs).includes(NS_R))sheetRoot.attrs['xmlns:'+rPrefix]=NS_R;
        const ld=element(sheetRoot,'legacyDrawing',{[rPrefix+':id']:vRelId});
        const extIdx=sheetRoot.children.findIndex(n=>local(n)==='extLst');
        if(extIdx>=0)sheetRoot.children.splice(extIdx,0,ld);else sheetRoot.children.push(ld);
        sheetXmlChanged=true;
      }
    }
  }

  if(sheet.commentsDirty){
    const list=sheet.comments||[];
    const tcLink=links().find(l=>l.attrs.Type===threaded&&l.attrs.TargetMode!=='External');
    if(!list.length){
      if(tcLink){
        const tcPath=resolvePart(sheet.path,tcLink.attrs.Target);
        model.zip.remove(tcPath);
        remove(relDoc.root,tcLink);relsChanged=true;
        for(const ct of kids(typesRoot,'Override'))if(ct.attrs.PartName==='/'+tcPath){remove(typesRoot,ct);ctChanged=true;}
      }
    }else{
      let tcPath;
      if(tcLink)tcPath=resolvePart(sheet.path,tcLink.attrs.Target);
      else{
        tcPath=freePartPath(model.zip,'xl/threadedComments/threadedComment','.xml');
        const id=nextRelId(relDoc.root);
        relDoc.root.children.push(element(relDoc.root,'Relationship',{Id:id,Type:threaded,Target:relTargetFrom(sheet.path,tcPath)}));
        relsChanged=true;
      }
      const authorIds=new Map();
      const getPersonId=name=>{
        const clean=String(name||'Người dùng').trim()||'Người dùng';
        if(!authorIds.has(clean))authorIds.set(clean,'{00000000-0000-0000-0000-'+String(authorIds.size+1).padStart(12,'0')+'}');
        return authorIds.get(clean);
      };
      const tcRoot={name:'ThreadedComments',attrs:{xmlns:NS_TC},children:[]};
      for(const c of list){
        const rootAttrs={ref:c.cell,dT:c.time||new Date().toISOString(),personId:getPersonId(c.author),id:c.id};
        if(c.resolved)rootAttrs.done='1';
        const node=element(tcRoot,'threadedComment',rootAttrs);
        node.children.push(element(node,'text',{},[c.text||'']));
        tcRoot.children.push(node);
        for(const rep of c.replies||[]){
          const repNode=element(tcRoot,'threadedComment',{ref:c.cell,dT:rep.time||new Date().toISOString(),personId:getPersonId(rep.author),id:rep.id,parentId:c.id});
          repNode.children.push(element(repNode,'text',{},[rep.text||'']));
          tcRoot.children.push(repNode);
        }
      }
      model.zip.file(tcPath,xmlBytes(makeXmlDoc(tcRoot)));
      if(ensureContentType(typesRoot,tcPath,'application/vnd.ms-excel.threadedcomments+xml'))ctChanged=true;

      const pLink=kids(wbRelDoc.root,'Relationship').find(l=>l.attrs.Type===personRelType&&l.attrs.TargetMode!=='External');
      const pPath=pLink?resolvePart(model.bookPath,pLink.attrs.Target):'xl/persons/person.xml';
      if(!pLink){
        wbRelDoc.root.children.push(element(wbRelDoc.root,'Relationship',{Id:nextRelId(wbRelDoc.root),Type:personRelType,Target:relTargetFrom(model.bookPath,pPath)}));
        wbRelsChanged=true;
      }
      const pRoot={name:'personList',attrs:{xmlns:NS_TC},children:[]};
      for(const [displayName,id] of authorIds){
        pRoot.children.push(element(pRoot,'person',{displayName,id,userId:displayName,providerId:'None'}));
      }
      model.zip.file(pPath,xmlBytes(makeXmlDoc(pRoot)));
      if(ensureContentType(typesRoot,pPath,'application/vnd.ms-excel.person+xml'))ctChanged=true;
    }
  }

  if(relsChanged){
    if(kids(relDoc.root,'Relationship').length)model.zip.file(rPath,xmlBytes(relDoc));
    else model.zip.remove(rPath);
  }
  return {wbRelsChanged,ctChanged,sheetXmlChanged};
}
