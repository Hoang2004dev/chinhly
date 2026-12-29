import {checkDrawingParts,drawingRelationships} from './workbook-drawings.js';
import {element,kids,local,one,parseXml,relFile,resolvePart,text,xmlBytes,writeMerges} from './workbook-xml.js';

const office=['http://schemas.openxmlformats.org/officeDocument/2006/relationships/','http://purl.oclc.org/ooxml/officeDocument/relationships/'];
const threads='http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const tasks='http://schemas.microsoft.com/office/2019/04/relationships/documenttask';
const guid=()=>'{'+crypto.randomUUID().toUpperCase()+'}';
const unsupported=()=>{throw Error('Sheet có đối tượng hoặc liên kết chưa hỗ trợ nhân bản an toàn.');};

async function readPart(model,sheet,path){
  if(!sheet.noteParts?.has(path))return model.xmlText(path);
  const xml=sheet.noteParts.get(path);
  if(typeof xml!=='string')unsupported();
  return xml;
}
export function allocate(path,reserved){
  const match=/^(.*?)(\d*)(\.[^/.]+)$/.exec(path);
  if(!match)unsupported();
  let n=0, candidate;
  do {candidate=match[1]+String(++n)+match[3];}while(reserved.has(candidate.toLowerCase()));
  reserved.add(candidate.toLowerCase());return candidate;
}
export function relative(base,to){
  const parts=base.split('/').slice(0,-1),target=to.split('/');
  while(parts.length && target.length && parts[0]===target[0]){parts.shift();target.shift();}
  return '../'.repeat(parts.length)+target.join('/');
}
function newUid(node,remap){
  for(const key of Object.keys(node?.attrs||{}))
    if(key.endsWith(':uid'))node.attrs[key]=remap(node.attrs[key]);
}
function cloneNoteRecords(doc,kind,remap){
  const root=doc.root;
  if(kind==='task'){
    if(local(root)!=='Tasks'||root.children.some(c=>c?.name))unsupported();
  }else if(kind==='thread'){
    if(local(root)!=='ThreadedComments')unsupported();
    for(const item of root.children.filter(c=>c?.name)){
      if(local(item)!=='threadedComment'||!item.attrs.id)unsupported();
      item.attrs.id=remap(item.attrs.id);
      if(item.attrs.parentId)item.attrs.parentId=remap(item.attrs.parentId);
    }
  }else if(kind==='comments'){
    if(local(root)!=='comments')unsupported();
    for(const c of kids(one(root,'commentList'),'comment'))newUid(c,remap);
    for(const a of kids(one(root,'authors'),'author')){
      const v=text(a);if(/^tc=\{[\da-f-]+\}$/i.test(v))a.children=['tc='+remap(v.slice(3))];
    }
  }
}
// First free shape ID at the start of an unused 1024 block.
export async function nextVmlBlock(model){
  // Excel allocates VML shape IDs in blocks of 1024, one or more per sheet.
  if(model.nextVmlId===undefined){
    let max=1024;
    for(const path of Object.keys(model.zip.files).filter(k=>k.toLowerCase().endsWith('.vml'))){
      const xml=await model.xmlText(path);
      for(const m of xml.matchAll(/_x0000_s(\d+)/g))max=Math.max(max,Number(m[1]));
    }
    model.nextVmlId=max+1;
  }
  return (Math.ceil(model.nextVmlId/1024)*1024)+1;
}
async function cloneNoteShapes(model,doc){
  let id=await nextVmlBlock(model);
  const blocks=new Set(), numbers=new Map(), root=doc.root;
  if(local(root)!=='xml')unsupported();
  for(const n of root.children.filter(c=>c?.name)){
    if(['shapelayout','shapetype'].includes(local(n)))continue;
    if(local(n)!=='shape'||one(n,'ClientData')?.attrs.ObjectType!=='Note'||!n.attrs.id)unsupported();
    if(/^_x0000_s\d+$/.test(n.attrs.id))numbers.set(n.attrs.id.slice(8),String(id));
    n.attrs.id='_x0000_s'+id;
    blocks.add(Math.floor(id/1024));id++;
  }
  model.nextVmlId=id;
  const map=one(one(root,'shapelayout'),'idmap');
  if(map&&blocks.size)map.attrs.data=[...blocks].join(',');
  return numbers;
}

export async function prepareClone(model,sheet,metadata){
  const xml=parseXml(sheet.rowXml??await model.xmlText(sheet.source));
  const rels=await drawingRelationships(model,sheet);
  await checkDrawingParts(model,sheet,xml.root,rels);
  const guids=new Map(), remap=id=>{
    const key=id.toLowerCase();
    if(!guids.has(key))guids.set(key,guid());
    return guids.get(key);
  };
  newUid(xml.root,remap);newUid(metadata.node,remap);
  const pr=one(xml.root,'sheetPr');if(pr)delete pr.attrs.codeName;
  for(const v of kids(one(xml.root,'sheetViews'),'sheetView'))delete v.attrs.tabSelected;
  const noteParts=new Map(), cloneTypes=new Map();
  if(rels.length){
    const rr=parseXml(await readPart(model,sheet,relFile(sheet.path)));
    const ct=(await model.xml('[Content_Types].xml')).root;
    const overrides=new Map(kids(ct,'Override').map(n=>[n.attrs.PartName.slice(1),n.attrs.ContentType]));
    const reserved=new Set(Object.keys(model.zip.files).map(p=>p.toLowerCase()));
    for(const s of model.sheets)for(const p of s.noteParts?.keys()||[])reserved.add(p.toLowerCase());
    let legacyComments, shapeIds;
    for(const rel of kids(rr.root,'Relationship')){
      const {Type,Target,TargetMode}=rel.attrs;
      const kind=Type===threads?'thread':Type===tasks?'task':office.some(p=>Type.startsWith(p))?Type.split('/').pop():'';
      if(kind==='hyperlink'&&TargetMode==='External')continue;
      if(!['drawing','comments','thread','vmlDrawing','task'].includes(kind)||TargetMode&&TargetMode!=='Internal')unsupported();
      const src=resolvePart(sheet.path,Target);
      if(model.zip.file(relFile(src))||sheet.noteParts?.get(relFile(src)))unsupported();
      const dest=allocate(src,reserved), raw=await readPart(model,sheet,src);
      rel.attrs.Target=relative(metadata.path,dest);
      const mime=sheet.cloneTypes?.get(src)??overrides.get(src);
      if(mime)cloneTypes.set(dest,mime);
      if(kind==='drawing'){noteParts.set(dest,raw);continue;}
      const doc=parseXml(raw);
      if(kind==='vmlDrawing')shapeIds=await cloneNoteShapes(model,doc);
      else cloneNoteRecords(doc,kind,remap);
      if(kind==='comments')legacyComments={dest,doc};
      noteParts.set(dest,xmlBytes(doc));
    }
    if(legacyComments&&shapeIds){
      for(const c of kids(one(legacyComments.doc.root,'commentList'),'comment')){
        if(c.attrs.shapeId && c.attrs.shapeId!=='0'){
          if(!shapeIds.has(c.attrs.shapeId))unsupported();
          c.attrs.shapeId=shapeIds.get(c.attrs.shapeId);
        }
      }
      noteParts.set(legacyComments.dest,xmlBytes(legacyComments.doc));
    }
    noteParts.set(relFile(metadata.path),xmlBytes(rr));
  }
  if(sheet.merges!==null)writeMerges(xml.root,sheet.merges);
  const base=model.readBase(xml.root);
  await model.loadNotes({path:metadata.path,noteParts},base);
  return {...sheet,...metadata,rowXml:xmlBytes(xml),noteParts,cloneTypes,
    base,edits:new Map(sheet.edits),sizes:new Map(sheet.sizes),merges:null};
}
export function writeCloneTypes(root,sheet){
  let changed=false;
  for(const [path,ContentType] of sheet.cloneTypes||[]){
    const PartName='/'+path;
    if(sheet.noteParts.get(path)==null||kids(root,'Override').some(n=>n.attrs.PartName===PartName))continue;
    root.children.push(element(root,'Override',{PartName,ContentType}));changed=true;
  }
  return changed;
}
