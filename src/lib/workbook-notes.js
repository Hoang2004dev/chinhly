import {drawingTarget} from './workbook-drawings.js';
import {kids,local,one,parseXml,pos,ref,relFile,remove,resolvePart,text,xmlBytes} from './workbook-xml.js';

const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const strict='http://purl.oclc.org/ooxml/officeDocument/relationships/';
const threaded='http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const taskType='http://schemas.microsoft.com/office/2019/04/relationships/documenttask';
const noteTypes=new Set([office+'comments',strict+'comments',threaded,taskType]);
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
export async function partsArePrivate(model,sheet,paths){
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
  // Parts added in this session exist only in this sheet's overlay.
  for(const path of paths.filter(p=>model.zip.file(p)||!sheet.noteParts?.has(p)))if(model.noteOwners.get(path)!==sheet.source||model.zip.file(relFile(path)))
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
