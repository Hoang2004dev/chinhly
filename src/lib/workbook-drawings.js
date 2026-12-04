import {kids,local,parseXml,relFile,resolvePart} from './workbook-xml.js';

const officeRels=['http://schemas.openxmlformats.org/officeDocument/2006/relationships','http://purl.oclc.org/ooxml/officeDocument/relationships'];
const spreadsheetDrawing=['http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing','http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing'];
const packageRels='http://schemas.openxmlformats.org/package/2006/relationships';

function namespace(name,node,parent){
  const key=name.includes(':')?'xmlns:'+name.split(':')[0]:'xmlns';
  return node.attrs[key]??parent?.attrs[key];
}
function relationships(root){
  const links=root.children.filter(c=>c?.name);
  if(local(root)!=='Relationships'||namespace(root.name,root)!==packageRels||
      links.some(n=>local(n)!=='Relationship'||namespace(n.name,n,root)!==packageRels))
    throw Error('Không đọc được danh sách liên kết của sheet Excel.');
  return links;
}
export async function drawingRelationships(model,sheet){
  const path=relFile(sheet.path);
  if(sheet.noteParts?.has(path)){
    const xml=sheet.noteParts.get(path);
    return xml==null?[]:relationships(parseXml(xml).root);
  }
  return model.zip.file(path)?relationships((await model.xml(path)).root):[];
}
export function drawingTarget(sheet,root,node,rels,type){
  const ids=Object.keys(node.attrs).filter(a=>a.endsWith(':id')&&officeRels.includes(namespace(a,node,root)));
  const links=ids.length===1?rels.filter(r=>r.attrs.Id===node.attrs[ids[0]]):[];
  if(links.length!==1||!officeRels.some(ns=>links[0].attrs.Type===ns+'/'+type)||
      (links[0].attrs.TargetMode??'Internal')!=='Internal')
    throw Error('Chưa thể chèn/xóa hàng. Liên kết đến phần đồ họa của sheet không hợp lệ.');
  return resolvePart(sheet.path,links[0].attrs.Target);
}
export async function checkDrawingParts(model,sheet,root,rels){
  for(const node of kids(root,'drawing')){
    const path=drawingTarget(sheet,root,node,rels,'drawing');
    const drawing=(sheet.noteParts?.has(path)?parseXml(sheet.noteParts.get(path)):await model.xml(path)).root;
    const children=drawing.children.filter(c=>typeof c==='string'?c.trim():!c.literal?.startsWith('<!--'));
    const relationsPath=relFile(path);
    if(local(drawing)!=='wsDr'||!spreadsheetDrawing.includes(namespace(drawing.name,drawing))||
        children.length||(model.zip.file(relationsPath)&&relationships((await model.xml(relationsPath)).root).length))
      throw Error('Chưa thể chèn/xóa hàng. Sheet có phần đồ họa (drawing) chứa đối tượng hoặc liên kết cần cập nhật trong Excel.');
  }
}
