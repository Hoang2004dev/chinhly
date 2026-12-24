// Thêm/xóa một ghi chú ô (note) trong tệp Excel cục bộ cho “comment nhanh khi đánh dấu”.
import { isQuickText } from './quick-comment.js';
import { drawingRelationships, drawingTarget } from './workbook-drawings.js';
import { partsArePrivate } from './workbook-notes.js';
import { allocate, nextVmlBlock, relative } from './workbook-clone.js';
import { element, ensure, insert, kids, local, one, parseXml, ref, relFile, remove, resolvePart, rich, text, xmlBytes } from './workbook-xml.js';

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const packageRels = 'http://schemas.openxmlformats.org/package/2006/relationships';
const COMMENTS_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const VML_TYPE = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
const AFTER_LEGACY = ['legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];
const VML_NS = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"';
const AUTHOR = 'Đối chiếu';

const emptyVml = block => `<xml ${VML_NS}><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${block}"/></o:shapelayout>` +
  '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype></xml>';

function noteShape(id, r, c) {
  const left = Math.min(c, 16380), top = Math.max(0, r - 2);
  return parseXml(`<v:shape ${VML_NS} id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;width:108pt;height:60pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
    '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>' +
    '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
    `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${left}, 15, ${top}, 10, ${left + 2}, 15, ${top + 4}, 4</x:Anchor>` +
    `<x:AutoFill>False</x:AutoFill><x:Row>${r - 1}</x:Row><x:Column>${c - 1}</x:Column></x:ClientData></v:shape>`).root;
}
const shapeAt = (shape, r, c) => {
  const client = one(shape, 'ClientData');
  return client?.attrs.ObjectType === 'Note' && Number(text(one(client, 'Row'))) === r - 1 && Number(text(one(client, 'Column'))) === c - 1;
};

/**
 * change: { add: 'chữ' } hoặc { remove: ['các nội dung nhanh đã dùng'] }.
 * Trả null nếu không cần làm gì; ngược lại trả { apply, revert } để ghép vào một giao dịch.
 */
export async function prepareQuickNote(model, sheet, r, c, change) {
  const address = ref(r, c), base = sheet.base, old = base.cells[address];
  // Trên máy mỗi ô chỉ có một ghi chú; ghi chú có sẵn không bị ghi đè hay xóa nhầm.
  if (change.add ? old?.note : !old?.note || !isQuickText(old.note, change.remove)) return null;

  const parts = new Map(sheet.noteParts), types = new Map(sheet.cloneTypes), existing = [];
  const read = async path => parts.has(path) ? parseXml(parts.get(path)) : model.xml(path);
  const relPath = relFile(sheet.path), links = await drawingRelationships(model, sheet);
  const relDoc = links.length ? await read(relPath) : parseXml(`<Relationships xmlns="${packageRels}"/>`);
  let sheetDoc = parseXml(sheet.rowXml || await model.xmlText(sheet.source)), sheetChanged = false, relsChanged = false;

  const reserved = new Set(Object.keys(model.zip.files).map(p => p.toLowerCase()));
  for (const s of model.sheets) for (const p of s.noteParts?.keys() || []) reserved.add(p.toLowerCase());
  const link = (kind, seed, mime) => {
    const path = allocate(seed, reserved), ids = new Set(kids(relDoc.root, 'Relationship').map(n => n.attrs.Id));
    let n = 1; while (ids.has('rDoiChieuNote' + n)) n++;
    const id = 'rDoiChieuNote' + n;
    relDoc.root.children.push(element(relDoc.root, 'Relationship', { Id: id, Type: office + '/' + kind, Target: relative(sheet.path, path) }));
    types.set(path, mime); relsChanged = true;
    return { path, id };
  };
  const unlink = path => {
    for (const n of kids(relDoc.root, 'Relationship'))
      if (n.attrs.TargetMode !== 'External' && resolvePart(sheet.path, n.attrs.Target) === path) remove(relDoc.root, n);
    parts.set(path, null); relsChanged = true;
  };

  const noteLink = links.find(n => n.attrs.TargetMode !== 'External' && n.attrs.Type.endsWith('/comments'));
  const legacy = one(sheetDoc.root, 'legacyDrawing');
  let notePath = noteLink && resolvePart(sheet.path, noteLink.attrs.Target);
  let vmlPath = legacy && drawingTarget(sheet, sheetDoc.root, legacy, links, 'vmlDrawing');
  if (notePath) existing.push(notePath);
  if (vmlPath) existing.push(vmlPath);
  if (existing.length) await partsArePrivate(model, sheet, existing);
  let noteDoc = notePath && await read(notePath), vmlDoc = vmlPath && await read(vmlPath);

  if (change.add) {
    if (!noteDoc) {
      notePath = link('comments', 'xl/comments1.xml', COMMENTS_TYPE).path;
      noteDoc = parseXml(`<comments xmlns="${spreadsheet}"><authors/><commentList/></comments>`);
    }
    const root = noteDoc.root, authors = ensure(root, 'authors', ['commentList', 'extLst']), list = ensure(root, 'commentList', ['extLst']);
    let author = kids(authors, 'author').findIndex(n => text(n) === AUTHOR);
    if (author < 0) { author = kids(authors, 'author').length; authors.children.push(element(authors, 'author', {}, [AUTHOR])); }
    const item = element(list, 'comment', { ref: address, authorId: String(author) }), body = element(item, 'text'), run = element(body, 'r');
    run.children.push(element(run, 't', { 'xml:space': 'preserve' }, [change.add]));
    body.children.push(run); item.children.push(body); list.children.push(item);

    if (!vmlDoc) {
      const made = link('vmlDrawing', 'xl/drawings/vmlDrawing1.vml', VML_TYPE), first = await nextVmlBlock(model);
      vmlPath = made.path;
      vmlDoc = parseXml(emptyVml(Math.floor(first / 1024)));
      vmlDoc.root.children.push(noteShape(first, r, c));
      model.nextVmlId = first + 1;
      insert(sheetDoc.root, element(sheetDoc.root, 'legacyDrawing', { 'xmlns:r': office, 'r:id': made.id }), AFTER_LEGACY);
      sheetChanged = true;
    } else {
      const used = kids(vmlDoc.root, 'shape').map(n => Number(/^_x0000_s(\d+)$/.exec(n.attrs.id || '')?.[1] || 0));
      const last = Math.max(0, ...used);
      vmlDoc.root.children.push(noteShape(last ? last + 1 : await nextVmlBlock(model), r, c));
    }
  } else {
    const list = one(noteDoc?.root, 'commentList'), mine = kids(list, 'comment').filter(n => n.attrs.ref === address);
    // Bình luận nhiều người (threaded) hoặc dữ liệu lạ: để nguyên.
    if (mine.length !== 1 || !isQuickText(rich(one(mine[0], 'text')), change.remove)) return null;
    remove(list, mine[0]);
    if (vmlDoc) for (const n of kids(vmlDoc.root, 'shape')) if (shapeAt(n, r, c)) remove(vmlDoc.root, n);
  }

  if (!kids(one(noteDoc.root, 'commentList'), 'comment').length) unlink(notePath);
  else parts.set(notePath, xmlBytes(noteDoc));
  if (vmlDoc) {
    const empty = !vmlDoc.root.children.some(n => n?.name && !['shapelayout', 'shapetype'].includes(local(n)));
    if (empty) { unlink(vmlPath); remove(sheetDoc.root, one(sheetDoc.root, 'legacyDrawing')); sheetChanged = true; }
    else parts.set(vmlPath, xmlBytes(vmlDoc));
  }
  if (relsChanged) parts.set(relPath, kids(relDoc.root, 'Relationship').length ? xmlBytes(relDoc) : null);

  const before = { rowXml: sheet.rowXml, noteParts: sheet.noteParts, cloneTypes: sheet.cloneTypes };
  const after = { rowXml: sheetChanged ? xmlBytes(sheetDoc) : sheet.rowXml, noteParts: parts, cloneTypes: types };
  const next = { ...(old || { text: '', raw: '', formula: false, styleIndex: base.rowStyles[r] ?? base.columnStyles[c] ?? 0 }) };
  if (change.add) next.note = change.add; else delete next.note;
  return {
    apply() { Object.assign(sheet, after); base.cells[address] = next; },
    revert() { Object.assign(sheet, before); if (old) base.cells[address] = old; else delete base.cells[address]; },
  };
}
