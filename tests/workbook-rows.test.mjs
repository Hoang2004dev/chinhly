import test from 'node:test';
import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import JSZip from 'jszip';
import {WorkbookModel} from '../src/lib/workbook-model.js';
import {rowFormula} from '../src/lib/workbook-rows.js';
import {parseXml,one,kids,local,text} from '../src/lib/workbook-xml.js';

const sample=await readFile(new URL('../MAU_THU/MUC_LUC_NHIEU_SHEET.xlsx',import.meta.url));
const sheet1='xl/worksheets/sheet1.xml', sheet2='xl/worksheets/sheet2.xml', workbook='xl/workbook.xml';
async function modified(parts){
  const zip=await JSZip.loadAsync(sample);
  for(const [path,change] of parts)zip.file(path,change(await zip.file(path).async('string')));
  return zip.generateAsync({type:'uint8array'});
}
async function open(bytes=sample){
  const m=new WorkbookModel(), info=await m.open(bytes);
  return [m,...info.sheets.map(s=>s.id)];
}
test('insert above copies blank template styles, remaps unsaved edits/sizes and roundtrips',async()=>{
  const [m,id]=await open(), before=await m.sheet(id);
  await m.edit(id,[{r:5,c:4,value:'Số 0007',format:{bold:true}}]);
  await m.layout(id,{rows:{5:70},cols:{3:123}});
  await m.rows(id,{action:'insert',start:5,count:2,templateRow:5});
  const a=await m.sheet(id);
  assert.equal(a.maxRow,before.maxRow+2);assert.equal(a.cells.D7.text,'Số 0007');
  for(const n of [5,6,7]){
    assert.equal(a.cells['D'+n].style.bold,true);assert.equal(a.heights[n],70);
    assert.equal(a.cells['A'+n].style.font,before.cells.A5.style.font);
    if(n!==7)assert.equal(a.cells['D'+n].text,'');
  }
  assert.deepEqual(a.merges,before.merges);assert.equal(a.widths[3],123);
  m.undo();assert.equal((await m.sheet(id)).cells.D5.text,'Số 0007');
  m.redo();assert.equal((await m.sheet(id)).cells.D7.text,'Số 0007');
  const bytes=await m.exportBytes(), [re,id2]=await open(bytes), b=await re.sheet(id2);
  assert.deepEqual(b.cells.D7,a.cells.D7);assert.deepEqual(b.heights,a.heights);
  assert.equal(b.cells.D5.text,'');assert.deepEqual(b.cells.D5.style,a.cells.D5.style);
  const original=await JSZip.loadAsync(sample), result=await JSZip.loadAsync(bytes);
  assert.deepEqual(await result.file(sheet2).async('uint8array'),await original.file(sheet2).async('uint8array'));
});
test('insert below last row, delete adjacent rows, undo all and redo',async()=>{
  const [m,id]=await open(),before=await m.sheet(id);
  await m.rows(id,{action:'insert',start:85,templateRow:84});
  assert.equal((await m.sheet(id)).maxRow,85);
  await m.edit(id,[{r:85,c:4,value:'Mới'}]);
  await m.rows(id,{action:'delete',start:81,count:4});
  assert.equal((await m.sheet(id)).cells.D81.text,'Mới');
  const [re,k]=await open(await m.exportBytes());assert.equal((await re.sheet(k)).cells.D81.text,'Mới');
  m.undo();m.undo();m.undo();assert.deepEqual(await m.sheet(id),before);assert.equal(m.status().dirty,false);
  m.redo();m.redo();m.redo();assert.equal((await m.sheet(id)).cells.D81.text,'Mới');
});
test('affects A1 references, worksheet filters, print areas and cross-sheet references atomically',async()=>{
  const bytes=await modified([
    [workbook,s=>s.replace('</x:sheets>',"</x:sheets><x:definedNames><x:definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">'33-147'!$A$1:$G$84</x:definedName></x:definedNames>")],
    [sheet2,s=>s.replace('>1+2</x:f>',">&apos;33-147&apos;!$D$6+B2</x:f>")],
    [sheet1,s=>s.replace('<x:mergeCells','<x:autoFilter ref="A4:G84"/><x:mergeCells')]
  ]);
  const [m,id,other]=await open(bytes);
  await m.edit(id,[{r:5,c:5,value:'=SUM(C5:C10)+"C9"'}]);
  await m.rows(id,{action:'delete',start:6,count:2});
  assert.equal((await m.sheet(id)).cells.E5.raw,'=SUM(C5:C8)+"C9"');
  assert.equal((await m.sheet(other)).cells.B3.raw,'=#REF!+B2');
  const out=await JSZip.loadAsync(await m.exportBytes(),{checkCRC32:true});
  assert.match(await out.file(workbook).async('string'),/\$G\$82/);
  assert.equal(one(parseXml(await out.file(sheet1).async('string')).root,'autoFilter').attrs.ref,'A4:G82');
  assert.equal((await open(await m.exportBytes()))[0].info().sheets.length,2);
  m.undo();assert.equal((await m.sheet(other)).cells.B3.raw,"='33-147'!$D$6+B2");
});
test('insert and delete adjust vertical merges; protected/complex layouts blocked before changes',async()=>{
  const input=await modified([[sheet1,s=>s.replace('ref="A1:G1"','ref="A1:G2"').replace(/<x:mergeCell ref="A2:G2"\s*\/>/,'')]]);
  const [m,id]=await open(input);
  await m.rows(id,{action:'insert',start:2,templateRow:2,count:2});
  assert.deepEqual((await m.sheet(id)).merges[0],{r1:1,c1:1,r2:4,c2:7});
  await m.rows(id,{action:'delete',start:2,count:2});
  assert.deepEqual((await m.sheet(id)).merges[0],{r1:1,c1:1,r2:2,c2:7});
  for(const extra of ['<x:sheetProtection sheet="1"/>','<x:dataValidations count="1"><x:dataValidation type="list" sqref="G5:G84"><x:formula1>INDIRECT(&quot;other&quot;)</x:formula1></x:dataValidation></x:dataValidations>']){
    const [locked,k]=await open(await modified([[sheet1,s=>s.replace('<x:mergeCells',extra+'<x:mergeCells')]]));
    await assert.rejects(locked.rows(k,{action:'delete',start:5}));
    assert.equal(locked.status().dirty,false);
  }
});
test('absolute, relative, quoted names and row-range reference semantics',()=>{
  const op={start:5,count:2,action:'insert'};
  const f=x=>rowFormula(x,'3-2','3-2',op);
  assert.equal(f('SUM(A4:A5)+$B$5+"D6"'),'SUM(A4:A7)+$B$7+"D6"');
  assert.equal(f("Other!A5+'3-2'!$1:$6"),"Other!A5+'3-2'!$1:$8");
  assert.equal(f('LOG10(B5)+VALUE("C5")'),'LOG10(B7)+VALUE("C5")');
  assert.equal(f("x.A6+_C5+@A5+B:B"),"x.A6+_C5+@A7+B:B");
  assert.equal(rowFormula("'S''1'!A5",'Other',"S'1",op),"'S''1'!A7");
  assert.equal(rowFormula('=A6+C4:C6','S','S',{action:'delete',start:5,count:2}),'=#REF!+C4:C4');
});
test('literal dropdown stays attached to its cells and copied template, or disappears if entirely deleted',async()=>{
  const validation='<x:dataValidations count="2"><x:dataValidation type="list" allowBlank="1" sqref="G5:G7 G10"><x:formula1>&quot;khuyết,đã làm,thiếu scan&quot;</x:formula1></x:dataValidation><x:dataValidation type="list" sqref="E5"><x:formula1>&quot;A,B&quot;</x:formula1></x:dataValidation></x:dataValidations>';
  const [m,id]=await open(await modified([[sheet1,s=>s.replace('<x:pageMargins',validation+'<x:pageMargins')]]));
  await m.rows(id,{action:'insert',start:5,count:2,templateRow:5});
  async function rules(){
    const zip=await JSZip.loadAsync(await m.exportBytes()),root=parseXml(await zip.file(sheet1).async('string')).root;
    return one(root,'dataValidations');
  }
  const a=await rules();
  assert.equal(a.attrs.count,'2');assert.equal(kids(a,'dataValidation')[0].attrs.sqref,'G5:G9 G12');
  assert.equal(text(one(kids(a,'dataValidation')[0],'formula1')),'"khuyết,đã làm,thiếu scan"');
  await m.rows(id,{action:'delete',start:5,count:3});const b=await rules();
  assert.equal(b.attrs.count,'1');assert.equal(kids(b,'dataValidation')[0].attrs.sqref,'G5:G6 G9');
  m.undo();assert.equal((await rules()).attrs.count,'2');
  await m.rows(id,{action:'delete',start:5,count:8});assert.equal(await rules(),undefined);
});

test('workbook structure lock protects tabs while an editable sheet still allows row operations',async()=>{
  for(const attr of ['',' lockStructure="0"',' lockStructure="false"',' lockStructure="1"',' lockStructure="true"']){
    const [m,id]=await open(await modified([[workbook,s=>s.replace('<x:sheets>','<x:workbookProtection'+attr+'/>'+ '<x:sheets>')],
      [sheet1,s=>s.replace('<x:mergeCells','<x:sheetProtection sheet="0"/><x:mergeCells')]]));
    const change=m.rows(id,{action:'insert',start:5,templateRow:5});
    await change;assert.equal((await m.sheet(id)).maxRow,85);
    if(/"(true|1)"/.test(attr))await assert.rejects(m.sheetAction(id,'rename','Mới'),/bảo vệ/);
  }
});

async function savedRoot(model){
  const zip=await JSZip.loadAsync(await model.exportBytes());
  return parseXml(await zip.file(sheet1).async('string')).root;
}

test('edits preserve conditional rules, reference validation, ignored errors and manual page breaks',async()=>{
  const rules='<x:conditionalFormatting sqref="D5:D8"><x:cfRule type="expression" priority="1"><x:formula>AND(D5=&quot;không rõ&quot;,$C$8&gt;1)</x:formula></x:cfRule></x:conditionalFormatting>'+
    '<x:dataValidations count="1"><x:dataValidation type="list" sqref="G5:G8"><x:formula1>$B$5:$B$8</x:formula1></x:dataValidation></x:dataValidations>'+
    '<x:rowBreaks count="2" manualBreakCount="2"><x:brk id="4" man="1"/><x:brk id="7" man="1"/></x:rowBreaks>'+
    '<x:ignoredErrors><x:ignoredError sqref="B5:B8 F5:G8" numberStoredAsText="1"/></x:ignoredErrors>';
  const input=await modified([[sheet1,s=>s.replace('<x:pageMargins',rules+'<x:pageMargins')]]);
  const [m,id]=await open(input);
  await m.rows(id,{action:'insert',start:5,templateRow:5});
  let root=await savedRoot(m), rule=one(root,'conditionalFormatting');
  assert.equal(rule.attrs.sqref,'D5:D9');
  assert.equal(text(one(one(rule,'cfRule'),'formula')),'AND(D5="không rõ",$C$9>1)');
  assert.equal(text(one(one(one(root,'dataValidations'),'dataValidation'),'formula1')),'$B$6:$B$9');
  assert.equal(one(one(root,'ignoredErrors'),'ignoredError').attrs.sqref,'B5:B9 F5:G9');
  assert.deepEqual(kids(one(root,'rowBreaks'),'brk').map(b=>b.attrs.id),['5','8']);
  await m.rows(id,{action:'delete',start:5,count:2});
  root=await savedRoot(m);rule=one(root,'conditionalFormatting');
  assert.equal(rule.attrs.sqref,'D5:D7');
  assert.equal(text(one(one(rule,'cfRule'),'formula')),'AND(D5="không rõ",$C$7>1)');
  assert.equal(text(one(one(one(root,'dataValidations'),'dataValidation'),'formula1')),'$B$5:$B$7');
  assert.equal(one(one(root,'ignoredErrors'),'ignoredError').attrs.sqref,'B5:B7 F5:G7');
  assert.equal(one(root,'rowBreaks').attrs.manualBreakCount,'1');
  assert.equal(one(one(root,'rowBreaks'),'brk').attrs.id,'6');
  m.undo();m.undo();assert.equal(m.status().dirty,false);
});

test('Excel extended dropdowns and formula formatting update their nested ranges and keep rule ids',async()=>{
  const content='<x:extLst><x:ext uri="rules" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'+
    '<x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>$C$5:$C$8</xm:f></x14:formula1><xm:sqref>G5:G8</xm:sqref></x14:dataValidation></x14:dataValidations>'+
    '<x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" id="123"><xm:f>D5=0</xm:f></x14:cfRule><xm:sqref>D5:D8</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></x:ext></x:extLst>';
  const [m,id]=await open(await modified([[sheet1,s=>s.replace('</x:worksheet>',content+'</x:worksheet>')]]));
  await m.rows(id,{action:'insert',start:5,count:2,templateRow:5});
  const ext=one(one(await savedRoot(m),'extLst'),'ext');
  const validation=one(one(ext,'dataValidations'),'dataValidation'), cf=one(one(ext,'conditionalFormattings'),'conditionalFormatting');
  assert.equal(text(one(one(validation,'formula1'),'f')),'$C$7:$C$10');assert.equal(text(one(validation,'sqref')),'G5:G10');
  assert.equal(one(cf,'cfRule').attrs.id,'123');assert.equal(text(one(one(cf,'cfRule'),'f')),'D5=0');assert.equal(text(one(cf,'sqref')),'D5:D10');
  const [blocked,k]=await open(await modified([[sheet1,s=>s.replace('</x:worksheet>','<x:extLst><x:ext uri="other"><x:unknownFeature/></x:ext></x:extLst></x:worksheet>')]]));
  await assert.rejects(blocked.rows(k,{action:'delete',start:5}),/unknownFeature/);assert.equal(blocked.status().dirty,false);
});

test('removing a shared-formula master retains formulas for every surviving row after export',async()=>{
  const input=await modified([[sheet1,s=>s.replace(/(<x:c r="A([5-7])"[^>]*>)(<x:v>)/g,(_,cell,n,v)=>cell+
    (n==='5'?'<x:f t="shared" si="0" ref="A5:A7">B5+$C$1</x:f>':'<x:f t="shared" si="0"/>')+v)]]);
  const [m,id]=await open(input);
  await m.rows(id,{action:'delete',start:5});
  const [re,s]=await open(await m.exportBytes()), sheet=await re.sheet(s);
  assert.equal(sheet.cells.A5.raw,'=B5+$C$1');assert.equal(sheet.cells.A6.raw,'=B6+$C$1');
  m.undo();assert.equal((await savedRoot(m)).name,'x:worksheet');
  const raw=await savedRoot(m), first=kids(one(raw,'sheetData'),'row').find(r=>r.attrs.r==='5');
  assert.equal(one(one(first,'c'),'f').attrs.t,'shared');
});

const sheetDrawing='xl/drawings/drawing7.xml', sheetRels='xl/worksheets/_rels/sheet1.xml.rels';
const drawingNS='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const officeRels='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const drawingType='application/vnd.openxmlformats-officedocument.drawing+xml';
const emptyDrawing='<xdr:wsDr xmlns:xdr="'+drawingNS+'"/>';
async function withDrawing({xml=emptyDrawing,relId='rId7',target='../drawings/drawing7.xml',type='drawing',mode='',strict=false,duplicate=false,linked=false}={}){
  const zip=await JSZip.loadAsync(sample);
  const worksheet=await zip.file(sheet1).async('string');
  const docRels=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':officeRels;
  zip.file(sheet1,worksheet.replace('</x:worksheet>','<x:drawing xmlns:r="'+docRels+'" r:id="rId7"/></x:worksheet>'));
  const pkgRels=entries=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+entries+'</Relationships>';
  const link='<Relationship Id="'+relId+'" Type="'+docRels+'/'+type+'" Target="'+target+'"'+(mode?' TargetMode="'+mode+'"':'')+'/>';
  zip.file(sheetRels,pkgRels(duplicate?link+link:link));
  if(linked)zip.file('xl/drawings/_rels/drawing7.xml.rels',pkgRels('<Relationship Id="img" Type="'+docRels+'/image" Target="../media/missing.png"/>'));
  const types=await zip.file('[Content_Types].xml').async('string');
  zip.file('[Content_Types].xml',types.replace('</Types>','<Override PartName="/'+sheetDrawing+'" ContentType="'+drawingType+'"/></Types>'));
  if(xml!==null)zip.file(sheetDrawing,xml);
  return zip.generateAsync({type:'uint8array'});
}

test('empty worksheet drawing stays linked and byte-identical through row insertion, deletion and save',async()=>{
  for(const options of [{}, {xml:'<wsDr xmlns="'+drawingNS+'">\n  <!-- empty layer -->\n</wsDr>'},
    {strict:true,xml:'<wsDr xmlns="http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing"/>'}]){
    const source=await withDrawing(options), original=await JSZip.loadAsync(source);
    const [m,id]=await open(source), before=await m.sheet(id);
    await m.rows(id,{action:'insert',start:6,count:2,templateRow:6});
    await m.rows(id,{action:'delete',start:6,count:1});
    const bytes=await m.exportBytes(), result=await JSZip.loadAsync(bytes,{checkCRC32:true});
    for(const name of [sheetDrawing,sheetRels,'[Content_Types].xml',sheet2]){
      assert.deepEqual(await result.file(name).async('uint8array'),await original.file(name).async('uint8array'),name);
    }
    assert.equal(one(parseXml(await result.file(sheet1).async('string')).root,'drawing').attrs['r:id'],'rId7');
    const [saved,sid]=await open(bytes), after=await saved.sheet(sid);
    assert.equal(after.maxRow,before.maxRow+1);
    assert.equal(after.cells.D6?.text||'','');assert.deepEqual(after.cells.D7,before.cells.D6);
  }
});

test('real, unknown, missing and external drawings cannot be mistaken for an empty drawing',async()=>{
  const body=inner=>'<xdr:wsDr xmlns:xdr="'+drawingNS+'">'+inner+'</xdr:wsDr>';
  const cases=[
    ['anchored shape',{xml:body('<xdr:absoluteAnchor><xdr:pos x="1" y="1"/><xdr:ext cx="20" cy="20"/><xdr:sp/><xdr:clientData/></xdr:absoluteAnchor>')}],
    ['unrecognized element',{xml:body('<future:container xmlns:future="urn:future"/>')}],
    ['different root namespace',{xml:'<wsDr xmlns="urn:vendor"/>'}],
    ['missing drawing XML',{xml:null}],
    ['missing relationship',{relId:'rId8'}],
    ['duplicate relationship id',{duplicate:true}],
    ['unverified drawing dependency',{linked:true}],
    ['relationship is not a drawing',{type:'image'}],
    ['external target',{mode:'External',target:'https://example.invalid/empty.xml'}],
  ];
  for(const [label,options] of cases){
    const [m,id]=await open(await withDrawing(options)), before=await m.sheet(id);
    await assert.rejects(m.rows(id,{action:'delete',start:6}),undefined,label);
    assert.equal(m.status().dirty,false,label);assert.deepEqual((await m.sheet(id)).cells.D6,before.cells.D6,label);
  }
});

test('an XML declaration followed by a carriage return survives repeated edits and export',async()=>{
  const input=await modified([[sheet1,s=>s.replace('?>','?>\r')]]);
  const [model,id]=await open(input);
  await model.rows(id,{action:'insert',start:6,count:2,templateRow:6});
  await model.rows(id,{action:'delete',start:6});
  const [again,sid]=await open(await model.exportBytes());
  assert.equal((await again.sheet(sid)).maxRow,85);
});

test('trailing empty row records stay outside the displayed data extent after a row edit',async()=>{
  const input=await modified([[sheet1,s=>s.replace('</x:sheetData>','<x:row r="1000"/></x:sheetData>')]]);
  const [model,id]=await open(input);
  assert.equal((await model.sheet(id)).maxRow,84);
  await model.rows(id,{action:'insert',start:6,templateRow:6});
  assert.equal((await model.sheet(id)).maxRow,85);
  const bytes=await model.exportBytes(),zip=await JSZip.loadAsync(bytes);
  const root=parseXml(await zip.file(sheet1).async('string')).root;
  assert.ok(kids(one(root,'sheetData'),'row').some(r=>r.attrs.r==='1001'));
  const [again,sid]=await open(bytes);
  assert.equal((await again.sheet(sid)).maxRow,85);
});

test('move rows reorders cells, heights, intact horizontal merges, and roundtrips with undo/redo',async()=>{
  const [m,id]=await open(), before=await m.sheet(id);
  const r5=before.cells.D5.text, r6=before.cells.D6.text, r7=before.cells.D7.text;
  await m.layout(id,{rows:{5:66}});
  // Move row 5 to after row 7 (dest = 8)
  await m.rows(id,{action:'move',start:5,count:1,dest:8});
  const after=await m.sheet(id);
  assert.equal(after.cells.D5.text,r6);
  assert.equal(after.cells.D6.text,r7);
  assert.equal(after.cells.D7.text,r5);
  assert.equal(after.heights[7],66);
  assert.deepEqual(after.merges,before.merges);

  const [re,sid]=await open(await m.exportBytes());
  const reopened=await re.sheet(sid);
  assert.equal(reopened.cells.D7.text,r5);
  assert.equal(reopened.heights[7],66);

  m.undo();
  assert.equal((await m.sheet(id)).cells.D5.text,r5);
  m.redo();
  assert.equal((await m.sheet(id)).cells.D7.text,r5);
});
