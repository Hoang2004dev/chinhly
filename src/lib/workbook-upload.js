// Chuyển một sheet Excel thành dữ liệu tạo tab Google Sheets (xem excel_upload.rs).
import {pos} from './workbook-xml.js';
import {nameKey} from './excel-upload.js';

const DEFAULT_COL=64, DEFAULT_ROW=20;
const ALIGN={left:'left',center:'center',centerContinuous:'center',right:'right'};
const VALIGN={top:'top',center:'center',bottom:'bottom'};
const HEX=/^#[\da-f]{6}$/i;
const BUILTIN={1:'0',2:'0.00',3:'#,##0',4:'#,##0.00',9:'0%',10:'0.00%',14:'dd/mm/yyyy',15:'dd-mmm-yy',16:'dd-mmm',17:'mmm-yy',
  18:'h:mm',19:'h:mm:ss',20:'h:mm',21:'h:mm:ss',22:'dd/mm/yyyy h:mm',49:'@'};

/** Mã định dạng số của Excel → kiểu số Google. null: số thường; other: Google không nhận nguyên mẫu. */
export function googleNumber(code) {
  const first=String(code||'').split(';')[0].trim();
  if(!first||/^general$/i.test(first))return null;
  if(first==='@')return {kind:'TEXT',pattern:'@'};
  if(/^[0#,]+(?:\.[0#]+)?$/.test(first))return {kind:'NUMBER',pattern:first};
  if(/^[0#]+(?:\.[0#]+)?%$/.test(first))return {kind:'PERCENT',pattern:first};
  // Bỏ mã ngôn ngữ [$-409], dấu thoát và ngoặc kép quanh dấu phân cách.
  const plain=first.replace(/\[\$[^\]]*\]/g,'').replace(/\\(.)/g,'$1').replace(/"([\/\-. :,]*)"/g,'$1').trim();
  const bare=plain.replace(/"[^"]*"|\[[^\]]*\]/g,'');
  if(/e[+-]/i.test(bare)||!/[dyhs]/i.test(bare))return {other:true};
  const date=/[dy]/i.test(bare),time=/h|s/i.test(bare);
  const kind=date?(time?'DATE_TIME':'DATE'):'TIME';
  const pattern=/^[dmyhs\/\-. :,]+$/i.test(plain)?plain.toLowerCase()
    :date?(time?'dd/mm/yyyy hh:mm':'dd/mm/yyyy'):'hh:mm:ss';
  return {kind,pattern};
}

function numberFormat(styles,index) {
  const id=+(styles.xfs[index]?.attrs.numFmtId??0);
  return googleNumber(styles.nums.get(id)??BUILTIN[id]);
}

function googleFormat(style) {
  const format={};
  if(style.font)format.font=style.font;
  if(style.size>=1)format.size=Math.max(1,Math.round(style.size));
  for(const key of ['bold','italic','underline','wrap'])if(style[key])format[key]=true;
  for(const key of ['color','fill'])if(HEX.test(style[key]))format[key]=style[key];
  if(ALIGN[style.align])format.align=ALIGN[style.align];
  if(VALIGN[style.valign])format.valign=VALIGN[style.valign];
  return format;
}

/** Gộp các ô liền nhau cùng kiểu thành hình chữ nhật để gửi ít yêu cầu nhất. styleAt(r,c) trả undefined nếu bỏ qua. */
export function styleRects(rows,cols,styleAt) {
  const out=[];let open=new Map();
  for(let r=1;r<=rows;r++){
    const next=new Map();
    for(let c=1;c<=cols;){
      const key=styleAt(r,c);let end=c;
      while(end<cols&&styleAt(r,end+1)===key)end++;
      if(key!==undefined){
        const id=c+':'+end+':'+key;let area=open.get(id);
        if(area)area.range.r2=r;
        else {area={key,range:{r1:r,c1:c,r2:r,c2:end}};out.push(area);}
        next.set(id,area);
      }
      c=end+1;
    }
    open=next;
  }
  return out;
}

/** Các đoạn liền nhau có cùng kích thước. sizeAt(i) trả {pixels,hidden} hoặc null. */
function sizeRuns(count,sizeAt) {
  const out=[];
  for(let i=1;i<=count;i++){
    const size=sizeAt(i),last=out.at(-1);
    if(!size)continue;
    if(last&&last.end===i-1&&last.pixels===size.pixels&&last.hidden===size.hidden)last.end=i;
    else out.push({start:i,end:i,...size});
  }
  return out;
}

function cellValue(cell) {
  if(cell.bool!==undefined)return cell.bool;
  if(cell.num!==undefined)return cell.num;
  // Công thức chưa có kết quả lưu sẵn được đẩy lên nguyên văn để không mất nội dung.
  const text=cell.formula?cell.result??cell.raw:cell.raw;
  return text===''?null:text;
}

async function pickSheet(model,title) {
  const visible=model.sheets.filter(s=>s.visible&&s.worksheet),key=nameKey(title);
  const named=visible.find(s=>nameKey(s.name)===key);
  if(named)return {sheet:named,count:visible.length};
  for(const sheet of visible){
    const base=await model.load(sheet);
    if(Object.values(base.cells).some(c=>c.formula||c.raw!==''))return {sheet,count:visible.length};
  }
  if(visible.length)return {sheet:visible[0],count:visible.length};
  throw Error('File không có sheet hiển thị nào.');
}

/** Sheet trùng tên file được ưu tiên, nếu không có thì lấy sheet hiển thị đầu tiên có dữ liệu. */
export async function readUpload(model,title) {
  const {sheet,count}=await pickSheet(model,title),base=await model.load(sheet),warnings=[];
  if(base.truncatedRows||base.truncatedCols)throw Error('Sheet “'+sheet.name+'” vượt giới hạn 100.000 hàng hoặc 512 cột.');
  if(count>1)warnings.push('File có '+count+' sheet, chỉ đẩy sheet “'+sheet.name+'”.');

  const numbers=new Map(),styles=new Map();
  const numberOf=index=>{if(!numbers.has(index))numbers.set(index,numberFormat(model.styles,index));return numbers.get(index);};
  const styleOf=index=>{if(!styles.has(index))styles.set(index,model.styles.display(index));return styles.get(index);};
  // Hàng, cột chỉ còn định dạng chữ ở cuối bảng không cần đưa lên.
  let rows=1,cols=1,formulas=0,special=0,hasData=false;const unsaved=[];
  const grow=(r,c)=>{rows=Math.max(rows,r);cols=Math.max(cols,c);};
  const values=[],notes=[],styleIndex=new Map();
  for(const [address,cell] of Object.entries(base.cells)){
    const [r,c]=pos(address),style=styleOf(cell.styleIndex),number=numberOf(cell.styleIndex);
    let value=cellValue(cell);
    if(cell.formula){if(cell.result===undefined)unsaved.push(address);else formulas++;}
    if(typeof value==='number'){
      if(number?.kind==='TEXT')value=cell.formula?cell.result:cell.raw;
      else if(number?.kind?.startsWith('DATE')){
        // Mốc ngày 1904 của Excel trên Mac; trước 01/03/1900 Excel và Google lệch nhau 1 ngày.
        if(model.date1904)value+=1462;
        else if(value<61)value=cell.formula?cell.result:cell.raw;
      }else if(number?.other)special++;
    }
    styleIndex.set(r+':'+c,cell.styleIndex);
    if(value!==null){(values[r-1]??=[])[c-1]=value;grow(r,c);hasData=true;}
    if(cell.note){notes.push({r,c,text:cell.note});grow(r,c);}
    if(style.borders||style.fill)grow(r,c);
  }
  if(!hasData)warnings.push('Sheet “'+sheet.name+'” không có dữ liệu.');
  const merges=base.merges.filter(m=>m.r2>m.r1||m.c2>m.c1).map(({r1,c1,r2,c2})=>({r1,c1,r2,c2}));
  for(const m of merges)grow(m.r2,m.c2);

  const formats=[];
  for(const {key,range} of styleRects(rows,cols,(r,c)=>styleIndex.get(r+':'+c))){
    const style=styleOf(key),number=numberOf(key),format=googleFormat(style),item={range,format};
    if(style.borders)item.borders=style.borders;
    if(number?.kind)item.number=number;
    if(Object.keys(format).length||item.borders||item.number)formats.push(item);
  }
  const wrapped=new Set();
  for(const [key,index] of styleIndex)if(styleOf(index).wrap)wrapped.add(+key.split(':')[0]);
  const colDefault=base.defaultColWidth||DEFAULT_COL,rowDefault=base.defaultRowHeight||DEFAULT_ROW;
  const columns=sizeRuns(cols,c=>{
    const width=base.widths[c]??colDefault;
    return width?{pixels:width,hidden:false}:{pixels:base.hiddenWidths[c]||colDefault,hidden:true};
  });
  const rowSizes=sizeRuns(rows,r=>{
    const height=base.heights[r];
    if(height===undefined)return wrapped.has(r)?null:{pixels:rowDefault,hidden:false};
    return height?{pixels:height,hidden:false}:{pixels:rowDefault,hidden:true};
  });
  const autofit=sizeRuns(rows,r=>base.heights[r]===undefined&&wrapped.has(r)?{}:null).map(({start,end})=>[start,end]);

  if(formulas)warnings.push(formulas+' ô công thức được đẩy lên dưới dạng kết quả.');
  if(unsaved.length)warnings.push(unsaved.length+' ô công thức chưa có kết quả được đẩy lên dưới dạng chữ: '+unsaved.slice(0,5).join(', ')+(unsaved.length>5?'…':'')+'.');
  if(special)warnings.push(special+' ô số có định dạng riêng được đẩy lên dưới dạng số thường.');
  return {
    warnings,sheetName:sheet.name,
    tab:{rows,cols,color:HEX.test(base.color)?base.color:'',hideGridlines:!!base.hideGridlines,
      values:Array.from({length:values.length},(_,i)=>Array.from(values[i]||[],v=>v??null)),
      formats,merges,columns,rowSizes,autofit,notes},
  };
}
