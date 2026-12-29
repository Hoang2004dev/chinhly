import {checkDetailed} from './catalog-detailed.js';

const text=cell=>String(cell?.text!==undefined&&cell.text!==''?cell.text:cell?.raw??'');
const columns='ABCDEFGH';

function checkSerial(rows,flag){
  for(const [index,row] of rows.entries()){
    const value=row.A.trim(),expected=String(index+1);
    if(!/^\d+$/.test(value)||value.replace(/^0+(?=\d)/,'')!==expected)flag(row,'A',`Kiểm tra STT: dự kiến ${expected}.`,true);
  }
}
function dateError(value,wrongFormat){
  if(!value.trim())return 'Thiếu ngày tháng.';
  const m=/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(value);
  if(!m||wrongFormat)return 'Cần đối chiếu định dạng ngày/tháng/năm.';
  const day=Number(m[1]),month=Number(m[2]),year=Number(m[3]);
  const leap=year%4===0&&(year%100!==0||year%400===0);
  const days=[0,31,leap?29:28,31,30,31,30,31,31,30,31,30,31];
  if(!year||!days[month]||day<1||day>days[month])return 'Ngày không tồn tại trên lịch.';
  return '';
}

/** Additional V1 checks, strictly advisory; never proposes a direct cell edit. */
export function detailedReview(sheet, selectedColumns = [], existingIssues = [], options = {}) {
  const chosen=selectedColumns.length?selectedColumns.filter(c=>columns.includes(c)):columns.split('');
  if(!chosen.length)return [];
  const cells={};let last=0;
  for(const [address,cell] of Object.entries(sheet?.cells||{})){
    cells[address]={...cell,text:text(cell),fill:cell?.style?.fill||cell?.fill||''};
    const m=/^[B-H]([1-9]\d*)$/.exec(address);
    if(m&&Number(m[1])>=5&&text(cell).trim())last=Math.max(last,Number(m[1]));
  }
  if(last>100000)throw Error('Sheet vượt phạm vi rà soát 100.000 hàng.');
  const merged=new Uint8Array(last+1);
  for(const m of sheet?.merges||[]){
    let mask=0;for(let c=Math.max(1,m.c1);c<=Math.min(8,m.c2);c++)mask|=1<<(c-1);
    for(let r=Math.max(5,m.r1);r<=Math.min(last,m.r2);r++)merged[r]|=mask;
  }
  const rows=[], found=new Map(),baseByAddress=new Map(existingIssues.map(i=>[i.address,{reason:i.message||'',blocked:i.severity==='warning'?'review':''}]));
  const flag=(row,col,reason,_review=false,suggestion)=>{
    const address=col+row.r,key=address;
    if(found.has(key)){
      const old=found.get(key);if(!old.message.includes(reason))old.message+=' '+reason;
      if(suggestion&&!old.suggestion)old.suggestion=String(suggestion);
      return;
    }
    const c=columns.indexOf(col)+1,sample=String(row[col]??'');
    const issue={r:row.r,c,address,category:'Kiểm tra chuyên sâu',message:reason,severity:'warning',sample:sample.length>120?sample.slice(0,117)+'…':sample,reviewOnly:true};
    if(suggestion)issue.suggestion=String(suggestion);
    found.set(key,issue);
    if(!baseByAddress.has(address))baseByAddress.set(address,{reason,blocked:'review'});
  };
  for(let r=5;r<=last;r++){
    const row={r};for(const col of columns)row[col]=text(cells[col+r]);
    const hasData=[...'BCDEFH'].some(col=>!(merged[r]&(1<<(col.charCodeAt(0)-65)))&&row[col].trim());
    if(!hasData){
      if(merged[r])continue;
      if(row.G.trim()&&chosen.includes('G'))flag(row,'G','Dòng chỉ có ghi chú, cần đối chiếu vị trí.',true);
      else if(chosen.includes('A'))flag(row,'A',row.A.trim()?'Dòng chỉ có STT, cần đối chiếu hồ sơ.':'Dòng trống giữa các hồ sơ.',true);
      continue;
    }
    row.wrongDateFormat=Boolean(cells['C'+r]?.wrongDateFormat);
    rows.push(row);
  }
  checkDetailed({...sheet,cells}, rows, chosen, flag, baseByAddress, {checkSerial,dateError}, options?.docType || 'auto');
  return [...found.values()].sort((a,b)=>a.r-b.r||a.c-b.c);
}
