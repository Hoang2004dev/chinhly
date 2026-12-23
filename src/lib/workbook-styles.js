import {plainNumberDisplay, decimalDisplay} from './number-display.js';
import {tabColor} from './tab-colors.js';
import {clone, kids, one, val, local, ensure, element, insert, remove} from './workbook-xml.js';

const colorHex = n => /^([a-f\d]{6}|[a-f\d]{8})$/i.test(val(n,'rgb','')) ? '#'+n.attrs.rgb.slice(-6) : '';
const on = n => Boolean(n && !['false','0'].includes(val(n,'val','1')));
const borderStyleMap = {
  thin: 'SOLID',
  hair: 'SOLID',
  medium: 'SOLID_MEDIUM',
  thick: 'SOLID_THICK',
  dotted: 'DOTTED',
  dashed: 'DASHED',
  dashDot: 'DASHED',
  dashDotDot: 'DASHED',
  mediumDashed: 'DASHED',
  mediumDashDot: 'DASHED',
  mediumDashDotDot: 'DASHED',
  slantDashDot: 'DASHED',
  double: 'DOUBLE',
};
function validateFormat(f) {
  for (const [k,v] of Object.entries(f)) {
    let valid;
    if (['bold','italic','underline','strike','wrap'].includes(k)) valid=typeof v==='boolean';
    else if (k==='fill' && v===null) valid=true;
    else if (['color','fill'].includes(k)) valid=/^#[\da-f]{6}$/i.test(v);
    else if (k==='size') valid=Number.isFinite(v) && v>=1 && v<=409;
    else if (k==='font') valid=typeof v==='string' && v.trim().length>0 && v.length<=100 && !/[\x00-\x1f]/.test(v);
    else if (k==='align') valid=['left','center','right','general','justify'].includes(v);
    else if (k==='valign') valid=['top','center','bottom'].includes(v);
    else if (k==='numFmt') valid=v==='@';
    else if (k==='borders') valid=!!v && Object.entries(v).every(([side,e])=>['left','right','top','bottom'].includes(side) && e?.style==='SOLID' && /^#[\da-f]{6}$/i.test(e.color));
    if (!valid) throw Error('Định dạng ô không hợp lệ: '+k);
  }
}
export {validateFormat};
export class Styles {
  constructor(root) {
    this.root=root;
    this.fonts=kids(one(root,'fonts'),'font');
    this.fills=kids(one(root,'fills'),'fill');
    this.borders=kids(one(root,'borders'),'border');
    this.xfs=kids(one(root,'cellXfs'),'xf');
    this.nums=new Map(kids(one(root,'numFmts'),'numFmt').map(n=>[+n.attrs.numFmtId,n.attrs.formatCode]));
    this.cache=new Map(); this.views=new Map();
  }
  resolveColor(node) {
    if (!node) return '';
    return this.palette ? tabColor(node.attrs, this.palette) : colorHex(node);
  }
  display(index) {
    if (this.views.has(index)) return this.views.get(index);
    const xf=this.xfs[index], font=this.fonts[+val(xf,'fontId',0)], align=one(xf,'alignment');
    const fill=one(this.fills[+val(xf,'fillId',0)],'patternFill');
    const fg=one(fill,'fgColor');
    let borders;
    if (val(xf,'applyBorder','1') !== '0') {
      const b=this.borders[+val(xf,'borderId',0)];
      if (b) {
        for (const side of ['left','right','top','bottom']) {
          const edge=one(b,side);
          const mapped=borderStyleMap[val(edge,'style','')];
          if (mapped) {
            borders ??= {};
            borders[side]={style:mapped,color:this.resolveColor(one(edge,'color'))||'#000000'};
          }
        }
      }
    }
    const result={font:val(one(font,'name'),'val','Calibri'),size:+val(one(font,'sz'),'val',11),
      bold:on(one(font,'b')),italic:on(one(font,'i')),underline:on(one(font,'u')),
      color:this.resolveColor(one(font,'color')),fill:val(fill,'patternType')==='solid'?this.resolveColor(fg):'',
      align:val(align,'horizontal','general'),valign:val(align,'vertical','bottom'),wrap:on(align) && ['true','1'].includes(val(align,'wrapText','0')),
      ...(borders?{borders}:{})};
    this.views.set(index,result);return result;
  }
  add(group,node,list) {
    const parent=one(this.root,group);
    if (!parent) throw Error('Workbook thiếu bảng định dạng '+group+'.');
    const len=list.length; insert(parent,node,['extLst']);list.push(node);
    parent.attrs.count=String(len+1); return len;
  }
  modify(base,format) {
    if (!format || !Object.keys(format).length) return base;
    const key=JSON.stringify([base,Object.entries(format).sort(([a],[b])=>a.localeCompare(b))]);
    if (this.cache.has(key)) return this.cache.get(key);
    if (!this.root || !this.xfs[base]) throw Error('Workbook thiếu bảng định dạng chuẩn.');
    const xf=clone(this.xfs[base]);
    if (['font','size','bold','italic','underline','strike','color'].some(k=>k in format)) {
      const f=clone(this.fonts[+val(xf,'fontId',0)]);
      for (const [key,tag] of [['font','name'],['size','sz'],['bold','b'],['italic','i'],['underline','u'],['strike','strike'],['color','color']]) {
        if (!(key in format)) continue;
        const v=format[key], old=one(f,tag);
        if (old) remove(f,old);
        if (v!==false) insert(f,element(f,tag,typeof v==='boolean'?{}:key==='color'?{rgb:'FF'+v.slice(1)}:{val:String(v)}),['extLst']);
      }
      // A theme scheme would make Excel ignore the explicit font name.
      const scheme='font' in format && one(f,'scheme');
      if (scheme) remove(f,scheme);
      xf.attrs.fontId=String(this.add('fonts',f,this.fonts)); xf.attrs.applyFont='1';
    }
    if ('fill' in format) {
      let fillId=0;
      if (format.fill!==null) {
        const f=element(this.root,'fill'), p=element(f,'patternFill',{patternType:'solid'});
        p.children.push(element(p,'fgColor',{rgb:'FF'+format.fill.slice(1)}),element(p,'bgColor',{indexed:'64'})); f.children.push(p);
        fillId=this.add('fills',f,this.fills);
      }
      xf.attrs.fillId=String(fillId);xf.attrs.applyFill='1';
    }
    if (format.borders) {
      const b=element(this.root,'border');
      for (const side of ['left','right','top','bottom']) {
        const line=format.borders[side], edge=element(b,side,line?{style:'thin'}:{});
        if (line) edge.children.push(element(edge,'color',{rgb:'FF'+line.color.slice(1)}));
        b.children.push(edge);
      }
      b.children.push(element(b,'diagonal'));
      xf.attrs.borderId=String(this.add('borders',b,this.borders));xf.attrs.applyBorder='1';
    }
    if (format.numFmt==='@') {xf.attrs.numFmtId='49';xf.attrs.applyNumberFormat='1';}
    if (['align','valign','wrap'].some(k=>k in format)) {
      const a=ensure(xf,'alignment',['protection','extLst']);
      for (const [key,attr] of [['align','horizontal'],['valign','vertical'],['wrap','wrapText']]) {
        if (key in format) a.attrs[attr]=key==='wrap'?(format.wrap?'1':'0'):format[key];
      }
      xf.attrs.applyAlignment='1';
    }
    const id=this.add('cellXfs',xf,this.xfs);this.cache.set(key,id);return id;
  }
  number(v,index,date1904) {
    const num=Number(v);
    if (!v || !Number.isFinite(num)) return v;
    const builtin={1:'0',2:'0.00',3:'#,##0',4:'#,##0.00',9:'0%',10:'0.00%',14:'dd/mm/yyyy',
      15:'dd-mmm-yy',16:'dd-mmm',17:'mmm-yy',18:'h:mm',19:'h:mm:ss',20:'h:mm',21:'h:mm:ss',22:'dd/mm/yyyy h:mm'};
    const id=+val(this.xfs[index],'numFmtId',0),fmt=(this.nums.get(id)||builtin[id]||'').split(';')[0];
    if (/^0{2,64}$/.test(fmt) && Number.isInteger(num))
      return (num<0?'-':'')+String(Math.abs(num)).padStart(fmt.length,'0');
    const stripped=fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]/g,'');
    const seconds=Math.round(((num%1+1)%1)*86400)%86400;
    const pad=n=>String(n).padStart(2,'0');
    const time=[pad(Math.floor(seconds/3600)),pad(Math.floor(seconds/60)%60)];
    if(/ss/i.test(stripped))time.push(pad(seconds%60));
    if (/[yd]/i.test(stripped) && !/e[+-]/i.test(stripped)) {
      const day=Math.floor(num);
      const date=new Date((date1904?Date.UTC(1904,0,1):Date.UTC(1899,11,31))+(day-(date1904||day<60?0:1))*86400000);
      if (!Number.isFinite(date.getTime()))return v;
      const result=!date1904 && day===60 ? '29/02/1900' : [pad(date.getUTCDate()),pad(date.getUTCMonth()+1),date.getUTCFullYear()].join('/');
      return /h/i.test(stripped)?result+' '+time.join(':'):result;
    }
    if (/h/i.test(stripped))return time.join(':');
    const digits=Math.min(20,fmt.match(/\.([0#]+)/)?.[1].length||0);
    if (/^[0#]+(?:\.[0#]+)?%$/.test(fmt))return (num*100).toFixed(digits)+'%';
    if (/^[0#,]+(?:\.[0#]+)?$/.test(fmt))return decimalDisplay(v,fmt);
    return !fmt || /^general$/i.test(fmt) ? plainNumberDisplay(v) : v;
  }
}
