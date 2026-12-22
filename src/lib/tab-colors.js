import sax from 'sax';
import {kids,one} from './workbook-xml.js';

const indexed='000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'.split(' ');
const themeOrder='lt1 dk1 lt2 dk2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink'.split(' ');

export function colorPalette(styles,theme){
  const custom=kids(one(one(styles,'colors'),'indexedColors'),'rgbColor');
  const scheme=one(one(theme,'themeElements'),'clrScheme');
  return {
    indexed:custom.length?custom.map(n=>n.attrs.rgb):indexed,
    theme:themeOrder.map(name=>{
      const slot=one(scheme,name);
      return one(slot,'srgbClr')?.attrs.val??one(slot,'sysClr')?.attrs.lastClr;
    })
  };
}
export function tabColor(attrs,palette){
  if(!attrs)return '';
  const raw=attrs.rgb??palette.theme[attrs.theme]??palette.indexed[attrs.indexed];
  if(!/^(?:[a-f\d]{2})?[a-f\d]{6}$/i.test(raw||''))return '';
  const hex=raw.slice(-6),tint=Number(attrs.tint);
  if(!Number.isFinite(tint)||!tint||Math.abs(tint)>1)return '#'+hex;
  const rgb=hex.match(/../g).map(s=>parseInt(s,16)/255);
  const light=(Math.max(...rgb)+Math.min(...rgb))/2;
  const next=tint<0?light*(1+tint):light+(1-light)*tint;
  // Keep hue and saturation while changing HLS luminance.
  const ratio=light===0||light===1?0:(1-Math.abs(2*next-1))/(1-Math.abs(2*light-1));
  return '#'+rgb.map(c=>Math.round(255*(next+(c-light)*ratio)).toString(16).padStart(2,'0')).join('').toUpperCase();
}
export function xmlDecoder(bytes){
  const encoding=bytes[0]===255&&bytes[1]===254?'utf-16le':bytes[0]===254&&bytes[1]===255?'utf-16be':'utf-8';
  return new TextDecoder(encoding,{fatal:true});
}

// tabColor lives in sheetPr, ahead of the grid. Stop the ZIP stream at the color
// or, at the latest, where the grid begins,
// so opening a workbook can color every tab without loading the cell grids.
async function readHeader(file,palette){
  if(!file)return '';
  const stream=file.internalStream('uint8array'),parser=sax.parser(true,{strictEntities:true});
  let depth=0,decoder,done=false,inSheetPr=false;
  return new Promise((resolve,reject)=>{
    const finish=attrs=>{if(!done){done=true;stream.pause();resolve(tabColor(attrs,palette));}};
    parser.onopentag=tag=>{
      if(done)return;
      const name=tag.name.split(':').pop();
      depth++;
      if(depth===2){
        if(name==='sheetPr')inSheetPr=true;
        else if(['cols','sheetData','mergeCells','drawing','legacyDrawing'].includes(name))finish();
      }else if(inSheetPr&&depth===3&&name==='tabColor')finish(tag.attributes);
    };
    parser.onclosetag=()=>{
      if(done)return;
      depth--;
      if(inSheetPr&&depth<2)finish();
    };
    parser.ondoctype=()=>{throw Error('Tệp XML có DTD không được hỗ trợ.');};
    stream.on('data',chunk=>{
      if(done)return;
      try{decoder??=xmlDecoder(chunk);parser.write(decoder.decode(chunk,{stream:true}));}
      catch(error){if(!done){done=true;stream.pause();reject(error);}}
    }).on('end',()=>finish()).on('error',reject).resume();
  });
}
export async function loadTabColors(zip,sheets,palette){
  for(let i=0;i<sheets.length;i+=8)
    await Promise.all(sheets.slice(i,i+8).map(async s=>{s.originalColor=await readHeader(zip.file(s.source),palette);}));
}
