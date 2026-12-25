import { offsets, position } from './grid-model.js';

// Sheets can report the default pixelSize for an auto-sized wrapped row even
// while its own interface displays it taller. Estimate every row up front so
// discovering cells during scrolling does not repeatedly move the grid.
export function measureGoogleRows(sheet, layout, scale, ctx) {
  if (!sheet || !ctx) return;
  const xs=offsets(sheet.maxCol,sheet.widths,80,scale);
  const merges=sheet.merges||[];
  const measured=new Map();
  for (const [address, cell] of Object.entries(sheet.cells||{})) {
    if (!cell?.style?.wrap || !cell.text) continue;
    const p=position(address);if(!p || p.r>sheet.maxRow || p.c>sheet.maxCol)continue;
    const merged=merges.find(m=>p.r>=m.r1&&p.r<=m.r2&&p.c>=m.c1&&p.c<=m.c2);
    if (merged && (merged.r1!==p.r || merged.c1!==p.c)) continue;
    const end=Math.min(sheet.maxCol,merged?.c2||p.c);
    const width=xs[end]-xs[p.c-1]-5;
    if(width<=0)continue;
    const style=cell.style, size=Math.min(200,Math.max(4,(Number(style.size)||11)*4/3*scale));
    const family=String(style.font||'Calibri').replace(/[^\p{L}\p{N} _-]/gu,'').slice(0,100);
    ctx.font=(style.italic?'italic ':'')+(style.bold?'bold ':'')+size+'px "'+family+'",Arial,sans-serif';
    const key=JSON.stringify([width,ctx.font,cell.text]);
    if(measured.has(key)) {
      layout.measure('dc-'+address,p.r,merged?.r2||p.r,measured.get(key));
      continue;
    }
    let lines=0;
    for(const line of String(cell.text).replace(/\r\n?/g,'\n').split('\n')) {
      lines++;let used=0;
      for(const token of line.split(/(\s+)/)) {
        const w=ctx.measureText(token).width;
        if(used>0 && used+w>width){lines++;used=0;}
        if(w>width) {
          for(const ch of token){const cw=ctx.measureText(ch).width;if(used>0&&used+cw>width){lines++;used=0;}used+=cw;}
        } else used+=w;
      }
    }
    const height=Math.ceil(lines*size*1.22+5);
    if(measured.size<10000)measured.set(key,height);
    layout.measure('dc-'+address,p.r,merged?.r2||p.r,height);
  }
}
