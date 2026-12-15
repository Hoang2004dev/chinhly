// Geometry is in CSS pixels. Page proxies and PDF bytes stay in the PDF.js worker/transport.
export function layoutPages(count, measured, first, width, zoom, rotation) {
  const rotated = rotation % 180 !== 0;
  let nextY = 12, maxWidth = 0;
  const pages = Array.from({length:count}, (_, index) => {
    const size = measured.get(index + 1) || first;
    const w = rotated ? size.height : size.width, h = rotated ? size.width : size.height;
    const scale = zoom === 'fit' ? Math.max(0.03,(width - 28)/w) : zoom * 96/72;
    const page = {n:index+1, y:nextY, width:Math.max(1,w*scale), height:Math.max(1,h*scale)};
    nextY += page.height+12; maxWidth = Math.max(page.width,maxWidth);
    return page;
  });
  return {pages, width:Math.max(width,maxWidth+28), height:nextY};
}

export function pageAt(pages, y) {
  let lo = 0, hi = pages.length;
  while (lo < hi) {
    const mid = (lo+hi) >>> 1;
    if (pages[mid].y + pages[mid].height + 6 < y) lo = mid+1;
    else hi = mid;
  }
  return Math.min(lo, Math.max(0,pages.length-1));
}

export function visiblePageRange(pages, top, bottom) {
  const first = pageAt(pages, top), last = pageAt(pages, bottom);
  const start = first < pages.length - 1 && pages[first].y + pages[first].height <= top ? first + 1 : first;
  return [start, last > start && pages[last].y >= bottom ? last - 1 : Math.max(start, last)];
}

export function wheelAmount(event, step) {
  const value = event.deltaY || event.deltaX;
  if (event.deltaMode === 1) return value / 3 * step;
  if (event.deltaMode === 2) return Math.sign(value)*step*4;
  return Math.max(-8,Math.min(8,value/100))*step;
}

// Keep a stable logical point through width changes, independent of zoom.
export function capturePageAnchor(pages,top,probe=12){
  if(!pages.length)return null;
  const p=pages[pageAt(pages,top+probe)];
  return {page:p.n,fraction:(top+probe-p.y)/p.height};
}
export function restorePageAnchor(pages,anchor,probe=12){
  const p=anchor&&pages[anchor.page-1];
  return p?Math.max(0,p.y+anchor.fraction*p.height-probe):null;
}

export function normalizePagePosition(value) {
  return Number.isFinite(value) ? Math.max(0, Math.min(1, value)) : null;
}

/** Normalize a 90-degree rotation step across the full 360-degree cycle. */
export function nextRotation(current, delta = 90) {
  const step = typeof delta === 'number' && Number.isFinite(delta) ? delta : 90;
  return (((Number(current) || 0) + step) % 360 + 360) % 360;
}

export function pageStopTop(page, position, probe) {
  if (!page) return 0;
  if (position === null) return Math.max(0, page.y - Math.min(12, probe));
  const offset = Math.min(page.height * position, page.height - 1);
  return Math.max(0, page.y + offset - probe);
}

// Leave enough space to align the final page even when it is shorter than the viewport.
export function pdfSurfaceHeight(layout, viewHeight, position, probe) {
  const last = layout.pages.at(-1);
  return last ? Math.max(layout.height, pageStopTop(last, position, probe) + viewHeight) : layout.height;
}
