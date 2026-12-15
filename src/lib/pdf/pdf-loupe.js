export const LOUPE_WIDTH = 280;
export const LOUPE_HEIGHT = 190;
export const LOUPE_PAD = 80;
export const LOUPE_ZOOMS = [2, 2.5, 3, 4, 5];

function clamp(v, min, max) {
  return Math.max(min, Math.min(max, v));
}

export function stepLoupeZoom(current, delta) {
  if (!delta) return current;
  const idx = LOUPE_ZOOMS.findIndex(z => Math.abs(z - current) < 0.01);
  if (idx >= 0) {
    return LOUPE_ZOOMS[clamp(idx + Math.sign(delta), 0, LOUPE_ZOOMS.length - 1)];
  }
  if (delta > 0) return LOUPE_ZOOMS.find(z => z > current) ?? LOUPE_ZOOMS[LOUPE_ZOOMS.length - 1];
  return [...LOUPE_ZOOMS].reverse().find(z => z < current) ?? LOUPE_ZOOMS[0];
}

export function findPaperHit(pages, layoutWidth, scrollLeft, scrollTop, clientX, clientY, viewportRect, stageRect) {
  if (!pages?.length || !viewportRect || !stageRect) return null;
  const vx = clientX - viewportRect.left;
  const vy = clientY - viewportRect.top;
  if (vx < 0 || vy < 0 || vx > viewportRect.width || vy > viewportRect.height) return null;
  const sx = vx + scrollLeft;
  const sy = vy + scrollTop;
  for (const p of pages) {
    const left = (layoutWidth - p.width) / 2;
    if (sx >= left && sx <= left + p.width && sy >= p.y && sy <= p.y + p.height) {
      return {
        page: p,
        nx: clamp((sx - left) / p.width, 0, 1),
        ny: clamp((sy - p.y) / p.height, 0, 1),
        stageX: clientX - stageRect.left,
        stageY: clientY - stageRect.top,
      };
    }
  }
  return null;
}

export function computeLoupeBox(stageX, stageY, stageW, stageH, lensW = LOUPE_WIDTH, lensH = LOUPE_HEIGHT, margin = 8) {
  const maxLeft = Math.max(margin, stageW - lensW - margin);
  const maxTop = Math.max(margin, stageH - lensH - margin);
  return {
    left: clamp(Math.round(stageX - lensW / 2), margin, maxLeft),
    top: clamp(Math.round(stageY - lensH / 2), margin, maxTop),
  };
}

export function computeTileSpec(pageCssW, pageCssH, rawW, rawH, nx, ny, zoomFactor, dpr = 1, lensW = LOUPE_WIDTH, lensH = LOUPE_HEIGHT, pad = LOUPE_PAD) {
  const cssScale = pageCssW / Math.max(1, rawW);
  const tileScale = cssScale * zoomFactor * dpr;
  const fullW = rawW * tileScale;
  const fullH = rawH * tileScale;
  const tileW = Math.ceil((lensW + pad * 2) * dpr);
  const tileH = Math.ceil((lensH + pad * 2) * dpr);
  const tileLeft = Math.round(nx * fullW - tileW / 2);
  const tileTop = Math.round(ny * fullH - tileH / 2);
  return { tileScale, fullW, fullH, tileW, tileH, tileLeft, tileTop };
}

export function tileCovers(tile, pageNum, rotation, pageCssW, zoomFactor, dpr, nx, ny, lensW = LOUPE_WIDTH, lensH = LOUPE_HEIGHT) {
  if (!tile || tile.pageNum !== pageNum || tile.rotation !== rotation || Math.abs(tile.pageCssW - pageCssW) > 0.5 || Math.abs(tile.zoomFactor - zoomFactor) > 0.01 || Math.abs(tile.dpr - dpr) > 0.01) {
    return false;
  }
  const cx = nx * tile.fullW;
  const cy = ny * tile.fullH;
  const halfW = (lensW * dpr) / 2;
  const halfH = (lensH * dpr) / 2;
  const needLeft = Math.max(0, cx - halfW);
  const needRight = Math.min(tile.fullW, cx + halfW);
  const needTop = Math.max(0, cy - halfH);
  const needBottom = Math.min(tile.fullH, cy + halfH);
  return (
    needLeft >= tile.tileLeft &&
    needRight <= tile.tileLeft + tile.tileW &&
    needTop >= tile.tileTop &&
    needBottom <= tile.tileTop + tile.tileH
  );
}

export function drawCanvasRegion(ctx, srcCanvas, srcFullW, srcFullH, srcOffsetX, srcOffsetY, nx, ny, pageCssW, pageCssH, zoomFactor, outW, outH, lensW = LOUPE_WIDTH, lensH = LOUPE_HEIGHT, backdrop = '#eef1f3') {
  ctx.fillStyle = backdrop;
  ctx.fillRect(0, 0, outW, outH);
  if (!srcCanvas || !srcCanvas.width || !srcCanvas.height || !pageCssW || !pageCssH) return false;

  const fracW = (lensW / zoomFactor) / pageCssW;
  const fracH = (lensH / zoomFactor) / pageCssH;
  const sw = fracW * srcFullW;
  const sh = fracH * srcFullH;
  if (sw <= 0 || sh <= 0) return false;

  const cx = nx * srcFullW - srcOffsetX;
  const cy = ny * srcFullH - srcOffsetY;
  const sx = cx - sw / 2;
  const sy = cy - sh / 2;

  const ix = Math.max(0, sx);
  const iy = Math.max(0, sy);
  const ix2 = Math.min(srcCanvas.width, sx + sw);
  const iy2 = Math.min(srcCanvas.height, sy + sh);
  if (ix2 <= ix || iy2 <= iy) return false;

  const dx = ((ix - sx) / sw) * outW;
  const dy = ((iy - sy) / sh) * outH;
  const dw = ((ix2 - ix) / sw) * outW;
  const dh = ((iy2 - iy) / sh) * outH;
  ctx.imageSmoothingEnabled = true;
  if ('imageSmoothingQuality' in ctx) ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(srcCanvas, ix, iy, ix2 - ix, iy2 - iy, dx, dy, dw, dh);
  return true;
}
