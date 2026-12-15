import test from 'node:test';
import assert from 'node:assert/strict';
import {
  LOUPE_WIDTH,
  LOUPE_HEIGHT,
  stepLoupeZoom,
  findPaperHit,
  computeLoupeBox,
  computeTileSpec,
  tileCovers,
  drawCanvasRegion,
} from '../src/lib/pdf/pdf-loupe.js';

test('stepLoupeZoom cycles cleanly across supported magnification levels and clamps bounds', () => {
  assert.equal(stepLoupeZoom(3, 1), 4);
  assert.equal(stepLoupeZoom(4, 1), 5);
  assert.equal(stepLoupeZoom(5, 1), 5);
  assert.equal(stepLoupeZoom(2, -1), 2);
  assert.equal(stepLoupeZoom(2.5, -1), 2);
  assert.equal(stepLoupeZoom(2.7, 1), 3);
  assert.equal(stepLoupeZoom(2.7, -1), 2.5);
});

test('findPaperHit maps scrolled viewport coordinates into normalized page coordinates', () => {
  const pages = [
    { n: 1, y: 12, width: 600, height: 800 },
    { n: 2, y: 824, width: 800, height: 600 },
  ];
  const viewportRect = { left: 100, top: 80, width: 700, height: 500 };
  const stageRect = { left: 100, top: 40, width: 700, height: 540 };

  // Page 1 is centered in layoutWidth=800 -> left=100, top=12
  const hit1 = findPaperHit(pages, 800, 50, 100, 100 + 350, 80 + 212, viewportRect, stageRect);
  assert.ok(hit1);
  assert.equal(hit1.page.n, 1);
  // vx=350 + scrollLeft=50 -> sx=400 -> (400-100)/600 = 0.5
  assert.equal(hit1.nx, 0.5);
  // vy=212 + scrollTop=100 -> sy=312 -> (312-12)/800 = 0.375
  assert.equal(hit1.ny, 0.375);
  assert.equal(hit1.stageX, 350);
  assert.equal(hit1.stageY, 252);

  // Outside page margin returns null
  assert.equal(findPaperHit(pages, 800, 0, 0, 110, 100, viewportRect, stageRect), null);
});

test('computeLoupeBox centers around cursor and clamps inside stage bounds', () => {
  const centered = computeLoupeBox(400, 300, 800, 600);
  assert.equal(centered.left, 400 - LOUPE_WIDTH / 2);
  assert.equal(centered.top, 300 - LOUPE_HEIGHT / 2);

  const topLeft = computeLoupeBox(20, 20, 800, 600);
  assert.equal(topLeft.left, 8);
  assert.equal(topLeft.top, 8);

  const bottomRight = computeLoupeBox(790, 590, 800, 600);
  assert.equal(bottomRight.left, 800 - LOUPE_WIDTH - 8);
  assert.equal(bottomRight.top, 600 - LOUPE_HEIGHT - 8);
});

test('computeTileSpec and tileCovers reuse rendered hi-res tiles within pad margin including page edges', () => {
  const spec = computeTileSpec(600, 800, 595, 842, 0.5, 0.5, 3, 1.5);
  const tile = { pageNum: 2, rotation: 0, pageCssW: 600, zoomFactor: 3, dpr: 1.5, ...spec };

  assert.equal(tileCovers(tile, 2, 0, 600, 3, 1.5, 0.5, 0.5), true);
  assert.equal(tileCovers(tile, 2, 0, 600, 3, 1.5, 0.51, 0.51), true);
  // Far move leaves tile bounds and triggers re-render
  assert.equal(tileCovers(tile, 2, 0, 600, 3, 1.5, 0.9, 0.9), false);
  // Changing rotation or zoom invalidates tile
  assert.equal(tileCovers(tile, 2, 90, 600, 3, 1.5, 0.5, 0.5), false);
  assert.equal(tileCovers(tile, 2, 0, 600, 4, 1.5, 0.5, 0.5), false);

  // Near top-left corner (0.01, 0.01), edge clamping still treats tile as valid
  const edgeSpec = computeTileSpec(600, 800, 595, 842, 0.01, 0.01, 3, 1);
  const edgeTile = { pageNum: 1, rotation: 0, pageCssW: 600, zoomFactor: 3, dpr: 1, ...edgeSpec };
  assert.equal(tileCovers(edgeTile, 1, 0, 600, 3, 1, 0.0, 0.0), true);
});

test('drawCanvasRegion clips source bounds cleanly at page edges without distortion', () => {
  const calls = [];
  const ctx = {
    fillStyle: '',
    imageSmoothingEnabled: false,
    imageSmoothingQuality: '',
    fillRect(x, y, w, h) { calls.push(['fill', x, y, w, h]); },
    drawImage(...args) { calls.push(['draw', ...args]); },
  };
  const srcCanvas = { width: 600, height: 800 };
  // Sample centered at top-left corner (0, 0) at 2x zoom -> half of lens is outside page
  const ok = drawCanvasRegion(ctx, srcCanvas, 600, 800, 0, 0, 0, 0, 600, 800, 2, 280, 190, 280, 190);
  assert.equal(ok, true);
  assert.deepEqual(calls[0], ['fill', 0, 0, 280, 190]);
  const [, img, sx, sy, sw, sh, dx, dy, dw, dh] = calls[1];
  assert.equal(img, srcCanvas);
  assert.equal(sx, 0);
  assert.equal(sy, 0);
  assert.equal(sw, 70);
  assert.equal(sh, 47.5);
  assert.equal(dx, 140);
  assert.equal(dy, 95);
  assert.equal(dw, 140);
  assert.equal(dh, 95);
});
