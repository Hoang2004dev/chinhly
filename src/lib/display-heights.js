import { offsets } from './grid-model.js';

export const GOOGLE_DEFAULT_ROW_HEIGHT = 21;

export function fixedDisplayRows(heights, manualHeights, googleSheet) {
  const fixed = new Set();
  if (googleSheet) {
    // Sheets returns 21px for automatically sized rows even when wrapped text
    // makes the web grid display three or more lines.
    for (const [row, pixels] of Object.entries(heights || {})) {
      if (pixels !== GOOGLE_DEFAULT_ROW_HEIGHT) fixed.add(Number(row));
    }
  }
  for (const [row, pixels] of manualHeights || []) {
    if (Math.abs((heights?.[row] ?? -1) - pixels) < 1) fixed.add(row);
  }
  return fixed;
}

// Excel heights are minima for the view. Keep measurements for visited cells so
// scrolling horizontally cannot shrink a row whose tallest cell leaves the DOM.
export class DisplayHeights {
  constructor(rows, heights, scale, fixedRows, defaultHeight = 24) {
    this.fixedRows = fixedRows || new Set();
    this.base = offsets(rows, heights, defaultHeight, scale);
    this.cells = new Map();
  }

  measure(key, first, last, pixels) {
    last = Math.min(last, this.base.length - 1);
    const minimum = this.base[last] - this.base[first - 1];
    const height = Math.ceil(pixels);
    if ((first===last && this.fixedRows.has(first)) || !minimum || !Number.isFinite(height) || height <= minimum) return this.cells.delete(key);
    const previous = this.cells.get(key);
    if (previous?.height === height && previous.first === first && previous.last === last) return false;
    this.cells.set(key, { first, last, height });
    return true;
  }

  offsets() {
    if (!this.cells.size) return this.base;
    const heights = new Float64Array(this.base.length);
    for (let r = 1; r < heights.length; r++) heights[r] = this.base[r] - this.base[r - 1];
    const spans = [];
    for (const cell of this.cells.values()) {
      if (cell.first !== cell.last) spans.push(cell);
      else heights[cell.first] = Math.max(heights[cell.first], cell.height);
    }
    // A vertical merge needs room across its entire span. Add a deficit only
    // once, and never to a hidden row.
    for (const {first, last, height} of spans) {
      let available = 0, lastVisible = 0;
      for (let r = first; r <= last; r++) {
        available += heights[r];
        if (heights[r] > 0 && !this.fixedRows.has(r)) lastVisible = r;
      }
      if (lastVisible && available < height) heights[lastVisible] += height - available;
    }
    for (let r = 1; r < heights.length; r++) heights[r] += heights[r - 1];
    return heights;
  }
}
