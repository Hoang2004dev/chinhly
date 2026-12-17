import { addr } from './grid-model.js';
import { excelBorderColor } from './theme.js';

const borderWidths = { SOLID: 1, SOLID_MEDIUM: 2, SOLID_THICK: 3, DOTTED: 1, DASHED: 1, DOUBLE: 3 };
const lineStyles = { DOTTED: 'dotted', DASHED: 'dashed', DOUBLE: 'double' };

function borderCss(side, edge, scale, dark = false) {
  if (!edge || !Object.hasOwn(borderWidths, edge.style)) return '';
  const pixels = Math.max(edge.style === 'DOUBLE' ? 3 : 1, borderWidths[edge.style] * scale);
  const color = excelBorderColor(edge.color, dark);
  return 'border-' + side + ':' + pixels + 'px ' + (lineStyles[edge.style] || 'solid') + ' ' + color + ';';
}

export function googleCellBorders(cells, { r, c, r2, c2 }, scale, dark = false) {
  const at = (row, col) => cells[addr(row, col)]?.style?.borders;
  const first = at(r, c);
  const upperRight = c2 === c ? first : at(r, c2);
  const lowerLeft = r2 === r ? first : at(r2, c);
  const last = c2 === c ? lowerLeft : r2 === r ? upperRight : at(r2, c2);
  const right = upperRight?.right || last?.right || first?.right;
  const bottom = lowerLeft?.bottom || last?.bottom || first?.bottom;
  // An adjacent cell may already draw this line on its bottom or right edge.
  const top = r === 1 || !at(r - 1, c)?.bottom ? first?.top || upperRight?.top : null;
  const left = c === 1 || !at(r, c - 1)?.right ? first?.left || lowerLeft?.left : null;
  let css = borderCss('right', right, scale, dark) + borderCss('bottom', bottom, scale, dark)
    + borderCss('top', top, scale, dark) + borderCss('left', left, scale, dark);
  if (!right && r === r2 && at(r, c2 + 1)?.left) css += 'border-right:0;';
  if (!bottom && c === c2 && at(r2 + 1, c)?.top) css += 'border-bottom:0;';
  return css;
}
