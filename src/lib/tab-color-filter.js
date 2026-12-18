// White and an unset tab color are displayed together as the default color.
export function tabColorKey(color) {
  const hex = String(color || '').trim().toUpperCase();
  return !hex || hex === '#FFFFFF' ? '' : hex;
}

export function tabColorLabel(color) {
  if (!color) return 'Trắng / không màu';
  const match = /^#([\dA-F]{2})([\dA-F]{2})([\dA-F]{2})$/.exec(color);
  if (!match) return color;
  const [r,g,b] = match.slice(1).map(n => parseInt(n,16));
  const name = r <= 18 && g <= 18 && b <= 18 ? 'Đen' :
    r >= 200 && g >= 180 && b <= 140 ? 'Vàng' : 'Màu khác';
  return name + ' ' + color;
}
