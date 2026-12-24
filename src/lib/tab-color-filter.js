// White and an unset tab color are displayed together as the default color.
export function tabColorKey(color) {
  const hex = String(color || '').trim().toUpperCase();
  return !hex || hex === '#FFFFFF' ? '' : hex;
}

export function tabColorName(color) {
  const key = tabColorKey(color);
  if (!key) return 'Không màu';
  const match = /^#([\dA-F]{2})([\dA-F]{2})([\dA-F]{2})$/.exec(key);
  if (!match) return key;
  const [r, g, b] = match.slice(1).map((n) => parseInt(n, 16));
  if (r <= 25 && g <= 25 && b <= 25) return 'Đen';
  if (r >= 242 && g >= 242 && b >= 242) return 'Trắng';
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const delta = max - min;
  if (delta <= 22) return 'Xám';
  let h = 0;
  if (max === r) h = ((g - b) / delta) % 6;
  else if (max === g) h = (b - r) / delta + 2;
  else h = (r - g) / delta + 4;
  h = Math.round(h * 60);
  if (h < 0) h += 360;
  if (h < 18 || h >= 342) return 'Đỏ';
  if (h < 42) return 'Cam';
  if (h < 68) return 'Vàng';
  if (h < 165) return 'Xanh lá';
  if (h < 200) return 'Xanh ngọc';
  if (h < 258) return 'Xanh dương';
  if (h < 305) return 'Tím';
  return 'Hồng';
}

export function tabColorLabel(color) {
  const key = tabColorKey(color);
  if (!key) return 'Trắng / không màu';
  return tabColorName(key) + ' ' + key;
}
