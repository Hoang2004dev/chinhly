export const THEME_LIGHT = 'light';
export const THEME_DARK = 'dark';
export const VIEW_PREFS_KEY = 'doi-chieu.view.v5';

const HEX_COLOR_RE = /^#[0-9a-f]{6}$/i;

export function normalizeHex(value) {
  return typeof value === 'string' && HEX_COLOR_RE.test(value) ? value : '';
}

export function normalizeTheme(value) {
  return value === THEME_DARK ? THEME_DARK : THEME_LIGHT;
}

export function readStoredTheme(storage = globalThis.localStorage) {
  if (!storage) return THEME_LIGHT;
  try {
    const raw = storage.getItem(VIEW_PREFS_KEY);
    if (!raw) return THEME_LIGHT;
    const parsed = JSON.parse(raw);
    return normalizeTheme(parsed?.theme);
  } catch {
    return THEME_LIGHT;
  }
}

export function applyDocumentTheme(theme, doc = globalThis.document) {
  const next = normalizeTheme(theme);
  if (!doc?.documentElement) return next;
  doc.documentElement.dataset.theme = next;
  doc.documentElement.style.colorScheme = next;
  const meta = doc.querySelector?.('meta[name="color-scheme"]');
  if (meta) meta.setAttribute('content', next);
  return next;
}

export function hexLuminance(hexColor) {
  const hex = normalizeHex(hexColor);
  if (!hex) return 0;
  const r = parseInt(hex.slice(1, 3), 16) / 255;
  const g = parseInt(hex.slice(3, 5), 16) / 255;
  const b = parseInt(hex.slice(5, 7), 16) / 255;
  return 0.299 * r + 0.587 * g + 0.114 * b;
}

function liftDarkInk(hexColor) {
  const r = parseInt(hexColor.slice(1, 3), 16);
  const g = parseInt(hexColor.slice(3, 5), 16);
  const b = parseInt(hexColor.slice(5, 7), 16);
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  if (max - min < 20) return 'var(--sheet-text)';
  // Boost dark chromatic ink (e.g. #002060, #800000, #003300) onto the dark grid canvas.
  const mix = c => Math.round(c + (235 - c) * 0.58);
  return '#' + [mix(r), mix(g), mix(b)].map(v => v.toString(16).padStart(2, '0')).join('');
}

function isPaperWhite(hexColor) {
  return hexColor.toUpperCase() === '#FFFFFF';
}

export function excelCellPresentation(cellStyle = {}, defaults = {}, hasText = false, dark = false) {
  const cellFill = normalizeHex(cellStyle?.fill);
  const defaultFill = normalizeHex(defaults?.fill);
  const rawTextColor = normalizeHex(cellStyle?.color) || normalizeHex(defaults?.color);

  if (!dark) {
    const background = cellFill || (hasText ? defaultFill || 'white' : 'transparent');
    const color = rawTextColor || '#222e3c';
    return { background, color };
  }

  const effectiveCellFill = cellFill && !isPaperWhite(cellFill) ? cellFill : '';
  const effectiveDefaultFill = defaultFill && hexLuminance(defaultFill) <= 0.92 ? defaultFill : '';
  const explicitFill = effectiveCellFill || (hasText ? effectiveDefaultFill : '');

  if (explicitFill) {
    const bgLum = hexLuminance(explicitFill);
    if (bgLum >= 0.45) {
      const color = rawTextColor && hexLuminance(rawTextColor) <= 0.72 ? rawTextColor : '#1b2735';
      return { background: explicitFill, color };
    }
    const color = !rawTextColor
      ? '#eef4fa'
      : hexLuminance(rawTextColor) < 0.28
        ? liftDarkInk(rawTextColor)
        : rawTextColor;
    return { background: explicitFill, color };
  }

  const background = hasText ? 'var(--sheet-cell-bg)' : 'transparent';
  const color = !rawTextColor
    ? 'var(--sheet-text)'
    : hexLuminance(rawTextColor) < 0.28
      ? liftDarkInk(rawTextColor)
      : rawTextColor;
  return { background, color };
}

export function excelBorderColor(rawColor, dark = false) {
  const color = normalizeHex(rawColor) || '#000000';
  if (!dark) return color;
  return hexLuminance(color) < 0.25 ? '#6d8094' : color;
}

export function displayTabColor(color, dark = false) {
  if (!color) return 'transparent';
  if (dark && /^#000000$/i.test(String(color).trim())) return 'var(--tab-mark-black)';
  return color;
}
