/** Thanh kéo zoom kiểu Office: 100% nằm giữa, nửa trái 25–100%, nửa phải 100–500%. */
export const ZOOM_MIN = 25;
export const ZOOM_MAX = 500;
const clamp = (n, min, max) => Math.max(min, Math.min(max, n));

export function zoomToSlider(percent) {
  const p = clamp(Number(percent) || 100, ZOOM_MIN, ZOOM_MAX);
  return Math.round(p <= 100 ? (p - ZOOM_MIN) / 1.5 : 50 + (p - 100) / 8);
}
export function sliderToZoom(position) {
  const v = clamp(Number(position) || 0, 0, 100);
  return Math.round(v <= 50 ? ZOOM_MIN + v * 1.5 : 100 + (v - 50) * 8);
}
/** Nút − / +: tới bội số 10 kế tiếp. */
export function stepZoom(percent, direction) {
  const next = direction > 0 ? Math.floor(percent / 10) * 10 + 10 : Math.ceil(percent / 10) * 10 - 10;
  return clamp(next, ZOOM_MIN, ZOOM_MAX);
}
