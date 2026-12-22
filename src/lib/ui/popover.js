/**
 * Shared floating popover and context-menu positioning helpers.
 * Pure geometry functions are separated from DOM lookups for direct unit testing.
 */

export function computeAlignRight(triggerRect, boundsRect, menuWidth, margin = 8) {
  if (!triggerRect || !boundsRect) return false;
  const overflowsRight = triggerRect.left + menuWidth > boundsRect.right - margin;
  const fitsOnLeft = triggerRect.right - menuWidth >= boundsRect.left;
  return overflowsRight && fitsOnLeft;
}

export function shouldAlignRight(triggerEl, containerSelector, menuWidth, margin = 8) {
  if (!triggerEl) return false;
  const triggerRect = triggerEl.getBoundingClientRect();
  const container = containerSelector ? triggerEl.closest(containerSelector) : null;
  const boundsRect = container
    ? container.getBoundingClientRect()
    : { left: 0, right: window.innerWidth };
  return computeAlignRight(triggerRect, boundsRect, menuWidth, margin);
}

export function clampMenuPosition(
  rawX,
  rawY,
  menuWidth,
  menuHeight,
  viewportWidth,
  viewportHeight,
  margin = 6
) {
  const maxX = Math.max(margin, viewportWidth - menuWidth - margin);
  const maxY = Math.max(margin, viewportHeight - menuHeight - margin);
  return {
    x: Math.max(margin, Math.min(rawX, maxX)),
    y: Math.max(margin, Math.min(rawY, maxY))
  };
}

export function clampPercent(value, min = 10, max = 500) {
  const parsed = Number(String(value ?? '').replace(/%/g, '').trim().replace(',', '.'));
  if (!Number.isFinite(parsed) || parsed <= 0) return null;
  return Math.max(min, Math.min(max, Math.round(parsed)));
}

/** Vị trí menu theo tọa độ viewport: ưu tiên mở xuống, lật lên khi phía dưới không đủ chỗ. */
export function placeMenu(trigger, menuWidth, menuHeight, viewportWidth, viewportHeight, { gap = 4, margin = 8, maxHeight = 320 } = {}) {
  const below = viewportHeight - trigger.bottom - gap - margin;
  const above = trigger.top - gap - margin;
  const wanted = Math.min(menuHeight, maxHeight);
  const up = below < wanted && above > below;
  const height = Math.max(0, Math.min(wanted, up ? above : below));
  const left = Math.max(margin, Math.min(trigger.left, viewportWidth - menuWidth - margin));
  return { left, top: up ? trigger.top - gap - height : trigger.bottom + gap, maxHeight: height, up };
}
