/** Đóng mọi menu/popover đang mở, ví dụ trước khi phím tắt mở hộp thoại. */
export const CLOSE_POPUPS = 'uiclosepopups';
export function closePopups() { window.dispatchEvent(new Event(CLOSE_POPUPS)); }

/** Menu đóng sau khi chọn lệnh: trả focus về nút mở, trừ khi lệnh đã tự đặt focus nơi khác. */
export function returnFocus(target) {
  const active = document.activeElement;
  if (!active || active === document.body || active.closest('.ui-popup')) target?.focus?.({ preventScroll: true });
}
