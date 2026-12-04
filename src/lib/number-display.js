/** Display integer-valued numeric cells without a redundant decimal suffix.
 * Only called for OOXML numeric cells; text, formulas and stored XML are not rewritten.
 */
export function plainNumberDisplay(value) {
  // Use string operations, not a Number round trip (large IDs can lose precision).
  return String(value).replace(/^([+-]?\d+)\.0+$/, '$1');
}
export function decimalDisplay(value, format) {
  const num = Number(value);
  const digits = Math.min(20, format.match(/\.([0#]+)/)?.[1].length || 0);
  // Only suppress decimals if the source itself represents an exact integer.
  // Do not suppress 1.0 if a noninteger was rounded to that display by its format.
  if (/^[+-]?\d+(?:\.0+)?$/.test(String(value))) {
    const exact = plainNumberDisplay(value).replace(/^\+/, '').replace(/^(-?)0+(?=\d)/, '$1');
    return format.includes(',') ? exact.replace(/\B(?=(\d{3})+(?!\d))/g, ',') : exact;
  }
  return num.toLocaleString('en-US', {
    useGrouping: format.includes(','), minimumFractionDigits: digits, maximumFractionDigits: digits
  });
}
