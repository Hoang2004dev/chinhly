// Google stores native dates as serial numbers. Keep the serial as the model's
// raw value, but use the displayed date as the editor's unchanged baseline.
export function cellEditValue(cell, liveSync) {
  if (
    liveSync &&
    cell?.dateValue &&
    !cell.formula &&
    /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(String(cell.text ?? ''))
  ) {
    return String(cell.text);
  }
  return String(cell?.raw ?? '');
}
