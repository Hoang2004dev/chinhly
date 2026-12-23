/** Số dòng sau khi tự ngắt dòng theo độ rộng. `measure(text)` trả về pixel. */
export function wrappedLines(text, width, measure, wrap = true) {
  let lines = 0;
  for (const line of String(text).split('\n')) {
    lines++;
    if (!wrap) continue;
    let current = 0;
    for (const word of line.split(/(\s+)/)) {
      const w = measure(word);
      if (current > 0 && current + w > width) { lines++; current = 0; }
      if (w > width) {
        const over = Math.ceil(w / width) - 1;
        lines += over;
        current = w - over * width;
      } else current += w;
    }
  }
  return lines;
}

export const MAX_ROW_PX = 545;
export const rowPixels = (lines, fontPx) => Math.min(MAX_ROW_PX, Math.ceil(lines * fontPx * 1.22 + 5));
