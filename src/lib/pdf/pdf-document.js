import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url';
import { readRange } from '../files.js';
import { rasterScale, readPdfBytes } from '../pdf-turbo.js';

export async function openPdfDocument(file, { speed, isCurrent, onRangeError = () => {} }) {
  let task;
  let alive = true;
  let rejectRange;
  const rangeFailure = new Promise((_, reject) => { rejectRange = reject; });
  rangeFailure.catch(() => {});
  const read = (begin, end, check) => readPdfBytes(
    (start, stop) => readRange(file.id, start, stop), begin, end, { alive: check, block: speed.readBlock }
  );

  try {
    if (!file.size) throw new Error('PDF trống.');
    const fullRead = file.size <= speed.fullReadBytes;
    const [pdfjs, data] = await Promise.all([
      import('pdfjs-dist/legacy/build/pdf.mjs'),
      read(0, fullRead ? file.size : Math.min(file.size, speed.chunk), isCurrent)
    ]);
    if (!isCurrent()) throw new Error('Lượt mở PDF đã thay đổi.');
    pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
    const assets = new URL('./pdf-assets/', document.baseURI).href;
    const options = {
      isEvalSupported: false,
      enableHWA: speed.hwa === true,
      cMapUrl: assets + 'cmaps/',
      cMapPacked: true,
      wasmUrl: assets + 'wasm/',
      standardFontDataUrl: assets + 'standard_fonts/',
      iccUrl: assets + 'iccs/'
    };
    if (fullRead) {
      task = pdfjs.getDocument({ ...options, data });
    } else {
      const range = new pdfjs.PDFDataRangeTransport(file.size, data, true, file.name);
      range.abort = () => { alive = false; };
      range.requestDataRange = (begin, end) => {
        read(begin, end, () => alive).then(bytes => {
          if (alive) range.onDataRange(begin, bytes);
        }).catch(error => {
          if (!alive) return;
          alive = false;
          rejectRange(error);
          onRangeError(error, task);
          task.destroy().catch(() => {});
        });
      };
      task = pdfjs.getDocument({ ...options, range, rangeChunkSize: speed.chunk, disableAutoFetch: true, disableStream: true });
    }
    const doc = await Promise.race([task.promise, rangeFailure]);
    const page = await Promise.race([doc.getPage(1), rangeFailure]);
    if (!isCurrent()) throw new Error('Lượt mở PDF đã thay đổi.');
    const { width, height } = page.getViewport({ scale: 1 });
    return { doc, task, first: { width, height } };
  } catch (error) {
    await task?.destroy().catch(() => {});
    throw new Error(error?.name === 'PasswordException' ? 'PDF có mật khẩu. Hãy mở bản đã giải mã.' : String(error?.message || error));
  }
}

export function releasePdfCanvas(canvas) {
  canvas.width = 0;
  canvas.height = 0;
}

export async function renderPdfCanvas(page, width, rotation, signal, dpr = window.devicePixelRatio || 1, fast = false) {
  signal.throwIfAborted();
  const angle = (page.rotate + rotation) % 360;
  const original = page.getViewport({ scale: 1, rotation: angle });
  const height = width * original.height / original.width;
  const device = rasterScale(width, height, dpr, fast);
  const viewport = page.getViewport({ scale: Math.max(0.01, width / original.width * device), rotation: angle });
  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);
  canvas.style.cssText = 'width:100%;height:100%;display:block';
  const canvasContext = fast ? canvas.getContext('2d', { alpha: false, willReadFrequently: false }) : null;
  if (canvasContext) canvasContext.imageSmoothingQuality = 'low';
  let render;
  const cancel = () => render.cancel();
  try {
    render = page.render(canvasContext ? { canvas, canvasContext, viewport } : { canvas, viewport });
    signal.addEventListener('abort', cancel, { once: true });
    await render.promise;
    signal.throwIfAborted();
    return canvas;
  } catch (error) {
    releasePdfCanvas(canvas);
    throw error;
  } finally {
    signal.removeEventListener('abort', cancel);
  }
}
