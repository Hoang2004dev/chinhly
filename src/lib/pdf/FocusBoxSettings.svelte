<script>
  import { onMount, onDestroy } from 'svelte';
  import { choose, closeFile } from '../files.js';
  import { turboSettings } from '../pdf-turbo.js';
  import { openPdfDocument, renderPdfCanvas, releasePdfCanvas } from './pdf-document.js';
  import { MAX_FOCUS_BOXES, adjustFocusBox, normalizeFocusBox, normalizeFocusBoxes, resizeFocusBoxes } from './focus-boxes.js';
  import FocusMask from './FocusMask.svelte';
  import FocusBoxPresets from './FocusBoxPresets.svelte';

  export let boxes = [];
  export let initialFile = null;
  export let initialPage = 1;
  export let pdfFast = true;
  export let onsave = () => {};
  export let oncancel = () => {};

  $: speed = turboSettings(navigator.deviceMemory, pdfFast);
  const fields = [['x', 'Từ trái'], ['y', 'Từ trên'], ['width', 'Chiều rộng'], ['height', 'Chiều cao']];
  const corners = [['nw', 'trên trái'], ['ne', 'trên phải'], ['sw', 'dưới trái'], ['se', 'dưới phải']];

  let draft = resizeFocusBoxes(boxes, boxes.length || 1);
  let selected = 0;
  let showMask = false;
  let title;
  let source = null;
  let pageNumber = 1;
  let pageField = 1;
  let opening = false;
  let rendering = false;
  let alive = true;
  let error = '';
  let renderController;
  let preview = null;
  let availableWidth = 0;
  let availableHeight = 0;
  let samplePage;
  let drag;
  let presetDialog;
  let loadedPreset = '';

  $: box = draft[selected];
  $: previewWidth = preview ? Math.min(availableWidth, availableHeight * preview.width / preview.height) : 0;

  onMount(() => {
    title.focus();
    if (initialFile) void loadSample(initialFile, false, initialPage);
  });

  onDestroy(() => {
    alive = false;
    renderController?.abort();
    clearPreview();
    void disposeSample(source);
  });

  async function disposeSample(sample) {
    if (!sample) return;
    await sample.task.destroy().catch(() => {});
    if (sample.owned) await closeFile(sample.file).catch(() => {});
  }

  function clearPreview() {
    drag = null;
    if (preview) releasePdfCanvas(preview.canvas);
    preview = null;
  }

  async function chooseSample() {
    opening = true;
    try {
      const file = await choose('pdf');
      if (file) await loadSample(file, true, 1);
    } catch (issue) {
      if (alive) error = String(issue?.message || issue);
    } finally {
      opening = false;
    }
  }

  async function loadSample(file, owned, number) {
    let opened;
    let installed = false;
    opening = true;
    error = '';
    try {
      if (!alive) return;
      opened = await openPdfDocument(file, {
        speed,
        isCurrent: () => alive,
        onRangeError: (issue, task) => {
          if (alive && source?.task === task) error = 'Không đọc được PDF mẫu: ' + String(issue);
        }
      });
      if (!alive) return;
      const previous = source;
      source = { ...opened, file, owned };
      installed = true;
      const ready = showPage(number);
      void disposeSample(previous);
      await ready;
    } catch (issue) {
      if (alive) error = String(issue?.message || issue);
    } finally {
      if (!installed) {
        await opened?.task.destroy().catch(() => {});
        if (owned) await closeFile(file).catch(() => {});
      }
      opening = false;
    }
  }

  async function showPage(value) {
    if (!source) return;
    const number = Math.max(1, Math.min(source.doc.numPages, Math.trunc(Number(value) || pageNumber)));
    pageField = number;
    pageNumber = number;
    error = '';
    rendering = true;
    renderController?.abort();
    renderController = new AbortController();
    const { signal } = renderController;
    clearPreview();

    let page;
    try {
      page = await source.doc.getPage(number);
      const { width, height } = page.getViewport({ scale: 1 });
      const canvas = await renderPdfCanvas(page, 1200, 0, signal, window.devicePixelRatio || 1, pdfFast);
      if (signal.aborted) {
        releasePdfCanvas(canvas);
        return;
      }
      preview = { width, height, canvas };
    } catch (issue) {
      if (!signal.aborted) error = 'Không hiển thị được trang mẫu: ' + String(issue?.message || issue);
    } finally {
      page?.cleanup();
      if (!signal.aborted) rendering = false;
    }
  }

  function measurePreview(node) {
    const observer = new ResizeObserver(([entry]) => {
      availableWidth = entry.contentRect.width;
      availableHeight = entry.contentRect.height;
    });
    observer.observe(node);
    return { destroy: () => observer.disconnect() };
  }

  function showCanvas(node, canvas) {
    node.replaceChildren(canvas);
    return { update: next => node.replaceChildren(next) };
  }

  function changeCount(input) {
    draft = resizeFocusBoxes(draft, input.valueAsNumber);
    selected = Math.min(selected, draft.length - 1);
    input.value = String(draft.length);
  }

  function applyPreset(preset) {
    draft = normalizeFocusBoxes(preset.boxes);
    selected = 0;
    loadedPreset = preset.name;
  }

  function updateBox(index, next) {
    draft = draft.map((item, i) => i === index ? next : item);
  }

  function setPercent(key, input) {
    const amount = input.valueAsNumber / 100;
    if (Number.isFinite(amount)) {
      updateBox(selected, key === 'x' || key === 'y'
        ? adjustFocusBox(box, 'move', key === 'x' ? amount - box.x : 0, key === 'y' ? amount - box.y : 0)
        : normalizeFocusBox({ ...box, [key]: amount }));
    }
    input.value = percent(draft[selected][key]);
  }

  function percent(value) {
    return String(Math.round(value * 1000) / 10);
  }

  function startDrag(event, handle) {
    if (event.button !== 0 || drag) return;
    const { width, height } = samplePage.getBoundingClientRect();
    if (!width || !height) return;
    event.currentTarget.setPointerCapture(event.pointerId);
    drag = { id: event.pointerId, handle, box, selected, x: event.clientX, y: event.clientY, width, height };
  }

  function moveDrag(event) {
    if (drag?.id !== event.pointerId) return;
    const dx = (event.clientX - drag.x) / drag.width;
    const dy = (event.clientY - drag.y) / drag.height;
    updateBox(drag.selected, adjustFocusBox(drag.box, drag.handle, dx, dy));
  }

  function endDrag(event) {
    if (drag?.id === event.pointerId) drag = null;
  }

  function adjustWithArrows(event, handle) {
    const vector = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[event.key];
    if (!vector || event.altKey || event.ctrlKey || event.metaKey) return;
    event.preventDefault();
    const step = event.shiftKey ? 0.05 : 0.005;
    updateBox(selected, adjustFocusBox(box, handle, vector[0] * step, vector[1] * step));
  }
</script>

<section class="focus-settings" aria-labelledby="focus-settings-title">
  <header class="settings-header">
    <div>
      <button type="button" on:click={() => oncancel()}>‹ Hủy và quay lại</button>
      <h1 id="focus-settings-title" tabindex="-1" bind:this={title}>Thiết lập Focus Box</h1>
    </div>
    <div class="settings-actions">
      <button type="button" aria-haspopup="dialog" on:click={() => presetDialog.open(draft)}>Preset Focus Box</button>
      <button type="button" class="primary" on:click={() => onsave(draft)}>Lưu và quay lại</button>
    </div>
  </header>

  <div class="settings-body">
    <section class="preview" aria-label="Trang PDF mẫu">
      <div class="preview-tools">
        <button type="button" on:click={chooseSample} disabled={opening}>{source ? 'Đổi PDF mẫu…' : 'Chọn PDF mẫu…'}</button>
        {#if source}
          <span class="source-name" title={source.file.name}>{source.file.name}</span>
          <form class="page-tools" on:submit|preventDefault={() => showPage(pageField)}>
            <button type="button" aria-label="Trang mẫu trước" disabled={opening || pageNumber <= 1} on:click={() => showPage(pageNumber - 1)}>‹</button>
            <input aria-label="Số trang mẫu" type="number" min="1" max={source.doc.numPages} bind:value={pageField} disabled={opening} />
            <span>/ {source.doc.numPages}</span>
            <button type="submit" disabled={opening || !pageField}>Đi</button>
            <button type="button" aria-label="Trang mẫu sau" disabled={opening || pageNumber >= source.doc.numPages} on:click={() => showPage(pageNumber + 1)}>›</button>
          </form>
        {/if}
      </div>

      {#if error}<p class="preview-error" role="alert">{error}</p>{/if}
      <div class="preview-area">
        <div class="preview-space" use:measurePreview>
          {#if preview && previewWidth > 0}
            <div class="sample-page" bind:this={samplePage} style:width={previewWidth+'px'} style:aspect-ratio={`${preview.width} / ${preview.height}`}>
              <div class="sample-canvas" use:showCanvas={preview.canvas}></div>
              {#if showMask}<FocusMask rect={box} />{/if}
              <div class="selection" style:left={box.x * 100+'%'} style:top={box.y * 100+'%'}
                style:width={box.width * 100+'%'} style:height={box.height * 100+'%'}>
                <button type="button" class="move-box" aria-label={'Di chuyển Focus Box ' + (selected + 1)}
                  on:pointerdown={event => startDrag(event, 'move')} on:pointermove={moveDrag}
                  on:lostpointercapture={endDrag} on:keydown={event => adjustWithArrows(event, 'move')}>
                  <span aria-hidden="true">{selected + 1}</span>
                </button>
                {#each corners as [handle, label]}
                  <button type="button" class={'corner ' + handle} aria-label={'Đổi kích thước từ góc ' + label}
                    on:pointerdown={event => startDrag(event, handle)} on:pointermove={moveDrag}
                    on:lostpointercapture={endDrag} on:keydown={event => adjustWithArrows(event, handle)}></button>
                {/each}
              </div>
            </div>
          {:else if opening || rendering}
            <p role="status">Đang tải trang PDF mẫu…</p>
          {:else if !source}
            <p>Chọn tệp PDF để canh Focus Box trên trang mẫu.</p>
          {/if}
        </div>
      </div>
    </section>

    <aside class="box-controls" aria-label="Các Focus Box">
      {#if loadedPreset}<p class="preset-notice" role="status">Đã nạp “{loadedPreset}”. Bấm “Lưu và quay lại” để áp dụng.</p>{/if}
      <label class="count-row">
        <span>Số lượng Focus Box</span>
        <input type="number" min="1" max={MAX_FOCUS_BOXES} value={draft.length} on:change={event => changeCount(event.currentTarget)}
          on:keydown={event => { if (event.key === 'Enter') event.currentTarget.blur(); }} />
      </label>
      <div class="box-list" role="group" aria-label="Chọn ô để chỉnh">
        {#each draft as _, index}
          <button type="button" aria-label={'Chỉnh Focus Box ' + (index + 1)} aria-pressed={selected === index}
            on:click={() => { selected = index; }}>{index + 1}</button>
        {/each}
      </div>

      <div class="box-geometry">
        <h2>Focus Box {selected + 1}</h2>
        <p>Kéo thân ô để di chuyển, kéo góc để đổi kích thước. Các số đo tính theo tỷ lệ của trang.</p>
        <div class="geometry-fields">
          {#each fields as [key, label]}
            <label>
              <span>{label} (%)</span>
              <input type="number" min={key === 'width' || key === 'height' ? 1 : 0} max="100" step="0.1" value={percent(box[key])}
                on:change={event => setPercent(key, event.currentTarget)}
                on:keydown={event => { if (event.key === 'Enter') event.currentTarget.blur(); }} />
            </label>
          {/each}
        </div>
        <label class="mask-check"><input type="checkbox" bind:checked={showMask} /> Xem lớp che</label>
      </div>
      <p class="shortcut-hint">Khi bật Focus Box trong khung PDF, nhấn số của ô để chuyển. Với số từ 10 trở lên, gõ liền các chữ số.</p>
    </aside>
  </div>
</section>
<FocusBoxPresets bind:this={presetDialog} onapply={applyPreset} />

<style>
  .focus-settings{position:fixed;inset:0;z-index:70;display:flex;flex-direction:column;background:var(--bg-excel-well);color:var(--text-primary)}
  .settings-header{display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px 16px;padding:12px 16px;background:var(--bg-elevated);border-bottom:1px solid var(--border-bar)}
  .settings-header>div{display:flex;align-items:center;gap:14px}
  .settings-header .settings-actions{gap:6px;margin-left:auto}
  h1{margin:0;font-size:18px}
  h1:focus{outline:none}
  .settings-body{display:grid;grid-template-columns:minmax(0,1fr) 270px;flex:1;min-height:0}
  .preview{display:flex;flex-direction:column;min-width:0;min-height:0}
  .preview-tools{display:flex;align-items:center;flex-wrap:wrap;gap:8px;padding:8px 12px;background:var(--bg-bar-alt);border-bottom:1px solid var(--border-subtle)}
  .source-name{flex:1;min-width:100px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:600;color:var(--text-heading)}
  .page-tools{display:flex;align-items:center;gap:4px}
  .page-tools input{width:55px;text-align:center}
  .preview-area{padding:16px;flex:1;min-height:0}
  .preview-space{width:100%;height:100%;display:grid;place-items:center;color:var(--text-empty)}
  .preview-space p{margin:0;text-align:center}
  .preview-error{margin:0;padding:8px 12px;color:var(--danger-text);background:var(--danger-bg)}
  .sample-page{position:relative;background:#fff;box-shadow:var(--shadow-paper)}
  .sample-canvas{position:absolute;inset:0}
  .selection{position:absolute;outline:2px solid var(--focus-ring)}
  .move-box,.corner{position:absolute;padding:0;touch-action:none;user-select:none}
  .move-box{inset:0;display:grid;place-items:start;background:transparent;border:0;border-radius:0;cursor:move;color:#fff}
  .move-box:hover:enabled,.move-box:active:enabled{background:#2177a61a}
  .move-box span{background:#225b83;border-radius:0 0 4px 0;padding:0 5px;font-size:11px;line-height:16px}
  .corner,.corner:hover:enabled{width:12px;height:12px;background:#fff;border:2px solid #2177a6;border-radius:2px;transform:translate(-50%,-50%)}
  .nw{top:0;left:0;cursor:nwse-resize}.ne{top:0;left:100%;cursor:nesw-resize}
  .sw{top:100%;left:0;cursor:nesw-resize}.se{top:100%;left:100%;cursor:nwse-resize}
  .box-controls{padding:14px;min-height:0;overflow:auto;background:var(--bg-bar);border-left:1px solid var(--border-bar)}
  .preset-notice{margin:0 0 9px;padding:6px 8px;border-radius:4px;background:var(--blue-soft-bg);color:var(--blue-soft-text);overflow-wrap:anywhere}
  .count-row{display:flex;align-items:center;justify-content:space-between;gap:8px;font-weight:600}
  .count-row input{width:66px}
  .box-list{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:5px;max-height:160px;overflow:auto;padding:3px;margin:9px -3px 0}
  .box-list button[aria-pressed="true"]{background:var(--blue-soft-bg);border-color:var(--blue-soft-border);color:var(--blue-soft-text);font-weight:650}
  .box-geometry{margin-top:14px;padding-top:12px;border-top:1px solid var(--border-subtle)}
  h2{margin:0;font-size:15px}
  .box-geometry p,.shortcut-hint{margin:6px 0 10px;font-size:12px;color:var(--text-secondary)}
  .geometry-fields{display:grid;grid-template-columns:1fr 1fr;gap:9px}
  .geometry-fields label{display:grid;gap:3px;min-width:0}
  .geometry-fields input{width:100%}
  .mask-check{display:flex;align-items:center;gap:6px;margin-top:12px}
  .mask-check input{margin:0}
  .shortcut-hint{margin-top:14px}
  @media(max-width:680px){
    .settings-body{grid-template-columns:1fr;grid-template-rows:minmax(240px,1fr) minmax(110px,auto);overflow:auto}
    .box-controls{border-left:0;border-top:1px solid var(--border-bar)}
  }
</style>
