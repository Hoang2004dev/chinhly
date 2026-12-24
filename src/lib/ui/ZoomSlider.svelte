<script>
  import { Slider } from 'bits-ui';
  import ToolButton from './ToolButton.svelte';
  import ZoomCombo from './ZoomCombo.svelte';
  import { AddIcon, SubtractIcon } from './icons.js';
  import { ZOOM_MAX, ZOOM_MIN, sliderToZoom, stepZoom, zoomToSlider } from './zoom-scale.js';
  let { percent, presets, disabled = false, onchange, oncomplete = () => {} } = $props();
  const position = $derived(zoomToSlider(percent));
</script>

<div class="zoom" role="group" aria-label="Thu phóng Excel">
  <ToolButton label="Thu nhỏ Excel" icon={SubtractIcon} disabled={disabled || percent <= ZOOM_MIN} onclick={() => onchange(stepZoom(percent, -1))} />
  <!-- Chỉ ghi khi vị trí thật sự đổi: mức 90% từ ô nhập không bị làm tròn theo nấc thanh kéo. -->
  <Slider.Root type="single" class="zoom-track" min={0} max={100} step={1} {disabled}
    bind:value={() => position, next => { if (next !== position) onchange(sliderToZoom(next)); }}>
    <span class="rail"></span><span class="middle"></span>
    <Slider.Thumb index={0} class="zoom-thumb" aria-label="Thu phóng Excel" aria-valuetext={percent + '%'} />
  </Slider.Root>
  <ToolButton label="Phóng to Excel" icon={AddIcon} disabled={disabled || percent >= ZOOM_MAX} onclick={() => onchange(stepZoom(percent, 1))} />
  <ZoomCombo {percent} {presets} min={ZOOM_MIN} max={ZOOM_MAX} {disabled} ariaLabel="Mức thu phóng Excel (%)" {onchange} {oncomplete} />
</div>

<style>
  .zoom{display:flex;align-items:center;gap:3px;flex:none;--ui-control:22px;--ui-icon:14px}
  .zoom :global(.ui-select){height:22px}
  .zoom :global(.zoom-track){position:relative;display:flex;align-items:center;width:120px;height:20px;touch-action:none;cursor:pointer}
  .rail{position:absolute;inset:8.5px 0;height:3px;border-radius:999px;background:var(--ui-border-strong)}
  .middle{position:absolute;left:50%;top:6px;width:1px;height:8px;background:var(--ui-muted)}
  .zoom :global(.zoom-thumb){display:block;width:12px;height:12px;border:1.5px solid var(--ui-accent);border-radius:50%;background:var(--ui-surface);box-shadow:0 1px 2px #0f172a24;cursor:pointer}
  .zoom :global(.zoom-thumb:hover),.zoom :global(.zoom-thumb[data-active]){border-color:var(--ui-accent-hover);background:var(--ui-accent-soft)}
  .zoom :global([data-disabled]){opacity:.5;cursor:default}
</style>
