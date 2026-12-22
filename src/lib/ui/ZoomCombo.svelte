<script>
  // Ô thu phóng: SelectMenu nhập tự do, chỉ thêm phần đọc và giới hạn phần trăm.
  import SelectMenu from './SelectMenu.svelte';
  import { clampPercent } from './popover.js';

  export let percent = 100;
  export let presets = [25, 50, 75, 100, 125, 150, 200, 300];
  export let min = 10;
  export let max = 500;
  export let ariaLabel = 'Mức thu phóng (%)';
  export let buttonTitle = 'Chọn mức thu phóng';
  export let disabled = false;
  export let open = false;
  export let onchange = () => {};
  export let oncomplete = () => {};
  export let onopen = () => {};

  $: value = (Math.round(Number(percent)) || 100) + '%';
  $: options = presets.map(p => ({ value: p + '%', label: p + '%' }));

  function change(text) {
    const next = clampPercent(text, min, max);
    if (next !== null) onchange(next);
  }
</script>

<SelectMenu editable size="sm" width="76px" align="right" inputmode="decimal" title={buttonTitle}
  {value} {options} {ariaLabel} {disabled} bind:open onchange={change} {oncomplete} {onopen} />
