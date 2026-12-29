<script>
  /** Nút mở bảng nổi (chọn màu, cài đặt…). Nội dung nằm ở cuối body nên không bị khung cắt mất. */
  import { Popover } from 'bits-ui';
  import { CaretIcon } from './icons.js';
  let {
    label, title = label, open = $bindable(false), icon: Icon = undefined, trigger: face = undefined, text = false, caret = false,
    boxed = false, disabled = false, align = 'start', class: extra = '', onopen = () => {}, children
  } = $props();
  $effect(() => { if (disabled) open = false; });
</script>

<svelte:window onuiclosepopups={() => (open = false)} />

<Popover.Root bind:open onOpenChange={next => { if (next) onopen(); }}>
  <Popover.Trigger type="button" {disabled} aria-label={label} title={open ? undefined : title}
    class={['ui-btn', extra, { boxed, 'has-text': text }]}>
    {#if face}{@render face()}{:else if Icon}<Icon class="ui-icon" aria-hidden="true" />{/if}
    {#if text}<span>{text === true ? label : text}</span>{/if}
    {#if caret}<CaretIcon class="ui-caret" aria-hidden="true" />{/if}
  </Popover.Trigger>
  <Popover.Portal>
    <Popover.Content class="ui-popup ui-popover" {align} sideOffset={4} collisionPadding={8} aria-label={label}>
      {@render children()}
    </Popover.Content>
  </Popover.Portal>
</Popover.Root>
