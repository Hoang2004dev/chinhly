<script>
  /** Nút mở menu thả xuống. arrow: chỉ hiện mũi tên, dùng làm nửa phải của nút tách đôi. */
  import { DropdownMenu } from 'bits-ui';
  import MenuItems from './MenuItems.svelte';
  import { CaretIcon } from './icons.js';
  import { returnFocus } from './popups.js';
  let {
    label, items, icon: Icon = undefined, text = false, arrow = false, caret = true, hint = '', disabled = false,
    pressed = false, align = 'start', class: extra = ''
  } = $props();
  let open = $state(false), trigger = $state(null), picked = false;

  function closeFocus(e) {
    if (!picked) return;
    picked = false;
    e.preventDefault();
    returnFocus(trigger);
  }
</script>

<svelte:window onuiclosepopups={() => (open = false)} onblur={() => (open = false)} />

<DropdownMenu.Root bind:open>
  <DropdownMenu.Trigger bind:ref={trigger} type="button" {disabled} aria-label={label} title={open ? undefined : hint || label}
    class={['ui-btn', extra, { pressed, 'has-text': text }]}>
    {#if Icon && !arrow}<Icon class="ui-icon" aria-hidden="true" />{/if}
    {#if text}<span>{text === true ? label : text}</span>{/if}
    {#if caret || arrow}<CaretIcon class="ui-caret" aria-hidden="true" />{/if}
  </DropdownMenu.Trigger>
  <DropdownMenu.Portal>
    <DropdownMenu.Content class="ui-popup ui-menu" {align} sideOffset={4} collisionPadding={8} preventScroll={false}
      aria-label={label} onCloseAutoFocus={closeFocus}>
      <MenuItems {items} onpick={() => (picked = true)} />
    </DropdownMenu.Content>
  </DropdownMenu.Portal>
</DropdownMenu.Root>
