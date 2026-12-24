<script>
  /** Nút thanh công cụ: icon Fluent, tooltip kèm phím tắt. Nút tắt dùng title để vẫn đọc được lý do. */
  import { Tooltip } from 'bits-ui';
  let {
    label, icon: Icon = undefined, text = false, shortcut = '', hint = '', disabled = false, pressed = undefined,
    boxed = false, class: extra = '', ref = $bindable(null), children = undefined, ...rest
  } = $props();
</script>

<Tooltip.Root {disabled}>
  <Tooltip.Trigger {disabled} bind:ref {...rest}>
    {#snippet child({ props })}
      <button {...props} type="button" class={['ui-btn', extra, { boxed, pressed, 'has-text': text || children }]} {disabled}
        aria-label={label} aria-pressed={pressed} title={disabled ? hint || label : undefined}>
        {#if Icon}<Icon class="ui-icon" aria-hidden="true" />{/if}
        {#if children}{@render children()}{:else if text}<span>{text === true ? label : text}</span>{/if}
      </button>
    {/snippet}
  </Tooltip.Trigger>
  <Tooltip.Portal>
    <Tooltip.Content class="ui-tip" side="bottom" sideOffset={5} collisionPadding={8}>
      <b>{label}</b>{#if shortcut}<kbd>{shortcut}</kbd>{/if}{#if hint}<span>{hint}</span>{/if}
    </Tooltip.Content>
  </Tooltip.Portal>
</Tooltip.Root>
