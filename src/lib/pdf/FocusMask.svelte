<script>
  export let rect;
</script>

<div class="mask" aria-hidden="true"
  style:grid-template-columns={`${rect.x * 100}% ${rect.width * 100}% 1fr`}
  style:grid-template-rows={`${rect.y * 100}% ${rect.height * 100}% 1fr`}>
  <div class="top"></div>
  <div class="left"></div>
  <div class="right"></div>
  <div class="bottom"></div>
</div>

<style>
  .mask{position:absolute;inset:0;display:grid;pointer-events:none;overflow:hidden}
  .mask div{background:var(--focus-mask-bg, #30373d)}
  .top{grid-area:1 / 1 / 2 / 4}
  .left{grid-area:2 / 1 / 3 / 2}
  .right{grid-area:2 / 3 / 3 / 4}
  .bottom{grid-area:3 / 1 / 4 / 4}
</style>
