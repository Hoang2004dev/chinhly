<script>
  import {findMissingVolumes,formatMissingVolumes} from '../missing-volumes.js';
  export let sheets=[];
  export let onclose=()=>{};
  let dialog;
  $: report=findMissingVolumes(sheets.filter(s=>s.visible!==false));
  $: missing=formatMissingVolumes(report);
  $: if(dialog&&!dialog.open)dialog.showModal();
</script>

<dialog bind:this={dialog} class="missing-dialog" aria-labelledby="missing-title" on:cancel|preventDefault={onclose}>
  <header><h2 id="missing-title">Kiểm tra số hồ sơ theo tên tab</h2><button type="button" aria-label="Đóng" on:click={onclose}>✕</button></header>
  <p>Đối chiếu các tab đang hiển thị theo số hồ sơ trong tên, từ số 1 đến số lớn nhất.</p>
  {#if report.max===null}
    <p>Không nhận diện được số hồ sơ. Hãy kiểm tra cách đặt tên tab.</p>
  {:else}
    <p>Nhận diện {report.present} số hồ sơ · Số lớn nhất: {report.max.toString()} · Số chưa thấy: {report.count.toString()}</p>
    <div class="missing-list">{missing||'Không phát hiện khoảng trống trong dãy đã kiểm tra.'}</div>
  {/if}
  {#if report.unrecognized.length}
    <p>Không nhận diện được {report.unrecognized.length} tên tab bắt đầu bằng số: {report.unrecognized.join(', ')}</p>
  {/if}
  <p class="hint">Kết quả chỉ dựa trên tên tab hiển thị; tab ẩn, cách đánh số theo từng hộp hoặc hồ sơ chủ ý bỏ số có thể làm kết quả khác thực tế. Cần đối chiếu trước khi kết luận thiếu.</p>
  <footer><button type="button" on:click={onclose}>Đóng</button></footer>
</dialog>

<style>
  .missing-dialog{width:min(680px,94vw);max-height:85vh;padding:18px;overflow:auto}header{display:flex;justify-content:space-between;align-items:center;gap:12px}h2{font-size:18px;margin:0}p{line-height:1.45}.missing-list{padding:12px;border:1px solid currentColor;border-radius:6px;overflow-wrap:anywhere;max-height:35vh;overflow:auto}.hint{font-size:12px;opacity:.8}footer{display:flex;justify-content:flex-end}
</style>
