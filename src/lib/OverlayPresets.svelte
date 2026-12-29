<script>
  import {tick} from 'svelte';
  import {addPreset,loadPresets,savePresets,nextPresetName,overlayPosition} from './overlay-presets.js';
  export let onapply=()=>true, onmessage=()=>{};
  let dialog,nameInput,presets=[],name='',snapshot={},issue='',notice='',pendingDelete='';
  export async function open(settings){
    snapshot=overlayPosition(settings);issue='';notice='';pendingDelete='';
    try{presets=loadPresets(localStorage);}catch{issue='Không đọc được danh sách vị trí đã lưu trên máy.';return onmessage(issue);}
    name=nextPresetName(presets);
    if(!dialog.open)dialog.showModal();
    await tick();nameInput?.focus();nameInput?.select();
  }
  function persist(next){
    try{savePresets(localStorage,next);presets=next;issue='';return true;}
    catch{issue='Không lưu được trên máy. Danh sách vị trí đã lưu chưa thay đổi.';return false;}
  }
  function save(){
    issue='';notice='';
    try{
      const label=name.trim(),next=addPreset(presets,name,snapshot);
      if(!persist(next))return;
      notice='Đã lưu “'+label+'”.';onmessage(notice);
      name=nextPresetName(presets);nameInput?.focus();nameInput?.select();
    }catch(e){issue=e.message;}
  }
  function apply(preset){
    const saved=onapply(overlayPosition(preset.layout));
    onmessage('Đã dùng lại vị trí “'+preset.name+'”.'+(saved===false?' Không lưu được cài đặt hiện tại trên máy.':''));
    dialog.close();
  }
  function remove(preset){
    if(persist(presets.filter(p=>p.id!==preset.id))){
      pendingDelete='';notice='Đã xóa “'+preset.name+'”.';
    }
  }
  function savedTime(value){
    return value?new Date(value).toLocaleString('vi-VN',{timeZone:'Asia/Ho_Chi_Minh'}):'';
  }
</script>

<dialog bind:this={dialog} class="position-presets" aria-labelledby="position-presets-title">
  <h2 id="position-presets-title">Vị trí chữ nổi đã lưu</h2>
  <p>Lưu nhiều bộ vị trí theo tên và dùng lại trên tài liệu khác. Mỗi bộ gồm vị trí từng cột, vị trí mặc định và kiểu neo.</p>
  <form class="save-position" on:submit|preventDefault={save}>
    <label for="position-preset-name">Tên bộ vị trí mới</label>
    <div><input id="position-preset-name" bind:this={nameInput} bind:value={name} maxlength="80" required placeholder="Ví dụ: Mục lục khổ A4"/>
      <button type="submit" class="primary">Lưu vị trí hiện tại</button></div>
  </form>
  <p class="hint">Dùng lại chỉ đổi vị trí chữ nổi; giữ cột, hàng đầu, màu và cỡ chữ đang dùng.</p>
  {#if issue}<p class="error" role="alert">{issue}</p>{/if}
  {#if notice}<p class="notice" role="status">{notice}</p>{/if}
  <div class="preset-list" aria-label="Danh sách vị trí đã lưu">
    {#each presets as preset (preset.id)}
      <article>
        <div class="preset-info"><strong title={preset.name}>{preset.name}</strong>
          <small>{preset.layout.anchor==='screen'?'Cố định màn hình':'Theo trang'} · {Object.keys(preset.layout.positions).length} cột đã đặt vị trí{preset.savedAt?' · '+savedTime(preset.savedAt):''}</small></div>
        <div class="preset-actions">
          {#if pendingDelete===preset.id}
            <span>Xóa bộ vị trí này?</span><button type="button" on:click={()=>remove(preset)}>Xác nhận xóa</button><button type="button" on:click={()=>pendingDelete=''}>Hủy</button>
          {:else}
            <button type="button" class="primary" aria-label={'Dùng lại '+preset.name} on:click={()=>apply(preset)}>Dùng lại</button>
            <button type="button" aria-label={'Xóa '+preset.name} on:click={()=>{pendingDelete=preset.id;notice='';issue=''}}>Xóa</button>
          {/if}
        </div>
      </article>
    {:else}<p class="empty">Chưa có vị trí đã lưu. Đặt tên và nhấn “Lưu vị trí hiện tại” để tạo bộ đầu tiên.</p>{/each}
  </div>
  <p class="hint">Các bộ vị trí được lưu trên máy và giữ lại khi mở lại ứng dụng.</p>
  <div class="close"><button type="button" on:click={()=>dialog.close()}>Đóng</button></div>
</dialog>

<style>
  dialog{width:min(680px,94vw);max-width:94vw;max-height:90dvh;overflow:auto;padding:20px}
  h2{font-size:var(--fs-title);margin:0 0 9px}p{margin:8px 0}
  .save-position{display:block;margin:16px 0 8px}.save-position label{display:block;font-weight:600;margin-bottom:5px}
  .save-position>div{display:flex;gap:8px}.save-position input{flex:1;min-width:0;padding:6px 8px}
  .hint,small{color:var(--ui-muted);font-size:var(--fs)}.preset-list{margin:12px 0;border-top:1px solid var(--ui-border)}
  article{display:flex;align-items:center;flex-wrap:wrap;gap:10px;padding:12px 0;border-bottom:1px solid var(--ui-border)}
  .preset-info{flex:1 1 240px;min-width:0}.preset-info strong{display:block;overflow-wrap:anywhere}.preset-info small{display:block;margin-top:3px}
  .preset-actions{display:flex;gap:6px;align-items:center;flex-wrap:wrap}.preset-actions span{font-size:var(--fs)}
  .error{color:var(--ui-danger)}.notice{color:var(--ui-success)}.empty{padding:14px 0;color:var(--ui-muted)}.close{display:flex;justify-content:flex-end;margin-top:14px}
  @media(max-width:480px){.save-position>div{flex-direction:column}}
</style>
