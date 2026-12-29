<script>
  import {tick} from 'svelte';
  import {listen} from '@tauri-apps/api/event';
  import {DUPLEX_FILTERS, printableTabs, filterTabs, verifySelection, exportDuplexBatch, mergeDuplex, unpackPdfParts, DUPLEX_STOPPED} from '../duplex-print.js';
  import {gsheetExportPdf,beginLocalPdfExport,cancelLocalPdfExport,finishLocalPdfExport,exportLocalPdfSheets,saveDuplexPdf} from '../files.js';
  export let book;
  export let documentId='';
  export let activeSheetId='';
  export let prepare=async()=>{};
  export let isCurrent=()=>true;
  export let onclose=()=>{};
  let dialog, tabs=[], selected=new Set(), filter='all', query='', loading=true, busy=false, cancelRequested=false;
  let phase='', progress='', error='', result=null, savedPath='', localJob='', localStarted=false, cache=new Map();
  $: prepared=printableTabs(tabs,{includeNonNumeric:true});
  $: shown=filterTabs(prepared,filter,query);
  $: chosen=prepared.filter(s=>selected.has(s.id));
  $: if(dialog&&!dialog.open){dialog.showModal();loadTabs();}

  async function loadTabs(){
    loading=true;error='';
    try{
      await prepare();
      const rows=await book.printTabs();
      if(!isCurrent())throw Error('Bảng tính đã thay đổi. Hãy mở lại hộp thoại in.');
      tabs=rows.map(s=>({...s,hidden:s.visible===false}));
      const red=printableTabs(tabs,{includeNonNumeric:true}).filter(s=>s.colorType==='red');
      selected=new Set(red.length?red.map(s=>s.id):tabs.filter(s=>s.id===activeSheetId).map(s=>s.id));
    }catch(e){error=e?.message||String(e);}finally{loading=false;}
  }
  function toggle(id,checked){const next=new Set(selected);if(checked)next.add(id);else next.delete(id);selected=next;result=null;savedPath='';cache=new Map();}
  function chooseShown(checked){const next=new Set(selected);for(const s of shown){if(checked)next.add(s.id);else next.delete(s.id);}selected=next;result=null;savedPath='';cache=new Map();}
  function stop(){cancelRequested=true;phase='Đang dừng; chờ các yêu cầu đang chạy kết thúc…';if(localJob&&localStarted)cancelLocalPdfExport(localJob).catch(()=>{});}
  function ensureRunning(){if(cancelRequested)throw Error(DUPLEX_STOPPED);if(!isCurrent())throw Error('Bảng tính đã thay đổi. Hãy mở lại hộp thoại in.');}
  async function run(){
    if(busy||!chosen.length)return;
    busy=true;cancelRequested=false;error='';result=null;savedPath='';progress='';localStarted=false;cache=new Map();
    const snapshot=chosen.map(s=>({...s}));
    let unlisten=null;
    try{
      phase='Đang kiểm tra dữ liệu…';await prepare();ensureRunning();
      const fresh=await book.printTabs();ensureRunning();
      const checked=verifySelection(snapshot,printableTabs(fresh,{includeNonNumeric:true}),{includeNonNumeric:true});
      const ids=new Set(checked.map(s=>s.id));
      const ordered=printableTabs(fresh,{includeNonNumeric:true}).filter(s=>ids.has(s.id));
      if(ordered.length!==snapshot.length)throw Error('Danh sách sheet đã thay đổi. Hãy chọn lại.');
      phase='Đang xuất PDF từng sheet…';let parts;
      if(book.kind==='google'){
        if(ordered.some(s=>!Number.isInteger(s.gid)))throw Error('Không xác định được mã tab Google Sheets.');
        parts=await exportDuplexBatch(ordered,async tab=>{
          const bytes=await gsheetExportPdf(book.sessionId,tab.gid);
          const total=[...cache.values()].reduce((n,b)=>n+b.length,0)+bytes.length;
          if(total>256*1024*1024)throw Error('Tổng PDF vượt 256 MiB; hãy chia thành nhiều lượt in.');
          return bytes;
        },{concurrency:2,cache,isCancelled:()=>cancelRequested,onProgress:e=>{progress=`${e.done}/${e.total} sheet${e.tab?.name?' · '+e.tab.name:''}`;}});
      }else{
        if(!documentId)throw Error('Không xác định được file Excel. Hãy mở lại tệp.');
        localJob=await beginLocalPdfExport();
        if(cancelRequested){await finishLocalPdfExport(localJob);localJob='';throw Error(DUPLEX_STOPPED);}
        unlisten=await listen('local-duplex-progress',event=>{if(event.payload?.jobId===localJob)progress=`${event.payload.done}/${event.payload.total} sheet · ${event.payload.name}`;});
        if(cancelRequested){await finishLocalPdfExport(localJob);localJob='';throw Error(DUPLEX_STOPPED);}
        localStarted=true;
        const packed=await exportLocalPdfSheets(documentId,localJob,ordered.map(s=>s.name),2);
        localJob='';localStarted=false;
        parts=unpackPdfParts(packed,ordered.map(s=>s.name));
      }
      ensureRunning();
      const after=await book.printTabs();ensureRunning();
      verifySelection(ordered,printableTabs(after,{includeNonNumeric:true}),{includeNonNumeric:true});
      const afterIds=after.filter(s=>ids.has(s.id)).map(s=>s.id);
      if(afterIds.length!==ordered.length||afterIds.some((id,i)=>id!==ordered[i].id))throw Error('Thứ tự sheet đã đổi trong lúc xuất. Hãy chọn và xuất lại.');
      if(parts.reduce((sum,p)=>sum+p.bytes.length,0)>256*1024*1024)throw Error('Tổng PDF vượt 256 MiB; hãy chia thành nhiều lượt in.');
      phase='Đang ghép PDF và chèn trang trắng…';
      const {PDFDocument}=await import('pdf-lib');ensureRunning();
      const merged=await mergeDuplex(parts,PDFDocument,async()=>{await tick();ensureRunning();});
      ensureRunning();result=merged;phase='Đã ghép xong. Chọn nơi lưu PDF.';
    }catch(e){error=e?.message||String(e);phase='';}
    finally{
      unlisten?.();
      if(localJob)await finishLocalPdfExport(localJob).catch(()=>{});
      localJob='';localStarted=false;busy=false;
    }
  }
  async function save(){
    if(!result?.bytes||busy)return;
    busy=true;error='';phase='Đang lưu PDF…';
    try{const path=await saveDuplexPdf(result.bytes);if(path){savedPath=path;result={...result,bytes:null};phase='Đã lưu PDF.';}else phase='Chưa lưu PDF.';}
    catch(e){error=e?.message||String(e);phase='';}finally{busy=false;}
  }
</script>

<dialog bind:this={dialog} class="duplex-dialog" aria-labelledby="duplex-title" on:cancel|preventDefault={()=>{if(!busy)onclose();}}>
  <header><div><h2 id="duplex-title">Xuất PDF in hai mặt</h2><p>Chọn sheet, xuất PDF và chèn trang trắng sau hồ sơ lẻ trang.</p></div><button type="button" aria-label="Đóng" disabled={busy} on:click={onclose}>✕</button></header>
  <p class="hint">{book.kind==='google'?'Google Sheets: hãy đồng bộ trước khi xuất.':'Excel: hãy lưu file trước khi xuất; cần Microsoft Excel trên Windows.'} PDF lấy dữ liệu tại thời điểm xuất; tab không bị đổi màu.</p>
  {#if loading}<p>Đang tải danh sách sheet…</p>{:else}
    <div class="filters"><label>Màu <select bind:value={filter} disabled={busy}>{#each DUPLEX_FILTERS as option}<option value={option.value}>{option.label}</option>{/each}</select></label><label>Tìm <input bind:value={query} disabled={busy} placeholder="Tên sheet"></label><button type="button" disabled={busy||!shown.length} on:click={()=>chooseShown(true)}>Chọn kết quả</button><button type="button" disabled={busy||!shown.length} on:click={()=>chooseShown(false)}>Bỏ chọn kết quả</button></div>
    <p>Đã chọn {chosen.length}/{prepared.length} sheet{chosen.length>500?' · Tối đa 500 sheet mỗi lượt':''}.</p>
    <div class="tabs" aria-label="Chọn sheet cần in">
      {#each shown as sheet (sheet.id)}<label class="sheet"><input type="checkbox" checked={selected.has(sheet.id)} disabled={busy} on:change={e=>toggle(sheet.id,e.currentTarget.checked)}><span class="dot" style={'background:'+(sheet.color||'transparent')}></span><span>{sheet.name}{sheet.hidden?' · ẩn':''}</span></label>{/each}
      {#if !shown.length}<p>Không có sheet phù hợp.</p>{/if}
    </div>
  {/if}
  {#if phase}<p role="status">{phase} {progress}</p>{/if}
  {#if error}<p class="error" role="alert">{error}</p>{/if}
  {#if result}<p>Đã ghép {result.entries.length} hồ sơ · {result.originalPages} trang gốc · {result.blankPages} trang trắng · {result.sheets} tờ khi in hai mặt.</p>{/if}
  {#if savedPath}<p>Đã lưu: {savedPath}. Khi in, chọn A4, in hai mặt và lật cạnh dài.</p>{/if}
  <footer>
    {#if busy}<button type="button" on:click={stop} disabled={cancelRequested||!!result}>Dừng</button>{/if}
    <button type="button" disabled={busy} on:click={onclose}>Đóng</button>
    {#if result?.bytes}<button type="button" class="primary" disabled={busy} on:click={save}>Lưu PDF…</button>{:else}<button type="button" class="primary" disabled={busy||loading||!chosen.length||chosen.length>500} on:click={run}>Xuất PDF</button>{/if}
  </footer>
</dialog>

<style>
  .duplex-dialog{width:min(800px,95vw);max-height:90vh;padding:18px 20px;overflow:auto;border:1px solid #b8c7d5;border-radius:10px}
  header,footer,.filters{display:flex;align-items:center;gap:8px;flex-wrap:wrap}
  header{justify-content:space-between;align-items:flex-start}
  h2{margin:0;font-size:17px;color:#0f172a}
  header p{margin:3px 0 0;font-size:12px;color:#64748b}
  p{line-height:1.4;margin:8px 0}
  .hint{font-size:12px;color:#475569;padding:7px 10px;border-radius:6px;background:#f8fafc;border:1px solid #e2e8f0}
  .filters label{display:flex;align-items:center;gap:6px;font-size:12.5px}
  .filters select,.filters input{height:28px;padding:0 8px}
  .filters input{width:180px}
  .tabs{max-height:40vh;overflow:auto;border:1px solid #cbd5e1;border-radius:7px;padding:6px;background:#fbfcfd}
  .sheet{display:flex;align-items:center;gap:8px;padding:5px 7px;border-radius:5px;cursor:pointer}
  .sheet:hover{background:#edf5fc}
  .dot{width:12px;height:12px;border:1px solid #94a3b8;border-radius:3px;flex:none}
  .error{color:#b91c1c;background:#fef2f2;border:1px solid #fecaca;padding:7px 10px;border-radius:6px;font-size:12.5px}
  footer{justify-content:flex-end;margin-top:14px;padding-top:10px;border-top:1px solid #e2e8f0}
</style>
