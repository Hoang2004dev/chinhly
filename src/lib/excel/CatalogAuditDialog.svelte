<script>
  import { tick } from 'svelte';
  import {
    AUDIT_COLUMN_OPTIONS,
    AUDIT_RED,
    auditCatalogSheet,
    buildAuditHighlightChanges,
    clearSttErrorsFromAuditResult,
    isSkippedCatalogSheet,
    parseCatalogReference,
    selectCatalogSheetRange
  } from '../catalog-audit.js';
  import { isCatalogCodeTab } from '../catalog-format-plan.js';
  import {detailedReview} from '../catalog-detailed-review.js';
  import {selectAuditTargets} from '../audit-targets.js';
  import {DUPLEX_FILTERS} from '../duplex-print.js';
  import {
    buildAuditIssueReport,
    formatIssueReportCsv,
    formatIssueReportText
  } from '../issue-report.js';
  import {
    applyIgnoredIssuesToResult,
    clearIgnoredAuditIssues,
    ignoreAuditIssue,
    loadIgnoredAuditIssues,
    unignoreAuditIssue
  } from '../catalog-audit-ignore.js';

  export let open = false;
  export let initialQuick = false;
  export let documentKey = '';
  export let sheets = [];
  export let activeSheetId = '';
  export let activeSheetName = '';
  export let editDisabled = false;
  export let isLiveSync = false;

  export let onreadsheet = async () => null;
  export let onjump = async () => {};
  export let onhighlight = async () => {};
  export let oncommenterrors = async () => ({});
  export let onrenumberstt = async () => ({ updatedSheetCount: 0, updatedCellCount: 0, processedIds: [], warnings: [] });
  export let oncolumnvisibility = async () => ({ updatedSheetCount: 0, updatedColumnCount: 0, updatedSheets: [], warnings: [] });
  export let onclearfills = async () => ({ updatedSheetCount: 0, clearedCellCount: 0, warnings: [] });
  export let onclose = () => {};

  let dialog;
  let scope = 'current';
  let startSheetId = '';
  let endSheetId = '';
  let selectedColumns = [];
  let detailedMode = false;
  let docType = 'auto';
  let lastCatalogRefMap = null;
  let rescanningId = '';
  let selectedTabIds=new Set(),sheetQuery='',filterColor='all';
  let filter = 'all';
  let query = '';
  let scanning = false;
  let applying = false;
  let renumbering = false;
  let commenting = false;
  let cancelRequested = false;
  let progressText = '';
  let scanProgress = { current: 0, total: 0, pct: 0, sheetName: '' };
  let errorText = '';
  let actionMessage = '';
  let markTabRed = false;
  let includeWarnings = false;
  let confirmMultiHighlight = false;
  let confirmRenumberStt = false;
  let colsPanelOpen = false;
  let colsBusy = false;
  let colHideG = true;
  let colHideH = true;
  let colScopeMode = 'all_code';
  let clearFillPanelOpen = false;
  let clearingFills = false;
  let clearFillMode = 'red';
  let clearFillScopeMode = 'all_code';
  let confirmClearAllFills = false;
  let results = [];
  let hasScanned = false;
  let collapsedSheets = new Set();
  let ignoreMap = new Map();

  $: if (dialog) {
    if (open && !dialog.open) {
      ignoreMap = loadIgnoredAuditIssues(documentKey);
      dialog.showModal();
      if(initialQuick){scope='current';selectedColumns=['A','B','C','F'];tick().then(()=>runScan());}
    } else if (!open && dialog.open) {
      dialog.close();
    }
  }

  $: if (documentKey !== undefined) {
    ignoreMap = loadIgnoredAuditIssues(documentKey);
  }

  function findCatalogSheet(sheetList) {
    return (sheetList || []).find((s) =>
      /^(DM|DANH MỤC|DANH_MUC)$/iu.test(String(s.name || '').trim())
    );
  }

  function foldedQuery(s) {
    return String(s || '')
      .toLocaleLowerCase('vi')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd');
  }

  function toggleCollapse(id) {
    const next = new Set(collapsedSheets);
    if (next.has(id)) next.delete(id);
    else next.add(id);
    collapsedSheets = next;
  }

  $: allFilteredCollapsed =
    filteredResults.length > 0 && filteredResults.every((r) => collapsedSheets.has(r.sheetId));

  function toggleCollapseAll() {
    if (allFilteredCollapsed) {
      collapsedSheets = new Set();
    } else {
      collapsedSheets = new Set(filteredResults.map((r) => r.sheetId));
    }
  }

  function issueMatchesFilter(it, res) {
    if (filter === 'year' && it.category !== 'Sai năm') return false;
    if (filter === 'critical' && it.severity !== 'critical') return false;
    if (filter === 'resubmit' && !res.activeNeedsResubmit) return false;
    if (!query.trim()) return true;
    const q = foldedQuery(query.trim());
    return (
      foldedQuery(res.sheetName).includes(q) ||
      foldedQuery(it.address).includes(q) ||
      foldedQuery(it.category).includes(q) ||
      foldedQuery(it.message).includes(q) ||
      foldedQuery(it.sample).includes(q)
    );
  }

  $: annotatedResults = results.map((r) => (r.skipped ? r : applyIgnoredIssuesToResult(r, ignoreMap)));
  $: scannedCount = annotatedResults.filter((r) => !r.skipped).length;
  $: errorSheets = annotatedResults.filter((r) => !r.skipped && r.activeIssues.length > 0);
  $: ignoredSheets = annotatedResults.filter((r) => !r.skipped && r.ignoredIssues.length > 0);
  $: resubmitCount = errorSheets.filter((r) => r.activeNeedsResubmit).length;
  $: totalIssues = errorSheets.reduce((sum, r) => sum + r.activeIssues.length, 0);
  $: ignoredCount = ignoredSheets.reduce((sum, r) => sum + r.ignoredIssues.length, 0);
  $: savedIgnoreTotal = ignoreMap.size;
  $: yearErrorCount = errorSheets.reduce(
    (sum, r) => sum + r.activeIssues.filter((i) => i.category === 'Sai năm').length,
    0
  );
  $: criticalCount = errorSheets.reduce(
    (sum, r) => sum + r.activeIssues.filter((i) => i.severity === 'critical').length,
    0
  );

  $: filteredResults = (filter === 'ignored' ? ignoredSheets : errorSheets)
    .map((res) => {
      if (filter === 'resubmit' && !res.activeNeedsResubmit) return null;
      const source = filter === 'ignored' ? res.ignoredIssues : res.activeIssues;
      const matched = source.filter((it) => issueMatchesFilter(it, res));
      if (!matched.length) return null;
      return { ...res, visibleIssues: matched };
    })
    .filter(Boolean);

  $: highlightTargets = errorSheets
    .map((res) => ({
      sheetId: res.sheetId,
      sheetName: res.sheetName,
      changes: buildAuditHighlightChanges(
        { ...res, issues: res.activeIssues },
        {
          includeWarnings,
          fill: AUDIT_RED,
          color: '#000000'
        }
      )
    }))
    .filter((t) => t.changes.length > 0);

  $: totalHighlightCells = highlightTargets.reduce((sum, t) => sum + t.changes.length, 0);

  async function commentRedErrors() {
    if(scanning || applying || renumbering || commenting || colsBusy || editDisabled)return;
    commenting=true;errorText='';actionMessage='';
    try {
      const targets=errorSheets.map(s=>({sheetId:s.sheetId,sheetName:s.sheetName,issues:s.activeIssues.filter(i=>i.severity==='critical'||i.severity==='error')}));
      const result=await oncommenterrors(targets, p=>{progressText=`Đang thêm nhận xét ${p.current}/${p.total}…`;});
      actionMessage=`Đã thêm ${result.created} nhận xét; bỏ qua ${result.skipped} ô không đỏ hoặc đã có nhận xét giống nhau.`;
    } catch(e){errorText=String(e?.message||e);}
    finally{commenting=false;progressText='';}
  }

  $: catalogSheets = (sheets || []).filter((s) => !isSkippedCatalogSheet(s.name));
  $: codeCatalogSheets = (sheets || []).filter((s) => s && s.visible !== false && isCatalogCodeTab(s.name));
  $: columnScopeTargets = (() => {
    try {
      return selectAuditTargets(sheets, {
        scope,
        activeSheetId,
        startSheetId,
        endSheetId,
        selectedIds: [...selectedTabIds],
        color: filterColor
      });
    } catch {
      return [];
    }
  })();
  $: columnTargets = colScopeMode === 'audit_scope' ? columnScopeTargets : codeCatalogSheets;
  $: clearFillTargets = clearFillScopeMode === 'audit_scope' ? columnScopeTargets : codeCatalogSheets;
  $: chosenCols = [...(colHideG ? [7] : []), ...(colHideH ? [8] : [])];
  $: chosenColsLabel = [...(colHideG ? ['G'] : []), ...(colHideH ? ['H'] : [])].join(', ');
  $: if (catalogSheets.length) {
    if (!startSheetId || !catalogSheets.some((s) => s.id === startSheetId)) {
      startSheetId = catalogSheets.some((s) => s.id === activeSheetId)
        ? activeSheetId
        : catalogSheets[0].id;
    }
    if (!endSheetId || !catalogSheets.some((s) => s.id === endSheetId)) {
      endSheetId = catalogSheets[catalogSheets.length - 1].id;
    }
  } else {
    startSheetId = '';
    endSheetId = '';
  }

  $: rangeInfo = (() => {
    if (scope !== 'range') return { count: 0, error: '' };
    try {
      const matched = selectCatalogSheetRange(sheets, { scope: 'range', startSheetId, endSheetId });
      return { count: matched.length, error: '' };
    } catch (e) {
      return { count: 0, error: e?.message || String(e) };
    }
  })();

  function setScope(nextScope) {
    if (scanning || applying) return;
    scope = nextScope;
    if(nextScope==='selected'&&!selectedTabIds.size&&activeSheetId)selectedTabIds=new Set([activeSheetId]);
    markTabRed = nextScope !== 'current';
    confirmMultiHighlight = false;
  }

  function clearColumns() {
    if (scanning || applying) return;
    selectedColumns = [];
    confirmMultiHighlight = false;
  }

  function toggleColumn(colId) {
    if (scanning || applying) return;
    confirmMultiHighlight = false;
    if (selectedColumns.length === 0) {
      selectedColumns = [colId];
      return;
    }
    if (selectedColumns.includes(colId)) {
      selectedColumns = selectedColumns.filter((x) => x !== colId);
      return;
    }
    const next = [...selectedColumns, colId];
    selectedColumns = next.length >= columnOptions.length ? [] : next;
  }

  $: columnOptions=detailedMode?[...AUDIT_COLUMN_OPTIONS.slice(0,6),{id:'G',label:'G · Ghi chú'},...AUDIT_COLUMN_OPTIONS.slice(6)]:AUDIT_COLUMN_OPTIONS;

  $: activeColumnSummary = selectedColumns.length
    ? selectedColumns.map((id) => (id === 'OTHER' ? 'Đầu trang/AI' : `Cột ${id}`)).join(', ')
    : '';

  async function runScan() {
    if (scanning || applying) return;
    scanning = true;
    cancelRequested = false;
    errorText = '';
    actionMessage = '';
    confirmMultiHighlight = false;
    results = [];
    hasScanned = false;
    collapsedSheets = new Set();
    scanProgress = { current: 0, total: 0, pct: 0, sheetName: '' };

    try {
      let catalogRefMap = null;
      const dmSheet = findCatalogSheet(sheets);
      if (dmSheet) {
        progressText = 'Đang đọc DANH MỤC để lấy mốc đối chiếu…';
        await tick();
        try {
          const dmModel = await onreadsheet(dmSheet.id);
          if (dmModel) catalogRefMap = parseCatalogReference(dmModel);
        } catch {
          catalogRefMap = null;
        }
      }

      if (cancelRequested) return;

      const targetSheets = selectAuditTargets(sheets, {
        scope,
        activeSheetId,
        startSheetId,
        endSheetId,
        selectedIds:[...selectedTabIds],
        color:filterColor
      });
      if(!targetSheets.length)throw Error('Không có sheet phù hợp với lựa chọn và màu tab.');

      scanProgress = { current: 0, total: targetSheets.length, pct: 0, sheetName: '' };
      const nextResults = [];
      for (let i = 0; i < targetSheets.length; i++) {
        if (cancelRequested) break;
        const sh = targetSheets[i];
        const done = i + 1;
        const pct = targetSheets.length ? Math.round((done / targetSheets.length) * 100) : 100;
        scanProgress = { current: done, total: targetSheets.length, pct, sheetName: sh.name };
        progressText = `Đang quét ${done}/${targetSheets.length} (${pct}%) · ${sh.name}`;
        try {
          const model = await onreadsheet(sh.id);
          if (!model) continue;
          const res = auditCatalogSheet(model, catalogRefMap, {
            columns: selectedColumns.length ? selectedColumns : null
          });
          if(detailedMode&&!res.skipped){
            const extra=detailedReview(model,selectedColumns,res.issues,{docType});
            res.issues=[...res.issues,...extra].sort((a,b)=>a.r-b.r||a.c-b.c);
          }
          nextResults.push(res);
          if (targetSheets.length <= 20 || done % 10 === 0 || done === targetSheets.length) {
            results = [...nextResults];
            await tick();
          }
        } catch (err) {
          nextResults.push({
            sheetId: sh.id,
            sheetName: sh.name,
            skipped: true,
            skipReason: err?.message || String(err),
            dataRows: [],
            issues: [],
            errorRows: [],
            needsResubmit: false,
            expectedYear: '',
            foundYears: [],
            redCells: [],
            summaryByCategory: []
          });
        }
      }

      lastCatalogRefMap = catalogRefMap;
      results = nextResults;
      hasScanned = true;
      const errCount = nextResults.filter((r) => !r.skipped && r.issues.length > 0).length;
      if (errCount > 12) {
        collapsedSheets = new Set(
          nextResults
            .filter((r) => !r.skipped && r.issues.length > 0)
            .slice(5)
            .map((r) => r.sheetId)
        );
      }
      progressText = cancelRequested
        ? `Đã dừng quét tại ${nextResults.length}/${targetSheets.length} sheet.`
        : '';
    } catch (err) {
      errorText = err?.message || String(err);
    } finally {
      scanning = false;
      cancelRequested = false;
    }
  }

  function ignoreIssue(res, it) {
    if (scanning || applying) return;
    ignoreMap = ignoreAuditIssue(documentKey, res.sheetId, res.sheetName, it);
    confirmMultiHighlight = false;
    actionMessage = `Đã bỏ qua lỗi tại ${res.sheetName} · ${it.address} (lưu cục bộ trên máy).`;
  }

  function restoreIssue(it) {
    if (scanning || applying || !it?.ignoreKey) return;
    ignoreMap = unignoreAuditIssue(documentKey, it.ignoreKey);
    confirmMultiHighlight = false;
    actionMessage = `Đã khôi phục lỗi tại ${it.address}.`;
  }

  function restoreAllIgnored() {
    if (scanning || applying || !ignoredCount) return;
    ignoreMap = clearIgnoredAuditIssues(documentKey);
    confirmMultiHighlight = false;
    if (filter === 'ignored') filter = 'all';
    actionMessage = 'Đã khôi phục toàn bộ lỗi đã bỏ qua cho bảng tính này.';
  }

  function stopScan() {
    cancelRequested = true;
  }

  async function rescanOneSheet(targetRes) {
    if (!targetRes?.sheetId || scanning || applying || renumbering || colsBusy || rescanningId) return;
    rescanningId = targetRes.sheetId;
    errorText = '';
    actionMessage = '';
    confirmMultiHighlight = false;
    try {
      let refMap = lastCatalogRefMap;
      if (!refMap) {
        const dmSheet = findCatalogSheet(sheets);
        if (dmSheet) {
          try {
            const dmModel = await onreadsheet(dmSheet.id);
            if (dmModel) refMap = parseCatalogReference(dmModel);
          } catch { refMap = null; }
        }
        lastCatalogRefMap = refMap;
      }
      const model = await onreadsheet(targetRes.sheetId);
      if (!model) return;
      const fresh = auditCatalogSheet(model, refMap, {
        columns: selectedColumns.length ? selectedColumns : null
      });
      if (detailedMode && !fresh.skipped) {
        const extra = detailedReview(model, selectedColumns, fresh.issues, { docType });
        fresh.issues = [...fresh.issues, ...extra].sort((a, b) => a.r - b.r || a.c - b.c);
      }
      results = results.map((r) => (r.sheetId === targetRes.sheetId ? fresh : r));
      actionMessage = `Đã quét lại ${targetRes.sheetName}: ${fresh.issues.length} lỗi.`;
    } catch (err) {
      errorText = String(err?.message || err);
    } finally {
      rescanningId = '';
    }
  }

  async function exportReport(kind) {
    try {
      const report = buildAuditIssueReport(annotatedResults, {
        docType,
        detailed: detailedMode,
        columns: selectedColumns.length ? selectedColumns : null,
        scopeLabel: scope === 'current' ? `Sheet ${activeSheetName}` : scope === 'all' ? 'Tất cả sheet' : 'Phạm vi đã chọn'
      });
      if (kind === 'copy') {
        const text = formatIssueReportText(report);
        await navigator.clipboard.writeText(text);
        actionMessage = `Đã chép báo cáo (${report.issueCount} lỗi) vào bộ nhớ tạm.`;
      } else {
        const csv = formatIssueReportCsv(report);
        const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = report.title + '.csv';
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
        actionMessage = `Đã tải báo cáo CSV (${report.issueCount} lỗi).`;
      }
    } catch (err) {
      errorText = String(err?.message || err);
    }
  }

  async function applyHighlights() {
    if (scanning || applying || renumbering || colsBusy || editDisabled || !highlightTargets.length) return;
    if (highlightTargets.length > 1 && !confirmMultiHighlight) {
      confirmMultiHighlight = true;
      confirmRenumberStt = false;
      colsPanelOpen = false;
      return;
    }
    confirmMultiHighlight = false;
    applying = true;
    errorText = '';
    actionMessage = '';
    try {
      const res = await onhighlight(highlightTargets, markTabRed);
      const tabDone = markTabRed && res?.tabMarked !== false;
      actionMessage = `Đã bôi đỏ ${totalHighlightCells} ô lỗi trên ${highlightTargets.length} sheet${tabDone ? ' và đổi màu tab đỏ' : ''}.`;
    } catch (err) {
      errorText = err?.message || String(err);
    } finally {
      applying = false;
    }
  }

  async function applyRenumberStt() {
    if (scanning || applying || renumbering || colsBusy || editDisabled || !codeCatalogSheets.length) return;
    if (!confirmRenumberStt) {
      confirmRenumberStt = true;
      confirmMultiHighlight = false;
      colsPanelOpen = false;
      return;
    }
    confirmRenumberStt = false;
    renumbering = true;
    errorText = '';
    actionMessage = '';
    progressText = `Đang đánh lại STT cột A cho ${codeCatalogSheets.length} tab có số…`;
    try {
      const targetIds = codeCatalogSheets.map((s) => s.id);
      const res = await onrenumberstt(targetIds, (p) => {
        if (!p) return;
        progressText = p.phase === 'read'
          ? `Đang đọc STT tab ${p.current}/${p.total} (${p.name})…`
          : `Đang ghi STT ${p.current}/${p.total} tab…`;
      });
      const processedSet = new Set(res?.processedIds || targetIds);
      if (results.length) {
        results = results.map((r) => (processedSet.has(r.sheetId) ? clearSttErrorsFromAuditResult(r) : r));
      }
      const warnSuffix = res?.warnings?.length ? ` · Lưu ý: ${res.warnings.slice(0, 2).join(' ')}${res.warnings.length > 2 ? ` (+${res.warnings.length - 2})` : ''}` : '';
      actionMessage = `Đã đánh lại STT (cột A: 1, 2, 3…) trên ${res?.updatedSheetCount ?? 0}/${targetIds.length} tab có số (${res?.updatedCellCount ?? 0} ô được sửa).${warnSuffix}`;
    } catch (err) {
      errorText = err?.message || String(err);
    } finally {
      progressText = '';
      renumbering = false;
    }
  }

  function toggleColumnsPanel() {
    if (scanning || applying || renumbering || commenting || colsBusy || clearingFills || editDisabled) return;
    colsPanelOpen = !colsPanelOpen;
    if (colsPanelOpen) {
      confirmMultiHighlight = false;
      confirmRenumberStt = false;
      clearFillPanelOpen = false;
      confirmClearAllFills = false;
      colScopeMode =
        scope !== 'current' || filterColor !== 'all' || !codeCatalogSheets.length
          ? 'audit_scope'
          : 'all_code';
    }
  }

  function toggleClearFillPanel() {
    if (scanning || applying || renumbering || commenting || colsBusy || clearingFills || editDisabled) return;
    clearFillPanelOpen = !clearFillPanelOpen;
    if (clearFillPanelOpen) {
      confirmMultiHighlight = false;
      confirmRenumberStt = false;
      colsPanelOpen = false;
      confirmClearAllFills = false;
      clearFillScopeMode =
        scope !== 'current' || filterColor !== 'all' || !codeCatalogSheets.length
          ? 'audit_scope'
          : 'all_code';
    }
  }

  async function applyClearFills() {
    if (scanning || applying || renumbering || commenting || colsBusy || clearingFills || editDisabled) return;
    if (!clearFillTargets.length) return;
    if (clearFillMode === 'all' && clearFillTargets.length > 1 && !confirmClearAllFills) {
      confirmClearAllFills = true;
      return;
    }
    confirmClearAllFills = false;
    clearingFills = true;
    errorText = '';
    actionMessage = '';
    const modeLabel = clearFillMode === 'red' ? 'ô màu đỏ lỗi' : 'tất cả màu nền ô';
    progressText = `Đang bỏ ${modeLabel} trên ${clearFillTargets.length} tab…`;
    try {
      const targetIds = clearFillTargets.map((s) => s.id);
      const res = await onclearfills(
        targetIds,
        { mode: clearFillMode },
        (p) => {
          if (!p) return;
          progressText = p.phase === 'read'
            ? `Đang quét màu ô ${p.current}/${p.total} (${p.name})…`
            : `Đang xóa màu nền trên ${p.current}/${p.total} tab…`;
        }
      );
      const warnSuffix = res?.warnings?.length
        ? ` · Lưu ý: ${res.warnings.slice(0, 2).join(' ')}${res.warnings.length > 2 ? ` (+${res.warnings.length - 2})` : ''}`
        : '';
      const changedSheets = res?.updatedSheetCount ?? 0;
      const clearedCells = res?.clearedCellCount ?? 0;
      actionMessage = clearedCells > 0
        ? `Đã bỏ ${modeLabel} tại ${clearedCells} ô trên ${changedSheets}/${targetIds.length} tab${isLiveSync ? ' (đã cập nhật Google Sheet)' : ' (Ctrl+Z để hoàn tác; Ctrl+S để lưu)'}.${warnSuffix}`
        : `Không có ô nào chứa ${modeLabel} trong ${targetIds.length} tab đã chọn.${warnSuffix}`;
    } catch (err) {
      errorText = String(err?.message || err);
    } finally {
      progressText = '';
      clearingFills = false;
    }
  }

  async function applyColumnsVisibility(visible) {
    if (scanning || applying || renumbering || commenting || colsBusy || editDisabled) return;
    if (!chosenCols.length || !columnTargets.length) return;
    colsBusy = true;
    errorText = '';
    actionMessage = '';
    const actionLabel = visible ? 'hiện' : 'ẩn';
    progressText = `Đang ${actionLabel} cột ${chosenColsLabel} trên ${columnTargets.length} tab…`;
    try {
      const targetIds = columnTargets.map((s) => s.id);
      const res = await oncolumnvisibility(targetIds, chosenCols, visible, (p) => {
        if (!p) return;
        progressText = p.phase === 'read'
          ? `Đang đọc ${p.current}/${p.total} (${p.name})…`
          : `Đang ${actionLabel} cột ${chosenColsLabel} (${p.name || `${p.current}/${p.total} tab`})…`;
      });
      const warnSuffix = res?.warnings?.length
        ? ` · Lưu ý: ${res.warnings.slice(0, 2).join(' ')}${res.warnings.length > 2 ? ` (+${res.warnings.length - 2})` : ''}`
        : '';
      const changed = res?.updatedSheetCount ?? 0;
      actionMessage = changed > 0
        ? `Đã ${actionLabel} cột ${chosenColsLabel} trên ${changed}/${targetIds.length} tab${isLiveSync ? ' (đã đồng bộ Google Sheet)' : ''}.${warnSuffix}`
        : `Không có tab nào cần thay đổi (cột ${chosenColsLabel} đã ở trạng thái ${actionLabel} sẵn hoặc bị bỏ qua).${warnSuffix}`;
    } catch (err) {
      errorText = String(err?.message || err);
    } finally {
      progressText = '';
      colsBusy = false;
    }
  }

  function handleCancel(e) {
    if (scanning || applying || renumbering || colsBusy) {
      e.preventDefault();
      if (scanning) stopScan();
      return;
    }
    onclose();
  }
</script>

<dialog
  bind:this={dialog}
  class="audit-dialog"
  aria-label="Kiểm tra lỗi mục lục"
  on:cancel={handleCancel}
>
  <header class="audit-head">
    <div class="head-left">
      <div class="head-title-row">
        <h3>Kiểm tra lỗi mục lục</h3>
        <span class="env-badge" class:live={isLiveSync}>
          {isLiveSync ? 'Google Sheet' : 'Excel cục bộ'}
        </span>
        {#if savedIgnoreTotal > 0}
          <span class="saved-ignore-badge" title="Số lỗi hồ sơ gốc đã lưu bỏ qua cho bảng tính này">
            {savedIgnoreTotal} lỗi đã bỏ qua
          </span>
        {/if}
      </div>
      <p class="audit-sub">
        Quét chỉ đọc theo từng sheet mục lục (tự đọc DANH MỤC làm mốc) · Quy tắc: 1 sheet = 1 năm.
      </p>
      <p class="audit-sub">Kết quả chỉ là cảnh báo để đối chiếu với hồ sơ gốc. Quy tắc một sheet một năm và các quy tắc kiểm tra có thể không phù hợp với mọi hồ sơ.</p>
    </div>
    <button type="button" class="close-x" aria-label="Đóng" disabled={applying} on:click={() => (scanning ? stopScan() : onclose())}>
      <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true">
        <path d="M4 4l8 8M12 4l-8 8" />
      </svg>
    </button>
  </header>

  <section class="audit-config" aria-label="Cấu hình quét">
    <div class="config-top">
      <div class="scope-segmented" role="group" aria-label="Phạm vi quét">
        <button type="button" class:active={scope === 'current'} disabled={scanning || applying} on:click={() => setScope('current')}>
          Sheet hiện tại {#if activeSheetName}<span class="scope-sub">({activeSheetName})</span>{/if}
        </button>
        <button type="button" class:active={scope === 'range'} disabled={scanning || applying || !catalogSheets.length} on:click={() => setScope('range')}>
          Từ sheet… đến sheet…
        </button>
        <button type="button" class:active={scope === 'all'} disabled={scanning || applying} on:click={() => setScope('all')}>
          Tất cả ({catalogSheets.length})
        </button>
        <button type="button" class:active={scope === 'selected'} disabled={scanning || applying||!catalogSheets.length} on:click={() => setScope('selected')}>Chọn sheet…</button>
      </div>

      <div class="scan-actions">
        {#if scanning}
          <button type="button" class="danger scan-cta" on:click={stopScan}>
            <svg width="13" height="13" viewBox="0 0 16 16" fill="currentColor" aria-hidden="true"><rect x="3.5" y="3.5" width="9" height="9" rx="1.5" /></svg>
            <span>Dừng quét</span>
          </button>
        {:else}
          <button type="button" class="primary scan-cta" disabled={applying || !sheets.length || (scope === 'range' && !!rangeInfo.error)} on:click={runScan}>
            <svg width="14" height="14" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <circle cx="7" cy="7" r="4.5" /><path d="M10.5 10.5 14 14" />
            </svg>
            <span>Quét lỗi</span>
          </button>
        {/if}
      </div>
    </div>

    {#if scope === 'range'}
      <div class="range-picker">
        <label>
          <span>Từ sheet</span>
          <select bind:value={startSheetId} disabled={scanning || applying}>
            {#each catalogSheets as sh (sh.id)}
              <option value={sh.id}>{sh.name}</option>
            {/each}
          </select>
        </label>
        <span class="range-arrow" aria-hidden="true">→</span>
        <label>
          <span>Đến sheet</span>
          <select bind:value={endSheetId} disabled={scanning || applying}>
            {#each catalogSheets as sh (sh.id)}
              <option value={sh.id}>{sh.name}</option>
            {/each}
          </select>
        </label>
        {#if rangeInfo.error}
          <span class="range-err">{rangeInfo.error}</span>
        {:else}
          <span class="range-count">{rangeInfo.count} sheet</span>
        {/if}
      </div>
    {/if}

    {#if scope!=='current'}
      <label class="audit-color-filter">Màu tab <select bind:value={filterColor} disabled={scanning||applying}>{#each DUPLEX_FILTERS as option}<option value={option.value}>{option.label}</option>{/each}</select></label>
    {/if}
    {#if scope==='selected'}
      <div class="audit-sheet-picker">
        <label>Tìm sheet <input bind:value={sheetQuery} disabled={scanning||applying} placeholder="Tên sheet"></label>
        <button type="button" disabled={scanning||applying} on:click={()=>selectedTabIds=new Set(catalogSheets.map(s=>s.id))}>Chọn tất cả</button>
        <button type="button" disabled={scanning||applying} on:click={()=>selectedTabIds=new Set()}>Bỏ chọn</button>
        <span>{selectedTabIds.size} đã chọn</span>
        <div class="audit-sheet-list">
          {#each catalogSheets.filter(s=>foldedQuery(s.name).includes(foldedQuery(sheetQuery))) as sh (sh.id)}
            <label><input type="checkbox" checked={selectedTabIds.has(sh.id)} disabled={scanning||applying} on:change={e=>{const next=new Set(selectedTabIds);if(e.currentTarget.checked)next.add(sh.id);else next.delete(sh.id);selectedTabIds=next;}}> {sh.name}</label>
          {/each}
        </div>
      </div>
    {/if}

    <div class="column-picker" role="group" aria-label="Chọn cột cần dò">
      <span class="col-label">Cột cần dò:</span>
      <button type="button" class:active={selectedColumns.length === 0} disabled={scanning || applying} on:click={clearColumns}>
        Tất cả
      </button>
      {#each columnOptions as opt (opt.id)}
        <button
          type="button"
          class:active={selectedColumns.includes(opt.id)}
          disabled={scanning || applying}
          on:click={() => toggleColumn(opt.id)}
        >
          {opt.label}
        </button>
      {/each}
    </div>
    <div class="detailed-row">
      <label class="detailed-option"><input type="checkbox" bind:checked={detailedMode} disabled={scanning || applying} on:change={()=>{if(!detailedMode)selectedColumns=selectedColumns.filter(c=>c!=='G');}}> Bổ sung rà soát chuyên sâu A–H (chỉ cảnh báo để đối chiếu, không tự tô)</label>
      {#if detailedMode}
        <label class="doctype-select">
          <span>Loại hồ sơ:</span>
          <select bind:value={docType} disabled={scanning || applying}>
            <option value="auto">Tự động nhận diện</option>
            <option value="tu_phap_ho_tich">Tư pháp – Hộ tịch</option>
            <option value="van_ban_di">Văn bản đi</option>
          </select>
        </label>
      {/if}
    </div>

    {#if scanning || progressText}
      <div class="progress-wrap" role="status">
        {#if scanning && scanProgress.total > 0}
          <div class="progress-track">
            <div class="progress-fill" style:width={scanProgress.pct + '%'}></div>
          </div>
        {/if}
        <span class="progress-label">{progressText}</span>
      </div>
    {/if}
  </section>

  {#if errorText || actionMessage}
    <div class="notice-area">
      {#if errorText}
        <p class="audit-error" role="alert">{errorText}</p>
      {/if}
      {#if actionMessage}
        <p class="audit-success" role="status">{actionMessage}</p>
      {/if}
    </div>
  {/if}

  <section class="audit-body">
    {#if hasScanned || results.length > 0}
      <div class="kpi-strip">
        <div class="kpi-card">
          <span class="kpi-label">Đã quét</span>
          <strong class="kpi-val">{scannedCount}</strong>
        </div>
        <div class="kpi-card" class:kpi-err={errorSheets.length > 0}>
          <span class="kpi-label">Sheet có lỗi</span>
          <strong class="kpi-val">{errorSheets.length}</strong>
        </div>
        <div class="kpi-card" class:kpi-crit={resubmitCount > 0}>
          <span class="kpi-label">Đẩy lại (≥3/10)</span>
          <strong class="kpi-val">{resubmitCount}</strong>
        </div>
        <div class="kpi-card" class:kpi-muted={ignoredCount > 0}>
          <span class="kpi-label">Đã bỏ qua</span>
          <strong class="kpi-val">{ignoredCount}</strong>
        </div>
        {#if activeColumnSummary}
          <div class="kpi-scope-chip" title="Phạm vi cột đang kiểm tra">
            <span>Đang dò:</span>
            <strong>{activeColumnSummary}</strong>
          </div>
        {/if}
      </div>

      <div class="results-toolbar">
        <div class="audit-filters" role="group" aria-label="Lọc kết quả">
          <button type="button" class:active={filter === 'all'} on:click={() => (filter = 'all')}>
            Tất cả ({totalIssues})
          </button>
          <button type="button" class:active={filter === 'year'} on:click={() => (filter = 'year')}>
            Sai năm ({yearErrorCount})
          </button>
          <button type="button" class:active={filter === 'critical'} on:click={() => (filter = 'critical')}>
            Nghiêm trọng ({criticalCount})
          </button>
          <button type="button" class:active={filter === 'resubmit'} on:click={() => (filter = 'resubmit')}>
            Đẩy lại ≥3/10 ({resubmitCount})
          </button>
          <button type="button" class:active={filter === 'ignored'} on:click={() => (filter = 'ignored')}>
            Đã bỏ qua ({ignoredCount})
          </button>
        </div>

        <div class="toolbar-right">
          <input
            class="audit-search"
            type="search"
            bind:value={query}
            placeholder="Tìm sheet, ô (C12), lỗi…"
            aria-label="Tìm trong kết quả kiểm tra"
          />
          <button type="button" class="tool-mini" disabled={scanning || !annotatedResults.length} title="Sao chép báo cáo lỗi dạng văn bản" on:click={() => exportReport('copy')}>
            Chép báo cáo
          </button>
          <button type="button" class="tool-mini" disabled={scanning || !annotatedResults.length} title="Tải báo cáo lỗi ra file CSV mở bằng Excel" on:click={() => exportReport('csv')}>
            Xuất CSV
          </button>
          {#if filteredResults.length > 1}
            <button type="button" class="tool-mini" on:click={toggleCollapseAll}>
              {allFilteredCollapsed ? 'Mở rộng' : 'Thu gọn'}
            </button>
          {/if}
          {#if filter === 'ignored' && ignoredCount > 0}
            <button type="button" class="tool-mini restore-all-btn" disabled={scanning || applying} on:click={restoreAllIgnored}>
              Khôi phục tất cả
            </button>
          {/if}
        </div>
      </div>

      <div class="audit-list">
        {#if filter !== 'ignored' && !errorSheets.length && hasScanned && !scanning}
          <div class="empty-state ok">
            <svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <circle cx="12" cy="12" r="9" /><path d="M8.5 12.5 11 15l5-6" />
            </svg>
            <strong>Không phát hiện lỗi cần xử lý</strong>
            <span>
              Đã kiểm tra {scannedCount} sheet{activeColumnSummary ? ` (${activeColumnSummary})` : ''}{ignoredCount > 0 ? ` · ${ignoredCount} lỗi hồ sơ gốc đã bỏ qua` : ''}.
            </span>
          </div>
        {:else if !filteredResults.length}
          <div class="empty-state">
            <strong>{filter === 'ignored' ? 'Chưa có lỗi nào được bỏ qua' : 'Không có lỗi khớp bộ lọc'}</strong>
            <span>{filter === 'ignored' ? 'Bấm nút "Bỏ qua" ở từng dòng lỗi nếu hồ sơ thực tế bị lỗi sẵn.' : 'Thử chuyển bộ lọc hoặc xóa từ khóa tìm kiếm.'}</span>
          </div>
        {:else}
          {#each filteredResults as res (res.sheetId)}
            {@const collapsed = collapsedSheets.has(res.sheetId)}
            <div class="sheet-card" class:needs-resubmit={filter !== 'ignored' && res.activeNeedsResubmit}>
              <div class="sheet-card-bar">
                <button type="button" class="sheet-card-head" on:click={() => toggleCollapse(res.sheetId)}>
                  <span class="caret" aria-hidden="true">{collapsed ? '▸' : '▾'}</span>
                  <strong class="sheet-title">{res.sheetName}</strong>
                  {#if res.expectedYear}
                    <span class="chip year-chip">Năm {res.expectedYear}</span>
                  {/if}
                  {#if res.foundYears.length > 1}
                    <span class="chip multi-year-chip">{res.foundYears.length} năm: {res.foundYears.join(', ')}</span>
                  {/if}
                  {#if filter !== 'ignored' && res.activeNeedsResubmit}
                    <span class="chip resubmit-chip">Đẩy lại ≥3/10</span>
                  {/if}
                  {#if filter === 'ignored'}
                    <span class="chip ignored-chip">Hồ sơ gốc lỗi · {res.visibleIssues.length}</span>
                  {:else}
                    <span class="chip count-chip">{res.visibleIssues.length} lỗi</span>
                  {/if}
                </button>
                <button
                  type="button"
                  class="rescan-tab-btn"
                  disabled={scanning || applying || renumbering || colsBusy || !!rescanningId}
                  title="Quét lại sheet này sau khi chỉnh sửa"
                  on:click={() => rescanOneSheet(res)}
                >
                  {rescanningId === res.sheetId ? 'Đang quét…' : '↻ Quét lại'}
                </button>
              </div>

              {#if !collapsed}
                <div class="issue-rows">
                  {#each res.visibleIssues as it, idx (it.address + ':' + it.message + ':' + idx)}
                    <div
                      class="issue-item-wrap"
                      class:sev-critical={filter !== 'ignored' && it.severity === 'critical'}
                      class:sev-error={filter !== 'ignored' && it.severity === 'error'}
                      class:sev-warning={filter !== 'ignored' && it.severity === 'warning'}
                      class:ignored={filter === 'ignored'}
                    >
                      <button
                        type="button"
                        class="issue-row"
                        disabled={scanning || applying}
                        title="Bấm để nhảy tới ô này"
                        on:click={() => onjump({ sheetId: res.sheetId, r: it.r, c: it.c, address: it.address, sheetName: res.sheetName, message: it.message })}
                      >
                        <span
                          class="addr-pill"
                          class:crit-pill={it.severity === 'critical'}
                          class:warn-pill={it.severity === 'warning'}
                        >
                          {it.address}
                        </span>
                        <div class="issue-main">
                          <div class="issue-top-line">
                            <span class="issue-msg">{it.message}</span>
                            <span class="issue-cat">{it.category}</span>
                          </div>
                          <div class="issue-sample">{it.sample}</div>
                          {#if it.suggestion}<div class="issue-sample">Gợi ý để đối chiếu: {it.suggestion}</div>{/if}
                        </div>
                      </button>
                      {#if filter === 'ignored'}
                        <button
                          type="button"
                          class="issue-action-btn restore-btn"
                          disabled={scanning || applying}
                          title="Khôi phục lại vào danh sách lỗi cần kiểm tra"
                          on:click={() => restoreIssue(it)}
                        >
                          Khôi phục
                        </button>
                      {:else}
                        <button
                          type="button"
                          class="issue-action-btn ignore-btn"
                          disabled={scanning || applying}
                          title="Bỏ qua lỗi này cho riêng Google Sheet/file hiện tại (hồ sơ gốc lỗi)"
                          on:click={() => ignoreIssue(res, it)}
                        >
                          Bỏ qua
                        </button>
                      {/if}
                    </div>
                  {/each}
                </div>
              {/if}
            </div>
          {/each}
        {/if}
      </div>
    {:else if !scanning}
      <div class="empty-state idle">
        <svg width="30" height="30" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <path d="M9 11l3 3L22 4" /><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11" />
        </svg>
        <strong>Sẵn sàng kiểm tra mục lục</strong>
        <span>
          Chọn phạm vi sheet và cột cần dò ở phía trên rồi bấm <b>Quét lỗi</b>. Việc quét hoàn toàn chỉ đọc; bạn có thể nhảy tới từng ô, bấm <b>Bỏ qua</b> nếu hồ sơ gốc lỗi, hoặc bấm <b>Bôi đỏ ô lỗi</b> để đánh dấu lên bảng tính.
        </span>
      </div>
    {/if}
  </section>

  {#if confirmMultiHighlight}
    <div class="confirm-banner" role="alert">
      <span>
        Xác nhận bôi đỏ <b>{totalHighlightCells}</b> ô trên <b>{highlightTargets.length}</b> sheet{markTabRed ? ' và đổi màu tab đỏ' : ''}{isLiveSync ? ' (đồng bộ trực tiếp lên Google Sheet)' : ''}?
      </span>
      <div class="confirm-btns">
        <button type="button" on:click={() => (confirmMultiHighlight = false)}>Hủy</button>
        <button type="button" class="danger-solid" on:click={applyHighlights}>Xác nhận bôi đỏ</button>
      </div>
    </div>
  {/if}

  {#if confirmRenumberStt}
    <div class="confirm-banner confirm-info" role="alert">
      <span>
        Xác nhận đánh lại cột <b>A (STT: 1, 2, 3…)</b> cho hàng loạt <b>{codeCatalogSheets.length}</b> tab có số (bỏ qua tab chữ){isLiveSync ? ' — đồng bộ trực tiếp lên Google Sheet' : ''}?
      </span>
      <div class="confirm-btns">
        <button type="button" on:click={() => (confirmRenumberStt = false)}>Hủy</button>
        <button type="button" class="primary" on:click={applyRenumberStt}>Xác nhận đánh lại STT</button>
      </div>
    </div>
  {/if}

  {#if colsPanelOpen}
    <div class="columns-panel" role="region" aria-label="Ẩn hiện cột G và H hàng loạt">
      <div class="cols-panel-top">
        <strong>Ẩn / hiện cột hàng loạt:</strong>
        <label class="chk">
          <input type="checkbox" bind:checked={colHideG} disabled={colsBusy} />
          <span>Cột G (Ghi chú)</span>
        </label>
        <label class="chk">
          <input type="checkbox" bind:checked={colHideH} disabled={colsBusy} />
          <span>Cột H (MSHSKT)</span>
        </label>
        <span class="cols-sep" aria-hidden="true">|</span>
        <label class="chk">
          <input type="radio" bind:group={colScopeMode} value="all_code" disabled={colsBusy || !codeCatalogSheets.length} />
          <span>Tất cả tab có mã ({codeCatalogSheets.length})</span>
        </label>
        <label class="chk">
          <input type="radio" bind:group={colScopeMode} value="audit_scope" disabled={colsBusy} />
          <span>Theo phạm vi ở trên ({columnScopeTargets.length})</span>
        </label>
      </div>
      <div class="cols-panel-btns">
        <button
          type="button"
          disabled={colsBusy || !chosenCols.length || !columnTargets.length}
          on:click={() => applyColumnsVisibility(false)}
        >
          {colsBusy ? 'Đang xử lý…' : `Ẩn cột ${chosenColsLabel || '…'} (${columnTargets.length} tab)`}
        </button>
        <button
          type="button"
          class="primary"
          disabled={colsBusy || !chosenCols.length || !columnTargets.length}
          on:click={() => applyColumnsVisibility(true)}
        >
          {colsBusy ? 'Đang xử lý…' : `Hiện cột ${chosenColsLabel || '…'} (${columnTargets.length} tab)`}
        </button>
        <button type="button" disabled={colsBusy} on:click={() => (colsPanelOpen = false)}>Đóng</button>
      </div>
    </div>
  {/if}

  {#if clearFillPanelOpen}
    <div class="columns-panel clear-fill-panel" role="region" aria-label="Bỏ màu ô hàng loạt">
      <div class="cols-panel-top">
        <strong>Bỏ màu ô hàng loạt:</strong>
        <label class="chk">
          <input type="radio" bind:group={clearFillMode} value="red" disabled={clearingFills} on:change={() => (confirmClearAllFills = false)} />
          <span>Chỉ ô màu đỏ lỗi</span>
        </label>
        <label class="chk">
          <input type="radio" bind:group={clearFillMode} value="all" disabled={clearingFills} on:change={() => (confirmClearAllFills = false)} />
          <span>Tất cả màu nền ô</span>
        </label>
        <span class="cols-sep" aria-hidden="true">|</span>
        <label class="chk">
          <input type="radio" bind:group={clearFillScopeMode} value="all_code" disabled={clearingFills || !codeCatalogSheets.length} on:change={() => (confirmClearAllFills = false)} />
          <span>Tất cả tab có mã ({codeCatalogSheets.length})</span>
        </label>
        <label class="chk">
          <input type="radio" bind:group={clearFillScopeMode} value="audit_scope" disabled={clearingFills} on:change={() => (confirmClearAllFills = false)} />
          <span>Theo phạm vi ở trên ({columnScopeTargets.length})</span>
        </label>
      </div>
      <div class="cols-panel-btns">
        <button
          type="button"
          class={confirmClearAllFills ? 'danger-solid' : 'primary'}
          disabled={clearingFills || !clearFillTargets.length}
          on:click={applyClearFills}
        >
          {clearingFills
            ? 'Đang bỏ màu…'
            : confirmClearAllFills
              ? `Xác nhận bỏ toàn bộ màu (${clearFillTargets.length} tab)?`
              : `Bỏ màu ô (${clearFillTargets.length} tab)`}
        </button>
        <button type="button" disabled={clearingFills} on:click={() => { clearFillPanelOpen = false; confirmClearAllFills = false; }}>Đóng</button>
      </div>
    </div>
  {/if}

  <footer class="audit-footer">
    <div class="foot-checks">
      <label class="chk">
        <input type="checkbox" bind:checked={markTabRed} disabled={scanning || applying || renumbering || colsBusy || clearingFills || editDisabled} />
        <span>Đổi màu tab đỏ cho sheet lỗi</span>
      </label>
      <label class="chk">
        <input type="checkbox" bind:checked={includeWarnings} disabled={scanning || applying || renumbering || colsBusy || clearingFills || editDisabled} on:change={() => (confirmMultiHighlight = false)} />
        <span>Gồm cả cảnh báo định dạng</span>
      </label>
    </div>
    <div class="spacer"></div>
    <button type="button" disabled={scanning || applying || renumbering || commenting || colsBusy || clearingFills || editDisabled || !errorSheets.length} on:click={commentRedErrors}>
      {commenting?'Đang thêm nhận xét…':'Nhận xét hàng loạt ô đỏ'}
    </button>
    <button
      type="button"
      class:active-cols-btn={colsPanelOpen}
      disabled={scanning || applying || renumbering || commenting || colsBusy || clearingFills || editDisabled || !sheets.length}
      title={editDisabled ? 'Workbook hoặc sheet đang ở chế độ chỉ đọc' : 'Ẩn hoặc hiện hàng loạt cột G (Ghi chú) và H (MSHSKT)'}
      on:click={toggleColumnsPanel}
    >
      {colsBusy ? 'Đang cập nhật cột…' : 'Ẩn/hiện cột G, H…'}
    </button>
    <button
      type="button"
      class:active-cols-btn={clearFillPanelOpen}
      disabled={scanning || applying || renumbering || commenting || colsBusy || clearingFills || editDisabled || !sheets.length}
      title={editDisabled ? 'Workbook hoặc sheet đang ở chế độ chỉ đọc' : 'Bỏ màu nền ô hàng loạt trên nhiều tab sheet (chỉ ô đỏ lỗi hoặc toàn bộ màu)'}
      on:click={toggleClearFillPanel}
    >
      {clearingFills ? 'Đang bỏ màu…' : 'Bỏ màu ô…'}
    </button>
    <button
      type="button"
      disabled={scanning || applying || renumbering || commenting || colsBusy || clearingFills || editDisabled || !codeCatalogSheets.length}
      title={editDisabled ? 'Workbook hoặc sheet đang ở chế độ chỉ đọc' : 'Đánh lại số thứ tự 1, 2, 3… cột A cho hàng loạt tất cả các tab có số'}
      on:click={applyRenumberStt}
    >
      {renumbering ? 'Đang đánh STT…' : `Đánh lại STT (${codeCatalogSheets.length} tab)`}
    </button>
    <button
      type="button"
      class="danger-solid"
      disabled={scanning || applying || renumbering || commenting || colsBusy || clearingFills || editDisabled || !highlightTargets.length}
      title={editDisabled ? 'Workbook hoặc sheet đang ở chế độ chỉ đọc' : 'Tô nền đỏ cho các ô lỗi cần xử lý'}
      on:click={applyHighlights}
    >
      {applying ? 'Đang bôi đỏ…' : `Bôi đỏ ô lỗi (${totalHighlightCells})`}
    </button>
    <button type="button" disabled={applying || renumbering || colsBusy || clearingFills} on:click={() => (scanning ? stopScan() : onclose())}>Đóng</button>
  </footer>
</dialog>

<style>
  .audit-color-filter {
    display: inline-flex;
    align-items: center;
    gap: 8px;
    font-size: 12px;
    font-weight: 600;
    color: #475569;
  }
  .audit-color-filter select {
    height: 27px;
    padding: 0 8px;
    border: 1px solid #cbd5e1;
    border-radius: 5px;
    background: #fff;
    font-weight: 500;
  }
  .audit-sheet-picker {
    display: block;
    padding: 8px 10px;
    border: 1px solid #dbe4ee;
    border-radius: 7px;
    background: #fff;
    font-size: 12px;
  }
  .audit-sheet-picker > label {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-weight: 600;
    color: #475569;
  }
  .audit-sheet-picker input:not([type="checkbox"]) {
    height: 26px;
    padding: 0 8px;
    border: 1px solid #cbd5e1;
    border-radius: 5px;
    font-weight: 400;
  }
  .audit-sheet-picker > button {
    height: 26px;
    font-size: 11.5px;
    margin-left: 6px;
  }
  .audit-sheet-picker > span {
    margin-left: 8px;
    font-size: 11.5px;
    color: #64748b;
    font-weight: 600;
  }
  .audit-sheet-list {
    max-height: 150px;
    overflow: auto;
    display: flex;
    flex-wrap: wrap;
    gap: 5px;
    margin-top: 8px;
  }
  .audit-sheet-list label {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 3px 8px;
    border: 1px solid #cbd5e1;
    border-radius: 5px;
    background: #f8fafc;
    cursor: pointer;
    font-size: 12px;
  }
  .audit-sheet-list label:hover {
    background: #edf5fc;
    border-color: #93c5fd;
  }
  .audit-dialog {
    width: min(940px, 95vw);
    max-height: 90vh;
    border: 1px solid #b8c7d5;
    border-radius: 12px;
    padding: 0;
    background: #fff;
    color: #1e293b;
    font: 13px system-ui, -apple-system, sans-serif;
    box-shadow: 0 24px 60px #0f172a42;
  }

  .audit-dialog[open] {
    display: flex;
    flex-direction: column;
    overflow: hidden;
  }

  .audit-dialog::backdrop {
    background: #0f172a66;
  }

  .audit-head {
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 12px;
    padding: 14px 18px 12px;
    border-bottom: 1px solid #e2e8f0;
    background: #fff;
    flex: none;
  }

  .head-left {
    min-width: 0;
  }

  .head-title-row {
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
  }

  h3 {
    margin: 0;
    font-size: 16px;
    font-weight: 700;
    color: #0f172a;
  }

  .env-badge {
    font-size: 11px;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 999px;
    background: #f1f5f9;
    border: 1px solid #cbd5e1;
    color: #475569;
  }

  .env-badge.live {
    background: #ecfdf5;
    border-color: #86efac;
    color: #166534;
  }

  .saved-ignore-badge {
    font-size: 11px;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 999px;
    background: #f8fafc;
    border: 1px solid #cbd5e1;
    color: #475569;
  }

  .audit-sub {
    margin: 4px 0 0;
    font-size: 12px;
    color: #64748b;
  }

  .close-x {
    width: 30px;
    height: 30px;
    padding: 0;
    display: grid;
    place-items: center;
    border-radius: 6px;
    color: #475569;
    flex: none;
  }

  .audit-config {
    display: flex;
    flex-direction: column;
    gap: 8px;
    padding: 10px 18px;
    background: #f8fafc;
    border-bottom: 1px solid #e2e8f0;
    flex: none;
  }

  .config-top {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    flex-wrap: wrap;
  }

  .scope-segmented {
    display: inline-flex;
    flex-wrap: wrap;
    padding: 3px;
    gap: 2px;
    border-radius: 7px;
    background: #e2e8f0;
  }

  .scope-segmented button {
    height: 27px;
    padding: 0 10px;
    border: 0;
    border-radius: 5px;
    background: transparent;
    color: #475569;
    font-size: 12.5px;
    font-weight: 500;
  }

  .scope-segmented button:hover:not(:disabled) {
    background: #f1f5f9;
    color: #0f172a;
  }

  .scope-segmented button.active {
    background: #fff;
    color: #0f4c81;
    font-weight: 600;
    box-shadow: 0 1px 2px #0f172a1a;
  }

  .scope-sub {
    font-weight: 400;
    color: #64748b;
  }

  .scan-cta {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    height: 31px;
    padding: 0 14px;
  }

  .range-picker {
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
    padding: 6px 10px;
    border: 1px solid #dbe4ee;
    border-radius: 6px;
    background: #fff;
  }

  .range-picker label {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-size: 12px;
    font-weight: 600;
    color: #475569;
  }

  .range-picker select {
    height: 27px;
    min-width: 120px;
    max-width: 230px;
    padding: 0 7px;
    border: 1px solid #cbd5e1;
    border-radius: 5px;
    background: #fff;
    color: #1e293b;
    font: inherit;
    font-weight: 500;
  }

  .range-arrow {
    color: #64748b;
    font-weight: 600;
  }

  .range-err {
    font-size: 12px;
    font-weight: 600;
    color: #b91c1c;
  }

  .range-count {
    font-size: 11.5px;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 999px;
    background: #eff6ff;
    border: 1px solid #bfdbfe;
    color: #1d4ed8;
  }

  .column-picker {
    display: flex;
    align-items: center;
    gap: 5px;
    flex-wrap: wrap;
  }

  .col-label {
    font-size: 12px;
    font-weight: 600;
    color: #475569;
    margin-right: 2px;
  }

  .column-picker button {
    height: 24px;
    padding: 0 9px;
    border-radius: 999px;
    font-size: 11.5px;
    color: #334155;
    background: #fff;
    border: 1px solid #cbd5e1;
  }

  .column-picker button.active {
    background: #0f4c81;
    border-color: #0f4c81;
    color: #fff;
    font-weight: 600;
  }

  .progress-wrap {
    display: flex;
    align-items: center;
    gap: 10px;
    padding-top: 2px;
  }

  .progress-track {
    width: 180px;
    height: 6px;
    border-radius: 999px;
    background: #dbe4ee;
    overflow: hidden;
    flex: none;
  }

  .progress-fill {
    height: 100%;
    background: #216b47;
    transition: width 120ms ease;
  }

  .progress-label {
    font-size: 12px;
    color: #1e40af;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }

  .notice-area {
    padding: 8px 18px 0;
    flex: none;
  }

  .audit-error,
  .audit-success {
    margin: 0;
    padding: 6px 10px;
    border-radius: 6px;
    font-size: 12px;
  }

  .audit-error {
    background: #fef2f2;
    color: #991b1b;
    border: 1px solid #fecaca;
  }

  .audit-success {
    background: #f0fdf4;
    color: #166534;
    border: 1px solid #bbf7d0;
  }

  .audit-body {
    flex: 1;
    min-height: 0;
    display: flex;
    flex-direction: column;
    gap: 10px;
    padding: 12px 18px;
    overflow: hidden;
  }

  .kpi-strip {
    display: flex;
    align-items: stretch;
    gap: 8px;
    flex-wrap: wrap;
    flex: none;
  }

  .kpi-card {
    min-width: 92px;
    padding: 6px 11px;
    border: 1px solid #e2e8f0;
    border-radius: 7px;
    background: #f8fafc;
    display: flex;
    flex-direction: column;
    gap: 1px;
  }

  .kpi-label {
    font-size: 11px;
    color: #64748b;
  }

  .kpi-val {
    font-size: 15px;
    font-variant-numeric: tabular-nums;
    color: #0f172a;
  }

  .kpi-card.kpi-err {
    background: #fff5f5;
    border-color: #fecaca;
  }

  .kpi-card.kpi-err .kpi-val {
    color: #b91c1c;
  }

  .kpi-card.kpi-crit {
    background: #fef2f2;
    border-color: #f87171;
  }

  .kpi-card.kpi-crit .kpi-val {
    color: #991b1b;
  }

  .kpi-card.kpi-muted {
    background: #f8fafc;
    border-color: #cbd5e1;
  }

  .kpi-scope-chip {
    margin-left: auto;
    align-self: center;
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 4px 10px;
    border-radius: 999px;
    background: #e0f2fe;
    border: 1px solid #7dd3fc;
    color: #0369a1;
    font-size: 12px;
  }

  .results-toolbar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    flex-wrap: wrap;
    flex: none;
  }

  .audit-filters {
    display: flex;
    gap: 5px;
    flex-wrap: wrap;
  }

  .audit-filters button {
    height: 26px;
    padding: 0 10px;
    border-radius: 999px;
    font-size: 11.5px;
    color: #475569;
  }

  .audit-filters button.active {
    background: #e2effa;
    border-color: #79add9;
    color: #0f4c81;
    font-weight: 600;
  }

  .toolbar-right {
    display: flex;
    align-items: center;
    gap: 6px;
    flex: 1;
    justify-content: flex-end;
    min-width: 210px;
  }

  .audit-search {
    width: min(260px, 100%);
    height: 28px;
    padding: 0 10px;
    box-sizing: border-box;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    font: inherit;
    font-size: 12px;
  }

  .tool-mini {
    height: 28px;
    padding: 0 9px;
    font-size: 11.5px;
  }

  .restore-all-btn {
    color: #166534;
    border-color: #86efac;
    background: #f0fdf4;
    font-weight: 600;
  }

  .audit-list {
    flex: 1;
    min-height: 160px;
    overflow: auto;
    display: flex;
    flex-direction: column;
    gap: 8px;
    padding-right: 2px;
  }

  .empty-state {
    margin: auto;
    max-width: 440px;
    padding: 26px 16px;
    text-align: center;
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 6px;
    color: #64748b;
  }

  .empty-state strong {
    font-size: 14px;
    color: #334155;
  }

  .empty-state span {
    font-size: 12.5px;
    line-height: 1.45;
  }

  .empty-state.ok {
    color: #166534;
  }

  .empty-state.ok strong {
    color: #15803d;
  }

  .sheet-card {
    border: 1px solid #d5dfe9;
    border-radius: 8px;
    background: #fff;
    overflow: hidden;
    flex: none;
  }

  .sheet-card.needs-resubmit {
    border-color: #fca5a5;
  }

  .detailed-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    flex-wrap: wrap;
  }
  .doctype-select {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-size: 12px;
    font-weight: 600;
    color: #334155;
  }
  .doctype-select select {
    height: 25px;
    padding: 0 7px;
    font-weight: 500;
  }
  .sheet-card-bar {
    display: flex;
    align-items: stretch;
    background: #f1f5f9;
  }
  .sheet-card-head {
    flex: 1 1 0;
    min-width: 0;
    height: auto;
    display: flex;
    align-items: center;
    gap: 6px;
    flex-wrap: wrap;
    padding: 7px 11px;
    border: 0;
    border-radius: 0;
    background: transparent;
    text-align: left;
  }
  .rescan-tab-btn {
    flex: none;
    height: auto;
    padding: 0 10px;
    border: 0;
    border-left: 1px solid #dbe4ee;
    border-radius: 0;
    background: transparent;
    font-size: 11.5px;
    font-weight: 600;
    color: #0369a1;
  }
  .rescan-tab-btn:hover:not(:disabled) {
    background: #e0f2fe;
  }

  .sheet-card-head:hover {
    background: #e6eef7;
  }

  .caret {
    width: 12px;
    color: #475569;
  }

  .sheet-title {
    font-size: 13px;
    color: #0f172a;
  }

  .chip {
    font-size: 11px;
    font-weight: 600;
    padding: 1px 8px;
    border-radius: 999px;
    background: #e2e8f0;
    color: #334155;
  }

  .year-chip {
    background: #e0f2fe;
    color: #0369a1;
  }

  .multi-year-chip {
    background: #fee2e2;
    color: #991b1b;
  }

  .resubmit-chip {
    background: #dc2626;
    color: #fff;
  }

  .count-chip {
    margin-left: auto;
    background: #fee2e2;
    color: #991b1b;
  }

  .ignored-chip {
    margin-left: auto;
    background: #e2e8f0;
    color: #334155;
  }

  .issue-rows {
    display: flex;
    flex-direction: column;
    border-top: 1px solid #e2e8f0;
  }

  .issue-item-wrap {
    display: flex;
    align-items: center;
    gap: 6px;
    border-bottom: 1px solid #eef2f6;
    border-left: 3px solid transparent;
    background: #fff;
    padding-right: 10px;
  }

  .issue-item-wrap:last-child {
    border-bottom: 0;
  }

  .issue-item-wrap.sev-critical {
    border-left-color: #dc2626;
    background: #fffafa;
  }

  .issue-item-wrap.sev-error {
    border-left-color: #ea580c;
  }

  .issue-item-wrap.sev-warning {
    border-left-color: #d97706;
  }

  .issue-item-wrap.ignored {
    border-left-color: #94a3b8;
    background: #f8fafc;
  }

  .issue-row {
    flex: 1 1 0;
    min-width: 0;
    display: flex;
    align-items: flex-start;
    gap: 9px;
    height: auto;
    padding: 7px 10px;
    border: 0;
    border-radius: 0;
    background: transparent;
    text-align: left;
  }

  .issue-row:hover:not(:disabled) {
    background: #edf5fc;
  }

  .addr-pill {
    flex: none;
    min-width: 40px;
    text-align: center;
    font-size: 11px;
    font-weight: 700;
    padding: 2px 6px;
    border-radius: 4px;
    background: #ffedd5;
    color: #9a3412;
    font-variant-numeric: tabular-nums;
  }

  .addr-pill.crit-pill {
    background: #dc2626;
    color: #fff;
  }

  .addr-pill.warn-pill {
    background: #fef3c7;
    color: #92400e;
  }

  .issue-main {
    min-width: 0;
    flex: 1;
  }

  .issue-top-line {
    display: flex;
    align-items: baseline;
    gap: 7px;
    flex-wrap: wrap;
  }

  .issue-msg {
    font-size: 12.5px;
    font-weight: 600;
    color: #0f172a;
    white-space: normal;
  }

  .issue-cat {
    font-size: 11px;
    color: #64748b;
  }

  .issue-sample {
    margin-top: 2px;
    font-size: 11.5px;
    color: #64748b;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }

  .issue-action-btn {
    flex: none;
    height: 25px;
    padding: 0 9px;
    font-size: 11.5px;
    border-radius: 5px;
  }

  .ignore-btn {
    color: #475569;
    border-color: #cbd5e1;
  }

  .ignore-btn:hover:not(:disabled) {
    background: #f1f5f9;
    color: #0f172a;
  }

  .restore-btn {
    color: #166534;
    border-color: #86efac;
    background: #f0fdf4;
  }

  .confirm-banner {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding: 9px 18px;
    background: #fff5f5;
    border-top: 1px solid #fecaca;
    color: #7f1d1d;
    font-size: 12px;
    flex: none;
  }

  .confirm-banner.confirm-info {
    background: #eff6ff;
    border-top-color: #93c5fd;
    color: #1e3a8a;
  }

  .columns-panel {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    flex-wrap: wrap;
    padding: 9px 18px;
    background: #eff6ff;
    border-top: 1px solid #93c5fd;
    color: #1e3a8a;
    font-size: 12px;
    flex: none;
  }

  .cols-panel-top {
    display: flex;
    align-items: center;
    gap: 10px;
    flex-wrap: wrap;
  }

  .cols-sep {
    opacity: 0.45;
  }

  .cols-panel-btns {
    display: flex;
    align-items: center;
    gap: 6px;
    margin-left: auto;
  }

  button.active-cols-btn {
    background: #e2effa;
    border-color: #79add9;
    color: #0f4c81;
    font-weight: 600;
  }

  .confirm-btns {
    display: flex;
    gap: 6px;
    flex: none;
  }

  .audit-footer {
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
    padding: 11px 18px;
    border-top: 1px solid #e2e8f0;
    background: #f8fafc;
    flex: none;
  }

  .foot-checks {
    display: flex;
    align-items: center;
    gap: 14px;
    flex-wrap: wrap;
  }

  .chk {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-size: 12px;
    color: #334155;
    cursor: pointer;
  }

  .spacer {
    flex: 1;
  }

  button {
    font: inherit;
    height: 30px;
    padding: 0 12px;
    border: 1px solid #cbd5de;
    border-radius: 6px;
    background: #fff;
    color: inherit;
    cursor: pointer;
  }

  button:hover:not(:disabled) {
    background: #e6f0f7;
    border-color: #8aa8bf;
  }

  button.primary {
    background: #216b47;
    border-color: #216b47;
    color: #fff;
    font-weight: 600;
  }

  button.primary:hover:not(:disabled) {
    background: #1a583a;
    border-color: #1a583a;
  }

  button.danger {
    color: #a1281d;
    border-color: #e4b4af;
  }

  button.danger:hover:not(:disabled) {
    background: #fdf1f0;
    border-color: #cf857e;
  }

  button.danger-solid {
    background: #dc2626;
    border-color: #dc2626;
    color: #fff;
    font-weight: 600;
  }

  button.danger-solid:hover:not(:disabled) {
    background: #b91c1c;
    border-color: #b91c1c;
  }

  button:disabled {
    opacity: 0.5;
    cursor: default;
  }
</style>
