<script>
  import { onDestroy, onMount, tick } from 'svelte';
  import {
    googleAuthStatus,
    gsheetManagerBatchUpdate,
    gsheetManagerExportXlsx,
    gsheetManagerGridGet,
    gsheetManagerMetadata,
    gsheetManagerValuesFilter,
    gsheetManagerValuesGet,
    openGsheetInBrowser,
    saveManagerFile,
  } from './gsheet-api.js';
  import { loadSheetLinks, parseGoogleSheetUrl, removeSheetLink, saveSheetLink } from './gsheet-url.js';
  import {
    AUDIT_REPORT_TAB,
    DEFAULT_FORM_DELETE_FROM,
    DEFAULT_FORM_HIDE_FROM,
    REPORT_TABS,
    WIDTHS,
    formColumns,
    parseCell,
    props,
    recordName,
  } from './manager/sheet-ops.js';
  import {
    cleanName,
    countRows,
    planRenames,
    rangeTabs,
    sequenceRequest,
    tabColor,
    tabColorLabel,
    tabStatistics,
    tabsInScope,
  } from './manager/project-tools.js';
  import { buildAuditJobXlsx, readAuditReportXlsx } from './manager/excel-reports.js';
  import { choose, readExcel, closeFile } from './files.js';
  import { readReportTabIssues, updateReportRowsBatch } from './manager/report-sheet.js';
  import { DEFAULT_ELLIPSIS_COLUMNS, parseEllipsisColumns } from './manager/record-checks.js';
  import { SheetRunner } from './manager/sheet-runner.js';

  export let dark = false;
  export let activeSpreadsheetUrl = '';
  export let onopenaccount = () => {};
  export let onopentabinexcel = () => {};
  export let onjumptoerror = () => {};
  export let onreloadspreadsheet = () => {};
  export let onstatus = () => {};

  const PREFS_KEY = 'doi-chieu.manager.prefs.v1';
  const COUNTS_KEY_PREFIX = 'doi-chieu.manager.counts.';
  const JOB_KEY_PREFIX = 'doi-chieu.manager.job.';

  const SCOPES = ['Tab hồ sơ dạng số', 'Tab đã chọn', 'Tất cả tab'];
  const MODES = [
    'Chuẩn hóa form',
    'Áp dụng form mẫu',
    'Kiểm tra và chuẩn hóa số tờ',
    'Kiểm tra ký tự 3 chấm (...)',
    'Kiểm tra tổng quát',
    'Chạy lại số thứ tự',
    'Thống kê màu và hồ sơ thiếu',
    'Điền nội dung',
    'Xóa nội dung cột',
    'Bỏ cố định',
    'Sắp xếp tab',
  ];

  const apiAdapter = {
    metadata: sid => gsheetManagerMetadata(sid, true),
    valuesGet: (sid, ranges, render) => gsheetManagerValuesGet(sid, ranges, render),
    valuesFilter: (sid, filters, majorDimension, render) =>
      gsheetManagerValuesFilter(sid, filters, majorDimension, render),
    gridGet: (sid, ranges, fields) => gsheetManagerGridGet(sid, ranges, fields),
    batchUpdate: (sid, requests) => gsheetManagerBatchUpdate(sid, requests),
  };

  let subtab = 'tabs'; // 'tabs' | 'report' | 'projects' | 'logs'
  let links = [];
  let activeSid = '';
  let activeUrl = '';
  let projectTitle = '';
  let editable = false;
  let authSignedIn = false;
  let authEmail = '';
  let busy = false;
  let abortController = null;
  let progress = { value: 0, max: 1, text: 'Sẵn sàng' };

  let remote = new Map(); // sheetId -> tabProps
  let counts = {}; // String(sheetId) -> number
  let tabQuery = '';
  let selectedIds = new Set();
  let lastClickedId = null;

  let scope = 'Tab hồ sơ dạng số';
  let manageOpen = false;
  let mode = 'Chuẩn hóa form';
  let widthsText = WIDTHS.join(',');
  let formDeleteFrom = DEFAULT_FORM_DELETE_FROM;
  let formHideFrom = DEFAULT_FORM_HIDE_FROM;
  let trimRows = false;
  let templateName = '';
  let fillCell = 'E5';
  let fillText = '';
  let clearCell = 'G5';
  let keepKhuyet = false;
  let renumberCell = 'A5';
  let standaloneFolioCell = 'F5';
  let standaloneEllipsisColumns = DEFAULT_ELLIPSIS_COLUMNS.join(', ');
  let standaloneEllipsisFirstRow = '5';
  let descending = false;

  // Audit options
  let publishAuditReport = true;
  let checkSymbols = true;
  let symbolCell = 'B5';
  let checkDates = true;
  let dateCell = 'C5';
  let checkFolios = false;
  let folioCell = 'F5';
  let reportMissingFolioEnd = false;
  let checkAttachments = true;
  let attachmentCell = 'H5';
  let highlightBlankCodes = false;
  let checkAuthors = false;
  let authorCell = 'E5';
  let authorPhrase = '';
  let checkEllipsis = true;
  let ellipsisColumns = DEFAULT_ELLIPSIS_COLUMNS.join(', ');
  let ellipsisFirstRow = '5';
  let checkDuplicates = false;
  let duplicateLeft = 'B';
  let duplicateRight = 'D';
  let duplicateFirstRow = '5';

  const REPORT_ZOOM_MIN = 0.7;
  const REPORT_ZOOM_MAX = 1.8;
  const REPORT_ZOOM_STEP = 0.1;

  // Report tab state
  let reportSheetId = null;
  let auditIssues = [];
  let reportFilter = 'all'; // 'all' | 'pending' | 'solved' | 'notIt'
  let reportQuery = '';
  let reportZoom = 1;
  let reportBaseline = new Map(); // reportRow -> { solved, notIt }
  let pendingReportEdits = new Map(); // reportRow -> { reportRow, solved, notIt }
  let savingReportFlags = false;
  $: pendingReportCount = pendingReportEdits.size;

  function clampReportZoom(value) {
    const num = Number(value);
    if (!Number.isFinite(num)) return 1;
    return Math.round(Math.min(REPORT_ZOOM_MAX, Math.max(REPORT_ZOOM_MIN, num)) * 100) / 100;
  }

  let syncError = '';
  let toolsMenuOpen = false;
  let logs = [];
  let statsText = 'Chưa đếm dòng';
  let jobRevision = 0;

  // Modals
  let namesDialog;
  let namesSeparator = ', ';
  let namesCopyNotice = '';
  let statsDialog;
  let statsReport = null;
  let promptDialog;
  let promptState = null;
  let confirmDialog;
  let confirmState = null;
  let colorDialog;
  let chosenColor = '#FF0000';
  let linkDialog;
  let linkForm = { name: '', url: '', originalUrl: '', error: '' };
  let infoDialog;
  let infoState = { title: '', message: '' };

  function addLog(line) {
    const stamp = new Date().toLocaleTimeString('vi-VN', { hour12: false });
    logs = [...logs.slice(-999), `[${stamp}] ${line}`];
  }

  function tell(msg) {
    onstatus(msg);
  }

  function showInfo(title, message) {
    infoState = { title, message: String(message ?? '') };
    if (infoDialog && !infoDialog.open) infoDialog.showModal();
  }

  function askConfirm(title, message, danger = false) {
    return new Promise(resolve => {
      confirmState = { title, message, danger, resolve };
      if (confirmDialog && !confirmDialog.open) confirmDialog.showModal();
    });
  }

  function settleConfirm(answer) {
    if (confirmDialog?.open) confirmDialog.close();
    const resolve = confirmState?.resolve;
    confirmState = null;
    resolve?.(answer);
  }

  function askPrompts(title, fields) {
    return new Promise(resolve => {
      promptState = {
        title,
        fields: fields.map(f => ({ ...f, value: f.value ?? '' })),
        resolve,
      };
      if (promptDialog && !promptDialog.open) promptDialog.showModal();
    });
  }

  function settlePrompts(submit) {
    if (promptDialog?.open) promptDialog.close();
    const st = promptState;
    promptState = null;
    if (!submit || !st) {
      st?.resolve(null);
      return;
    }
    const out = {};
    for (const f of st.fields) out[f.key] = f.value;
    st.resolve(out);
  }

  function loadPrefs() {
    try {
      const saved = JSON.parse(localStorage.getItem(PREFS_KEY) || '{}');
      if (typeof saved.widthsText === 'string') widthsText = saved.widthsText;
      if (typeof saved.formDeleteFrom === 'string') formDeleteFrom = saved.formDeleteFrom;
      if (typeof saved.formHideFrom === 'string') formHideFrom = saved.formHideFrom;
      if (typeof saved.scope === 'string' && SCOPES.includes(saved.scope)) scope = saved.scope;
      if (typeof saved.activeSid === 'string') activeSid = saved.activeSid;
      if (typeof saved.reportZoom === 'number') reportZoom = clampReportZoom(saved.reportZoom);
      if (typeof saved.publishAuditReport === 'boolean') publishAuditReport = saved.publishAuditReport;
    } catch {}
  }

  function savePrefs() {
    try {
      localStorage.setItem(PREFS_KEY, JSON.stringify({
        widthsText,
        formDeleteFrom,
        formHideFrom,
        scope,
        activeSid,
        reportZoom,
        publishAuditReport,
      }));
    } catch {}
  }

  function loadCounts(sid) {
    if (!sid) return {};
    try {
      return JSON.parse(localStorage.getItem(COUNTS_KEY_PREFIX + sid) || '{}');
    } catch {
      return {};
    }
  }

  function saveCounts(sid, data) {
    if (!sid) return;
    try {
      localStorage.setItem(COUNTS_KEY_PREFIX + sid, JSON.stringify(data));
    } catch {}
  }

  function jobKey(sid) {
    return JOB_KEY_PREFIX + sid;
  }

  function loadJob(sid) {
    if (!sid) return null;
    try {
      const raw = localStorage.getItem(jobKey(sid));
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  }

  function saveJob(sid, job) {
    if (!sid) return;
    try {
      localStorage.setItem(jobKey(sid), JSON.stringify(job));
      jobRevision++;
    } catch {}
  }

  export function refreshLinks() {
    try {
      links = loadSheetLinks(localStorage).map(item => {
        const parsed = parseGoogleSheetUrl(item.url);
        return { ...item, sid: parsed.spreadsheetId };
      });
    } catch {
      links = [];
    }
    if (activeSpreadsheetUrl) {
      try {
        const cur = parseGoogleSheetUrl(activeSpreadsheetUrl);
        if (!activeSid) activeSid = cur.spreadsheetId;
      } catch {}
    }
    if (!activeSid && links.length) {
      activeSid = links[0].sid;
    }
    const found = links.find(l => l.sid === activeSid);
    activeUrl = found?.url || (activeSid ? `https://docs.google.com/spreadsheets/d/${activeSid}/edit` : '');
  }

  export async function refreshAuth() {
    try {
      const status = await googleAuthStatus();
      authSignedIn = Boolean(status?.signedIn);
      authEmail = status?.email || '';
    } catch {
      authSignedIn = false;
      authEmail = '';
    }
  }

  $: allTabsSorted = [...remote.values()].sort((a, b) => (a.index || 0) - (b.index || 0));
  $: filteredTabs = allTabsSorted.filter(tab => {
    const q = tabQuery.trim().toLowerCase();
    return !q || String(tab.title || '').toLowerCase().includes(q);
  });
  $: filteredAuditIssues = auditIssues.filter(item => {
    if (reportFilter === 'pending' && (item.solved || item.notIt)) return false;
    if (reportFilter === 'solved' && !item.solved) return false;
    if (reportFilter === 'notIt' && !item.notIt) return false;
    const q = reportQuery.trim().toLowerCase();
    if (!q) return true;
    return [item.category, item.tabName, item.cell, item.value, item.reason]
      .some(v => String(v || '').toLowerCase().includes(q));
  });
  $: auditStats = (() => {
    let solved = 0;
    let notIt = 0;
    let pending = 0;
    for (const item of auditIssues) {
      if (item.solved) solved++;
      if (item.notIt) notIt++;
      if (!item.solved && !item.notIt) pending++;
    }
    return { total: auditIssues.length, pending, solved, notIt };
  })();
  $: activeProject = links.find(l => l.sid === activeSid) || null;
  $: savedJob = (jobRevision, activeSid) ? loadJob(activeSid) : null;

  function updateRowStats() {
    const vals = Object.values(counts).filter(v => typeof v === 'number');
    if (!vals.length) {
      statsText = 'Chưa đếm dòng';
    } else {
      const totalRows = vals.reduce((s, v) => s + v, 0);
      statsText = `${vals.length} sheet | Tổng ${totalRows.toLocaleString('vi-VN')} dòng`;
    }
  }

  export async function syncProject(quiet = false, loadReport = false, discardReportEdits = false) {
    if (!activeSid) {
      if (!quiet) showInfo('Đồng bộ', 'Hãy thêm hoặc chọn một dự án Google Sheets trước.');
      return;
    }
    if (busy || savingReportFlags) return;
    busy = true;
    syncError = '';
    progress = { value: 0, max: 1, text: 'Đang đồng bộ danh sách tab…' };
    let phase = 'Đọc danh sách tab';
    try {
      await refreshAuth();
      if (!authSignedIn) throw Error('Chưa cấu hình tài khoản dịch vụ Google Sheets. Bấm Tài khoản… để cấu hình.');
      const data = await gsheetManagerMetadata(activeSid);
      if (!Array.isArray(data?.sheets)) throw Error('Google Sheets trả về danh sách tab không hợp lệ.');
      projectTitle = data.properties?.title || activeProject?.name || activeSid;
      editable = data.canEdit !== false;
      const next = new Map();
      for (const s of data.sheets || []) {
        const p = s.properties || {};
        next.set(p.sheetId, { ...p, merges: s.merges || [] });
      }
      remote = next;
      counts = loadCounts(activeSid);
      updateRowStats();
      const validIds = new Set([...next.keys()].map(String));
      selectedIds = new Set([...selectedIds].filter(id => validIds.has(id)));
      const reportTab = [...next.values()].find(t => t.title === AUDIT_REPORT_TAB) || null;
      if (!reportTab && reportSheetId != null && (!pendingReportEdits.size || discardReportEdits)) {
        reportSheetId = null;
        applyLoadedReport([], false);
      } else if (reportTab && loadReport && (!pendingReportEdits.size || discardReportEdits)) {
        phase = 'Đọc tab báo cáo lỗi';
        const loadedReport = await readReportTabIssues(apiAdapter, activeSid, reportTab);
        applyLoadedReport(loadedReport.items, false);
        reportSheetId = loadedReport.reportSheetId;
      }
      const stamp = new Date().toLocaleTimeString('vi-VN', { hour12: false });
      progress = { value: 1, max: 1, text: `Đã đồng bộ lúc ${stamp}` };
      if (!quiet) {
        addLog(`Đồng bộ "${projectTitle}": ${next.size} tab (${editable ? 'Có quyền sửa' : 'Chỉ đọc'}).`);
        tell(`Đã đồng bộ ${projectTitle}: ${next.size} tab.`);
      }
    } catch (e) {
      const msg = `${phase}: ${String(e?.message || e)}`;
      if (phase === 'Đọc danh sách tab') editable = false;
      syncError = msg;
      progress = { value: 0, max: 1, text: 'Lỗi đồng bộ' };
      addLog(`Lỗi đồng bộ: ${msg}`);
      if (!quiet) showInfo('Lỗi đồng bộ', msg);
    } finally {
      busy = false;
    }
  }

  function selectProjectBySid(sid) {
    if (busy || !sid) return;
    activeSid = sid;
    const found = links.find(l => l.sid === sid);
    activeUrl = found?.url || `https://docs.google.com/spreadsheets/d/${sid}/edit`;
    remote = new Map();
    editable = false;
    selectedIds = new Set();
    reportSheetId = null;
    applyLoadedReport([], false);
    projectTitle = found?.name || sid;
    counts = loadCounts(sid);
    updateRowStats();
    savePrefs();
    syncError = '';
  }

  function scopedTabs() {
    if (!activeSid || !remote.size) throw Error('Hãy đồng bộ bảng tính trước.');
    const tabs = tabsInScope(allTabsSorted, scope, selectedIds).filter(p => (p.sheetType || 'GRID') === 'GRID');
    if (!tabs.length) throw Error('Không có tab phù hợp với phạm vi đang chọn.');
    return tabs;
  }

  function buildEllipsisOptions(colsText, firstRowText) {
    const columns = parseEllipsisColumns(colsText);
    const rowStr = String(firstRowText ?? '').trim();
    if (!/^[1-9][0-9]{0,7}$/.test(rowStr) || Number(rowStr) > 10000000) {
      throw Error('Hàng bắt đầu phải là số nguyên từ 1 đến 10000000.');
    }
    return { columns, first_row: Number(rowStr) };
  }

  function buildJob() {
    const ids = scopedTabs()
      .filter(p => !REPORT_TABS.has(p.title))
      .map(p => p.sheetId);
    if (!ids.length) throw Error('Không có tab phù hợp.');
    const options = {
      batch: 100,
      descending,
      records_only: scope === 'Tab hồ sơ dạng số',
      trim: trimRows,
    };

    const modeMap = {
      'Chuẩn hóa form': 'form',
      'Áp dụng form mẫu': 'form',
      'Kiểm tra và chuẩn hóa số tờ': 'folios',
      'Kiểm tra ký tự 3 chấm (...)': 'ellipsis',
      'Kiểm tra tổng quát': 'audit',
      'Chạy lại số thứ tự': 'renumber',
      'Điền nội dung': 'fill',
      'Xóa nội dung cột': 'clear',
      'Bỏ cố định': 'unfreeze',
      'Sắp xếp tab': 'sort',
    };
    const jobMode = modeMap[mode];
    if (!jobMode) throw Error('Chế độ không hỗ trợ chạy lô.');

    if (jobMode === 'form') {
      const w = widthsText.split(',').map(x => Number(x.trim()));
      if (w.length !== 7 || w.some(x => !Number.isInteger(x) || x < 20 || x > 2000)) {
        throw Error('Nhập 7 độ rộng số nguyên từ 20 đến 2000 px.');
      }
      options.widths = w;
      const [delFrom, hideFrom] = formColumns({ delete_from: formDeleteFrom, hide_from: formHideFrom });
      options.delete_from = delFrom;
      options.hide_from = hideFrom;
      savePrefs();
      if (mode === 'Áp dụng form mẫu') {
        const tpl = allTabsSorted.find(p => p.title === templateName.trim());
        if (!tpl) throw Error('Không tìm thấy tab mẫu.');
        options.template = tpl.sheetId;
        const filtered = ids.filter(id => id !== tpl.sheetId);
        if (!filtered.length) throw Error('Không có tab đích.');
        return { sid: activeSid, mode: jobMode, options, ids: filtered, index: 0, pending: [], results: {} };
      }
    }

    if (jobMode === 'fill') {
      parseCell(fillCell);
      if (!fillText.trim()) throw Error('Nội dung điền không được trống.');
      options.cell = fillCell.trim().toUpperCase().replaceAll('$', '');
      options.text = fillText;
    }

    if (jobMode === 'clear') {
      parseCell(clearCell);
      options.cell = clearCell.trim().toUpperCase().replaceAll('$', '');
      options.keep_khuyet = keepKhuyet;
    }

    if (jobMode === 'folios') {
      parseCell(standaloneFolioCell);
      options.cell = standaloneFolioCell.trim().toUpperCase().replaceAll('$', '');
    }

    if (jobMode === 'ellipsis') {
      Object.assign(options, buildEllipsisOptions(standaloneEllipsisColumns, standaloneEllipsisFirstRow));
    }

    if (jobMode === 'renumber') {
      parseCell(renumberCell);
      options.cell = renumberCell.trim().toUpperCase().replaceAll('$', '');
    }

    if (jobMode === 'audit') {
      const checks = {};
      for (const [key, enabled, cellVal] of [
        ['symbols', checkSymbols, symbolCell],
        ['dates', checkDates, dateCell],
        ['folios', checkFolios, folioCell],
        ['attachment_codes', checkAttachments, attachmentCell],
        ['authors', checkAuthors, authorCell],
      ]) {
        if (!enabled) continue;
        parseCell(cellVal);
        const entry = { cell: cellVal.trim().toUpperCase().replaceAll('$', '') };
        if (key === 'folios') entry.report_missing_end = reportMissingFolioEnd;
        if (key === 'attachment_codes') entry.highlight_blanks = highlightBlankCodes;
        if (key === 'authors') {
          if (!authorPhrase.trim()) throw Error('Nhập tên xã hoặc cụm từ cần tìm.');
          entry.phrase = authorPhrase.trim();
        }
        checks[key] = entry;
      }
      if (checkEllipsis) {
        checks.ellipsis = buildEllipsisOptions(ellipsisColumns, ellipsisFirstRow);
      }
      if (checkDuplicates) {
        const cols = [duplicateLeft, duplicateRight].map(c => c.trim().toUpperCase());
        if (cols.some(c => !/^[A-Z]{1,3}$/.test(c)) || cols[0] === cols[1]) {
          throw Error('Nhập hai cột khác nhau từ A đến ZZZ, ví dụ B và D.');
        }
        const rowStr = duplicateFirstRow.trim();
        if (!/^[1-9][0-9]{0,7}$/.test(rowStr) || Number(rowStr) > 10000000) {
          throw Error('Hàng bắt đầu phải là số nguyên từ 1 đến 10000000.');
        }
        checks.duplicates = { columns: cols, first_row: Number(rowStr) };
      }
      if (!Object.keys(checks).length) throw Error('Chọn ít nhất một mục kiểm tra.');
      options.checks = checks;
      options.publish_report = publishAuditReport;
    }

    return { sid: activeSid, mode: jobMode, options, ids, index: 0, pending: [], results: {} };
  }

  function jobConfirmationNote(job) {
    const opt = job.options || {};
    if (job.mode === 'fill') return `GHI ĐÈ cả giá trị và công thức từ ${opt.cell} trở xuống.`;
    if (job.mode === 'clear') {
      return `XÓA giá trị và công thức từ ${opt.cell} trở xuống.` + (opt.keep_khuyet ? ' Giữ ô bắt đầu bằng “khuyết”.' : '');
    }
    if (job.mode === 'folios') {
      return `Chuẩn hóa số tờ và tô nền đỏ các ô lỗi từ ${opt.cell} đến hàng cuối có dữ liệu.`;
    }
    if (job.mode === 'ellipsis') {
      const cols = (opt.columns || DEFAULT_ELLIPSIS_COLUMNS).join(', ');
      const row = opt.first_row || 5;
      return [
        `• Tô đỏ các ô chứa “...” / “…” trong các cột ${cols} từ hàng ${row} trở xuống.`,
        `• Tạo / cập nhật tab báo cáo "${AUDIT_REPORT_TAB}" trên Google Sheets với 2 ô tích chọn & link đi tới ô lỗi.`,
        '• Xuất báo cáo Excel tổng hợp lỗi sau khi hoàn tất.',
      ].join('\n');
    }
    if (job.mode === 'renumber') {
      return `Đánh lại STT (1, 2, 3…) từ ${opt.cell} đến dòng dữ liệu cuối cùng trên mỗi tab.`;
    }
    if (job.mode === 'audit') {
      const c = opt.checks || {};
      const lines = [];
      if (c.symbols) lines.push(`• Số, ký hiệu từ ${c.symbols.cell} (tô đỏ 2 ô lỗi & ô trống)`);
      if (c.dates) lines.push(`• Ngày tháng từ ${c.dates.cell} (chuẩn hóa dd/mm/yyyy, tô đỏ lỗi)`);
      if (c.folios) {
        lines.push(
          `• Số tờ từ ${c.folios.cell} (chuẩn hóa khoảng, tô đỏ lỗi${c.folios.report_missing_end === false ? ', bỏ qua thiếu mốc kết thúc' : ''})`,
        );
      }
      if (c.attachment_codes) lines.push(`• Mã kèm theo từ ${c.attachment_codes.cell}` + (c.attachment_codes.highlight_blanks ? ' (tô đỏ ô trống)' : ''));
      if (c.authors) lines.push(`• Tác giả từ ${c.authors.cell} (thiếu “${c.authors.phrase}”)`);
      if (c.ellipsis) {
        const cols = (c.ellipsis.columns || DEFAULT_ELLIPSIS_COLUMNS).join(', ');
        lines.push(`• Ký tự 3 chấm (“...” / “…”): cột ${cols} từ hàng ${c.ellipsis.first_row || 5} (tô đỏ ô lỗi)`);
      }
      if (c.duplicates) lines.push(`• Trùng thừa cột ${c.duplicates.columns.join(' & ')} từ hàng ${c.duplicates.first_row}`);
      if (opt.publish_report !== false) {
        lines.push(`• Tạo / cập nhật tab báo cáo "${AUDIT_REPORT_TAB}" trên Google Sheets.`);
      } else {
        lines.push('• Hiển thị báo cáo lỗi trong ứng dụng.');
      }
      lines.push('• Xuất báo cáo Excel tổng hợp lỗi sau khi hoàn tất.');
      return lines.join('\n');
    }
    if (job.mode === 'form') {
      const [delFrom, hideFrom] = formColumns(opt);
      const lines = ['• Ghi lại 3 dòng tiêu đề, STT, khoảng số tờ và định dạng.'];
      if (opt.template === undefined) lines.push('• Đặt toàn bộ chữ trong mỗi tab thành màu đen.');
      if (delFrom) lines.push(`• XÓA cột từ ${delFrom} trở đi.`);
      if (hideFrom) lines.push(`• Ẩn các cột từ ${hideFrom} trở đi.`);
      if (opt.trim) lines.push('• Cắt hàng đuôi trống.');
      return lines.join('\n');
    }
    return '';
  }

  async function runRunnerJob(job, preview, exportExcel = false) {
    if (busy) return;
    busy = true;
    abortController = new AbortController();
    subtab = 'logs';
    progress = { value: job.index || 0, max: Math.max(1, job.ids?.length || 1), text: 'Đang xử lý…' };
    try {
      const runner = new SheetRunner(
        apiAdapter,
        job.sid,
        abortController.signal,
        line => addLog(line),
        (n, total, msg) => {
          progress = { value: n, max: Math.max(1, total), text: msg };
        },
      );
      const result = await runner.run(job, j => saveJob(job.sid, j), preview);
      const countsMap = {};
      for (const r of Object.values(result.results || {})) {
        countsMap[r.status] = (countsMap[r.status] || 0) + 1;
      }
      const summary = `${preview ? 'Xem trước' : 'Kết quả'}: ${result.index}/${result.ids.length} tab | ` +
        Object.entries(countsMap).map(([k, v]) => `${k}: ${v}`).join(', ');
      addLog(summary);
      progress = { value: result.index, max: Math.max(1, result.ids.length), text: summary };
      tell(summary);

      let exportedPath = null;
      if (['audit', 'ellipsis'].includes(result.mode) && result.reportTabItems) {
        reportSheetId = preview ? null : (result.reportSheetId ?? null);
        applyLoadedReport(result.reportTabItems, false);
        if (!preview && result.index === result.ids.length) {
          subtab = 'report';
        }
      }
      if (exportExcel && result.index === result.ids.length) {
        const exportJob = result.mode === 'folios'
          ? {
              ...result,
              results: Object.fromEntries(
                Object.entries(result.results || {}).map(([gid, tab]) => [
                  gid,
                  { ...tab, issues: (tab.issues || []).map(issue => ({ ...issue, category: 'Số tờ' })) },
                ]),
              ),
            }
          : result;
        const filenameMap = {
          folios: 'loi_so_to.xlsx',
          ellipsis: 'loi_ky_tu_3_cham.xlsx',
        };
        const defaultFilename = filenameMap[result.mode] || 'kiem_tra_tong_quat.xlsx';
        const bytes = await buildAuditJobXlsx(exportJob);
        exportedPath = await saveManagerFile(defaultFilename, 'Excel', ['xlsx'], bytes);
        if (exportedPath) addLog('Đã xuất báo cáo Excel: ' + exportedPath);
      }

      if (!preview) {
        busy = false;
        await syncProject(true);
        onreloadspreadsheet(job.sid);
      }
      showInfo(
        preview ? 'Xem trước' : 'Hoàn tất',
        summary + (exportedPath ? `\nĐã lưu báo cáo: ${exportedPath}` : ''),
      );
    } catch (e) {
      const msg = String(e?.message || e);
      addLog('LỖI: ' + msg);
      showInfo('Quản lý tab', msg);
    } finally {
      abortController = null;
      busy = false;
    }
  }

  async function startManage(preview) {
    if (mode === 'Thống kê màu và hồ sơ thiếu') {
      await showTabStatistics();
      return;
    }
    if (!preview && !editable) {
      showInfo('Quyền truy cập', 'Bảng tính đang ở chế độ chỉ đọc.');
      return;
    }
    try {
      const job = buildJob();
      if (!preview) {
        const old = loadJob(activeSid);
        if (old?.pending?.length) {
          throw Error('Checkpoint có ghi chưa xác nhận. Kiểm tra Google Sheets trước khi chạy lượt mới.');
        }
        if (old && old.index < old.ids.length) {
          const ok = await askConfirm('Lượt chưa hoàn tất', 'Bỏ tiến độ cũ và tạo lượt mới?');
          if (!ok) return;
        }
        const note = jobConfirmationNote(job);
        const ok = await askConfirm(
          'Xác nhận thực thi',
          `${mode} — ${job.ids.length} tab\nBảng tính: ${projectTitle || activeSid}${note ? '\n\n' + note : ''}\n\nNên sao lưu trước. Tiếp tục?`,
          true,
        );
        if (!ok) return;
      }
      await runRunnerJob(job, preview, !preview && ['audit', 'ellipsis'].includes(job.mode));
    } catch (e) {
      showInfo('Quản lý tab', String(e?.message || e));
    }
  }

  async function exportCheckPreview(targetMode, errTitle) {
    if (busy) return;
    const prevMode = mode;
    try {
      mode = targetMode;
      const job = buildJob();
      mode = prevMode;
      await runRunnerJob(job, true, true);
    } catch (e) {
      mode = prevMode;
      showInfo(errTitle, String(e?.message || e));
    }
  }

  function applyLoadedReport(items, preservePending = false) {
    const list = Array.isArray(items) ? items : [];
    const base = new Map();
    for (const it of list) {
      if (it.reportRow) {
        base.set(it.reportRow, { solved: Boolean(it.solved), notIt: Boolean(it.notIt) });
      }
    }
    reportBaseline = base;
    if (!preservePending) {
      pendingReportEdits = new Map();
      auditIssues = list;
      return;
    }
    const nextPending = new Map();
    const merged = list.map(it => {
      const pending = it.reportRow ? pendingReportEdits.get(it.reportRow) : null;
      if (!pending) return it;
      const b = base.get(it.reportRow);
      if (b && b.solved === pending.solved && b.notIt === pending.notIt) {
        return it;
      }
      nextPending.set(it.reportRow, pending);
      return { ...it, solved: pending.solved, notIt: pending.notIt };
    });
    pendingReportEdits = nextPending;
    auditIssues = merged;
  }

  function setReportZoom(next) {
    const clamped = clampReportZoom(next);
    if (clamped === reportZoom) return;
    reportZoom = clamped;
    savePrefs();
  }

  function handleReportWheel(event) {
    if (!event.ctrlKey && !event.metaKey) return;
    event.preventDefault();
    setReportZoom(reportZoom + (event.deltaY < 0 ? REPORT_ZOOM_STEP : -REPORT_ZOOM_STEP));
  }

  async function reloadReportTabFromSheet() {
    if (busy || savingReportFlags || !activeSid) return;
    if (pendingReportEdits.size) {
      const ok = await askConfirm(
        'Chưa đồng bộ báo cáo',
        `Đang có ${pendingReportEdits.size} dòng thay đổi chưa lưu lên Google Sheets. Tải lại từ trang tính sẽ bỏ các thay đổi cục bộ này?`,
      );
      if (!ok) return;
    }
    await syncProject(false, true, true);
    if (auditIssues.length) subtab = 'report';
  }

  async function loadLocalReport() {
    if (busy || savingReportFlags) return;
    busy = true;
    let file;
    try {
      file = await choose('excel');
      if (!file) return;
      const items = await readAuditReportXlsx(await readExcel(file.id));
      if (pendingReportEdits.size && !await askConfirm(
        'Chưa đồng bộ báo cáo',
        'Mở báo cáo từ máy sẽ bỏ các đánh dấu trên bảng tính đang chờ lưu. Tiếp tục?',
      )) return;
      reportSheetId = null;
      applyLoadedReport(items, false);
      reportQuery = '';
      reportFilter = 'all';
      const message = `Đã tải ${file.name} · ${items.length} lỗi.`;
      progress = { value: 1, max: 1, text: message };
      tell(message);
    } catch (e) {
      showInfo('Tải báo cáo từ máy', String(e?.message || e));
    } finally {
      if (file) await closeFile(file).catch(() => {});
      busy = false;
    }
  }

  function toggleIssueFlag(item, field) {
    if (busy || savingReportFlags || !activeSid) return;
    const nextSolved = field === 'solved' ? !item.solved : Boolean(item.solved);
    const nextNotIt = field === 'notIt' ? !item.notIt : Boolean(item.notIt);

    item.solved = nextSolved;
    item.notIt = nextNotIt;
    auditIssues = auditIssues;

    if (!reportSheetId || !item.reportRow || !editable) return;
    const base = reportBaseline.get(item.reportRow) || { solved: false, notIt: false };
    const nextPending = new Map(pendingReportEdits);
    if (base.solved === nextSolved && base.notIt === nextNotIt) {
      nextPending.delete(item.reportRow);
    } else {
      nextPending.set(item.reportRow, {
        reportRow: item.reportRow,
        solved: nextSolved,
        notIt: nextNotIt,
      });
    }
    pendingReportEdits = nextPending;
  }

  export async function saveReportFlags() {
    if (busy || savingReportFlags || !activeSid) return false;
    if (!pendingReportEdits.size) {
      tell('Không có thay đổi trạng thái lỗi nào cần đồng bộ.');
      return false;
    }
    if (!reportSheetId) {
      showInfo('Đồng bộ báo cáo', `Chưa có tab "${AUDIT_REPORT_TAB}" trên Google Sheets. Hãy chạy Kiểm tra tổng quát trước.`);
      return false;
    }
    if (remote.get(reportSheetId)?.title !== AUDIT_REPORT_TAB) {
      showInfo('Đồng bộ báo cáo', 'Tab báo cáo đã đổi. Hãy kiểm tra các thay đổi đang chờ trước khi tải lại báo cáo.');
      return false;
    }
    if (!editable) {
      showInfo('Quyền truy cập', 'Bảng tính đang ở chế độ chỉ đọc.');
      return false;
    }
    const entries = [...pendingReportEdits.values()].sort((a, b) => a.reportRow - b.reportRow);
    savingReportFlags = true;
    progress = { value: 0, max: 1, text: `Đang đồng bộ ${entries.length} dòng báo cáo…` };
    try {
      await updateReportRowsBatch(apiAdapter, activeSid, reportSheetId, entries);
      const nextBase = new Map(reportBaseline);
      for (const entry of entries) {
        nextBase.set(entry.reportRow, { solved: entry.solved, notIt: entry.notIt });
      }
      reportBaseline = nextBase;
      pendingReportEdits = new Map();
      const msg = `Đã đồng bộ ${entries.length} dòng trạng thái lỗi lên Google Sheets.`;
      progress = { value: 1, max: 1, text: msg };
      addLog(msg);
      tell(msg);
      onreloadspreadsheet(activeSid);
      return true;
    } catch (e) {
      const msg = String(e?.message || e);
      progress = { value: 0, max: 1, text: 'Lỗi đồng bộ trạng thái lỗi' };
      showInfo('Đồng bộ trạng thái lỗi', msg);
      return false;
    } finally {
      savingReportFlags = false;
    }
  }

  export function handleShortcut(code, event) {
    if (code === 'Mod+S') {
      if (pendingReportEdits.size > 0) {
        void saveReportFlags();
      } else {
        void syncProject(false, subtab === 'report');
      }
      return true;
    }
    if (subtab === 'report' && (event?.ctrlKey || event?.metaKey) && !event?.altKey) {
      const key = event.key;
      const kcode = event.code;
      if (key === '+' || key === '=' || kcode === 'Equal' || kcode === 'NumpadAdd') {
        setReportZoom(reportZoom + REPORT_ZOOM_STEP);
        return true;
      }
      if (key === '-' || key === '_' || kcode === 'Minus' || kcode === 'NumpadSubtract') {
        setReportZoom(reportZoom - REPORT_ZOOM_STEP);
        return true;
      }
      if (key === '0' || kcode === 'Digit0' || kcode === 'Numpad0') {
        setReportZoom(1);
        return true;
      }
    }
    return false;
  }

  function jumpToIssue(item) {
    const sid = item.sid || activeSid;
    if (!sid) {
      showInfo('Đi tới ô lỗi', 'Báo cáo thiếu liên kết Google Sheets. Hãy chọn dự án chứa tab này.');
      return;
    }
    const targetTab = !item.gid && sid === activeSid && allTabsSorted.find(t => t.title === item.tabName);
    const gid = item.gid || (targetTab ? String(targetTab.sheetId) : '');
    if (!gid) {
      showInfo('Đi tới ô lỗi', `Không tìm thấy tab “${item.tabName}” trong bảng tính.`);
      return;
    }
    onjumptoerror({ sid, gid, tabName: item.tabName, cell: item.cell });
  }

  async function resumeManage() {
    const job = loadJob(activeSid);
    if (!job) return showInfo('Tiếp tục', 'Chưa có lượt chạy nào được lưu.');
    if (job.pending?.length) return showInfo('Tiếp tục', 'Có ghi API chưa xác nhận. Kiểm tra Google Sheets trước khi chạy lại.');
    if (job.index >= job.ids.length) return showInfo('Tiếp tục', 'Lượt đã hoàn tất.');
    const ok = await askConfirm('Tiếp tục', `Tiếp tục ${job.mode}: ${job.index}/${job.ids.length} tab?\n${jobConfirmationNote(job)}`);
    if (ok) await runRunnerJob(job, false, job.mode === 'audit');
  }

  async function retryManage() {
    const job = loadJob(activeSid);
    if (!job) return showInfo('Chạy lại lỗi', 'Chưa có lượt chạy nào được lưu.');
    if (job.pending?.length) return showInfo('Chạy lại lỗi', 'Có ghi API chưa xác nhận.');
    if (job.index < job.ids.length) return showInfo('Chạy lại lỗi', 'Hãy tiếp tục lượt đang dở trước.');
    const failedIds = Object.entries(job.results || {})
      .filter(([, r]) => r.status === 'LỖI')
      .map(([id]) => Number(id));
    if (!failedIds.length) return showInfo('Chạy lại lỗi', 'Không có tab lỗi cần chạy lại.');
    const ok = await askConfirm('Chạy lại lỗi', `Chạy lại ${failedIds.length} tab lỗi?`);
    if (!ok) return;
    const nextJob = { ...job, ids: failedIds, index: 0, results: {}, pending: [] };
    await runRunnerJob(nextJob, false, nextJob.mode === 'audit');
  }

  async function exportCheckpointCsv() {
    const job = loadJob(activeSid);
    if (!job) return showInfo('Báo cáo CSV', 'Chưa có kết quả lượt chạy.');
    const lines = [['ID', 'Tab', 'Kết quả', 'Chi tiết']];
    for (const [id, r] of Object.entries(job.results || {})) {
      lines.push([id, r.name, r.status, r.detail]);
    }
    for (const id of job.pending || []) {
      lines.push([id, '', 'CHƯA XÁC NHẬN', 'Kiểm tra Google Sheets trước khi chạy lại']);
    }
    const csv = '\ufeff' + lines.map(row =>
      row.map(v => `"${String(v ?? '').replaceAll('"', '""')}"`).join(','),
    ).join('\r\n');
    const saved = await saveManagerFile(
      'bao_cao_quan_ly_tab.csv',
      'CSV',
      ['csv'],
      new TextEncoder().encode(csv),
    );
    if (saved) addLog('Đã xuất báo cáo CSV: ' + saved);
  }

  async function showTabStatistics() {
    if (busy || !activeSid) return;
    await syncProject(true);
    if (!remote.size) return;
    const tabs = tabsInScope(allTabsSorted, scope, selectedIds);
    const { colors, last, missing } = tabStatistics(tabs);
    statsReport = {
      title: `${projectTitle || activeSid} — ${scope} (${tabs.length} sheet)`,
      colors: [...colors.entries()].sort((a, b) => {
        if (a[0] === null) return 1;
        if (b[0] === null) return -1;
        return String(a[0]).localeCompare(String(b[0]));
      }),
      last,
      missing,
      missingCount: missing.reduce((s, [a, b]) => s + (b - a + 1), 0),
    };
    statsDialog?.showModal();
  }

  function openSheetNamesDialog() {
    if (!remote.size) return showInfo('Tên tab', 'Đồng bộ bảng tính trước.');
    namesCopyNotice = '';
    namesDialog?.showModal();
  }

  $: sheetNamesOutput = (() => {
    const titles = allTabsSorted.map(t => t.title);
    return `${titles.join(namesSeparator)}\nTổng ${titles.length} file`;
  })();

  async function copySheetNamesText() {
    try {
      await navigator.clipboard.writeText(sheetNamesOutput);
      namesCopyNotice = 'Đã sao chép danh sách tên tab.';
    } catch {
      namesCopyNotice = 'Không sao chép được vào clipboard.';
    }
  }

  async function exportSheetNamesTxt() {
    const saved = await saveManagerFile(
      'ten_tab.txt',
      'Văn bản',
      ['txt'],
      new TextEncoder().encode(sheetNamesOutput),
    );
    if (saved) namesCopyNotice = 'Đã lưu: ' + saved;
  }

  async function renameSelectedTab() {
    if (busy || !editable) return;
    if (selectedIds.size !== 1) return showInfo('Đổi tên tab', 'Chọn đúng một tab trong bảng.');
    const gid = Number([...selectedIds][0]);
    const tab = remote.get(gid);
    if (!tab) return;
    const res = await askPrompts('Đổi tên tab', [{ key: 'name', label: 'Tên mới:', value: tab.title }]);
    if (!res) return;
    const nextName = res.name.trim();
    if (!nextName || nextName === tab.title) return;
    await applyRenameChanges(new Map([[gid, nextName]]));
  }

  async function applyRenameChanges(changes) {
    try {
      const req = planRenames(allTabsSorted, changes);
      if (!req.length) return;
      const preview = [...changes.entries()].slice(0, 15).map(([id, n]) => `${remote.get(id)?.title} → ${n}`).join('\n');
      const ok = await askConfirm(
        'Xác nhận đổi tên',
        `${changes.size} sheet:\n${preview}${changes.size > 15 ? '\n…' : ''}\n\nTiếp tục?`,
      );
      if (!ok) return;
      busy = true;
      await gsheetManagerBatchUpdate(activeSid, req);
      addLog(`Đã đổi tên ${changes.size} tab.`);
      busy = false;
      await syncProject(true);
      onreloadspreadsheet(activeSid);
    } catch (e) {
      busy = false;
      showInfo('Đổi tên tab', String(e?.message || e));
    }
  }

  async function deleteSelectedTabs() {
    if (busy || !editable) return;
    const targets = allTabsSorted.filter(t => selectedIds.has(String(t.sheetId)));
    if (!targets.length) return showInfo('Xóa sheet', 'Hãy chọn ít nhất một tab trong bảng.');
    const remaining = allTabsSorted.filter(t => !selectedIds.has(String(t.sheetId)));
    if (!remaining.some(t => !t.hidden)) {
      return showInfo('Xóa sheet', 'Phải giữ lại ít nhất một sheet hiển thị.');
    }
    const ok = await askConfirm(
      'Xác nhận XÓA sheet',
      `Xóa vĩnh viễn ${targets.length} sheet:\n${targets.map(t => t.title).join('\n')}\n\nDữ liệu trên các sheet này sẽ bị mất. Tiếp tục?`,
      true,
    );
    if (!ok) return;
    busy = true;
    try {
      const req = targets.map(t => ({ deleteSheet: { sheetId: t.sheetId } }));
      await gsheetManagerBatchUpdate(activeSid, req);
      addLog(`Đã xóa ${targets.length} tab: ${targets.map(t => t.title).join(', ')}`);
      selectedIds = new Set();
      busy = false;
      await syncProject(true);
      onreloadspreadsheet(activeSid);
    } catch (e) {
      busy = false;
      showInfo('Xóa sheet', String(e?.message || e));
    }
  }

  async function cleanTabNames() {
    toolsMenuOpen = false;
    try {
      const tabs = scopedTabs();
      const res = await askPrompts('Chuẩn hóa tên tab', [
        { key: 'remove', label: 'Chuỗi cần xóa (ví dụ "Bản sao của ", để trống nếu chỉ chuẩn hóa):', value: '' },
      ]);
      if (!res) return;
      const changes = new Map();
      for (const tab of tabs) {
        const cleaned = cleanName(tab.title, res.remove);
        if (cleaned !== tab.title) changes.set(tab.sheetId, cleaned);
      }
      if (!changes.size) return showInfo('Chuẩn hóa tên', 'Không có tên tab nào cần thay đổi.');
      await applyRenameChanges(changes);
    } catch (e) {
      showInfo('Chuẩn hóa tên', String(e?.message || e));
    }
  }

  async function paintTabs(clear) {
    toolsMenuOpen = false;
    try {
      const tabs = scopedTabs();
      if (!editable) throw Error('Cần quyền chỉnh sửa.');
      let rgb = null;
      if (!clear) {
        colorDialog?.showModal();
        return;
      }
      const ok = await askConfirm('Xóa màu tab', `Xóa màu ${tabs.length} sheet theo phạm vi đang chọn?`);
      if (!ok) return;
      await executePaintTabs(tabs, null);
    } catch (e) {
      showInfo('Màu tab', String(e?.message || e));
    }
  }

  async function confirmColorPaint() {
    colorDialog?.close();
    try {
      const tabs = scopedTabs();
      const hex = chosenColor.replace('#', '');
      const rgb = {
        red: parseInt(hex.slice(0, 2), 16) / 255,
        green: parseInt(hex.slice(2, 4), 16) / 255,
        blue: parseInt(hex.slice(4, 6), 16) / 255,
      };
      const ok = await askConfirm('Tô màu tab', `Tô màu ${chosenColor.toUpperCase()} cho ${tabs.length} sheet?`);
      if (!ok) return;
      await executePaintTabs(tabs, rgb);
    } catch (e) {
      showInfo('Màu tab', String(e?.message || e));
    }
  }

  async function executePaintTabs(tabs, rgb) {
    busy = true;
    try {
      const req = tabs.map(t =>
        rgb
          ? props(t.sheetId, 'tabColorStyle', { tabColorStyle: { rgbColor: rgb } })
          : props(t.sheetId, 'tabColorStyle,tabColor'),
      );
      await gsheetManagerBatchUpdate(activeSid, req);
      addLog(`${rgb ? 'Đã tô màu' : 'Đã xóa màu'} ${tabs.length} tab.`);
      busy = false;
      await syncProject(true);
      onreloadspreadsheet(activeSid);
    } catch (e) {
      busy = false;
      showInfo('Màu tab', String(e?.message || e));
    }
  }

  async function renumberTabs() {
    toolsMenuOpen = false;
    try {
      const tabs = scopedTabs();
      if (!editable) throw Error('Cần quyền chỉnh sửa.');
      const res = await askPrompts('Đánh lại STT', [{ key: 'start', label: 'Ô bắt đầu (mặc định A5):', value: 'A5' }]);
      if (!res) return;
      parseCell(res.start);
      const ok = await askConfirm(
        'Đánh lại STT',
        `Ghi đè cột STT từ ${res.start.toUpperCase()} đến dòng dữ liệu cuối cùng trên ${tabs.length} sheet?`,
        true,
      );
      if (!ok) return;
      busy = true;
      abortController = new AbortController();
      const runner = new SheetRunner(apiAdapter, activeSid, abortController.signal, addLog, (n, t, m) => {
        progress = { value: n, max: Math.max(1, t), text: m };
      });
      const req = [];
      for (let offset = 0; offset < tabs.length; offset += 20) {
        const batch = tabs.slice(offset, offset + 20);
        const vals = await runner.values(batch, 'FORMULA');
        for (const p of batch) {
          const r = sequenceRequest(p, vals.get(p.sheetId) || [], res.start);
          if (r) req.push(r);
        }
        progress = { value: Math.min(tabs.length, offset + batch.length), max: tabs.length, text: 'Đang đọc dữ liệu STT…' };
      }
      let completed = 0;
      let batch = [];
      let size = 0;
      for (const r of req) {
        const len = JSON.stringify(r).length;
        if (batch.length && (batch.length >= 100 || size + len > 1500000)) {
          await runner.write(batch);
          completed += batch.length;
          addLog(`STT: đã xác nhận ${completed} sheet`);
          batch = [];
          size = 0;
        }
        batch.push(r);
        size += len;
      }
      if (batch.length) {
        await runner.write(batch);
        completed += batch.length;
      }
      addLog(`Đánh STT xong: ${completed} sheet.`);
      showInfo('Đánh lại STT', `Đã xử lý ${completed} sheet.`);
    } catch (e) {
      showInfo('Đánh lại STT', String(e?.message || e));
    } finally {
      abortController = null;
      busy = false;
    }
  }

  async function countTabRows(ranged = false) {
    toolsMenuOpen = false;
    try {
      let tabs;
      if (ranged) {
        if (!activeSid || !remote.size) throw Error('Đồng bộ bảng tính trước.');
        const res = await askPrompts('Đếm dòng từ… đến…', [
          { key: 'start', label: 'Tên hồ sơ bắt đầu:', value: '' },
          { key: 'end', label: 'Tên hồ sơ kết thúc:', value: '' },
        ]);
        if (!res) return;
        const recordTabs = allTabsSorted.filter(p => recordName(p.title) && (p.sheetType || 'GRID') === 'GRID');
        tabs = rangeTabs(recordTabs, res.start.trim(), res.end.trim());
      } else {
        tabs = scopedTabs();
      }
      busy = true;
      abortController = new AbortController();
      const runner = new SheetRunner(apiAdapter, activeSid, abortController.signal, addLog);
      const nextCounts = { ...counts };
      let sum = 0;
      for (let offset = 0; offset < tabs.length; offset += 20) {
        const batch = tabs.slice(offset, offset + 20);
        const vals = await runner.values(batch, 'FORMULA');
        for (const p of batch) {
          const n = countRows(vals.get(p.sheetId) || []);
          nextCounts[String(p.sheetId)] = n;
          sum += n;
        }
        const done = Math.min(tabs.length, offset + batch.length);
        progress = { value: done, max: tabs.length, text: `Đang đếm ${done}/${tabs.length} tab` };
      }
      counts = nextCounts;
      saveCounts(activeSid, counts);
      updateRowStats();
      const msg = `${tabs.length} sheet | Tổng: ${sum.toLocaleString('vi-VN')} dòng (từ hàng 5)`;
      addLog('Đếm dòng: ' + msg);
      showInfo('Thống kê dòng', msg);
    } catch (e) {
      showInfo('Đếm dòng', String(e?.message || e));
    } finally {
      abortController = null;
      busy = false;
    }
  }

  async function backupXlsx() {
    if (busy || !activeSid) return;
    busy = true;
    progress = { value: 0, max: 1, text: 'Đang tải bản sao XLSX…' };
    try {
      const stamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
      const defaultName = `${(projectTitle || activeSid).replace(/[\\/:*?"<>|]/g, '_')}_${stamp}.xlsx`;
      const saved = await gsheetManagerExportXlsx(activeSid, defaultName);
      if (saved) {
        addLog('Đã lưu bản sao XLSX: ' + saved);
        showInfo('Sao lưu XLSX', 'Đã lưu bản sao tại:\n' + saved);
      }
    } catch (e) {
      const msg = String(e?.message || e);
      addLog('Lỗi sao lưu XLSX: ' + msg);
      showInfo('Sao lưu XLSX', msg);
    } finally {
      busy = false;
      progress = { value: 1, max: 1, text: 'Sẵn sàng' };
    }
  }

  function openLinkModal(item = null) {
    linkForm = {
      name: item?.name || '',
      url: item?.url || '',
      originalUrl: item?.url || '',
      error: '',
    };
    linkDialog?.showModal();
  }

  async function saveLinkModal() {
    linkForm.error = '';
    try {
      const res = saveSheetLink(localStorage, { name: linkForm.name, url: linkForm.url }, linkForm.originalUrl);
      linkDialog?.close();
      refreshLinks();
      const parsed = parseGoogleSheetUrl(res.link.url);
      selectProjectBySid(parsed.spreadsheetId);
    } catch (e) {
      linkForm.error = String(e?.message || e);
    }
  }

  async function removeProjectLink(item) {
    const ok = await askConfirm('Bỏ liên kết', `Bỏ dự án "${item.name}" khỏi danh sách? Dữ liệu trên Google vẫn giữ nguyên.`);
    if (!ok) return;
    removeSheetLink(localStorage, item.url);
    if (item.sid === activeSid) {
      activeSid = '';
      remote = new Map();
      selectedIds = new Set();
      reportSheetId = null;
      applyLoadedReport([], false);
      editable = false;
      syncError = '';
      counts = {};
      updateRowStats();
    }
    refreshLinks();
  }

  function handleRowMousedown(event) {
    if (event.shiftKey) event.preventDefault();
  }

  function handleRowClick(event, gid) {
    const key = String(gid);
    const visibleOrder = filteredTabs.map(t => String(t.sheetId));
    if (event.shiftKey && lastClickedId && visibleOrder.includes(lastClickedId)) {
      window.getSelection?.()?.removeAllRanges?.();
      const a = visibleOrder.indexOf(lastClickedId);
      const b = visibleOrder.indexOf(key);
      const [lo, hi] = a < b ? [a, b] : [b, a];
      const next = event.ctrlKey || event.metaKey ? new Set(selectedIds) : new Set();
      for (let i = lo; i <= hi; i++) next.add(visibleOrder[i]);
      selectedIds = next;
    } else if (event.ctrlKey || event.metaKey) {
      const next = new Set(selectedIds);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      selectedIds = next;
      lastClickedId = key;
    } else {
      selectedIds = new Set([key]);
      lastClickedId = key;
    }
  }

  function handleTableKeydown(event) {
    const mod = event.ctrlKey || event.metaKey;
    if (mod && event.key.toLowerCase() === 'a') {
      event.preventDefault();
      selectedIds = new Set(filteredTabs.map(t => String(t.sheetId)));
    } else if (mod && event.key.toLowerCase() === 'c') {
      event.preventDefault();
      const titles = filteredTabs.filter(t => selectedIds.has(String(t.sheetId))).map(t => t.title);
      if (titles.length) {
        navigator.clipboard?.writeText(`${titles.join(', ')}\nTổng: ${titles.length} file`).catch(() => {});
        tell(`Đã sao chép ${titles.length} tên tab.`);
      }
    } else if (event.key === 'F2') {
      event.preventDefault();
      void renameSelectedTab();
    }
  }

  function openTabInBrowser(gid) {
    if (!activeSid) return;
    openGsheetInBrowser(`https://docs.google.com/spreadsheets/d/${activeSid}/edit#gid=${gid}`).catch(e =>
      showInfo('Mở trình duyệt', String(e?.message || e)),
    );
  }

  function openTabInExcelPane(tab) {
    if (!activeSid) return;
    const url = `https://docs.google.com/spreadsheets/d/${activeSid}/edit#gid=${tab.sheetId}`;
    onopentabinexcel(url, tab.sheetId);
  }

  function stopWork() {
    abortController?.abort();
  }

  async function saveLogsTxt() {
    const saved = await saveManagerFile(
      'nhat_ky_quan_ly_sheet.txt',
      'Văn bản',
      ['txt'],
      new TextEncoder().encode(logs.join('\n')),
    );
    if (saved) tell('Đã lưu nhật ký: ' + saved);
  }

  onMount(() => {
    loadPrefs();
    refreshLinks();
    void refreshAuth();
  });

  onDestroy(() => {
    abortController?.abort();
  });
</script>

<svelte:window on:pointerdown={e => { if (toolsMenuOpen && !e.target.closest('.mgr-tools-wrap')) toolsMenuOpen = false; }} />

<section class="mgr-pane" class:dark aria-label="Quản lý Google Sheets">
  <header class="mgr-header">
    <div class="mgr-title-group">
      <strong>Quản lý Google Sheets</strong>
      <select class="mgr-project-select" value={activeSid} disabled={busy} on:change={e => selectProjectBySid(e.currentTarget.value)} aria-label="Chọn dự án">
        {#if !links.length}
          <option value="">Chưa có liên kết</option>
        {:else}
          {#each links as item (item.sid)}
            <option value={item.sid}>{item.name} [{item.sid.slice(0, 8)}]</option>
          {/each}
        {/if}
      </select>
      <button type="button" disabled={busy || !activeSid} on:click={() => syncProject(false, subtab === 'report')} title="Đồng bộ (Ctrl+S hoặc Cmd+S)">Đồng bộ</button>
      {#if syncError}<button type="button" title={syncError} on:click={() => showInfo('Lỗi đồng bộ', syncError)}>Chi tiết lỗi…</button>{/if}
      <button type="button" disabled={busy} on:click={onopenaccount} title="Cấu hình Service Account & Liên kết">Tài khoản…</button>
    </div>
    <div class="mgr-meta-group">
      <span class="mgr-badge" class:readonly={activeSid && !editable} class:ok={activeSid && editable}>
        {!authSignedIn ? 'Chưa cấu hình JSON' : !activeSid ? 'Chưa chọn bảng tính' : editable ? 'Có quyền sửa' : 'Chỉ đọc'}
      </span>
      {#if busy}
        <button type="button" class="mgr-stop" on:click={stopWork}>Dừng</button>
      {/if}
    </div>
  </header>

  <div class="mgr-subtabs" role="tablist">
    <button type="button" role="tab" aria-selected={subtab === 'tabs'} class:active={subtab === 'tabs'} on:click={() => subtab = 'tabs'}>Tab &amp; Công cụ ({remote.size})</button>
    <button type="button" role="tab" aria-selected={subtab === 'report'} class:active={subtab === 'report'} on:click={() => subtab = 'report'}>Báo cáo lỗi ({auditIssues.length})</button>
    <button type="button" role="tab" aria-selected={subtab === 'projects'} class:active={subtab === 'projects'} on:click={() => subtab = 'projects'}>Dự án ({links.length})</button>
    <button type="button" role="tab" aria-selected={subtab === 'logs'} class:active={subtab === 'logs'} on:click={() => subtab = 'logs'}>Nhật ký ({logs.length})</button>
    <span class="mgr-progress-text" title={progress.text}>{progress.text}</span>
  </div>

  {#if subtab === 'tabs'}
    <div class="mgr-toolbar">
      <input class="mgr-search" type="search" bind:value={tabQuery} placeholder="Tìm tab…" aria-label="Tìm tab" />
      <span class="mgr-count">{tabQuery.trim() ? `Hiện ${filteredTabs.length} / Tổng ${allTabsSorted.length} tab` : `Tổng: ${allTabsSorted.length} tab`}</span>
      <button type="button" disabled={busy || !remote.size} on:click={openSheetNamesDialog}>Tên tab…</button>
      <div class="mgr-tools-wrap">
        <button type="button" disabled={busy || !remote.size} aria-haspopup="menu" aria-expanded={toolsMenuOpen} on:click={() => toolsMenuOpen = !toolsMenuOpen}>Công cụ ▾</button>
        {#if toolsMenuOpen}
          <div class="menulist mgr-tools-menu" role="menu">
            <button type="button" disabled={!editable} on:click={cleanTabNames}>Xóa chữ thừa / chuẩn hóa tên</button>
            <button type="button" disabled={!editable} on:click={() => paintTabs(false)}>Tô màu tab…</button>
            <button type="button" disabled={!editable} on:click={() => paintTabs(true)}>Xóa màu tab</button>
            <button type="button" disabled={!editable} on:click={renumberTabs}>Đánh lại STT…</button>
            <hr/>
            <button type="button" on:click={() => countTabRows(false)}>Đếm dòng</button>
            <button type="button" on:click={() => countTabRows(true)}>Đếm từ… đến…</button>
          </div>
        {/if}
      </div>
    </div>

    <div class="mgr-table-wrap" role="grid" tabindex="0" on:keydown={handleTableKeydown} aria-label="Danh sách tab Google Sheets">
      <table class="mgr-table mgr-tabs-table">
        <thead>
          <tr>
            <th>Màu</th>
            <th>Tên tab</th>
            <th class="col-open-hdr" title="Mở tab sang khung Excel hoặc trên trình duyệt">Mở</th>
          </tr>
        </thead>
        <tbody>
          {#if !filteredTabs.length}
            <tr><td colspan="3" class="mgr-empty">{remote.size ? 'Không có tab khớp bộ lọc.' : 'Chọn dự án và bấm Đồng bộ để tải danh sách tab.'}</td></tr>
          {:else}
            {#each filteredTabs as tab (tab.sheetId)}
              {@const color = tabColor(tab)}
              {@const sel = selectedIds.has(String(tab.sheetId))}
              <tr
                class:selected={sel}
                class:hidden-tab={tab.hidden}
                on:mousedown={handleRowMousedown}
                on:click={e => handleRowClick(e, tab.sheetId)}
                on:dblclick={() => openTabInExcelPane(tab)}
              >
                <td class="col-color">
                  <span class="swatch" style:background={color && String(color).startsWith('#') ? color : 'transparent'}></span>
                  <span>{tabColorLabel(color)}</span>
                </td>
                <td class="col-name" title={tab.title}>{tab.title}</td>
                <td class="col-open">
                  <span class="action-icons">
                    <button
                      type="button"
                      class="icon-btn"
                      title="Mở tab này ở khung Excel để đối chiếu"
                      aria-label={'Mở tab ' + tab.title + ' ở khung Excel'}
                      on:click|stopPropagation={() => openTabInExcelPane(tab)}
                    >
                      <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <path d="M2.5 3v10" />
                        <path d="M13.5 8H6" />
                        <path d="M9 5 6 8l3 3" />
                      </svg>
                    </button>
                    <button
                      type="button"
                      class="icon-btn"
                      title="Mở trên trình duyệt"
                      aria-label={'Mở tab ' + tab.title + ' trên trình duyệt'}
                      on:click|stopPropagation={() => openTabInBrowser(tab.sheetId)}
                    >
                      <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                        <path d="M6 3.5h6.5V10" />
                        <path d="M12.5 3.5 4.5 11.5" />
                      </svg>
                    </button>
                  </span>
                </td>
              </tr>
            {/each}
          {/if}
        </tbody>
      </table>
    </div>

    <div class="mgr-scope-bar">
      <label>Phạm vi
        <select bind:value={scope} on:change={savePrefs} disabled={busy}>
          {#each SCOPES as s}<option value={s}>{s}</option>{/each}
        </select>
      </label>
      <span class="mgr-stats">Tổng: {allTabsSorted.length} tab{statsText !== 'Chưa đếm dòng' ? ' · ' + statsText : ''}</span>
      <button type="button" class:view-active={manageOpen} on:click={() => manageOpen = !manageOpen}>
        {manageOpen ? 'Thu gọn quản lý' : 'Quản lý tab…'}
      </button>
    </div>

    {#if manageOpen}
      <div class="mgr-manage-panel">
        <div class="mgr-manage-top">
          <label>Thao tác
            <select bind:value={mode} disabled={busy}>
              {#each MODES as m}<option value={m}>{m}</option>{/each}
            </select>
          </label>
          <div class="mgr-tab-btns">
            <button type="button" disabled={busy || !editable} on:click={renameSelectedTab}>Đổi tên tab…</button>
            <button type="button" class="danger" disabled={busy || !editable} on:click={deleteSelectedTabs}>Xóa tab…</button>
          </div>
        </div>

        {#if mode === 'Chuẩn hóa form' || mode === 'Áp dụng form mẫu'}
          <div class="mgr-options-grid">
            <label>Rộng A:G (px) <input type="text" bind:value={widthsText} disabled={busy} /></label>
            <label>Xóa từ cột <input class="sm" type="text" bind:value={formDeleteFrom} disabled={busy} /></label>
            <label>Ẩn từ cột <input class="sm" type="text" bind:value={formHideFrom} disabled={busy} /></label>
            <label class="chk"><input type="checkbox" bind:checked={trimRows} disabled={busy} /> Cắt hàng trống cuối tab</label>
            {#if mode === 'Áp dụng form mẫu'}
              <label>Tên tab mẫu <input type="text" bind:value={templateName} disabled={busy} placeholder="Nhập tên tab mẫu…" /></label>
            {/if}
          </div>
        {:else if mode === 'Kiểm tra và chuẩn hóa số tờ'}
          <div class="mgr-options-grid">
            <label>Ô bắt đầu <input class="xs" type="text" bind:value={standaloneFolioCell} disabled={busy} /></label>
            <button type="button" disabled={busy || !remote.size} on:click={() => exportCheckPreview('Kiểm tra và chuẩn hóa số tờ', 'Xuất lỗi số tờ')}>Xuất lỗi Excel…</button>
          </div>
        {:else if mode === 'Kiểm tra ký tự 3 chấm (...)'}
          <div class="mgr-options-grid">
            <label>Cột kiểm tra <input type="text" bind:value={standaloneEllipsisColumns} disabled={busy} placeholder="B, C, D, F, H" title="Nhập các cột cách nhau bởi dấu phẩy (mặc định B–H trừ E, G)" /></label>
            <label>Từ hàng <input class="xs" type="text" bind:value={standaloneEllipsisFirstRow} disabled={busy} /></label>
            <button type="button" disabled={busy || !remote.size} on:click={() => exportCheckPreview('Kiểm tra ký tự 3 chấm (...)', 'Xuất lỗi ký tự 3 chấm')}>Xuất lỗi Excel…</button>
          </div>
        {:else if mode === 'Chạy lại số thứ tự'}
          <div class="mgr-options-grid">
            <label>Ô bắt đầu <input class="xs" type="text" bind:value={renumberCell} disabled={busy} /></label>
            <span class="mgr-stats">Đánh số tăng dần 1, 2, 3… đến dòng dữ liệu cuối cùng.</span>
          </div>
        {:else if mode === 'Kiểm tra tổng quát'}
          <div class="mgr-audit-grid">
            <div class="audit-row">
              <label class="chk"><input type="checkbox" bind:checked={checkSymbols} disabled={busy} /> Số, ký hiệu</label>
              <label>Ô <input class="xs" type="text" bind:value={symbolCell} disabled={busy} /></label>
              <label class="chk"><input type="checkbox" bind:checked={checkDates} disabled={busy} /> Ngày tháng</label>
              <label>Ô <input class="xs" type="text" bind:value={dateCell} disabled={busy} /></label>
              <label class="chk"><input type="checkbox" bind:checked={checkFolios} disabled={busy} /> Số tờ</label>
              <label>Ô <input class="xs" type="text" bind:value={folioCell} disabled={busy} /></label>
              <label class="chk" title="Báo lỗi khi một dòng chỉ có 1 số và dòng kế tiếp bị trống/lỗi nên không suy được số tờ kết thúc"><input type="checkbox" bind:checked={reportMissingFolioEnd} disabled={busy} /> Báo thiếu mốc kết thúc</label>
            </div>
            <div class="audit-row">
              <label class="chk"><input type="checkbox" bind:checked={checkAttachments} disabled={busy} /> Mã kèm theo</label>
              <label>Ô <input class="xs" type="text" bind:value={attachmentCell} disabled={busy} /></label>
              <label class="chk"><input type="checkbox" bind:checked={highlightBlankCodes} disabled={busy} /> Tô đỏ ô trống</label>
              <label class="chk"><input type="checkbox" bind:checked={checkAuthors} disabled={busy} /> Tác giả khác xã</label>
              <label>Ô <input class="xs" type="text" bind:value={authorCell} disabled={busy} /></label>
              <label>Cụm từ <input type="text" bind:value={authorPhrase} disabled={busy} placeholder="Tên xã…" /></label>
            </div>
            <div class="audit-row">
              <label class="chk"><input type="checkbox" bind:checked={checkEllipsis} disabled={busy} /> Ký tự 3 chấm (...)</label>
              <label>Cột <input class="sm" type="text" bind:value={ellipsisColumns} disabled={busy} title="Mặc định B–H trừ E, G" /></label>
              <label>Từ hàng <input class="xs" type="text" bind:value={ellipsisFirstRow} disabled={busy} /></label>
            </div>
            <div class="audit-row">
              <label class="chk"><input type="checkbox" bind:checked={checkDuplicates} disabled={busy} /> Trùng thừa</label>
              <label>Cột <input class="xs" type="text" bind:value={duplicateLeft} disabled={busy} /> &amp; <input class="xs" type="text" bind:value={duplicateRight} disabled={busy} /></label>
              <label>Từ hàng <input class="xs" type="text" bind:value={duplicateFirstRow} disabled={busy} /></label>
              <label class="chk"><input type="checkbox" bind:checked={publishAuditReport} on:change={savePrefs} disabled={busy} /> Đẩy báo cáo lỗi lên Google Sheets</label>
              <button type="button" class="right-btn" disabled={busy || !remote.size} on:click={() => exportCheckPreview('Kiểm tra tổng quát', 'Xuất báo cáo Excel')}>Xuất lỗi Excel…</button>
            </div>
          </div>
        {:else if mode === 'Thống kê màu và hồ sơ thiếu'}
          <div class="mgr-options-grid">
            <button type="button" class="primary" disabled={busy || !remote.size} on:click={showTabStatistics}>Xem thống kê màu &amp; hồ sơ thiếu</button>
          </div>
        {:else if mode === 'Điền nội dung'}
          <div class="mgr-options-grid">
            <label>Ô bắt đầu <input class="xs" type="text" bind:value={fillCell} disabled={busy} /></label>
            <label class="grow">Nội dung điền <input type="text" bind:value={fillText} disabled={busy} /></label>
          </div>
        {:else if mode === 'Xóa nội dung cột'}
          <div class="mgr-options-grid">
            <label>Ô bắt đầu <input class="xs" type="text" bind:value={clearCell} disabled={busy} /></label>
            <label class="chk"><input type="checkbox" bind:checked={keepKhuyet} disabled={busy} /> Giữ ô bắt đầu bằng “khuyết”</label>
          </div>
        {:else if mode === 'Sắp xếp tab'}
          <div class="mgr-options-grid">
            <label class="chk"><input type="checkbox" bind:checked={descending} disabled={busy} /> Sắp xếp giảm dần</label>
          </div>
        {/if}

        <div class="mgr-manage-actions">
          <div class="left-actions">
            <button type="button" disabled={busy || !remote.size || mode === 'Thống kê màu và hồ sơ thiếu'} on:click={() => startManage(true)}>Xem trước</button>
            <button type="button" class="primary" disabled={busy || !remote.size || (!editable && mode !== 'Thống kê màu và hồ sơ thiếu')} on:click={() => startManage(false)}>
              {mode === 'Thống kê màu và hồ sơ thiếu' ? 'Xem thống kê' : 'Thực thi…'}
            </button>
          </div>
          <div class="right-actions">
            <button type="button" disabled={busy || !editable || !savedJob || savedJob.index >= savedJob.ids?.length} on:click={resumeManage}>Tiếp tục</button>
            <button type="button" disabled={busy || !editable || !savedJob} on:click={retryManage}>Chạy lại lỗi</button>
            <button type="button" disabled={busy || !savedJob} on:click={exportCheckpointCsv}>Xuất CSV</button>
          </div>
        </div>
      </div>
    {/if}
  {:else if subtab === 'report'}
    <div class="mgr-toolbar">
      <input class="mgr-search" type="search" bind:value={reportQuery} placeholder="Tìm theo tab, ô, nội dung lỗi…" aria-label="Tìm lỗi" />
      <select bind:value={reportFilter} aria-label="Lọc trạng thái lỗi">
        <option value="all">Tất cả ({auditStats.total})</option>
        <option value="pending">Chưa xử lý ({auditStats.pending})</option>
        <option value="solved">Đã xử lý · Solved ({auditStats.solved})</option>
        <option value="notIt">Trường hợp khách quan ({auditStats.notIt})</option>
      </select>
      <div class="mgr-zoom-ctrl" role="group" aria-label="Thu phóng bảng báo cáo">
        <button
          type="button"
          on:click={() => setReportZoom(reportZoom - REPORT_ZOOM_STEP)}
          disabled={reportZoom <= REPORT_ZOOM_MIN}
          title="Thu nhỏ bảng lỗi (Ctrl+-)"
          aria-label="Thu nhỏ báo cáo"
        >−</button>
        <button
          type="button"
          class="zoom-pct"
          on:click={() => setReportZoom(1)}
          title="Đặt lại tỷ lệ 100% (Ctrl+0)"
        >{Math.round(reportZoom * 100)}%</button>
        <button
          type="button"
          on:click={() => setReportZoom(reportZoom + REPORT_ZOOM_STEP)}
          disabled={reportZoom >= REPORT_ZOOM_MAX}
          title="Phóng to bảng lỗi (Ctrl++)"
          aria-label="Phóng to báo cáo"
        >+</button>
      </div>
      <button type="button" disabled={busy || savingReportFlags || !activeSid} on:click={reloadReportTabFromSheet}>Tải từ trang tính</button>
      <button type="button" disabled={busy || savingReportFlags} on:click={loadLocalReport}>Tải từ máy…</button>
      <button
        type="button"
        class="primary"
        class:has-pending={pendingReportCount > 0}
        disabled={busy || savingReportFlags || !activeSid || !reportSheetId || !editable || !pendingReportCount}
        on:click={saveReportFlags}
        title="Lưu tất cả đánh dấu Solved / Khách quan lên Google Sheets (Ctrl+S)"
      >
        {savingReportFlags ? 'Đang lưu…' : `Lưu đồng bộ${pendingReportCount ? ` (${pendingReportCount})` : ''} (Ctrl+S)`}
      </button>
    </div>

    <div class="mgr-table-wrap report-wrap" style="--rz: {reportZoom};" on:wheel={handleReportWheel}>
      <table class="mgr-table report-table">
        <thead>
          <tr>
            <th>STT</th>
            <th>Loại</th>
            <th>Tên tab</th>
            <th>Ô</th>
            <th>Giá trị</th>
            <th>Mô tả lỗi</th>
            <th title="Đánh dấu lỗi đã giải quyết">Solved</th>
            <th title="Trường hợp khách quan (IT không thể sửa)">Khách quan</th>
            <th class="col-goto-hdr" title="Đi tới ô lỗi và trang PDF theo STT ở cột A">Đi tới</th>
          </tr>
        </thead>
        <tbody>
          {#if !filteredAuditIssues.length}
            <tr>
              <td colspan="9" class="mgr-empty">
                {auditIssues.length
                  ? 'Không có lỗi khớp bộ lọc.'
                  : 'Chưa có dữ liệu báo cáo. Chạy Kiểm tra tổng quát, tải từ trang tính hoặc mở báo cáo Excel từ máy.'}
              </td>
            </tr>
          {:else}
            {#each filteredAuditIssues as item (item.stt + ':' + item.gid + ':' + item.cell + ':' + item.category)}
              {@const rowDirty = Boolean(item.reportRow && pendingReportEdits.has(item.reportRow))}
              <tr
                class:solved-row={item.solved}
                class:nonit-row={item.notIt}
                class:dirty-row={rowDirty}
                on:mousedown={handleRowMousedown}
                on:dblclick={() => jumpToIssue(item)}
              >
                <td class="col-num">{item.stt}</td>
                <td>{item.category}</td>
                <td title={item.tabName}>{item.tabName}</td>
                <td class="col-gid">{item.cell}</td>
                <td class="col-val" title={item.value}>{item.value}</td>
                <td class="col-reason" title={item.reason}>{item.reason}</td>
                <td class="col-chk">
                  <input
                    type="checkbox"
                    checked={item.solved}
                    disabled={busy || savingReportFlags || (Boolean(reportSheetId) && !editable)}
                    on:change={() => toggleIssueFlag(item, 'solved')}
                    aria-label={'Đánh dấu Solved ' + item.tabName + ' ' + item.cell}
                  />
                </td>
                <td class="col-chk">
                  <input
                    type="checkbox"
                    checked={item.notIt}
                    disabled={busy || savingReportFlags || (Boolean(reportSheetId) && !editable)}
                    on:change={() => toggleIssueFlag(item, 'notIt')}
                    aria-label={'Đánh dấu Trường hợp khách quan ' + item.tabName + ' ' + item.cell}
                  />
                </td>
                <td class="col-goto">
                  <button
                    type="button"
                    class="icon-btn primary"
                    on:click={() => jumpToIssue(item)}
                    title={'Đi tới ô ' + item.cell + ' trong tab ' + item.tabName + ' và trang PDF theo STT ở cột A'}
                    aria-label={'Đi tới ô ' + item.cell + ' trong tab ' + item.tabName}
                  >
                    <svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                      <path d="M3 8h9" />
                      <path d="M8.5 4.5 12 8l-3.5 3.5" />
                    </svg>
                  </button>
                </td>
              </tr>
            {/each}
          {/if}
        </tbody>
      </table>
    </div>
    <div class="mgr-scope-bar">
      <span class="mgr-stats">
        Tổng: {auditStats.total} lỗi · Chưa xử lý: {auditStats.pending} · Solved: {auditStats.solved} · Khách quan: {auditStats.notIt}
      </span>
      {#if reportSheetId}
        <button type="button" on:click={() => openTabInExcelPane({ sheetId: reportSheetId, title: AUDIT_REPORT_TAB })}>Mở tab {AUDIT_REPORT_TAB} trong Excel</button>
      {/if}
    </div>
  {:else if subtab === 'projects'}
    <div class="mgr-projects">
      <div class="mgr-toolbar">
        <button type="button" class="primary" disabled={busy} on:click={() => openLinkModal()}>Thêm dự án…</button>
        <button type="button" disabled={busy} on:click={onopenaccount}>Cấu hình tài khoản JSON…</button>
      </div>
      <div class="mgr-table-wrap">
        <table class="mgr-table">
          <thead>
            <tr><th>Tên dự án</th><th>ID bảng tính</th><th>Trạng thái</th><th>Thao tác</th></tr>
          </thead>
          <tbody>
            {#if !links.length}
              <tr><td colspan="4" class="mgr-empty">Chưa có dự án. Bấm “Thêm dự án…” để lưu link Google Sheets.</td></tr>
            {:else}
              {#each links as item (item.url)}
                <tr class:selected={item.sid === activeSid} on:dblclick={() => selectProjectBySid(item.sid)}>
                  <td>{item.name}</td>
                  <td class="col-gid">{item.sid}</td>
                  <td>{item.sid === activeSid ? 'Đang dùng' : ''}</td>
                  <td class="col-actions">
                    <button type="button" disabled={busy || item.sid === activeSid} on:click={() => selectProjectBySid(item.sid)}>Dùng</button>
                    <button type="button" disabled={busy} on:click={() => openLinkModal(item)}>Sửa</button>
                    <button type="button" class="danger" disabled={busy} on:click={() => removeProjectLink(item)}>Xóa</button>
                  </td>
                </tr>
              {/each}
            {/if}
          </tbody>
        </table>
      </div>
      <div class="mgr-project-card">
        <div class="card-row">
          <strong>Dự án đang dùng:</strong>
          <span>{projectTitle || activeProject?.name || 'Chưa chọn'}</span>
        </div>
        <div class="card-row">
          <input type="text" readonly value={activeUrl} aria-label="Link dự án đang dùng" />
          <button type="button" disabled={busy || !activeSid} on:click={() => syncProject(false)}>Đồng bộ</button>
          <button type="button" disabled={!activeUrl} on:click={() => openGsheetInBrowser(activeUrl)}>Mở trình duyệt</button>
          <button type="button" disabled={busy || !activeSid || !authSignedIn} on:click={backupXlsx}>Tải bản sao XLSX…</button>
        </div>
      </div>
    </div>
  {:else}
    <div class="mgr-logs">
      <div class="mgr-toolbar">
        <button type="button" disabled={!logs.length} on:click={saveLogsTxt}>Lưu nhật ký…</button>
        <button type="button" disabled={!logs.length} on:click={() => logs = []}>Xóa nhật ký</button>
      </div>
      <pre class="mgr-log-box">{logs.length ? logs.join('\n') : 'Chưa có nhật ký hoạt động.'}</pre>
    </div>
  {/if}
</section>

<!-- Dialogs -->
<dialog bind:this={namesDialog} class="mgr-dialog">
  <h2>Tên tab — {projectTitle || activeSid}</h2>
  <div class="dialog-row">
    <label class="chk"><input type="radio" bind:group={namesSeparator} value=", " /> Liệt kê một dòng</label>
    <label class="chk"><input type="radio" bind:group={namesSeparator} value={'\n'} /> Liệt kê theo hàng</label>
  </div>
  <textarea readonly rows="10" value={sheetNamesOutput}></textarea>
  {#if namesCopyNotice}<p class="mgr-notice">{namesCopyNotice}</p>{/if}
  <div class="dialog-buttons">
    <button type="button" on:click={copySheetNamesText}>Sao chép</button>
    <button type="button" on:click={exportSheetNamesTxt}>Xuất TXT…</button>
    <button type="button" class="primary" on:click={() => namesDialog?.close()}>Đóng</button>
  </div>
</dialog>

<dialog bind:this={statsDialog} class="mgr-dialog">
  <h2>Thống kê màu và hồ sơ thiếu</h2>
  {#if statsReport}
    <p class="mgr-sub">{statsReport.title}</p>
    <div class="stats-box">
      <strong>Thống kê theo màu tab</strong>
      <ul>
        {#each statsReport.colors as [color, cnt]}
          <li>
            {#if color && String(color).startsWith('#')}
              <span class="swatch" style:background={color}></span>
            {/if}
            {cnt} sheet màu {tabColorLabel(color)} {color && !tabColorLabel(color).startsWith('#') && String(color).startsWith('#') ? `(${color})` : ''}
          </li>
        {/each}
      </ul>
      <strong>Số hồ sơ còn thiếu</strong>
      {#if !statsReport.last}
        <p>Không có tên tab dạng a hoặc a-b với số hồ sơ từ 1 trở lên.</p>
      {:else if !statsReport.missing.length}
        <p>Đủ số hồ sơ từ 1 đến {statsReport.last}.</p>
      {:else}
        <p>Thiếu {statsReport.missingCount} số hồ sơ trong dãy từ 1 đến {statsReport.last}:</p>
        <p class="missing-list">{statsReport.missing.map(([a, b]) => (a === b ? String(a) : `${a}–${b}`)).join(', ')}</p>
      {/if}
    </div>
  {/if}
  <div class="dialog-buttons">
    <button type="button" class="primary" on:click={() => statsDialog?.close()}>Đóng</button>
  </div>
</dialog>

<dialog bind:this={colorDialog} class="mgr-dialog">
  <h2>Chọn màu tab</h2>
  <div class="dialog-row">
    <label>Màu tab <input type="color" bind:value={chosenColor} /></label>
    <code>{chosenColor.toUpperCase()}</code>
  </div>
  <div class="dialog-buttons">
    <button type="button" on:click={() => colorDialog?.close()}>Hủy</button>
    <button type="button" class="primary" on:click={confirmColorPaint}>Áp dụng</button>
  </div>
</dialog>

<dialog bind:this={linkDialog} class="mgr-dialog">
  <h2>{linkForm.originalUrl ? 'Sửa dự án' : 'Thêm dự án'}</h2>
  <form on:submit|preventDefault={saveLinkModal}>
    <label>Tên hiển thị <input type="text" bind:value={linkForm.name} placeholder="Ví dụ: Hồ sơ xã A" /></label>
    <label>Link hoặc ID Google Sheets <input type="text" bind:value={linkForm.url} required placeholder="https://docs.google.com/spreadsheets/d/…" /></label>
    {#if linkForm.error}<p class="mgr-err">{linkForm.error}</p>{/if}
    <div class="dialog-buttons">
      <button type="button" on:click={() => linkDialog?.close()}>Hủy</button>
      <button type="submit" class="primary">Lưu</button>
    </div>
  </form>
</dialog>

<dialog bind:this={promptDialog} class="mgr-dialog" on:cancel|preventDefault={() => settlePrompts(false)}>
  {#if promptState}
    <h2>{promptState.title}</h2>
    <form on:submit|preventDefault={() => settlePrompts(true)}>
      {#each promptState.fields as f (f.key)}
        <label>{f.label}<input type="text" bind:value={f.value} /></label>
      {/each}
      <div class="dialog-buttons">
        <button type="button" on:click={() => settlePrompts(false)}>Hủy</button>
        <button type="submit" class="primary">Xác nhận</button>
      </div>
    </form>
  {/if}
</dialog>

<dialog bind:this={confirmDialog} class="mgr-dialog" on:cancel|preventDefault={() => settleConfirm(false)}>
  {#if confirmState}
    <h2>{confirmState.title}</h2>
    <p class="pre-msg">{confirmState.message}</p>
    <div class="dialog-buttons">
      <button type="button" on:click={() => settleConfirm(false)}>Hủy</button>
      <button type="button" class:danger={confirmState.danger} class:primary={!confirmState.danger} on:click={() => settleConfirm(true)}>Tiếp tục</button>
    </div>
  {/if}
</dialog>

<dialog bind:this={infoDialog} class="mgr-dialog">
  <h2>{infoState.title}</h2>
  <p class="pre-msg">{infoState.message}</p>
  <div class="dialog-buttons">
    <button type="button" class="primary" on:click={() => infoDialog?.close()}>Đóng</button>
  </div>
</dialog>

<style>
  .mgr-pane { display: flex; flex-direction: column; height: 100%; min-width: 0; background: var(--bg-pane); color: var(--text-primary); }
  .mgr-header { display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; padding: 6px 10px; background: var(--bg-bar); border-bottom: 1px solid var(--border-bar); }
  .mgr-title-group, .mgr-meta-group { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; min-width: 0; }
  .mgr-project-select { max-width: 220px; min-width: 140px; }
  .mgr-badge { padding: 2px 8px; border-radius: 999px; font-size: 11.5px; background: var(--bg-well); color: var(--text-muted); border: 1px solid var(--border-subtle); }
  .mgr-badge.ok { background: var(--green-pill-bg); border-color: var(--green-pill-border); color: var(--green-pill-text); }
  .mgr-badge.readonly { background: var(--warn-bg); border-color: var(--warn-border); color: var(--warn-text); }
  .mgr-stop { background: var(--danger-bg); border-color: var(--danger-border); color: var(--danger-text); font-weight: 600; }

  .mgr-subtabs { display: flex; align-items: center; gap: 4px; padding: 4px 10px; background: var(--bg-surface); border-bottom: 1px solid var(--border-subtle); }
  .mgr-subtabs button { padding: 4px 10px; border-radius: 5px; font-size: 12.5px; }
  .mgr-subtabs button.active { background: var(--blue-soft-bg); border-color: var(--blue-soft-border); color: var(--blue-soft-text); font-weight: 600; }
  .mgr-progress-text { margin-left: auto; font-size: 12px; color: var(--text-muted); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }

  .mgr-toolbar { display: flex; align-items: center; gap: 6px; padding: 6px 10px; border-bottom: 1px solid var(--border-divider); flex-wrap: wrap; }
  .mgr-search { flex: 1; min-width: 120px; }
  .mgr-count, .mgr-stats { font-size: 12px; color: var(--text-muted); }
  .mgr-tools-wrap { position: relative; }
  .mgr-tools-menu { right: 0; left: auto; min-width: 220px; z-index: 40; }

  .mgr-table-wrap { flex: 1; min-height: 0; overflow: auto; outline: none; }
  .mgr-table { width: 100%; border-collapse: collapse; font-size: 12.5px; user-select: none; -webkit-user-select: none; }
  .mgr-table th { position: sticky; top: 0; background: var(--bg-bar-alt); border-bottom: 1px solid var(--border-bar); text-align: left; padding: 5px 8px; font-weight: 600; z-index: 2; }
  .mgr-table td { padding: 4px 8px; border-bottom: 1px solid var(--border-divider); white-space: nowrap; }
  .mgr-table tbody tr:hover { background: var(--bg-hover); }
  .mgr-table tbody tr.selected { background: var(--bg-active); }
  .mgr-table tbody tr.hidden-tab { color: var(--text-muted); }
  .mgr-empty { text-align: center; padding: 24px 12px; color: var(--text-muted); }
  .col-color { display: flex; align-items: center; gap: 6px; }
  .swatch { display: inline-block; width: 12px; height: 12px; border-radius: 3px; border: 1px solid var(--border-default); flex: none; }
  .col-num { text-align: right; font-variant-numeric: tabular-nums; }
  .col-gid { font-family: monospace; font-size: 11.5px; }
  th.col-open-hdr, td.col-open, th.col-goto-hdr, td.col-goto { width: 1%; white-space: nowrap; text-align: center; padding-left: 5px; padding-right: 5px; }
  .action-icons { display: inline-flex; align-items: center; justify-content: center; gap: 3px; }
  .icon-btn { display: inline-flex; align-items: center; justify-content: center; width: 24px; height: 22px; padding: 0; flex: none; }
  .icon-btn svg { display: block; pointer-events: none; }
  .col-val { max-width: 140px; overflow: hidden; text-overflow: ellipsis; }
  .col-reason { max-width: 240px; overflow: hidden; text-overflow: ellipsis; }
  .col-chk { text-align: center; }
  .col-chk input[type='checkbox'] { cursor: pointer; vertical-align: middle; }
  .mgr-table tbody tr.solved-row { opacity: 0.72; background: var(--green-soft-bg); }
  .mgr-table tbody tr.nonit-row { opacity: 0.78; background: var(--warn-bg); }
  .mgr-table tbody tr.dirty-row { box-shadow: inset 3px 0 0 var(--blue-soft-border, #2563eb); }

  .mgr-zoom-ctrl { display: inline-flex; align-items: center; border: 1px solid var(--border-subtle); border-radius: 5px; overflow: hidden; background: var(--bg-well); }
  .mgr-zoom-ctrl button { border: 0; border-radius: 0; padding: 2px 7px; font-size: 12px; background: transparent; min-width: 24px; }
  .mgr-zoom-ctrl button:hover:not(:disabled) { background: var(--bg-hover); }
  .mgr-zoom-ctrl .zoom-pct { border-left: 1px solid var(--border-subtle); border-right: 1px solid var(--border-subtle); font-variant-numeric: tabular-nums; min-width: 44px; }
  button.has-pending { box-shadow: 0 0 0 1px var(--blue-soft-border, #2563eb); font-weight: 600; }

  .report-table { font-size: calc(12.5px * var(--rz, 1)); }
  .report-table th { padding: calc(5px * var(--rz, 1)) calc(8px * var(--rz, 1)); }
  .report-table td { padding: calc(4px * var(--rz, 1)) calc(8px * var(--rz, 1)); }
  .report-table th.col-goto-hdr, .report-table td.col-goto { padding-left: calc(5px * var(--rz, 1)); padding-right: calc(5px * var(--rz, 1)); }
  .report-table .col-gid { font-size: calc(11.5px * var(--rz, 1)); }
  .report-table .col-val { max-width: calc(140px * var(--rz, 1)); }
  .report-table .col-reason { max-width: calc(240px * var(--rz, 1)); }
  .report-table .col-chk input[type='checkbox'] { width: calc(14px * var(--rz, 1)); height: calc(14px * var(--rz, 1)); }
  .report-table .icon-btn { width: calc(24px * var(--rz, 1)); height: calc(22px * var(--rz, 1)); }
  .report-table .icon-btn svg { width: calc(14px * var(--rz, 1)); height: calc(14px * var(--rz, 1)); }

  .mgr-scope-bar { display: flex; align-items: center; gap: 10px; padding: 6px 10px; background: var(--bg-bar); border-top: 1px solid var(--border-bar); flex-wrap: wrap; }
  .mgr-scope-bar label { display: flex; align-items: center; gap: 6px; font-size: 12.5px; }
  .mgr-scope-bar > button { margin-left: auto; }

  .mgr-manage-panel { padding: 8px 10px; background: var(--bg-group); border-top: 1px solid var(--border-bar); display: flex; flex-direction: column; gap: 8px; max-height: 46%; overflow: auto; }
  .mgr-manage-top { display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; }
  .mgr-manage-top label { display: flex; align-items: center; gap: 6px; font-weight: 600; }
  .mgr-tab-btns, .left-actions, .right-actions { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }
  .mgr-options-grid, .mgr-audit-grid { display: flex; flex-wrap: wrap; gap: 8px 12px; align-items: center; }
  .audit-row { display: flex; flex-wrap: wrap; align-items: center; gap: 6px 10px; width: 100%; }
  .audit-row .right-btn { margin-left: auto; }
  .mgr-options-grid label, .audit-row label { display: inline-flex; align-items: center; gap: 4px; font-size: 12.5px; }
  .mgr-options-grid label.grow { flex: 1; min-width: 180px; }
  .mgr-options-grid label.grow input { flex: 1; }
  input.xs { width: 52px; }
  input.sm { width: 72px; }
  .chk { display: inline-flex; align-items: center; gap: 5px; font-size: 12.5px; cursor: pointer; }
  .mgr-manage-actions { display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; padding-top: 4px; border-top: 1px solid var(--border-divider); }

  .mgr-projects { display: flex; flex-direction: column; flex: 1; min-height: 0; }
  .mgr-project-card { padding: 10px; background: var(--bg-bar); border-top: 1px solid var(--border-bar); display: flex; flex-direction: column; gap: 6px; }
  .card-row { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }
  .card-row input { flex: 1; min-width: 160px; }

  .mgr-logs { display: flex; flex-direction: column; flex: 1; min-height: 0; }
  .mgr-log-box { flex: 1; margin: 0; padding: 10px; overflow: auto; font: 12px/1.45 Consolas, monospace; background: var(--bg-well); color: var(--text-primary); white-space: pre-wrap; word-break: break-word; }

  .mgr-dialog { width: min(560px, 92vw); max-height: 88dvh; overflow: auto; }
  .mgr-dialog form { display: flex; flex-direction: column; gap: 8px; }
  .mgr-dialog label { display: flex; flex-direction: column; gap: 4px; font-size: 12.5px; }
  .mgr-dialog textarea { width: 100%; box-sizing: border-box; font-family: monospace; font-size: 12px; }
  .dialog-row { display: flex; align-items: center; gap: 12px; margin-bottom: 8px; flex-wrap: wrap; }
  .stats-box { padding: 8px 10px; border: 1px solid var(--border-subtle); border-radius: 6px; background: var(--bg-well); max-height: 45dvh; overflow: auto; }
  .stats-box ul { margin: 6px 0 12px; padding-left: 18px; }
  .missing-list { font-family: monospace; font-size: 12px; word-break: break-word; }
  .pre-msg { white-space: pre-wrap; word-break: break-word; font-size: 13px; }
  .mgr-notice { color: var(--green-pill-text); font-size: 12px; }
  .mgr-err { color: var(--danger-text); font-size: 12px; }
  button.danger { background: var(--danger-bg); border-color: var(--danger-border); color: var(--danger-text); }
  .view-active { color: var(--green-soft-text); background: var(--green-soft-bg); border-color: var(--green-soft-border); font-weight: 600; }
</style>
