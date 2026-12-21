import { computeResubmitFlag } from './catalog-audit.js';

export const AUDIT_IGNORE_STORAGE_KEY = 'doi-chieu.audit-ignores.v1';
export const DEFAULT_IGNORE_REASON = 'Hồ sơ thực tế lỗi';

export function auditDocumentKey({ spreadsheetId = '', fileName = '' } = {}) {
  const gsId = String(spreadsheetId || '').trim();
  if (gsId) return 'gsheet:' + gsId;
  const localName = String(fileName || '').trim();
  if (localName) return 'local:' + localName;
  return '';
}

export function auditIssueKey(sheetId, issue) {
  const normSample = String(issue?.sample ?? '')
    .trim()
    .replace(/\s+/g, ' ');
  return `${String(sheetId || '')}|${String(issue?.address || '')}|${String(issue?.category || '')}|${normSample}`;
}

function readStorageStore(storage) {
  if (!storage) return {};
  try {
    const raw = storage.getItem(AUDIT_IGNORE_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {};
  } catch {
    return {};
  }
}

function writeStorageStore(store, storage) {
  if (!storage) return false;
  try {
    storage.setItem(AUDIT_IGNORE_STORAGE_KEY, JSON.stringify(store));
    return true;
  } catch {
    return false;
  }
}

export function loadIgnoredAuditIssues(
  docKey,
  storage = typeof localStorage !== 'undefined' ? localStorage : null
) {
  const map = new Map();
  if (!docKey || !storage) return map;
  const store = readStorageStore(storage);
  const bucket = store[docKey];
  if (!bucket || typeof bucket !== 'object' || Array.isArray(bucket)) return map;
  for (const [key, item] of Object.entries(bucket)) {
    if (item && typeof item === 'object') {
      map.set(key, item);
    }
  }
  return map;
}

export function saveIgnoredAuditIssues(
  docKey,
  ignoreMap,
  storage = typeof localStorage !== 'undefined' ? localStorage : null
) {
  if (!docKey || !storage) return false;
  const store = readStorageStore(storage);
  if (!ignoreMap || ignoreMap.size === 0) {
    delete store[docKey];
  } else {
    store[docKey] = Object.fromEntries(ignoreMap.entries());
  }
  return writeStorageStore(store, storage);
}

export function ignoreAuditIssue(
  docKey,
  sheetId,
  sheetName,
  issue,
  reason = DEFAULT_IGNORE_REASON,
  storage = typeof localStorage !== 'undefined' ? localStorage : null
) {
  const map = loadIgnoredAuditIssues(docKey, storage);
  if (!docKey || !issue) return map;
  const key = auditIssueKey(sheetId, issue);
  const cleanReason = String(reason || DEFAULT_IGNORE_REASON).trim() || DEFAULT_IGNORE_REASON;
  map.set(key, {
    key,
    sheetId: String(sheetId || ''),
    sheetName: String(sheetName || ''),
    address: String(issue.address || ''),
    r: Number(issue.r || 0),
    c: Number(issue.c || 0),
    category: String(issue.category || ''),
    message: String(issue.message || ''),
    sample: String(issue.sample || ''),
    reason: cleanReason,
    savedAt: Date.now()
  });
  saveIgnoredAuditIssues(docKey, map, storage);
  return map;
}

export function unignoreAuditIssue(
  docKey,
  issueKey,
  storage = typeof localStorage !== 'undefined' ? localStorage : null
) {
  const map = loadIgnoredAuditIssues(docKey, storage);
  if (!docKey || !issueKey) return map;
  map.delete(issueKey);
  saveIgnoredAuditIssues(docKey, map, storage);
  return map;
}

export function clearIgnoredAuditIssues(
  docKey,
  { sheetId = '' } = {},
  storage = typeof localStorage !== 'undefined' ? localStorage : null
) {
  const map = loadIgnoredAuditIssues(docKey, storage);
  if (!docKey) return map;
  if (!sheetId) {
    map.clear();
  } else {
    for (const [k, v] of map.entries()) {
      if (v.sheetId === sheetId) map.delete(k);
    }
  }
  saveIgnoredAuditIssues(docKey, map, storage);
  return map;
}

export function applyIgnoredIssuesToResult(auditResult, ignoreMap) {
  if (!auditResult || auditResult.skipped) {
    return {
      ...auditResult,
      activeIssues: [],
      ignoredIssues: [],
      activeErrorRows: [],
      activeNeedsResubmit: false
    };
  }
  const activeIssues = [];
  const ignoredIssues = [];
  const errorRowSet = new Set();

  for (const it of auditResult.issues || []) {
    const key = auditIssueKey(auditResult.sheetId, it);
    const ignored = ignoreMap?.get(key);
    if (ignored) {
      ignoredIssues.push({
        ...it,
        ignoreKey: key,
        ignoreReason: ignored.reason || DEFAULT_IGNORE_REASON
      });
    } else {
      activeIssues.push(it);
      if (it.severity !== 'warning') {
        errorRowSet.add(it.r);
      }
    }
  }

  const activeErrorRows = [...errorRowSet].sort((a, b) => a - b);
  const dataRows = Array.isArray(auditResult.dataRows) ? auditResult.dataRows : activeErrorRows;
  const activeNeedsResubmit = computeResubmitFlag(dataRows, errorRowSet);

  return {
    ...auditResult,
    activeIssues,
    ignoredIssues,
    activeErrorRows,
    activeNeedsResubmit
  };
}
