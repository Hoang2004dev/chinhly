import { addr, letters } from './grid-model.js';

export const AUDIT_RED = '#EA3323';

export const AUDIT_COLUMN_OPTIONS = Object.freeze([
  { id: 'A', label: 'A · STT' },
  { id: 'B', label: 'B · Số, ký hiệu' },
  { id: 'C', label: 'C · Ngày / Năm' },
  { id: 'D', label: 'D · Trích yếu' },
  { id: 'E', label: 'E · Tác giả' },
  { id: 'F', label: 'F · Tờ số' },
  { id: 'H', label: 'H · Kèm theo' },
  { id: 'OTHER', label: 'Đầu trang & AI/CT' }
]);

const SKIPPED_EXACT = new Set([
  'BAO_CAO_LOI',
  'BAO_CAO_LOI_KTV3',
  'LOI TU PHAP',
  'LỖI TƯ PHÁP',
  'LOI VAN BAN DI',
  'LỖI VĂN BẢN ĐI',
  '_KT_MAU_GOC',
  'BAO_CAO_DOI_CHIEU_TU_PHAP',
  'TIEN DO TU PHAP',
  'TIẾN ĐỘ TƯ PHÁP',
  'DM',
  'MAU',
  'MẪU',
  'DANH MUC',
  'DANH MỤC',
  'DANH_MUC',
  'QUY DINH BANG MAU',
  'QUY ĐỊNH BẢNG MÀU'
]);

const SPELLING_PAIRS = [
  ['khai xinh', 'khai sinh'],
  ['đăng kỷ', 'đăng ký'],
  ['giấy chứg sinh', 'giấy chứng sinh'],
  ['chứng minh nhân dâng', 'chứng minh nhân dân'],
  ['kết hônn', 'kết hôn'],
  ['căn cướt công dân', 'căn cước công dân'],
  ['hậu khẩu', 'hộ khẩu'],
  ['hộ khẫu', 'hộ khẩu'],
  ['hộ khấu', 'hộ khẩu'],
  ['kết hồn', 'kết hôn'],
  ['giấy báo tữ', 'giấy báo tử'],
  ['chứng minh nhân dẩn', 'chứng minh nhân dân'],
  ['căn cước công dâng', 'căn cước công dân'],
  ['trích lục hộ tich', 'trích lục hộ tịch'],
  ['trích lụt', 'trích lục'],
  ['giấy cam đoang', 'giấy cam đoan'],
  ['khai sinh sinh', 'khai sinh'],
  ['đăng ký ký', 'đăng ký'],
  ['giấy giấy', 'giấy'],
  ['tờ khai khai', 'tờ khai']
];

export const VBD_TYPE_RULES = [
  { code: 'QĐ', label: 'quyết định', match: /^quyết\s+định\b/iu },
  { code: 'QD', label: 'quyết định', match: /^quyết\s+định\b/iu },
  { code: 'BC', label: 'báo cáo', match: /^báo\s+cáo\b/iu },
  { code: 'KH', label: 'kế hoạch', match: /^kế\s+hoạch\b/iu },
  { code: 'TTR', label: 'tờ trình', match: /^tờ\s+trình\b/iu },
  { code: 'TB', label: 'thông báo', match: /^thông\s+báo\b/iu }
];

const VBD_OTHER_STARTS = /^(?:quyết\s+định|báo\s+cáo|kế\s+hoạch|tờ\s+trình|thông\s+báo|bảng\s+biểu)\b/iu;

function cellDisplay(sheetModel, r, c) {
  const cell = sheetModel?.cells?.[addr(r, c)];
  if (!cell) return '';
  const v = cell.text !== undefined && cell.text !== '' ? cell.text : cell.raw;
  return v == null ? '' : String(v);
}

function normText(v) {
  return String(v ?? '')
    .normalize('NFC')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

export function headerKey(v) {
  return String(v ?? '')
    .normalize('NFKD')
    .toLowerCase()
    .replace(/đ/g, 'd')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]/g, '');
}

export function isSkippedCatalogSheet(name) {
  const raw = String(name ?? '').normalize('NFC').trim().toUpperCase();
  if (!raw) return true;
  if (SKIPPED_EXACT.has(raw)) return true;
  const ascii = raw
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/Đ/g, 'D')
    .replace(/\s+/g, ' ');
  if (SKIPPED_EXACT.has(ascii)) return true;
  return raw.startsWith('LS_BAO_CAO_') || raw.startsWith('__VBD_');
}

export function normalizeCatalogCode(v) {
  let s = String(v ?? '').normalize('NFC').trim();
  let old;
  do {
    old = s;
    s = s.replace(/\.pdf$|\s*\((?:\d+|đánh số lại)\)$|_\d+$/iu, '').trim();
  } while (old !== s);
  return s.replace(/\s+/g, '').replace(/[–—−]/g, '-').toUpperCase();
}

function parseValidDate(text) {
  const s = String(text ?? '').trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) return null;
  const d = Number(m[1]);
  const mo = Number(m[2]);
  const y = Number(m[3]);
  const maxYear = new Date().getFullYear() + 1;
  if (y < 1945 || y > maxYear) return null;
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) {
    return null;
  }
  return {
    day: d,
    month: mo,
    year: String(y),
    key: String(y) + String(mo).padStart(2, '0') + String(d).padStart(2, '0')
  };
}

function extractKinds(v) {
  const normalized = normText(v)
    .replace(/đăng kí/g, 'đăng ký')
    .replace(/đăng ký\s+đăng ký/g, 'đăng ký')
    .replace(/nhận cha\s*,?\s*(?:mẹ\s*,?\s*)?con|cha nhận con/g, 'nhận cha, mẹ, con')
    .replace(/công nhận việc nhận cha(?:,\s*mẹ,\s*con|\s+nhận con)/g, 'đăng ký nhận cha, mẹ, con')
    .replace(/đăng ký lại việc sinh/g, 'đăng ký lại khai sinh')
    .replace(/đăng ký đơn xin đăng ký khai sinh/g, 'đăng ký khai sinh')
    .replace(/đăng ký trích lục|trích lục đăng ký|cấp trích lục/g, 'trích lục');
  const m = normalized.match(
    /(?:đăng ký(?: lại)?|trích lục) (?:khai sinh|khai tử|kết hôn|giám hộ|nhận cha, mẹ, con)|xác nhận tình trạng hôn nhân/giu
  );
  return [...new Set(m || [])];
}

function isNoAttachment(v) {
  return /^không(?:\s+có)?(?:\s+(?:hồ sơ|tài liệu|giấy tờ))?(?:\s+(?:đính kèm|kèm theo))?[.!]?$/iu.test(
    String(v || '').trim()
  );
}

function splitAttachmentText(text) {
  const s = String(text || '').normalize('NFC').trim();
  const doc = /^(?:giấy|tờ\s+khai|đơn|hộ\s+khẩu|chứng\s+minh|căn\s+cước|cmnd|cccd|bhyt|bản\s+sao|trích\s+lục|sổ|biên\s+bản|văn\s+bản|quyết\s+định|phiếu|hộ\s+chiếu|thẻ|xác\s+nhận|cam\s+đoan|cam\s+kết|bản\s+chính|thông\s+báo)(?=\s|[,;:.]|$)/iu;
  const clean = (t) => t.trim().replace(/^(?:có\s+kèm\s+theo|kèm\s+theo|có)(?=\s|:|$)\s*:?\s*/iu, '').trim();
  const m = s.match(/\(\s*([^()]*(?:\([^()]*\)[^()]*)*)\)\s*[.]?\s*$/u);
  if (m) {
    const raw = m[1].trim();
    const att = clean(raw);
    if (isNoAttachment(raw) || /^(?:có|kèm\s+theo)(?=\s|:|$)/iu.test(raw) || doc.test(att)) {
      return { main: s.slice(0, m.index).trim(), att, found: true };
    }
  }
  const k = /(?:^|[\s;,:-])(?:có\s+kèm\s+theo|kèm\s+theo)(?=\s|:|$)\s*:?\s*/iu.exec(s);
  if (k) {
    return {
      main: s.slice(0, k.index).replace(/[\s(,;:-]+$/u, '').trim(),
      att: s.slice(k.index + k[0].length).replace(/\)\s*$/u, '').trim(),
      found: true
    };
  }
  return { main: s, att: '', found: false };
}

function checkAttachmentPhrases(text) {
  const x = splitAttachmentText(text);
  const out = [];
  if (!x.found || !x.att) return ['Thiếu hoặc sai phần kèm theo'];
  if (isNoAttachment(x.att)) return [];
  if (/^(?:hồ sơ|tài liệu|giấy tờ)(?:\s+kèm\s+theo)?[.!]?$/iu.test(x.att)) {
    return ['Loại kèm theo không cụ thể'];
  }
  for (const part of x.att.split(/[;,]/)) {
    const t = part.trim();
    if (!t) continue;
    const cleaned = t.replace(/\bv\s*\/\s*v\b/giu, 'về việc').replace(/ông\s*\/\s*bà/giu, 'ông bà');
    if (/\p{L}\s*\/\s*\p{L}|\s+hoặc\s+/iu.test(cleaned)) {
      out.push('Loại kèm theo không cụ thể: ' + t);
    }
  }
  return out;
}

export function checkKhaiSinhConsistency(text) {
  const s = normText(text)
    .replace(/đăng kí/g, 'đăng ký')
    .replace(/đăng ký lại việc (?:khai )?sinh/g, 'đăng ký lại khai sinh')
    .replace(/đăng ký đơn xin đăng ký khai sinh/g, 'đăng ký khai sinh');
  const x = splitAttachmentText(s);
  if (!x.found || !/đăng ký (?:lại )?khai sinh/.test(x.main)) return [];
  const type = (v) =>
    /đăng ký lại khai sinh/.test(v) ? 'lai' : /đăng ký khai sinh quá hạn/.test(v) ? 'qua' : 'thuong';
  const t = type(x.main);
  const old = /giấy khai sinh cũ/.test(x.att);
  const forms = x.att.split(/[;,]/).filter((v) => /(?:tờ khai|đơn).*đăng ký (?:lại )?khai sinh/.test(v));
  const mismatch = forms.some((f) => type(f) !== t && !(t === 'lai' && type(f) === 'thuong' && old));
  return mismatch || (old && t === 'thuong')
    ? ['Trích yếu và kèm theo không khớp nhau (khai sinh thường/lại)']
    : [];
}

export function checkSpelling(text) {
  const s = String(text || '');
  const out = [];
  const marker = /\(\s*(?:(?:có|kèm\s+theo)(?=\s|:|$)|(?:giấy|tờ\s+khai|đơn|hộ\s+khẩu|chứng\s+minh|căn\s+cước|cmnd|cccd|sổ)(?=\s|:|$))|(?:^|[\s;,:-])kèm\s+theo(?=\s|:|$)|\s[-–—]\s*(?=(?:giấy|tờ\s+khai|đơn|chứng\s+minh|căn\s+cước|hộ\s+khẩu|sổ)\s)/iu.exec(
    s
  );
  const mainEnd = marker ? marker.index : s.length;
  const name = /\s(?:cho|đối\s+với|của)\s/iu.exec(s.slice(0, mainEnd));
  const zones = [[0, name ? name.index : mainEnd]];
  if (marker) zones.push([marker.index, s.length]);

  for (const [a, b] of zones) {
    const part = s.slice(a, b);
    for (const [bad, fix] of SPELLING_PAIRS) {
      const re = new RegExp('(?<![\\p{L}\\p{M}])' + bad.replace(/ /g, '\\s+') + '(?![\\p{L}\\p{M}])', 'giu');
      for (const m of part.matchAll(re)) {
        out.push({ text: m[0], fix });
      }
    }
    for (const m of part.matchAll(/:\s*(,)|([,;])\s*[,;]/gu)) {
      const pos = a + m.index + (m[1] ? m[0].lastIndexOf(',') : m[0].length - 1);
      out.push({ text: s[pos], fix: 'bỏ dấu câu thừa' });
    }
  }
  return out;
}

export function isAiPlaceholder(value) {
  const s = String(value ?? '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .trim();
  return /\bnot\s+in\s+source\b|\bnot\s+found\s+in\s+source\b|\bn\s*\/\s*a\b|\bkhong\s+tim\s+thay\b|\bkhong\s+ro\b|\bkhong\s+biet\b|\bchua\s+ro\b|\bchua\s+biet\b|\bkhong\s+xac\s+dinh\b/.test(
    s
  );
}

export function isFormulaError(value) {
  const s = String(value ?? '').trim().toUpperCase();
  return /^#(?:VALUE!|REF!|DIV\/0!|N\/A(?:!|$)|NAME\?|NUM!|NULL!|ERROR!|SPILL!|CALC!|FIELD!|GETTING_DATA|CYCLE!|PARSE!)(?:\s|$)/.test(
    s
  );
}

export function majorityYear(rows) {
  const counts = new Map();
  for (const x of rows) {
    if (x.year) counts.set(String(x.year), (counts.get(String(x.year)) || 0) + 1);
  }
  const sorted = [...counts.entries()].sort((a, b) => b[1] - a[1]);
  if (!sorted.length) return '';
  if (sorted.length > 1 && sorted[0][1] === sorted[1][1]) return '';
  return sorted[0][0];
}

function parseDeclaredNotes(noteTexts) {
  const out = [];
  for (const v of noteTexts) {
    const t = normText(v).replace(/[\u200b-\u200d\ufeff]/g, '').replace(/[–—−]/g, '-');
    for (const m of t.matchAll(
      /(thiếu|khuyết|trùng)\s+(?:số\s+)?(văn bản|tờ)\s*(?:số\s*)?((?:\d+(?:\s*(?:-|đến(?:\s+số)?)\s*\d+)?)(?:\s*[,;]\s*\d+(?:\s*(?:-|đến(?:\s+số)?)\s*\d+)?)*)/giu
    )) {
      for (const part of m[3].split(/[,;]/)) {
        const nums = (part.match(/\d+/g) || []).map(Number);
        if (!nums.length) continue;
        const a = nums[0];
        const b = nums[1] ?? a;
        if (Number.isSafeInteger(a) && Number.isSafeInteger(b) && b >= a) {
          out.push({
            kind: m[2] === 'tờ' ? 'to' : 'vb',
            type: m[1] === 'trùng' ? 'trùng' : 'khuyết',
            a,
            b
          });
        }
      }
    }
  }
  return out;
}

function isAcknowledged(notes, kind, type, a, b) {
  let next = a;
  for (const x of notes.filter((n) => n.kind === kind && n.type === type).sort((u, v) => u.a - v.a)) {
    if (x.b < next) continue;
    if (x.a > next) break;
    next = x.b + 1;
    if (next > b) return true;
  }
  return false;
}

function checkDocNumbers(docs, range) {
  const out = [];
  const valid = [];
  const seen = new Set();
  const push = (d, msg) => out.push({ row: d.row, msg });

  for (const d of docs) {
    let ok = true;
    if (range && range[0] <= range[1] && (d.so < range[0] || d.so > range[1])) {
      push(d, `Số ${d.so} ngoài phạm vi danh mục (${range.join('-')})`);
      ok = false;
    }
    if (ok) valid.push(d);
  }

  const unique = [];
  for (const d of valid) {
    if (seen.has(d.so)) {
      push(d, `Trùng văn bản số ${d.so}`);
      continue;
    }
    seen.add(d.so);
    unique.push(d);
  }

  const bad = new Set();
  for (let i = 1; i < unique.length - 1; i++) {
    const p = unique[i - 1].so;
    const x = unique[i].so;
    const q = unique[i + 1].so;
    if (p <= q && (x < p || x > q)) bad.add(i);
  }
  let prev = null;
  for (let i = 0; i < unique.length; i++) {
    const d = unique[i];
    if (bad.has(i) || (prev !== null && d.so < prev)) {
      push(d, 'Sai thứ tự số văn bản');
      continue;
    }
    prev = d.so;
  }

  const sorted = [...seen].sort((a, b) => a - b);
  const first = new Map();
  for (const d of valid) {
    if (!first.has(d.so)) first.set(d.so, d);
  }
  for (let i = 1; i < sorted.length; i++) {
    const a = sorted[i - 1] + 1;
    const b = sorted[i] - 1;
    if (a <= b) push(first.get(sorted[i]), `Khuyết văn bản ${a}${a === b ? '' : '-' + b}`);
  }
  return out;
}

function findLastIndex(arr, predicate) {
  for (let i = arr.length - 1; i >= 0; i--) {
    if (predicate(arr[i], i)) return i;
  }
  return -1;
}

/**
 * Parses `DANH MỤC` read-only into a Map<normalizedCode, info> for sheet cross-checks.
 * Never returns issues against `DANH MỤC`.
 */
export function parseCatalogReference(dmSheetModel) {
  const map = new Map();
  if (!dmSheetModel || !dmSheetModel.maxRow || !dmSheetModel.maxCol) return map;

  const maxScanRows = Math.min(30, dmSheetModel.maxRow);
  const maxCols = Math.min(40, dmSheetModel.maxCol);

  const aliases = {
    box: ['hopmoi', 'sohop', 'hopso', 'hop'],
    hs: ['sokyhieuhoso', 'sokyhieuho', 'sohoso', 'kyhieuhoso', 'sokyhieu'],
    title: ['tieudehoso', 'tieude', 'tenhoso'],
    time: ['thoigiantailieu', 'khoangthoigian', 'thoigian'],
    begin: ['ngaybatdau', 'thoigianbatdau'],
    end: ['ngayketthuc', 'thoigianketthuc'],
    pages: ['soto', 'sotrang', 'sototrang', 'sototrenmucluc', 'sotomucluc', 'sotothucte']
  };

  let headerRowIdx = -1;
  let cols = null;

  for (let r = 1; r <= maxScanRows; r++) {
    const rowKeys = [];
    for (let c = 1; c <= maxCols; c++) {
      rowKeys.push(headerKey(cellDisplay(dmSheetModel, r, c)));
    }
    const titleCol = rowKeys.findIndex((x) => aliases.title.includes(x));
    if (titleCol < 0) continue;

    const c = { title: titleCol + 1 };
    for (const k of ['box', 'hs']) {
      const candidates = rowKeys
        .map((x, j) => ({ x, col: j + 1 }))
        .filter((o) => o.col < c.title && aliases[k].includes(o.x));
      const preferred = k === 'box' ? candidates.filter((o) => o.x === 'hopmoi') : [];
      c[k] = (preferred.length ? preferred : candidates).pop()?.col ?? -1;
    }

    const actualPages = findLastIndex(rowKeys, (x, j) => j + 1 > c.title && x === 'sotothucte');
    const lastPages = findLastIndex(rowKeys, (x, j) => j + 1 > c.title && aliases.pages.includes(x));
    c.pages = actualPages >= 0 ? actualPages + 1 : lastPages >= 0 ? lastPages + 1 : -1;

    if (c.box > 0 && c.hs > 0 && c.title > 0) {
      headerRowIdx = r;
      cols = c;
      break;
    }
  }

  if (headerRowIdx < 0 || !cols) return map;

  // Resolve vertical merges in box column
  const boxOverrides = new Map();
  for (const m of dmSheetModel.merges || []) {
    if (m.c1 <= cols.box && cols.box <= m.c2 && m.r2 > m.r1) {
      const v = cellDisplay(dmSheetModel, m.r1, m.c1).trim();
      for (let r = m.r1; r <= m.r2; r++) boxOverrides.set(r, v);
    }
  }

  let box = '';
  let groupYear = '';
  let sectionTuPhap = null;

  for (let r = headerRowIdx + 1; r <= dmSheetModel.maxRow; r++) {
    const rawBox = (boxOverrides.get(r) ?? cellDisplay(dmSheetModel, r, cols.box)).trim();
    const hs = cellDisplay(dmSheetModel, r, cols.hs).trim();
    const title = cellDisplay(dmSheetModel, r, cols.title).trim();

    if (rawBox && /^\d+[a-z]*$/i.test(rawBox)) box = rawBox;
    if (!hs && /^(?:[ivxlcdm]+[.)]\s*)?(?:lĩnh vực|ủy ban|ubnd)\b/iu.test(title)) {
      if (/lĩnh vực/iu.test(title)) {
        sectionTuPhap = /tư pháp|hộ tịch/iu.test(title);
        groupYear = '';
      }
      continue;
    }
    if (/^năm\s+\d{4}$/iu.test(normText(title))) {
      groupYear = normText(title).match(/\d{4}/)[0];
      continue;
    }
    if (!/^\d+(?:\.\d+)?[a-z]*$/i.test(hs) || /^khuyết$/iu.test(title)) continue;
    if (!box) continue;

    const key = normalizeCatalogCode(`${box}-${hs}`);
    const normTitle = normText(title).replace(/[–—−]/g, '-');
    let rangeMatch = normTitle.match(/(?:từ|tu)\s+(?:số\s*)?(\d+)\s*(?:-|đến\s*(?:số\s*)?)\s*(\d+)/iu);
    const singleMatch = normTitle.match(/(?:khai sinh|khai tử|kết hôn)\s+số\s*(\d+)\s+cho\s/iu);
    if (!rangeMatch && singleMatch) rangeMatch = [singleMatch[0], singleMatch[1], singleMatch[1]];

    const range = rangeMatch ? [Number(rangeMatch[1]), Number(rangeMatch[2])] : null;
    const years = [...new Set([...normTitle.matchAll(/năm\s+(\d{4})/gu)].map((m) => m[1]))];
    const year = years.length === 1 ? years[0] : groupYear;
    const kinds = extractKinds(title);
    const isTuPhap =
      sectionTuPhap === true ||
      kinds.length > 0 ||
      /hộ tịch|cải chính|khai sinh|khai tử|kết hôn|giám hộ|nhận cha/iu.test(title);

    let pages = null;
    if (cols.pages > 0) {
      const pageRaw = cellDisplay(dmSheetModel, r, cols.pages).trim();
      if (/^\d+$/.test(pageRaw)) {
        const n = Number(pageRaw);
        if (n > 0) pages = n;
      }
    }

    if (map.has(key)) {
      map.get(key).ambiguous = true;
      continue;
    }

    map.set(key, {
      key,
      row: r,
      title,
      year,
      range,
      loai: kinds[0] || '',
      loais: kinds,
      pages,
      isTuPhap,
      ambiguous: false
    });
  }

  return map;
}

function detectHeaderRow(sheetModel) {
  const headRows = Math.min(30, sheetModel.maxRow || 0);
  const headCols = Math.min(12, Math.max(6, sheetModel.maxCol || 6));
  for (let r = 1; r <= headRows; r++) {
    const c1 = cellDisplay(sheetModel, r, 1).trim();
    if (/^(?:STT|SỐ\s*THỨ\s*TỰ)$/i.test(c1)) return r;
  }
  for (let r = 1; r <= headRows; r++) {
    for (let c = 2; c <= headCols; c++) {
      const v = cellDisplay(sheetModel, r, c);
      if (/số\s*,?\s*ký\s*hiệu|trích\s*yếu|ngày\s*tháng|tờ\s*số|trang\s*số/i.test(v)) return r;
    }
  }
  return -1;
}

export function isAllCapsName(name) {
  const lettersOnly = String(name || '').replace(/[^\p{L}]/gu, '');
  if (lettersOnly.length < 3) return false;
  return lettersOnly === lettersOnly.toLocaleUpperCase('vi') && lettersOnly !== lettersOnly.toLocaleLowerCase('vi');
}

export function computeResubmitFlag(dataRows, errorRowsSet) {
  if (errorRowsSet.size < 3 || dataRows.length < 3) return false;
  let count = 0;
  for (let i = 0; i < dataRows.length; i++) {
    if (errorRowsSet.has(dataRows[i])) count++;
    if (i >= 10 && errorRowsSet.has(dataRows[i - 10])) count--;
    if (count >= 3) return true;
  }
  return false;
}

/**
 * Audits a single mục lục sheet (read-only).
 * @param {object} sheetModel
 * @param {Map|null} catalogRefMap
 * @param {{ columns?: Iterable<string>|null }} [options]
 */
export function auditCatalogSheet(sheetModel, catalogRefMap = null, options = {}) {
  const sheetId = sheetModel?.id || '';
  const sheetName = sheetModel?.name || '';
  const rawCols = options?.columns ? [...options.columns].map((x) => String(x).toUpperCase()).filter(Boolean) : [];
  const selectedCols = rawCols.length ? new Set(rawCols) : null;
  const want = (id) => !selectedCols || selectedCols.has(id);
  const selectedColumns = selectedCols ? [...selectedCols] : [];

  if (isSkippedCatalogSheet(sheetName)) {
    return {
      sheetId,
      sheetName,
      skipped: true,
      skipReason: 'Sheet hệ thống / danh mục',
      headerRow: -1,
      totalDataRows: 0,
      dataRows: [],
      errorRows: [],
      needsResubmit: false,
      expectedYear: '',
      foundYears: [],
      selectedColumns,
      issues: [],
      redCells: [],
      summaryByCategory: []
    };
  }

  const maxRow = sheetModel?.maxRow || 0;
  const maxCol = sheetModel?.maxCol || 0;
  if (!maxRow || !maxCol) {
    return {
      sheetId,
      sheetName,
      skipped: true,
      skipReason: 'Sheet trống',
      headerRow: -1,
      totalDataRows: 0,
      dataRows: [],
      errorRows: [],
      needsResubmit: false,
      expectedYear: '',
      foundYears: [],
      selectedColumns,
      issues: [],
      redCells: [],
      summaryByCategory: []
    };
  }

  const headerRow = detectHeaderRow(sheetModel);
  if (headerRow < 0) {
    return {
      sheetId,
      sheetName,
      skipped: true,
      skipReason: 'Không tìm thấy dòng tiêu đề STT',
      headerRow: -1,
      totalDataRows: 0,
      dataRows: [],
      errorRows: [],
      needsResubmit: false,
      expectedYear: '',
      foundYears: [],
      selectedColumns,
      issues: [],
      redCells: [],
      summaryByCategory: []
    };
  }

  const codeKey = normalizeCatalogCode(sheetName);
  const catalogInfo = catalogRefMap?.get(codeKey) || null;
  const safeInfo = catalogInfo && !catalogInfo.ambiguous ? catalogInfo : null;

  const issues = [];
  const addIssue = (r, c, category, message, severity = 'error', sampleOverride = null) => {
    const rawSample = sampleOverride !== null ? sampleOverride : cellDisplay(sheetModel, r, c).trim();
    const sample = rawSample || '(ô trống)';
    issues.push({
      r,
      c,
      address: addr(r, c),
      colLetter: letters(c),
      category,
      message,
      severity,
      sample: sample.length > 120 ? sample.slice(0, 117) + '…' : sample
    });
  };

  // 1. Top header block check (rows 1..headerRow-1)
  let headerYear = '';
  let headerYearPos = null;
  for (let r = 1; r < headerRow; r++) {
    for (let c = 1; c <= Math.min(8, maxCol); c++) {
      const txt = cellDisplay(sheetModel, r, c).trim();
      if (!txt) continue;
      const codeMatch = txt.match(/^Số\s*,?\s*ký\s*hiệu\s*hồ\s*sơ\s*:\s*(.+)$/iu);
      if (codeMatch) {
        const val = codeMatch[1].trim();
        if (val && normalizeCatalogCode(val) !== codeKey && want('OTHER')) {
          addIssue(
            r,
            c,
            'Đầu trang không khớp',
            `Số, ký hiệu hồ sơ đầu trang (${val}) khác tên sheet (${sheetName})`,
            'error',
            txt
          );
        }
      }
      const yearMatch = txt.match(/^Năm\s*:\s*(\d{4})\b/iu);
      if (yearMatch) {
        headerYear = yearMatch[1];
        headerYearPos = { r, c, txt };
      }
    }
  }
  if (safeInfo?.year && headerYear && headerYear !== safeInfo.year && headerYearPos && want('OTHER')) {
    addIssue(
      headerYearPos.r,
      headerYearPos.c,
      'Sai năm',
      `Năm đầu trang (${headerYear}) khác Danh mục (${safeInfo.year})`,
      'critical',
      headerYearPos.txt
    );
  }

  // 2. Detect attachment columns from headerRow (Hồ sơ kèm theo / Đính kèm)
  const attachmentCols = [];
  for (let c = 1; c <= maxCol; c++) {
    const k = headerKey(cellDisplay(sheetModel, headerRow, c));
    if (k === 'dinhkem' || k === 'hosokemtheo') attachmentCols.push(c);
  }

  // 3. Collect actual data rows (non-empty in A..F)
  const dataRows = collectCatalogDataRows(sheetModel, headerRow);

  const rowDisplay = (r, c) => cellDisplay(sheetModel, r, c).trim();

  // Detect whether this is a Tư pháp / Hộ tịch sheet
  const isTuPhapSheet = safeInfo
    ? safeInfo.isTuPhap
    : dataRows.some((r) => extractKinds(rowDisplay(r, 4)).length > 0);

  // 4. Col A (STT) check
  let sttExpected = 1;
  for (let idx = 0; idx < dataRows.length; idx++) {
    const r = dataRows[idx];
    const stt = rowDisplay(r, 1);
    const num = /^\d+$/.test(stt) && Number.isSafeInteger(Number(stt)) && Number(stt) > 0 ? Number(stt) : null;
    if ((num === null || num !== sttExpected) && want('A')) {
      const end = Math.min(idx + 3, dataRows.length);
      for (let j = idx; j < end; j++) {
        const rr = dataRows[j];
        addIssue(rr, 1, 'Lỗi STT', num === null ? 'Thiếu hoặc sai định dạng STT' : 'STT không liên tục', 'error');
      }
    }
    sttExpected = num === null ? sttExpected + 1 : num + 1;
  }

  // 5. Col E (Tác giả) check + Author consistency
  const authorGroups = new Map();
  for (const r of dataRows) {
    const author = rowDisplay(r, 5);
    if (!author) {
      if (want('E')) addIssue(r, 5, 'Thiếu tác giả', 'Thiếu tác giả/nội dung', 'error');
    } else {
      const key = normText(author);
      if (!authorGroups.has(key)) authorGroups.set(key, []);
      authorGroups.get(key).push(r);
    }
  }
  if (authorGroups.size > 1 && want('E')) {
    const sortedAuthors = [...authorGroups.entries()].sort((a, b) => b[1].length - a[1].length);
    const topCount = sortedAuthors[0][1].length;
    const isUniqueTop = sortedAuthors[1][1].length < topCount;
    for (let i = isUniqueTop ? 1 : 0; i < sortedAuthors.length; i++) {
      for (const r of sortedAuthors[i][1]) {
        addIssue(r, 5, 'Tác giả không đồng nhất', 'Cách ghi tác giả không đồng nhất trong sheet', 'warning');
      }
    }
  }

  // 6. Exact duplicate rows (same B, C, D, E)
  const exactGroups = new Map();
  const exactRows = new Set();
  for (const r of dataRows) {
    const cols4 = [2, 3, 4, 5].map((c) => rowDisplay(r, c));
    if (!cols4.every(Boolean)) continue;
    const key = JSON.stringify(cols4);
    if (!exactGroups.has(key)) exactGroups.set(key, []);
    exactGroups.get(key).push(r);
  }
  for (const group of exactGroups.values()) {
    if (group.length < 2) continue;
    const docNum = rowDisplay(group[0], 2);
    const pages = group.map((r) => rowDisplay(r, 6) || 'chưa có số tờ').join(', ');
    const msg = `Trùng thừa văn bản ${docNum} | tờ ${pages}`;
    for (const r of group) {
      exactRows.add(r);
      if (want('B')) addIssue(r, 2, 'Trùng thừa văn bản', msg, 'critical');
      if (want('D')) addIssue(r, 4, 'Trùng thừa văn bản', msg, 'critical');
    }
  }

  // Duplicate Số, ký hiệu (col B) + Ngày tháng năm (col C) -> highlight col D on all matching rows
  if (want('D')) {
    const sameBCGroups = new Map();
    for (const r of dataRows) {
      const bRaw = rowDisplay(r, 2);
      const cRaw = rowDisplay(r, 3);
      if (!bRaw || !cRaw) continue;
      const dt = parseValidDate(cRaw);
      const bcKey = JSON.stringify([normText(bRaw), dt ? dt.key : normText(cRaw)]);
      if (!sameBCGroups.has(bcKey)) sameBCGroups.set(bcKey, []);
      sameBCGroups.get(bcKey).push(r);
    }
    for (const group of sameBCGroups.values()) {
      if (group.length < 2) continue;
      const docNum = rowDisplay(group[0], 2);
      const docDate = rowDisplay(group[0], 3);
      const pages = group.map((r) => rowDisplay(r, 6) || `dòng ${r}`).join(', ');
      const msg = `Trùng số ký hiệu (${docNum}) và ngày tháng (${docDate}) | tờ ${pages}`;
      for (const r of group) {
        if (exactRows.has(r)) continue;
        addIssue(r, 4, 'Trùng số ký hiệu và ngày tháng', msg, 'critical');
      }
    }
  }

  // 7. Declared notes in Col G (Ghi chú)
  const declaredNotes = parseDeclaredNotes(dataRows.map((r) => rowDisplay(r, 7)));

  // 8. Col B (Số, ký hiệu) & Col C (Ngày tháng) parsing + STRICT 1-year rule
  const docs = [];
  const allNoNumber = dataRows.length > 0 && dataRows.every((r) => !rowDisplay(r, 2));
  for (const r of dataRows) {
    const s = rowDisplay(r, 2);
    if (!s) {
      if (allNoNumber) {
        if (safeInfo && /không (?:có )?số/iu.test(safeInfo.title)) continue;
        if (safeInfo?.range && want('B')) {
          addIssue(r, 2, 'Thiếu số, ký hiệu', `Thiếu SKH (Danh mục có khoảng số ${safeInfo.range.join('-')})`, 'error');
        }
      } else if (want('B')) {
        addIssue(r, 2, 'Thiếu số, ký hiệu', 'Thiếu số, ký hiệu văn bản', 'error');
      }
      continue;
    }
    const m = s.match(/^(\d+)(?=$|[\s/.-])/);
    if (!m || !Number.isSafeInteger(Number(m[1])) || Number(m[1]) < 1) {
      if (want('B')) addIssue(r, 2, 'Sai định dạng số, ký hiệu', 'Sai định dạng số, ký hiệu văn bản', 'error');
      continue;
    }
    const y = s.match(/^\d+\s*\/\s*(\d{4})(?=$|[\s/.-])/);
    docs.push({ row: r, so: Number(m[1]), year: y ? y[1] : '', raw: s });
  }

  const parsedDates = [];
  for (const r of dataRows) {
    const s = rowDisplay(r, 3);
    if (!s) {
      if (want('C')) addIssue(r, 3, 'Thiếu ngày tháng', 'Thiếu ngày tháng văn bản', 'error');
      continue;
    }
    const dt = parseValidDate(s);
    if (!dt) {
      if (want('C')) addIssue(r, 3, 'Sai ngày tháng', 'Sai định dạng hoặc giá trị ngày tháng', 'error');
    } else {
      parsedDates.push({ row: r, year: dt.year, key: dt.key, raw: s });
    }
  }

  // Determine single expected year for the entire sheet
  const expectedYear =
    safeInfo?.year || headerYear || majorityYear(parsedDates) || majorityYear(docs) || '';

  const foundYears = [
    ...new Set([...parsedDates.map((d) => d.year), ...docs.filter((d) => d.year).map((d) => d.year)])
  ].sort();

  if (expectedYear) {
    if (want('C')) {
      for (const d of parsedDates) {
        if (d.year !== expectedYear) {
          addIssue(d.row, 3, 'Sai năm', `Sai năm ngày tháng ${d.year} (đúng: ${expectedYear})`, 'critical');
        }
      }
    }
    if (want('B')) {
      for (const d of docs) {
        if (d.year && d.year !== expectedYear) {
          addIssue(d.row, 2, 'Sai năm', `Sai năm số, ký hiệu ${d.year} (đúng: ${expectedYear})`, 'critical');
        }
      }
    }
  } else if (foundYears.length > 1) {
    const multiMsg = `Sheet có từ 2 năm trở lên (${foundYears.join(', ')})`;
    if (want('C')) {
      for (const d of parsedDates) {
        addIssue(d.row, 3, 'Sai năm', multiMsg, 'critical');
      }
    }
    if (want('B')) {
      for (const d of docs) {
        if (d.year) addIssue(d.row, 2, 'Sai năm', multiMsg, 'critical');
      }
    }
  }

  // Note: Per user requirement, out-of-order dates/months within the same year are ALLOWED (not flagged).

  // Doc number range/duplicate/gap/order check
  if (want('B')) {
    for (const x of checkDocNumbers(docs, safeInfo ? safeInfo.range : null)) {
      if (exactRows.has(x.row) && x.msg.startsWith('Trùng văn bản số')) continue;
      const ackMatch = x.msg.match(/^(Khuyết văn bản|Trùng văn bản số)\s+(\d+)(?:\s*-\s*(\d+))?$/u);
      if (
        ackMatch &&
        isAcknowledged(
          declaredNotes,
          'vb',
          ackMatch[1].startsWith('Trùng') ? 'trùng' : 'khuyết',
          Number(ackMatch[2]),
          Number(ackMatch[3] || ackMatch[2])
        )
      ) {
        continue;
      }
      addIssue(x.row, 2, 'Lỗi số văn bản', x.msg, 'error');
    }
  }

  // 9. Col D (Trích yếu) & Attachment Columns check
  const namesMap = new Map();
  for (const r of dataRows) {
    const fullText = rowDisplay(r, 4).normalize('NFC');
    const attRaw = attachmentCols.map((c) => rowDisplay(r, c)).filter(Boolean).join('; ');
    const attParsed = splitAttachmentText(fullText);

    if (want('D')) {
      if (attRaw && !attParsed.found) {
        addIssue(r, 4, 'Thiếu phần kèm theo', 'Chưa bổ sung nội dung đính kèm theo cột Hồ sơ kèm theo', 'error');
      }
      if (isNoAttachment(attRaw) && attParsed.found && !isNoAttachment(attParsed.att)) {
        addIssue(r, 4, 'Lệch phần kèm theo', 'Nội dung đính kèm không khớp cột Hồ sơ kèm theo', 'error');
      }
    }

    if (want('H')) {
      for (const ac of attachmentCols) {
        const val = rowDisplay(r, ac);
        if (!val && attParsed.found && attParsed.att && !isNoAttachment(attParsed.att)) {
          addIssue(r, ac, 'Thiếu hồ sơ kèm theo', 'Trích yếu có phần kèm theo nhưng ô Hồ sơ kèm theo đang trống', 'error');
        }
        if (val && /[,;]\s*$/.test(val)) {
          addIssue(r, ac, 'Định dạng hồ sơ kèm theo', 'Dấu phẩy thừa ở cuối ô Hồ sơ kèm theo', 'warning');
        }
        if (val && /(?:^\s*[,;]|[,;]\s*[,;])/.test(val)) {
          addIssue(r, ac, 'Định dạng hồ sơ kèm theo', 'Dấu phẩy đầu ô hoặc lặp dấu phẩy ở cột Hồ sơ kèm theo', 'warning');
        }
      }
    }

    if (want('D')) {
      if (isTuPhapSheet) {
        const mainNorm = normText(attParsed.main);
        if (/đăng ký kết hôn\s+bản sao/u.test(mainNorm)) {
          addIssue(r, 4, 'Sai trích yếu', 'Sai trích yếu: đăng ký kết hôn, không ghi bản sao', 'error');
        }
        for (const sp of checkSpelling(fullText)) {
          addIssue(r, 4, 'Lỗi chính tả', `Chính tả: "${sp.text}" → "${sp.fix}"`, 'error');
        }
        for (const msg of checkAttachmentPhrases(fullText)) {
          addIssue(r, 4, 'Lỗi phần kèm theo', msg, 'error');
        }
        for (const msg of checkKhaiSinhConsistency(fullText)) {
          addIssue(r, 4, 'Trích yếu không khớp kèm theo', msg, 'error');
        }

        // Check citizen proper name for khai sinh / giấy làm chứng
        const mainText = attParsed.main;
        const m = mainText.match(
          /^(?:về\s+việc\s+)?(?:đăng\s+k[ýíỷ]\s+(?:lại\s+)?khai\s+sinh|giấy\s+khai\s+sinh|giấy\s+làm\s+chứng)(?=\s|:|$)\s*(.*)/iu
        );
        if (m) {
          let name = m[1]
            .replace(/^\s*[:-]\s*/, '')
            .replace(/^(?:(?:của|cho|ông|bà|cháu|em|trẻ|họ và tên|họ tên)\s*[:-]?\s+)+/iu, '')
            .trim();
          name = name.split(
            /\s*[,;()\n]|\s+(?:sinh ngày|sinh năm|ngày sinh|năm sinh|trú tại|địa chỉ|về việc|số giấy)(?=\s|:|$)/iu
          )[0].trim();

          if (!/^(?:cũ|mới|bản\s+sao|bản\s+chính|trích\s+lục)$/iu.test(name)) {
            if (!name || !/\p{L}/u.test(name)) {
              addIssue(r, 4, 'Lỗi tên riêng', 'Thiếu tên riêng công dân', 'error');
            } else {
              if (/\d/.test(name)) {
                addIssue(r, 4, 'Lỗi tên riêng', `Tên riêng chứa số: ${name}`, 'error');
              }
              if (isAllCapsName(name)) {
                addIssue(r, 4, 'Định dạng tên riêng', `Tên riêng viết in hoa toàn bộ: ${name}`, 'warning');
              }
              const nameKey = normText(name);
              if (!namesMap.has(nameKey)) namesMap.set(nameKey, []);
              namesMap.get(nameKey).push({ row: r, name });
            }
          }
        }
      } else {
        // Văn bản đi: check mismatch between Col B symbol code (BC/QĐ/KH/TTr/TB) and Col D opening
        const sym = rowDisplay(r, 2);
        const symMatch = sym.match(/^\d+(?:\s*\/\s*\d{4})?\s*\/\s*([A-ZĐ]+)(?=$|[\s.-])/iu);
        if (symMatch && fullText) {
          const code = symMatch[1].toUpperCase();
          const rule = VBD_TYPE_RULES.find((x) => x.code === code);
          if (rule && VBD_OTHER_STARTS.test(fullText) && !rule.match.test(fullText)) {
            addIssue(
              r,
              4,
              'Ký hiệu chưa khớp trích yếu',
              `Số ký hiệu ghi ${symMatch[1]} (${rule.label}) nhưng trích yếu mở đầu khác loại`,
              'warning'
            );
          }
        }
      }
    }
  }

  if (want('D')) {
    for (const group of namesMap.values()) {
      if (group.length > 1) {
        const pages = group.map((x) => rowDisplay(x.row, 6) || `dòng ${x.row}`);
        const msg = `Trùng tên riêng: ${group[0].name} | tờ ${pages.join(', ')}`;
        for (const x of group) {
          addIssue(x.row, 4, 'Trùng tên riêng', msg, 'error');
        }
      }
    }
  }

  // 10. Col F (Tờ số / Trang số) check
  if (want('F')) {
    const hasNoAttCol = (r) =>
      isNoAttachment(splitAttachmentText(rowDisplay(r, 4)).att) ||
      attachmentCols.some((c) => isNoAttachment(rowDisplay(r, c)));

    const singleNumericIdx = new Set();
    for (let idx = 1; idx < dataRows.length; idx++) {
      const prevR = dataRows[idx - 1];
      const curR = dataRows[idx];
      const prevSingle = /^\d+$/.test(rowDisplay(prevR, 6)) && !hasNoAttCol(prevR);
      const curSingle = /^\d+$/.test(rowDisplay(curR, 6)) && !hasNoAttCol(curR);
      if (prevSingle && curSingle && Number(rowDisplay(curR, 6)) > Number(rowDisplay(prevR, 6)) + 1) {
        singleNumericIdx.add(prevR);
        singleNumericIdx.add(curR);
      }
    }

    let endBefore = null;
    let lastValidEndPage = null;
    let lastValidPageRow = null;

    for (let idx = 0; idx < dataRows.length; idx++) {
      const r = dataRows[idx];
      const s = rowDisplay(r, 6);
      if (!s) {
        addIssue(r, 6, 'Thiếu tờ số', 'Thiếu số tờ / trang số', 'error');
        continue;
      }
      const m = s.match(/^(\d+)\s*([a-z]*)(?:\s*[-–—]\s*(\d+)\s*([a-z]*))?$/i);
      if (!m) {
        addIssue(r, 6, 'Sai định dạng tờ số', 'Sai định dạng tờ số', 'error');
        continue;
      }
      if ((m[1].length > 1 && m[1].startsWith('0')) || (m[3] && m[3].length > 1 && m[3].startsWith('0'))) {
        addIssue(r, 6, 'Định dạng tờ số', `Số tờ có số 0 ở đầu (${s})`, 'warning');
      }
      const a = Number(m[1]);
      const b = m[3] ? Number(m[3]) : a;
      const hasSuffix = Boolean(m[2] || m[4]);

      if (!Number.isSafeInteger(a) || !Number.isSafeInteger(b) || a <= 0 || b < a) {
        addIssue(r, 6, 'Sai giá trị tờ số', 'Sai giá trị tờ số (số cuối nhỏ hơn số đầu)', 'error');
        continue;
      }
      if (hasSuffix) {
        addIssue(r, 6, 'Lỗi tờ số', 'Tờ số có chữ hậu tố — kiểm lại trùng, khuyết', 'warning');
      } else if (singleNumericIdx.has(r)) {
        addIssue(r, 6, 'Lỗi tờ số', 'Thiếu số đuôi tờ số', 'error');
      } else if (!m[3] && isTuPhapSheet && !hasNoAttCol(r)) {
        addIssue(r, 6, 'Lỗi tờ số', 'Tờ số đứng một mình (hồ sơ có kèm theo)', 'warning');
      }

      if (endBefore === null && a !== 1) {
        addIssue(r, 6, 'Lỗi tờ số', 'Tờ đầu tiên không phải 1', 'error');
      }
      const bothMissingTail =
        idx > 0 && singleNumericIdx.has(r) && singleNumericIdx.has(dataRows[idx - 1]);
      if (endBefore !== null && a > endBefore + 1 && !bothMissingTail) {
        const first = endBefore + 1;
        if (!isAcknowledged(declaredNotes, 'to', 'khuyết', first, a - 1)) {
          addIssue(r, 6, 'Khuyết tờ', `Khuyết tờ ${first}${a - 1 > first ? '-' + (a - 1) : ''}`, 'error');
        }
      }
      if (endBefore !== null && a <= endBefore && !(hasSuffix && m[2] && a === endBefore)) {
        if (!isAcknowledged(declaredNotes, 'to', 'trùng', a, Math.min(b, endBefore))) {
          addIssue(r, 6, 'Trùng hoặc lùi tờ', `Trùng hoặc lùi tờ ${a}`, 'error');
        }
      }

      endBefore = b;
      lastValidEndPage = b;
      lastValidPageRow = r;
    }

    if (safeInfo?.pages && lastValidEndPage !== null && lastValidEndPage !== safeInfo.pages) {
      addIssue(
        lastValidPageRow,
        6,
        'Lệch tổng số tờ Danh mục',
        `Tờ cuối là ${lastValidEndPage}, khác Danh mục (${safeInfo.pages})`,
        'error'
      );
    }
  }

  // 11. Full-sheet scan for formula errors & AI placeholders
  for (const key of Object.keys(sheetModel.cells || {})) {
    const val = sheetModel.cells[key];
    const txt = val?.text !== undefined && val?.text !== '' ? val.text : val?.raw;
    if (txt == null || txt === '') continue;
    const match = /^([A-Z]+)([1-9]\d*)$/.exec(key);
    if (!match) continue;
    const r = Number(match[2]);
    let c = 0;
    for (const ch of match[1]) c = c * 26 + ch.charCodeAt(0) - 64;
    const colBucket =
      c === 1
        ? 'A'
        : c === 2
          ? 'B'
          : c === 3
            ? 'C'
            : c === 4
              ? 'D'
              : c === 5
                ? 'E'
                : c === 6
                  ? 'F'
                  : attachmentCols.includes(c)
                    ? 'H'
                    : 'OTHER';
    if (!want('OTHER') && !want(colBucket)) continue;
    if (isFormulaError(txt)) {
      addIssue(r, c, 'Lỗi công thức', `Lỗi công thức: ${String(txt).trim()}`, 'critical', String(txt));
    } else if (isAiPlaceholder(txt)) {
      addIssue(r, c, 'Nội dung AI / chưa rõ', 'Thông báo AI / nội dung không xác định', 'error', String(txt));
    }
  }

  return buildAuditSummaryFields({
    sheetId,
    sheetName,
    skipped: false,
    skipReason: '',
    headerRow,
    totalDataRows: dataRows.length,
    dataRows,
    expectedYear,
    foundYears,
    selectedColumns,
    issues
  });
}

function collectCatalogDataRows(sheetModel, headerRow) {
  const maxRow = sheetModel?.maxRow || 0;
  const dataRows = [];
  for (let r = headerRow + 1; r <= maxRow; r++) {
    let hasValue = false;
    for (let c = 1; c <= 6; c++) {
      if (cellDisplay(sheetModel, r, c).trim() !== '') {
        hasValue = true;
        break;
      }
    }
    if (hasValue) dataRows.push(r);
  }
  return dataRows;
}

function buildAuditSummaryFields(base) {
  const issues = [...(base.issues || [])].sort((a, b) => a.r - b.r || a.c - b.c);
  const redCellMap = new Map();
  const errorRowSet = new Set();
  for (const it of issues) {
    if (it.severity !== 'warning') {
      errorRowSet.add(it.r);
      redCellMap.set(it.address, { r: it.r, c: it.c, address: it.address });
    }
  }
  const errorRows = [...errorRowSet].sort((a, b) => a - b);
  const needsResubmit = computeResubmitFlag(base.dataRows || [], errorRowSet);
  const summaryMap = new Map();
  for (const it of issues) {
    if (!summaryMap.has(it.category)) {
      summaryMap.set(it.category, { category: it.category, count: 0, severity: it.severity });
    }
    const entry = summaryMap.get(it.category);
    entry.count += 1;
    if (it.severity === 'critical') entry.severity = 'critical';
    else if (it.severity === 'error' && entry.severity === 'warning') entry.severity = 'error';
  }
  return {
    ...base,
    errorRows,
    needsResubmit,
    issues,
    redCells: [...redCellMap.values()],
    summaryByCategory: [...summaryMap.values()]
  };
}

/**
 * Computes minimal sequential STT (column A: 1, 2, 3...) edits for a catalog sheet.
 * Preserves existing formatting and skips non-anchor covered merge cells.
 */
export function buildSttRenumberChanges(sheetModel) {
  if (!sheetModel || isSkippedCatalogSheet(sheetModel.name)) return [];
  const headerRow = detectHeaderRow(sheetModel);
  if (headerRow < 0) return [];
  const dataRows = collectCatalogDataRows(sheetModel, headerRow);
  if (!dataRows.length) return [];

  const merges = Array.isArray(sheetModel.merges) ? sheetModel.merges : [];
  const isCoveredNonAnchorColA = (r) =>
    merges.some((m) => r >= m.r1 && r <= m.r2 && 1 >= m.c1 && 1 <= m.c2 && (r !== m.r1 || 1 !== m.c1));

  const changes = [];
  for (let idx = 0; idx < dataRows.length; idx++) {
    const r = dataRows[idx];
    if (isCoveredNonAnchorColA(r)) continue;
    const expected = String(idx + 1);
    const cell = sheetModel.cells?.[addr(r, 1)];
    const curRaw = String(cell?.raw ?? cell?.text ?? '').trim();
    if (cell?.formula || curRaw !== expected) {
      changes.push({ r, c: 1, value: expected });
    }
  }
  return changes;
}

/** Returns a cloned audit result with `Lỗi STT` issues removed and summary fields recalculated. */
export function clearSttErrorsFromAuditResult(auditResult) {
  if (!auditResult || auditResult.skipped) return auditResult;
  const remaining = (auditResult.issues || []).filter((it) => it.category !== 'Lỗi STT');
  return buildAuditSummaryFields({ ...auditResult, issues: remaining });
}

/**
 * Selects target mục lục sheets according to scope ('current' | 'range' | 'all').
 */
export function selectCatalogSheetRange(
  sheets,
  { scope = 'current', activeSheetId = '', startSheetId = '', endSheetId = '' } = {}
) {
  const list = Array.isArray(sheets) ? sheets : [];
  if (scope === 'current') {
    return list.filter((s) => s.id === activeSheetId);
  }
  if (scope === 'all') {
    return list.filter((s) => !isSkippedCatalogSheet(s.name));
  }
  if (scope === 'range') {
    const a = startSheetId
      ? list.findIndex((s) => s.id === startSheetId)
      : list.findIndex((s) => !isSkippedCatalogSheet(s.name));
    const b = endSheetId
      ? list.findIndex((s) => s.id === endSheetId)
      : findLastIndex(list, (s) => !isSkippedCatalogSheet(s.name));
    if (a < 0 || b < 0) return [];
    if (b < a) throw Error('Sheet kết thúc nằm trước sheet bắt đầu.');
    return list.slice(a, b + 1).filter((s) => !isSkippedCatalogSheet(s.name));
  }
  return [];
}

/**
 * Converts an audit result into cell formatting changes suitable for `book.edit(sheetId, changes)`.
 */
export function buildAuditHighlightChanges(
  auditResult,
  { includeWarnings = false, fill = AUDIT_RED, color = '#000000' } = {}
) {
  if (!auditResult?.issues?.length) return [];
  const seen = new Map();
  for (const it of auditResult.issues) {
    if (it.reviewOnly) continue;
    if (!includeWarnings && it.severity === 'warning') continue;
    const key = `${it.r}:${it.c}`;
    if (!seen.has(key)) {
      seen.set(key, { r: it.r, c: it.c, format: { fill, color } });
    }
  }
  return [...seen.values()].sort((a, b) => a.r - b.r || a.c - b.c);
}

const KNOWN_AUDIT_RED_FILLS = new Set([
  '#EA3323',
  '#FF0000',
  '#E06666',
  '#F4CCCC',
  '#CC0000',
  '#D93025',
  '#EF4444',
  '#DC2626',
]);

/**
 * Returns true if a normalized or raw `#RRGGBB` fill looks like a red error highlight.
 */
export function isAuditRedFill(fill) {
  const hex = String(fill || '').trim().toUpperCase();
  if (!/^#[0-9A-F]{6}$/.test(hex)) return false;
  if (KNOWN_AUDIT_RED_FILLS.has(hex)) return true;
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  return r >= 170 && g <= 115 && b <= 115 && r - Math.max(g, b) >= 60;
}

/**
 * Builds minimal `{ r, c, format: { fill: '' } }` patches to clear cell backgrounds on a sheet.
 * `mode`: `'red'` (only audit-red fills, default) or `'all'` (any non-empty fill).
 */
export function buildClearFillChanges(sheet, { mode = 'red', columns = null } = {}) {
  if (!sheet?.cells) return [];
  const colFilter =
    columns && (Array.isArray(columns) ? columns.length : columns.size)
      ? new Set([...columns].map((col) => {
          if (Number.isInteger(col)) return col;
          const s = String(col || '').trim().toUpperCase();
          let n = 0;
          for (let i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
          return n;
        }).filter((n) => n >= 1))
      : null;

  const out = [];
  for (const [ref, cell] of Object.entries(sheet.cells)) {
    const fill = String(cell?.style?.fill || '').trim();
    if (!fill) continue;
    if (mode === 'red' && !isAuditRedFill(fill)) continue;
    const m = /^([A-Z]+)([1-9]\d*)$/i.exec(ref);
    if (!m) continue;
    let c = 0;
    const colStr = m[1].toUpperCase();
    for (let i = 0; i < colStr.length; i++) c = c * 26 + (colStr.charCodeAt(i) - 64);
    const r = Number(m[2]);
    if (colFilter && !colFilter.has(c)) continue;
    out.push({ r, c, format: { fill: '' } });
  }
  return out.sort((a, b) => a.r - b.r || a.c - b.c);
}
