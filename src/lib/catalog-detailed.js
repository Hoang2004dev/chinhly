import {
  checkKhaiSinhConsistency, checkSpelling, isAiPlaceholder, isAllCapsName,
  isFormulaError, majorityYear, VBD_TYPE_RULES
} from './catalog-audit.js';

const clean = text => String(text ?? '').normalize('NFC').trim().replace(/\s+/gu, ' ');
const lower = text => clean(text).toLocaleLowerCase('vi');
const annex = title => /^(?:bảng kê|danh sách|thống kê|phụ lục)(?:\s|:)/iu.test(title) && /kèm theo\s+\S/iu.test(title);

function documentNumber(value) {
  const text = clean(value).toUpperCase().replace(/\s*([/.-])\s*/g, '$1');
  const parts = /^(\d+)([A-Z]?)(?:\/(.+))?$/.exec(text);
  if (!parts || /[./-]$|\/\/|\d\s+\d/u.test(text)) return null;
  const number = BigInt(parts[1]);
  const tokens = (parts[3] || '').split('/');
  // 38/1 is a sub-number. The year in 31/2022/TLKT belongs to the series.
  let sub = parts[2];
  if (!sub && /^\d+$/.test(tokens[0]) && (tokens.length === 1 || tokens[0].length !== 4))
    sub = '/' + BigInt(tokens.shift());
  let series = tokens.join('/').replace(/[./-]/g, '-');
  if (/^(?:\d{4}-)?TLKT(?:-BS)?$/.test(series)) series = 'TLKT';
  return {number, sub, series, key: number + sub + '|' + series};
}

function advancing(previous, sub) {
  if (!previous) return !!sub;
  if (sub.startsWith('/') && previous.startsWith('/')) return BigInt(sub.slice(1)) > BigInt(previous.slice(1));
  return sub > previous;
}

function checkNumbers(rows, flag) {
  const first = new Map(), last = new Map();
  for (const row of rows) {
    const doc = documentNumber(row.B);
    if (!doc) {
      flag(row, 'B', row.B.trim() ? 'Số, ký hiệu bị khuyết hoặc sai quy cách.' : 'Khuyết số, ký hiệu.');
      continue;
    }
    if (annex(clean(row.D))) continue;
    const original = first.get(doc.key);
    if (original) {
      if (!original.reported) flag(original.row, 'B', 'Trùng số, ký hiệu với B' + row.r + '.');
      original.reported = true;
      flag(row, 'B', 'Trùng số, ký hiệu với B' + original.row.r + '.');
    } else first.set(doc.key, {row});

    const prev = last.get(doc.series);
    if (prev && prev.key !== doc.key) {
      if (doc.number < prev.number || (doc.number === prev.number && !advancing(prev.sub, doc.sub)))
        flag(row, 'B', 'Số, ký hiệu đi lùi so với B' + prev.r + '.');
      else if (doc.number > prev.number + 1n)
        flag(row, 'B', 'Nhảy số, ký hiệu từ ' + prev.number + ' đến ' + doc.number + ' sau B' + prev.r + '.');
    }
    last.set(doc.series, {...doc, r:row.r});
  }
}

function checkYears(sheet, rows, flag, declared, dateError) {
  const dated = [];
  for (const row of rows) {
    let date = row.C;
    const serial = Number(date) + (sheet.date1904 ? 1462 : 0);
    if (/^\d{5}$/.test(date) && serial >= 25000 && serial <= 60000) {
      const d = new Date(Date.UTC(1899, 11, 30) + serial * 86400000);
      date = [d.getUTCDate(), d.getUTCMonth() + 1, d.getUTCFullYear()].join('/');
    }
    const partial = /^(?:(?:0?[1-9]|1[0-2])\/)?([1-9]\d{3})$/.exec(date);
    if (partial) {
      dated.push({row,year:partial[1],partial:true});
      continue;
    }
    const reason = dateError(date, row.wrongDateFormat);
    if (reason) flag(row, 'C', reason);
    else dated.push({row,year:date.slice(-4)});
  }
  const year = declared || majorityYear(dated);
  for (const entry of dated) {
    if (year && year !== entry.year)
      flag(entry.row, 'C', 'Ngày tháng lệch năm ' + (declared ? 'ở A3' : 'chủ đạo') + ' (' + year + ').');
    else if (entry.partial) {
      entry.row.partialDate = true;
      flag(entry.row, 'C', 'Khuyết ngày hoặc tháng. Đối chiếu PDF và ghi lý do ở G.', true);
    }
  }
}

function folio(text) {
  const m = /^(\d+)(?:\s*[-–—]\s*(\d+))?$/.exec(text.trim());
  if (!m) return null;
  const start = BigInt(m[1]), end = BigInt(m[2] ?? m[1]);
  if (start < 1n || (m[2] && end <= start)) return null;
  return {start, end, range:!!m[2]};
}

function confused78(a, b) {
  const left = String(a), right = String(b);
  if (left.length !== right.length) return false;
  let different = false;
  for (let i = 0; i < left.length; i++) {
    if (left[i] === right[i]) continue;
    if (different || !['78','87'].includes(left[i] + right[i])) return false;
    different = true;
  }
  return different;
}

function checkPages(rows, flag) {
  const pages = rows.map(row => folio(row.F));
  let prev;
  for (const [index, row] of rows.entries()) {
    const page = pages[index];
    if (!page) {
      flag(row, 'F', row.F.trim() ? 'Tờ số sai định dạng hoặc khoảng tờ không tăng.' : 'Khuyết tờ số.');
      prev = null;
      continue;
    }
    const {start} = page;
    let canInfer = index > 0 || start === 1n;
    if (!canInfer) flag(row, 'F', 'Hồ sơ đầu tiên phải bắt đầu từ tờ 1.');
    if (prev && row.r === prev.row.r + 1) {
      const expected = prev.end + 1n, next = pages[index + 1];
      const suspect = start !== expected && (confused78(expected, start) ||
        confused78(prev.end, start) || (start === prev.end && String(start).endsWith('8')));
      if (next && rows[index + 1].r === row.r + 1 && prev.end < next.start && next.start < start) {
        flag(row, 'F', 'Tờ số vọt cao giữa ' + prev.end + ' và ' + next.start + '. Đối chiếu PDF.');
        prev = null;
        continue;
      }
      if (start < expected) {
        flag(row, 'F', 'Tờ số trùng, lùi hoặc chồng lên F' + prev.row.r + '.');
      } else if (start > expected && prev.range) {
        const missing = expected === start - 1n ? String(expected) : expected + '-' + (start - 1n);
        flag(row, 'F', 'Khuyết tờ ' + missing + ' sau F' + prev.row.r + '.');
        canInfer = false;
      } else if (start > expected && prev.canInfer && !suspect) {
        const range = prev.start + '-' + (start - 1n);
        flag(prev.row, 'F', 'Theo F' + row.r + ', kiểm tra khoảng tờ ' + range + ' trên PDF.', true, range);
      }
      if (suspect) flag(row, 'F', 'Nghi nhầm 7/8. Phóng to số viết tay trên PDF để đối chiếu.', true);
      // Do not infer a new range from an uncertain or out-of-order number.
      if (suspect || start < expected) {
        prev = null;
        continue;
      }
    }
    prev = {...page,row,canInfer};
  }
}

function checkTitle(row, title, flag, isCivil = true) {
  const code = /\/(?:\d{4}\/)?([\p{L}]+)(?=[./-]|$)/u.exec(row.B.toUpperCase().replace(/\s/g, ''))?.[1];
  const rule = VBD_TYPE_RULES.find(item => item.code === code);
  const regulation = (code === 'QĐ' || code === 'QD') && /^quy định(?:\s|$)/iu.test(title);
  if (rule && !rule.match.test(title) && !regulation && !annex(title))
    flag(row, 'D', 'Đối chiếu loại văn bản với ký hiệu ' + code + ' (' + rule.label + ').');
  for (const {text,fix} of checkSpelling(title))
    flag(row, 'D', 'Kiểm tra “' + text + '” → “' + fix + '”.');
  if (isCivil) {
    for (const reason of checkKhaiSinhConsistency(title)) flag(row, 'D', reason + '.');
  }

  let names = [];
  if (isCivil && /^(?:giấy (?:khai sinh|khai tử|chứng tử)|(?:tờ khai |về việc )?(?:đăng ký (?:lại |quá hạn )?|trích lục )(?:giấy )?khai (?:sinh|tử))/iu.test(title)) {
    const m = /^Về việc (?:đăng ký (?:lại |quá hạn )?|trích lục )khai (?:sinh|tử) cho (.+)$/u.exec(title);
    if (!m) flag(row, 'D', 'Kiểm tra mẫu “Về việc đăng ký … cho <họ tên>” hoặc “Về việc trích lục … cho <họ tên>”.');
    else names = [m[1]];
  } else if (isCivil && /^(?:giấy chứng nhận kết hôn|(?:tờ khai |về việc )?(?:đăng ký|trích lục) kết hôn)/iu.test(title)) {
    const m = /^Về việc (?:đăng ký|trích lục) kết hôn giữa (.+?) và (.+)$/u.exec(title);
    if (!m) flag(row, 'D', 'Cần đủ hai họ tên theo mẫu “… kết hôn giữa … và …”.');
    else names = m.slice(1);
  } else {
    const person = /(?:cho|của) (?:ông|bà) ([\p{L} -]+)$/iu.exec(title);
    if (person && isAllCapsName(person[1])) names = [person[1]];
  }
  if (names.some(name => isAllCapsName(name) || /(?:^|\s)\p{Ll}/u.test(name.split(/[,(]/)[0])))
    flag(row, 'D', 'Kiểm tra họ tên, viết hoa chữ cái đầu mỗi tiếng.');
}

function checkTitles(rows, flag, isCivil = true) {
  const seen = new Map();
  for (const row of rows) {
    const title = clean(row.D), key = lower(title);
    if (!title) {
      flag(row, 'D', 'Thiếu tên loại và trích yếu.');
      continue;
    }
    const first = seen.get(key);
    if (first) {
      if (!first.reported) flag(first.row, 'D', 'Trùng trích yếu với D' + row.r + '.');
      first.reported = true;
      flag(row, 'D', 'Trùng trích yếu với D' + first.row.r + '.');
    } else seen.set(key, {row});
    checkTitle(row, title, flag, isCivil);
  }
}

function checkAgency(row, flag) {
  const agency = clean(row.E);
  if (!agency) return flag(row, 'E', 'Thiếu cơ quan ban hành hoặc xác nhận. Nếu mờ, ghi lý do ở G.');
  if (/(?:ủy|uỷ) ban nhân dân/iu.test(agency)) flag(row, 'E', 'Viết tắt Ủy ban nhân dân thành UBND.');
  if (/^(?:ông |bà |(?:phó )?chủ tịch |(?:nguyễn|trần|lê|phạm|hoàng|huỳnh|phan|vũ|võ|đặng|bùi|đỗ|hồ|ngô|dương|lý) )/iu.test(agency))
    flag(row, 'E', 'Có thể là tên cá nhân. Kiểm tra tên cơ quan trên văn bản.');
  if (/^(?:ubnd|hđnd|(?:ủy|uỷ) ban nhân dân|công an|đảng ủy)(?: (?:xã|phường|thị trấn|quận|huyện|thành phố|tỉnh))?$/iu.test(agency))
    flag(row, 'E', 'Thiếu địa danh của cơ quan.');
}

function isSingleFolio(text) {
  const m = /^(\d+)(?:\s*[-–—]\s*(\d+))?$/.exec(String(text ?? '').trim());
  if (!m) return false;
  const start = BigInt(m[1]), end = BigInt(m[2] ?? m[1]);
  return start >= 1n && end === start;
}

export function checkAttachmentValue(row, flag, { detailed = false } = {}) {
  const text = clean(row.H);
  if (!text) {
    if (!isSingleFolio(row.F)) flag(row, 'H', 'Thiếu hồ sơ kèm theo.');
    return;
  }
  if (isFormulaError(text)) {
    if (!detailed) flag(row, 'H', 'Công thức trả về lỗi.');
    return;
  }
  const parts = text.split(',').map(s => s.trim());
  if (parts.includes('') || /;/.test(text) || parts.some(p => /^\d+(?:\s+\d+)+$/.test(p))) {
    flag(row, 'H', 'Tách các mục bằng dấu phẩy, ví dụ 1, 2, 3, GSK, Tờ khai.');
  }
  const codes = parts.filter(s => /^\d+$/.test(s)).map(s => s.replace(/^0+(?=\d)/, ''));
  if (new Set(codes).size !== codes.length) {
    flag(row, 'H', 'Trùng mã hồ sơ kèm theo.');
  }
  if (detailed && /\bBHYT\b/iu.test(text)) {
    flag(row, 'H', 'Viết đầy đủ “Bảo Hiểm Y Tế”.', true);
  }
}

function checkAttachments(sheet, rows, flag) {
  const H = clean(sheet.cells.H4?.text);
  if (H !== 'Hồ sơ kèm theo') {
    flag({r:4,H}, 'H', 'Kiểm tra tiêu đề H4, hồ sơ Tư pháp hộ tịch dùng “Hồ sơ kèm theo”.', true, 'Hồ sơ kèm theo');
  }
  for (const row of rows) checkAttachmentValue(row, flag, { detailed: true });
}

const fields = {B:'Số, ký hiệu', C:'Ngày tháng', F:'Tờ số'};
const mentioned = {B:/số,? ký hiệu|số văn bản|số hiệu|khuyết số|trùng số|nhảy số/iu, C:/ngày|tháng|năm/iu, F:/tờ số|số tờ|trùng tờ|khuyết tờ|thiếu tờ/iu};
function checkNotes(sheet, row, issues, flag) {
  const additions = [], missing = [];
  for (const column of 'BCF') {
    const address = column + row.r;
    const issue = issues.get(address);
    const red = ['#EA3323','#FF0000'].includes(sheet.cells[address]?.fill?.toUpperCase());
    const partial = column === 'C' && row.partialDate;
    if (!red && (!issue || (issue.blocked === 'review' && !partial))) continue;
    if (mentioned[column].test(row.G)) continue;
    missing.push(column);
    if (issue) additions.push(fields[column] + ' – ' + issue.reason);
  }
  if (missing.length) {
    const suggestion = additions.length ? [row.G.trim(), ...additions].filter(Boolean).join('; ') : '';
    flag(row, 'G', 'Cần ghi rõ lý do cho cột ' + missing.join(', ') + '.', true, suggestion);
  }
}

export function checkDetailed(sheet, rows, columns, flag, issues, checks, docType = 'tu_phap_ho_tich') {
  if (!rows.length) return;
  const isCivil = docType === 'tu_phap_ho_tich';
  const selected = new Set(columns);
  const A = clean(sheet.cells.A3?.text);
  const declared = /^năm\s*:\s*([1-9]\d{3})$/iu.exec(A)?.[1];
  if (selected.has('A')) {
    if (!declared) flag({r:3,A}, 'A', 'Kiểm tra năm hồ sơ ở A3 theo mẫu “Năm: yyyy”.', true);
    checks.checkSerial(rows, flag);
    for (const row of rows) if (sheet.cells['A'+row.r]?.formula)
      flag(row, 'A', 'STT đang dùng công thức. Kiểm tra trước khi chốt mục lục.', true);
  }
  if (selected.has('B')) checkNumbers(rows,flag);
  if (selected.has('C')) checkYears(sheet,rows,flag,declared,checks.dateError);
  if (selected.has('F')) checkPages(rows,flag);
  if (selected.has('D')) checkTitles(rows,flag,isCivil);
  if (isCivil && selected.has('H')) checkAttachments(sheet,rows,flag);
  for (const row of rows) {
    if (selected.has('E')) checkAgency(row,flag);
    for (const col of selected) {
      if (isFormulaError(row[col])) flag(row,col,'Công thức trả về lỗi.');
      else if (col !== 'G' && isAiPlaceholder(row[col])) flag(row,col,'Nội dung chưa xác định. Đối chiếu bản gốc.',true);
    }
    if (selected.has('G')) checkNotes(sheet,row,issues,flag);
  }
}
