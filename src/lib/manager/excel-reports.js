import JSZip from 'jszip';
import { colToLetters } from './sheet-ops.js';
import { kids, one, parseXml, relFile, resolvePart, rich, text, val } from '../workbook-xml.js';
import { parseGoogleSheetUrl } from '../gsheet-url.js';

export async function readAuditReportXlsx(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const xml = async path => {
    const part = zip.file(path);
    return part ? parseXml(await part.async('string')).root : null;
  };
  const bookPath = 'xl/workbook.xml';
  const book = await xml(bookPath);
  const bookRels = kids(await xml(relFile(bookPath)), 'Relationship');
  const stringsRel = bookRels.find(rel => val(rel, 'Type', '').endsWith('/sharedStrings'));
  const strings = stringsRel
    ? kids(await xml(resolvePart(bookPath, val(stringsRel, 'Target'))), 'si').map(rich) : [];
  const items = [];
  let recognized = false;

  for (const sheet of kids(one(book, 'sheets'), 'sheet')) {
    const title = val(sheet, 'name', '');
    const duplicates = /^Trùng thừa(?: \d+)?$/.test(title);
    if (!duplicates && !/^Tổng hợp lỗi(?: \d+)?$/.test(title)) continue;
    const sheetRel = bookRels.find(rel => val(rel, 'Id') === val(sheet, 'r:id'));
    const path = resolvePart(bookPath, val(sheetRel, 'Target'));
    const root = await xml(path);
    const rows = kids(one(root, 'sheetData'), 'row');
    const links = new Map(kids(one(root, 'hyperlinks'), 'hyperlink').map(link => [val(link, 'ref'), val(link, 'r:id')]));
    const targets = new Map(kids(await xml(relFile(path)), 'Relationship')
      .filter(rel => val(rel, 'Type', '').endsWith('/hyperlink'))
      .map(rel => [val(rel, 'Id'), val(rel, 'Target')]));
    const contents = row => new Map(kids(row, 'c').map(cell => {
      const kind = val(cell, 't');
      const raw = text(one(cell, 'v'));
      const value = kind === 'inlineStr' ? rich(one(cell, 'is')) : kind === 's' ? strings[Number(raw)] ?? '' : raw;
      return [val(cell, 'r', '').replace(/\d+$/, ''), value];
    }));
    const header = contents(rows[0]);
    if (header.get('A') !== (duplicates ? 'Nhóm trùng' : 'Loại kiểm tra') ||
        header.get('B') !== 'Tên tab' || header.get('C') !== (duplicates ? 'Hàng' : 'Ô')) {
      throw Error('Tiêu đề cột trong tab báo cáo không đúng định dạng.');
    }
    recognized = true;
    for (const row of rows.slice(1)) {
      const cols = contents(row);
      if (![...cols.values()].some(value => value.trim())) continue;
      const target = targets.get(links.get('F' + val(row, 'r')));
      let link = null;
      let linkCell = '';
      if (target) {
        try {
          link = parseGoogleSheetUrl(target);
          const url = new URL(target);
          const hash = new URLSearchParams(url.hash.slice(1));
          linkCell = hash.get('range') || url.searchParams.get('range') || '';
        } catch {
          link = null;
        }
      }
      const tabName = cols.get('B');
      const duplicateCol = /^Cột ([A-Z]{1,3})$/.exec(header.get('D') ?? '')?.[1];
      const cell = (duplicates ? linkCell || (duplicateCol ? duplicateCol + (cols.get('C') ?? '') : '')
        : cols.get('C') ?? '').trim().toUpperCase();
      if (!tabName?.trim() || !/^[A-Z]{1,3}[1-9]\d*$/.test(cell)) {
        throw Error('Dòng ' + val(row, 'r', '?') + ' trong báo cáo thiếu tên tab hoặc địa chỉ ô hợp lệ.');
      }
      items.push({
        stt: items.length + 1,
        sid: link?.spreadsheetId ?? '',
        gid: link?.gid ?? '',
        category: duplicates ? 'Trùng thừa' : cols.get('A') ?? '',
        tabName,
        cell,
        value: duplicates ? [cols.get('D'), cols.get('E')].filter(Boolean).join(' | ') : cols.get('D') ?? '',
        reason: duplicates ? 'Nhóm trùng #' + (cols.get('A') ?? '') : cols.get('E') ?? '',
        solved: false,
        notIt: false,
      });
    }
  }
  if (!recognized) throw Error('Chọn tệp Excel báo cáo lỗi đã xuất từ ứng dụng.');
  return items;
}

const ILLEGAL_XML_RE = /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g;

function cleanText(value) {
  return String(value ?? '').replace(ILLEGAL_XML_RE, '');
}

function escXml(value) {
  return cleanText(value)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&apos;');
}

function safeSheetName(title, used) {
  let base = cleanText(title).replace(/[\\/?*\[\]:]/g, ' ').trim() || 'Sheet';
  base = base.slice(0, 31);
  if (!used.has(base)) {
    used.add(base);
    return base;
  }
  let n = 2;
  while (true) {
    const suffix = ` ${n}`;
    const candidate = base.slice(0, 31 - suffix.length) + suffix;
    if (!used.has(candidate)) {
      used.add(candidate);
      return candidate;
    }
    n++;
  }
}

function cellXml(ref, value, styleId = 0) {
  const sAttr = styleId ? ` s="${styleId}"` : '';
  if (typeof value === 'number' && Number.isFinite(value)) {
    return `<c r="${ref}"${sAttr}><v>${value}</v></c>`;
  }
  const text = cleanText(value);
  const preserve = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : '';
  return `<c r="${ref}"${sAttr} t="inlineStr"><is><t${preserve}>${escXml(text)}</t></is></c>`;
}

function buildWorksheetXml(sheet) {
  const { headers, widths, rows, hyperlinks } = sheet;
  const colCount = headers.length;
  const rowCount = rows.length + 1;
  const lastRef = `${colToLetters(colCount - 1)}${rowCount}`;

  const colsXml = widths
    .map((w, idx) => `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`)
    .join('');

  const rowXmls = [];
  const headerCells = headers.map((h, idx) => cellXml(`${colToLetters(idx)}1`, h, 1)).join('');
  rowXmls.push(`<row r="1">${headerCells}</row>`);

  for (let r = 0; r < rows.length; r++) {
    const rowNum = r + 2;
    const rowValues = rows[r];
    const cells = rowValues
      .map((val, idx) => {
        const ref = `${colToLetters(idx)}${rowNum}`;
        const isLink = idx === colCount - 1 && hyperlinks[r];
        return cellXml(ref, val, isLink ? 2 : 0);
      })
      .join('');
    rowXmls.push(`<row r="${rowNum}">${cells}</row>`);
  }

  let hyperlinksXml = '';
  const rels = [];
  if (hyperlinks.length) {
    const items = [];
    for (let r = 0; r < hyperlinks.length; r++) {
      const target = hyperlinks[r];
      if (!target) continue;
      const rId = `rId${rels.length + 1}`;
      const ref = `${colToLetters(colCount - 1)}${r + 2}`;
      items.push(`<hyperlink ref="${ref}" r:id="${rId}"/>`);
      rels.push(
        `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escXml(target)}" TargetMode="External"/>`,
      );
    }
    if (items.length) {
      hyperlinksXml = `<hyperlinks>${items.join('')}</hyperlinks>`;
    }
  }

  const sheetXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<dimension ref="A1:${lastRef}"/>` +
    `<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>` +
    `<cols>${colsXml}</cols>` +
    `<sheetData>${rowXmls.join('')}</sheetData>` +
    `<autoFilter ref="A1:${lastRef}"/>` +
    hyperlinksXml +
    `</worksheet>`;

  const relsXml = rels.length
    ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`
    : null;

  return { sheetXml, relsXml };
}

function appendPagedSheets(sheets, usedNames, sid, title, headers, widths, entries) {
  let current = null;
  const openPage = () => {
    const name = safeSheetName(current ? `${title} ${sheets.length + 1}` : title, usedNames);
    current = { name, headers, widths, rows: [], hyperlinks: [] };
    sheets.push(current);
  };
  openPage();
  for (const { values, gid, address } of entries) {
    if (current.rows.length >= 65000) {
      openPage();
    }
    current.rows.push([...values, `Mở ô ${address}`]);
    current.hyperlinks.push(`https://docs.google.com/spreadsheets/d/${sid}/edit#gid=${gid}&range=${address}`);
  }
}

export async function buildAuditReportXlsx(sid, cellIssues, duplicateColumns = null, duplicateGroups = [], skipped = []) {
  const sheets = [];
  const usedNames = new Set();

  const issueEntries = cellIssues.map(([category, gid, name, address, value, reason]) => ({
    values: [category, name, address, value, reason],
    gid,
    address,
  }));
  appendPagedSheets(
    sheets,
    usedNames,
    sid,
    'Tổng hợp lỗi',
    ['Loại kiểm tra', 'Tên tab', 'Ô', 'Giá trị', 'Lý do lỗi', 'Liên kết Google Sheets'],
    [20, 28, 12, 28, 70, 24],
    issueEntries,
  );

  if (duplicateColumns && duplicateGroups.length) {
    const dupEntries = [];
    duplicateGroups.forEach((group, idx) => {
      const number = idx + 1;
      for (const [gid, name, row, first, second] of group) {
        dupEntries.push({
          values: [number, name, row, first, second],
          gid,
          address: `${duplicateColumns[0]}${row}`,
        });
      }
    });
    appendPagedSheets(
      sheets,
      usedNames,
      sid,
      'Trùng thừa',
      ['Nhóm trùng', 'Tên tab', 'Hàng', `Cột ${duplicateColumns[0]}`, `Cột ${duplicateColumns[1]}`, 'Liên kết'],
      [14, 28, 10, 32, 70, 20],
      dupEntries,
    );
  }

  if (skipped.length) {
    sheets.push({
      name: safeSheetName('Tab chưa kiểm tra', usedNames),
      headers: ['Tên tab', 'Lý do'],
      widths: [28, 80],
      rows: skipped.map(([name, detail]) => [cleanText(name), cleanText(detail)]),
      hyperlinks: [],
    });
  }

  const zip = new JSZip();
  const overrides = [
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`,
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`,
  ];
  const wbSheets = [];
  const wbRels = [
    `<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
  ];

  sheets.forEach((sheet, idx) => {
    const num = idx + 1;
    const { sheetXml, relsXml } = buildWorksheetXml(sheet);
    zip.file(`xl/worksheets/sheet${num}.xml`, sheetXml);
    if (relsXml) {
      zip.file(`xl/worksheets/_rels/sheet${num}.xml.rels`, relsXml);
    }
    overrides.push(
      `<Override PartName="/xl/worksheets/sheet${num}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
    );
    wbSheets.push(`<sheet name="${escXml(sheet.name)}" sheetId="${num}" r:id="rId${num}"/>`);
    wbRels.push(
      `<Relationship Id="rId${num}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${num}.xml"/>`,
    );
  });

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      overrides.join('') +
      `</Types>`,
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
      `</Relationships>`,
  );

  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      `<sheets>${wbSheets.join('')}</sheets>` +
      `</workbook>`,
  );

  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRels.join('')}</Relationships>`,
  );

  zip.file(
    'xl/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `<fonts count="3">` +
      `<font><sz val="11"/><name val="Calibri"/></font>` +
      `<font><b/><sz val="11"/><name val="Calibri"/></font>` +
      `<font><u/><sz val="11"/><color rgb="FF0563C1"/><name val="Calibri"/></font>` +
      `</fonts>` +
      `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
      `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      `<cellXfs count="3">` +
      `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
      `<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>` +
      `<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>` +
      `</cellXfs>` +
      `</styleSheet>`,
  );

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export function buildAuditJobXlsx(job) {
  const results = job.results || {};
  const cellIssues = [];
  const skipped = [];
  for (const [gid, tab] of Object.entries(results)) {
    for (const issue of tab.issues || []) {
      cellIssues.push([issue.category || '', gid, tab.name, issue.cell, issue.value, issue.reason]);
    }
    if (tab.status === 'BỎ QUA' || tab.status === 'LỖI') {
      skipped.push([tab.name, tab.detail]);
    }
  }
  skipped.push(...(job.duplicateSkipped || []));
  const dupOpt = job.options?.checks?.duplicates || null;
  return buildAuditReportXlsx(
    job.sid,
    cellIssues,
    dupOpt?.columns || null,
    job.duplicateGroups || [],
    skipped,
  );
}
