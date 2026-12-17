import JSZip from 'jszip';
import { colToLetters } from './sheet-ops.js';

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
