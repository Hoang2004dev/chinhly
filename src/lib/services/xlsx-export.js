import JSZip from 'jszip';
import { addr, position } from '../grid-model.js';

function escXml(val) {
  return String(val ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function safeSheetTitle(name, used) {
  let clean = String(name || 'Sheet')
    .replace(/[\\/?*:[\]\x00-\x1f]/g, '_')
    .replace(/^'+|'+$/g, '')
    .trim()
    .slice(0, 31) || 'Sheet';
  let candidate = clean;
  let seq = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ` (${seq++})`;
    candidate = clean.slice(0, 31 - suffix.length) + suffix;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function isPlainNumber(s) {
  if (typeof s !== 'string' || !s || s.length > 15) return false;
  if (!/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(s)) return false;
  return Number.isFinite(Number(s));
}

/**
 * Builds a clean, standards-compliant OOXML (.xlsx) byte buffer from sheet grid snapshots.
 */
export async function buildXlsxFromSheets(sheets, activeSheetId = '') {
  if (!Array.isArray(sheets) || !sheets.length) {
    throw Error('Không có dữ liệu sheet để xuất ra tệp Excel.');
  }
  const zip = new JSZip();

  const fonts = [{ key: 'Times New Roman|15|0|0|0|', xml: '<font><sz val="15"/><name val="Times New Roman"/></font>' }];
  const fontIndex = new Map([[fonts[0].key, 0]]);
  const fills = [
    { key: 'none', xml: '<fill><patternFill patternType="none"/></fill>' },
    { key: 'gray125', xml: '<fill><patternFill patternType="gray125"/></fill>' }
  ];
  const fillIndex = new Map([['', 0]]);
  const xfs = [{ key: '0|0|left|center|0', xml: '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' }];
  const xfIndex = new Map([[xfs[0].key, 0]]);

  function styleIdFor(st = {}) {
    const family = String(st.font || 'Times New Roman').slice(0, 64);
    const size = Number(st.size) > 0 ? Number(st.size) : 15;
    const b = st.bold ? 1 : 0;
    const i = st.italic ? 1 : 0;
    const u = st.underline ? 1 : 0;
    const fg = typeof st.color === 'string' && /^#[0-9a-f]{6}$/i.test(st.color) ? 'FF' + st.color.slice(1).toUpperCase() : '';
    const fKey = `${family}|${size}|${b}|${i}|${u}|${fg}`;
    let fId = fontIndex.get(fKey);
    if (fId === undefined) {
      fId = fonts.length;
      const parts = [
        b ? '<b/>' : '',
        i ? '<i/>' : '',
        u ? '<u/>' : '',
        `<sz val="${size}"/>`,
        fg ? `<color rgb="${fg}"/>` : '',
        `<name val="${escXml(family)}"/>`
      ].join('');
      fonts.push({ key: fKey, xml: `<font>${parts}</font>` });
      fontIndex.set(fKey, fId);
    }

    const bg = typeof st.fill === 'string' && /^#[0-9a-f]{6}$/i.test(st.fill) ? 'FF' + st.fill.slice(1).toUpperCase() : '';
    let flId = fillIndex.get(bg);
    if (flId === undefined) {
      flId = fills.length;
      fills.push({
        key: bg,
        xml: `<fill><patternFill patternType="solid"><fgColor rgb="${bg}"/><bgColor indexed="64"/></patternFill></fill>`
      });
      fillIndex.set(bg, flId);
    }

    const align = ['left', 'center', 'right'].includes(st.align) ? st.align : '';
    const valign = ['top', 'center', 'bottom'].includes(st.valign) ? st.valign : '';
    const wrap = st.wrap ? 1 : 0;
    const xKey = `${fId}|${flId}|${align}|${valign}|${wrap}`;
    let xId = xfIndex.get(xKey);
    if (xId === undefined) {
      xId = xfs.length;
      const hasAlign = Boolean(align || valign || wrap);
      const alignXml = hasAlign
        ? `<alignment${align ? ` horizontal="${align}"` : ''}${valign ? ` vertical="${valign}"` : ''}${wrap ? ' wrapText="1"' : ''}/>`
        : '';
      xfs.push({
        key: xKey,
        xml: `<xf numFmtId="0" fontId="${fId}" fillId="${flId}" borderId="0" xfId="0" applyFont="1"${flId ? ' applyFill="1"' : ''}${hasAlign ? ' applyAlignment="1"' : ''}>${alignXml}</xf>`
      });
      xfIndex.set(xKey, xId);
    }
    return xId;
  }

  const usedTitles = new Set();
  const wbSheets = [];
  const wbRels = [
    '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
  ];
  const ctOverrides = [
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
  ];

  let activeTab = 0;

  sheets.forEach((sh, idx) => {
    const n = idx + 1;
    if (sh.id === activeSheetId) activeTab = idx;
    const title = safeSheetTitle(sh.name, usedTitles);
    wbSheets.push(`<sheet name="${escXml(title)}" sheetId="${n}" r:id="rId${n}"/>`);
    wbRels.push(
      `<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${n}.xml"/>`
    );
    ctOverrides.push(
      `<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    );

    const byRow = new Map();
    let maxR = Math.max(1, sh.maxRow || 1);
    let maxC = Math.max(1, sh.maxCol || 1);

    for (const [ref, cell] of Object.entries(sh.cells || {})) {
      const p = position(ref);
      if (!p) continue;
      maxR = Math.max(maxR, p.r);
      maxC = Math.max(maxC, p.c);
      if (!byRow.has(p.r)) byRow.set(p.r, []);
      byRow.get(p.r).push({ c: p.c, ref, cell });
    }

    const tabColorXml =
      typeof sh.color === 'string' && /^#[0-9a-f]{6}$/i.test(sh.color)
        ? `<sheetPr><tabColor rgb="FF${sh.color.slice(1).toUpperCase()}"/></sheetPr>`
        : '';

    const colEntries = Object.entries(sh.widths || {})
      .map(([k, v]) => [Number(k), Number(v)])
      .filter(([k, v]) => Number.isInteger(k) && k >= 1 && k <= 512 && Number.isFinite(v) && v >= 0)
      .sort((a, b) => a[0] - b[0]);
    const colsXml = colEntries.length
      ? `<cols>${colEntries
          .map(([cIdx, px]) =>
            px === 0
              ? `<col min="${cIdx}" max="${cIdx}" width="10" hidden="1" customWidth="1"/>`
              : `<col min="${cIdx}" max="${cIdx}" width="${Math.max(0.5, Number(((px - 5) / 7).toFixed(2)))}" customWidth="1"/>`
          )
          .join('')}</cols>`
      : '';

    const rowSet = new Set([...byRow.keys(), ...Object.keys(sh.heights || {}).map(Number).filter(r => r >= 1 && r <= maxR)]);
    const sortedRows = [...rowSet].sort((a, b) => a - b);

    const rowsXml = sortedRows
      .map(r => {
        const hPx = sh.heights?.[r];
        const hAttrs =
          hPx === 0
            ? ' hidden="1" customHeight="1"'
            : Number(hPx) > 0
              ? ` ht="${Number((Number(hPx) * 0.75).toFixed(2))}" customHeight="1"`
              : '';
        const rowCells = (byRow.get(r) || []).sort((a, b) => a.c - b.c);
        const cellsXml = rowCells
          .map(({ ref, cell }) => {
            const sId = cell.style && Object.keys(cell.style).length ? styleIdFor(cell.style) : 0;
            const sAttr = sId ? ` s="${sId}"` : '';
            const raw = String(cell.raw ?? cell.text ?? '');
            if (cell.formula && raw.startsWith('=')) {
              const cached = String(cell.text ?? '');
              const vTag = isPlainNumber(cached) ? `<v>${cached}</v>` : '';
              return `<c r="${ref}"${sAttr}><f>${escXml(raw.slice(1))}</f>${vTag}</c>`;
            }
            const clean = raw.startsWith("'") ? raw.slice(1) : raw;
            if (!clean) {
              return sId ? `<c r="${ref}"${sAttr}/>` : '';
            }
            if (!raw.startsWith("'") && isPlainNumber(clean)) {
              return `<c r="${ref}"${sAttr}><v>${clean}</v></c>`;
            }
            return `<c r="${ref}" t="inlineStr"${sAttr}><is><t xml:space="preserve">${escXml(clean)}</t></is></c>`;
          })
          .filter(Boolean)
          .join('');
        if (!cellsXml && !hAttrs) return '';
        return `<row r="${r}"${hAttrs}>${cellsXml}</row>`;
      })
      .filter(Boolean)
      .join('');

    const merges = (sh.merges || []).filter(m => m.r2 > m.r1 || m.c2 > m.c1);
    const mergesXml = merges.length
      ? `<mergeCells count="${merges.length}">${merges
          .map(m => `<mergeCell ref="${addr(m.r1, m.c1)}:${addr(m.r2, m.c2)}"/>`)
          .join('')}</mergeCells>`
      : '';

    const wsXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `${tabColorXml}<dimension ref="A1:${addr(maxR, maxC)}"/>` +
      `${colsXml}<sheetData>${rowsXml}</sheetData>${mergesXml}</worksheet>`;
    zip.file(`xl/worksheets/sheet${n}.xml`, wsXml);
  });

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `<fonts count="${fonts.length}">${fonts.map(f => f.xml).join('')}</fonts>` +
    `<fills count="${fills.length}">${fills.map(f => f.xml).join('')}</fills>` +
    `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="${xfs.length}">${xfs.map(x => x.xml).join('')}</cellXfs>` +
    `</styleSheet>`;

  const workbookXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<bookViews><workbookView activeTab="${activeTab}"/></bookViews>` +
    `<sheets>${wbSheets.join('')}</sheets>` +
    `<calcPr fullCalcOnLoad="1" forceFullCalc="1"/>` +
    `</workbook>`;

  const wbRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRels.join('')}</Relationships>`;

  const rootRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
    `</Relationships>`;

  const contentTypesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `${ctOverrides.join('')}</Types>`;

  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('xl/workbook.xml', workbookXml);
  zip.file('xl/_rels/workbook.xml.rels', wbRelsXml);
  zip.file('xl/styles.xml', stylesXml);

  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 4 }
  });
}
