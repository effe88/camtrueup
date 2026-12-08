/**
 * CAMTrueUp — Zero-Dependency Native OpenXML (.xlsx) Formula-Linked Workbook Writer
 * Runs 100% locally in Node.js ESM and Browser <script type="module">.
 * Generates genuine 4-tab formula-linked .xlsx files (ZIP STORE + CRC32 + SpreadsheetML)
 * plus clean printable HTML Tenant Reconciliation Statements & Dispute Letters.
 */

import { CATEGORY_LABELS, formatCents } from './engine.js';

// ---------------------------------------------------------------------------
// CRC32 & ZIP STORE Engine
// ---------------------------------------------------------------------------

const CRC_TABLE = new Uint32Array(256);
for (let n = 0; n < 256; n++) {
  let c = n;
  for (let k = 0; k < 8; k++) {
    c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  CRC_TABLE[n] = c >>> 0;
}

function crc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function utf8Bytes(str) {
  if (typeof TextEncoder !== 'undefined') {
    return new TextEncoder().encode(str);
  }
  return Uint8Array.from(Buffer.from(str, 'utf8'));
}

function escXml(val) {
  return String(val == null ? '' : val)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function escHtml(val) {
  return String(val == null ? '' : val)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function colLetter(idx) {
  let s = '';
  let n = idx + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function buildSheetXml(rows, colWidths) {
  let colsXml = '';
  if (colWidths && colWidths.length) {
    colsXml =
      '<cols>' +
      colWidths
        .map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`)
        .join('') +
      '</cols>';
  }

  const rowXmls = rows
    .map((row, rIdx) => {
      const rNum = rIdx + 1;
      const isHeader = rIdx === 0;
      const cells = row
        .map((cell, cIdx) => {
          const ref = `${colLetter(cIdx)}${rNum}`;
          if (cell === null || cell === undefined || cell === '') {
            return '';
          }
          if (typeof cell === 'object' && cell !== null) {
            const styleId = cell.s != null ? cell.s : isHeader ? 1 : 0;
            if ('f' in cell && cell.f) {
              const formulaText = String(cell.f).replace(/^=/, '');
              const cachedVal =
                typeof cell.v === 'number' && Number.isFinite(cell.v)
                  ? `<v>${cell.v}</v>`
                  : '';
              return `<c r="${ref}" s="${styleId}"><f>${escXml(formulaText)}</f>${cachedVal}</c>`;
            }
            if ('v' in cell) {
              if (typeof cell.v === 'number' && Number.isFinite(cell.v)) {
                return `<c r="${ref}" s="${styleId}"><v>${cell.v}</v></c>`;
              }
              return `<c r="${ref}" t="inlineStr" s="${styleId}"><is><t>${escXml(cell.v)}</t></is></c>`;
            }
          }
          if (typeof cell === 'number' && Number.isFinite(cell)) {
            const styleId = isHeader ? 1 : 2;
            return `<c r="${ref}" s="${styleId}"><v>${cell}</v></c>`;
          }
          const styleId = isHeader ? 1 : 0;
          return `<c r="${ref}" t="inlineStr" s="${styleId}"><is><t>${escXml(cell)}</t></is></c>`;
        })
        .filter(Boolean)
        .join('');
      return `<row r="${rNum}">${cells}</row>`;
    })
    .join('');

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    colsXml +
    `<sheetData>${rowXmls}</sheetData>` +
    `</worksheet>`
  );
}

function buildStylesXml() {
  // Style 0: default text
  // Style 1: header (bold white on #0F172A)
  // Style 2: currency ($#,##0.00)
  // Style 3: bold currency highlight (#0F766E on #ECFDF5 + top/bottom double border)
  // Style 4: bold label highlight (#0F766E on #ECFDF5 + top/bottom double border)
  // Style 5: percentage (0.00%)
  // Style 6: integer (#,##0)
  // Style 7: proration factor (0.0000)
  // Style 8: red-flag warning text (#991B1B on #FEF2F2)
  // Style 9: red-flag warning currency (#991B1B on #FEF2F2)
  // Style 10: bold section title (12pt #0F172A)
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `<numFmts count="4">` +
    `<numFmt numFmtId="164" formatCode="$#,##0.00;($#,##0.00);&quot;$0.00&quot;"/>` +
    `<numFmt numFmtId="165" formatCode="0.00%"/>` +
    `<numFmt numFmtId="166" formatCode="#,##0"/>` +
    `<numFmt numFmtId="167" formatCode="0.0000"/>` +
    `</numFmts>` +
    `<fonts count="5">` +
    `<font><sz val="11"/><name val="Calibri"/><color rgb="FF111317"/></font>` +
    `<font><b/><sz val="11"/><name val="Calibri"/><color rgb="FFFFFFFF"/></font>` +
    `<font><b/><sz val="11"/><name val="Calibri"/><color rgb="FF0F766E"/></font>` +
    `<font><b/><sz val="11"/><name val="Calibri"/><color rgb="FF991B1B"/></font>` +
    `<font><b/><sz val="12"/><name val="Calibri"/><color rgb="FF0F172A"/></font>` +
    `</fonts>` +
    `<fills count="5">` +
    `<fill><patternFill patternType="none"/></fill>` +
    `<fill><patternFill patternType="gray125"/></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FF0F172A"/><bgColor indexed="64"/></patternFill></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/><bgColor indexed="64"/></patternFill></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FFFEF2F2"/><bgColor indexed="64"/></patternFill></fill>` +
    `</fills>` +
    `<borders count="2">` +
    `<border><left/><right/><top/><bottom/><diagonal/></border>` +
    `<border><top style="thin"><color rgb="FFD1D5DB"/></top><bottom style="double"><color rgb="FF111317"/></bottom></border>` +
    `</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="11">` +
    `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
    `<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>` +
    `<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
    `<xf numFmtId="164" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>` +
    `<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>` +
    `<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
    `<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
    `<xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
    `<xf numFmtId="0" fontId="3" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1"/>` +
    `<xf numFmtId="164" fontId="3" fillId="4" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/>` +
    `<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>` +
    `</cellXfs>` +
    `</styleSheet>`
  );
}

function createZip(files) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const file of files) {
    const nameBytes = utf8Bytes(file.name);
    const dataBytes = typeof file.content === 'string' ? utf8Bytes(file.content) : file.content;
    const crc = crc32(dataBytes);
    const size = dataBytes.length;

    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true);
    lv.setUint16(8, 0, true);
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0x5921, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, size, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    localParts.push(localHeader, dataBytes);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0x5921, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, size, true);
    cv.setUint32(24, size, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    centralHeader.set(nameBytes, 46);

    centralParts.push(centralHeader);
    offset += localHeader.length + dataBytes.length;
  }

  const centralSize = centralParts.reduce((a, b) => a + b.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, files.length, true);
  ev.setUint16(10, files.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  const totalLen = offset + centralSize + eocd.length;
  const out = new Uint8Array(totalLen);
  let pos = 0;
  for (const p of localParts) {
    out.set(p, pos);
    pos += p.length;
  }
  for (const p of centralParts) {
    out.set(p, pos);
    pos += p.length;
  }
  out.set(eocd, pos);
  return out;
}

/**
 * Build a multi-sheet .xlsx Uint8Array from sheet descriptors.
 * @param {Array<{name: string, rows: Array<Array>, widths?: Array<number>}>} sheets
 * @returns {Uint8Array}
 */
export function buildWorkbook(sheets) {
  const cleanSheets = sheets.map((s, idx) => ({
    name: String(s.name || `Sheet${idx + 1}`).replace(/[\\/?*[\]:]/g, '').slice(0, 31),
    rows: s.rows || [],
    widths: s.widths || [],
  }));

  const files = [
    {
      name: '[Content_Types].xml',
      content:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
        `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
        cleanSheets
          .map(
            (_, i) =>
              `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
          )
          .join('') +
        `</Types>`,
    },
    {
      name: '_rels/.rels',
      content:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
        `</Relationships>`,
    },
    {
      name: 'xl/workbook.xml',
      content:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
        `<sheets>` +
        cleanSheets
          .map((s, i) => `<sheet name="${escXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
          .join('') +
        `</sheets>` +
        `<calcPr calcId="191029" fullCalcOnLoad="1"/>` +
        `</workbook>`,
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      content:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        cleanSheets
          .map(
            (_, i) =>
              `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
          )
          .join('') +
        `<Relationship Id="rId${cleanSheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
        `</Relationships>`,
    },
    {
      name: 'xl/styles.xml',
      content: buildStylesXml(),
    },
  ];

  cleanSheets.forEach((s, i) => {
    files.push({
      name: `xl/worksheets/sheet${i + 1}.xml`,
      content: buildSheetXml(s.rows, s.widths),
    });
  });

  return createZip(files);
}

// ---------------------------------------------------------------------------
// 4-Tab Formula-Linked CAMTrueUp Workbook Builder
// ---------------------------------------------------------------------------

function toDollars(cents) {
  return Math.round(Number(cents || 0)) / 100;
}

/**
 * Generate the 4-Tab Formula-Linked CAMTrueUp Audit Workbook (.xlsx Uint8Array):
 *   1. Executive Summary
 *   2. GL Audit & Exclusions
 *   3. Gross-Up & Cap Schedule
 *   4. Tenant True-Up Matrix
 * @param {ReturnType<import('./engine.js').runReconciliation>} result
 * @param {object} [meta]
 * @returns {Uint8Array}
 */
export function generateAuditWorkbook(result, meta = {}) {
  const lines = result.lines || [];
  const tenants = result.tenantRows || [];
  const glFirstRow = 2;
  const glLastRow = Math.max(2, 1 + lines.length);
  const glTotalRow = glLastRow + 1;

  // --- Tab 2: GL Audit & Exclusions ---
  const glRows = [
    [
      'Line ID',
      'Date',
      'Account',
      'Property / Class',
      'Category',
      'Red-Flag / QBO Status',
      'Gross Amount ($)',
      'Recoverable ($)',
      'Excluded / Unallocated ($)',
      'Audit Notes',
    ],
  ];

  if (lines.length === 0) {
    glRows.push(['GL-000', '', 'No GL Rows', '', 'CONTROLLABLE_CAM', 'EMPTY', 0, 0, 0, '']);
  } else {
    for (const l of lines) {
      const warnStyle = l.isRedFlag || l.isExcluded;
      glRows.push([
        { v: l.id, s: warnStyle ? 8 : 0 },
        { v: l.date || '', s: 0 },
        { v: l.accountCode ? `${l.accountCode} ${l.account}` : l.account, s: warnStyle ? 8 : 0 },
        { v: l.className || '', s: l.isUnallocatedQbo ? 8 : 0 },
        { v: l.effectiveCategory, s: warnStyle ? 8 : 0 },
        { v: l.auditStatus, s: warnStyle ? 8 : 0 },
        { v: toDollars(l.amountCents), s: 2 },
        { v: toDollars(l.recoverableCents), s: 2 },
        { v: toDollars(l.excludedCents), s: warnStyle ? 9 : 2 },
        { v: l.redFlagReason || l.description || '', s: 0 },
      ]);
    }
  }

  glRows.push([
    { v: 'TOTAL LEDGER RECONCILIATION', s: 4 },
    { v: '', s: 4 },
    { v: '', s: 4 },
    { v: '', s: 4 },
    { v: '', s: 4 },
    { v: '', s: 4 },
    { f: `SUM(G${glFirstRow}:G${glLastRow})`, v: toDollars(result.grossLedgerTotalCents), s: 3 },
    {
      f: `SUM(H${glFirstRow}:H${glLastRow})`,
      v: toDollars(
        result.eligibleFixedCents +
          result.eligibleVariableCents +
          result.eligibleControllableCents +
          result.adminFeeBilledCents
      ),
      s: 3,
    },
    {
      f: `SUM(I${glFirstRow}:I${glLastRow})`,
      v: toDollars(result.unallocatedQboCents + result.excludedCapExCents + result.excludedManualCents),
      s: 3,
    },
    { v: 'Gross = Recoverable + Excluded', s: 4 },
  ]);

  // --- Tab 3: Gross-Up & Cap Schedule ---
  const actualOccDec = Number(result.actualOccupancyPct || 0) / 100;
  const targetOccDec = Number(result.targetOccupancyPct || 0) / 100;
  const adminCapDec = Number(result.adminFeeCapPct || 0) / 100;

  const scheduleRows = [
    ['Schedule Component', 'Value / Amount', 'Basis & Formula Logic'],
    [
      'Total Building GLA (RSF)',
      { v: Number(result.buildingTotalGLA || 0), s: 6 },
      'Denominator per standard NNN lease (Total Leasable Area)',
    ],
    [
      'Fixed Recoverable Pool ($)',
      {
        f: `SUMIF('GL Audit & Exclusions'!E${glFirstRow}:E${glLastRow},"FIXED_RECOVERABLE",'GL Audit & Exclusions'!H${glFirstRow}:H${glLastRow})`,
        v: toDollars(result.eligibleFixedCents),
        s: 2,
      },
      'Property Taxes & Insurance — NEVER grossed up',
    ],
    [
      'Controllable CAM Pool ($)',
      {
        f: `SUMIF('GL Audit & Exclusions'!E${glFirstRow}:E${glLastRow},"CONTROLLABLE_CAM",'GL Audit & Exclusions'!H${glFirstRow}:H${glLastRow})`,
        v: toDollars(result.eligibleControllableCents),
        s: 2,
      },
      'Site maintenance, landscaping, snow, security, HVAC PM',
    ],
    [
      'Variable Recoverable Pool (Pre-Gross-Up)',
      {
        f: `SUMIF('GL Audit & Exclusions'!E${glFirstRow}:E${glLastRow},"VARIABLE_RECOVERABLE",'GL Audit & Exclusions'!H${glFirstRow}:H${glLastRow})`,
        v: toDollars(result.eligibleVariableCents),
        s: 2,
      },
      'Utilities, water/sewer, trash, janitorial',
    ],
    ['Actual Building Occupancy (%)', { v: actualOccDec, s: 5 }, 'Leased RSF / Total Building GLA'],
    ['Target Gross-Up Occupancy (%)', { v: targetOccDec, s: 5 }, 'Contractual gross-up floor (e.g. 95%)'],
    [
      'Vacancy Gross-Up Adjustment ($)',
      {
        f: 'IF(B6<B7,ROUND(B5*(B7/B6)-B5,2),0)',
        v: toDollars(result.grossUpDeltaCents),
        s: 2,
      },
      '=IF(B6<B7,ROUND(B5*(B7/B6)-B5,2),0) — Variable costs only',
    ],
    [
      'Grossed-Up Variable Pool ($)',
      { f: 'ROUND(B5+B8,2)', v: toDollars(result.grossedUpVariableCents), s: 2 },
      'Base Variable + Vacancy Gross-Up Delta',
    ],
    [
      'Admin / Management Fee Billed ($)',
      {
        f: `SUMIF('GL Audit & Exclusions'!E${glFirstRow}:E${glLastRow},"ADMIN_MGMT_FEE",'GL Audit & Exclusions'!H${glFirstRow}:H${glLastRow})`,
        v: toDollars(result.adminFeeBilledCents),
        s: 2,
      },
      'Billed management & overhead fees',
    ],
    ['Admin Fee Contractual Cap (%)', { v: adminCapDec, s: 5 }, 'Max % of eligible non-tax/insurance CAM'],
    [
      'Admin Fee Allowed ($)',
      {
        f: 'IF(B11>0,ROUND(MIN(B10,(B9+B4)*B11),2),B10)',
        v: toDollars(result.adminFeeAllowedCents),
        s: 2,
      },
      '=MIN(B10, (GrossedUpVariable + Controllable) * Cap%)',
    ],
    [
      'Admin Fee Excess Disallowed ($)',
      { f: 'ROUND(B10-B12,2)', v: toDollars(result.adminFeeExcessCents), s: 9 },
      'Billed Admin Fee exceeding contractual cap',
    ],
    [
      'Total Recoverable CAM Pool ($)',
      { f: 'ROUND(B3+B9+B4+B12,2)', v: toDollars(result.totalRecoverablePoolCents), s: 3 },
      'Fixed + Grossed-Up Variable + Controllable + Allowed Admin',
    ],
  ];

  // --- Tab 4: Tenant True-Up Matrix ---
  const tFirstRow = 2;
  const tLastRow = Math.max(2, 1 + tenants.length);
  const leasedTotalRow = tLastRow + 1;
  const vacantRow = tLastRow + 2;
  const glaRow = tLastRow + 3;

  const tenantMatrixRows = [
    [
      'Tenant Name',
      'RSF',
      'Suite',
      'Pro-Rata Share (%)',
      'Proration Factor',
      'Raw Pool Share ($)',
      'Cap Savings ($)',
      'Base Year / Stop Credit ($)',
      'Final Obligation ($)',
      'Estimated Paid ($)',
      'Net True-Up / (Credit) ($)',
      'Cap & Lease Structure',
    ],
  ];

  if (tenants.length === 0) {
    tenantMatrixRows.push([
      'No Tenants Configured',
      { v: 0, s: 6 },
      '',
      { f: `B2/$B$${glaRow}`, v: 0, s: 5 },
      { v: 1, s: 7 },
      { f: `ROUND('Gross-Up & Cap Schedule'!$B$14*D2*E2,2)`, v: 0, s: 2 },
      { v: 0, s: 2 },
      { v: 0, s: 2 },
      { f: 'ROUND(MAX(0,F2-G2-H2),2)', v: 0, s: 2 },
      { v: 0, s: 2 },
      { f: 'ROUND(I2-J2,2)', v: 0, s: 2 },
      'NNN',
    ]);
  } else {
    tenants.forEach((t, idx) => {
      const r = tFirstRow + idx;
      const capDesc =
        t.capType && t.capType !== 'none'
          ? `${t.leaseStructure.toUpperCase()} | ${t.capType.toUpperCase()} ${t.capRatePct}% (${t.activeDays}/${t.daysInYear}d)`
          : `${t.leaseStructure.toUpperCase()} | Uncapped (${t.activeDays}/${t.daysInYear}d)`;
      tenantMatrixRows.push([
        { v: t.tenantName, s: 0 },
        { v: t.rsf, s: 6 },
        { v: t.suite || '', s: 0 },
        { f: `B${r}/$B$${glaRow}`, v: t.proRataFactor, s: 5 },
        { v: Number(t.prorationFactor.toFixed(6)), s: 7 },
        { f: `ROUND('Gross-Up & Cap Schedule'!$B$14*D${r}*E${r},2)`, v: toDollars(t.rawShareCents), s: 2 },
        { v: toDollars(t.capSavingsCents), s: 2 },
        { v: toDollars(t.baseYearStopCreditCents), s: 2 },
        { f: `ROUND(MAX(0,F${r}-G${r}-H${r}),2)`, v: toDollars(t.finalTenantObligationCents), s: 2 },
        { v: toDollars(t.estimatedPaidCents), s: 2 },
        { f: `ROUND(I${r}-J${r},2)`, v: toDollars(t.netTrueUpCents), s: 2 },
        { v: capDesc, s: 0 },
      ]);
    });
  }

  tenantMatrixRows.push([
    { v: 'TOTAL LEASED / TENANT SUMMARY', s: 4 },
    { f: `SUM(B${tFirstRow}:B${tLastRow})`, v: result.totalLeasedRSF, s: 6 },
    { v: '', s: 4 },
    { f: `SUM(D${tFirstRow}:D${tLastRow})`, v: result.buildingTotalGLA > 0 ? result.totalLeasedRSF / result.buildingTotalGLA : 0, s: 5 },
    { v: '', s: 4 },
    { f: `SUM(F${tFirstRow}:F${tLastRow})`, v: toDollars(tenants.reduce((a, t) => a + t.rawShareCents, 0)), s: 3 },
    { f: `SUM(G${tFirstRow}:G${tLastRow})`, v: toDollars(result.totalCapSavingsCents), s: 3 },
    { f: `SUM(H${tFirstRow}:H${tLastRow})`, v: toDollars(tenants.reduce((a, t) => a + t.baseYearStopCreditCents, 0)), s: 3 },
    { f: `SUM(I${tFirstRow}:I${tLastRow})`, v: toDollars(result.totalTenantObligationCents), s: 3 },
    { f: `SUM(J${tFirstRow}:J${tLastRow})`, v: toDollars(result.totalEstimatedPaidCents), s: 3 },
    { f: `SUM(K${tFirstRow}:K${tLastRow})`, v: toDollars(result.totalNetTrueUpCents), s: 3 },
    { v: 'Balance Due (+) / Credit (-)', s: 4 },
  ]);

  tenantMatrixRows.push([
    'Vacant / Unleased Landlord Absorption',
    { v: result.vacantRSF, s: 6 },
    '',
    { f: `B${vacantRow}/$B$${glaRow}`, v: result.buildingTotalGLA > 0 ? result.vacantRSF / result.buildingTotalGLA : 0, s: 5 },
    '',
    '',
    '',
    '',
    '',
    '',
    '',
    'Landlord absorbs unleased share',
  ]);

  tenantMatrixRows.push([
    { v: 'Building Total GLA (Denominator)', s: 4 },
    { f: `'Gross-Up & Cap Schedule'!B2`, v: result.buildingTotalGLA, s: 6 },
    '',
    { f: `B${glaRow}/$B$${glaRow}`, v: 1, s: 5 },
    '',
    '',
    '',
    '',
    '',
    '',
    '',
    'Standard NNN GLA denominator',
  ]);

  // Tenant Audit Overcharge Table (when disputable overcharges exist)
  let auditTotalRow = null;
  const primaryAuditTenant = tenants.find((t) => t.disputableOverchargeCents > 0 || t.landlordBilledTotalCents != null);
  if (primaryAuditTenant) {
    const startAuditRow = glaRow + 2;
    tenantMatrixRows.push([]);
    tenantMatrixRows.push([
      { v: `TENANT AUDIT VARIANCE — ${primaryAuditTenant.tenantName}`, s: 10 },
      '',
      '',
      '',
      '',
      '',
      '',
      '',
      '',
      '',
      '',
      '',
    ]);
    const billedRow = startAuditRow + 1;
    const auditedRow = startAuditRow + 2;
    const overchargeHeaderRow = startAuditRow + 3;
    const overchargeSumStart = overchargeHeaderRow + 2;

    tenantMatrixRows.push([
      'Landlord Billed Total ($)',
      { v: toDollars(primaryAuditTenant.landlordBilledTotalCents ?? primaryAuditTenant.finalTenantObligationCents), s: 9 },
      '',
      'Landlord Claimed Denominator RSF',
      { v: primaryAuditTenant.claimedDenominatorRSF, s: 6 },
    ]);
    tenantMatrixRows.push([
      'Audited Contractual Obligation ($)',
      { f: `I${tFirstRow}`, v: toDollars(primaryAuditTenant.finalTenantObligationCents), s: 3 },
      '',
      'True Building Total GLA',
      { f: `B${glaRow}`, v: result.buildingTotalGLA, s: 6 },
    ]);
    tenantMatrixRows.push([
      { v: 'Total Disputable Overcharge Found ($)', s: 4 },
      { f: `ROUND(B${billedRow}-B${auditedRow},2)`, v: toDollars(primaryAuditTenant.disputableOverchargeCents), s: 3 },
    ]);
    tenantMatrixRows.push(['Audit Finding Code', 'Finding Description', '', 'Overcharge Amount ($)', 'Legal / Lease Basis']);

    const reasons = primaryAuditTenant.overchargeReasons || [];
    reasons.forEach((reason) => {
      tenantMatrixRows.push([
        { v: reason.code, s: 8 },
        { v: reason.title, s: 0 },
        '',
        { v: toDollars(reason.amountCents), s: 9 },
        { v: reason.detail, s: 0 },
      ]);
    });
    const overchargeSumEnd = overchargeSumStart + Math.max(0, reasons.length - 1);
    auditTotalRow = overchargeSumEnd + 1;
    if (reasons.length > 0) {
      tenantMatrixRows.push([
        { v: 'TOTAL ITEMIZED OVERCHARGE', s: 4 },
        { v: '', s: 4 },
        { v: '', s: 4 },
        { f: `SUM(D${overchargeSumStart}:D${overchargeSumEnd})`, v: toDollars(primaryAuditTenant.disputableOverchargeCents), s: 3 },
        { v: 'Reconciles 100% to Landlord Billed minus Audited Obligation', s: 4 },
      ]);
    } else {
      auditTotalRow = overchargeHeaderRow;
    }
  }

  // --- Tab 1: Executive Summary (Formula-Linked to Tabs 2, 3, 4) ---
  const summaryRows = [
    ['CAMTrueUp — Executive CAM Audit & Reconciliation Summary', 'Amount / Value', 'Source Tab / Formula Reference'],
    ['Property / Portfolio', result.propertyName || meta.propertyName || 'Commercial Property', `Reconciliation Year: ${result.reconciliationYear}`],
    ['Audit Mode & Input Format', `${String(result.mode || 'landlord').toUpperCase()} (${result.format})`, 'Zero-dependency integer-cent engine'],
    ['Building Total GLA (RSF)', { f: `'Gross-Up & Cap Schedule'!B2`, v: result.buildingTotalGLA, s: 6 }, 'Gross-Up & Cap Schedule!B2'],
    ['Actual Building Occupancy (%)', { f: `'Gross-Up & Cap Schedule'!B6`, v: actualOccDec, s: 5 }, 'Gross-Up & Cap Schedule!B6'],
    ['Target Gross-Up Occupancy (%)', { f: `'Gross-Up & Cap Schedule'!B7`, v: targetOccDec, s: 5 }, 'Gross-Up & Cap Schedule!B7'],
    ['Gross Ledger Expenses ($)', { f: `'GL Audit & Exclusions'!G${glTotalRow}`, v: toDollars(result.grossLedgerTotalCents), s: 2 }, `GL Audit & Exclusions!G${glTotalRow}`],
    ['Excluded CapEx & Unallocated QBO ($)', { f: `'GL Audit & Exclusions'!I${glTotalRow}`, v: toDollars(result.unallocatedQboCents + result.excludedCapExCents + result.excludedManualCents), s: 9 }, `GL Audit & Exclusions!I${glTotalRow}`],
    ['Eligible Fixed Pool (Taxes & Ins.) ($)', { f: `'Gross-Up & Cap Schedule'!B3`, v: toDollars(result.eligibleFixedCents), s: 2 }, 'Gross-Up & Cap Schedule!B3'],
    ['Variable Pool Pre-Gross-Up ($)', { f: `'Gross-Up & Cap Schedule'!B5`, v: toDollars(result.eligibleVariableCents), s: 2 }, 'Gross-Up & Cap Schedule!B5'],
    ['Vacancy Gross-Up Adjustment ($)', { f: `'Gross-Up & Cap Schedule'!B8`, v: toDollars(result.grossUpDeltaCents), s: 2 }, 'Gross-Up & Cap Schedule!B8'],
    ['Eligible Controllable CAM ($)', { f: `'Gross-Up & Cap Schedule'!B4`, v: toDollars(result.eligibleControllableCents), s: 2 }, 'Gross-Up & Cap Schedule!B4'],
    ['Admin / Management Fee Allowed ($)', { f: `'Gross-Up & Cap Schedule'!B12`, v: toDollars(result.adminFeeAllowedCents), s: 2 }, 'Gross-Up & Cap Schedule!B12'],
    ['Admin Fee Disallowed Over Cap ($)', { f: `'Gross-Up & Cap Schedule'!B13`, v: toDollars(result.adminFeeExcessCents), s: 9 }, 'Gross-Up & Cap Schedule!B13'],
    [
      { v: 'TOTAL RECOVERABLE CAM POOL ($)', s: 4 },
      { f: 'ROUND(B9+B10+B11+B12+B13,2)', v: toDollars(result.totalRecoverablePoolCents), s: 3 },
      'Sum of eligible fixed, grossed-up variable, controllable & allowed admin',
    ],
    [
      'Total Audited Tenant Obligations ($)',
      { f: `'Tenant True-Up Matrix'!I${leasedTotalRow}`, v: toDollars(result.totalTenantObligationCents), s: 2 },
      `Tenant True-Up Matrix!I${leasedTotalRow}`,
    ],
    [
      'Total Estimated CAM Paid ($)',
      { f: `'Tenant True-Up Matrix'!J${leasedTotalRow}`, v: toDollars(result.totalEstimatedPaidCents), s: 2 },
      `Tenant True-Up Matrix!J${leasedTotalRow}`,
    ],
    [
      { v: 'TOTAL NET TRUE-UP BALANCE / (CREDIT) ($)', s: 4 },
      { f: `'Tenant True-Up Matrix'!K${leasedTotalRow}`, v: toDollars(result.totalNetTrueUpCents), s: 3 },
      `Tenant True-Up Matrix!K${leasedTotalRow}`,
    ],
  ];

  if (primaryAuditTenant && auditTotalRow) {
    summaryRows.push([
      { v: 'DISPUTABLE TENANT OVERCHARGE IDENTIFIED ($)', s: 4 },
      { f: `'Tenant True-Up Matrix'!D${auditTotalRow}`, v: toDollars(primaryAuditTenant.disputableOverchargeCents), s: 3 },
      `Tenant True-Up Matrix!D${auditTotalRow}`,
    ]);
  }

  summaryRows.push([
    'Disclaimer',
    'Accounting & spreadsheet audit worksheet — not legal advice.',
    'Generated locally by CAMTrueUp (ClearDesk Tools)',
  ]);

  return buildWorkbook([
    { name: 'Executive Summary', rows: summaryRows, widths: [42, 22, 54] },
    { name: 'GL Audit & Exclusions', rows: glRows, widths: [12, 13, 34, 24, 26, 20, 17, 17, 22, 48] },
    { name: 'Gross-Up & Cap Schedule', rows: scheduleRows, widths: [38, 20, 52] },
    { name: 'Tenant True-Up Matrix', rows: tenantMatrixRows, widths: [32, 14, 14, 18, 16, 20, 16, 22, 22, 18, 22, 42] },
  ]);
}

// ---------------------------------------------------------------------------
// Printable HTML Tenant Statement & Dispute Letter Generators
// ---------------------------------------------------------------------------

/**
 * Generate a clean, printable HTML Annual CAM Reconciliation Statement for a single tenant.
 */
export function generateTenantStatementHtml(result, tenantRow, meta = {}) {
  const row = tenantRow || (result.tenantRows && result.tenantRows[0]);
  if (!row) return '<html><body><p>No tenant data available.</p></body></html>';

  const balanceLabel = row.netTrueUpCents >= 0 ? 'Net Balance Due from Tenant' : 'Net Credit / Refund Due to Tenant';
  const lineRows = (result.lines || [])
    .filter((l) => !l.isExcluded)
    .map(
      (l) => `<tr>
        <td>${escHtml(l.accountCode || '—')}</td>
        <td>${escHtml(l.account)}</td>
        <td>${escHtml(CATEGORY_LABELS[l.effectiveCategory] || l.effectiveCategory)}</td>
        <td class="num">${escHtml(formatCents(l.recoverableCents))}</td>
      </tr>`
    )
    .join('');

  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<title>CAM Reconciliation Statement — ${escHtml(row.tenantName)}</title>
<style>
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; color: #0f172a; margin: 36px; line-height: 1.45; }
  .hdr { display: flex; justify-content: space-between; border-bottom: 2px solid #0f172a; padding-bottom: 14px; margin-bottom: 22px; }
  h1 { font-size: 20px; margin: 0 0 4px 0; }
  .muted { color: #475569; font-size: 13px; }
  .grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 22px; }
  .card { border: 1px solid #cbd5e1; border-radius: 6px; padding: 10px 12px; background: #f8fafc; }
  .card .lbl { font-size: 11px; text-transform: uppercase; color: #475569; }
  .card .val { font-size: 16px; font-weight: 700; margin-top: 4px; }
  table { width: 100%; border-collapse: collapse; margin-bottom: 20px; font-size: 13px; }
  th, td { border-bottom: 1px solid #e2e8f0; padding: 8px 10px; text-align: left; }
  th { background: #0f172a; color: #fff; font-weight: 600; }
  td.num, th.num { text-align: right; font-variant-numeric: tabular-nums; }
  .tot { background: #ecfdf5; font-weight: 700; color: #0f766e; }
  .foot { margin-top: 28px; font-size: 11px; color: #64748b; border-top: 1px solid #cbd5e1; padding-top: 10px; }
</style>
</head>
<body>
  <div class="hdr">
    <div>
      <h1>${escHtml(result.propertyName || meta.propertyName || 'Commercial Property')} — ${escHtml(result.reconciliationYear)} CAM Reconciliation Statement</h1>
      <div class="muted">Tenant: <strong>${escHtml(row.tenantName)}</strong> (${escHtml(row.suite)}) &bull; Lease Period: ${escHtml(row.leaseStart)} to ${escHtml(row.leaseEnd)}</div>
    </div>
    <div class="muted" style="text-align:right">Prepared via CAMTrueUp<br/>Integer-Cent Verified</div>
  </div>

  <div class="grid">
    <div class="card"><div class="lbl">Suite RSF / Total GLA</div><div class="val">${row.rsf.toLocaleString()} / ${result.buildingTotalGLA.toLocaleString()}</div></div>
    <div class="card"><div class="lbl">Pro-Rata Share</div><div class="val">${row.proRataPct.toFixed(2)}%</div></div>
    <div class="card"><div class="lbl">Proration (${row.activeDays}/${row.daysInYear}d)</div><div class="val">${(row.prorationFactor * 100).toFixed(2)}%</div></div>
    <div class="card"><div class="lbl">${escHtml(balanceLabel)}</div><div class="val">${escHtml(formatCents(row.netTrueUpCents, { accountingParens: true }))}</div></div>
  </div>

  <table>
    <thead><tr><th>Tenant Share Summary</th><th class="num">Building Pool</th><th class="num">Tenant Share</th></tr></thead>
    <tbody>
      <tr><td>Fixed Recoverable (Taxes &amp; Insurance)</td><td class="num">${escHtml(formatCents(result.eligibleFixedCents))}</td><td class="num">${escHtml(formatCents(row.fixedShareCents))}</td></tr>
      <tr><td>Variable Recoverable (Grossed Up ${result.actualOccupancyPct}% &rarr; ${result.targetOccupancyPct}%)</td><td class="num">${escHtml(formatCents(result.grossedUpVariableCents))}</td><td class="num">${escHtml(formatCents(row.variableShareCents))}</td></tr>
      <tr><td>Controllable CAM (Cap: ${escHtml(row.capType.toUpperCase())} ${row.capRatePct}%)</td><td class="num">${escHtml(formatCents(result.eligibleControllableCents))}</td><td class="num">${escHtml(formatCents(row.cappedControllableShareCents))}</td></tr>
      <tr><td>Admin / Management Fee (Cap ${result.adminFeeCapPct}%)</td><td class="num">${escHtml(formatCents(result.adminFeeAllowedCents))}</td><td class="num">${escHtml(formatCents(row.adminShareCents))}</td></tr>
      ${row.baseYearStopCreditCents > 0 ? `<tr><td>Less: Base Year / Expense Stop Credit</td><td class="num">—</td><td class="num">(${escHtml(formatCents(row.baseYearStopCreditCents))})</td></tr>` : ''}
      <tr class="tot"><td>Final Annual Tenant CAM Obligation</td><td class="num">${escHtml(formatCents(result.totalRecoverablePoolCents))}</td><td class="num">${escHtml(formatCents(row.finalTenantObligationCents))}</td></tr>
      <tr><td>Less: Estimated Monthly CAM Deposits Paid</td><td class="num">—</td><td class="num">(${escHtml(formatCents(row.estimatedPaidCents))})</td></tr>
      <tr class="tot"><td>${escHtml(balanceLabel)}</td><td class="num">—</td><td class="num">${escHtml(formatCents(row.netTrueUpCents, { accountingParens: true }))}</td></tr>
    </tbody>
  </table>

  <table>
    <thead><tr><th>Code</th><th>Eligible Operating Expense</th><th>Pool Category</th><th class="num">Eligible Pool</th></tr></thead>
    <tbody>${lineRows}</tbody>
  </table>

  <div class="foot">
    Excluded Non-Recoverables / CapEx: ${escHtml(formatCents(result.excludedCapExCents))} &bull; Unallocated QBO Held Out: ${escHtml(formatCents(result.unallocatedQboCents))}.<br/>
    <strong>Notice:</strong> Accounting &amp; spreadsheet audit worksheet — not legal advice.
  </div>
</body>
</html>`;
}

/**
 * Generate a clean, formal Tenant Audit Dispute / Inquiry Letter HTML highlighting itemized overcharges.
 */
export function generateTenantDisputeLetterHtml(result, tenantRow, meta = {}) {
  const row = tenantRow || (result.tenantRows && result.tenantRows[0]);
  if (!row) return '<html><body><p>No tenant audit data available.</p></body></html>';

  const findingsHtml = (row.overchargeReasons || [])
    .map(
      (f, i) => `<tr>
        <td>${i + 1}. ${escHtml(f.title)}</td>
        <td>${escHtml(f.detail)}</td>
        <td class="num">${escHtml(formatCents(f.amountCents))}</td>
      </tr>`
    )
    .join('');

  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<title>CAM Audit Objection Notice — ${escHtml(row.tenantName)}</title>
<style>
  body { font-family: Georgia, "Times New Roman", serif; color: #111827; margin: 44px; line-height: 1.55; max-width: 820px; }
  h1 { font-size: 19px; font-family: -apple-system, sans-serif; border-bottom: 2px solid #111827; padding-bottom: 10px; }
  .meta { font-family: -apple-system, sans-serif; font-size: 13px; color: #374151; margin-bottom: 20px; }
  table { width: 100%; border-collapse: collapse; margin: 18px 0; font-family: -apple-system, sans-serif; font-size: 13px; }
  th, td { border: 1px solid #cbd5e1; padding: 8px 10px; text-align: left; }
  th { background: #1e293b; color: #fff; }
  td.num, th.num { text-align: right; font-variant-numeric: tabular-nums; }
  .tot { background: #fef2f2; color: #991b1b; font-weight: 700; }
  .foot { margin-top: 32px; font-family: -apple-system, sans-serif; font-size: 11px; color: #64748b; border-top: 1px solid #cbd5e1; padding-top: 10px; }
</style>
</head>
<body>
  <h1>Notice of CAM Reconciliation Audit &amp; Request for Adjustment</h1>
  <div class="meta">
    <strong>Property:</strong> ${escHtml(result.propertyName || meta.propertyName || 'Commercial Property')}<br/>
    <strong>Tenant / Suite:</strong> ${escHtml(row.tenantName)} — ${escHtml(row.suite)} (${row.rsf.toLocaleString()} RSF)<br/>
    <strong>Audit Year:</strong> ${escHtml(result.reconciliationYear)}<br/>
    <strong>Landlord Billed Total:</strong> ${escHtml(formatCents(row.landlordBilledTotalCents ?? row.finalTenantObligationCents))} &nbsp;|&nbsp;
    <strong>Audited Obligation:</strong> ${escHtml(formatCents(row.finalTenantObligationCents))} &nbsp;|&nbsp;
    <strong>Disputable Overcharge:</strong> ${escHtml(formatCents(row.disputableOverchargeCents))}
  </div>

  <p>Dear Property Management Team,</p>
  <p>We have completed an independent line-by-line review of the ${escHtml(result.reconciliationYear)} Common Area Maintenance (CAM) reconciliation statement for <strong>${escHtml(row.tenantName)}</strong> (${escHtml(row.suite)}). Based on our lease terms and standard commercial NNN expense definitions, we respectfully request an itemized reconciliation adjustment of <strong>${escHtml(formatCents(row.disputableOverchargeCents))}</strong> for the specific variances summarized below:</p>

  <table>
    <thead><tr><th>Audit Variance</th><th>Contractual / Accounting Basis</th><th class="num">Overcharge</th></tr></thead>
    <tbody>
      ${findingsHtml}
      <tr class="tot"><td colspan="2">Total Disputable Overcharge Identified</td><td class="num">${escHtml(formatCents(row.disputableOverchargeCents))}</td></tr>
    </tbody>
  </table>

  <p>After applying these corrections and crediting our ${escHtml(formatCents(row.estimatedPaidCents))} in estimated CAM deposits paid during ${escHtml(result.reconciliationYear)}, the audited reconciliation balance is <strong>${escHtml(formatCents(row.netTrueUpCents, { accountingParens: true }))}</strong>. Please provide supporting invoices or a revised reconciliation statement within 15 business days.</p>

  <p>Sincerely,<br/><strong>${escHtml(row.tenantName)}</strong></p>

  <div class="foot">Accounting &amp; spreadsheet audit worksheet — not legal advice. Verify specific clause citations against the executed lease prior to transmission.</div>
</body>
</html>`;
}
