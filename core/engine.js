/**
 * CAMTrueUp — Zero-Dependency Commercial NNN CAM Reconciliation & Tenant Audit Engine
 * Runs identically in Node.js ESM and Browser <script type="module">.
 * All monetary arithmetic uses strict integer cents (zero IEEE-754 float drift).
 */

export const CATEGORIES = Object.freeze({
  FIXED_RECOVERABLE: 'FIXED_RECOVERABLE',
  VARIABLE_RECOVERABLE: 'VARIABLE_RECOVERABLE',
  CONTROLLABLE_CAM: 'CONTROLLABLE_CAM',
  ADMIN_MGMT_FEE: 'ADMIN_MGMT_FEE',
  SUSPECTED_CAPEX_EXCLUDED: 'SUSPECTED_CAPEX_EXCLUDED',
});

export const CATEGORY_LABELS = Object.freeze({
  FIXED_RECOVERABLE: 'Fixed Recoverable (Taxes & Insurance)',
  VARIABLE_RECOVERABLE: 'Variable Recoverable (Utilities & Janitorial)',
  CONTROLLABLE_CAM: 'Controllable CAM (Site & Preventive Maint.)',
  ADMIN_MGMT_FEE: 'Admin / Property Management Fee',
  SUSPECTED_CAPEX_EXCLUDED: 'Suspected CapEx / Non-Recoverable (Excluded)',
});

// ---------------------------------------------------------------------------
// Integer Cent & Formatting Primitives
// ---------------------------------------------------------------------------

/**
 * Convert a numeric dollar value or formatted currency string to integer cents.
 * Supports: "$1,234.50", "(450.00)", "($1,234.50)", "-$450.00", "1234.5", "-", "".
 * @param {string|number|null|undefined} raw
 * @returns {number} Integer cents
 */
export function parseCurrencyToCents(raw) {
  if (raw === null || raw === undefined) return 0;
  if (typeof raw === 'number') {
    if (!Number.isFinite(raw)) return 0;
    const rounded = Math.round(raw * 100);
    return rounded === 0 ? 0 : rounded;
  }

  let s = String(raw).trim();
  if (!s || s === '-' || s === '--' || s === '—' || s.toLowerCase() === 'n/a') {
    return 0;
  }

  let isNegative = false;
  if (/^\(.*\)$/.test(s)) {
    isNegative = true;
    s = s.slice(1, -1).trim();
  }
  if (s.startsWith('-')) {
    isNegative = true;
    s = s.slice(1).trim();
  } else if (s.endsWith('-')) {
    isNegative = true;
    s = s.slice(0, -1).trim();
  }

  // Remove currency symbols, spaces, commas
  s = s.replace(/[$,\s]/g, '');
  if (!s) return 0;

  if (s.startsWith('-')) {
    isNegative = !isNegative;
    s = s.slice(1);
  }

  if (!/^\d+(\.\d+)?$/.test(s)) {
    // Attempt fallback extraction if trailing text exists (e.g. "123.45 CR")
    const crMatch = /^(\d+(?:\.\d+)?)\s*(CR|DR)$/i.exec(s);
    if (crMatch) {
      s = crMatch[1];
      if (crMatch[2].toUpperCase() === 'CR') isNegative = !isNegative;
    } else {
      return 0;
    }
  }

  const [wholePart, fracPart = ''] = s.split('.');
  const paddedFrac = (fracPart + '000').slice(0, 3);
  let cents = parseInt(wholePart, 10) * 100 + parseInt(paddedFrac.slice(0, 2), 10);
  if (parseInt(paddedFrac[2], 10) >= 5) {
    cents += 1;
  }
  const signed = isNegative ? -cents : cents;
  return signed === 0 ? 0 : signed;
}

/**
 * Format integer cents to USD currency string (e.g. "$1,234.50" or "($450.00)").
 * @param {number} cents
 * @param {{ accountingParens?: boolean }} [opts]
 * @returns {string}
 */
export function formatCents(cents, opts = {}) {
  const n = Math.round(Number(cents || 0));
  const abs = Math.abs(n);
  const dollars = (abs / 100).toLocaleString('en-US', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
  if (n < 0) {
    return opts.accountingParens ? `($${dollars})` : `-$${dollars}`;
  }
  return `$${dollars}`;
}

/**
 * Safe integer cent rounding avoiding -0.
 * @param {number} val
 * @returns {number}
 */
export function roundCents(val) {
  const r = Math.round(val);
  return r === 0 ? 0 : r;
}

// ---------------------------------------------------------------------------
// RFC-4180 CSV & TSV Parser with Multi-Row Preamble Detection
// ---------------------------------------------------------------------------

function detectDelimiter(text) {
  const sampleLines = text
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean)
    .slice(0, 15);
  let tabScore = 0;
  let commaScore = 0;
  for (const line of sampleLines) {
    let inQuotes = false;
    let tabs = 0;
    let commas = 0;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') inQuotes = !inQuotes;
      else if (!inQuotes) {
        if (ch === '\t') tabs++;
        else if (ch === ',') commas++;
      }
    }
    if (tabs > 0) tabScore += tabs;
    if (commas > 0) commaScore += commas;
  }
  return tabScore > commaScore ? '\t' : ',';
}

function isRowEmpty(row) {
  return !row || row.every((cell) => String(cell || '').trim() === '');
}

function detectHeaderRowIndex(rows) {
  const headerKeywords = [
    'account',
    'distribution account',
    'category',
    'not specified',
    'total',
    'amount',
    'debit',
    'credit',
    'vendor',
    'payee',
    'description',
    'memo',
    'date',
    'class',
    'property',
  ];

  let bestIdx = 0;
  let bestScore = -1;
  const limit = Math.min(rows.length, 20);

  for (let i = 0; i < limit; i++) {
    const row = rows[i];
    const nonEmpty = row.filter((c) => String(c || '').trim() !== '');
    if (nonEmpty.length < 2) continue;

    let score = 0;
    const lowered = row.map((c) => String(c || '').trim().toLowerCase());
    for (const cell of lowered) {
      if (!cell) continue;
      if (headerKeywords.some((kw) => cell === kw || cell.includes(kw))) {
        score += 3;
      }
      // Penalize rows that look like currency figures
      if (/^\(?\$?[\d,]+\.\d{2}\)?$/.test(cell)) {
        score -= 4;
      }
    }
    // Bonus for having multiple columns populated
    score += nonEmpty.length;
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }
  return bestIdx;
}

/**
 * Parse RFC-4180 CSV or Tab-Separated clipboard paste.
 * Handles UTF-8 BOM, CRLF, quoted commas, escaped quotes (""), and preamble detection.
 * @param {string} text
 * @returns {{ rows: string[][], headers: string[], dataRows: string[][], headerRowIndex: number, preamble: string[][], delimiter: string }}
 */
export function parseCSV(text) {
  if (typeof text !== 'string') {
    return { rows: [], headers: [], dataRows: [], headerRowIndex: 0, preamble: [], delimiter: ',' };
  }

  // Strip UTF-8 BOM and normalize CRLF / CR
  let cleaned = text.replace(/^\uFEFF/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  if (!cleaned.trim()) {
    return { rows: [], headers: [], dataRows: [], headerRowIndex: 0, preamble: [], delimiter: ',' };
  }

  const delimiter = detectDelimiter(cleaned);
  const rows = [];
  let currentRow = [];
  let currentField = '';
  let inQuotes = false;

  for (let i = 0; i < cleaned.length; i++) {
    const ch = cleaned[i];
    const next = cleaned[i + 1];

    if (inQuotes) {
      if (ch === '"') {
        if (next === '"') {
          currentField += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        currentField += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      currentRow.push(currentField.trim());
      currentField = '';
    } else if (ch === '\n') {
      currentRow.push(currentField.trim());
      if (!isRowEmpty(currentRow)) {
        rows.push(currentRow);
      }
      currentRow = [];
      currentField = '';
    } else {
      currentField += ch;
    }
  }

  if (currentField.length > 0 || currentRow.length > 0) {
    currentRow.push(currentField.trim());
    if (!isRowEmpty(currentRow)) {
      rows.push(currentRow);
    }
  }

  const headerRowIndex = detectHeaderRowIndex(rows);
  const preamble = rows.slice(0, headerRowIndex);
  const headers = rows[headerRowIndex] || [];
  const dataRows = rows.slice(headerRowIndex + 1);

  return { rows, headers, dataRows, headerRowIndex, preamble, delimiter };
}

// ---------------------------------------------------------------------------
// Auto-Format Detector & GL Normalizer
// ---------------------------------------------------------------------------

function normalizeHeader(h) {
  return String(h || '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

function isQboPnlByClassHeader(headers) {
  const norm = headers.map(normalizeHeader);
  const hasNotSpecified = norm.some((h) => h === 'not specified' || h === 'unclassified');
  const hasTotal = norm.some((h) => h === 'total' || h.startsWith('total '));
  const hasAmountCol = norm.some((h) => h === 'amount' || h === 'debit' || h === 'credit');
  if (hasNotSpecified && hasTotal && !hasAmountCol) return true;

  // Also detect multi-class QBO P&L if first col is Account/Distribution account/empty and last col is Total with >= 3 cols and no Date/Amount
  const firstCol = norm[0] || '';
  const hasDateCol = norm.some((h) => h === 'date' || h.includes('txn date'));
  if (!hasDateCol && !hasAmountCol && hasTotal && headers.length >= 3 && (firstCol === '' || firstCol.includes('account'))) {
    return true;
  }
  return false;
}

function parseQboPnlByClass(parsed, filename = '') {
  const { headers, dataRows, preamble } = parsed;
  const normHeaders = headers.map(normalizeHeader);

  // Identify class columns (exclude col 0 account label and Total col)
  const totalColIdx = normHeaders.findIndex((h) => h === 'total');
  const classCols = [];
  for (let c = 1; c < headers.length; c++) {
    if (c === totalColIdx) continue;
    const colLabel = String(headers[c] || '').trim();
    if (!colLabel) continue;
    const low = colLabel.toLowerCase();
    const isUnallocated = low === 'not specified' || low === 'unclassified' || low === 'unassigned';
    classCols.push({ index: c, name: colLabel, isUnallocated });
  }

  const lines = [];
  const warnings = [];
  let currentSection = 'expense'; // default if no explicit Income/Expense header precedes rows
  let lineCounter = 1;

  for (const row of dataRows) {
    const rawAccount = String(row[0] || '').trim();
    if (!rawAccount) continue;
    const low = rawAccount.toLowerCase();

    // Track QBO sections
    if (low === 'income' || low === 'ordinary income' || low === 'revenue') {
      currentSection = 'income';
      continue;
    }
    if (low === 'cost of goods sold' || low === 'cogs') {
      currentSection = 'cogs';
      continue;
    }
    if (low === 'expense' || low === 'expenses' || low === 'operating expenses' || low === 'other expense' || low === 'other expenses') {
      currentSection = 'expense';
      continue;
    }

    // Skip QBO section titles, gross profit, net income, and subtotal rows
    if (
      low === 'ordinary income/expense' ||
      low === 'gross profit' ||
      low === 'net ordinary income' ||
      low === 'net other income' ||
      low === 'net income' ||
      low === 'net operating income' ||
      low.startsWith('total ') ||
      low.startsWith('total for ')
    ) {
      continue;
    }

    // Skip income rows unless explicitly under expense
    if (currentSection === 'income') {
      continue;
    }

    // Extract account code prefix if formatted like "6100 Property Taxes" or "6100 · Property Taxes"
    let accountCode = '';
    let accountName = rawAccount;
    const codeMatch = /^(\d{3,6})\s*(?:[-·:]\s*|\s+)(.+)$/.exec(rawAccount);
    if (codeMatch) {
      accountCode = codeMatch[1];
      accountName = codeMatch[2].trim();
    }

    // Check if row has any numeric class values; if none (pure group header like "Utilities"), skip
    let anyClassValue = false;
    for (const cc of classCols) {
      const cents = parseCurrencyToCents(row[cc.index]);
      if (cents !== 0) {
        anyClassValue = true;
        lines.push({
          id: `QBO-${String(lineCounter++).padStart(3, '0')}`,
          date: '',
          accountCode,
          account: accountName,
          rawAccount,
          className: cc.name,
          vendor: '',
          description: cc.isUnallocated
            ? `Unallocated QBO "Not Specified" entry under ${rawAccount}`
            : `QBO Class: ${cc.name}`,
          amountCents: cents,
          isUnallocatedQbo: cc.isUnallocated,
          qboLeakageReason: cc.isUnallocated
            ? 'QuickBooks "Not Specified" Class — missing Property/Building tag'
            : null,
          sourceFormat: 'QBO_PNL_BY_CLASS',
        });
      }
    }

    // Edge case: row only populated Total column with no class breakdown
    if (!anyClassValue && totalColIdx >= 0) {
      const totalCents = parseCurrencyToCents(row[totalColIdx]);
      if (totalCents !== 0) {
        lines.push({
          id: `QBO-${String(lineCounter++).padStart(3, '0')}`,
          date: '',
          accountCode,
          account: accountName,
          rawAccount,
          className: 'Not Specified',
          vendor: '',
          description: `Unclassified QBO Total-only entry under ${rawAccount}`,
          amountCents: totalCents,
          isUnallocatedQbo: true,
          qboLeakageReason: 'QuickBooks Total-only row without Class allocation',
          sourceFormat: 'QBO_PNL_BY_CLASS',
        });
      }
    }
  }

  const unallocatedLines = lines.filter((l) => l.isUnallocatedQbo);
  if (unallocatedLines.length > 0) {
    const unallocSum = unallocatedLines.reduce((acc, l) => acc + l.amountCents, 0);
    warnings.push(
      `Detected ${unallocatedLines.length} QuickBooks "Not Specified" row(s) totaling ${formatCents(unallocSum)} — flagged as Unallocated QBO Leakage.`
    );
  }

  return {
    format: 'QBO_PNL_BY_CLASS',
    filename,
    preambleText: preamble.map((r) => r.filter(Boolean).join(' — ')).filter(Boolean),
    availableClasses: classCols.map((c) => c.name),
    lines,
    warnings,
  };
}

function findColIndex(normHeaders, synonyms) {
  for (const syn of synonyms) {
    const idx = normHeaders.indexOf(syn);
    if (idx !== -1) return idx;
  }
  for (const syn of synonyms) {
    const idx = normHeaders.findIndex((h) => h.includes(syn));
    if (idx !== -1) return idx;
  }
  return -1;
}

function parseGenericGL(parsed, filename = '') {
  const { headers, dataRows, preamble, delimiter } = parsed;
  const normHeaders = headers.map(normalizeHeader);

  const dateCol = findColIndex(normHeaders, ['date', 'txn date', 'transaction date', 'post date', 'posting date']);
  const codeCol = findColIndex(normHeaders, ['account code', 'acct code', 'gl code', 'code', 'account #', 'acct #']);
  const accountCol = findColIndex(normHeaders, [
    'account',
    'account name',
    'category',
    'gl account',
    'expense category',
    'expense account',
    'line item',
    'item',
  ]);
  const classCol = findColIndex(normHeaders, ['property / class', 'property', 'class', 'building', 'location', 'tracking']);
  const vendorCol = findColIndex(normHeaders, ['vendor / payee', 'vendor', 'payee', 'supplier', 'name', 'merchant']);
  const descCol = findColIndex(normHeaders, ['description / memo', 'description', 'memo', 'details', 'notes', 'narrative']);
  const amountCol = findColIndex(normHeaders, [
    'amount',
    'annual amount',
    'total',
    'net amount',
    'net',
    'expense',
    'billed',
    'landlord billed',
  ]);
  const debitCol = findColIndex(normHeaders, ['debit', 'debits']);
  const creditCol = findColIndex(normHeaders, ['credit', 'credits']);

  const lines = [];
  const warnings = [];
  let lineCounter = 1;

  for (const row of dataRows) {
    const rawAccount = accountCol >= 0 ? String(row[accountCol] || '').trim() : '';
    const desc = descCol >= 0 ? String(row[descCol] || '').trim() : '';
    const vendor = vendorCol >= 0 ? String(row[vendorCol] || '').trim() : '';
    const className = classCol >= 0 ? String(row[classCol] || '').trim() : '';
    const date = dateCol >= 0 ? String(row[dateCol] || '').trim() : '';
    let accountCode = codeCol >= 0 ? String(row[codeCol] || '').trim() : '';

    const acctLow = rawAccount.toLowerCase();
    if (!rawAccount && !desc && !vendor) continue;
    if (acctLow.startsWith('total') || acctLow === 'grand total') continue;

    let amountCents = 0;
    if (amountCol >= 0) {
      amountCents = parseCurrencyToCents(row[amountCol]);
    } else if (debitCol >= 0 || creditCol >= 0) {
      const debit = debitCol >= 0 ? parseCurrencyToCents(row[debitCol]) : 0;
      const credit = creditCol >= 0 ? parseCurrencyToCents(row[creditCol]) : 0;
      amountCents = debit - credit;
    }

    if (amountCents === 0) continue;

    let accountName = rawAccount || desc || vendor || 'Uncategorized Expense';
    if (!accountCode) {
      const codeMatch = /^(\d{3,6})\s*(?:[-·:]\s*|\s+)(.+)$/.exec(accountName);
      if (codeMatch) {
        accountCode = codeMatch[1];
        accountName = codeMatch[2].trim();
      }
    }

    const lowClass = className.toLowerCase();
    const isUnallocatedQbo =
      lowClass === 'not specified' || lowClass === 'unclassified' || lowClass === 'unassigned';

    lines.push({
      id: `GL-${String(lineCounter++).padStart(3, '0')}`,
      date,
      accountCode,
      account: accountName,
      rawAccount: rawAccount || accountName,
      className: className || 'Building Pool',
      vendor,
      description: desc,
      amountCents,
      isUnallocatedQbo,
      qboLeakageReason: isUnallocatedQbo
        ? `Unclassified Property/Class ("${className}") — verify building assignment`
        : null,
      sourceFormat: delimiter === '\t' ? 'TSV_PASTE' : 'GENERIC_GL',
    });
  }

  return {
    format: delimiter === '\t' ? 'TSV_PASTE' : 'GENERIC_GL',
    filename,
    preambleText: preamble.map((r) => r.filter(Boolean).join(' — ')).filter(Boolean),
    availableClasses: [...new Set(lines.map((l) => l.className).filter(Boolean))],
    lines,
    warnings,
  };
}

/**
 * Auto-detect ledger format (QuickBooks Online P&L by Class, AppFolio/Xero/Generic GL CSV, or TSV Paste)
 * and normalize all expense lines to integer cents.
 * @param {string} text
 * @param {string} [filename]
 */
export function parseLedgerInput(text, filename = '') {
  const parsed = parseCSV(text);
  if (!parsed.headers.length || !parsed.dataRows.length) {
    return {
      format: 'EMPTY',
      filename,
      preambleText: [],
      availableClasses: [],
      lines: [],
      warnings: ['No ledger rows detected.'],
    };
  }

  if (isQboPnlByClassHeader(parsed.headers)) {
    return parseQboPnlByClass(parsed, filename);
  }
  return parseGenericGL(parsed, filename);
}

// ---------------------------------------------------------------------------
// Commercial Expense Pool Classifier & Red-Flag Audit Scanner
// ---------------------------------------------------------------------------

const CAPEX_RULES = [
  { pattern: /\broof\s*replacement\b|\bnew\s*roof\b|\breroof(?:ing)?\b/i, reason: 'Capital Expenditure: Roof replacement is a structural capital asset (depreciable), not routine CAM repair.' },
  { pattern: /\bparking\s*lot\s*repav(?:ing|e)\b|\basphalt\s*replacement\b|\bresurfac(?:ing|e)\b/i, reason: 'Capital Expenditure: Parking lot repaving/resurfacing is a capital improvement (routine striping/patching only is CAM).' },
  { pattern: /\bhvac\s*(?:unit|system)?\s*replacement\b|\bchiller\s*replacement\b|\brtu\s*replacement\b|\bboiler\s*replacement\b|\bnew\s*hvac\b/i, reason: 'Capital Expenditure: HVAC/Chiller unit replacement is capital equipment, not preventive maintenance.' },
  { pattern: /\bcapital\s*improvement\b|\bcapex\b|\bcapital\s*expenditure\b|\bcapital\s*project\b|\bfacade\s*remodel\b|\bstructural\b/i, reason: 'Capital Improvement / CapEx: Excluded under standard commercial NNN operating expense definitions.' },
  { pattern: /\bleasing\s*commission\b|\bbroker(?:age)?\s*(?:commission|fee)\b/i, reason: 'Owner Leasing Cost: Leasing/broker commissions are landlord ownership costs, never recoverable CAM.' },
  { pattern: /\btenant\s*improvement\b|\bti\s*allowance\b|\btenant\s*buildout\b/i, reason: 'Owner Leasing Cost: Tenant Improvement (TI) allowances benefit a specific suite and are excluded from CAM.' },
  { pattern: /\bdepreciation\b|\bamortization\b/i, reason: 'Non-Cash Accounting Charge: Depreciation/amortization is excluded from cash operating CAM.' },
  { pattern: /\bmortgage\s*interest\b|\bdebt\s*service\b|\bloan\s*interest\b|\bfinancing\s*fee\b/i, reason: 'Owner Debt Service: Mortgage/loan interest is a landlord financing cost, not a property operating expense.' },
  { pattern: /\bentity\s*legal\b|\bpartnership\s*tax\b|\bfranchise\s*tax\b|\bllc\s*(?:fee|tax)\b|\bincome\s*tax\b/i, reason: 'Entity-Level Owner Cost: Partnership/entity taxes and corporate legal fees are excluded from CAM.' },
  { pattern: /\bmarketing\b|\bleasing\s*ad(?:s|vertising)?\b|\badvertising\b/i, reason: 'Owner Marketing Cost: Leasing ads and promotional marketing are non-recoverable landlord expenses.' },
  // Structural cue checks
  { pattern: /\b(?:10-year|15-year|20-year|39-year)\s*(?:life|amort|deprec)|\bcapitalized\b|\breplace\s*entire\b/i, reason: 'Structural CapEx Cue: Multi-year capitalized asset wording detected.' },
];

const ADMIN_KEYWORDS = [
  /\bproperty\s*management\s*fee\b/i,
  /\bmanagement\s*fee\b/i,
  /\bcam\s*admin(?:istrative)?\s*fee\b/i,
  /\badmin(?:istrative)?\s*fee\b/i,
  /\boverhead\s*fee\b/i,
  /\bsupervision\s*fee\b/i,
  /\bmgmt\s*fee\b/i,
];

const FIXED_KEYWORDS = [
  /\bproperty\s*tax(?:es)?\b/i,
  /\breal\s*estate\s*tax(?:es)?\b/i,
  /\bad\s*valorem\b/i,
  /\bcounty\s*tax\b/i,
  /\btax\s*assessment\b/i,
  /\bbuilding\s*(?:&\s*liability\s*)?insurance\b/i,
  /\bproperty\s*insurance\b/i,
  /\bliability\s*insurance\b/i,
  /\bumbrella\s*(?:liability\s*)?insurance\b/i,
  /\bhazard\s*insurance\b/i,
  /\bfire\s*insurance\b/i,
  /\bcasualty\s*insurance\b/i,
];

const VARIABLE_KEYWORDS = [
  /\butilit(?:y|ies)\b/i,
  /\belectric(?:ity)?\b/i,
  /\bpower\b/i,
  /\bgas\b/i,
  /\bwater\b/i,
  /\bsewer\b/i,
  /\bstormwater\b/i,
  /\btrash\b/i,
  /\brefuse\b/i,
  /\bwaste\b/i,
  /\bdumpster\b/i,
  /\bjanitorial\b/i,
  /\bcommon\s*(?:area\s*)?cleaning\b/i,
  /\bcleaning\b/i,
  /\bday\s*porter\b/i,
  /\belevator\b/i,
  /\bescalator\b/i,
];

const CONTROLLABLE_KEYWORDS = [
  /\blandscap/i,
  /\blawn\b/i,
  /\birrigation\b/i,
  /\bsnow\b/i,
  /\bice\s*removal\b/i,
  /\bsalting\b/i,
  /\bparking\s*lot\s*sweep/i,
  /\bsweeping\b/i,
  /\bstriping\b/i,
  /\bsecurity\b/i,
  /\bpatrol\b/i,
  /\bguard\b/i,
  /\bhvac\s*preventive\b/i,
  /\bhvac\s*(?:pm|maintenance|service)\b/i,
  /\bpreventive\s*maintenance\b/i,
  /\bpest\s*control\b/i,
  /\bexterminat/i,
  /\bexterior\s*light/i,
  /\bparking\s*light/i,
  /\bsignage\b/i,
  /\bfire\s*alarm\b/i,
  /\bsprinkler\b/i,
  /\bbackflow\b/i,
  /\broof\s*(?:repair|patch|inspect)/i,
  /\bmaintenance\b/i,
  /\brepair/i,
];

function classifyText(text) {
  for (const rule of CAPEX_RULES) {
    if (rule.pattern.test(text)) {
      return {
        category: CATEGORIES.SUSPECTED_CAPEX_EXCLUDED,
        isRedFlag: true,
        redFlagReason: rule.reason,
        confidence: 'HIGH',
      };
    }
  }
  if (ADMIN_KEYWORDS.some((rx) => rx.test(text))) {
    return { category: CATEGORIES.ADMIN_MGMT_FEE, isRedFlag: false, redFlagReason: null, confidence: 'HIGH' };
  }
  if (FIXED_KEYWORDS.some((rx) => rx.test(text))) {
    return { category: CATEGORIES.FIXED_RECOVERABLE, isRedFlag: false, redFlagReason: null, confidence: 'HIGH' };
  }
  if (VARIABLE_KEYWORDS.some((rx) => rx.test(text))) {
    return { category: CATEGORIES.VARIABLE_RECOVERABLE, isRedFlag: false, redFlagReason: null, confidence: 'HIGH' };
  }
  if (CONTROLLABLE_KEYWORDS.some((rx) => rx.test(text))) {
    return { category: CATEGORIES.CONTROLLABLE_CAM, isRedFlag: false, redFlagReason: null, confidence: 'HIGH' };
  }
  return {
    category: CATEGORIES.CONTROLLABLE_CAM,
    isRedFlag: false,
    redFlagReason: null,
    confidence: 'REVIEW',
  };
}

/**
 * Classify normalized GL lines into the 5 deterministic CRE pools, detect CapEx / Unallocated traps,
 * and apply any interactive user overrides ({ category, excludeLine, includeUnallocated }).
 * @param {Array} lines
 * @param {Record<string, { category?: string, excludeLine?: boolean, includeUnallocated?: boolean }>} [overrides]
 */
export function classifyAndAuditLines(lines, overrides = {}) {
  const auditedLines = (lines || []).map((line) => {
    const searchBlob = `${line.account || ''} ${line.rawAccount || ''} ${line.vendor || ''} ${line.description || ''}`;
    const detected = classifyText(searchBlob);
    const ov = overrides[line.id] || null;

    const effectiveCategory = ov && ov.category ? ov.category : detected.category;
    const includeUnallocated = ov && ov.includeUnallocated === true;

    let isExcluded;
    if (ov && typeof ov.excludeLine === 'boolean') {
      isExcluded = ov.excludeLine;
    } else if (line.isUnallocatedQbo && !includeUnallocated) {
      isExcluded = true;
    } else {
      isExcluded = effectiveCategory === CATEGORIES.SUSPECTED_CAPEX_EXCLUDED;
    }

    const isRedFlag =
      effectiveCategory === CATEGORIES.SUSPECTED_CAPEX_EXCLUDED ||
      (line.isUnallocatedQbo && !includeUnallocated);

    let auditStatus = 'RECOVERABLE';
    if (line.isUnallocatedQbo && !includeUnallocated) {
      auditStatus = 'UNALLOCATED_QBO';
    } else if (effectiveCategory === CATEGORIES.SUSPECTED_CAPEX_EXCLUDED && isExcluded) {
      auditStatus = 'EXCLUDED_CAPEX';
    } else if (isExcluded) {
      auditStatus = 'EXCLUDED_MANUAL';
    }

    return {
      ...line,
      detectedCategory: detected.category,
      effectiveCategory,
      confidence: detected.confidence,
      isRedFlag,
      redFlagReason:
        effectiveCategory === CATEGORIES.SUSPECTED_CAPEX_EXCLUDED
          ? detected.redFlagReason || 'Classified as CapEx / Non-Recoverable Exclusion'
          : line.isUnallocatedQbo && !includeUnallocated
          ? line.qboLeakageReason
          : null,
      isExcluded,
      auditStatus,
      recoverableCents: isExcluded ? 0 : line.amountCents,
      excludedCents: isExcluded ? line.amountCents : 0,
      userOverridden: Boolean(ov),
    };
  });

  // Aggregate pools in exact integer cents
  let grossLedgerTotalCents = 0;
  let unallocatedQboCents = 0;
  let excludedCapExCents = 0;
  let excludedManualCents = 0;
  let eligibleFixedCents = 0;
  let eligibleVariableCents = 0;
  let eligibleControllableCents = 0;
  let adminFeeBilledCents = 0;

  for (const l of auditedLines) {
    grossLedgerTotalCents += l.amountCents;
    if (l.isExcluded) {
      if (l.auditStatus === 'UNALLOCATED_QBO') unallocatedQboCents += l.amountCents;
      else if (l.effectiveCategory === CATEGORIES.SUSPECTED_CAPEX_EXCLUDED) excludedCapExCents += l.amountCents;
      else excludedManualCents += l.amountCents;
      continue;
    }
    switch (l.effectiveCategory) {
      case CATEGORIES.FIXED_RECOVERABLE:
        eligibleFixedCents += l.amountCents;
        break;
      case CATEGORIES.VARIABLE_RECOVERABLE:
        eligibleVariableCents += l.amountCents;
        break;
      case CATEGORIES.CONTROLLABLE_CAM:
        eligibleControllableCents += l.amountCents;
        break;
      case CATEGORIES.ADMIN_MGMT_FEE:
        adminFeeBilledCents += l.amountCents;
        break;
      default:
        eligibleControllableCents += l.amountCents;
        break;
    }
  }

  const auditFlags = [];
  if (unallocatedQboCents !== 0) {
    auditFlags.push({
      code: 'UNALLOCATED_QBO_LEAKAGE',
      severity: 'HIGH',
      amountCents: unallocatedQboCents,
      message: `${formatCents(unallocatedQboCents)} in QuickBooks "Not Specified" class rows flagged and held out pending property allocation.`,
    });
  }
  if (excludedCapExCents !== 0) {
    auditFlags.push({
      code: 'CAPEX_EXCLUSION',
      severity: 'CRITICAL',
      amountCents: excludedCapExCents,
      message: `${formatCents(excludedCapExCents)} in suspected CapEx / ownership costs excluded from recoverable CAM pool.`,
    });
  }

  return {
    lines: auditedLines,
    grossLedgerTotalCents,
    unallocatedQboCents,
    excludedCapExCents,
    excludedManualCents,
    eligibleFixedCents,
    eligibleVariableCents,
    eligibleControllableCents,
    adminFeeBilledCents,
    auditFlags,
  };
}

// ---------------------------------------------------------------------------
// Vacancy Gross-Up Engine
// ---------------------------------------------------------------------------

/**
 * Apply CRE vacancy gross-up strictly to VARIABLE_RECOVERABLE expenses.
 * Fixed expenses (taxes, insurance) NEVER gross up.
 * In Tenant Audit Mode, quantifies Illegal Fixed-Cost Gross-Up Overcharge if billed.
 */
export function applyVacancyGrossUp({
  variableCents,
  fixedCents = 0,
  actualOccupancyPct = 100,
  targetOccupancyPct = 95,
  landlordAppliedFixedGrossUp = false,
  landlordGrossUpTargetPct = null,
}) {
  const actual = Number(actualOccupancyPct);
  const target = Number(targetOccupancyPct);

  let grossedUpVariableCents = variableCents;
  let grossUpDeltaCents = 0;
  let applied = false;

  if (Number.isFinite(actual) && Number.isFinite(target) && actual > 0 && actual < target) {
    grossedUpVariableCents = roundCents(variableCents * (target / actual));
    grossUpDeltaCents = grossedUpVariableCents - variableCents;
    applied = true;
  }

  let illegalFixedGrossUpPoolCents = 0;
  if (landlordAppliedFixedGrossUp && Number.isFinite(actual) && actual > 0) {
    const llTarget = Number(landlordGrossUpTargetPct ?? target);
    if (Number.isFinite(llTarget) && actual < llTarget) {
      illegalFixedGrossUpPoolCents = roundCents(fixedCents * (llTarget / actual)) - fixedCents;
    }
  }

  return {
    applied,
    actualOccupancyPct: actual,
    targetOccupancyPct: target,
    baseVariableCents: variableCents,
    grossedUpVariableCents,
    grossUpDeltaCents,
    fixedCents,
    illegalFixedGrossUpPoolCents,
  };
}

// ---------------------------------------------------------------------------
// Date Proration & Lease Cap / True-Up Engine
// ---------------------------------------------------------------------------

function parseIsoUtc(dateStr) {
  if (!dateStr) return null;
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(dateStr).trim());
  if (!m) return null;
  return Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

/**
 * Compute partial-year occupancy proration factor (activeDays / daysInYear).
 * Defaults to full year (1.0) if dates cover the full reconciliation year or are omitted.
 */
export function computeProration(leaseStart, leaseEnd, reconciliationYear = 2026) {
  const isLeap = (reconciliationYear % 4 === 0 && reconciliationYear % 100 !== 0) || reconciliationYear % 400 === 0;
  const daysInYear = isLeap ? 366 : 365;
  const yearStartMs = Date.UTC(reconciliationYear, 0, 1);
  const yearEndMs = Date.UTC(reconciliationYear, 11, 31);

  const startMs = leaseStart ? parseIsoUtc(leaseStart) : yearStartMs;
  const endMs = leaseEnd ? parseIsoUtc(leaseEnd) : yearEndMs;

  if (startMs === null || endMs === null) {
    return { activeDays: daysInYear, daysInYear, prorationFactor: 1 };
  }

  const clampedStart = Math.max(yearStartMs, startMs);
  const clampedEnd = Math.min(yearEndMs, endMs);

  if (clampedEnd < clampedStart) {
    return { activeDays: 0, daysInYear, prorationFactor: 0 };
  }

  const activeDays = Math.round((clampedEnd - clampedStart) / 86400000) + 1;
  return {
    activeDays,
    daysInYear,
    prorationFactor: activeDays / daysInYear,
  };
}

/**
 * Calculate a single tenant's NNN / Base Year Stop / Controllable-Capped obligation,
 * Net True-Up, and (in Tenant Audit Mode) itemized Disputable Overcharge breakdown.
 */
export function calculateTenantLease({
  tenant,
  poolSummary,
  buildingTotalGLA,
  reconciliationYear = 2026,
}) {
  const gla = Number(buildingTotalGLA || 0);
  const rsf = Number(tenant.rsf || 0);
  const proRataFactor = gla > 0 ? rsf / gla : 0;
  const proRataPct = proRataFactor * 100;

  const { activeDays, daysInYear, prorationFactor } = computeProration(
    tenant.leaseStart,
    tenant.leaseEnd,
    reconciliationYear
  );

  const effectiveWeight = proRataFactor * prorationFactor;

  const fixedShareCents = roundCents(poolSummary.eligibleFixedCents * effectiveWeight);
  const variableShareCents = roundCents(poolSummary.grossedUpVariableCents * effectiveWeight);
  const rawControllableShareCents = roundCents(poolSummary.eligibleControllableCents * effectiveWeight);
  const adminShareCents = roundCents(poolSummary.adminFeeAllowedCents * effectiveWeight);

  const rawShareCents =
    fixedShareCents + variableShareCents + rawControllableShareCents + adminShareCents;

  // 3-Mode Controllable CAM Cap ('none' | 'simple' | 'cumulative' | 'compounding')
  const capType = String(tenant.capType || 'none').toLowerCase();
  const capRatePct = Number(tenant.capRatePct || 0);
  const yearsElapsed = Math.max(1, Number(tenant.yearsElapsed || 1));
  const r = capRatePct / 100;

  let baselineControllableCents = null;
  if (tenant.priorYearControllablePerSqFtCents != null) {
    baselineControllableCents = roundCents(
      Number(tenant.priorYearControllablePerSqFtCents) * rsf * prorationFactor
    );
  } else if (tenant.baseYearControllablePerSqFtCents != null) {
    baselineControllableCents = roundCents(
      Number(tenant.baseYearControllablePerSqFtCents) * rsf * prorationFactor
    );
  } else if (tenant.baseYearControllablePoolCents != null) {
    baselineControllableCents = roundCents(
      Number(tenant.baseYearControllablePoolCents) * effectiveWeight
    );
  }

  let maxAllowedControllableCents = rawControllableShareCents;
  if (capType !== 'none' && baselineControllableCents !== null && baselineControllableCents >= 0) {
    if (capType === 'simple') {
      maxAllowedControllableCents = roundCents(baselineControllableCents * (1 + r));
    } else if (capType === 'cumulative') {
      if (tenant.cumulativeCarryoverCents != null) {
        maxAllowedControllableCents =
          roundCents(baselineControllableCents * (1 + r)) + roundCents(tenant.cumulativeCarryoverCents);
      } else {
        maxAllowedControllableCents = roundCents(baselineControllableCents * (1 + r * yearsElapsed));
      }
    } else if (capType === 'compounding') {
      maxAllowedControllableCents = roundCents(baselineControllableCents * Math.pow(1 + r, yearsElapsed));
    }
  }

  const cappedControllableShareCents = Math.min(rawControllableShareCents, maxAllowedControllableCents);
  const capSavingsCents = Math.max(0, rawControllableShareCents - cappedControllableShareCents);

  const preStopObligationCents =
    fixedShareCents + variableShareCents + cappedControllableShareCents + adminShareCents;

  // Base Year Stop / Expense Stop
  const leaseStructure = String(tenant.leaseStructure || 'nnn').toLowerCase();
  let baseYearStopCreditCents = 0;
  if (leaseStructure === 'base_year_stop' || leaseStructure === 'expense_stop') {
    let rawStopCents = 0;
    if (tenant.baseYearStopPerSqFtCents != null) {
      rawStopCents = roundCents(Number(tenant.baseYearStopPerSqFtCents) * rsf * prorationFactor);
    } else if (tenant.baseYearStopCents != null) {
      rawStopCents = roundCents(Number(tenant.baseYearStopCents) * effectiveWeight);
    } else if (tenant.tenantBaseYearStopCents != null) {
      rawStopCents = roundCents(Number(tenant.tenantBaseYearStopCents) * prorationFactor);
    }
    baseYearStopCreditCents = Math.min(preStopObligationCents, Math.max(0, rawStopCents));
  }

  const finalTenantObligationCents = Math.max(0, preStopObligationCents - baseYearStopCreditCents);
  const estimatedPaidCents = roundCents(Number(tenant.estimatedPaidCents || 0));
  const netTrueUpCents = finalTenantObligationCents - estimatedPaidCents;

  // Denominator Trap & Tenant Audit Mode Overcharge Attribution
  const claimedDenominatorRSF =
    tenant.claimedDenominatorRSF != null && Number(tenant.claimedDenominatorRSF) > 0
      ? Number(tenant.claimedDenominatorRSF)
      : gla;
  const billedProRataFactor = claimedDenominatorRSF > 0 ? rsf / claimedDenominatorRSF : proRataFactor;
  const billedProRataPct = billedProRataFactor * 100;
  const billedEffectiveWeight = billedProRataFactor * prorationFactor;
  const hasDenominatorTrap = claimedDenominatorRSF < gla && gla > 0;

  const overchargeReasons = [];
  let disputableOverchargeCents = 0;

  const landlordBilledTotalCents =
    tenant.landlordBilledTotalCents != null ? roundCents(Number(tenant.landlordBilledTotalCents)) : null;

  if (landlordBilledTotalCents !== null || hasDenominatorTrap || poolSummary.illegalFixedGrossUpPoolCents > 0) {
    // Waterfall decomposition ensuring exact cent reconciliation
    const illegalFixedGrossUpChargeCents =
      poolSummary.illegalFixedGrossUpPoolCents > 0
        ? roundCents(poolSummary.illegalFixedGrossUpPoolCents * billedEffectiveWeight)
        : 0;
    const capexOverchargeCents =
      poolSummary.excludedCapExCents > 0
        ? roundCents(poolSummary.excludedCapExCents * billedEffectiveWeight)
        : 0;
    const unallocOverchargeCents =
      tenant.landlordIncludedUnallocated && poolSummary.unallocatedQboCents > 0
        ? roundCents(poolSummary.unallocatedQboCents * billedEffectiveWeight)
        : 0;
    const adminExcessOverchargeCents =
      poolSummary.adminFeeExcessCents > 0
        ? roundCents(poolSummary.adminFeeExcessCents * billedEffectiveWeight)
        : 0;

    // Denominator trap on the clean pre-cap pool
    const cleanPoolAtBilledShareCents = roundCents(poolSummary.totalRecoverablePoolCents * billedEffectiveWeight);
    const denominatorTrapCents = hasDenominatorTrap
      ? Math.max(0, cleanPoolAtBilledShareCents - rawShareCents)
      : 0;

    const controllableCapOverchargeCents = capSavingsCents;
    const baseYearStopOverchargeCents = tenant.landlordOmittedBaseYearStop ? baseYearStopCreditCents : 0;

    if (illegalFixedGrossUpChargeCents > 0) {
      overchargeReasons.push({
        code: 'ILLEGAL_FIXED_GROSS_UP',
        title: 'Illegal Vacancy Gross-Up on Fixed Costs (Taxes & Insurance)',
        amountCents: illegalFixedGrossUpChargeCents,
        detail: `Landlord grossed up fixed costs (${formatCents(poolSummary.illegalFixedGrossUpPoolCents)} pool delta) which never vary with occupancy.`,
      });
    }
    if (capexOverchargeCents > 0) {
      overchargeReasons.push({
        code: 'EXCLUDED_CAPEX',
        title: 'Excluded Capital Expenditures & Non-Recoverables',
        amountCents: capexOverchargeCents,
        detail: `Tenant share of ${formatCents(poolSummary.excludedCapExCents)} in capital improvements / ownership costs excluded under NNN lease standards.`,
      });
    }
    if (unallocOverchargeCents > 0) {
      overchargeReasons.push({
        code: 'UNALLOCATED_QBO_BILLED',
        title: 'Unallocated / "Not Specified" GL Expenses Billed',
        amountCents: unallocOverchargeCents,
        detail: `Expenses lacking property/class allocation billed to building pool without proof of applicability.`,
      });
    }
    if (adminExcessOverchargeCents > 0) {
      overchargeReasons.push({
        code: 'ADMIN_FEE_CAP_BREACH',
        title: 'Admin / Management Fee Exceeds Contractual Cap',
        amountCents: adminExcessOverchargeCents,
        detail: `Admin fee exceeded ${poolSummary.adminFeeCapPct}% cap on eligible non-tax/insurance CAM.`,
      });
    }
    if (denominatorTrapCents > 0) {
      overchargeReasons.push({
        code: 'DENOMINATOR_TRAP',
        title: 'Leased-Only Denominator Trap (Pro-Rata Share Inflation)',
        amountCents: denominatorTrapCents,
        detail: `Landlord billed ${billedProRataPct.toFixed(2)}% (${rsf.toLocaleString()} / ${claimedDenominatorRSF.toLocaleString()} leased RSF) instead of true ${proRataPct.toFixed(2)}% (${rsf.toLocaleString()} / ${gla.toLocaleString()} Total GLA).`,
      });
    }
    if (controllableCapOverchargeCents > 0) {
      overchargeReasons.push({
        code: 'CONTROLLABLE_CAP_BREACH',
        title: `Controllable CAM Cap Breach (${capType.toUpperCase()} ${capRatePct}%)`,
        amountCents: controllableCapOverchargeCents,
        detail: `Uncapped controllable share (${formatCents(rawControllableShareCents)}) exceeds contractual ceiling (${formatCents(cappedControllableShareCents)}).`,
      });
    }
    if (baseYearStopOverchargeCents > 0) {
      overchargeReasons.push({
        code: 'BASE_YEAR_STOP_OMITTED',
        title: 'Base Year / Expense Stop Deduction Omitted',
        amountCents: baseYearStopOverchargeCents,
        detail: `Landlord failed to credit tenant's ${formatCents(baseYearStopCreditCents)} base year expense stop.`,
      });
    }

    const itemizedSum = overchargeReasons.reduce((s, rItem) => s + rItem.amountCents, 0);
    if (landlordBilledTotalCents !== null) {
      disputableOverchargeCents = Math.max(0, landlordBilledTotalCents - finalTenantObligationCents);
      const residual = disputableOverchargeCents - itemizedSum;
      if (residual !== 0) {
        if (Math.abs(residual) <= 5 && overchargeReasons.length > 0) {
          // Absorb 1-5 cent integer rounding difference across multi-term pro-rata splits into largest finding
          overchargeReasons[overchargeReasons.length - 1].amountCents += residual;
        } else if (residual > 0) {
          overchargeReasons.push({
            code: 'UNITEMIZED_BILLING_VARIANCE',
            title: 'Unexplained Statement / Arithmetic Variance',
            amountCents: residual,
            detail: 'Difference between landlord invoice total and itemized pool components.',
          });
        }
      }
    } else {
      disputableOverchargeCents = itemizedSum;
    }
  }

  return {
    tenantName: tenant.tenantName || 'Unnamed Tenant',
    suite: tenant.suite || '',
    rsf,
    leaseStart: tenant.leaseStart || `${reconciliationYear}-01-01`,
    leaseEnd: tenant.leaseEnd || `${reconciliationYear}-12-31`,
    activeDays,
    daysInYear,
    prorationFactor,
    proRataFactor,
    proRataPct,
    claimedDenominatorRSF,
    billedProRataPct,
    hasDenominatorTrap,
    capType,
    capRatePct,
    yearsElapsed,
    leaseStructure,
    fixedShareCents,
    variableShareCents,
    rawControllableShareCents,
    cappedControllableShareCents,
    capSavingsCents,
    adminShareCents,
    rawShareCents,
    baseYearStopCreditCents,
    finalTenantObligationCents,
    estimatedPaidCents,
    netTrueUpCents,
    landlordBilledTotalCents,
    disputableOverchargeCents,
    overchargeReasons,
  };
}

// ---------------------------------------------------------------------------
// Full Reconciliation Pipeline (Landlord Mode & Tenant Audit Mode)
// ---------------------------------------------------------------------------

/**
 * Run complete CAM reconciliation or Tenant Audit across ledger text + building/tenant config.
 */
export function runReconciliation({
  ledgerText,
  filename = '',
  mode = 'landlord',
  propertyName = 'Oakridge Retail Plaza',
  reconciliationYear = 2026,
  buildingTotalGLA = 42000,
  actualOccupancyPct = 84,
  targetOccupancyPct = 95,
  adminFeeCapPct = 10,
  landlordAppliedFixedGrossUp = false,
  landlordGrossUpTargetPct = null,
  tenants = [],
  overrides = {},
}) {
  const parsed = parseLedgerInput(ledgerText, filename);
  const classified = classifyAndAuditLines(parsed.lines, overrides);

  const grossUp = applyVacancyGrossUp({
    variableCents: classified.eligibleVariableCents,
    fixedCents: classified.eligibleFixedCents,
    actualOccupancyPct,
    targetOccupancyPct,
    landlordAppliedFixedGrossUp,
    landlordGrossUpTargetPct,
  });

  const adminFeeBaseCents = grossUp.grossedUpVariableCents + classified.eligibleControllableCents;
  const adminCapPctNum = adminFeeCapPct != null && Number(adminFeeCapPct) > 0 ? Number(adminFeeCapPct) : null;
  const adminFeeMaxCents =
    adminCapPctNum !== null
      ? roundCents(adminFeeBaseCents * (adminCapPctNum / 100))
      : classified.adminFeeBilledCents;
  const adminFeeAllowedCents = Math.min(classified.adminFeeBilledCents, adminFeeMaxCents);
  const adminFeeExcessCents = Math.max(0, classified.adminFeeBilledCents - adminFeeAllowedCents);

  const totalRecoverablePoolCents =
    classified.eligibleFixedCents +
    grossUp.grossedUpVariableCents +
    classified.eligibleControllableCents +
    adminFeeAllowedCents;

  const poolSummary = {
    ...classified,
    grossedUpVariableCents: grossUp.grossedUpVariableCents,
    grossUpDeltaCents: grossUp.grossUpDeltaCents,
    illegalFixedGrossUpPoolCents: grossUp.illegalFixedGrossUpPoolCents,
    adminFeeCapPct: adminCapPctNum ?? 0,
    adminFeeBaseCents,
    adminFeeAllowedCents,
    adminFeeExcessCents,
    totalRecoverablePoolCents,
  };

  const tenantRows = (tenants || []).map((t) =>
    calculateTenantLease({
      tenant: t,
      poolSummary,
      buildingTotalGLA,
      reconciliationYear,
    })
  );

  const totalLeasedRSF = tenantRows.reduce((s, r) => s + r.rsf, 0);
  const totalTenantObligationCents = tenantRows.reduce((s, r) => s + r.finalTenantObligationCents, 0);
  const totalEstimatedPaidCents = tenantRows.reduce((s, r) => s + r.estimatedPaidCents, 0);
  const totalNetTrueUpCents = tenantRows.reduce((s, r) => s + r.netTrueUpCents, 0);
  const totalCapSavingsCents = tenantRows.reduce((s, r) => s + r.capSavingsCents, 0);
  const totalDisputableOverchargeCents = tenantRows.reduce((s, r) => s + r.disputableOverchargeCents, 0);

  const auditFlags = [...classified.auditFlags];
  if (grossUp.grossUpDeltaCents > 0) {
    auditFlags.push({
      code: 'VARIABLE_GROSS_UP',
      severity: 'INFO',
      amountCents: grossUp.grossUpDeltaCents,
      message: `Variable CAM grossed up from ${actualOccupancyPct}% actual to ${targetOccupancyPct}% target occupancy (+${formatCents(grossUp.grossUpDeltaCents)}). Fixed costs remained unadjusted.`,
    });
  }
  if (grossUp.illegalFixedGrossUpPoolCents > 0) {
    auditFlags.push({
      code: 'ILLEGAL_FIXED_GROSS_UP',
      severity: 'CRITICAL',
      amountCents: grossUp.illegalFixedGrossUpPoolCents,
      message: `Landlord illegally grossed up Fixed Taxes/Insurance by +${formatCents(grossUp.illegalFixedGrossUpPoolCents)} at the building level.`,
    });
  }
  if (adminFeeExcessCents > 0) {
    auditFlags.push({
      code: 'ADMIN_FEE_CAPPED',
      severity: 'WARNING',
      amountCents: adminFeeExcessCents,
      message: `Management/Admin fee capped at ${adminCapPctNum}% of eligible non-tax/insurance CAM (${formatCents(adminFeeAllowedCents)} allowed vs ${formatCents(classified.adminFeeBilledCents)} billed).`,
    });
  }

  return {
    mode,
    propertyName,
    reconciliationYear,
    buildingTotalGLA,
    totalLeasedRSF,
    vacantRSF: Math.max(0, buildingTotalGLA - totalLeasedRSF),
    actualOccupancyPct,
    targetOccupancyPct,
    format: parsed.format,
    preambleText: parsed.preambleText,
    availableClasses: parsed.availableClasses,
    lines: classified.lines,
    grossLedgerTotalCents: classified.grossLedgerTotalCents,
    unallocatedQboCents: classified.unallocatedQboCents,
    excludedCapExCents: classified.excludedCapExCents,
    excludedManualCents: classified.excludedManualCents,
    eligibleFixedCents: classified.eligibleFixedCents,
    eligibleVariableCents: classified.eligibleVariableCents,
    grossUpDeltaCents: grossUp.grossUpDeltaCents,
    grossedUpVariableCents: grossUp.grossedUpVariableCents,
    illegalFixedGrossUpPoolCents: grossUp.illegalFixedGrossUpPoolCents,
    eligibleControllableCents: classified.eligibleControllableCents,
    adminFeeCapPct: adminCapPctNum ?? 0,
    adminFeeBilledCents: classified.adminFeeBilledCents,
    adminFeeAllowedCents,
    adminFeeExcessCents,
    totalRecoverablePoolCents,
    tenantRows,
    totalTenantObligationCents,
    totalEstimatedPaidCents,
    totalNetTrueUpCents,
    totalCapSavingsCents,
    totalDisputableOverchargeCents,
    auditFlags,
  };
}

// ---------------------------------------------------------------------------
// Strict Offline License Key Validator (Polar.sh UUID Format — No Demo Bypass)
// ---------------------------------------------------------------------------

const TENANT_PASS_REGEX = /^CTU-TEN-[A-Z0-9-]{12,64}$/;
const LANDLORD_PASS_REGEX = /^CTU-LLD-[A-Z0-9-]{12,64}$/;
const FORBIDDEN_PLACEHOLDER_TOKENS = /(DEMO|TEST|FREE|BYPASS|SAMPLE|TRIAL|FAKE|XXXX)/;

/**
 * Validate offline Polar.sh license key format strictly (no demo bypass keys).
 * @param {string} key
 * @returns {{ valid: boolean, tier: 'tenant'|'landlord'|null, planName: string|null, reason: string }}
 */
export function validateLicenseKey(key) {
  const trimmed = String(key || '').trim();
  if (!trimmed) {
    return { valid: false, tier: null, planName: null, reason: 'License key is empty.' };
  }
  if (FORBIDDEN_PLACEHOLDER_TOKENS.test(trimmed)) {
    return { valid: false, tier: null, planName: null, reason: 'Placeholder/demo keys are not accepted.' };
  }
  if (TENANT_PASS_REGEX.test(trimmed)) {
    return { valid: true, tier: 'tenant', planName: 'Tenant Audit Pass ($49)', reason: 'Valid Tenant Audit license.' };
  }
  if (LANDLORD_PASS_REGEX.test(trimmed)) {
    return { valid: true, tier: 'landlord', planName: 'Landlord Pro Pass ($79)', reason: 'Valid Landlord Pro license.' };
  }
  return {
    valid: false,
    tier: null,
    planName: null,
    reason: 'Invalid format. Expected CTU-TEN-<UUID> or CTU-LLD-<UUID>.',
  };
}

// ---------------------------------------------------------------------------
// Built-In Realistic Sample Datasets
// ---------------------------------------------------------------------------

export const SAMPLE_LANDLORD_QBO_CSV = `Oakridge Retail Plaza Holdings LLC
Profit and Loss by Class
January - December 2026

Account,Oakridge Retail Plaza,Not Specified,Total
Ordinary Income/Expense
Income
4010 Base Rental Income,"$642,000.00","$0.00","$642,000.00"
4020 Estimated CAM Recoveries,"$160,700.00","$0.00","$160,700.00"
Total Income,"$802,700.00","$0.00","$802,700.00"
Expense
6100 Property Taxes - County & City,"$68,400.00","$0.00","$68,400.00"
6120 Building & Liability Insurance,"$19,800.00","$0.00","$19,800.00"
6130 Umbrella Liability Insurance,"$4,200.00","$0.00","$4,200.00"
6200 Common Area Electricity,"$22,680.00","$0.00","$22,680.00"
6210 Water & Sewer Utilities,"$11,340.00","$0.00","$11,340.00"
6220 Trash & Refuse Hauling,"$8,400.00","$0.00","$8,400.00"
6230 Janitorial & Day Porter,"$16,380.00","$0.00","$16,380.00"
6310 Landscaping & Irrigation,"$14,800.00","$2,150.00","$16,950.00"
6320 Snow Removal & Salting,"$11,200.00","$0.00","$11,200.00"
6330 Parking Lot Sweeping & Striping,"$6,400.00","$0.00","$6,400.00"
6340 Security Patrol Services,"$13,600.00","$0.00","$13,600.00"
6350 HVAC Preventive Maintenance,"$7,500.00","$0.00","$7,500.00"
6360 Pest Control & Exterior Lighting,"$3,500.00","$1,270.00","$4,770.00"
6400 Property Management Fee,"$18,500.00","$0.00","$18,500.00"
6510 Roof Replacement - North Wing,"$28,500.00","$0.00","$28,500.00"
6520 Leasing Commission - Suite 106,"$9,400.00","$0.00","$9,400.00"
Total Expense,"$264,600.00","$3,420.00","$268,020.00"
Net Ordinary Income,"$538,100.00","($3,420.00)","$534,680.00"
`;

export const SAMPLE_LANDLORD_CONFIG = {
  mode: 'landlord',
  propertyName: 'Oakridge Retail Plaza',
  reconciliationYear: 2026,
  buildingTotalGLA: 42000,
  actualOccupancyPct: 84,
  targetOccupancyPct: 95,
  adminFeeCapPct: 10,
};

export const SAMPLE_LANDLORD_TENANTS = [
  {
    tenantName: 'Anchor Market (FreshMart Grocer)',
    suite: 'Suite 100',
    rsf: 14700,
    leaseStart: '2026-01-01',
    leaseEnd: '2026-12-31',
    capType: 'cumulative',
    capRatePct: 4,
    baseYearControllablePerSqFtCents: 118,
    yearsElapsed: 2,
    leaseStructure: 'nnn',
    estimatedPaidCents: 7450000,
  },
  {
    tenantName: 'Harbor Dental Partners',
    suite: 'Suite 104',
    rsf: 4200,
    leaseStart: '2026-01-01',
    leaseEnd: '2026-12-31',
    capType: 'simple',
    capRatePct: 5,
    priorYearControllablePerSqFtCents: 120,
    leaseStructure: 'nnn',
    estimatedPaidCents: 2180000,
  },
  {
    tenantName: 'Summit Physical Therapy',
    suite: 'Suite 108',
    rsf: 5040,
    leaseStart: '2026-01-01',
    leaseEnd: '2026-12-31',
    capType: 'compounding',
    capRatePct: 5,
    baseYearControllablePerSqFtCents: 115,
    yearsElapsed: 2,
    leaseStructure: 'nnn',
    estimatedPaidCents: 2620000,
  },
  {
    tenantName: 'Bluebird Roasters & Cafe',
    suite: 'Suite 110',
    rsf: 2520,
    leaseStart: '2026-07-01',
    leaseEnd: '2026-12-31',
    capType: 'none',
    leaseStructure: 'nnn',
    estimatedPaidCents: 650000,
  },
  {
    tenantName: 'Apex Optical Studio',
    suite: 'Suite 112',
    rsf: 3360,
    leaseStart: '2026-01-01',
    leaseEnd: '2026-12-31',
    capType: 'simple',
    capRatePct: 5,
    priorYearControllablePerSqFtCents: 125,
    leaseStructure: 'base_year_stop',
    baseYearStopPerSqFtCents: 460,
    estimatedPaidCents: 280000,
  },
  {
    tenantName: 'Beacon Wealth Advisors',
    suite: 'Suite 201',
    rsf: 5460,
    leaseStart: '2026-01-01',
    leaseEnd: '2026-12-31',
    capType: 'none',
    leaseStructure: 'nnn',
    estimatedPaidCents: 2890000,
  },
];

export const SAMPLE_TENANT_BILL_CSV = `Date,Account Code,Account,Property / Class,Vendor / Payee,Description / Memo,Amount
2026-02-15,6100,Property Taxes - Real Estate,Oakridge Retail Plaza,County Tax Collector,Annual 2026 Real Estate Tax Assessment,"$68,400.00"
2026-03-01,6120,Building & Liability Insurance,Oakridge Retail Plaza,Travelers Commercial,Master Building & Umbrella Policy,"$24,000.00"
2026-06-30,6200,Common Area Electricity,Oakridge Retail Plaza,Pacific Power Co,Parking lot and common corridor electric,"$22,680.00"
2026-06-30,6210,Water & Sewer Utilities,Oakridge Retail Plaza,City Water District,Domestic & irrigation water service,"$11,340.00"
2026-07-15,6220,Trash & Refuse Hauling,Oakridge Retail Plaza,Republic Services,Dumpster & compactor service,"$8,400.00"
2026-08-01,6230,Janitorial & Common Cleaning,Oakridge Retail Plaza,CleanSweep Commercial,Common lobby & restroom janitorial,"$16,380.00"
2026-05-10,6310,Landscaping & Snow Removal,Oakridge Retail Plaza,Evergreen Grounds LLC,Annual groundskeeping & winter salting,"$26,000.00"
2026-09-01,6340,Security Patrol & Exterior Lighting,Oakridge Retail Plaza,Sentinel Patrol Inc,Nightly security & LED upkeep,"$17,100.00"
2026-10-12,6350,Parking Lot Sweeping & HVAC PM,Oakridge Retail Plaza,Apex Mechanical & Sweep,Preventive HVAC PM & weekly sweeping,"$13,900.00"
2026-12-01,6400,Property Management Fee,Oakridge Retail Plaza,Oakridge Mgmt Group,Annual management & admin fee,"$18,500.00"
2026-08-22,6510,Roof Replacement - North Wing,Oakridge Retail Plaza,Summit Commercial Roofing,Full TPO roof replacement (20-year capital asset),"$28,500.00"
`;

export const SAMPLE_TENANT_AUDIT_CONFIG = {
  mode: 'tenant',
  propertyName: 'Oakridge Retail Plaza (Tenant Audit)',
  reconciliationYear: 2026,
  buildingTotalGLA: 42000,
  actualOccupancyPct: 84,
  targetOccupancyPct: 95,
  adminFeeCapPct: 10,
  landlordAppliedFixedGrossUp: true,
  landlordGrossUpTargetPct: 95,
  tenants: [
    {
      tenantName: 'Harbor Dental Partners',
      suite: 'Suite 104',
      rsf: 4200,
      claimedDenominatorRSF: 35280,
      leaseStart: '2026-01-01',
      leaseEnd: '2026-12-31',
      capType: 'simple',
      capRatePct: 5,
      priorYearControllablePerSqFtCents: 120,
      leaseStructure: 'nnn',
      estimatedPaidCents: 2180000,
      landlordBilledTotalCents: 3273810,
    },
  ],
};
