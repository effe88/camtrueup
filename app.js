/**
 * CAMTrueUp — Production Browser Workspace Controller
 * Zero external dependencies. 100% offline integer-cent execution under CSP connect-src 'none'.
 */

import {
  CATEGORIES,
  CATEGORY_LABELS,
  formatCents,
  parseCurrencyToCents,
  runReconciliation,
  validateLicenseKey,
  SAMPLE_LANDLORD_QBO_CSV,
  SAMPLE_LANDLORD_CONFIG,
  SAMPLE_LANDLORD_TENANTS,
  SAMPLE_TENANT_BILL_CSV,
  SAMPLE_TENANT_AUDIT_CONFIG,
} from './core/engine.js';

import {
  generateAuditWorkbook,
  generateTenantStatementHtml,
  generateTenantDisputeLetterHtml,
} from './core/xlsx_writer.js';

// Live Polar.sh checkout links (ClearDesk Tools — Approved & Verified 2026-12-08)
const POLAR_TENANT_CHECKOUT = 'https://buy.polar.sh/polar_cl_uVauzIvzQ2wkdOhbCHHQNKMBrD5TEaoJSgBR20VGYiv';
const POLAR_LANDLORD_CHECKOUT = 'https://buy.polar.sh/polar_cl_iBsFFuDrXzEWepwvbzbOjlFtPEXjHdA3abwJE38Xpdg';
const LICENSE_STORAGE_KEY = 'camtrueup_license_v1';

// ---------------------------------------------------------------------------
// Application State
// ---------------------------------------------------------------------------

const state = {
  mode: 'landlord',
  ledgerText: SAMPLE_LANDLORD_QBO_CSV,
  filename: 'oakridge_qbo_pnl_by_class_2026.csv',
  overrides: {},
  glFilter: 'all',
  selectedTenantIdx: 0,
  lastResult: null,
  license: loadSavedLicense(),
};

function loadSavedLicense() {
  try {
    const raw = window.localStorage.getItem(LICENSE_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    if (!parsed || !parsed.key) return null;
    const check = validateLicenseKey(parsed.key);
    return check.valid ? { key: parsed.key, ...check } : null;
  } catch {
    return null;
  }
}

function saveLicense(key, check) {
  try {
    window.localStorage.setItem(LICENSE_STORAGE_KEY, JSON.stringify({ key }));
  } catch {
    // ignore storage quota errors
  }
  state.license = { key, ...check };
}

function clearSavedLicense() {
  try {
    window.localStorage.removeItem(LICENSE_STORAGE_KEY);
  } catch {
    // ignore
  }
  state.license = null;
}

// ---------------------------------------------------------------------------
// DOM References
// ---------------------------------------------------------------------------

const dom = {
  btnModeLandlord: document.getElementById('btnModeLandlord'),
  btnModeTenant: document.getElementById('btnModeTenant'),
  btnLoadSample: document.getElementById('btnLoadSample'),

  csvDropzone: document.getElementById('csvDropzone'),
  btnPickCsv: document.getElementById('btnPickCsv'),
  csvFileInput: document.getElementById('csvFileInput'),
  ledgerTextarea: document.getElementById('ledgerTextarea'),
  formatMetaText: document.getElementById('formatMetaText'),
  btnApplyLedger: document.getElementById('btnApplyLedger'),

  inputPropertyName: document.getElementById('inputPropertyName'),
  inputYear: document.getElementById('inputYear'),
  inputGLA: document.getElementById('inputGLA'),
  inputActualOcc: document.getElementById('inputActualOcc'),
  inputTargetOcc: document.getElementById('inputTargetOcc'),
  inputAdminCap: document.getElementById('inputAdminCap'),
  inputActiveCapFilter: document.getElementById('inputActiveCapFilter'),
  inputOverrideCapRate: document.getElementById('inputOverrideCapRate'),

  tenantControlsWrap: document.getElementById('tenantControlsWrap'),
  tInputName: document.getElementById('tInputName'),
  tInputSuite: document.getElementById('tInputSuite'),
  tInputRSF: document.getElementById('tInputRSF'),
  tInputClaimedDenom: document.getElementById('tInputClaimedDenom'),
  tInputBilledTotal: document.getElementById('tInputBilledTotal'),
  tInputEstPaid: document.getElementById('tInputEstPaid'),
  tInputCapType: document.getElementById('tInputCapType'),
  tInputCapRate: document.getElementById('tInputCapRate'),
  tInputPriorPsf: document.getElementById('tInputPriorPsf'),
  tCheckFixedGrossUp: document.getElementById('tCheckFixedGrossUp'),
  tCheckUnallocBilled: document.getElementById('tCheckUnallocBilled'),

  kpiGross: document.getElementById('kpiGross'),
  kpiGrossSub: document.getElementById('kpiGrossSub'),
  kpiExcluded: document.getElementById('kpiExcluded'),
  kpiExcludedSub: document.getElementById('kpiExcludedSub'),
  kpiGrossUp: document.getElementById('kpiGrossUp'),
  kpiGrossUpSub: document.getElementById('kpiGrossUpSub'),
  kpiPool: document.getElementById('kpiPool'),
  kpiPoolSub: document.getElementById('kpiPoolSub'),
  kpiHeadlineLabel: document.getElementById('kpiHeadlineLabel'),
  kpiHeadlineValue: document.getElementById('kpiHeadlineValue'),
  kpiHeadlineSub: document.getElementById('kpiHeadlineSub'),

  flagsCountLabel: document.getElementById('flagsCountLabel'),
  flagsListContainer: document.getElementById('flagsListContainer'),
  glTableBody: document.getElementById('glTableBody'),

  matrixPanelTitle: document.getElementById('matrixPanelTitle'),
  matrixSummaryMeta: document.getElementById('matrixSummaryMeta'),
  matrixLastColHeader: document.getElementById('matrixLastColHeader'),
  tenantTableBody: document.getElementById('tenantTableBody'),
  previewTitle: document.getElementById('previewTitle'),
  previewStatsGrid: document.getElementById('previewStatsGrid'),
  btnPrintFreePreview: document.getElementById('btnPrintFreePreview'),

  exportStatusTitle: document.getElementById('exportStatusTitle'),
  exportStatusNote: document.getElementById('exportStatusNote'),
  btnDownloadXlsx: document.getElementById('btnDownloadXlsx'),
  btnExportLetter: document.getElementById('btnExportLetter'),
  btnOpenActivation: document.getElementById('btnOpenActivation'),

  btnPricingTenant: document.getElementById('btnPricingTenant'),
  btnPricingLandlord: document.getElementById('btnPricingLandlord'),

  licenseModal: document.getElementById('licenseModal'),
  btnCloseModal: document.getElementById('btnCloseModal'),
  modalCopyText: document.getElementById('modalCopyText'),
  modalCheckoutLinks: document.getElementById('modalCheckoutLinks'),
  licenseForm: document.getElementById('licenseForm'),
  licenseKeyInput: document.getElementById('licenseKeyInput'),
  licenseFeedback: document.getElementById('licenseFeedback'),

  capDetailText: document.getElementById('capDetailText'),
};

// ---------------------------------------------------------------------------
// Safe DOM Helpers
// ---------------------------------------------------------------------------

function el(tag, className, textContent) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (textContent !== undefined && textContent !== null) node.textContent = String(textContent);
  return node;
}

function sanitizeFilename(name) {
  return String(name || 'CAMTrueUp')
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 48) || 'CAMTrueUp';
}

// ---------------------------------------------------------------------------
// Mode Loading & Parameter Sync
// ---------------------------------------------------------------------------

function loadModePreset(mode) {
  state.mode = mode === 'tenant' ? 'tenant' : 'landlord';
  state.overrides = {};
  state.selectedTenantIdx = 0;
  state.glFilter = 'all';
  updateFilterButtons();

  dom.btnModeLandlord.classList.toggle('is-active', state.mode === 'landlord');
  dom.btnModeTenant.classList.toggle('is-active', state.mode === 'tenant');

  if (state.mode === 'landlord') {
    state.ledgerText = SAMPLE_LANDLORD_QBO_CSV;
    state.filename = 'oakridge_qbo_pnl_by_class_2026.csv';
    dom.ledgerTextarea.value = SAMPLE_LANDLORD_QBO_CSV;
    dom.inputPropertyName.value = SAMPLE_LANDLORD_CONFIG.propertyName;
    dom.inputYear.value = String(SAMPLE_LANDLORD_CONFIG.reconciliationYear);
    dom.inputGLA.value = String(SAMPLE_LANDLORD_CONFIG.buildingTotalGLA);
    dom.inputActualOcc.value = String(SAMPLE_LANDLORD_CONFIG.actualOccupancyPct);
    dom.inputTargetOcc.value = String(SAMPLE_LANDLORD_CONFIG.targetOccupancyPct);
    dom.inputAdminCap.value = String(SAMPLE_LANDLORD_CONFIG.adminFeeCapPct);
    dom.inputActiveCapFilter.value = 'portfolio';
    dom.tenantControlsWrap.hidden = true;
  } else {
    state.ledgerText = SAMPLE_TENANT_BILL_CSV;
    state.filename = 'harbor_dental_landlord_bill_2026.csv';
    dom.ledgerTextarea.value = SAMPLE_TENANT_BILL_CSV;
    dom.inputPropertyName.value = SAMPLE_TENANT_AUDIT_CONFIG.propertyName;
    dom.inputYear.value = String(SAMPLE_TENANT_AUDIT_CONFIG.reconciliationYear);
    dom.inputGLA.value = String(SAMPLE_TENANT_AUDIT_CONFIG.buildingTotalGLA);
    dom.inputActualOcc.value = String(SAMPLE_TENANT_AUDIT_CONFIG.actualOccupancyPct);
    dom.inputTargetOcc.value = String(SAMPLE_TENANT_AUDIT_CONFIG.targetOccupancyPct);
    dom.inputAdminCap.value = String(SAMPLE_TENANT_AUDIT_CONFIG.adminFeeCapPct);
    dom.inputActiveCapFilter.value = 'portfolio';
    dom.tenantControlsWrap.hidden = false;

    const t = SAMPLE_TENANT_AUDIT_CONFIG.tenants[0];
    dom.tInputName.value = t.tenantName;
    dom.tInputSuite.value = t.suite;
    dom.tInputRSF.value = String(t.rsf);
    dom.tInputClaimedDenom.value = String(t.claimedDenominatorRSF);
    dom.tInputBilledTotal.value = (t.landlordBilledTotalCents / 100).toFixed(2);
    dom.tInputEstPaid.value = (t.estimatedPaidCents / 100).toFixed(2);
    dom.tInputCapType.value = t.capType;
    dom.tInputCapRate.value = String(t.capRatePct);
    dom.tInputPriorPsf.value = (t.priorYearControllablePerSqFtCents / 100).toFixed(2);
    dom.tCheckFixedGrossUp.checked = Boolean(SAMPLE_TENANT_AUDIT_CONFIG.landlordAppliedFixedGrossUp);
    dom.tCheckUnallocBilled.checked = false;
  }

  recomputeAndRender();
}

function buildActiveTenants() {
  if (state.mode === 'tenant') {
    const priorPsfCents = parseCurrencyToCents(dom.tInputPriorPsf.value);
    const billedCents = parseCurrencyToCents(dom.tInputBilledTotal.value);
    const estPaidCents = parseCurrencyToCents(dom.tInputEstPaid.value);
    return [
      {
        tenantName: dom.tInputName.value.trim() || 'Tenant Suite',
        suite: dom.tInputSuite.value.trim() || 'Suite 104',
        rsf: Math.max(1, Number(dom.tInputRSF.value || 4200)),
        claimedDenominatorRSF: Math.max(1, Number(dom.tInputClaimedDenom.value || dom.inputGLA.value || 42000)),
        leaseStart: `${Number(dom.inputYear.value || 2026)}-01-01`,
        leaseEnd: `${Number(dom.inputYear.value || 2026)}-12-31`,
        capType: dom.tInputCapType.value,
        capRatePct: Math.max(0, Number(dom.tInputCapRate.value || 0)),
        priorYearControllablePerSqFtCents: priorPsfCents,
        leaseStructure: 'nnn',
        estimatedPaidCents: estPaidCents,
        landlordBilledTotalCents: billedCents,
        landlordIncludedUnallocated: dom.tCheckUnallocBilled.checked,
      },
    ];
  }

  const overrideCap = dom.inputActiveCapFilter.value;
  const overrideRate = Math.max(0, Number(dom.inputOverrideCapRate.value || 5));
  return SAMPLE_LANDLORD_TENANTS.map((t) => {
    if (overrideCap === 'portfolio') return { ...t };
    return {
      ...t,
      capType: overrideCap,
      capRatePct: overrideCap === 'none' ? 0 : overrideRate,
      priorYearControllablePerSqFtCents: t.priorYearControllablePerSqFtCents ?? t.baseYearControllablePerSqFtCents ?? 120,
    };
  });
}

function recomputeAndRender() {
  const result = runReconciliation({
    ledgerText: state.ledgerText,
    filename: state.filename,
    mode: state.mode,
    propertyName: dom.inputPropertyName.value.trim() || 'Commercial Property',
    reconciliationYear: Math.max(2000, Number(dom.inputYear.value || 2026)),
    buildingTotalGLA: Math.max(1, Number(dom.inputGLA.value || 42000)),
    actualOccupancyPct: Math.max(1, Math.min(100, Number(dom.inputActualOcc.value || 100))),
    targetOccupancyPct: Math.max(0, Math.min(100, Number(dom.inputTargetOcc.value || 95))),
    adminFeeCapPct: Math.max(0, Number(dom.inputAdminCap.value || 0)),
    landlordAppliedFixedGrossUp: state.mode === 'tenant' ? dom.tCheckFixedGrossUp.checked : false,
    landlordGrossUpTargetPct: Number(dom.inputTargetOcc.value || 95),
    tenants: buildActiveTenants(),
    overrides: state.overrides,
  });

  state.lastResult = result;
  if (state.selectedTenantIdx >= result.tenantRows.length) {
    state.selectedTenantIdx = 0;
  }

  renderFormatMeta(result);
  renderKpiBar(result);
  renderFlags(result);
  renderGlTable(result);
  renderTenantMatrix(result);
  renderStatementPreview(result);
  renderExportBar();
}

// ---------------------------------------------------------------------------
// Renderers
// ---------------------------------------------------------------------------

function renderFormatMeta(result) {
  const preamble = result.preambleText && result.preambleText.length ? ` · ${result.preambleText[0]}` : '';
  dom.formatMetaText.textContent = `Format: ${result.format} · ${result.lines.length} expense rows${preamble}`;
}

function renderKpiBar(result) {
  const excludedTotal = result.unallocatedQboCents + result.excludedCapExCents + result.excludedManualCents;
  const flaggedCount = result.lines.filter((l) => l.isRedFlag || l.isExcluded).length;

  dom.kpiGross.textContent = formatCents(result.grossLedgerTotalCents);
  dom.kpiGrossSub.textContent = `${result.lines.length} parsed GL rows`;

  dom.kpiExcluded.textContent = formatCents(excludedTotal);
  dom.kpiExcludedSub.textContent = `${flaggedCount} excluded / unallocated row(s)`;

  dom.kpiGrossUp.textContent = `+${formatCents(result.grossUpDeltaCents)}`;
  dom.kpiGrossUpSub.textContent = `${result.actualOccupancyPct}% to ${result.targetOccupancyPct}% variable only`;

  dom.kpiPool.textContent = formatCents(result.totalRecoverablePoolCents);
  dom.kpiPoolSub.textContent = `Admin cap ${result.adminFeeCapPct}% (${formatCents(result.adminFeeAllowedCents)} allowed)`;

  if (state.mode === 'tenant') {
    const t = result.tenantRows[0];
    dom.kpiHeadlineLabel.textContent = 'Disputable Overcharge Caught';
    dom.kpiHeadlineValue.textContent = formatCents(t ? t.disputableOverchargeCents : 0);
    dom.kpiHeadlineSub.textContent = t
      ? `Billed ${formatCents(t.landlordBilledTotalCents ?? 0)} vs. Audited ${formatCents(t.finalTenantObligationCents)}`
      : 'No tenant configured';
  } else {
    dom.kpiHeadlineLabel.textContent = 'Net Portfolio True-Up Due';
    dom.kpiHeadlineValue.textContent = formatCents(result.totalNetTrueUpCents, { accountingParens: true });
    dom.kpiHeadlineSub.textContent = `${result.tenantRows.length} tenants · ${formatCents(result.totalCapSavingsCents)} cap savings`;
  }
}

function renderFlags(result) {
  const items = [];
  if (state.mode === 'tenant' && result.tenantRows[0] && result.tenantRows[0].overchargeReasons.length) {
    for (const r of result.tenantRows[0].overchargeReasons) {
      items.push({
        title: r.title,
        amountCents: r.amountCents,
        detail: r.detail,
        critical: true,
      });
    }
  }
  for (const f of result.auditFlags) {
    items.push({
      title: f.code.replace(/_/g, ' '),
      amountCents: f.amountCents,
      detail: f.message,
      critical: f.severity === 'CRITICAL' || f.severity === 'HIGH',
    });
  }

  dom.flagsCountLabel.textContent = `${items.length} audit finding(s)`;
  dom.flagsListContainer.innerHTML = '';

  if (!items.length) {
    const empty = el('p', 'flag-detail', 'No red flags or exclusions detected in the current ledger configuration.');
    dom.flagsListContainer.appendChild(empty);
    return;
  }

  for (const item of items) {
    const card = el('div', `flag-item${item.critical ? ' is-critical' : ''}`);
    const top = el('div', 'flag-top');
    top.appendChild(el('span', 'flag-title', item.title));
    top.appendChild(el('span', 'flag-amount', formatCents(item.amountCents)));
    card.appendChild(top);
    card.appendChild(el('p', 'flag-detail', item.detail));
    dom.flagsListContainer.appendChild(card);
  }
}

function renderGlTable(result) {
  dom.glTableBody.innerHTML = '';

  const filtered = result.lines.filter((l) => {
    if (state.glFilter === 'flagged') return l.isRedFlag;
    if (state.glFilter === 'excluded') return l.isExcluded;
    return true;
  });

  if (!filtered.length) {
    const tr = document.createElement('tr');
    const td = el('td', '', 'No ledger lines match this filter.');
    td.colSpan = 7;
    tr.appendChild(td);
    dom.glTableBody.appendChild(tr);
    return;
  }

  for (const line of filtered) {
    const tr = document.createElement('tr');
    if (line.isRedFlag) tr.classList.add('is-flagged');
    if (line.isExcluded) tr.classList.add('is-excluded');

    tr.appendChild(el('td', 'num', line.id));

    const acctTd = el('td', 'acct-cell');
    const title = line.accountCode ? `${line.accountCode} ${line.account}` : line.account;
    acctTd.appendChild(el('div', '', title));
    if (line.redFlagReason || line.description) {
      const sub = el('div', 'format-meta', line.redFlagReason || line.description);
      acctTd.appendChild(sub);
    }
    tr.appendChild(acctTd);

    tr.appendChild(el('td', '', line.className || 'Building Pool'));
    tr.appendChild(el('td', 'num', formatCents(line.amountCents)));

    const catTd = document.createElement('td');
    const select = document.createElement('select');
    select.className = 'cat-select';
    select.setAttribute('aria-label', `Category for ${line.account}`);
    for (const key of Object.values(CATEGORIES)) {
      const opt = document.createElement('option');
      opt.value = key;
      opt.textContent = CATEGORY_LABELS[key];
      if (line.effectiveCategory === key) opt.selected = true;
      select.appendChild(opt);
    }
    select.addEventListener('change', () => {
      const prev = state.overrides[line.id] || {};
      const nextCat = select.value;
      state.overrides[line.id] = {
        ...prev,
        category: nextCat,
        excludeLine: nextCat === CATEGORIES.SUSPECTED_CAPEX_EXCLUDED,
      };
      recomputeAndRender();
    });
    catTd.appendChild(select);
    tr.appendChild(catTd);

    const statusTd = document.createElement('td');
    const statusLabel = line.auditStatus.replace(/_/g, ' ');
    statusTd.appendChild(el('span', `status-text${line.isRedFlag ? ' is-flag' : ''}`, statusLabel));
    tr.appendChild(statusTd);

    const actionTd = document.createElement('td');
    const toggleBtn = el(
      'button',
      `row-toggle-btn${line.isExcluded ? ' is-excluded' : ''}`,
      line.isExcluded ? 'Include Row' : 'Exclude Row'
    );
    toggleBtn.type = 'button';
    toggleBtn.addEventListener('click', () => {
      const prev = state.overrides[line.id] || {};
      const nowInclude = line.isExcluded;
      state.overrides[line.id] = {
        ...prev,
        excludeLine: !nowInclude,
        includeUnallocated: line.isUnallocatedQbo ? nowInclude : prev.includeUnallocated,
      };
      recomputeAndRender();
    });
    actionTd.appendChild(toggleBtn);
    tr.appendChild(actionTd);

    dom.glTableBody.appendChild(tr);
  }
}

function renderTenantMatrix(result) {
  dom.tenantTableBody.innerHTML = '';
  const isTenantMode = state.mode === 'tenant';

  dom.matrixPanelTitle.textContent = isTenantMode
    ? '5. Tenant Audit Summary vs. Landlord Invoice'
    : '5. Tenant True-Up Matrix (6-Tenant Building Roll)';
  dom.matrixLastColHeader.textContent = isTenantMode ? 'Overcharge Caught' : 'Net True-Up';
  dom.matrixSummaryMeta.textContent = `${result.totalLeasedRSF.toLocaleString()} Leased / ${result.buildingTotalGLA.toLocaleString()} GLA (${result.vacantRSF.toLocaleString()} Vacant)`;

  result.tenantRows.forEach((row, idx) => {
    const tr = document.createElement('tr');
    if (idx === state.selectedTenantIdx) tr.classList.add('is-flagged');

    tr.appendChild(el('td', '', row.tenantName));
    tr.appendChild(el('td', '', row.suite));
    tr.appendChild(el('td', 'num', row.rsf.toLocaleString()));
    tr.appendChild(el('td', 'num', `${row.proRataPct.toFixed(2)}%`));
    tr.appendChild(el('td', 'num', `${row.activeDays}/${row.daysInYear}d`));
    tr.appendChild(el('td', 'num', formatCents(row.capSavingsCents)));
    tr.appendChild(el('td', 'num', formatCents(row.finalTenantObligationCents)));
    tr.appendChild(el('td', 'num', formatCents(row.estimatedPaidCents)));

    const lastVal = isTenantMode
      ? formatCents(row.disputableOverchargeCents)
      : formatCents(row.netTrueUpCents, { accountingParens: true });
    const lastTd = el('td', 'num status-text', lastVal);
    if (isTenantMode && row.disputableOverchargeCents > 0) {
      lastTd.classList.add('is-flag');
    }
    tr.appendChild(lastTd);

    const previewTd = document.createElement('td');
    const previewBtn = el('button', 'row-toggle-btn', idx === state.selectedTenantIdx ? 'Active Preview' : 'Preview');
    previewBtn.type = 'button';
    previewBtn.addEventListener('click', () => {
      state.selectedTenantIdx = idx;
      renderTenantMatrix(state.lastResult);
      renderStatementPreview(state.lastResult);
    });
    previewTd.appendChild(previewBtn);
    tr.appendChild(previewTd);

    dom.tenantTableBody.appendChild(tr);
  });
}

function renderStatementPreview(result) {
  const row = result.tenantRows[state.selectedTenantIdx] || result.tenantRows[0];
  dom.previewStatsGrid.innerHTML = '';
  if (!row) return;

  dom.previewTitle.textContent = `Free Single-Tenant Preview: ${row.tenantName} (${row.suite})`;

  const stats = state.mode === 'tenant'
    ? [
        { label: 'Landlord Billed Total', val: formatCents(row.landlordBilledTotalCents ?? 0) },
        { label: 'Audited Obligation', val: formatCents(row.finalTenantObligationCents) },
        { label: 'Disputable Overcharge', val: formatCents(row.disputableOverchargeCents) },
        { label: 'True Pro-Rata vs. Billed', val: `${row.proRataPct.toFixed(2)}% vs. ${row.billedProRataPct.toFixed(2)}%` },
      ]
    : [
        { label: 'Fixed + Variable Share', val: formatCents(row.fixedShareCents + row.variableShareCents) },
        { label: 'Controllable After Cap', val: formatCents(row.cappedControllableShareCents) },
        { label: 'Final Obligation', val: formatCents(row.finalTenantObligationCents) },
        { label: 'Net True-Up / (Credit)', val: formatCents(row.netTrueUpCents, { accountingParens: true }) },
      ];

  for (const s of stats) {
    const box = el('div', 'statement-stat');
    box.appendChild(el('div', 'statement-stat-label', s.label));
    box.appendChild(el('div', 'statement-stat-val', s.val));
    dom.previewStatsGrid.appendChild(box);
  }
}

function renderExportBar() {
  if (state.license && state.license.valid) {
    dom.exportStatusTitle.textContent = `Licensed: ${state.license.planName}`;
    dom.exportStatusNote.textContent = 'Full 4-tab 62-formula .xlsx export and printable dispute letters / batch statements are active offline.';
    dom.btnOpenActivation.textContent = 'Manage License';
  } else {
    dom.exportStatusTitle.textContent = 'Free Audit Proof Complete. Activate Full Exports.';
    dom.exportStatusNote.textContent = 'Export the 4-tab 62-formula Excel workbook and formal dispute letter or batch statements with a one-time pass.';
    dom.btnOpenActivation.textContent = 'Activate Pass ($49 / $79)';
  }
}

function updateFilterButtons() {
  document.querySelectorAll('[data-gl-filter]').forEach((btn) => {
    btn.classList.toggle('is-active', btn.dataset.glFilter === state.glFilter);
  });
}

// ---------------------------------------------------------------------------
// Exports & Printable Windows
// ---------------------------------------------------------------------------

function openHtmlInWindow(html) {
  const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const win = window.open(url, '_blank', 'noopener');
  if (!win) {
    const a = document.createElement('a');
    a.href = url;
    a.download = 'CAMTrueUp_Statement.html';
    document.body.appendChild(a);
    a.click();
    a.remove();
  }
  window.setTimeout(() => URL.revokeObjectURL(url), 10000);
}

function handleFreeSinglePreview() {
  if (!state.lastResult) return;
  const row = state.lastResult.tenantRows[state.selectedTenantIdx] || state.lastResult.tenantRows[0];
  if (!row) return;
  const html = generateTenantStatementHtml(state.lastResult, row);
  openHtmlInWindow(html);
}

function handleDownloadXlsx() {
  if (!state.lastResult) return;
  if (!state.license || !state.license.valid) {
    openLicenseModal('xlsx');
    return;
  }
  const bytes = generateAuditWorkbook(state.lastResult, {
    propertyName: state.lastResult.propertyName,
  });
  const blob = new Blob([bytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `CAMTrueUp_${sanitizeFilename(state.lastResult.propertyName)}_${state.lastResult.reconciliationYear}.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 5000);
}

function handlePrintBatchOrDispute() {
  if (!state.lastResult) return;
  if (!state.license || !state.license.valid) {
    openLicenseModal('letter');
    return;
  }
  if (state.mode === 'tenant') {
    const row = state.lastResult.tenantRows[0];
    if (!row) return;
    openHtmlInWindow(generateTenantDisputeLetterHtml(state.lastResult, row));
    return;
  }
  const batchHtml = state.lastResult.tenantRows
    .map((row) => generateTenantStatementHtml(state.lastResult, row))
    .join('\n<div style="page-break-after:always;"></div>\n');
  openHtmlInWindow(batchHtml);
}

// ---------------------------------------------------------------------------
// License Modal
// ---------------------------------------------------------------------------

function openLicenseModal(reason = 'activate') {
  dom.modalCheckoutLinks.innerHTML = '';
  dom.licenseFeedback.textContent = '';
  dom.licenseFeedback.classList.remove('is-ok');

  if (reason === 'xlsx') {
    dom.modalCopyText.textContent = 'Activate a one-time Tenant Audit Pass ($49) or Landlord Building Pass ($79) to download the 4-tab 62-formula Excel workbook.';
  } else if (reason === 'letter') {
    dom.modalCopyText.textContent = 'Activate a one-time pass to generate the printable Formal Tenant Dispute Objection Letter or batch Tenant Reconciliation Statements.';
  } else {
    dom.modalCopyText.textContent = 'Activate a one-time Tenant Audit Pass ($49) or Landlord Building Pass ($79) for unlimited offline Excel workbooks and batch documents.';
  }

  if (POLAR_TENANT_CHECKOUT) {
    const a = el('a', 'ui-btn ui-btn-dark', 'Buy Tenant Audit Pass ($49)');
    a.href = POLAR_TENANT_CHECKOUT;
    a.target = '_blank';
    a.rel = 'noopener noreferrer';
    dom.modalCheckoutLinks.appendChild(a);
  }
  if (POLAR_LANDLORD_CHECKOUT) {
    const a = el('a', 'ui-btn ui-btn-accent', 'Buy Landlord Building Pass ($79)');
    a.href = POLAR_LANDLORD_CHECKOUT;
    a.target = '_blank';
    a.rel = 'noopener noreferrer';
    dom.modalCheckoutLinks.appendChild(a);
  }
  if (!POLAR_TENANT_CHECKOUT && !POLAR_LANDLORD_CHECKOUT) {
    const mailLink = el('a', 'ui-btn ui-btn-dark', 'Request Pass via pureporestudio@gmail.com');
    mailLink.href = 'mailto:pureporestudio@gmail.com?subject=CAMTrueUp%20License%20Pass';
    dom.modalCheckoutLinks.appendChild(mailLink);
  }

  if (state.license && state.license.valid) {
    dom.licenseKeyInput.value = state.license.key;
    dom.licenseFeedback.textContent = `Active: ${state.license.planName}`;
    dom.licenseFeedback.classList.add('is-ok');

    const clearBtn = el('button', 'ui-btn', 'Clear Active Key');
    clearBtn.type = 'button';
    clearBtn.addEventListener('click', () => {
      clearSavedLicense();
      dom.licenseKeyInput.value = '';
      dom.licenseFeedback.textContent = 'License cleared from local browser storage.';
      dom.licenseFeedback.classList.remove('is-ok');
      renderExportBar();
    });
    dom.modalCheckoutLinks.appendChild(clearBtn);
  }

  dom.licenseModal.hidden = false;
  dom.licenseKeyInput.focus();
}

function closeLicenseModal() {
  dom.licenseModal.hidden = true;
}

// ---------------------------------------------------------------------------
// File Drop & Input Event Wiring
// ---------------------------------------------------------------------------

function readSelectedFile(file) {
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    const text = String(reader.result || '');
    state.ledgerText = text;
    state.filename = file.name || 'uploaded_ledger.csv';
    state.overrides = {};
    dom.ledgerTextarea.value = text;
    recomputeAndRender();
  };
  reader.readAsText(file);
}

function wireEvents() {
  dom.btnModeLandlord.addEventListener('click', () => loadModePreset('landlord'));
  dom.btnModeTenant.addEventListener('click', () => loadModePreset('tenant'));
  dom.btnLoadSample.addEventListener('click', () => loadModePreset(state.mode));

  dom.btnPickCsv.addEventListener('click', (e) => {
    e.stopPropagation();
    dom.csvFileInput.click();
  });

  dom.csvDropzone.addEventListener('click', () => dom.csvFileInput.click());
  dom.csvDropzone.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      dom.csvFileInput.click();
    }
  });

  dom.csvFileInput.addEventListener('change', () => {
    const file = dom.csvFileInput.files && dom.csvFileInput.files[0];
    readSelectedFile(file);
    dom.csvFileInput.value = '';
  });

  dom.csvDropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dom.csvDropzone.classList.add('is-dragover');
  });
  dom.csvDropzone.addEventListener('dragleave', () => {
    dom.csvDropzone.classList.remove('is-dragover');
  });
  dom.csvDropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    dom.csvDropzone.classList.remove('is-dragover');
    const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    readSelectedFile(file);
  });

  dom.btnApplyLedger.addEventListener('click', () => {
    state.ledgerText = dom.ledgerTextarea.value;
    state.filename = 'pasted_ledger.csv';
    state.overrides = {};
    recomputeAndRender();
  });

  const liveInputs = [
    dom.inputPropertyName,
    dom.inputYear,
    dom.inputGLA,
    dom.inputActualOcc,
    dom.inputTargetOcc,
    dom.inputAdminCap,
    dom.inputActiveCapFilter,
    dom.inputOverrideCapRate,
    dom.tInputName,
    dom.tInputSuite,
    dom.tInputRSF,
    dom.tInputClaimedDenom,
    dom.tInputBilledTotal,
    dom.tInputEstPaid,
    dom.tInputCapType,
    dom.tInputCapRate,
    dom.tInputPriorPsf,
    dom.tCheckFixedGrossUp,
    dom.tCheckUnallocBilled,
  ];

  for (const input of liveInputs) {
    input.addEventListener('input', recomputeAndRender);
    input.addEventListener('change', recomputeAndRender);
  }

  document.querySelectorAll('[data-gl-filter]').forEach((btn) => {
    btn.addEventListener('click', () => {
      state.glFilter = btn.dataset.glFilter || 'all';
      updateFilterButtons();
      if (state.lastResult) renderGlTable(state.lastResult);
    });
  });

  dom.btnPrintFreePreview.addEventListener('click', handleFreeSinglePreview);
  dom.btnDownloadXlsx.addEventListener('click', handleDownloadXlsx);
  dom.btnExportLetter.addEventListener('click', handlePrintBatchOrDispute);
  dom.btnOpenActivation.addEventListener('click', () => openLicenseModal('activate'));
  dom.btnPricingTenant.addEventListener('click', () => {
    openLicenseModal('activate');
    if (POLAR_TENANT_CHECKOUT) window.open(POLAR_TENANT_CHECKOUT, '_blank', 'noopener,noreferrer');
  });
  dom.btnPricingLandlord.addEventListener('click', () => {
    openLicenseModal('activate');
    if (POLAR_LANDLORD_CHECKOUT) window.open(POLAR_LANDLORD_CHECKOUT, '_blank', 'noopener,noreferrer');
  });

  dom.btnCloseModal.addEventListener('click', closeLicenseModal);
  dom.licenseModal.addEventListener('click', (e) => {
    if (e.target === dom.licenseModal) closeLicenseModal();
  });
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !dom.licenseModal.hidden) closeLicenseModal();
  });

  dom.licenseForm.addEventListener('submit', (e) => {
    e.preventDefault();
    const key = dom.licenseKeyInput.value.trim();
    const check = validateLicenseKey(key);
    dom.licenseFeedback.textContent = check.reason;
    if (check.valid) {
      dom.licenseFeedback.classList.add('is-ok');
      saveLicense(key, check);
      renderExportBar();
    } else {
      dom.licenseFeedback.classList.remove('is-ok');
    }
  });

  // Capabilities interactive index
  const capBtns = document.querySelectorAll('.cap-item-btn');
  capBtns.forEach((btn) => {
    const activate = () => {
      capBtns.forEach((b) => b.classList.remove('is-active'));
      btn.classList.add('is-active');
      if (dom.capDetailText && btn.dataset.capDesc) {
        dom.capDetailText.textContent = btn.dataset.capDesc;
      }
    };
    btn.addEventListener('mouseenter', activate);
    btn.addEventListener('focus', activate);
    btn.addEventListener('click', activate);
  });
}

// ---------------------------------------------------------------------------
// Hero Slow Crossfade & Scroll Motion
// ---------------------------------------------------------------------------

function initHeroCrossfade() {
  const slides = [...document.querySelectorAll('.hero-slide')];
  if (slides.length < 2) return;

  const reduced = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  if (reduced) return;

  let activeIdx = 0;
  let timerId = null;

  const advance = () => {
    slides[activeIdx].classList.remove('is-active');
    activeIdx = (activeIdx + 1) % slides.length;
    slides[activeIdx].classList.add('is-active');
  };

  const start = () => {
    if (timerId !== null) return;
    timerId = window.setInterval(advance, 5500);
  };

  const stop = () => {
    if (timerId !== null) {
      window.clearInterval(timerId);
      timerId = null;
    }
  };

  document.addEventListener('visibilitychange', () => {
    if (document.hidden) stop();
    else start();
  });

  start();
}

function initScrollReveals() {
  const els = [...document.querySelectorAll('.reveal-el')];
  if (!els.length) return;

  const reduced = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  if (reduced || typeof IntersectionObserver === 'undefined') {
    els.forEach((elNode) => elNode.classList.add('is-visible'));
    return;
  }

  for (const elNode of els) {
    const rect = elNode.getBoundingClientRect();
    if (rect.top < window.innerHeight * 0.95) {
      elNode.classList.add('is-visible');
    } else {
      elNode.classList.add('is-pending');
    }
  }

  const io = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (entry.isIntersecting) {
          entry.target.classList.remove('is-pending');
          entry.target.classList.add('is-visible');
          io.unobserve(entry.target);
        }
      }
    },
    { threshold: 0.08, rootMargin: '0px 0px -24px 0px' }
  );

  for (const elNode of els) {
    if (elNode.classList.contains('is-pending')) {
      io.observe(elNode);
    }
  }

  // Fallback sweep on scroll so instant scrollTo calls never leave elements pending
  const revealVisible = () => {
    for (const elNode of els) {
      if (!elNode.classList.contains('is-pending')) continue;
      const rect = elNode.getBoundingClientRect();
      if (rect.top <= window.innerHeight * 1.05) {
        elNode.classList.remove('is-pending');
        elNode.classList.add('is-visible');
        io.unobserve(elNode);
      }
    }
  };
  window.addEventListener('scroll', revealVisible, { passive: true });
}

// ---------------------------------------------------------------------------
// Boot
// ---------------------------------------------------------------------------

function init() {
  wireEvents();
  initHeroCrossfade();
  initScrollReveals();

  const params = new URLSearchParams(window.location.search);
  const demo = (params.get('demo') || '').toLowerCase();
  if (demo === 'tenant') {
    loadModePreset('tenant');
  } else {
    loadModePreset('landlord');
  }
  if (params.get('unlocked') === '1' || params.get('checkout_id')) {
    openLicenseModal('activate');
    dom.licenseFeedback.textContent = 'Payment confirmed via Polar.sh! Paste the CTU-TEN- or CTU-LLD- license key from your Polar receipt email above to unlock 62-formula Excel & batch exports.';
    dom.licenseFeedback.classList.add('is-ok');
  }
}

init();
