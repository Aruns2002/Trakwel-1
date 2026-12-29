/**
 * Standalone Trakwel Excel & Reports Dashboard Web App.
 * Runs directly on http://localhost:3000 — zero Chrome extension required.
 * - Zero fake/sample data.
 * - Supports .xlsx, .csv, .tsv, .json, saved Trakwel .html uploads, copy-paste tables,
 *   optional CORS-enabled URL fetch, and Microsoft Graph Excel Online OAuth PKCE sync.
 * - Full editable Excel Sheet View + Trakwel PO Wise Dashboard View.
 * - Strict XSS protection (no innerHTML) & Excel formula-injection protection.
 */

import {
  formatReportLabel,
  normalizeClientId,
  normalizeTenantId,
  parseCellMetric,
  sanitizeFilename,
  validateExcelUrl,
  validateReportUrl
} from './lib/security.js';
import {
  assignRowUids,
  classifyRowKind,
  parseHtmlTablesFromString,
  parseJsonReport
} from './lib/parser.js';
import { parseDelimitedText, parseXlsxBuffer } from './lib/xlsx-import.js';
import { buildXlsxBlob, colIndexToLetter } from './lib/xlsx-export.js';
import {
  computeDashboardMetrics,
  renderBarChart,
  renderBreakdownChart
} from './lib/charts.js';
import {
  buildAuthorizeUrl,
  exchangeCodeForToken,
  fetchMicrosoftProfile,
  generateOAuthState,
  generatePkcePair,
  refreshAccessToken,
  resolveWorkbookItem,
  syncReportToWorkbook
} from './lib/graph-client.js';

const STORAGE_KEY = 'trakwel_web_dashboard_v1';
const OAUTH_REDIRECT_URI = `${window.location.origin}/oauth-callback.html`;

const defaultStore = () => ({
  activeReportId: '',
  reports: {},         // { [id]: normalizedReport }
  recentOrder: [],     // string[]
  uidOverrides: {},    // { [id]: colName }
  msConfig: { clientId: '', tenantId: 'common' },
  msAuth: null,        // { accessToken, refreshToken, expiresAt, profile }
  excelLink: '',
  excelWorkbook: null, // { name, webUrl }
  excelLastSummary: null
});

const state = {
  store: loadStore(),
  view: 'dashboard',   // 'dashboard' | 'sheet'
  activeSheetIdx: 0,
  activeCell: { row: 0, col: 0 },
  search: '',
  sectionFilter: '',
  rowKindFilter: '',
  dynamicFilters: {},
  sort: { column: '', dir: 'asc' },
  page: 1,
  pageSize: 25,
  syncStatus: 'idle',
  excelError: '',
  refreshTimerId: null
};

const els = {
  tabDashboardBtn: document.getElementById('tabDashboardBtn'),
  tabSheetBtn: document.getElementById('tabSheetBtn'),
  statusPill: document.getElementById('statusPill'),
  statusLabel: document.getElementById('statusLabel'),
  lastUpdatedText: document.getElementById('lastUpdatedText'),
  syncNowBtn: document.getElementById('syncNowBtn'),
  disconnectBtn: document.getElementById('disconnectBtn'),
  noticeBanner: document.getElementById('noticeBanner'),
  noticeTitle: document.getElementById('noticeTitle'),
  noticeMessage: document.getElementById('noticeMessage'),
  dismissNoticeBtn: document.getElementById('dismissNoticeBtn'),
  dropZone: document.getElementById('dropZone'),
  fileInput: document.getElementById('fileInput'),
  togglePasteBtn: document.getElementById('togglePasteBtn'),
  toggleUrlBtn: document.getElementById('toggleUrlBtn'),
  pastePanel: document.getElementById('pastePanel'),
  pasteTextarea: document.getElementById('pasteTextarea'),
  pasteTitleInput: document.getElementById('pasteTitleInput'),
  importPasteBtn: document.getElementById('importPasteBtn'),
  loadUrlForm: document.getElementById('loadUrlForm'),
  reportUrlInput: document.getElementById('reportUrlInput'),
  loadUrlBtn: document.getElementById('loadUrlBtn'),
  savedReportsWrap: document.getElementById('savedReportsWrap'),
  savedReportsList: document.getElementById('savedReportsList'),
  connectExcelForm: document.getElementById('connectExcelForm'),
  excelUrlInput: document.getElementById('excelUrlInput'),
  connectExcelBtn: document.getElementById('connectExcelBtn'),
  excelStatusBadge: document.getElementById('excelStatusBadge'),
  toggleMsSettingsBtn: document.getElementById('toggleMsSettingsBtn'),
  msSettingsPanel: document.getElementById('msSettingsPanel'),
  msClientIdInput: document.getElementById('msClientIdInput'),
  msTenantIdInput: document.getElementById('msTenantIdInput'),
  redirectUriText: document.getElementById('redirectUriText'),
  copyRedirectBtn: document.getElementById('copyRedirectBtn'),
  excelMetaRow: document.getElementById('excelMetaRow'),
  excelAccountText: document.getElementById('excelAccountText'),
  excelWorkbookText: document.getElementById('excelWorkbookText'),
  excelLastSyncText: document.getElementById('excelLastSyncText'),
  emptyState: document.getElementById('emptyState'),
  emptyUploadBtn: document.getElementById('emptyUploadBtn'),
  emptyPasteBtn: document.getElementById('emptyPasteBtn'),
  reportWorkspace: document.getElementById('reportWorkspace'),
  dashboardView: document.getElementById('dashboardView'),
  sheetView: document.getElementById('sheetView'),
  reportMainTitle: document.getElementById('reportMainTitle'),
  reportDataTitle: document.getElementById('reportDataTitle'),
  exportPdfBtn: document.getElementById('exportPdfBtn'),
  exportExcelBtn: document.getElementById('exportExcelBtn'),
  filterForm: document.getElementById('filterForm'),
  searchInput: document.getElementById('searchInput'),
  clearSearchBtn: document.getElementById('clearSearchBtn'),
  sectionFilterSelect: document.getElementById('sectionFilterSelect'),
  rowKindFilterSelect: document.getElementById('rowKindFilterSelect'),
  uidColumnSelect: document.getElementById('uidColumnSelect'),
  dynamicFilterRow: document.getElementById('dynamicFilterRow'),
  resetFiltersBtn: document.getElementById('resetFiltersBtn'),
  kpiGrid: document.getElementById('kpiGrid'),
  columnBarChart: document.getElementById('columnBarChart'),
  breakdownChart: document.getElementById('breakdownChart'),
  sourceBadge: document.getElementById('sourceBadge'),
  rowsCountBadge: document.getElementById('rowsCountBadge'),
  sectionsContainer: document.getElementById('sectionsContainer'),
  pageSizeSelect: document.getElementById('pageSizeSelect'),
  prevPageBtn: document.getElementById('prevPageBtn'),
  nextPageBtn: document.getElementById('nextPageBtn'),
  pageInfoText: document.getElementById('pageInfoText'),
  sheetTabsBar: document.getElementById('sheetTabsBar'),
  addRowBtn: document.getElementById('addRowBtn'),
  addColBtn: document.getElementById('addColBtn'),
  sheetExportBtn: document.getElementById('sheetExportBtn'),
  activeCellRef: document.getElementById('activeCellRef'),
  formulaBarInput: document.getElementById('formulaBarInput'),
  excelGridWrap: document.getElementById('excelGridWrap')
};

function loadStore() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return defaultStore();
    return { ...defaultStore(), ...JSON.parse(raw) };
  } catch {
    return defaultStore();
  }
}

function saveStore() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state.store));
  } catch {
    showNotice('Storage full', 'Report is loaded in memory, but browser localStorage quota is full.', false);
  }
}

function showNotice(title, message, isError = false) {
  els.noticeTitle.textContent = title;
  els.noticeMessage.textContent = message;
  els.noticeBanner.classList.toggle('alert-error', isError);
  els.noticeBanner.classList.toggle('alert-warning', !isError);
  els.noticeBanner.classList.remove('hidden');
}

function hideNotice() {
  els.noticeBanner.classList.add('hidden');
}

function formatTime(iso) {
  if (!iso) return '—';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return '—';
  return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' });
}

function getActiveReport() {
  return state.store.reports[state.store.activeReportId] || null;
}

function setStatus(status, label) {
  state.syncStatus = status;
  els.statusPill.className = `status-pill status-${status}`;
  els.statusLabel.textContent = label;
}

function storeReport(report) {
  const id = report.url || `report_${Date.now()}`;
  state.store.reports[id] = report;
  state.store.activeReportId = id;
  state.store.recentOrder = [id, ...state.store.recentOrder.filter((x) => x !== id)].slice(0, 15);
  state.activeSheetIdx = 0;
  state.page = 1;
  state.dynamicFilters = {};
  state.sort = { column: '', dir: 'asc' };
  saveStore();
  setStatus('ok', 'Loaded');
  renderAll(true);
}

// ---------- File Upload, Paste & URL Import ----------

async function handleFileSelected(file) {
  if (!file) return;
  hideNotice();
  setStatus('syncing', 'Reading…');
  try {
    const lower = file.name.toLowerCase();
    let report;
    if (lower.endsWith('.xlsx') || lower.endsWith('.xlsm')) {
      const buf = await file.arrayBuffer();
      report = await parseXlsxBuffer(buf, file.name);
    } else if (lower.endsWith('.json')) {
      const text = await file.text();
      report = parseJsonReport(JSON.parse(text), `file://${file.name}`, file.name.replace(/\.json$/i, ''));
    } else if (lower.endsWith('.html') || lower.endsWith('.htm')) {
      const text = await file.text();
      report = parseHtmlTablesFromString(text, `file://${file.name}`);
    } else {
      const text = await file.text();
      report = parseDelimitedText(text, file.name.replace(/\.(csv|tsv|txt)$/i, ''));
    }

    if (!report.sections || report.sections.length === 0) {
      throw new Error('No tabular rows found in that file.');
    }
    storeReport(report);
    showNotice('Report loaded', `Loaded "${report.title}" with ${report.sections.reduce((s, x) => s + x.rows.length, 0)} rows across ${report.sections.length} sheet(s)/section(s).`, false);
  } catch (err) {
    setStatus('error', 'Error');
    showNotice('Import failed', err?.message || 'Could not read that file.', true);
  } finally {
    els.fileInput.value = '';
  }
}

function handlePasteImport() {
  hideNotice();
  try {
    const text = els.pasteTextarea.value;
    const title = els.pasteTitleInput.value.trim() || 'Pasted Report';
    const report = parseDelimitedText(text, title);
    storeReport(report);
    els.pastePanel.classList.add('hidden');
    els.pasteTextarea.value = '';
    showNotice('Imported', `Imported ${report.sections[0].rows.length} rows into "${report.title}".`, false);
  } catch (err) {
    showNotice('Paste error', err?.message || 'Could not parse pasted text.', true);
  }
}

async function handleUrlFetch(e) {
  e.preventDefault();
  hideNotice();
  const check = validateReportUrl(els.reportUrlInput.value);
  if (!check.ok) {
    showNotice('Invalid link', check.error, true);
    return;
  }
  setStatus('syncing', 'Fetching…');
  try {
    const res = await fetch(check.url, { method: 'GET', credentials: 'include' });
    if (res.status === 401 || res.status === 403) {
      throw new Error('Please log in to Trakwel or export the report from Trakwel as Excel/HTML and upload it here.');
    }
    const ct = (res.headers.get('content-type') || '').toLowerCase();
    const text = await res.text();
    const report = ct.includes('application/json') || /^[[{]/.test(text.trim())
      ? parseJsonReport(JSON.parse(text), check.url)
      : parseHtmlTablesFromString(text, check.url);
    if (!report.sections.length) {
      throw new Error('No tables found. Save/export the report from Trakwel and upload it directly above.');
    }
    storeReport(report);
  } catch (err) {
    setStatus('error', 'CORS blocked');
    showNotice(
      'Direct browser fetch blocked',
      `Because this is a standalone website (no extension or backend proxy), browsers block reading cookies from devapp.trakwel.com directly (${err?.message || 'CORS'}). Export the report using Trakwel's "EXPORT EXCEL" button and drop it into the Upload box above.`,
      false
    );
  }
}

// ---------- Microsoft Graph OAuth 2.0 PKCE Popup Flow ----------

function openOAuthPopup(authUrl, expectedState) {
  return new Promise((resolve, reject) => {
    const width = 520;
    const height = 650;
    const left = window.screenX + Math.max(0, (window.outerWidth - width) / 2);
    const top = window.screenY + Math.max(0, (window.outerHeight - height) / 2);
    const popup = window.open(authUrl, 'trakwel_ms_oauth', `width=${width},height=${height},left=${left},top=${top}`);
    if (!popup) {
      reject(new Error('Popup blocked by browser. Please allow popups for localhost:3000 and try again.'));
      return;
    }

    const timeout = setTimeout(() => cleanup(() => reject(new Error('Microsoft sign-in timed out.'))), 180_000);
    const poll = setInterval(() => {
      if (popup.closed) cleanup(() => reject(new Error('Microsoft sign-in window was closed.')));
    }, 500);

    function onMessage(event) {
      if (event.origin !== window.location.origin) return;
      if (event.data?.type !== 'TRAKWEL_MS_OAUTH_CALLBACK') return;
      const href = event.data.href;
      cleanup(() => {
        try {
          const parsed = new URL(href);
          const error = parsed.searchParams.get('error');
          if (error) return reject(new Error(parsed.searchParams.get('error_description') || error));
          if (parsed.searchParams.get('state') !== expectedState) return reject(new Error('OAuth state mismatch.'));
          const code = parsed.searchParams.get('code');
          if (!code) return reject(new Error('No authorization code returned.'));
          resolve(code);
        } catch (err) {
          reject(err);
        }
      });
    }

    function cleanup(done) {
      clearTimeout(timeout);
      clearInterval(poll);
      window.removeEventListener('message', onMessage);
      try { if (!popup.closed) popup.close(); } catch { /* ignore */ }
      done();
    }

    window.addEventListener('message', onMessage);
  });
}

async function getValidMsToken() {
  const { msAuth, msConfig } = state.store;
  if (!msAuth?.accessToken) throw new Error('Connect Excel Online first.');
  if (msAuth.expiresAt && Date.now() < msAuth.expiresAt) return msAuth.accessToken;
  const refreshed = await refreshAccessToken({
    clientId: msConfig.clientId,
    tenantId: msConfig.tenantId,
    refreshToken: msAuth.refreshToken
  });
  state.store.msAuth = { ...msAuth, ...refreshed };
  saveStore();
  return refreshed.accessToken;
}

async function handleConnectExcel(e) {
  e.preventDefault();
  hideNotice();
  const excelCheck = validateExcelUrl(els.excelUrlInput.value);
  if (!excelCheck.ok) {
    showNotice('Invalid Excel link', excelCheck.error, true);
    return;
  }
  const clientIdRaw = els.msClientIdInput.value.trim();
  if (!clientIdRaw) {
    els.msSettingsPanel.classList.remove('hidden');
    els.msClientIdInput.focus();
    showNotice('Client ID required', 'Enter your Microsoft Entra Application (client) ID under App settings, then click CONNECT.', false);
    return;
  }

  let clientId;
  let tenantId;
  try {
    clientId = normalizeClientId(clientIdRaw);
    tenantId = normalizeTenantId(els.msTenantIdInput.value.trim() || 'common');
  } catch (err) {
    showNotice('Invalid settings', err.message, true);
    return;
  }

  els.connectExcelBtn.disabled = true;
  setStatus('syncing', 'Connecting…');
  try {
    const pkce = await generatePkcePair();
    const oauthState = generateOAuthState();
    const authUrl = buildAuthorizeUrl({
      clientId,
      tenantId,
      redirectUri: OAUTH_REDIRECT_URI,
      codeChallenge: pkce.challenge,
      state: oauthState
    });
    const code = await openOAuthPopup(authUrl, oauthState);
    const tokens = await exchangeCodeForToken({
      clientId,
      tenantId,
      redirectUri: OAUTH_REDIRECT_URI,
      code,
      codeVerifier: pkce.verifier
    });
    const profile = await fetchMicrosoftProfile(tokens.accessToken);
    const workbook = await resolveWorkbookItem(tokens.accessToken, excelCheck.url);

    state.store.msConfig = { clientId, tenantId };
    state.store.msAuth = { ...tokens, profile };
    state.store.excelLink = excelCheck.url;
    state.store.excelWorkbook = { name: workbook.name, webUrl: workbook.webUrl };
    state.excelError = '';
    saveStore();

    await handleSyncExcelNow();
    startAutoSyncTimer();
  } catch (err) {
    state.excelError = err?.message || 'Excel connection failed.';
    setStatus('error', 'Excel Error');
    showNotice('Excel Online error', state.excelError, true);
    renderChrome();
  } finally {
    els.connectExcelBtn.disabled = false;
  }
}

async function handleSyncExcelNow() {
  const report = getActiveReport();
  if (!state.store.msAuth?.accessToken || !state.store.excelLink) {
    showNotice('Excel not connected', 'Paste your OneDrive/SharePoint Excel link and click CONNECT first.', false);
    return;
  }
  if (!report) {
    showNotice('No report loaded', 'Upload or paste a report before syncing to Excel Online.', false);
    return;
  }
  setStatus('syncing', 'Syncing Excel…');
  try {
    const accessToken = await getValidMsToken();
    const uidOverride = state.store.uidOverrides[state.store.activeReportId] || '';
    const summary = await syncReportToWorkbook({
      accessToken,
      excelUrl: state.store.excelLink,
      report,
      uidOverride
    });
    state.store.excelLastSummary = summary;
    state.excelError = '';
    saveStore();
    setStatus('ok', 'Synced');
    showNotice('Excel synced', `Tab "${summary.sheetName}": +${summary.added} added, ${summary.updated} updated, ${summary.unchanged} unchanged.`, false);
    renderChrome();
  } catch (err) {
    state.excelError = err?.message || 'Sync failed.';
    setStatus('error', 'Sync error');
    showNotice('Excel sync failed', state.excelError, true);
    renderChrome();
  }
}

function startAutoSyncTimer() {
  if (state.refreshTimerId) clearInterval(state.refreshTimerId);
  state.refreshTimerId = setInterval(() => {
    if (state.store.msAuth?.accessToken && state.store.excelLink && getActiveReport()) {
      handleSyncExcelNow();
    }
  }, 60_000);
}

// ---------- Rendering ----------

function renderChrome() {
  els.redirectUriText.textContent = OAUTH_REDIRECT_URI;
  const active = getActiveReport();
  els.lastUpdatedText.textContent = `Last updated: ${formatTime(active?.fetchedAt)}`;

  if (state.store.excelLink && document.activeElement !== els.excelUrlInput) {
    els.excelUrlInput.value = state.store.excelLink;
  }
  if (state.store.msConfig.clientId && document.activeElement !== els.msClientIdInput) {
    els.msClientIdInput.value = state.store.msConfig.clientId;
  }
  if (document.activeElement !== els.msTenantIdInput) {
    els.msTenantIdInput.value = state.store.msConfig.tenantId || 'common';
  }

  const connected = Boolean(state.store.msAuth?.accessToken);
  els.excelStatusBadge.textContent = state.excelError ? 'Sync error' : (connected ? 'Connected' : 'Not connected');
  els.excelStatusBadge.className = `mini-badge ${state.excelError ? 'badge-error' : (connected ? 'badge-success' : 'badge-neutral')}`;

  const showMeta = connected || state.store.excelWorkbook || state.excelError;
  els.excelMetaRow.classList.toggle('hidden', !showMeta);
  if (showMeta) {
    els.excelAccountText.textContent = state.store.msAuth?.profile?.email ? `Account: ${state.store.msAuth.profile.email}` : '';
    els.excelWorkbookText.textContent = state.store.excelWorkbook?.name ? `Workbook: ${state.store.excelWorkbook.name}` : '';
    if (state.excelError) {
      els.excelLastSyncText.textContent = `Error: ${state.excelError}`;
    } else if (state.store.excelLastSummary) {
      const s = state.store.excelLastSummary;
      els.excelLastSyncText.textContent = `Tab "${s.sheetName}": +${s.added} / ~${s.updated} (${formatTime(s.syncedAt)})`;
    } else {
      els.excelLastSyncText.textContent = '';
    }
  }

  // Saved reports chips
  const savedIds = state.store.recentOrder.filter((id) => Boolean(state.store.reports[id]));
  els.savedReportsWrap.classList.toggle('hidden', savedIds.length === 0);
  els.savedReportsList.replaceChildren();
  for (const id of savedIds) {
    const rep = state.store.reports[id];
    const chip = document.createElement('div');
    chip.className = `recent-chip${id === state.store.activeReportId ? ' active' : ''}`;
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'recent-chip-btn';
    btn.textContent = rep.title || formatReportLabel(id);
    btn.addEventListener('click', () => {
      state.store.activeReportId = id;
      state.activeSheetIdx = 0;
      state.page = 1;
      state.dynamicFilters = {};
      saveStore();
      renderAll(true);
    });
    const del = document.createElement('button');
    del.type = 'button';
    del.className = 'recent-chip-remove';
    del.textContent = '×';
    del.addEventListener('click', () => {
      delete state.store.reports[id];
      state.store.recentOrder = state.store.recentOrder.filter((x) => x !== id);
      if (state.store.activeReportId === id) {
        state.store.activeReportId = state.store.recentOrder[0] || '';
      }
      saveStore();
      renderAll(true);
    });
    chip.append(btn, del);
    els.savedReportsList.appendChild(chip);
  }
}

function renderFilterControls(report) {
  const sections = report.sections || [];
  els.sectionFilterSelect.replaceChildren();
  const allOpt = document.createElement('option');
  allOpt.value = '';
  allOpt.textContent = 'ALL';
  els.sectionFilterSelect.appendChild(allOpt);
  for (const sec of sections) {
    const opt = document.createElement('option');
    opt.value = sec.id;
    opt.textContent = sec.title;
    els.sectionFilterSelect.appendChild(opt);
  }
  els.sectionFilterSelect.value = state.sectionFilter;

  const colSet = new Set();
  const allCols = [];
  for (const sec of sections) {
    for (const c of sec.columns || []) {
      if (!colSet.has(c)) { colSet.add(c); allCols.push(c); }
    }
  }

  els.uidColumnSelect.replaceChildren();
  const autoOpt = document.createElement('option');
  autoOpt.value = '';
  autoOpt.textContent = 'AUTO (COMPOSITE)';
  els.uidColumnSelect.appendChild(autoOpt);
  for (const c of allCols) {
    const opt = document.createElement('option');
    opt.value = c;
    opt.textContent = c;
    els.uidColumnSelect.appendChild(opt);
  }
  els.uidColumnSelect.value = state.store.uidOverrides[state.store.activeReportId] || '';

  // Dynamic categorical filter dropdowns (up to 4)
  els.dynamicFilterRow.replaceChildren();
  const filterable = [];
  for (const col of allCols) {
    const values = new Set();
    for (const sec of sections) {
      for (const row of sec.rows || []) {
        const v = String(row.cells?.[col] ?? '').trim();
        if (v && v !== '-' && v.length <= 45) values.add(v);
        if (values.size > 24) break;
      }
      if (values.size > 24) break;
    }
    if (values.size >= 2 && values.size <= 24) {
      filterable.push({ col, values: Array.from(values).sort((a, b) => a.localeCompare(b)) });
    }
    if (filterable.length >= 4) break;
  }

  for (const { col, values } of filterable) {
    const group = document.createElement('div');
    group.className = 'field-group';
    const lbl = document.createElement('label');
    lbl.className = 'field-prefix';
    lbl.textContent = col.length > 14 ? `${col.slice(0, 12)}…` : col;
    const sel = document.createElement('select');
    sel.className = 'field-input';
    const aOpt = document.createElement('option');
    aOpt.value = '';
    aOpt.textContent = 'ALL';
    sel.appendChild(aOpt);
    for (const v of values) {
      const o = document.createElement('option');
      o.value = v;
      o.textContent = v;
      sel.appendChild(o);
    }
    sel.value = state.dynamicFilters[col] || '';
    sel.addEventListener('change', () => {
      if (sel.value) state.dynamicFilters[col] = sel.value;
      else delete state.dynamicFilters[col];
      state.page = 1;
      renderViews();
    });
    group.append(lbl, sel);
    els.dynamicFilterRow.appendChild(group);
  }
}

function getFilteredSections(report) {
  const query = state.search.trim().toLowerCase();
  const dyn = Object.entries(state.dynamicFilters).filter(([, v]) => Boolean(v));
  return (report.sections || [])
    .filter((sec) => !state.sectionFilter || sec.id === state.sectionFilter)
    .map((sec) => {
      let rows = (sec.rows || []).filter((row) => {
        if (state.rowKindFilter && row._rowKind !== state.rowKindFilter) return false;
        for (const [col, val] of dyn) {
          if (Object.prototype.hasOwnProperty.call(row.cells, col) && String(row.cells[col] ?? '').trim() !== val) {
            return false;
          }
        }
        if (query) {
          const hay = [sec.title, ...sec.columns.map((c) => row.cells?.[c] ?? '')].join(' ').toLowerCase();
          if (!hay.includes(query)) return false;
        }
        return true;
      });
      if (state.sort.column && sec.columns.includes(state.sort.column)) {
        const col = state.sort.column;
        const mult = state.sort.dir === 'desc' ? -1 : 1;
        rows = [...rows].sort((a, b) => {
          const av = String(a.cells?.[col] ?? '');
          const bv = String(b.cells?.[col] ?? '');
          const an = parseCellMetric(av);
          const bn = parseCellMetric(bv);
          if (an.isNumeric && bn.isNumeric && an.primary !== null && bn.primary !== null) {
            return (an.primary - bn.primary) * mult;
          }
          return av.localeCompare(bv, undefined, { numeric: true, sensitivity: 'base' }) * mult;
        });
      }
      return { ...sec, rows };
    });
}

function renderKpis(metrics) {
  els.kpiGrid.replaceChildren();
  const cards = (metrics.hasOrderRows || metrics.hasCutRows || metrics.hasBalanceRows)
    ? [
        { label: 'Total Order Qty', value: metrics.orderTotal.toLocaleString(), sub: `${metrics.totalRows} total rows`, cls: 'accent-amber' },
        { label: 'Total Cut Qty', value: metrics.cutTotal.toLocaleString(), sub: metrics.orderTotal > 0 ? `${((metrics.cutTotal / metrics.orderTotal) * 100).toFixed(1)}% of order` : 'Cut matrix', cls: '' },
        { label: 'Balance Qty', value: metrics.balanceTotal.toLocaleString(), sub: `${metrics.totalSections} sheet(s)`, cls: 'accent-green' },
        { label: 'Negative / Shortage', value: String(metrics.negativeCount), sub: 'Highlighted in red', cls: metrics.negativeCount > 0 ? 'accent-red' : 'accent-green' }
      ]
    : [
        { label: 'Visible Rows', value: metrics.totalRows.toLocaleString(), sub: 'After active filters', cls: '' },
        { label: 'Sheets / Sections', value: String(metrics.totalSections), sub: 'Auto-detected tables', cls: 'accent-amber' },
        { label: 'Columns', value: String(metrics.totalColumns), sub: 'Dynamic headers', cls: 'accent-green' },
        { label: 'Negative Values', value: String(metrics.negativeCount), sub: 'Highlighted in red', cls: metrics.negativeCount > 0 ? 'accent-red' : 'accent-green' }
      ];

  for (const c of cards) {
    const el = document.createElement('div');
    el.className = `kpi-card ${c.cls}`.trim();
    const l = document.createElement('div');
    l.className = 'kpi-label';
    l.textContent = c.label;
    const v = document.createElement('div');
    v.className = 'kpi-value';
    v.textContent = c.value;
    const s = document.createElement('div');
    s.className = 'kpi-sub';
    s.textContent = c.sub;
    el.append(l, v, s);
    els.kpiGrid.appendChild(el);
  }
}

function renderSafeCell(td, rawValue) {
  const str = String(rawValue ?? '');
  const vm = str.match(/^(.*?)\s*(\([+-]?\d+(?:\.\d+)?\))$/);
  if (vm) {
    td.appendChild(document.createTextNode(vm[1].trim() ? `${vm[1].trim()} ` : ''));
    const span = document.createElement('span');
    span.className = vm[2].includes('-') ? 'cell-variance-neg' : '';
    span.textContent = vm[2];
    td.appendChild(span);
    return;
  }
  if (parseCellMetric(str).hasNegative) td.classList.add('cell-negative');
  td.textContent = str;
}

function renderDashboardView(report) {
  const title = (report.title || 'REPORT').toUpperCase();
  els.reportMainTitle.textContent = title;
  els.reportDataTitle.textContent = title;

  const sourceMap = { xlsx: 'Excel (.xlsx)', csv: 'CSV', paste: 'Pasted Table', json: 'JSON', html: 'HTML Report', dom: 'DOM' };
  els.sourceBadge.textContent = sourceMap[report.source] || report.source;

  const filtered = getFilteredSections(report);
  const metrics = computeDashboardMetrics(filtered);
  els.rowsCountBadge.textContent = `${metrics.totalRows} row${metrics.totalRows === 1 ? '' : 's'}`;

  renderKpis(metrics);
  renderBarChart(els.columnBarChart, metrics.topColumns);
  renderBreakdownChart(els.breakdownChart, metrics.breakdownSeries);

  const totalPages = Math.max(1, Math.ceil(metrics.totalRows / state.pageSize));
  if (state.page > totalPages) state.page = totalPages;
  const startIdx = (state.page - 1) * state.pageSize;
  const endIdx = startIdx + state.pageSize;

  els.sectionsContainer.replaceChildren();
  let running = 0;

  if (metrics.totalRows === 0) {
    const empty = document.createElement('div');
    empty.className = 'no-match-msg';
    empty.textContent = 'No rows match the current filter criteria.';
    els.sectionsContainer.appendChild(empty);
  } else {
    for (const sec of filtered) {
      if (!sec.rows.length) continue;
      const secStart = running;
      const secEnd = running + sec.rows.length;
      running = secEnd;
      const from = Math.max(0, startIdx - secStart);
      const to = Math.min(sec.rows.length, endIdx - secStart);
      if (from >= to) continue;

      const secEl = document.createElement('div');
      secEl.className = 'report-section';
      const h = document.createElement('h3');
      h.className = 'section-title';
      h.textContent = sec.title;
      secEl.appendChild(h);

      if (sec.chips?.length) {
        const bar = document.createElement('div');
        bar.className = 'chip-bar';
        for (const ch of sec.chips) {
          const chip = document.createElement('div');
          chip.className = 'tw-chip';
          const lbl = document.createElement('span');
          lbl.className = 'tw-chip-label';
          lbl.textContent = ch.label;
          const val = document.createElement('span');
          val.className = 'tw-chip-value';
          val.textContent = ch.value;
          chip.append(lbl, val);
          bar.appendChild(chip);
        }
        secEl.appendChild(bar);
      }

      const scroll = document.createElement('div');
      scroll.className = 'table-scroll';
      const table = document.createElement('table');
      table.className = 'tw-table';

      const thead = document.createElement('thead');
      const htr = document.createElement('tr');
      for (const col of sec.columns) {
        const th = document.createElement('th');
        th.appendChild(document.createTextNode(col));
        if (state.sort.column === col) {
          const sp = document.createElement('span');
          sp.className = 'sort-indicator';
          sp.textContent = state.sort.dir === 'asc' ? '▲' : '▼';
          th.appendChild(sp);
        }
        th.addEventListener('click', () => {
          state.sort = state.sort.column === col
            ? { column: col, dir: state.sort.dir === 'asc' ? 'desc' : 'asc' }
            : { column: col, dir: 'asc' };
          renderDashboardView(report);
        });
        htr.appendChild(th);
      }
      thead.appendChild(htr);
      table.appendChild(thead);

      const tbody = document.createElement('tbody');
      for (const row of sec.rows.slice(from, to)) {
        const tr = document.createElement('tr');
        tr.className = `row-${row._rowKind || 'normal'}`;
        for (const col of sec.columns) {
          const td = document.createElement('td');
          renderSafeCell(td, row.cells?.[col] ?? '');
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
      }
      table.appendChild(tbody);
      scroll.appendChild(table);
      secEl.appendChild(scroll);
      els.sectionsContainer.appendChild(secEl);
    }
  }

  els.pageInfoText.textContent = `Page ${state.page} of ${totalPages}`;
  els.prevPageBtn.disabled = state.page <= 1;
  els.nextPageBtn.disabled = state.page >= totalPages;
}

function renderSheetView(report) {
  const sections = report.sections || [];
  if (sections.length === 0) return;
  if (state.activeSheetIdx >= sections.length) state.activeSheetIdx = 0;

  els.sheetTabsBar.replaceChildren();
  sections.forEach((sec, idx) => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `sheet-tab-btn${idx === state.activeSheetIdx ? ' active' : ''}`;
    btn.textContent = sec.title;
    btn.addEventListener('click', () => {
      state.activeSheetIdx = idx;
      state.activeCell = { row: 0, col: 0 };
      renderSheetView(report);
    });
    els.sheetTabsBar.appendChild(btn);
  });

  const sec = sections[state.activeSheetIdx];
  const table = document.createElement('table');
  table.className = 'excel-grid';

  const thead = document.createElement('thead');
  const colTr = document.createElement('tr');
  const corner = document.createElement('th');
  corner.className = 'corner-th';
  corner.textContent = '';
  colTr.appendChild(corner);
  sec.columns.forEach((_, ci) => {
    const th = document.createElement('th');
    th.textContent = colIndexToLetter(ci);
    colTr.appendChild(th);
  });
  thead.appendChild(colTr);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  // Row 1 = Headers
  const hdrTr = document.createElement('tr');
  const r1 = document.createElement('td');
  r1.className = 'row-num';
  r1.textContent = '1';
  hdrTr.appendChild(r1);
  sec.columns.forEach((colName) => {
    const td = document.createElement('td');
    td.className = 'sheet-header-cell';
    td.textContent = colName;
    hdrTr.appendChild(td);
  });
  tbody.appendChild(hdrTr);

  // Data rows (Row 2+)
  sec.rows.forEach((row, ri) => {
    const tr = document.createElement('tr');
    tr.className = `row-${row._rowKind || 'normal'}`;
    const rNum = document.createElement('td');
    rNum.className = 'row-num';
    rNum.textContent = String(ri + 2);
    tr.appendChild(rNum);

    sec.columns.forEach((col, ci) => {
      const td = document.createElement('td');
      td.className = 'sheet-cell';
      const input = document.createElement('input');
      input.type = 'text';
      input.className = 'excel-cell-input';
      input.value = String(row.cells?.[col] ?? '');
      input.addEventListener('focus', () => {
        state.activeCell = { row: ri, col: ci };
        els.activeCellRef.textContent = `${colIndexToLetter(ci)}${ri + 2}`;
        els.formulaBarInput.value = input.value;
      });
      input.addEventListener('input', () => {
        row.cells[col] = input.value;
        row._rowKind = classifyRowKind(row.cells, sec.columns);
        els.formulaBarInput.value = input.value;
        saveStore();
      });
      input.addEventListener('change', () => {
        assignRowUids(sec, state.store.uidOverrides[state.store.activeReportId] || '');
        saveStore();
      });
      td.appendChild(input);
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });

  table.appendChild(tbody);
  els.excelGridWrap.replaceChildren(table);
}

function renderViews() {
  const report = getActiveReport();
  const hasReport = Boolean(report);
  els.emptyState.classList.toggle('hidden', hasReport);
  els.reportWorkspace.classList.toggle('hidden', !hasReport);
  if (!hasReport) return;

  const isSheet = state.view === 'sheet';
  els.tabDashboardBtn.classList.toggle('active', !isSheet);
  els.tabDashboardBtn.setAttribute('aria-pressed', String(!isSheet));
  els.tabSheetBtn.classList.toggle('active', isSheet);
  els.tabSheetBtn.setAttribute('aria-pressed', String(isSheet));
  els.dashboardView.classList.toggle('hidden', isSheet);
  els.sheetView.classList.toggle('hidden', !isSheet);

  if (isSheet) renderSheetView(report);
  else renderDashboardView(report);
}

function renderAll(rebuildFilters = false) {
  renderChrome();
  const active = getActiveReport();
  if (active && rebuildFilters) renderFilterControls(active);
  renderViews();
}

function handleExportExcel() {
  const report = getActiveReport();
  if (!report) return;
  const filtered = {
    ...report,
    sections: getFilteredSections(report).filter((s) => s.rows.length > 0)
  };
  const blob = buildXlsxBlob(filtered);
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${sanitizeFilename(report.title)}_${new Date().toISOString().slice(0, 10)}.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

// ---------- Wire Event Listeners ----------

els.tabDashboardBtn.addEventListener('click', () => { state.view = 'dashboard'; renderViews(); });
els.tabSheetBtn.addEventListener('click', () => { state.view = 'sheet'; renderViews(); });

els.fileInput.addEventListener('change', (e) => handleFileSelected(e.target.files?.[0]));
els.dropZone.addEventListener('dragover', (e) => { e.preventDefault(); els.dropZone.classList.add('drag-over'); });
els.dropZone.addEventListener('dragleave', () => els.dropZone.classList.remove('drag-over'));
els.dropZone.addEventListener('drop', (e) => {
  e.preventDefault();
  els.dropZone.classList.remove('drag-over');
  handleFileSelected(e.dataTransfer?.files?.[0]);
});

els.togglePasteBtn.addEventListener('click', () => {
  els.pastePanel.classList.toggle('hidden');
  els.loadUrlForm.classList.add('hidden');
});
els.toggleUrlBtn.addEventListener('click', () => {
  els.loadUrlForm.classList.toggle('hidden');
  els.pastePanel.classList.add('hidden');
});
els.emptyUploadBtn.addEventListener('click', () => els.fileInput.click());
els.emptyPasteBtn.addEventListener('click', () => {
  els.pastePanel.classList.remove('hidden');
  els.pasteTextarea.focus();
});

els.importPasteBtn.addEventListener('click', handlePasteImport);
els.loadUrlForm.addEventListener('submit', handleUrlFetch);

els.connectExcelForm.addEventListener('submit', handleConnectExcel);
els.toggleMsSettingsBtn.addEventListener('click', () => els.msSettingsPanel.classList.toggle('hidden'));
els.copyRedirectBtn.addEventListener('click', async () => {
  await navigator.clipboard.writeText(OAUTH_REDIRECT_URI).catch(() => {});
  els.copyRedirectBtn.textContent = 'Copied';
  setTimeout(() => { els.copyRedirectBtn.textContent = 'Copy'; }, 1500);
});
els.syncNowBtn.addEventListener('click', handleSyncExcelNow);

els.disconnectBtn.addEventListener('click', () => {
  if (!window.confirm('Clear all loaded reports, saved data, and Microsoft Excel sign-in tokens?')) return;
  if (state.refreshTimerId) clearInterval(state.refreshTimerId);
  localStorage.removeItem(STORAGE_KEY);
  state.store = defaultStore();
  state.search = '';
  state.sectionFilter = '';
  state.rowKindFilter = '';
  state.dynamicFilters = {};
  state.excelError = '';
  els.excelUrlInput.value = '';
  els.msClientIdInput.value = '';
  els.msTenantIdInput.value = 'common';
  els.searchInput.value = '';
  hideNotice();
  setStatus('idle', 'Ready');
  renderAll(true);
});

els.dismissNoticeBtn.addEventListener('click', hideNotice);
els.exportPdfBtn.addEventListener('click', () => window.print());
els.exportExcelBtn.addEventListener('click', handleExportExcel);
els.sheetExportBtn.addEventListener('click', handleExportExcel);

els.filterForm.addEventListener('submit', (e) => {
  e.preventDefault();
  state.search = els.searchInput.value;
  state.sectionFilter = els.sectionFilterSelect.value;
  state.rowKindFilter = els.rowKindFilterSelect.value;
  state.page = 1;
  renderViews();
});
els.searchInput.addEventListener('input', () => { state.search = els.searchInput.value; state.page = 1; renderViews(); });
els.clearSearchBtn.addEventListener('click', () => { els.searchInput.value = ''; state.search = ''; state.page = 1; renderViews(); });
els.sectionFilterSelect.addEventListener('change', () => { state.sectionFilter = els.sectionFilterSelect.value; state.page = 1; renderViews(); });
els.rowKindFilterSelect.addEventListener('change', () => { state.rowKindFilter = els.rowKindFilterSelect.value; state.page = 1; renderViews(); });
els.uidColumnSelect.addEventListener('change', () => {
  const report = getActiveReport();
  if (!report) return;
  state.store.uidOverrides[state.store.activeReportId] = els.uidColumnSelect.value;
  for (const sec of report.sections || []) assignRowUids(sec, els.uidColumnSelect.value);
  saveStore();
});
els.resetFiltersBtn.addEventListener('click', () => {
  els.searchInput.value = '';
  els.sectionFilterSelect.value = '';
  els.rowKindFilterSelect.value = '';
  state.search = '';
  state.sectionFilter = '';
  state.rowKindFilter = '';
  state.dynamicFilters = {};
  state.sort = { column: '', dir: 'asc' };
  state.page = 1;
  const active = getActiveReport();
  if (active) renderFilterControls(active);
  renderViews();
});

els.pageSizeSelect.addEventListener('change', () => {
  state.pageSize = parseInt(els.pageSizeSelect.value, 10) || 25;
  state.page = 1;
  renderViews();
});
els.prevPageBtn.addEventListener('click', () => { if (state.page > 1) { state.page--; renderViews(); } });
els.nextPageBtn.addEventListener('click', () => { state.page++; renderViews(); });

// Excel Sheet View Actions
els.addRowBtn.addEventListener('click', () => {
  const report = getActiveReport();
  const sec = report?.sections?.[state.activeSheetIdx];
  if (!sec) return;
  const cells = {};
  sec.columns.forEach((c) => { cells[c] = ''; });
  sec.rows.push({ _uid: '', _rowKind: 'normal', cells });
  assignRowUids(sec, state.store.uidOverrides[state.store.activeReportId] || '');
  saveStore();
  renderSheetView(report);
});
els.addColBtn.addEventListener('click', () => {
  const report = getActiveReport();
  const sec = report?.sections?.[state.activeSheetIdx];
  if (!sec) return;
  const name = window.prompt('New column name:');
  if (!name || !name.trim()) return;
  const clean = name.trim();
  if (sec.columns.includes(clean)) {
    showNotice('Column exists', `Column "${clean}" already exists.`, false);
    return;
  }
  sec.columns.push(clean);
  sec.rows.forEach((r) => { r.cells[clean] = ''; });
  saveStore();
  renderAll(true);
});
els.formulaBarInput.addEventListener('input', () => {
  const report = getActiveReport();
  const sec = report?.sections?.[state.activeSheetIdx];
  const row = sec?.rows?.[state.activeCell.row];
  const col = sec?.columns?.[state.activeCell.col];
  if (!row || !col) return;
  row.cells[col] = els.formulaBarInput.value;
  saveStore();
  const input = els.excelGridWrap.querySelector(
    `tbody tr:nth-child(${state.activeCell.row + 2}) td:nth-child(${state.activeCell.col + 2}) input`
  );
  if (input) input.value = els.formulaBarInput.value;
});

if (state.store.msAuth?.accessToken && state.store.excelLink) {
  startAutoSyncTimer();
}
renderAll(true);
