(() => {
  'use strict';

  const STORAGE_KEY_ENTRIES = 'daily_ledger_entries_v1';
  const STORAGE_KEY_SETTINGS = 'daily_ledger_settings_v1';

  // Optional: Paste your deployed Google Apps Script Web App "/exec" URL here
  // before pushing to GitHub Pages so users only enter username & password.
  // Leave empty to enter the URL once on the sign-in screen instead.
  const DEFAULT_CLOUD_API_URL = 'https://script.google.com/macros/s/AKfycbzhcS-0JfEzm3xegI7cRGapSA24E5ut-aY6J3qSFod3fr8fZ3PpS4_ta5i2M9nJ4_eU/exec';
  const STORAGE_KEY_CLOUD_URL = 'daily_ledger_cloud_url_v1';
  const STORAGE_KEY_CLOUD_TOKEN = 'daily_ledger_cloud_token_v1';
  const STORAGE_KEY_CLOUD_USER = 'daily_ledger_cloud_user_v1';
  const STORAGE_KEY_OFFLINE_PREF = 'daily_ledger_offline_pref_v1';
  const STORAGE_KEY_CLOUD_CACHE = 'daily_ledger_cloud_cache_v1';

  const CURRENCY_MAP = {
    INR: { symbol: '₹', locale: 'en-IN' },
    USD: { symbol: '$', locale: 'en-US' },
    EUR: { symbol: '€', locale: 'de-DE' },
    GBP: { symbol: '£', locale: 'en-GB' },
    AED: { symbol: 'AED ', locale: 'en-US' },
  };

  const DEFAULT_SETTINGS = {
    title: "Sanjay's Daily Ledger",
    subtitle: 'Simple transaction register',
    currency: 'INR',
    customCurrency: '',
    openingBalance: 0,
    showBalanceCol: true,
    defaultTypes: ['Expense', 'Income', 'Sales', 'Purchase', 'Salary', 'Rent', 'Utilities', 'Office Supplies', 'Travel', 'Transfer'],
    defaultModes: ['Cash', 'UPI', 'Bank Transfer', 'Card', 'Cheque'],
  };

  const state = {
    desktopMode: false,
    cloudMode: false,
    cloudApiUrl: '',
    cloudToken: '',
    cloudUser: '',
    cloudSheetName: '',
    cloudSheetUrl: '',
    cloudSyncing: false,
    cloudError: '',
    excelPath: '',
    excelName: '',
    excelLocked: false,
    externalChange: false,
    lastSaved: '',
    entries: [],
    settings: { ...DEFAULT_SETTINGS },
    formMode: 'debit', // 'debit' | 'credit' | 'both'
    filters: {
      search: '',
      range: 'all',
      from: '',
      to: '',
      direction: 'all',
      type: '',
      sort: 'asc',
    },
    editingId: null,
    undoPayload: null,
    toastTimer: null,
  };

  let cloudWriteQueue = Promise.resolve();

  // DOM Helper
  const $ = (id) => document.getElementById(id);

  // Elements
  const el = {
    ledgerTitle: $('ledgerTitle'),
    ledgerSubtitle: $('ledgerSubtitle'),
    saveStatus: $('saveStatus'),
    printMeta: $('printMeta'),

    dbBar: $('dbBar'),
    dbDot: $('dbDot'),
    dbFileName: $('dbFileName'),
    dbMeta: $('dbMeta'),
    dbLockBanner: $('dbLockBanner'),
    dbExternalBanner: $('dbExternalBanner'),
    btnOpenExcel: $('btnOpenExcel'),
    btnReloadExcel: $('btnReloadExcel'),
    btnSwitchExcel: $('btnSwitchExcel'),
    btnNewExcel: $('btnNewExcel'),
    btnRevealFinder: $('btnRevealFinder'),
    btnReloadFromLock: $('btnReloadFromLock'),
    btnReloadFromExt: $('btnReloadFromExt'),

    cloudBar: $('cloudBar'),
    cloudDot: $('cloudDot'),
    cloudSheetName: $('cloudSheetName'),
    cloudMeta: $('cloudMeta'),
    btnOpenSheet: $('btnOpenSheet'),
    btnCloudSync: $('btnCloudSync'),
    btnCloudLogout: $('btnCloudLogout'),
    cloudOfflineBanner: $('cloudOfflineBanner'),
    cloudOfflineText: $('cloudOfflineText'),
    btnCloudRetry: $('btnCloudRetry'),

    authOverlay: $('authOverlay'),
    authForm: $('authForm'),
    authUrlGroup: $('authUrlGroup'),
    authApiUrl: $('authApiUrl'),
    authUrlSummary: $('authUrlSummary'),
    btnToggleUrlEdit: $('btnToggleUrlEdit'),
    authUsername: $('authUsername'),
    authPassword: $('authPassword'),
    btnTogglePw: $('btnTogglePw'),
    authError: $('authError'),
    btnAuthSubmit: $('btnAuthSubmit'),
    btnAuthSubmitLabel: $('btnAuthSubmitLabel'),
    btnUseOffline: $('btnUseOffline'),
    backupHelpText: $('backupHelpText'),
    btnConnectCloud: $('btnConnectCloud'),

    sumCredit: $('sumCredit'),
    sumCreditCount: $('sumCreditCount'),
    sumDebit: $('sumDebit'),
    sumDebitCount: $('sumDebitCount'),
    sumBalance: $('sumBalance'),
    sumBalanceNote: $('sumBalanceNote'),
    sumEntries: $('sumEntries'),
    sumEntriesNote: $('sumEntriesNote'),

    entryPanel: $('entryPanel'),
    entryForm: $('entryForm'),
    formHeading: $('formHeading'),
    editingBadge: $('editingBadge'),
    editingSrNo: $('editingSrNo'),
    editingId: $('editingId'),
    inputDate: $('inputDate'),
    inputParticular: $('inputParticular'),
    inputType: $('inputType'),
    inputPayee: $('inputPayee'),
    labelPayee: $('labelPayee'),
    tipPayee: $('tipPayee'),
    infoTooltip: $('infoTooltip'),
    debitField: $('debitField'),
    creditField: $('creditField'),
    inputDebit: $('inputDebit'),
    inputCredit: $('inputCredit'),
    payModeField: $('payModeField'),
    receiptField: $('receiptField'),
    inputPayMode: $('inputPayMode'),
    inputReceipt: $('inputReceipt'),
    payModeChips: $('payModeChips'),
    receiptChips: $('receiptChips'),
    inputRemark: $('inputRemark'),
    formError: $('formError'),
    btnCancelEdit: $('btnCancelEdit'),
    btnClearForm: $('btnClearForm'),
    btnSubmitLabel: $('btnSubmitLabel'),

    typeList: $('typeList'),
    payeeList: $('payeeList'),
    payModeList: $('payModeList'),
    receiptList: $('receiptList'),

    searchInput: $('searchInput'),
    filterFrom: $('filterFrom'),
    filterTo: $('filterTo'),
    filterDirection: $('filterDirection'),
    filterType: $('filterType'),
    sortOrder: $('sortOrder'),
    btnResetFilters: $('btnResetFilters'),

    ledgerTable: $('ledgerTable'),
    ledgerBody: $('ledgerBody'),
    ledgerFoot: $('ledgerFoot'),
    footLabel: $('footLabel'),
    footDebit: $('footDebit'),
    footCredit: $('footCredit'),
    footBalance: $('footBalance'),
    emptyState: $('emptyState'),
    noMatchState: $('noMatchState'),

    btnImportCsv: $('btnImportCsv'),
    csvFileInput: $('csvFileInput'),
    btnExportCsv: $('btnExportCsv'),
    btnPrint: $('btnPrint'),
    btnSettings: $('btnSettings'),
    btnFocusEntry: $('btnFocusEntry'),
    btnLoadSamples: $('btnLoadSamples'),
    btnClearFromEmpty: $('btnClearFromEmpty'),

    settingsModal: $('settingsModal'),
    settingsForm: $('settingsForm'),
    btnCloseSettings: $('btnCloseSettings'),
    btnCancelSettings: $('btnCancelSettings'),
    setLedgerTitle: $('setLedgerTitle'),
    setLedgerSubtitle: $('setLedgerSubtitle'),
    setCurrency: $('setCurrency'),
    customCurrencyWrap: $('customCurrencyWrap'),
    setCustomCurrency: $('setCustomCurrency'),
    setOpeningBalance: $('setOpeningBalance'),
    setDefaultTypes: $('setDefaultTypes'),
    setDefaultModes: $('setDefaultModes'),
    setShowBalanceCol: $('setShowBalanceCol'),
    btnExportJson: $('btnExportJson'),
    btnImportJson: $('btnImportJson'),
    jsonFileInput: $('jsonFileInput'),
    btnClearAll: $('btnClearAll'),

    toast: $('toast'),
    toastMessage: $('toastMessage'),
    toastAction: $('toastAction'),
  };

  /* -------------------- Utilities -------------------- */

  function genId() {
    if (window.crypto && crypto.randomUUID) return crypto.randomUUID();
    return 'e_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 8);
  }

  function todayISO() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function formatDisplayDate(iso) {
    if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '—';
    const [y, m, d] = iso.split('-').map(Number);
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    return `${String(d).padStart(2, '0')} ${months[m - 1]} ${y}`;
  }

  function getCurrencyMeta() {
    if (state.settings.currency === 'CUSTOM') {
      return { symbol: state.settings.customCurrency || '₹', locale: 'en-IN' };
    }
    return CURRENCY_MAP[state.settings.currency] || CURRENCY_MAP.INR;
  }

  function formatMoney(amount, includeSign = false) {
    const { symbol, locale } = getCurrencyMeta();
    const num = Number(amount) || 0;
    const absFormatted = Math.abs(num).toLocaleString(locale, {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    });
    if (num < 0) return `-${symbol}${absFormatted}`;
    if (includeSign && num > 0) return `+${symbol}${absFormatted}`;
    return `${symbol}${absFormatted}`;
  }

  function roundMoney(n) {
    return Math.round((Number(n) || 0) * 100) / 100;
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function uniqueSorted(values) {
    const seen = new Map();
    for (const v of values) {
      const trimmed = String(v || '').trim();
      if (!trimmed) continue;
      const key = trimmed.toLowerCase();
      if (!seen.has(key)) seen.set(key, trimmed);
    }
    return Array.from(seen.values()).sort((a, b) => a.localeCompare(b));
  }

  /* -------------------- Storage -------------------- */

  function loadData() {
    try {
      const rawSettings = localStorage.getItem(STORAGE_KEY_SETTINGS);
      if (rawSettings) {
        const parsed = JSON.parse(rawSettings);
        state.settings = {
          ...DEFAULT_SETTINGS,
          ...parsed,
          defaultTypes: Array.isArray(parsed.defaultTypes) ? parsed.defaultTypes : DEFAULT_SETTINGS.defaultTypes,
          defaultModes: Array.isArray(parsed.defaultModes) ? parsed.defaultModes : DEFAULT_SETTINGS.defaultModes,
        };
      }
    } catch {
      state.settings = { ...DEFAULT_SETTINGS };
    }

    try {
      const rawEntries = localStorage.getItem(STORAGE_KEY_ENTRIES);
      if (rawEntries) {
        const parsed = JSON.parse(rawEntries);
        if (Array.isArray(parsed)) {
          state.entries = parsed.map(normalizeEntry);
        }
      }
    } catch {
      state.entries = [];
    }
  }

  function normalizeEntry(raw) {
    return {
      id: raw.id || genId(),
      date: /^\d{4}-\d{2}-\d{2}$/.test(raw.date || '') ? raw.date : todayISO(),
      particular: String(raw.particular || '').trim(),
      type: String(raw.type || '').trim(),
      payee: String(raw.payee || '').trim(),
      debit: Math.max(0, roundMoney(raw.debit)),
      credit: Math.max(0, roundMoney(raw.credit)),
      receipt: String(raw.receipt || '').trim(),
      paymentMode: String(raw.paymentMode || '').trim(),
      remark: String(raw.remark || '').trim(),
      createdAt: Number(raw.createdAt) || Date.now(),
    };
  }

  function saveEntries() {
    if (state.desktopMode) {
      flashSaveStatus('Syncing to Excel…');
      apiPost('/api/entries/replace', { entries: state.entries })
        .then((snap) => {
          if (snap) applyServerSnapshot(snap);
        })
        .catch(() => {
          flashSaveStatus('Excel save failed', true);
          showToast('Could not write to Excel file. Is it open/locked in Excel?');
        });
      return;
    }
    if (state.cloudMode) {
      const snapshotEntries = state.entries.map((e) => ({ ...e }));
      saveCloudCache();
      state.cloudSyncing = true;
      state.cloudError = '';
      renderCloudBar();
      flashSaveStatus('Syncing to Google Sheet…');
      enqueueCloudWrite(async () => {
        try {
          const res = await cloudRequest('replaceEntries', { entries: snapshotEntries });
          if (res && res.data) {
            state.cloudSyncing = false;
            state.cloudError = '';
            applyCloudSnapshot(res.data);
          }
        } catch (err) {
          state.cloudSyncing = false;
          if (err && err.code === 'UNAUTHORIZED') {
            handleCloudUnauthorized(err.message);
            return;
          }
          state.cloudError = (err && err.message) || 'Could not reach Google Sheet.';
          renderCloudBar();
          flashSaveStatus('Cloud sync failed', true);
          showToast('Could not sync to Google Sheet. Your change is cached — click Retry Sync.');
        }
      });
      return;
    }
    try {
      localStorage.setItem(STORAGE_KEY_ENTRIES, JSON.stringify(state.entries));
      flashSaveStatus('Saved locally');
    } catch {
      flashSaveStatus('Storage full', true);
      showToast('Could not save to browser storage. Please export a CSV/JSON backup.');
    }
  }

  function saveSettings() {
    if (state.desktopMode) {
      flashSaveStatus('Saving settings to Excel…');
      apiPost('/api/settings', state.settings)
        .then((snap) => {
          if (snap) {
            applyServerSnapshot(snap);
            renderAll();
          }
        })
        .catch(() => {
          flashSaveStatus('Save failed', true);
          showToast('Could not save settings to Excel file.');
        });
      return;
    }
    if (state.cloudMode) {
      const snapshotSettings = { ...state.settings };
      saveCloudCache();
      state.cloudSyncing = true;
      state.cloudError = '';
      renderCloudBar();
      flashSaveStatus('Saving settings to Google Sheet…');
      enqueueCloudWrite(async () => {
        try {
          const res = await cloudRequest('saveSettings', { settings: snapshotSettings });
          if (res && res.data) {
            state.cloudSyncing = false;
            state.cloudError = '';
            applyCloudSnapshot(res.data);
            renderAll();
          }
        } catch (err) {
          state.cloudSyncing = false;
          if (err && err.code === 'UNAUTHORIZED') {
            handleCloudUnauthorized(err.message);
            return;
          }
          state.cloudError = (err && err.message) || 'Could not save settings to Google Sheet.';
          renderCloudBar();
          flashSaveStatus('Save failed', true);
          showToast('Could not save settings to Google Sheet.');
        }
      });
      return;
    }
    try {
      localStorage.setItem(STORAGE_KEY_SETTINGS, JSON.stringify(state.settings));
      flashSaveStatus('Settings saved');
    } catch {
      flashSaveStatus('Save failed', true);
    }
  }

  /* -------------------- Cloud (Google Sheets / Apps Script) -------------------- */

  function getSavedCloudUrl() {
    if (DEFAULT_CLOUD_API_URL) return DEFAULT_CLOUD_API_URL.trim();
    try {
      return (localStorage.getItem(STORAGE_KEY_CLOUD_URL) || '').trim();
    } catch {
      return '';
    }
  }

  function isValidAppsScriptUrl(url) {
    return /^https:\/\/script\.google\.com\/macros\/s\/[^/]+\/exec(\?.*)?$/.test(String(url || '').trim());
  }

  function saveCloudCache() {
    try {
      localStorage.setItem(
        STORAGE_KEY_CLOUD_CACHE,
        JSON.stringify({
          entries: state.entries,
          settings: state.settings,
          sheetName: state.cloudSheetName,
          sheetUrl: state.cloudSheetUrl,
          lastSaved: state.lastSaved,
        })
      );
    } catch {
      // Ignore storage quota errors for cache
    }
  }

  function loadCloudCache() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY_CLOUD_CACHE);
      if (!raw) return false;
      const parsed = JSON.parse(raw);
      if (!parsed || !Array.isArray(parsed.entries)) return false;
      state.entries = parsed.entries.map(normalizeEntry);
      if (parsed.settings) {
        state.settings = {
          ...DEFAULT_SETTINGS,
          ...parsed.settings,
          defaultTypes: Array.isArray(parsed.settings.defaultTypes) ? parsed.settings.defaultTypes : DEFAULT_SETTINGS.defaultTypes,
          defaultModes: Array.isArray(parsed.settings.defaultModes) ? parsed.settings.defaultModes : DEFAULT_SETTINGS.defaultModes,
        };
      }
      state.cloudSheetName = parsed.sheetName || state.cloudSheetName;
      state.cloudSheetUrl = parsed.sheetUrl || state.cloudSheetUrl;
      state.lastSaved = parsed.lastSaved || '';
      return true;
    } catch {
      return false;
    }
  }

  function enqueueCloudWrite(task) {
    cloudWriteQueue = cloudWriteQueue.then(task, task);
    return cloudWriteQueue;
  }

  async function cloudRequest(action, payload = {}, overrideUrl = '', overrideToken = '') {
    const url = (overrideUrl || state.cloudApiUrl || getSavedCloudUrl()).trim();
    if (!url) {
      const err = new Error('Missing Google Apps Script URL.');
      err.code = 'MISSING_URL';
      throw err;
    }
    const token = overrideToken || state.cloudToken || '';
    const res = await fetch(url, {
      method: 'POST',
      // Use text/plain to avoid CORS preflight OPTIONS requests on Google Apps Script.
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action, token, ...payload }),
      redirect: 'follow',
    });
    if (!res.ok) {
      const err = new Error(`Cloud request failed (HTTP ${res.status}).`);
      err.code = 'HTTP_ERROR';
      throw err;
    }
    let data;
    try {
      data = await res.json();
    } catch {
      const err = new Error('Unexpected response from Google Apps Script. Make sure it is deployed as a Web App accessible to "Anyone".');
      err.code = 'BAD_RESPONSE';
      throw err;
    }
    if (!data || !data.ok) {
      const err = new Error((data && data.error) || 'Cloud request failed.');
      err.code = (data && data.code) || 'API_ERROR';
      throw err;
    }
    return data;
  }

  function applyCloudSnapshot(snap) {
    state.cloudMode = true;
    state.desktopMode = false;
    state.cloudSheetName = snap.sheetName || 'Google Sheet';
    state.cloudSheetUrl = snap.sheetUrl || '';
    if (snap.username) state.cloudUser = snap.username;
    state.lastSaved = snap.lastSaved || '';
    if (snap.settings) {
      state.settings = {
        ...DEFAULT_SETTINGS,
        ...snap.settings,
        defaultTypes: Array.isArray(snap.settings.defaultTypes) ? snap.settings.defaultTypes : DEFAULT_SETTINGS.defaultTypes,
        defaultModes: Array.isArray(snap.settings.defaultModes) ? snap.settings.defaultModes : DEFAULT_SETTINGS.defaultModes,
      };
    }
    if (Array.isArray(snap.entries)) {
      state.entries = snap.entries.map(normalizeEntry);
    }
    saveCloudCache();
    renderCloudBar();
  }

  function renderCloudBar() {
    if (!state.cloudMode) {
      el.cloudBar.hidden = true;
      el.cloudOfflineBanner.hidden = true;
      el.btnConnectCloud.hidden = state.desktopMode;
      if (!state.desktopMode) {
        el.backupHelpText.textContent = 'All records are stored locally in this browser. Connect a Google Sheet for cloud sync across devices.';
      }
      return;
    }
    el.dbBar.hidden = true;
    el.dbLockBanner.hidden = true;
    el.dbExternalBanner.hidden = true;
    el.cloudBar.hidden = false;
    el.btnConnectCloud.hidden = true;
    el.cloudSheetName.textContent = state.cloudSheetName || 'Google Sheet';
    el.backupHelpText.textContent = 'Your records sync automatically to your Google Sheet. You can also download a JSON backup anytime.';

    if (state.cloudSheetUrl) {
      el.btnOpenSheet.href = state.cloudSheetUrl;
      el.btnOpenSheet.hidden = false;
    } else {
      el.btnOpenSheet.hidden = true;
    }

    el.cloudDot.classList.remove('is-syncing', 'is-error', 'is-ok');
    if (state.cloudSyncing) {
      el.cloudDot.classList.add('is-syncing');
      el.cloudMeta.textContent = 'Syncing…';
    } else if (state.cloudError) {
      el.cloudDot.classList.add('is-error');
      el.cloudMeta.textContent = 'Sync issue';
    } else {
      el.cloudDot.classList.add('is-ok');
      const who = state.cloudUser ? `${state.cloudUser} · ` : '';
      el.cloudMeta.textContent = state.lastSaved ? `${who}Synced · ${state.lastSaved}` : `${who}Connected`;
      flashSaveStatus(`Synced with Google Sheet`);
    }

    el.cloudOfflineBanner.hidden = !state.cloudError;
    if (state.cloudError) {
      el.cloudOfflineText.innerHTML = `<strong>Could not sync with Google Sheet:</strong> ${escapeHtml(state.cloudError)}`;
    }
  }

  function showAuthOverlay(message = '', forceEditUrl = false) {
    const savedUrl = state.cloudApiUrl || getSavedCloudUrl();
    const isPreconfigured = Boolean(DEFAULT_CLOUD_API_URL);
    el.authApiUrl.value = savedUrl;
    const hideUrlInput = Boolean(savedUrl) && (isPreconfigured || !forceEditUrl);
    el.authUrlGroup.hidden = hideUrlInput;
    el.authUrlSummary.hidden = isPreconfigured || !hideUrlInput;
    if (state.cloudUser && !el.authUsername.value) {
      el.authUsername.value = state.cloudUser;
    }
    el.authPassword.value = '';
    if (message) {
      el.authError.textContent = message;
      el.authError.hidden = false;
    } else {
      el.authError.hidden = true;
    }
    el.btnAuthSubmit.disabled = false;
    el.btnAuthSubmitLabel.textContent = 'Sign In';
    el.authOverlay.hidden = false;
    setTimeout(() => {
      if (!hideUrlInput) el.authApiUrl.focus();
      else if (!el.authUsername.value) el.authUsername.focus();
      else el.authPassword.focus();
    }, 30);
  }

  function hideAuthOverlay() {
    el.authOverlay.hidden = true;
    el.authError.hidden = true;
  }

  function handleCloudUnauthorized(message) {
    state.cloudToken = '';
    state.cloudSyncing = false;
    state.entries = [];
    try {
      localStorage.removeItem(STORAGE_KEY_CLOUD_TOKEN);
      localStorage.removeItem(STORAGE_KEY_CLOUD_CACHE);
    } catch {
      // Ignore
    }
    renderCloudBar();
    renderAll();
    showAuthOverlay(message || 'Session expired. Please sign in again.');
  }

  async function syncFromCloud(silent = false) {
    if (!state.cloudMode || !state.cloudToken) return;
    state.cloudSyncing = true;
    state.cloudError = '';
    renderCloudBar();
    try {
      const res = await cloudRequest('state');
      state.cloudSyncing = false;
      state.cloudError = '';
      if (res && res.data) {
        applyCloudSnapshot(res.data);
        renderAll();
        if (!silent) showToast(`Synced ${state.entries.length} entries from ${state.cloudSheetName}.`);
      }
    } catch (err) {
      state.cloudSyncing = false;
      if (err && err.code === 'UNAUTHORIZED') {
        handleCloudUnauthorized(err.message);
        return;
      }
      state.cloudError = (err && err.message) || 'Network error while syncing.';
      renderCloudBar();
      if (!silent) showToast('Could not sync from Google Sheet.');
    }
  }

  async function handleAuthSubmit(e) {
    e.preventDefault();
    const url = (el.authUrlGroup.hidden ? (state.cloudApiUrl || getSavedCloudUrl()) : el.authApiUrl.value).trim();
    const username = el.authUsername.value.trim();
    const password = el.authPassword.value;

    if (!url || !isValidAppsScriptUrl(url)) {
      el.authError.textContent = 'Enter a valid Google Apps Script Web App URL ending in /exec.';
      el.authError.hidden = false;
      el.authUrlGroup.hidden = false;
      el.authUrlSummary.hidden = true;
      el.authApiUrl.focus();
      return;
    }
    if (!username || !password) {
      el.authError.textContent = 'Please enter both username and password.';
      el.authError.hidden = false;
      return;
    }

    el.authError.hidden = true;
    el.btnAuthSubmit.disabled = true;
    el.btnAuthSubmitLabel.textContent = 'Signing in…';

    try {
      const res = await cloudRequest('login', { username, password }, url, '');
      state.cloudApiUrl = url;
      state.cloudToken = res.token;
      state.cloudUser = res.username || username;
      state.cloudMode = true;
      state.cloudError = '';
      state.cloudSyncing = false;
      try {
        localStorage.setItem(STORAGE_KEY_CLOUD_URL, url);
        localStorage.setItem(STORAGE_KEY_CLOUD_TOKEN, res.token);
        localStorage.setItem(STORAGE_KEY_CLOUD_USER, state.cloudUser);
        localStorage.removeItem(STORAGE_KEY_OFFLINE_PREF);
      } catch {
        // Ignore
      }
      if (res.data) {
        applyCloudSnapshot(res.data);
      }
      hideAuthOverlay();
      renderAll();
      showToast(`Signed in as ${state.cloudUser}. Synced with Google Sheet.`);
    } catch (err) {
      el.authError.textContent = (err && err.message) || 'Could not sign in.';
      el.authError.hidden = false;
      el.btnAuthSubmit.disabled = false;
      el.btnAuthSubmitLabel.textContent = 'Sign In';
    }
  }

  async function handleCloudLogout() {
    if (!confirm("Sign out of Sanjay's Daily Ledger on this browser?")) return;
    const url = state.cloudApiUrl;
    const token = state.cloudToken;
    try {
      if (url && token) {
        await cloudRequest('logout', {}, url, token);
      }
    } catch {
      // Clear local session even if offline
    }
    state.cloudToken = '';
    state.cloudError = '';
    state.cloudSyncing = false;
    state.entries = [];
    try {
      localStorage.removeItem(STORAGE_KEY_CLOUD_TOKEN);
      localStorage.removeItem(STORAGE_KEY_CLOUD_CACHE);
    } catch {
      // Ignore
    }
    renderCloudBar();
    renderAll();
    showAuthOverlay('Signed out. Enter your username and password to reconnect.');
  }

  async function apiRequest(url, options = {}) {
    const res = await fetch(url, {
      headers: { 'Content-Type': 'application/json' },
      ...options,
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  }

  function apiPost(url, body = {}) {
    return apiRequest(url, { method: 'POST', body: JSON.stringify(body) });
  }

  function applyServerSnapshot(snap) {
    state.desktopMode = true;
    state.excelPath = snap.excelPath || '';
    state.excelName = snap.excelName || 'Daily_Ledger_Template.xlsx';
    state.excelLocked = Boolean(snap.excelLocked);
    state.externalChange = Boolean(snap.externalChange);
    state.lastSaved = snap.lastSaved || '';
    if (snap.settings) {
      state.settings = {
        ...DEFAULT_SETTINGS,
        ...snap.settings,
        defaultTypes: Array.isArray(snap.settings.defaultTypes) ? snap.settings.defaultTypes : DEFAULT_SETTINGS.defaultTypes,
        defaultModes: Array.isArray(snap.settings.defaultModes) ? snap.settings.defaultModes : DEFAULT_SETTINGS.defaultModes,
      };
    }
    if (Array.isArray(snap.entries)) {
      state.entries = snap.entries.map(normalizeEntry);
    }
    renderDbBar();
  }

  function renderDbBar() {
    if (!state.desktopMode) {
      el.dbBar.hidden = true;
      el.dbLockBanner.hidden = true;
      el.dbExternalBanner.hidden = true;
      return;
    }
    el.dbBar.hidden = false;
    el.dbFileName.textContent = state.excelName;
    el.dbFileName.title = state.excelPath;
    el.dbDot.classList.toggle('is-warn', state.excelLocked || state.externalChange);
    el.dbMeta.textContent = state.excelLocked
      ? 'Open in Excel (save & close there to avoid conflicts)'
      : (state.lastSaved ? `Synced · ${state.lastSaved}` : 'Live Excel database');
    el.dbLockBanner.hidden = !state.excelLocked;
    el.dbExternalBanner.hidden = !state.externalChange;
    flashSaveStatus(`Saved to ${state.excelName}`);
  }

  async function reloadFromExcel(silent = false) {
    if (!state.desktopMode) return;
    try {
      const snap = await apiPost('/api/reload');
      applyServerSnapshot(snap);
      renderAll();
      if (!silent) showToast(`Reloaded ${state.entries.length} entries from ${state.excelName}.`);
    } catch {
      showToast('Could not reload the Excel file.');
    }
  }

  async function checkExternalExcelChanges() {
    if (!state.desktopMode || state.editingId) return;
    try {
      const snap = await apiRequest('/api/state');
      state.excelLocked = Boolean(snap.excelLocked);
      state.externalChange = Boolean(snap.externalChange);
      renderDbBar();
    } catch {
      // Ignore quiet focus check failure
    }
  }

  function flashSaveStatus(text, isError = false) {
    el.saveStatus.textContent = text;
    el.saveStatus.style.color = isError ? 'var(--debit)' : 'var(--credit)';
  }

  /* -------------------- Computed Ledger Rows -------------------- */

  function getChronologicalLedger() {
    const sorted = [...state.entries].sort((a, b) => {
      if (a.date !== b.date) return a.date.localeCompare(b.date);
      return a.createdAt - b.createdAt;
    });

    let running = roundMoney(state.settings.openingBalance);
    return sorted.map((entry, idx) => {
      running = roundMoney(running + entry.credit - entry.debit);
      return {
        ...entry,
        srNo: idx + 1,
        runningBalance: running,
      };
    });
  }

  function hasActiveFilter() {
    const f = state.filters;
    return Boolean(
      f.search.trim() ||
      f.from ||
      f.to ||
      f.direction !== 'all' ||
      f.type
    );
  }

  function getFilteredRows(allRows) {
    const q = state.filters.search.trim().toLowerCase();
    const { from, to, direction, type, sort } = state.filters;

    const filtered = allRows.filter((row) => {
      if (from && row.date < from) return false;
      if (to && row.date > to) return false;
      if (direction === 'debit' && row.debit <= 0) return false;
      if (direction === 'credit' && row.credit <= 0) return false;
      if (type && row.type.toLowerCase() !== type.toLowerCase()) return false;
      if (q) {
        const haystack = [
          row.srNo,
          row.date,
          formatDisplayDate(row.date),
          row.particular,
          row.type,
          row.payee,
          row.receipt,
          row.paymentMode,
          row.remark,
          row.debit || '',
          row.credit || '',
        ].join(' ').toLowerCase();
        if (!haystack.includes(q)) return false;
      }
      return true;
    });

    return sort === 'desc' ? filtered.reverse() : filtered;
  }

  /* -------------------- Rendering -------------------- */

  function renderAll() {
    applySettingsToUI();
    renderSuggestions();
    renderQuickChips();
    renderTableAndSummary();
  }

  function applySettingsToUI() {
    el.ledgerTitle.textContent = state.settings.title || "Sanjay's Daily Ledger";
    el.ledgerSubtitle.textContent = state.settings.subtitle || 'Simple transaction register';
    document.title = `${state.settings.title || "Sanjay's Daily Ledger"} — Simple Transaction Register`;

    const { symbol } = getCurrencyMeta();
    document.querySelectorAll('.curr-sym').forEach((span) => {
      span.textContent = symbol.trim();
    });

    el.ledgerTable.classList.toggle('hide-balance-col', !state.settings.showBalanceCol);
  }

  function renderSuggestions() {
    const types = uniqueSorted([...state.settings.defaultTypes, ...state.entries.map((e) => e.type)]);
    const payees = uniqueSorted(state.entries.map((e) => e.payee));
    const modes = uniqueSorted([...state.settings.defaultModes, ...state.entries.map((e) => e.paymentMode)]);
    const receipts = uniqueSorted([...state.settings.defaultModes, ...state.entries.map((e) => e.receipt)]);

    el.typeList.innerHTML = types.map((t) => `<option value="${escapeHtml(t)}"></option>`).join('');
    el.payeeList.innerHTML = payees.map((p) => `<option value="${escapeHtml(p)}"></option>`).join('');
    el.payModeList.innerHTML = modes.map((m) => `<option value="${escapeHtml(m)}"></option>`).join('');
    el.receiptList.innerHTML = receipts.map((r) => `<option value="${escapeHtml(r)}"></option>`).join('');

    // Update filter type dropdown while preserving selection
    const currentType = state.filters.type;
    const entryTypes = uniqueSorted(state.entries.map((e) => e.type));
    el.filterType.innerHTML = `<option value="">All Types</option>` +
      entryTypes.map((t) => `<option value="${escapeHtml(t)}">${escapeHtml(t)}</option>`).join('');
    el.filterType.value = entryTypes.some((t) => t.toLowerCase() === currentType.toLowerCase()) ? currentType : '';
    if (!el.filterType.value) state.filters.type = '';
  }

  function renderQuickChips() {
    const modes = state.settings.defaultModes.length ? state.settings.defaultModes : DEFAULT_SETTINGS.defaultModes;
    const selectedMode = el.inputPayMode.value.trim().toLowerCase();
    const selectedReceipt = el.inputReceipt.value.trim().toLowerCase();

    el.payModeChips.innerHTML = modes.map((m) => {
      const active = selectedMode === m.toLowerCase();
      return `<button type="button" class="chip ${active ? 'is-selected' : ''}" data-target="payMode" data-val="${escapeHtml(m)}">${escapeHtml(m)}</button>`;
    }).join('');

    el.receiptChips.innerHTML = modes.map((m) => {
      const active = selectedReceipt === m.toLowerCase();
      return `<button type="button" class="chip ${active ? 'is-selected' : ''}" data-target="receipt" data-val="${escapeHtml(m)}">${escapeHtml(m)}</button>`;
    }).join('');
  }

  function renderTableAndSummary() {
    const allRows = getChronologicalLedger();
    const rows = getFilteredRows(allRows);
    const filtered = hasActiveFilter();

    el.btnResetFilters.hidden = !filtered;

    // Totals for displayed rows
    let totalDebit = 0;
    let totalCredit = 0;
    let debitCount = 0;
    let creditCount = 0;

    for (const r of rows) {
      if (r.debit > 0) {
        totalDebit = roundMoney(totalDebit + r.debit);
        debitCount++;
      }
      if (r.credit > 0) {
        totalCredit = roundMoney(totalCredit + r.credit);
        creditCount++;
      }
    }

    const opening = roundMoney(state.settings.openingBalance);
    const netPeriod = roundMoney(totalCredit - totalDebit);
    const summaryBalance = filtered ? netPeriod : roundMoney(opening + netPeriod);

    // Summary Cards
    el.sumCredit.textContent = formatMoney(totalCredit);
    el.sumCreditCount.textContent = `${creditCount} ${creditCount === 1 ? 'entry' : 'entries'}`;

    el.sumDebit.textContent = formatMoney(totalDebit);
    el.sumDebitCount.textContent = `${debitCount} ${debitCount === 1 ? 'entry' : 'entries'}`;

    el.sumBalance.textContent = formatMoney(summaryBalance);
    el.sumBalance.classList.toggle('is-positive', summaryBalance > 0);
    el.sumBalance.classList.toggle('is-negative', summaryBalance < 0);

    if (filtered) {
      el.sumBalanceNote.textContent = 'Filtered net (Credit − Debit)';
    } else if (opening !== 0) {
      el.sumBalanceNote.textContent = `Includes opening ${formatMoney(opening)}`;
    } else {
      el.sumBalanceNote.textContent = 'Credit minus Debit';
    }

    el.sumEntries.textContent = String(rows.length);
    el.sumEntriesNote.textContent = filtered
      ? `of ${allRows.length} total`
      : (allRows.length === 1 ? '1 total entry' : `${allRows.length} total entries`);

    // Print meta line
    const rangeLabel = (state.filters.from || state.filters.to)
      ? `Date range: ${state.filters.from ? formatDisplayDate(state.filters.from) : 'Start'} to ${state.filters.to ? formatDisplayDate(state.filters.to) : 'Present'}`
      : 'All dates';
    el.printMeta.textContent = `${state.settings.title} · ${rangeLabel} · Printed ${formatDisplayDate(todayISO())}` +
      (opening !== 0 ? ` · Opening Balance: ${formatMoney(opening)}` : '');

    // Empty States
    if (allRows.length === 0) {
      el.ledgerBody.innerHTML = '';
      el.ledgerFoot.hidden = true;
      el.emptyState.hidden = false;
      el.noMatchState.hidden = true;
      return;
    }

    el.emptyState.hidden = true;

    if (rows.length === 0) {
      el.ledgerBody.innerHTML = '';
      el.ledgerFoot.hidden = true;
      el.noMatchState.hidden = false;
      return;
    }

    el.noMatchState.hidden = true;

    // Rows
    el.ledgerBody.innerHTML = rows.map((row) => {
      const isEditing = row.id === state.editingId;
      const balClass = row.runningBalance < 0 ? 'is-negative' : (row.runningBalance > 0 ? 'is-positive' : '');

      if (isEditing) {
        return `
          <tr class="is-editing" data-id="${escapeHtml(row.id)}">
            <td class="col-sr">${row.srNo}</td>
            <td class="col-date">
              <input type="date" class="inline-input" data-edit-field="date" value="${escapeHtml(row.date)}" aria-label="Edit date" />
            </td>
            <td class="col-particular">
              <input type="text" class="inline-input" data-edit-field="particular" value="${escapeHtml(row.particular)}" placeholder="Particular" aria-label="Edit particular" />
            </td>
            <td class="col-type">
              <input type="text" class="inline-input" data-edit-field="type" list="typeList" value="${escapeHtml(row.type)}" placeholder="Type" aria-label="Edit type" />
            </td>
            <td class="col-payee">
              <input type="text" class="inline-input" data-edit-field="payee" list="payeeList" value="${escapeHtml(row.payee)}" placeholder="Party" aria-label="Edit payment to whom" />
            </td>
            <td class="col-num col-debit">
              <input type="number" step="0.01" min="0" inputmode="decimal" class="inline-input is-num is-debit" data-edit-field="debit" value="${row.debit > 0 ? row.debit : ''}" placeholder="0.00" aria-label="Edit debit" />
            </td>
            <td class="col-num col-credit">
              <input type="number" step="0.01" min="0" inputmode="decimal" class="inline-input is-num is-credit" data-edit-field="credit" value="${row.credit > 0 ? row.credit : ''}" placeholder="0.00" aria-label="Edit credit" />
            </td>
            <td class="col-receipt">
              <input type="text" class="inline-input" data-edit-field="receipt" list="receiptList" value="${escapeHtml(row.receipt)}" placeholder="Receipt" aria-label="Edit receipt" />
            </td>
            <td class="col-mode">
              <input type="text" class="inline-input" data-edit-field="paymentMode" list="payModeList" value="${escapeHtml(row.paymentMode)}" placeholder="Mode" aria-label="Edit mode of payment" />
            </td>
            <td class="col-remark">
              <input type="text" class="inline-input" data-edit-field="remark" value="${escapeHtml(row.remark)}" placeholder="Remark" aria-label="Edit remark" />
            </td>
            <td class="col-num col-balance">
              <span class="val-balance ${balClass}" data-preview-balance data-orig-bal="${row.runningBalance}" data-orig-debit="${row.debit}" data-orig-credit="${row.credit}">${escapeHtml(formatMoney(row.runningBalance))}</span>
            </td>
            <td class="col-actions no-print">
              <div class="inline-actions">
                <button type="button" class="inline-btn inline-btn-save" data-action="save-inline" data-id="${escapeHtml(row.id)}" title="Save changes (Enter)">Save</button>
                <button type="button" class="inline-btn inline-btn-cancel" data-action="cancel-inline" data-id="${escapeHtml(row.id)}" title="Cancel (Esc)" aria-label="Cancel edit">✕</button>
              </div>
            </td>
          </tr>`;
      }

      const debitHtml = row.debit > 0
        ? `<span class="val-debit">${escapeHtml(formatMoney(row.debit))}</span>`
        : `<span class="val-zero">—</span>`;
      const creditHtml = row.credit > 0
        ? `<span class="val-credit">${escapeHtml(formatMoney(row.credit))}</span>`
        : `<span class="val-zero">—</span>`;
      const typeHtml = row.type
        ? `<span class="type-badge">${escapeHtml(row.type)}</span>`
        : `<span class="muted-dash">—</span>`;
      const payeeHtml = row.payee ? escapeHtml(row.payee) : `<span class="muted-dash">—</span>`;
      const receiptHtml = row.receipt ? escapeHtml(row.receipt) : `<span class="muted-dash">—</span>`;
      const modeHtml = row.paymentMode
        ? `<span class="mode-pill">${escapeHtml(row.paymentMode)}</span>`
        : `<span class="muted-dash">—</span>`;
      const remarkHtml = row.remark ? escapeHtml(row.remark) : `<span class="muted-dash">—</span>`;

      return `
        <tr data-id="${escapeHtml(row.id)}">
          <td class="col-sr">${row.srNo}</td>
          <td class="col-date" data-field="date" title="Double-click to edit">${escapeHtml(formatDisplayDate(row.date))}</td>
          <td class="col-particular" data-field="particular" title="Double-click to edit">${escapeHtml(row.particular)}</td>
          <td class="col-type" data-field="type" title="Double-click to edit">${typeHtml}</td>
          <td class="col-payee" data-field="payee" title="Double-click to edit">${payeeHtml}</td>
          <td class="col-num col-debit" data-field="debit" title="Double-click to edit">${debitHtml}</td>
          <td class="col-num col-credit" data-field="credit" title="Double-click to edit">${creditHtml}</td>
          <td class="col-receipt" data-field="receipt" title="Double-click to edit">${receiptHtml}</td>
          <td class="col-mode" data-field="paymentMode" title="Double-click to edit">${modeHtml}</td>
          <td class="col-remark" data-field="remark" title="Double-click to edit">${remarkHtml}</td>
          <td class="col-num col-balance"><span class="val-balance ${balClass}">${escapeHtml(formatMoney(row.runningBalance))}</span></td>
          <td class="col-actions no-print">
            <div class="row-actions">
              <button type="button" class="action-edit-btn" data-action="edit" data-id="${escapeHtml(row.id)}" title="Edit this row inline" aria-label="Edit Sr. No. ${row.srNo}">Edit</button>
              <button type="button" class="icon-btn" data-action="duplicate" data-id="${escapeHtml(row.id)}" title="Copy to new entry" aria-label="Duplicate Sr. No. ${row.srNo}">
                <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path></svg>
              </button>
              <button type="button" class="icon-btn is-delete" data-action="delete" data-id="${escapeHtml(row.id)}" title="Delete entry" aria-label="Delete Sr. No. ${row.srNo}">
                <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"></path><path d="M10 11v6"></path><path d="M14 11v6"></path><path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"></path></svg>
              </button>
            </div>
          </td>
        </tr>`;
    }).join('');

    // Footer totals
    el.ledgerFoot.hidden = false;
    el.footLabel.textContent = filtered ? `Filtered Totals (${rows.length} entries)` : 'Totals';
    el.footDebit.textContent = formatMoney(totalDebit);
    el.footCredit.textContent = formatMoney(totalCredit);
    el.footBalance.textContent = formatMoney(summaryBalance);
    el.footBalance.title = filtered ? 'Filtered Net (Credit − Debit)' : 'Closing Balance';
  }

  /* -------------------- Form Mode & Actions -------------------- */

  function setFormMode(mode) {
    state.formMode = mode;
    el.entryForm.classList.toggle('mode-both', mode === 'both');
    el.entryPanel.classList.toggle('is-mode-debit', mode === 'debit');
    el.entryPanel.classList.toggle('is-mode-credit', mode === 'credit');
    el.entryPanel.classList.toggle('is-mode-both', mode === 'both');

    document.querySelectorAll('.mode-btn').forEach((btn) => {
      const m = btn.dataset.mode;
      const active = m === mode;
      btn.classList.toggle('is-active', active);
      btn.classList.toggle('is-debit', active && m === 'debit');
      btn.classList.toggle('is-credit', active && m === 'credit');
      btn.setAttribute('aria-selected', String(active));
    });

    if (mode === 'debit') {
      el.debitField.hidden = false;
      el.creditField.hidden = true;
      el.payModeField.hidden = false;
      el.receiptField.hidden = true;
      el.labelPayee.textContent = 'Payment To Whom';
      el.tipPayee.dataset.tip = 'Person, shop, vendor, or company you paid money to. Past names auto-suggest as you type.';
    } else if (mode === 'credit') {
      el.debitField.hidden = true;
      el.creditField.hidden = false;
      el.payModeField.hidden = true;
      el.receiptField.hidden = false;
      el.labelPayee.textContent = 'Received From / Party';
      el.tipPayee.dataset.tip = 'Customer, client, or person who paid you. Past names auto-suggest as you type.';
    } else {
      el.debitField.hidden = false;
      el.creditField.hidden = false;
      el.payModeField.hidden = false;
      el.receiptField.hidden = false;
      el.labelPayee.textContent = 'Payment To Whom';
      el.tipPayee.dataset.tip = 'Person, shop, customer, or company involved in this transaction. Past names auto-suggest as you type.';
    }

    hideFormError();
  }

  function showFormError(msg) {
    el.formError.textContent = msg;
    el.formError.hidden = false;
  }

  function hideFormError() {
    el.formError.hidden = true;
    el.formError.textContent = '';
  }

  function resetForm(keepDate = true) {
    const savedDate = el.inputDate.value || todayISO();
    state.editingId = null;
    el.editingId.value = '';
    el.formHeading.textContent = 'New Entry';
    el.editingBadge.hidden = true;
    el.btnCancelEdit.hidden = true;
    el.btnSubmitLabel.textContent = 'Add Entry';

    el.inputDate.value = keepDate ? savedDate : todayISO();
    el.inputParticular.value = '';
    el.inputType.value = '';
    el.inputPayee.value = '';
    el.inputDebit.value = '';
    el.inputCredit.value = '';
    el.inputPayMode.value = '';
    el.inputReceipt.value = '';
    el.inputRemark.value = '';
    hideFormError();
    renderQuickChips();
    renderTableAndSummary();
  }

  function handleFormSubmit(e) {
    e.preventDefault();
    hideFormError();

    const date = el.inputDate.value.trim();
    const particular = el.inputParticular.value.trim();
    const type = el.inputType.value.trim();
    const payee = el.inputPayee.value.trim();
    const remark = el.inputRemark.value.trim();

    if (!date) {
      showFormError('Please select a date.');
      el.inputDate.focus();
      return;
    }
    if (!particular) {
      showFormError('Please enter a Particular (Narration).');
      el.inputParticular.focus();
      return;
    }

    let debit = 0;
    let credit = 0;
    let paymentMode = '';
    let receipt = '';

    if (state.formMode === 'debit') {
      debit = roundMoney(parseFloat(el.inputDebit.value));
      paymentMode = el.inputPayMode.value.trim();
      if (!(debit > 0)) {
        showFormError('Please enter a Debit amount greater than 0.');
        el.inputDebit.focus();
        return;
      }
    } else if (state.formMode === 'credit') {
      credit = roundMoney(parseFloat(el.inputCredit.value));
      receipt = el.inputReceipt.value.trim();
      if (!(credit > 0)) {
        showFormError('Please enter a Credit amount greater than 0.');
        el.inputCredit.focus();
        return;
      }
    } else {
      debit = roundMoney(parseFloat(el.inputDebit.value));
      credit = roundMoney(parseFloat(el.inputCredit.value));
      paymentMode = el.inputPayMode.value.trim();
      receipt = el.inputReceipt.value.trim();
      if (!(debit > 0) && !(credit > 0)) {
        showFormError('Please enter a Debit or Credit amount greater than 0.');
        el.inputDebit.focus();
        return;
      }
    }

    const newEntry = {
      id: genId(),
      date,
      particular,
      type,
      payee,
      debit: Math.max(0, debit),
      credit: Math.max(0, credit),
      receipt,
      paymentMode,
      remark,
      createdAt: Date.now(),
    };
    state.entries.push(newEntry);
    saveEntries();
    resetForm(true);
    renderAll();
    el.inputParticular.focus();
    showToast('Entry added.', 'Undo', () => {
      state.entries = state.entries.filter((item) => item.id !== newEntry.id);
      saveEntries();
      renderAll();
    });
  }

  function startEdit(id, focusField = 'particular') {
    const exists = state.entries.some((r) => r.id === id);
    if (!exists) return;

    state.editingId = id;
    renderTableAndSummary();

    const rowEl = el.ledgerBody.querySelector(`tr.is-editing`);
    if (rowEl) {
      const target = rowEl.querySelector(`[data-edit-field="${focusField}"]`)
        || rowEl.querySelector(`[data-edit-field="particular"]`);
      if (target) {
        target.focus();
        if (target.select && target.type !== 'date') target.select();
      }
      rowEl.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }
  }

  function cancelInlineEdit() {
    if (!state.editingId) return;
    state.editingId = null;
    renderTableAndSummary();
  }

  function saveInlineEdit(id) {
    const rowEl = el.ledgerBody.querySelector(`tr.is-editing`);
    if (!rowEl) return;

    const getVal = (field) => {
      const input = rowEl.querySelector(`[data-edit-field="${field}"]`);
      return input ? input.value.trim() : '';
    };

    const date = getVal('date');
    const particular = getVal('particular');
    const type = getVal('type');
    const payee = getVal('payee');
    const debitRaw = parseFloat(getVal('debit'));
    const creditRaw = parseFloat(getVal('credit'));
    const debit = Number.isFinite(debitRaw) && debitRaw > 0 ? roundMoney(debitRaw) : 0;
    const credit = Number.isFinite(creditRaw) && creditRaw > 0 ? roundMoney(creditRaw) : 0;
    const receipt = getVal('receipt');
    const paymentMode = getVal('paymentMode');
    const remark = getVal('remark');

    if (!date) {
      showToast('Date is required.');
      rowEl.querySelector('[data-edit-field="date"]')?.focus();
      return;
    }
    if (!particular) {
      showToast('Particular (Narration) is required.');
      rowEl.querySelector('[data-edit-field="particular"]')?.focus();
      return;
    }
    if (debit <= 0 && credit <= 0) {
      showToast('Enter a Debit or Credit amount greater than 0.');
      rowEl.querySelector('[data-edit-field="debit"]')?.focus();
      return;
    }

    const idx = state.entries.findIndex((item) => item.id === id);
    if (idx === -1) return;

    const previous = { ...state.entries[idx] };
    state.entries[idx] = {
      ...state.entries[idx],
      date,
      particular,
      type,
      payee,
      debit,
      credit,
      receipt,
      paymentMode,
      remark,
    };

    state.editingId = null;
    saveEntries();
    renderAll();
    showToast('Entry updated.', 'Undo', () => {
      const curIdx = state.entries.findIndex((item) => item.id === id);
      if (curIdx !== -1) {
        state.entries[curIdx] = previous;
        saveEntries();
        renderAll();
      }
    });
  }

  function duplicateEntry(id) {
    const row = state.entries.find((r) => r.id === id);
    if (!row) return;
    resetForm(false);

    if (row.debit > 0 && row.credit > 0) setFormMode('both');
    else if (row.credit > 0) setFormMode('credit');
    else setFormMode('debit');

    el.inputDate.value = todayISO();
    el.inputParticular.value = row.particular;
    el.inputType.value = row.type;
    el.inputPayee.value = row.payee;
    el.inputDebit.value = row.debit > 0 ? row.debit : '';
    el.inputCredit.value = row.credit > 0 ? row.credit : '';
    el.inputPayMode.value = row.paymentMode;
    el.inputReceipt.value = row.receipt;
    el.inputRemark.value = row.remark;

    renderQuickChips();
    el.entryForm.scrollIntoView({ behavior: 'smooth', block: 'center' });
    el.inputParticular.focus();
    showToast('Copied to form — adjust date or amount and click Add Entry.');
  }

  function deleteEntry(id) {
    const idx = state.entries.findIndex((r) => r.id === id);
    if (idx === -1) return;
    const removed = state.entries[idx];
    state.entries.splice(idx, 1);

    if (state.editingId === id) {
      resetForm(true);
    }

    saveEntries();
    renderAll();
    showToast(`Deleted "${removed.particular}".`, 'Undo', () => {
      state.entries.splice(idx, 0, removed);
      saveEntries();
      renderAll();
    });
  }

  /* -------------------- Date Filter Helpers -------------------- */

  function setQuickDateRange(range) {
    state.filters.range = range;
    const now = new Date();
    let from = '';
    let to = '';

    if (range === 'today') {
      from = todayISO();
      to = todayISO();
    } else if (range === 'month') {
      const y = now.getFullYear();
      const m = String(now.getMonth() + 1).padStart(2, '0');
      const lastDay = new Date(y, now.getMonth() + 1, 0).getDate();
      from = `${y}-${m}-01`;
      to = `${y}-${m}-${String(lastDay).padStart(2, '0')}`;
    } else if (range === 'lastMonth') {
      const prev = new Date(now.getFullYear(), now.getMonth() - 1, 1);
      const y = prev.getFullYear();
      const m = String(prev.getMonth() + 1).padStart(2, '0');
      const lastDay = new Date(y, prev.getMonth() + 1, 0).getDate();
      from = `${y}-${m}-01`;
      to = `${y}-${m}-${String(lastDay).padStart(2, '0')}`;
    }

    state.filters.from = from;
    state.filters.to = to;
    el.filterFrom.value = from;
    el.filterTo.value = to;
    updateDatePillUI();
    renderTableAndSummary();
  }

  function updateDatePillUI() {
    document.querySelectorAll('.pill[data-range]').forEach((btn) => {
      btn.classList.toggle('is-active', btn.dataset.range === state.filters.range);
    });
  }

  function resetAllFilters() {
    state.filters = {
      search: '',
      range: 'all',
      from: '',
      to: '',
      direction: 'all',
      type: '',
      sort: state.filters.sort,
    };
    el.searchInput.value = '';
    el.filterFrom.value = '';
    el.filterTo.value = '';
    el.filterDirection.value = 'all';
    el.filterType.value = '';
    updateDatePillUI();
    renderTableAndSummary();
  }

  /* -------------------- CSV Export & Import -------------------- */

  function csvEscape(val) {
    const s = String(val ?? '');
    if (/[",\r\n]/.test(s)) {
      return `"${s.replace(/"/g, '""')}"`;
    }
    return s;
  }

  function exportCsv() {
    const rows = getFilteredRows(getChronologicalLedger());
    if (!rows.length) {
      showToast('No entries to export.');
      return;
    }

    const headers = [
      'Sr. No.',
      'Date',
      'Particular (Narration)',
      'Type (Transaction)',
      'Payment To Whom',
      'Debit',
      'Credit',
      'Receipt (Credit)',
      'Mode of Payment (Debit)',
      'Remark',
      'Balance',
    ];

    const lines = [headers.map(csvEscape).join(',')];
    for (const r of rows) {
      lines.push([
        r.srNo,
        r.date,
        r.particular,
        r.type,
        r.payee,
        r.debit > 0 ? r.debit.toFixed(2) : '',
        r.credit > 0 ? r.credit.toFixed(2) : '',
        r.receipt,
        r.paymentMode,
        r.remark,
        r.runningBalance.toFixed(2),
      ].map(csvEscape).join(','));
    }

    // UTF-8 BOM ensures Excel opens currency/accents cleanly
    const blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const slug = (state.settings.title || 'ledger').toLowerCase().replace(/[^a-z0-9]+/g, '-');
    downloadBlob(blob, `${slug}-${todayISO()}.csv`);
    showToast(`Exported ${rows.length} ${rows.length === 1 ? 'entry' : 'entries'} to CSV.`);
  }

  function parseCsv(text) {
    const clean = text.replace(/^\uFEFF/, '');
    const rows = [];
    let row = [];
    let field = '';
    let inQuotes = false;

    for (let i = 0; i < clean.length; i++) {
      const ch = clean[i];
      const next = clean[i + 1];

      if (inQuotes) {
        if (ch === '"' && next === '"') {
          field += '"';
          i++;
        } else if (ch === '"') {
          inQuotes = false;
        } else {
          field += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === ',') {
          row.push(field);
          field = '';
        } else if (ch === '\r' && next === '\n') {
          row.push(field);
          rows.push(row);
          row = [];
          field = '';
          i++;
        } else if (ch === '\n' || ch === '\r') {
          row.push(field);
          rows.push(row);
          row = [];
          field = '';
        } else {
          field += ch;
        }
      }
    }

    if (field.length > 0 || row.length > 0) {
      row.push(field);
      rows.push(row);
    }

    return rows.filter((r) => r.some((cell) => String(cell).trim() !== ''));
  }

  function parseFlexibleDate(val) {
    const s = String(val || '').trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    // DD/MM/YYYY or DD-MM-YYYY
    const m = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
    if (m) {
      const d = m[1].padStart(2, '0');
      const mo = m[2].padStart(2, '0');
      return `${m[3]}-${mo}-${d}`;
    }
    const parsed = new Date(s);
    if (!Number.isNaN(parsed.getTime())) {
      const y = parsed.getFullYear();
      const mo = String(parsed.getMonth() + 1).padStart(2, '0');
      const d = String(parsed.getDate()).padStart(2, '0');
      return `${y}-${mo}-${d}`;
    }
    return todayISO();
  }

  function parseAmount(val) {
    const cleaned = String(val || '').replace(/[^0-9.-]/g, '');
    const num = parseFloat(cleaned);
    return Number.isFinite(num) && num > 0 ? roundMoney(num) : 0;
  }

  function handleCsvImport(file) {
    const reader = new FileReader();
    reader.onload = () => {
      const rows = parseCsv(String(reader.result || ''));
      if (rows.length < 2) {
        showToast('CSV file looks empty or missing data rows.');
        return;
      }

      const headers = rows[0].map((h) => h.trim().toLowerCase());
      const findCol = (keywords) => headers.findIndex((h) => keywords.some((kw) => h.includes(kw)));

      const colDate = findCol(['date']);
      const colParticular = findCol(['particular', 'narration', 'description']);
      const colType = findCol(['type', 'category']);
      const colPayee = findCol(['payment to', 'whom', 'payee', 'party', 'vendor']);
      const colDebit = findCol(['debit', 'dr', 'out', 'expense']);
      const colCredit = findCol(['credit', 'cr', 'in', 'income']);
      const colReceipt = findCol(['receipt']);
      const colMode = findCol(['mode', 'payment method']);
      const colRemark = findCol(['remark', 'note']);

      const imported = [];
      const baseTime = Date.now();

      for (let i = 1; i < rows.length; i++) {
        const r = rows[i];
        const particular = colParticular >= 0 ? String(r[colParticular] || '').trim() : '';
        const debit = colDebit >= 0 ? parseAmount(r[colDebit]) : 0;
        const credit = colCredit >= 0 ? parseAmount(r[colCredit]) : 0;
        if (!particular && debit === 0 && credit === 0) continue;

        imported.push({
          id: genId(),
          date: colDate >= 0 ? parseFlexibleDate(r[colDate]) : todayISO(),
          particular: particular || 'Imported entry',
          type: colType >= 0 ? String(r[colType] || '').trim() : '',
          payee: colPayee >= 0 ? String(r[colPayee] || '').trim() : '',
          debit,
          credit,
          receipt: colReceipt >= 0 ? String(r[colReceipt] || '').trim() : '',
          paymentMode: colMode >= 0 ? String(r[colMode] || '').trim() : '',
          remark: colRemark >= 0 ? String(r[colRemark] || '').trim() : '',
          createdAt: baseTime + i,
        });
      }

      if (!imported.length) {
        showToast('Could not find valid transaction rows in that CSV.');
        return;
      }

      state.entries.push(...imported);
      saveEntries();
      renderAll();
      showToast(`Imported ${imported.length} ${imported.length === 1 ? 'entry' : 'entries'} from CSV.`);
    };
    reader.readAsText(file);
  }

  /* -------------------- JSON Backup & Restore -------------------- */

  function exportJsonBackup() {
    const payload = {
      version: 1,
      exportedAt: new Date().toISOString(),
      settings: state.settings,
      entries: state.entries,
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    downloadBlob(blob, `daily-ledger-backup-${todayISO()}.json`);
    showToast('Backup downloaded.');
  }

  function importJsonBackup(file) {
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const data = JSON.parse(String(reader.result || ''));
        if (!data || !Array.isArray(data.entries)) {
          showToast('Invalid backup file format.');
          return;
        }
        if (!confirm(`Restore ${data.entries.length} entries from this backup? This will replace your current ledger entries.`)) {
          return;
        }
        state.entries = data.entries.map(normalizeEntry);
        if (data.settings && typeof data.settings === 'object') {
          state.settings = { ...DEFAULT_SETTINGS, ...data.settings };
          saveSettings();
        }
        saveEntries();
        renderAll();
        el.settingsModal.close();
        showToast(`Restored ${state.entries.length} entries.`);
      } catch {
        showToast('Could not read JSON backup file.');
      }
    };
    reader.readAsText(file);
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  /* -------------------- Sample Entries -------------------- */

  function loadSampleEntries() {
    const d = new Date();
    const daysAgo = (n) => {
      const dt = new Date(d);
      dt.setDate(dt.getDate() - n);
      return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
    };
    const now = Date.now();
    const samples = [
      {
        date: daysAgo(9),
        particular: 'Opening cash sales',
        type: 'Sales',
        payee: 'Walk-in Customers',
        debit: 0,
        credit: 25000,
        receipt: 'RCP-101 · Cash',
        paymentMode: '',
        remark: 'Week start balance',
      },
      {
        date: daysAgo(8),
        particular: 'Shop / office rent',
        type: 'Rent',
        payee: 'R. K. Properties',
        debit: 12000,
        credit: 0,
        receipt: '',
        paymentMode: 'Bank Transfer',
        remark: 'Monthly rent',
      },
      {
        date: daysAgo(6),
        particular: 'Printer paper & pens',
        type: 'Office Supplies',
        payee: 'Metro Stationery',
        debit: 850,
        credit: 0,
        receipt: '',
        paymentMode: 'UPI',
        remark: 'Bill #442',
      },
      {
        date: daysAgo(5),
        particular: 'Client invoice #108',
        type: 'Income',
        payee: 'Asha Traders',
        debit: 0,
        credit: 18500,
        receipt: 'RCP-102 · UPI',
        paymentMode: '',
        remark: 'Full payment received',
      },
      {
        date: daysAgo(3),
        particular: 'Electricity bill',
        type: 'Utilities',
        payee: 'MSEDCL',
        debit: 2340,
        credit: 0,
        receipt: '',
        paymentMode: 'UPI',
        remark: 'Auto-debit ref 9921',
      },
      {
        date: daysAgo(1),
        particular: 'Courier & dispatch charges',
        type: 'Expense',
        payee: 'FastTrack Courier',
        debit: 420,
        credit: 0,
        receipt: '',
        paymentMode: 'Cash',
        remark: '2 local parcels',
      },
      {
        date: todayISO(),
        particular: 'Daily counter collection',
        type: 'Sales',
        payee: 'Walk-in Customers',
        debit: 0,
        credit: 6400,
        receipt: 'RCP-103 · Cash',
        paymentMode: '',
        remark: 'Evening closing',
      },
    ];

    state.entries = samples.map((s, i) => ({
      id: genId(),
      ...s,
      createdAt: now + i,
    }));
    saveEntries();
    renderAll();
    showToast('Loaded 7 sample entries. Edit or delete them anytime.');
  }

  /* -------------------- Settings Modal -------------------- */

  function openSettings() {
    el.setLedgerTitle.value = state.settings.title;
    el.setLedgerSubtitle.value = state.settings.subtitle;
    el.setCurrency.value = state.settings.currency;
    el.setCustomCurrency.value = state.settings.customCurrency || '';
    el.customCurrencyWrap.hidden = state.settings.currency !== 'CUSTOM';
    el.setOpeningBalance.value = state.settings.openingBalance || '';
    el.setDefaultTypes.value = state.settings.defaultTypes.join(', ');
    el.setDefaultModes.value = state.settings.defaultModes.join(', ');
    el.setShowBalanceCol.checked = Boolean(state.settings.showBalanceCol);
    el.settingsModal.showModal();
  }

  function saveSettingsFromModal(e) {
    e.preventDefault();
    const parseList = (str, fallback) => {
      const items = str.split(',').map((s) => s.trim()).filter(Boolean);
      return items.length ? items : fallback;
    };

    state.settings = {
      title: el.setLedgerTitle.value.trim() || DEFAULT_SETTINGS.title,
      subtitle: el.setLedgerSubtitle.value.trim() || DEFAULT_SETTINGS.subtitle,
      currency: el.setCurrency.value || 'INR',
      customCurrency: el.setCustomCurrency.value.trim(),
      openingBalance: roundMoney(parseFloat(el.setOpeningBalance.value)),
      defaultTypes: parseList(el.setDefaultTypes.value, DEFAULT_SETTINGS.defaultTypes),
      defaultModes: parseList(el.setDefaultModes.value, DEFAULT_SETTINGS.defaultModes),
      showBalanceCol: el.setShowBalanceCol.checked,
    };

    saveSettings();
    el.settingsModal.close();
    renderAll();
    showToast('Settings saved.');
  }

  /* -------------------- Toast -------------------- */

  function showToast(message, actionLabel = '', actionFn = null) {
    clearTimeout(state.toastTimer);
    el.toastMessage.textContent = message;

    if (actionLabel && actionFn) {
      el.toastAction.textContent = actionLabel;
      el.toastAction.hidden = false;
      state.undoPayload = actionFn;
    } else {
      el.toastAction.hidden = true;
      state.undoPayload = null;
    }

    el.toast.hidden = false;
    state.toastTimer = setTimeout(() => {
      el.toast.hidden = true;
      state.undoPayload = null;
    }, actionLabel ? 5500 : 3200);
  }

  /* -------------------- Event Wiring -------------------- */

  function bindEvents() {
    // Mode switch
    document.querySelectorAll('.mode-btn').forEach((btn) => {
      btn.addEventListener('click', () => setFormMode(btn.dataset.mode));
    });

    // Quick chips
    const onChipClick = (e) => {
      const chip = e.target.closest('.chip');
      if (!chip) return;
      const target = chip.dataset.target;
      const val = chip.dataset.val;
      if (target === 'payMode') {
        el.inputPayMode.value = el.inputPayMode.value === val ? '' : val;
      } else {
        el.inputReceipt.value = el.inputReceipt.value === val ? '' : val;
      }
      renderQuickChips();
    };
    el.payModeChips.addEventListener('click', onChipClick);
    el.receiptChips.addEventListener('click', onChipClick);

    el.inputPayMode.addEventListener('input', renderQuickChips);
    el.inputReceipt.addEventListener('input', renderQuickChips);

    // Form submit & buttons
    el.entryForm.addEventListener('submit', handleFormSubmit);
    el.btnCancelEdit.addEventListener('click', () => resetForm(true));
    el.btnClearForm.addEventListener('click', () => resetForm(false));

    // Table actions
    el.ledgerBody.addEventListener('click', (e) => {
      const btn = e.target.closest('button[data-action]');
      if (!btn) return;
      const { action, id } = btn.dataset;
      if (action === 'edit') startEdit(id, 'particular');
      else if (action === 'save-inline') saveInlineEdit(id);
      else if (action === 'cancel-inline') cancelInlineEdit();
      else if (action === 'duplicate') duplicateEntry(id);
      else if (action === 'delete') deleteEntry(id);
    });

    // Double-click any cell to edit inline right at that field
    el.ledgerBody.addEventListener('dblclick', (e) => {
      if (e.target.closest('button, input, select')) return;
      const td = e.target.closest('td[data-field]');
      if (!td) return;
      const tr = td.closest('tr[data-id]');
      if (!tr) return;
      startEdit(tr.dataset.id, td.dataset.field);
    });

    // Live Balance preview while editing Debit/Credit inline
    el.ledgerBody.addEventListener('input', (e) => {
      const input = e.target.closest('input[data-edit-field="debit"], input[data-edit-field="credit"]');
      if (!input) return;
      const rowEl = input.closest('tr.is-editing');
      if (!rowEl) return;
      const balEl = rowEl.querySelector('[data-preview-balance]');
      if (!balEl) return;
      const origBal = Number(balEl.dataset.origBal) || 0;
      const origDebit = Number(balEl.dataset.origDebit) || 0;
      const origCredit = Number(balEl.dataset.origCredit) || 0;
      const newDebitRaw = parseFloat(rowEl.querySelector('[data-edit-field="debit"]')?.value);
      const newCreditRaw = parseFloat(rowEl.querySelector('[data-edit-field="credit"]')?.value);
      const newDebit = Number.isFinite(newDebitRaw) && newDebitRaw > 0 ? newDebitRaw : 0;
      const newCredit = Number.isFinite(newCreditRaw) && newCreditRaw > 0 ? newCreditRaw : 0;
      const preview = roundMoney(origBal - origCredit + origDebit + newCredit - newDebit);
      balEl.textContent = formatMoney(preview);
      balEl.classList.toggle('is-negative', preview < 0);
      balEl.classList.toggle('is-positive', preview > 0);
    });

    // Enter saves inline row, Escape cancels
    el.ledgerBody.addEventListener('keydown', (e) => {
      if (!e.target.closest('tr.is-editing')) return;
      if (e.key === 'Enter') {
        e.preventDefault();
        saveInlineEdit(state.editingId);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        cancelInlineEdit();
      }
    });

    // Filters
    el.searchInput.addEventListener('input', () => {
      state.filters.search = el.searchInput.value;
      renderTableAndSummary();
    });

    document.querySelectorAll('.pill[data-range]').forEach((btn) => {
      btn.addEventListener('click', () => setQuickDateRange(btn.dataset.range));
    });

    el.filterFrom.addEventListener('change', () => {
      state.filters.from = el.filterFrom.value;
      state.filters.range = 'custom';
      updateDatePillUI();
      renderTableAndSummary();
    });

    el.filterTo.addEventListener('change', () => {
      state.filters.to = el.filterTo.value;
      state.filters.range = 'custom';
      updateDatePillUI();
      renderTableAndSummary();
    });

    el.filterDirection.addEventListener('change', () => {
      state.filters.direction = el.filterDirection.value;
      renderTableAndSummary();
    });

    el.filterType.addEventListener('change', () => {
      state.filters.type = el.filterType.value;
      renderTableAndSummary();
    });

    el.sortOrder.addEventListener('change', () => {
      state.filters.sort = el.sortOrder.value;
      renderTableAndSummary();
    });

    el.btnResetFilters.addEventListener('click', resetAllFilters);
    el.btnClearFromEmpty.addEventListener('click', resetAllFilters);

    // Empty state actions
    el.btnFocusEntry.addEventListener('click', () => el.inputParticular.focus());
    el.btnLoadSamples.addEventListener('click', loadSampleEntries);

    // Topbar actions
    el.btnExportCsv.addEventListener('click', exportCsv);
    el.btnImportCsv.addEventListener('click', () => el.csvFileInput.click());
    el.csvFileInput.addEventListener('change', (e) => {
      const file = e.target.files?.[0];
      if (file) handleCsvImport(file);
      el.csvFileInput.value = '';
    });
    el.btnPrint.addEventListener('click', () => window.print());
    el.btnSettings.addEventListener('click', openSettings);

    // Settings modal
    el.btnCloseSettings.addEventListener('click', () => el.settingsModal.close());
    el.btnCancelSettings.addEventListener('click', () => el.settingsModal.close());
    el.settingsForm.addEventListener('submit', saveSettingsFromModal);
    el.setCurrency.addEventListener('change', () => {
      el.customCurrencyWrap.hidden = el.setCurrency.value !== 'CUSTOM';
    });
    el.btnExportJson.addEventListener('click', exportJsonBackup);
    el.btnImportJson.addEventListener('click', () => el.jsonFileInput.click());
    el.jsonFileInput.addEventListener('change', (e) => {
      const file = e.target.files?.[0];
      if (file) importJsonBackup(file);
      el.jsonFileInput.value = '';
    });
    el.btnClearAll.addEventListener('click', () => {
      if (!state.entries.length) {
        showToast('There are no entries to delete.');
        return;
      }
      if (!confirm(`Delete all ${state.entries.length} entries? You can undo right after.`)) return;
      const backup = [...state.entries];
      state.entries = [];
      resetForm(false);
      saveEntries();
      el.settingsModal.close();
      renderAll();
      showToast('All entries deleted.', 'Undo', () => {
        state.entries = backup;
        saveEntries();
        renderAll();
      });
    });

    // Click outside modal backdrop closes it
    el.settingsModal.addEventListener('click', (e) => {
      if (e.target === el.settingsModal) el.settingsModal.close();
    });

    // Toast action (Undo)
    el.toastAction.addEventListener('click', () => {
      if (state.undoPayload) {
        const fn = state.undoPayload;
        state.undoPayload = null;
        clearTimeout(state.toastTimer);
        el.toast.hidden = true;
        fn();
      }
    });

    // Desktop Excel database actions
    el.btnOpenExcel.addEventListener('click', () => {
      apiPost('/api/open-excel')
        .then(() => showToast(`Opening ${state.excelName}…`))
        .catch(() => showToast('Could not open Excel file.'));
    });

    const onReload = () => reloadFromExcel(false);
    el.btnReloadExcel.addEventListener('click', onReload);
    el.btnReloadFromLock.addEventListener('click', onReload);
    el.btnReloadFromExt.addEventListener('click', onReload);

    el.btnSwitchExcel.addEventListener('click', async () => {
      try {
        const snap = await apiPost('/api/choose-excel');
        if (snap.cancelled) return;
        applyServerSnapshot(snap);
        renderAll();
        showToast(`Switched database to ${state.excelName}.`);
      } catch {
        showToast('Could not switch Excel file.');
      }
    });

    el.btnNewExcel.addEventListener('click', async () => {
      try {
        const snap = await apiPost('/api/new-excel');
        if (snap.cancelled) return;
        applyServerSnapshot(snap);
        renderAll();
        showToast(`Created new Excel database: ${state.excelName}.`);
      } catch {
        showToast('Could not create new Excel file.');
      }
    });

    el.btnRevealFinder.addEventListener('click', () => {
      apiPost('/api/reveal-finder').catch(() => showToast('Could not show file location.'));
    });

    // Cloud (Google Sheets / Apps Script) actions
    el.authForm.addEventListener('submit', handleAuthSubmit);
    el.btnToggleUrlEdit.addEventListener('click', () => {
      el.authUrlGroup.hidden = false;
      el.authUrlSummary.hidden = true;
      el.authApiUrl.focus();
    });
    el.btnTogglePw.addEventListener('click', () => {
      const showing = el.authPassword.type === 'text';
      el.authPassword.type = showing ? 'password' : 'text';
      el.btnTogglePw.textContent = showing ? 'Show' : 'Hide';
      el.btnTogglePw.setAttribute('aria-label', showing ? 'Show password' : 'Hide password');
    });
    el.btnUseOffline.addEventListener('click', () => {
      try {
        localStorage.setItem(STORAGE_KEY_OFFLINE_PREF, '1');
      } catch {
        // Ignore
      }
      state.cloudMode = false;
      hideAuthOverlay();
      loadData();
      renderCloudBar();
      renderAll();
      showToast('Using offline browser storage. Connect Google Sheet anytime in Settings.');
    });
    el.btnCloudSync.addEventListener('click', () => syncFromCloud(false));
    el.btnCloudRetry.addEventListener('click', () => syncFromCloud(false));
    el.btnCloudLogout.addEventListener('click', handleCloudLogout);
    el.btnConnectCloud.addEventListener('click', () => {
      el.settingsModal.close();
      showAuthOverlay('', !getSavedCloudUrl());
    });

    window.addEventListener('focus', () => {
      checkExternalExcelChanges();
    });

    // Info tooltip buttons ('i') — hover, focus, or click
    let pinnedTipBtn = null;
    const showTipFor = (btn) => {
      const text = btn.dataset.tip;
      if (!text) return;
      el.infoTooltip.textContent = text;
      el.infoTooltip.hidden = false;
      const rect = btn.getBoundingClientRect();
      const tipRect = el.infoTooltip.getBoundingClientRect();
      const margin = 10;
      let left = rect.left + rect.width / 2 - tipRect.width / 2;
      if (left < margin) left = margin;
      if (left + tipRect.width > window.innerWidth - margin) {
        left = window.innerWidth - tipRect.width - margin;
      }
      let top = rect.top - tipRect.height - 8;
      if (top < margin) {
        top = rect.bottom + 8;
      }
      el.infoTooltip.style.left = `${Math.round(left)}px`;
      el.infoTooltip.style.top = `${Math.round(top)}px`;
    };
    const hideTip = () => {
      el.infoTooltip.hidden = true;
    };

    document.querySelectorAll('.info-btn').forEach((btn) => {
      btn.addEventListener('mouseenter', () => showTipFor(btn));
      btn.addEventListener('focus', () => showTipFor(btn));
      btn.addEventListener('mouseleave', () => {
        if (pinnedTipBtn !== btn) hideTip();
      });
      btn.addEventListener('blur', () => {
        if (pinnedTipBtn !== btn) hideTip();
      });
      btn.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopPropagation();
        if (pinnedTipBtn === btn) {
          pinnedTipBtn = null;
          hideTip();
        } else {
          pinnedTipBtn = btn;
          showTipFor(btn);
        }
      });
    });

    document.addEventListener('click', (e) => {
      if (pinnedTipBtn && !e.target.closest('.info-btn')) {
        pinnedTipBtn = null;
        hideTip();
      }
    });

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && pinnedTipBtn) {
        pinnedTipBtn = null;
        hideTip();
      }
    });

    // Helpful keyboard shortcuts
    document.addEventListener('keydown', (e) => {
      if (!el.authOverlay.hidden) return;
      if (e.key === 'Escape' && state.editingId && !el.settingsModal.open) {
        cancelInlineEdit();
      } else if (e.key === '/' && !el.settingsModal.open) {
        const tag = document.activeElement?.tagName;
        if (tag !== 'INPUT' && tag !== 'TEXTAREA' && tag !== 'SELECT') {
          e.preventDefault();
          el.searchInput.focus();
        }
      }
    });
  }

  /* -------------------- Init -------------------- */

  async function init() {
    el.inputDate.value = todayISO();
    setFormMode('debit');
    bindEvents();

    // Try connecting to the Desktop Excel Database backend first
    try {
      const res = await fetch('/api/state', { cache: 'no-store' });
      if (res.ok) {
        const snap = await res.json();
        if (snap && snap.mode === 'desktop') {
          applyServerSnapshot(snap);
          renderCloudBar();
          renderAll();
          return;
        }
      }
    } catch {
      // Static browser / GitHub Pages mode
    }

    // Cloud (Google Sheets via Apps Script) one-time login flow
    const savedUrl = getSavedCloudUrl();
    let savedToken = '';
    let savedUser = '';
    let offlinePref = false;
    try {
      savedToken = (localStorage.getItem(STORAGE_KEY_CLOUD_TOKEN) || '').trim();
      savedUser = (localStorage.getItem(STORAGE_KEY_CLOUD_USER) || '').trim();
      offlinePref = localStorage.getItem(STORAGE_KEY_OFFLINE_PREF) === '1';
    } catch {
      // Ignore storage access errors
    }

    state.cloudApiUrl = savedUrl;
    state.cloudToken = savedToken;
    state.cloudUser = savedUser;

    if (savedUrl && savedToken) {
      // Show cached data immediately while verifying token & pulling fresh rows
      state.cloudMode = true;
      loadCloudCache();
      renderCloudBar();
      renderAll();
      await syncFromCloud(true);
      return;
    }

    loadData();
    renderCloudBar();
    renderAll();

    if (!offlinePref) {
      showAuthOverlay('', !savedUrl);
    }
  }

  init();
})();
