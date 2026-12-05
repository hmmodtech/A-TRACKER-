/**
 * ============================================================================
 * A-TRACKER v2.1.0 — Modern Executive PWA Application Engine (app.js)
 * Features:
 *   - Executive Dashboard Flow: KPIs + Category-Colored Charts -> 3D Village Map
 *     -> Category Cards w/ Custom Equipment Icons & Monthly Compliance
 *     -> Unified Category Audit Report (Units Table + Defects + Criteria Questions)
 *     -> Collapsed-by-Default Complete Master Report (Lazy-Rendered)
 *   - Compact Zone-Grouped Location Selector
 *   - Native PDF, Word (.docx), 5-Sheet SharePoint Excel (.xlsx) & Outlook Email
 *   - Dual Theme (Refined Lighter Dark + Executive Light Mode) & Offline Queue
 * Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026
 * ============================================================================
 */
window.ATRApp = (function () {
  'use strict';

  var STORAGE = {
    SESSION: 'atr_session_v1',
    API_URL: 'atr_api_url_v1',
    CACHE: 'atr_bootstrap_cache_v2',
    QUEUE: 'atr_offline_queue_v1',
    THEME: 'atr_theme_v1',
    SIDEBAR_HIDDEN: 'atr_sidebar_hidden_v1',
    SIDEBAR_AUTOHIDE: 'atr_sidebar_autohide_v1'
  };

  var state = {
    token: '',
    user: null,
    config: {},
    categories: [],
    locations: [],
    questions: [],
    assets: [],
    mapLayers: [],
    matrix: {},
    latestByTag: {},
    monthlyByTag: {},
    kpis: {},
    selectedMonth: '',
    activeCategoryReport: null, // null = Dashboard Home | 'FE'/'AL'/'SD'/'CC' = Unified Category Report
    masterReportOpen: false,
    masterReportFilter: 'ALL',
    inspActiveZone: 'ASSIGNED',
    charts: { cat: null, status: null },
    qrSelected: new Set(),
    qrScanner: null,
    passportData: null,
    photoCache: {},
    newAssetPhotoBase64: '',
    editAssetPhotoBase64: '',
    insp: resetInspObj()
  };

  function resetInspObj() {
    return {
      category: '',
      location: '',
      assetTag: '',
      photoBase64: '',
      latitude: '',
      longitude: '',
      gpsAccuracy: '',
      answers: {}
    };
  }

  /* ============================ INITIALIZATION ============================ */

  document.addEventListener('DOMContentLoaded', function () {
    applyTheme(localStorage.getItem(STORAGE.THEME) || 'dark', false);
    initSidebarPreferences();
    registerServiceWorker();
    bindGlobalEvents();
    updateNetworkBadge();
    updateOfflineQueueBadge();

    var savedUrl = localStorage.getItem(STORAGE.API_URL);
    if (savedUrl) document.getElementById('loginApiUrl').value = savedUrl;

    var sess = loadSession();
    if (sess && sess.token && sess.expiresAt > Date.now()) {
      state.token = sess.token;
      state.user = sess.user;
      enterApp();
    } else {
      showLogin();
    }
  });

  function applyTheme(theme, rerenderCharts) {
    var t = theme === 'light' ? 'light' : 'dark';
    document.documentElement.setAttribute('data-theme', t);
    localStorage.setItem(STORAGE.THEME, t);

    var metaTheme = document.querySelector('meta[name="theme-color"]');
    if (metaTheme) metaTheme.setAttribute('content', t === 'light' ? '#ffffff' : '#111827');

    var icon = t === 'light' ? '\u263E' : '\u2600';
    ['themeToggleBtn', 'loginThemeToggleBtn'].forEach(function (id) {
      var el = document.getElementById(id);
      if (el) el.textContent = icon;
    });

    if (rerenderCharts && state.assets.length > 0) renderCharts();
  }

  function toggleTheme() {
    var cur = document.documentElement.getAttribute('data-theme') || 'dark';
    applyTheme(cur === 'dark' ? 'light' : 'dark', true);
  }

  function registerServiceWorker() {
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('./sw.js').catch(function () {});
    }
  }

  function getApiUrl() {
    var override = (localStorage.getItem(STORAGE.API_URL) || '').trim();
    if (override) return override;
    var cfg = (window.ATR_CONFIG && window.ATR_CONFIG.API_URL) || '';
    return cfg && cfg.indexOf('PASTE_YOUR') === -1 ? cfg.trim() : '';
  }

  async function apiCall(action, payload, silent) {
    var url = getApiUrl();
    if (!url) throw new Error('Backend API URL is not configured. Open Backend API Endpoint Configuration on the Login screen.');

    if (!silent) showLoading('Communicating with A-Tracker Server...');
    try {
      var resp = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: action, token: state.token, payload: payload || {} })
      });
      if (!resp.ok) throw new Error('Server returned HTTP ' + resp.status);
      var data = await resp.json();
      if (!data.ok) {
        if (data.code === 'UNAUTHORIZED') {
          clearSession();
          showLogin();
          toast('Session expired. Please sign in again.', 'err');
        }
        throw new Error(data.error || 'Operation failed.');
      }
      return data;
    } finally {
      if (!silent) hideLoading();
    }
  }

  /* ============================ AUTH & SESSION ============================ */

  function saveSession(token, user, expiresInMs) {
    localStorage.setItem(STORAGE.SESSION, JSON.stringify({
      token: token, user: user, expiresAt: Date.now() + (expiresInMs || 8 * 3600 * 1000)
    }));
  }

  function loadSession() {
    try { return JSON.parse(localStorage.getItem(STORAGE.SESSION) || 'null'); } catch (e) { return null; }
  }

  function clearSession() {
    state.token = '';
    state.user = null;
    localStorage.removeItem(STORAGE.SESSION);
  }

  function showLogin() {
    document.getElementById('appShell').classList.add('hidden');
    document.getElementById('loginView').classList.remove('hidden');
    if (!getApiUrl()) document.getElementById('apiConfigDetails').open = true;
  }

  async function handleLoginSubmit(ev) {
    ev.preventDefault();
    var errEl = document.getElementById('loginError');
    errEl.classList.add('hidden');

    var customUrl = document.getElementById('loginApiUrl').value.trim();
    if (customUrl) localStorage.setItem(STORAGE.API_URL, customUrl);

    if (!getApiUrl()) {
      errEl.textContent = 'Please paste your Google Apps Script Web App URL (/exec) first.';
      errEl.classList.remove('hidden');
      document.getElementById('apiConfigDetails').open = true;
      return;
    }

    try {
      var res = await apiCall('login', {
        username: document.getElementById('loginUsername').value.trim(),
        password: document.getElementById('loginPassword').value
      });
      state.token = res.token;
      state.user = res.user;
      saveSession(res.token, res.user, res.expiresInMs);
      document.getElementById('loginPassword').value = '';
      enterApp();
    } catch (err) {
      errEl.textContent = err.message;
      errEl.classList.remove('hidden');
    }
  }

  async function enterApp() {
    document.getElementById('loginView').classList.add('hidden');
    document.getElementById('appShell').classList.remove('hidden');
    applyRoleVisibility();
    await loadBootstrap();
    handleDeepLinkTag();
  }

  async function loadBootstrap(silent) {
    try {
      var data = await apiCall('getBootstrap', {}, silent);
      applyBootstrapData(data);
      localStorage.setItem(STORAGE.CACHE, JSON.stringify(data));
    } catch (err) {
      var cached = null;
      try { cached = JSON.parse(localStorage.getItem(STORAGE.CACHE) || 'null'); } catch (e) {}
      if (cached && !navigator.onLine) {
        applyBootstrapData(cached);
        toast('Offline Mode: Loaded cached village assets.', 'ok');
      } else {
        toast('Sync Error: ' + err.message, 'err');
      }
    }
  }

  function applyBootstrapData(data) {
    state.user = data.user || state.user;
    state.config = data.config || {};
    state.categories = data.categories || [];
    state.locations = data.locations || [];
    state.questions = data.questions || [];
    state.assets = data.assets || [];
    state.mapLayers = data.mapLayers || [];
    state.matrix = data.matrix || {};
    state.latestByTag = data.latestByTag || {};
    state.monthlyByTag = data.monthlyByTag || {};
    state.kpis = data.kpis || {};

    if (!state.selectedMonth) {
      state.selectedMonth = state.kpis.currentMonthKey || new Date().toISOString().slice(0, 7);
    }
    var dashMonthEl = document.getElementById('dashMonthSelect');
    if (dashMonthEl) dashMonthEl.value = state.selectedMonth;

    var title = state.config.APP_TITLE || 'A-Tracker';
    document.getElementById('hdrAppTitle').textContent = title.toUpperCase();
    document.getElementById('hdrSiteName').textContent = state.config.SITE_NAME || 'SOS Gaza Village';
    document.getElementById('hdrUserName').textContent = state.user ? state.user.fullName : 'User';
    document.getElementById('hdrUserRole').textContent = state.user ? state.user.role : '';
    document.getElementById('sideUserSummary').textContent = state.user ? (state.user.fullName + ' (' + state.user.role + ')') : 'SOS Gaza Security';

    var footerText = state.config.FOOTER_TEXT || window.ATR_CONFIG.DEFAULT_FOOTER;
    document.querySelectorAll('[data-footer-text]').forEach(function (el) { el.textContent = footerText; });

    applyRoleVisibility();
    renderDashboard();
    initInspectionMeta();
    renderTagStudio();
    renderReportsView();
    if (state.user && state.user.role === 'ADMIN') renderAdminStudio();

    // Refresh 3D maps smoothly
    if (window.ATRMap) {
      window.ATRMap.initDashboardMap(state, { toast: toast });
      window.ATRMap.refreshAll(state);
    }
  }

  function applyRoleVisibility() {
    var role = state.user ? state.user.role : 'VIEWER';
    document.querySelectorAll('[data-roles]').forEach(function (el) {
      var allowed = el.getAttribute('data-roles').split(',');
      el.classList.toggle('hidden', allowed.indexOf(role) === -1);
    });
  }

  function handleDeepLinkTag() {
    var tag = new URLSearchParams(window.location.search).get('tag');
    if (tag) {
      var cleanTag = tag.trim().toUpperCase();
      if (findAsset(cleanTag)) openPassport(cleanTag);
    }
  }

  /* ============================ NAVIGATION ============================ */

  function isDesktopLayout() {
    return window.innerWidth > 900;
  }

  function initSidebarPreferences() {
    var autoHide = localStorage.getItem(STORAGE.SIDEBAR_AUTOHIDE) === '1';
    var hidden = localStorage.getItem(STORAGE.SIDEBAR_HIDDEN) === '1';
    if (autoHide) hidden = true;
    applySidebarPrefs(hidden, autoHide);

    var nav = document.getElementById('sidebarNav');
    if (nav) {
      nav.addEventListener('mouseleave', function () {
        if (isDesktopLayout() && localStorage.getItem(STORAGE.SIDEBAR_AUTOHIDE) === '1') {
          var sb = document.querySelector('.shell-body');
          if (sb) { sb.classList.remove('sidebar-peek'); sb.classList.add('sidebar-hidden'); }
        }
      });
    }
  }

  function applySidebarPrefs(hidden, autoHide) {
    var sb = document.querySelector('.shell-body');
    if (sb) {
      sb.classList.toggle('sidebar-autohide', Boolean(autoHide));
      sb.classList.toggle('sidebar-hidden', Boolean(hidden));
      if (hidden) sb.classList.remove('sidebar-peek');
    }
    ['sidebarAutoHideChk', 'settingsAutoHideSidebarChk'].forEach(function (id) {
      var el = document.getElementById(id);
      if (el) el.checked = Boolean(autoHide);
    });
    localStorage.setItem(STORAGE.SIDEBAR_AUTOHIDE, autoHide ? '1' : '0');
    localStorage.setItem(STORAGE.SIDEBAR_HIDDEN, hidden ? '1' : '0');
  }

  function toggleSidebar(forceState) {
    var nav = document.getElementById('sidebarNav');
    var bd = document.getElementById('sidebarBackdrop');
    var sb = document.querySelector('.shell-body');

    if (isDesktopLayout()) {
      var autoHide = localStorage.getItem(STORAGE.SIDEBAR_AUTOHIDE) === '1';
      if (autoHide) {
        var shouldShow = forceState !== undefined ? forceState : !sb.classList.contains('sidebar-peek');
        sb.classList.toggle('sidebar-peek', shouldShow);
        sb.classList.toggle('sidebar-hidden', !shouldShow);
      } else {
        var currentlyHidden = sb.classList.contains('sidebar-hidden');
        var nextHidden = forceState !== undefined ? !forceState : !currentlyHidden;
        applySidebarPrefs(nextHidden, false);
      }
      setTimeout(function () { if (window.ATRMap) window.ATRMap.refreshAll(state); }, 250);
      return;
    }

    var open = forceState !== undefined ? forceState : !nav.classList.contains('open');
    nav.classList.toggle('open', open);
    bd.classList.toggle('hidden', !open);
  }

  function switchView(viewName) {
    document.querySelectorAll('.nav-item').forEach(function (b) {
      b.classList.toggle('active', b.getAttribute('data-view') === viewName);
    });
    document.querySelectorAll('.view-pane').forEach(function (p) {
      p.classList.toggle('active', p.id === 'view-' + viewName);
    });
    if (!isDesktopLayout() || localStorage.getItem(STORAGE.SIDEBAR_AUTOHIDE) === '1') toggleSidebar(false);

    if (viewName === 'dashboard') {
      if (window.ATRMap && !state.activeCategoryReport) {
        setTimeout(function () { window.ATRMap.initDashboardMap(state, { toast: toast }); }, 100);
      }
    } else if (viewName === 'map') {
      window.ATRMap.initStudioMap(state, {
        toast: toast,
        onSavePin: saveMapPinToServer,
        onSaveLayer: saveMapLayerToServer,
        onDeleteLayer: deleteMapLayerOnServer
      });
    } else if (viewName === 'inspect') {
      renderInspectionCategories();
    } else if (viewName === 'reports') {
      renderReportsView();
    } else if (viewName === 'admin' && state.user && state.user.role === 'ADMIN') {
      renderAdminStudio();
      loadAdminUsers();
    }
  }

  /* ============================ MONTHLY METRICS RESOLVER ============================ */

  function getAssetMonthlyState(asset, monthKey) {
    var mRec = (state.monthlyByTag[asset.assetTag] && state.monthlyByTag[asset.assetTag][monthKey]) || null;
    var lRec = state.latestByTag[asset.assetTag] || null;
    var rec = mRec || lRec;
    var status = mRec ? mRec.status : (asset.lastStatus || 'PENDING');
    var checkedInMonth = Boolean(mRec || (asset.lastInspectionDate && asset.lastInspectionDate.indexOf(monthKey) === 0));
    var defects = rec ? (rec.criticalFailures || '') : '';
    var remarks = rec ? (rec.remarks || '') : '';
    return {
      status: status,
      checkedInMonth: checkedInMonth,
      date: mRec ? mRec.date : (asset.lastInspectionDate || '—'),
      defects: defects,
      remarks: remarks,
      qaList: rec && rec.qaList ? rec.qaList : [],
      hasIssue: status === 'FAIL' || Boolean(defects) || Boolean(remarks)
    };
  }

  function computeDashboardMetrics(monthKey) {
    var active = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE'; });
    var total = active.length, checked = 0, passed = 0, failed = 0, expiring = 0, pinned = 0, issues = 0;

    active.forEach(function (a) {
      var st = getAssetMonthlyState(a, monthKey);
      if (st.checkedInMonth) checked++;
      if (st.status === 'PASS') passed++;
      else if (st.status === 'FAIL') failed++;
      if (st.hasIssue) issues++;
      if (a.daysToExpiry !== '' && Number(a.daysToExpiry) <= 30) expiring++;
      if (a.latitude !== '' && a.longitude !== '') pinned++;
    });

    var evalCnt = passed + failed;
    return {
      total: total, checked: checked, passed: passed, failed: failed,
      pending: total - evalCnt, expiring: expiring, pinned: pinned, issues: issues,
      coveragePct: total > 0 ? Math.round((checked / total) * 1000) / 10 : 0,
      compliancePct: evalCnt > 0 ? Math.round((passed / evalCnt) * 1000) / 10 : 0
    };
  }

  /* ============================ VIEW 1: MODERN COMMAND DASHBOARD ============================ */

  function renderDashboard() {
    var mKey = state.selectedMonth || state.kpis.currentMonthKey || new Date().toISOString().slice(0, 7);
    var m = computeDashboardMetrics(mKey);

    document.getElementById('dashPeriodSub').textContent =
      'Reporting Month: ' + mKey + ' | ' + (state.config.ORG_NAME || "SOS Children's Villages Palestine");

    var kpiDefs = [
      { lbl: 'Active Assets', val: m.total, sub: 'Registered units', accent: 'var(--cyan)' },
      { lbl: 'Monthly Coverage', val: m.coveragePct + '%', sub: m.checked + '/' + m.total + ' in ' + mKey, accent: 'var(--cyan)' },
      { lbl: 'Pure Compliance', val: m.compliancePct + '%', sub: m.passed + ' compliant', accent: 'var(--green)' },
      { lbl: 'Action Needed', val: m.failed, sub: 'Critical failures', accent: 'var(--red)' },
      { lbl: 'Expiring <=30d', val: m.expiring, sub: 'Refill / service', accent: 'var(--amber)' },
      { lbl: '3D GIS Pinned', val: m.pinned + '/' + m.total, sub: 'Mapped in 3D', accent: 'var(--green)' }
    ];

    document.getElementById('kpiGrid').innerHTML = kpiDefs.map(function (item) {
      return '<div class="kpi-card" style="--accent:' + item.accent + '">' +
        '<div class="kpi-label">' + item.lbl + '</div>' +
        '<div class="kpi-val">' + item.val + '</div>' +
        '<div class="kpi-sub">' + item.sub + '</div></div>';
    }).join('');

    // Update Master Report collapsed badge without rendering the full table (zero clutter!)
    var defectPill = document.getElementById('dashMasterDefectPill');
    if (defectPill) {
      if (m.issues > 0) {
        defectPill.className = 'badge badge-fail';
        defectPill.textContent = m.issues + ' Defect / Remark(s)';
      } else {
        defectPill.className = 'badge badge-pass';
        defectPill.textContent = '0 Active Issues';
      }
    }

    renderCharts();
    renderCategoryCards();

    if (state.masterReportOpen) {
      renderMasterSummaryReport();
    }

    if (state.activeCategoryReport) {
      document.getElementById('dashHomeLevel').classList.add('hidden');
      document.getElementById('dashCategoryReportLevel').classList.remove('hidden');
      renderCategoryUnifiedReport(state.activeCategoryReport);
    } else {
      document.getElementById('dashHomeLevel').classList.remove('hidden');
      document.getElementById('dashCategoryReportLevel').classList.add('hidden');
    }
  }

  /* ---- 1. Color-Coded Charts per Asset Category ---- */

  function renderCharts() {
    if (typeof Chart === 'undefined') return;
    var isLight = document.documentElement.getAttribute('data-theme') === 'light';
    var tickColor = isLight ? '#334155' : '#cbd5e1';
    var gridColor = isLight ? '#e2e8f0' : 'rgba(148,163,184,0.14)';
    var borderCol = isLight ? '#ffffff' : '#182336';
    var mKey = state.selectedMonth;
    var active = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE'; });

    var labels = [], counts = [], compPcts = [], colors = [], passedCounts = [], failedCounts = [];

    state.categories.filter(function (c) { return c.active; }).forEach(function (c) {
      var list = active.filter(function (a) { return a.category === c.code; });
      var col = window.ATRMap.getCategoryColor(c.code, state.categories);
      var p = 0, f = 0;
      list.forEach(function (a) {
        var st = getAssetMonthlyState(a, mKey).status;
        if (st === 'PASS') p++;
        else if (st === 'FAIL') f++;
      });
      var comp = (p + f) > 0 ? Math.round((p / (p + f)) * 1000) / 10 : 0;

      labels.push(c.code + ' — ' + c.name.split('/')[0].trim());
      counts.push(list.length);
      compPcts.push(comp);
      passedCounts.push(p);
      failedCounts.push(f);
      colors.push(col);
    });

    // Bar Chart: Each Asset Type in its Signature Color (Total Units + Compliance Tooltip)
    if (state.charts.cat) state.charts.cat.destroy();
    var barCanvas = document.getElementById('catChart');
    if (barCanvas) {
      state.charts.cat = new Chart(barCanvas.getContext('2d'), {
        type: 'bar',
        data: {
          labels: labels,
          datasets: [{
            label: 'Active Units',
            data: counts,
            backgroundColor: colors.map(function (hex) { return hex + 'cc'; }),
            borderColor: colors,
            borderWidth: 2,
            borderRadius: 8
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          animation: { duration: 350 },
          scales: {
            x: { ticks: { color: tickColor, font: { size: 11, weight: 'bold' } }, grid: { display: false } },
            y: { beginAtZero: true, ticks: { color: tickColor, precision: 0 }, grid: { color: gridColor } }
          },
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                afterLabel: function (ctx) {
                  var i = ctx.dataIndex;
                  return 'Compliance (' + mKey + '): ' + compPcts[i] + '% | Pass: ' + passedCounts[i] + ' | Fail: ' + failedCounts[i];
                }
              }
            }
          }
        }
      });
    }

    // Doughnut Chart: Colored per Asset Category (Shows full color-coded distribution)
    if (state.charts.status) state.charts.status.destroy();
    var donutCanvas = document.getElementById('statusChart');
    if (donutCanvas) {
      state.charts.status = new Chart(donutCanvas.getContext('2d'), {
        type: 'doughnut',
        data: {
          labels: labels,
          datasets: [{
            data: counts.map(function (n) { return n; }),
            backgroundColor: colors,
            borderColor: borderCol,
            borderWidth: 3,
            hoverOffset: 6
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          animation: { duration: 350 },
          cutout: '62%',
          plugins: {
            legend: { position: 'right', labels: { color: tickColor, font: { size: 11 }, usePointStyle: true, padding: 12 } },
            tooltip: {
              callbacks: {
                label: function (ctx) {
                  var i = ctx.dataIndex;
                  return ' ' + ctx.label + ': ' + counts[i] + ' units (' + compPcts[i] + '% compliant)';
                }
              }
            }
          }
        }
      });
    }
  }

  /* ---- 3. Category Cards w/ Custom Equipment Icons & Monthly Compliance ---- */

  function renderCategoryCards() {
    var grid = document.getElementById('categoryCardsGrid');
    var activeAssets = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE'; });
    var mKey = state.selectedMonth;
    var isAdmin = state.user && state.user.role === 'ADMIN';
    var canInspect = state.user && state.user.role !== 'VIEWER';

    grid.innerHTML = state.categories.filter(function (c) { return c.active; }).map(function (c) {
      var list = activeAssets.filter(function (a) { return a.category === c.code; });
      var col = window.ATRMap.getCategoryColor(c.code, state.categories);
      var iconSvg = window.ATRMap.getCategoryIconSvg(c.code);
      var total = list.length, pass = 0, fail = 0, checked = 0;

      list.forEach(function (a) {
        var st = getAssetMonthlyState(a, mKey);
        if (st.checkedInMonth) checked++;
        if (st.status === 'PASS') pass++;
        else if (st.status === 'FAIL') fail++;
      });

      var pend = total - pass - fail;
      var evalCnt = pass + fail;
      var compPct = evalCnt > 0 ? Math.round((pass / evalCnt) * 1000) / 10 : 0;
      var compLbl = evalCnt > 0 ? compPct + '%' : 'Not Checked';
      var barColor = evalCnt === 0 ? '#64748b' : (compPct >= 80 ? 'var(--green)' : (compPct >= 50 ? 'var(--amber)' : 'var(--red)'));

      var subMap = {};
      list.forEach(function (a) { subMap[a.subType] = (subMap[a.subType] || 0) + 1; });
      var subSummary = Object.keys(subMap).map(function (st) { return subMap[st] + ' ' + st; }).join(' • ') || 'No units registered yet';

      return '<article class="cat-card" style="--cat-color:' + esc(col) + '" onclick="window.ATRApp.openCategoryReport(\'' + esc(c.code) + '\')">' +
        '<div class="cat-card-top">' +
          '<div class="cat-icon-orb">' + iconSvg + '</div>' +
          '<div class="cat-card-title-group">' +
            '<span class="cat-code-pill">' + esc(c.code) + '</span>' +
            '<div class="cat-card-title">' + esc(c.name) + '</div>' +
          '</div>' +
          '<div class="cat-card-count">' + total + '<span>UNITS</span></div>' +
        '</div>' +
        '<div class="cat-subtypes">' + esc(subSummary) + '</div>' +
        '<div>' +
          '<div class="cat-comp-row"><span class="muted">Compliance (' + esc(mKey) + ') &bull; ' + checked + '/' + total + ' checked</span><span style="color:' + barColor + '">' + compLbl + '</span></div>' +
          '<div class="mini-bar"><div class="mini-bar-fill" style="width:' + compPct + '%;background:' + barColor + '"></div></div>' +
        '</div>' +
        '<div class="cat-metrics-strip">' +
          '<div><span class="cat-m-val" style="color:var(--green)">' + pass + '</span><span class="cat-m-lbl">Pass</span></div>' +
          '<div><span class="cat-m-val" style="color:var(--red)">' + fail + '</span><span class="cat-m-lbl">Fail</span></div>' +
          '<div><span class="cat-m-val">' + pend + '</span><span class="cat-m-lbl">Pending</span></div>' +
        '</div>' +
        '<div class="cat-card-actions" onclick="event.stopPropagation()">' +
          '<button type="button" class="btn btn-sm btn-cyan" onclick="window.ATRApp.openCategoryReport(\'' + esc(c.code) + '\')">Open Report</button>' +
          (isAdmin
            ? '<button type="button" class="btn btn-sm btn-green" onclick="window.ATRApp.openAddAssetForCategory(\'' + esc(c.code) + '\')">+ Add Asset</button>'
            : (canInspect ? '<button type="button" class="btn btn-sm btn-green" onclick="window.ATRApp.startInspectionForCategory(\'' + esc(c.code) + '\')">+ Inspect</button>' : '')) +
        '</div>' +
      '</article>';
    }).join('');
  }

  /* ---- 3B. Unified Category Report View (Replaces scattered individual cards!) ---- */

  function openCategoryReport(catCode) {
    state.activeCategoryReport = catCode;
    document.getElementById('catRepSearch').value = '';
    document.getElementById('catRepStatus').value = 'ALL';

    document.getElementById('dashHomeLevel').classList.add('hidden');
    document.getElementById('dashCategoryReportLevel').classList.remove('hidden');
    renderCategoryUnifiedReport(catCode);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function closeCategoryReport() {
    state.activeCategoryReport = null;
    document.getElementById('dashCategoryReportLevel').classList.add('hidden');
    document.getElementById('dashHomeLevel').classList.remove('hidden');
    if (window.ATRMap) setTimeout(function () { window.ATRMap.initDashboardMap(state, { toast: toast }); }, 120);
  }

  function renderCategoryUnifiedReport(catCode) {
    var cat = state.categories.find(function (c) { return c.code === catCode; });
    var col = window.ATRMap.getCategoryColor(catCode, state.categories);
    var mKey = state.selectedMonth;
    var units = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE' && a.category === catCode; });

    var iconWrap = document.getElementById('catReportIconWrap');
    iconWrap.innerHTML = window.ATRMap.getCategoryIconSvg(catCode);
    iconWrap.style.borderColor = col;
    iconWrap.style.color = col;

    document.getElementById('catReportTitle').textContent = (cat ? cat.name : catCode) + ' (' + catCode + ') — Unified Audit Report';
    document.getElementById('catReportSub').textContent = 'Reporting Month: ' + mKey + ' | ' + units.length + ' Active Units';

    // Populate location filter inside Category Report
    var locSel = document.getElementById('catRepLocation');
    var prevLoc = locSel.value;
    var uLocs = Array.from(new Set(units.map(function (a) { return a.location; }))).sort();
    locSel.innerHTML = '<option value="ALL">All Locations</option>' + uLocs.map(function (l) { return '<option value="' + esc(l) + '">' + esc(l) + '</option>'; }).join('');
    if (prevLoc && uLocs.indexOf(prevLoc) !== -1) locSel.value = prevLoc;

    // Category KPIs & Defects
    var pass = 0, fail = 0, checked = 0, defects = [];
    units.forEach(function (a) {
      var st = getAssetMonthlyState(a, mKey);
      if (st.checkedInMonth) checked++;
      if (st.status === 'PASS') pass++;
      else if (st.status === 'FAIL') fail++;
      if (st.hasIssue) defects.push({ asset: a, st: st });
    });
    var evalCnt = pass + fail;
    var compPct = evalCnt > 0 ? Math.round((pass / evalCnt) * 1000) / 10 : 0;

    document.getElementById('catReportKpis').innerHTML = [
      { lbl: 'Category Units', val: units.length, sub: checked + ' checked in ' + mKey, accent: col },
      { lbl: 'Monthly Compliance', val: evalCnt > 0 ? compPct + '%' : 'N/A', sub: pass + ' passed / ' + evalCnt + ' eval', accent: 'var(--green)' },
      { lbl: 'Failed / Critical', val: fail, sub: 'Immediate action needed', accent: 'var(--red)' },
      { lbl: 'Pending Check', val: units.length - evalCnt, sub: 'Awaiting inspection', accent: 'var(--amber)' }
    ].map(function (k) {
      return '<div class="kpi-card" style="--accent:' + k.accent + '"><div class="kpi-label">' + k.lbl + '</div><div class="kpi-val">' + k.val + '</div><div class="kpi-sub">' + k.sub + '</div></div>';
    }).join('');

    // Defects Box
    var defBox = document.getElementById('catReportDefectsBox');
    if (defects.length === 0) {
      defBox.innerHTML = '<div class="ok-banner">No critical defects or negative remarks recorded for ' + esc(cat ? cat.name : catCode) + ' in ' + esc(mKey) + '.</div>';
    } else {
      defBox.innerHTML = '<h3 class="panel-title" style="color:var(--red);margin-bottom:8px;">Active Defects &amp; Field Remarks (' + defects.length + ')</h3>' +
        defects.map(function (d) {
          return '<div class="defect-banner"><b>' + esc(d.asset.assetTag) + '</b> (' + esc(d.asset.location) + ') &mdash; <span class="badge ' + (d.st.status === 'FAIL' ? 'badge-fail' : 'badge-warn') + '">' + esc(d.st.status) + '</span>' +
            (d.st.defects ? '<div style="margin-top:4px;font-size:12px;"><b>Critical Failure:</b> ' + esc(d.st.defects) + '</div>' : '') +
            (d.st.remarks ? '<div style="margin-top:3px;font-size:12px;"><b>Remarks:</b> ' + esc(d.st.remarks) + '</div>' : '') + '</div>';
        }).join('');
    }

    renderCategoryReportTable(catCode);
  }

  function renderCategoryReportTable(catCode) {
    var mKey = state.selectedMonth;
    var q = (document.getElementById('catRepSearch').value || '').trim().toLowerCase();
    var loc = document.getElementById('catRepLocation').value;
    var stFilter = document.getElementById('catRepStatus').value;
    var canInspect = state.user && state.user.role !== 'VIEWER';
    var isAdmin = state.user && state.user.role === 'ADMIN';

    var units = state.assets.filter(function (a) {
      if (a.activeStatus !== 'ACTIVE' || a.category !== catCode) return false;
      var st = getAssetMonthlyState(a, mKey);
      if (loc !== 'ALL' && a.location !== loc) return false;
      if (stFilter === 'PASS' && st.status !== 'PASS') return false;
      if (stFilter === 'FAIL' && st.status !== 'FAIL') return false;
      if (stFilter === 'PENDING' && st.status !== 'PENDING') return false;
      if (stFilter === 'EXPIRING' && !(a.daysToExpiry !== '' && Number(a.daysToExpiry) <= 30)) return false;
      if (q) {
        var hay = (a.assetTag + ' ' + a.subType + ' ' + a.location + ' ' + a.notes + ' ' + st.defects + ' ' + st.remarks).toLowerCase();
        if (hay.indexOf(q) === -1) return false;
      }
      return true;
    });

    document.getElementById('catRepCountBadge').textContent = units.length + ' Units';
    var tbody = document.getElementById('catReportTableBody');

    if (units.length === 0) {
      tbody.innerHTML = '<tr><td colspan="9" class="muted" style="text-align:center;padding:18px;">No units match the selected filters.</td></tr>';
      return;
    }

    tbody.innerHTML = units.map(function (a) {
      var st = getAssetMonthlyState(a, mKey);
      var bCls = st.status === 'PASS' ? 'badge-pass' : (st.status === 'FAIL' ? 'badge-fail' : 'badge-pending');
      var expWarn = a.daysToExpiry !== '' && Number(a.daysToExpiry) <= 30;
      var noteTxt = [st.defects, st.remarks].filter(Boolean).join(' | ') || '—';
      return '<tr>' +
        '<td class="mono-text"><b style="color:var(--cyan)">' + esc(a.assetTag) + '</b></td>' +
        '<td><b>' + esc(a.subType) + '</b>' + (a.sizeSpecs && a.sizeSpecs !== 'TBD' ? '<div class="muted">' + esc(a.sizeSpecs) + '</div>' : '') + '</td>' +
        '<td>' + esc(a.location) + '<div class="muted">' + esc(a.floor) + (a.latitude !== '' ? ' &bull; GPS' : '') + (a.unitPhotoUrl ? ' &bull; <span style="color:var(--green)">Photo &#10003;</span>' : '') + '</div></td>' +
        '<td class="mono-text">' + esc(a.expirationDate || 'TBD') + (expWarn ? ' <span class="badge badge-warn">' + a.daysToExpiry + 'd</span>' : '') + '</td>' +
        '<td class="mono-text">' + esc(st.date) + '</td>' +
        '<td><span class="badge ' + bCls + '">' + esc(st.status) + '</span></td>' +
        '<td class="mono-text"><b>' + (a.compliancePct === null ? 'N/A' : a.compliancePct + '%') + '</b></td>' +
        '<td style="max-width:220px;font-size:11.5px;color:' + (st.hasIssue ? 'var(--red)' : 'var(--text-muted)') + ';">' + esc(noteTxt) + '</td>' +
        '<td><div class="btn-row" style="gap:4px;">' +
          (canInspect ? '<button class="btn btn-xs btn-green" onclick="window.ATRApp.startInspectionForTag(\'' + esc(a.assetTag) + '\')">Inspect</button>' : '') +
          '<button class="btn btn-xs btn-cyan" onclick="window.ATRApp.openPassport(\'' + esc(a.assetTag) + '\')">Passport</button>' +
          (canInspect ? '<button class="btn btn-xs btn-ghost" onclick="window.ATRApp.openPinOnMap(\'' + esc(a.assetTag) + '\')">GPS</button>' : '') +
          (isAdmin ? '<button class="btn btn-xs btn-ghost" onclick="window.ATRApp.openEditAssetModal(\'' + esc(a.assetTag) + '\')">Edit</button>' : '') +
        '</div></td></tr>';
    }).join('');
  }


  /* ---- 4. Collapsed-by-Default Complete Master Audit Summary (Lazy-Rendered) ---- */

  function toggleMasterReport() {
    state.masterReportOpen = !state.masterReportOpen;
    var wrap = document.getElementById('dashMasterSummaryWrap');
    var btn = document.getElementById('toggleMasterReportBtn');
    wrap.classList.toggle('hidden', !state.masterReportOpen);
    btn.textContent = state.masterReportOpen ? 'Hide Full Report' : 'Open Full Report';
    if (state.masterReportOpen) {
      renderMasterSummaryReport();
    } else {
      // Clear DOM when collapsed to keep memory & scroll super lightweight
      document.getElementById('dashMasterSummaryContainer').innerHTML = '';
    }
  }

  function renderMasterSummaryReport() {
    var container = document.getElementById('dashMasterSummaryContainer');
    var mKey = state.selectedMonth;
    var flt = state.masterReportFilter;
    var active = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE'; });

    var allDefects = [];
    active.forEach(function (a) {
      var st = getAssetMonthlyState(a, mKey);
      if (st.hasIssue) allDefects.push({ asset: a, st: st });
    });

    var defectsBanner = allDefects.length === 0
      ? '<div class="ok-banner" style="margin-bottom:14px;">All evaluated security assets are compliant — zero critical defects or negative remarks in ' + esc(mKey) + '.</div>'
      : '<div style="margin-bottom:16px;"><h4 style="color:var(--red);font-size:13px;margin-bottom:8px;">Active Defects, Critical Failures &amp; Field Remarks (' + allDefects.length + ')</h4>' +
        allDefects.map(function (d) {
          return '<div class="defect-banner"><b>' + esc(d.asset.assetTag) + '</b> [' + esc(d.asset.category) + '] — ' + esc(d.asset.location) +
            ' <span class="badge ' + (d.st.status === 'FAIL' ? 'badge-fail' : 'badge-warn') + '">' + esc(d.st.status) + '</span>' +
            (d.st.defects ? '<div style="font-size:12px;margin-top:3px;"><b>Issue / Failure:</b> ' + esc(d.st.defects) + '</div>' : '') +
            (d.st.remarks ? '<div style="font-size:12px;margin-top:2px;"><b>Remarks:</b> ' + esc(d.st.remarks) + '</div>' : '') + '</div>';
        }).join('') + '</div>';

    var sectionsHtml = state.categories.filter(function (c) { return c.active; }).map(function (c) {
      var col = window.ATRMap.getCategoryColor(c.code, state.categories);
      var catUnits = active.filter(function (a) {
        if (a.category !== c.code) return false;
        var st = getAssetMonthlyState(a, mKey);
        if (flt === 'DEFECTS' && !st.hasIssue) return false;
        if (flt === 'EXPIRING' && !(a.daysToExpiry !== '' && Number(a.daysToExpiry) <= 30)) return false;
        return true;
      });
      if (flt !== 'ALL' && catUnits.length === 0) return '';

      var unitCardsHtml = catUnits.length === 0
        ? '<div class="muted" style="padding:10px;">No active units registered in this category yet.</div>'
        : catUnits.map(function (a) {
            var st = getAssetMonthlyState(a, mKey);
            var bCls = st.status === 'PASS' ? 'badge-pass' : (st.status === 'FAIL' ? 'badge-fail' : 'badge-pending');
            var cardCls = st.status === 'FAIL' ? 'master-unit-card has-fail' : 'master-unit-card';
            var expWarn = a.daysToExpiry !== '' && Number(a.daysToExpiry) <= 30;

            var qaHtml = '';
            if (st.qaList && st.qaList.length > 0) {
              qaHtml = '<div class="table-scroll"><table class="cyber-table"><thead><tr><th>Inspection Question</th><th>Recorded Answer</th></tr></thead><tbody>' +
                st.qaList.map(function (qa) {
                  var rCls = qa.isProblem ? ' class="master-qa-row-fail"' : (qa.hasNote ? ' class="master-qa-row-warn"' : '');
                  return '<tr' + rCls + '><td>' + esc(qa.q) + '</td><td><b>' + esc(qa.a) + '</b></td></tr>';
                }).join('') + '</tbody></table></div>';
            } else {
              qaHtml = '<div class="muted" style="font-size:11.5px;">No monthly inspection answers recorded yet for this unit.</div>';
            }

            return '<div class="' + cardCls + '">' +
              '<div class="master-unit-head">' +
                '<div>' +
                  '<span class="mono-text" style="color:var(--cyan);font-weight:800;">' + esc(a.assetTag) + '</span> ' +
                  '<b>' + esc(a.subType) + '</b>' + (a.sizeSpecs && a.sizeSpecs !== 'TBD' ? ' <span class="muted">(' + esc(a.sizeSpecs) + ')</span>' : '') +
                  '<div class="muted">' + esc(a.location) + ' [' + esc(a.floor) + '] &bull; Expiry: ' + esc(a.expirationDate || 'TBD') +
                  (expWarn ? ' <span class="badge badge-warn">' + a.daysToExpiry + 'd</span>' : '') + ' &bull; Last Check: ' + esc(st.date) + '</div>' +
                '</div>' +
                '<div class="btn-row">' +
                  '<span class="badge ' + bCls + '">' + esc(st.status) + '</span>' +
                  '<button type="button" class="btn btn-xs btn-cyan" onclick="window.ATRApp.openPassport(\'' + esc(a.assetTag) + '\')">Passport &amp; QR</button>' +
                '</div>' +
              '</div>' +
              (st.defects ? '<div class="defect-banner" style="padding:7px 10px;font-size:12px;"><b>DEFECT / ISSUE:</b> ' + esc(st.defects) + '</div>' : '') +
              (st.remarks ? '<div style="padding:6px 10px;border-radius:6px;background:var(--amber-soft);border:1px solid var(--amber);color:var(--amber);font-size:12px;margin-bottom:8px;"><b>REMARKS:</b> ' + esc(st.remarks) + '</div>' : '') +
              qaHtml +
            '</div>';
          }).join('');

      return '<div class="master-cat-divider" style="--cat-color:' + esc(col) + '">' +
          '<div style="display:flex;align-items:center;gap:8px;"><span style="color:' + esc(col) + ';display:inline-flex;width:18px;height:18px;">' + window.ATRMap.getCategoryIconSvg(c.code) + '</span>' +
          '<b>' + esc(c.name) + '</b> <span class="muted">(' + catUnits.length + ' active unit(s))</span></div>' +
          '<button type="button" class="btn btn-xs btn-ghost" onclick="window.ATRApp.openCategoryReport(\'' + esc(c.code) + '\')">Category Report &rarr;</button>' +
        '</div>' + unitCardsHtml;
    }).join('');

    container.innerHTML = defectsBanner + (sectionsHtml || '<div class="muted" style="padding:12px;">No matching assets for this filter.</div>');
  }

  /* ============================ EDIT ASSET MODAL ============================ */

  function openAddAssetForCategory(catCode) {
    switchView('tags');
    var sel = document.getElementById('newAssetCategory');
    if (sel && catCode && catCode !== 'ALL') sel.value = catCode;
    document.getElementById('newAssetSubType').focus();
  }

  function startInspectionForCategory(catCode) {
    switchView('inspect');
    resetInspectionForm();
    if (catCode && catCode !== 'ALL') selectInspCategory(catCode, false);
  }

  function openEditAssetModal(tag) {
    var a = findAsset(tag);
    if (!a) return;
    document.getElementById('editAssetModalTitle').textContent = 'Edit Asset — ' + a.assetTag;
    document.getElementById('eaTag').value = a.assetTag;
    document.getElementById('eaSubType').value = a.subType;

    var locSel = document.getElementById('eaLocation');
    locSel.innerHTML = state.locations.filter(function (l) { return l.active; }).map(function (l) {
      return '<option value="' + esc(l.name) + '">' + esc(l.name) + '</option>';
    }).join('');
    if (!Array.from(locSel.options).some(function (o) { return o.value === a.location; })) {
      var extra = document.createElement('option'); extra.value = a.location; extra.textContent = a.location; locSel.appendChild(extra);
    }
    locSel.value = a.location;
    document.getElementById('eaFloor').value = a.floor || 'Outdoor';
    document.getElementById('eaSize').value = a.sizeSpecs || '';
    document.getElementById('eaExpiry').value = a.expirationDate || '';
    document.getElementById('eaNextMaint').value = a.nextMaintenance || '';
    document.getElementById('eaStatus').value = a.activeStatus || 'ACTIVE';
    document.getElementById('eaNotes').value = a.notes || '';
    state.editAssetPhotoBase64 = '';
    document.getElementById('eaUnitPhotoInput').value = '';
    document.getElementById('eaPhotoPreviewWrap').classList.add('hidden');
    if (a.unitPhotoUrl) {
      fetchUnitPhotoDataUrl(a.assetTag).then(function (u) {
        if (u && document.getElementById('eaTag').value === a.assetTag) {
          document.getElementById('eaPhotoPreview').src = u;
          document.getElementById('eaPhotoPreviewWrap').classList.remove('hidden');
        }
      });
    }
    document.getElementById('editAssetModal').classList.remove('hidden');
  }

  /* ============================ VIEW 2: PROGRESSIVE INSPECTION (COMPACT ZONE LOCATIONS) ============================ */

  function initInspectionMeta() {
    var dateEl = document.getElementById('inspDate');
    if (dateEl && !dateEl.value) dateEl.value = new Date().toISOString().slice(0, 10);
    var doneEl = document.getElementById('inspDoneBy');
    if (doneEl && !doneEl.value) {
      doneEl.value = state.config.DEFAULT_INSPECTOR || (state.user ? state.user.fullName + ' — ' + state.user.jobTitle : '');
    }
    renderInspectionCategories();
  }

  function resetInspectionForm() {
    state.insp = resetInspObj();
    state.inspActiveZone = 'ASSIGNED';
    document.getElementById('inspectionForm').reset();
    document.getElementById('inspDate').value = new Date().toISOString().slice(0, 10);
    document.getElementById('inspDoneBy').value = state.config.DEFAULT_INSPECTOR || '';
    document.getElementById('inspPhotoPreviewWrap').classList.add('hidden');
    document.getElementById('inspSelectedUnitCard').classList.add('hidden');
    document.getElementById('inspGpsDisplay').textContent = 'No coordinates captured';

    ['stepMetaCard', 'stepLocationCard', 'stepAssetCard', 'inspDynamicQuestions', 'stepSubmitCard'].forEach(function (id) {
      document.getElementById(id).classList.add('hidden');
    });
    renderInspectionCategories();
    updateInspectionProgress();
  }

  function startInspectionForTag(tag) {
    var asset = findAsset(tag);
    if (!asset) { toast('Asset not found: ' + tag, 'err'); return; }
    closeModal('passportModal');
    switchView('inspect');
    resetInspectionForm();
    selectInspCategory(asset.category, true);
    selectInspLocation(asset.location, true);
    selectInspAsset(asset.assetTag);
    toast('Loaded ' + asset.assetTag + ' for monthly inspection.', 'ok');
  }

  function renderInspectionCategories() {
    var box = document.getElementById('inspCategoryChoices');
    if (!box) return;
    box.innerHTML = state.categories.filter(function (c) { return c.active; }).map(function (c) {
      var sel = state.insp.category === c.code ? ' selected' : '';
      var col = window.ATRMap.getCategoryColor(c.code, state.categories);
      var count = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE' && a.category === c.code; }).length;
      return '<button type="button" class="choice-btn' + sel + '" data-insp-cat="' + esc(c.code) + '">' +
        '<div style="display:flex;align-items:center;gap:8px;"><span style="color:' + esc(col) + ';width:18px;height:18px;display:inline-flex;">' + window.ATRMap.getCategoryIconSvg(c.code) + '</span>' +
        '<div><div style="color:' + esc(col) + ';font-family:monospace;font-size:11px;">' + esc(c.code) + ' (' + count + ')</div><div>' + esc(c.name) + '</div></div></div></button>';
    }).join('');
    box.querySelectorAll('[data-insp-cat]').forEach(function (btn) {
      btn.addEventListener('click', function () { selectInspCategory(btn.getAttribute('data-insp-cat'), false); });
    });
  }

  function selectInspCategory(code, silentScroll) {
    state.insp.category = code;
    state.insp.location = '';
    state.insp.assetTag = '';
    state.insp.answers = {};
    state.inspActiveZone = 'ASSIGNED';
    renderInspectionCategories();

    document.getElementById('stepMetaCard').classList.remove('hidden');
    document.getElementById('stepLocationCard').classList.remove('hidden');
    document.getElementById('stepAssetCard').classList.add('hidden');
    document.getElementById('inspDynamicQuestions').classList.add('hidden');
    document.getElementById('stepSubmitCard').classList.add('hidden');

    renderInspectionLocations();
    updateInspectionProgress();
    if (!silentScroll) scrollSmooth('stepMetaCard');
  }

  function renderInspectionLocations() {
    var search = (document.getElementById('inspLocSearch').value || '').trim().toLowerCase();
    var zoneTabsEl = document.getElementById('inspZoneTabs');
    var box = document.getElementById('inspLocationChoices');
    var countBadge = document.getElementById('inspLocCountBadge');

    var unitCountMap = {};
    state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE' && a.category === state.insp.category; })
      .forEach(function (a) { unitCountMap[a.location] = (unitCountMap[a.location] || 0) + 1; });

    var activeLocs = state.locations.filter(function (l) { return l.active; });
    var locList = activeLocs.map(function (l) { return { name: l.name, zone: l.zone || 'General', floor: l.floor || 'Outdoor' }; });
    Object.keys(unitCountMap).forEach(function (uLoc) {
      if (!locList.some(function (x) { return x.name === uLoc; })) locList.push({ name: uLoc, zone: 'Assigned', floor: 'Outdoor' });
    });

    if (state.inspActiveZone === 'ASSIGNED' && Object.keys(unitCountMap).length === 0) {
      state.inspActiveZone = 'ALL';
    }

    var uniqueZones = Array.from(new Set(locList.map(function (l) { return l.zone; }))).sort();
    var zones = ['ASSIGNED', 'ALL'].concat(uniqueZones);

    zoneTabsEl.innerHTML = zones.map(function (z) {
      var cnt = z === 'ASSIGNED'
        ? locList.filter(function (x) { return Boolean(unitCountMap[x.name]); }).length
        : (z === 'ALL' ? locList.length : locList.filter(function (x) { return x.zone === z; }).length);
      var lbl = z === 'ASSIGNED' ? 'Assigned (' + cnt + ')' : (z === 'ALL' ? 'All (' + cnt + ')' : z + ' (' + cnt + ')');
      return '<button type="button" class="zone-pill' + (state.inspActiveZone === z ? ' active' : '') + '" data-insp-zone="' + esc(z) + '">' + esc(lbl) + '</button>';
    }).join('');

    zoneTabsEl.querySelectorAll('[data-insp-zone]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        state.inspActiveZone = btn.getAttribute('data-insp-zone');
        renderInspectionLocations();
      });
    });

    var filtered = locList.filter(function (item) {
      if (search && item.name.toLowerCase().indexOf(search) === -1 && item.zone.toLowerCase().indexOf(search) === -1) return false;
      if (state.inspActiveZone === 'ASSIGNED') return Boolean(unitCountMap[item.name]);
      if (state.inspActiveZone !== 'ALL' && item.zone !== state.inspActiveZone) return false;
      return true;
    });

    if (countBadge) countBadge.textContent = filtered.length + ' Location' + (filtered.length === 1 ? '' : 's');

    if (filtered.length === 0) {
      box.innerHTML = '<div class="muted" style="padding:10px;">No locations match this filter. Try "All".</div>';
      return;
    }

    // Group filtered locations neatly under clean Zone headers
    var grouped = {};
    filtered.forEach(function (item) {
      if (!grouped[item.zone]) grouped[item.zone] = [];
      grouped[item.zone].push(item);
    });

    box.innerHTML = Object.keys(grouped).sort().map(function (zoneName) {
      var items = grouped[zoneName];
      return '<div class="loc-zone-group">' +
        '<div class="loc-zone-group-title"><span>' + esc(zoneName) + '</span><span>' + items.length + '</span></div>' +
        '<div class="loc-zone-grid">' +
        items.map(function (item) {
          var cnt = unitCountMap[item.name] || 0;
          var sel = state.insp.location === item.name ? ' selected' : '';
          return '<button type="button" class="loc-item-card' + sel + '" data-insp-loc="' + esc(item.name) + '">' +
            '<div class="loc-item-main">' +
              '<span class="loc-item-name">' + esc(item.name) + '</span>' +
              '<span class="loc-item-sub">' + esc(item.floor) + '</span>' +
            '</div>' +
            '<span class="loc-item-badge' + (cnt === 0 ? ' empty' : '') + '">' + cnt + '</span>' +
          '</button>';
        }).join('') +
        '</div></div>';
    }).join('');

    box.querySelectorAll('[data-insp-loc]').forEach(function (btn) {
      btn.addEventListener('click', function () { selectInspLocation(btn.getAttribute('data-insp-loc'), false); });
    });
  }

  function selectInspLocation(locName, silentScroll) {
    state.insp.location = locName;
    state.insp.assetTag = '';
    renderInspectionLocations();
    document.getElementById('stepAssetCard').classList.remove('hidden');
    renderInspectionAssetChoices();
    updateInspectionProgress();
    if (!silentScroll) scrollSmooth('stepAssetCard');
  }

  function renderInspectionAssetChoices() {
    var box = document.getElementById('inspAssetChoices');
    var exact = state.assets.filter(function (a) {
      return a.activeStatus === 'ACTIVE' && a.category === state.insp.category && a.location === state.insp.location;
    });
    var list = exact.length > 0 ? exact : state.assets.filter(function (a) {
      return a.activeStatus === 'ACTIVE' && a.category === state.insp.category;
    });

    if (list.length === 0) {
      box.innerHTML = '<div class="muted">No active assets registered in this category yet. Register one in Tag &amp; QR Studio first.</div>';
      return;
    }

    box.innerHTML = list.map(function (a) {
      var sel = state.insp.assetTag === a.assetTag ? ' selected' : '';
      return '<button type="button" class="choice-btn' + sel + '" data-insp-tag="' + esc(a.assetTag) + '">' +
        '<div class="mono-text" style="color:var(--cyan);font-weight:800;">' + esc(a.assetTag) + '</div>' +
        '<div>' + esc(a.subType) + '</div>' +
        '<div class="muted">' + esc(a.location) + (a.notes ? ' — ' + esc(a.notes) : '') + '</div></button>';
    }).join('');

    box.querySelectorAll('[data-insp-tag]').forEach(function (btn) {
      btn.addEventListener('click', function () { selectInspAsset(btn.getAttribute('data-insp-tag')); });
    });

    if (exact.length === 1 && !state.insp.assetTag) selectInspAsset(exact[0].assetTag);
  }

  function selectInspAsset(tag) {
    var asset = findAsset(tag);
    if (!asset) return;
    state.insp.assetTag = tag;
    state.insp.answers = {};

    if (asset.expirationDate) state.insp.answers.Q_FE_002 = asset.expirationDate;
    if (asset.sizeSpecs && asset.sizeSpecs !== 'TBD') state.insp.answers.Q_FE_003 = asset.sizeSpecs;
    if (asset.subType) {
      if (asset.category === 'FE') state.insp.answers.Q_FE_004 = asset.subType;
      if (asset.category === 'AL') state.insp.answers.Q_AL_001 = asset.subType;
      if (asset.category === 'CC') state.insp.answers.Q_CC_001 = asset.subType;
    }
    if (asset.nextMaintenance) {
      state.insp.answers.Q_FE_009 = asset.nextMaintenance;
      state.insp.answers.Q_AL_007 = asset.nextMaintenance;
    }

    if (asset.latitude !== '' && asset.longitude !== '') {
      state.insp.latitude = asset.latitude;
      state.insp.longitude = asset.longitude;
      state.insp.gpsAccuracy = asset.gpsAccuracy || 'Saved Pin';
      document.getElementById('inspGpsDisplay').textContent = asset.latitude + ', ' + asset.longitude + ' (' + state.insp.gpsAccuracy + ')';
    } else {
      state.insp.latitude = ''; state.insp.longitude = ''; state.insp.gpsAccuracy = '';
      document.getElementById('inspGpsDisplay').textContent = 'No coordinates saved yet';
    }

    renderInspectionAssetChoices();
    showSelectedUnitPhotoCard(asset);
    renderDynamicQuestions(asset.category);
    document.getElementById('inspDynamicQuestions').classList.remove('hidden');
    document.getElementById('stepSubmitCard').classList.remove('hidden');
    updateInspectionProgress();
    updateLiveVerdict();
  }

  /* ---- Unit Reference Photo Engine (Auto-Stamped Tag Watermark + Secure Cache) ---- */

  function stampTagOnImageFile(file, tagLabel, subLine, callback) {
    var reader = new FileReader();
    reader.onload = function (e) {
      var img = new Image();
      img.onload = function () {
        var maxDim = 960;
        var w = img.width, h = img.height;
        if (w > maxDim || h > maxDim) {
          if (w > h) { h = Math.round(h * maxDim / w); w = maxDim; }
          else { w = Math.round(w * maxDim / h); h = maxDim; }
        }
        var canvas = document.createElement('canvas');
        canvas.width = w; canvas.height = h;
        var ctx = canvas.getContext('2d');
        ctx.drawImage(img, 0, 0, w, h);

        // Burn high-contrast Asset Tag badge directly onto the image bottom bar
        var barH = Math.max(44, Math.round(h * 0.12));
        ctx.fillStyle = 'rgba(11, 18, 32, 0.84)';
        ctx.fillRect(0, h - barH, w, barH);
        ctx.fillStyle = '#00e5ff';
        ctx.fillRect(0, h - barH, w, 3);

        var mainFont = Math.max(16, Math.round(barH * 0.42));
        ctx.font = 'bold ' + mainFont + 'px Consolas, monospace';
        ctx.fillStyle = '#00e5ff';
        ctx.textBaseline = 'middle';
        ctx.fillText(tagLabel || 'SOS-GZ-ASSET', 14, h - barH * 0.62);

        if (subLine) {
          var subFont = Math.max(11, Math.round(barH * 0.27));
          ctx.font = '600 ' + subFont + 'px Arial, sans-serif';
          ctx.fillStyle = '#e2e8f0';
          ctx.fillText(subLine.substring(0, 65), 14, h - barH * 0.24);
        }

        callback(canvas.toDataURL('image/jpeg', 0.78));
      };
      img.src = e.target.result;
    };
    reader.readAsDataURL(file);
  }

  async function fetchUnitPhotoDataUrl(tag) {
    if (state.photoCache[tag] !== undefined) return state.photoCache[tag];
    try {
      var res = await apiCall('getAssetPhoto', { assetTag: tag }, true);
      var url = res && res.hasPhoto ? res.dataUrl : '';
      state.photoCache[tag] = url;
      return url;
    } catch (e) {
      return '';
    }
  }

  async function showSelectedUnitPhotoCard(asset) {
    var card = document.getElementById('inspSelectedUnitCard');
    var imgEl = document.getElementById('inspUnitRefPhotoImg');
    var emptyEl = document.getElementById('inspUnitRefPhotoEmpty');
    if (!card || !asset) return;

    card.classList.remove('hidden');
    document.getElementById('inspUnitRefTagBadge').textContent = asset.assetTag;
    document.getElementById('inspUnitRefTitle').textContent = asset.assetTag + ' — ' + asset.subType;
    document.getElementById('inspUnitRefMeta').textContent = asset.location + ' [' + asset.floor + '] | Expiry: ' + (asset.expirationDate || 'TBD') + ' | Status: ' + (asset.lastStatus || 'PENDING');

    imgEl.classList.add('hidden');
    emptyEl.classList.remove('hidden');
    emptyEl.textContent = (asset.unitPhotoUrl || asset.lastPhotoUrl) ? 'Loading photo...' : 'No Unit Photo Yet';

    if (asset.unitPhotoUrl || asset.lastPhotoUrl) {
      var dataUrl = await fetchUnitPhotoDataUrl(asset.assetTag);
      if (dataUrl && state.insp.assetTag === asset.assetTag) {
        imgEl.src = dataUrl;
        imgEl.classList.remove('hidden');
        emptyEl.classList.add('hidden');
      } else {
        emptyEl.textContent = 'No Unit Photo Yet';
      }
    }
  }

  async function uploadQuickUnitPhoto(tag, file, onDone) {
    var asset = findAsset(tag);
    if (!asset || !file) return;
    var subLine = asset.subType + ' | ' + asset.location;
    stampTagOnImageFile(file, asset.assetTag, subLine, async function (stampedDataUrl) {
      try {
        await apiCall('uploadAssetPhoto', { assetTag: asset.assetTag, photoBase64: stampedDataUrl });
        state.photoCache[asset.assetTag] = stampedDataUrl;
        toast('Unit photo stamped with ' + asset.assetTag + ' and saved!', 'ok');
        await loadBootstrap(true);
        if (onDone) onDone(stampedDataUrl);
      } catch (err) {
        toast('Photo upload failed: ' + err.message, 'err');
      }
    });
  }

  function renderDynamicQuestions(category) {
    var container = document.getElementById('inspDynamicQuestions');
    var qs = state.questions.filter(function (q) { return q.category === category && q.active; });

    container.innerHTML = qs.map(function (q, idx) {
      var val = state.insp.answers[q.id];
      var inputHtml = '';

      if (q.fieldType === 'yes_no' || q.fieldType === 'choice') {
        var opts = q.fieldType === 'yes_no' ? ['Yes', 'No'] : (q.options || []);
        inputHtml = '<div class="choice-grid">' + opts.map(function (opt) {
          var isSel = val === opt;
          var isFail = q.isCritical && (q.failValues || []).indexOf(opt) !== -1;
          var selCls = isSel ? (isFail ? ' selected selected-fail' : ' selected selected-pass') : '';
          return '<button type="button" class="choice-btn' + selCls + '" data-qid="' + esc(q.id) + '" data-opt="' + esc(opt) + '">' + esc(opt) + '</button>';
        }).join('') + '</div>';
      } else if (q.fieldType === 'checkbox') {
        var arrVal = Array.isArray(val) ? val : [];
        inputHtml = '<div class="choice-grid">' + (q.options || []).map(function (opt) {
          return '<label class="choice-btn"><input type="checkbox" data-qchk="' + esc(q.id) + '" value="' + esc(opt) + '" ' + (arrVal.indexOf(opt) !== -1 ? 'checked' : '') + '> ' + esc(opt) + '</label>';
        }).join('') + '</div>';
      } else if (q.fieldType === 'date') {
        inputHtml = '<input type="date" data-qinput="' + esc(q.id) + '" value="' + esc(val || '') + '"' + (q.required ? ' required' : '') + '>';
      } else if (q.fieldType === 'number') {
        inputHtml = '<input type="number" step="any" data-qinput="' + esc(q.id) + '" value="' + esc(val || '') + '"' + (q.required ? ' required' : '') + '>';
      } else {
        inputHtml = '<input type="text" data-qinput="' + esc(q.id) + '" value="' + esc(val || '') + '" placeholder="Enter answer..."' + (q.required ? ' required' : '') + '>';
      }

      var showCond = shouldShowConditional(q, val);
      var condHtml = (q.condTrigger && q.condTrigger.length > 0)
        ? '<div class="cond-comment-box' + (showCond ? '' : ' hidden') + '" id="cond_' + esc(q.id) + '">' +
          '<label class="hint-text" style="color:var(--amber);font-weight:700;">' + esc(q.condLabel || 'Comments / Details') + ' (Required)</label>' +
          '<input type="text" data-qcond="' + esc(q.id) + '" value="' + esc(state.insp.answers[q.id + '__comment'] || '') + '" placeholder="Enter details..." ' + (showCond ? 'required' : '') + '>' +
          '</div>'
        : '';

      return '<div class="glass-panel q-card' + (q.isCritical ? ' q-critical' : '') + '" id="qcard_' + esc(q.id) + '">' +
        '<div class="q-head"><div class="q-title">' + (idx + 1) + '. ' + esc(q.label) + (q.required ? ' <span style="color:var(--red)">*</span>' : '') + '</div>' +
        (q.isCritical ? '<span class="crit-pill">CRITICAL</span>' : '') + '</div>' + inputHtml + condHtml + '</div>';
    }).join('');

    container.querySelectorAll('[data-qid]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var qid = btn.getAttribute('data-qid'), opt = btn.getAttribute('data-opt');
        state.insp.answers[qid] = opt;
        renderDynamicQuestions(category);
        updateInspectionProgress();
        updateLiveVerdict();
        var qObj = qs.find(function (x) { return x.id === qid; });
        if (qObj && !shouldShowConditional(qObj, opt)) {
          var nextIdx = qs.indexOf(qObj) + 1;
          if (nextIdx < qs.length) scrollSmooth('qcard_' + qs[nextIdx].id);
        }
      });
    });

    container.querySelectorAll('[data-qchk]').forEach(function (chk) {
      chk.addEventListener('change', function () {
        var qid = chk.getAttribute('data-qchk');
        state.insp.answers[qid] = Array.from(container.querySelectorAll('[data-qchk="' + qid + '"]:checked')).map(function (c) { return c.value; });
        updateInspectionProgress(); updateLiveVerdict();
      });
    });
    container.querySelectorAll('[data-qinput]').forEach(function (inp) {
      inp.addEventListener('change', function () {
        state.insp.answers[inp.getAttribute('data-qinput')] = inp.value;
        updateInspectionProgress(); updateLiveVerdict();
      });
    });
    container.querySelectorAll('[data-qcond]').forEach(function (inp) {
      inp.addEventListener('input', function () { state.insp.answers[inp.getAttribute('data-qcond') + '__comment'] = inp.value; });
    });
  }

  function shouldShowConditional(q, val) {
    if (!q.condTrigger || q.condTrigger.length === 0 || !val) return false;
    var vals = Array.isArray(val) ? val : [val];
    return vals.some(function (v) { return q.condTrigger.indexOf(v) !== -1; });
  }

  function updateInspectionProgress() {
    var pct = 0, label = 'Step 1: Select Asset Category';
    if (state.insp.category) { pct = 20; label = 'Step 2 & 3: Confirm Date & Select Location'; }
    if (state.insp.location) { pct = 35; label = 'Step 4: Select Asset Tag & Photo'; }
    if (state.insp.assetTag) {
      var qs = state.questions.filter(function (q) { return q.category === state.insp.category && q.active && q.required; });
      var answered = qs.filter(function (q) {
        var v = state.insp.answers[q.id];
        return Array.isArray(v) ? v.length > 0 : (v !== undefined && String(v).trim() !== '');
      }).length;
      pct = 40 + (qs.length > 0 ? Math.round((answered / qs.length) * 60) : 60);
      label = 'Checklist: ' + answered + ' / ' + qs.length + ' required questions';
    }
    document.getElementById('inspProgressFill').style.width = pct + '%';
    document.getElementById('inspProgressPct').textContent = pct + '%';
    document.getElementById('inspProgressLabel').textContent = label;
  }

  function updateLiveVerdict() {
    var el = document.getElementById('inspLiveVerdict');
    if (!el || !state.insp.category) return;
    var qs = state.questions.filter(function (q) { return q.category === state.insp.category && q.active && q.isCritical; });
    var fails = [];
    qs.forEach(function (q) {
      var v = state.insp.answers[q.id];
      if (v && (q.failValues || []).indexOf(String(v)) !== -1) fails.push(q.label + ' (' + v + ')');
    });
    if (fails.length > 0) {
      el.style.background = 'var(--red-soft)'; el.style.border = '1px solid var(--red)'; el.style.color = 'var(--red)';
      el.textContent = 'LIVE VERDICT: FAIL — ' + fails.length + ' Critical Issue(s): ' + fails.join(' | ');
    } else {
      el.style.background = 'var(--green-soft)'; el.style.border = '1px solid var(--green)'; el.style.color = 'var(--green)';
      el.textContent = 'LIVE VERDICT: PASS — All evaluated critical checks compliant';
    }
  }

  function handlePhotoSelected(ev) {
    var file = ev.target.files && ev.target.files[0];
    if (!file) return;
    compressImageFile(file, 1024, 0.72, function (dataUrl) {
      state.insp.photoBase64 = dataUrl;
      document.getElementById('inspPhotoPreview').src = dataUrl;
      document.getElementById('inspPhotoPreviewWrap').classList.remove('hidden');
      toast('Photo compressed and ready for upload.', 'ok');
    });
  }

  function compressImageFile(file, maxDim, quality, callback) {
    var reader = new FileReader();
    reader.onload = function (e) {
      var img = new Image();
      img.onload = function () {
        var w = img.width, h = img.height;
        if (w > maxDim || h > maxDim) {
          if (w > h) { h = Math.round(h * maxDim / w); w = maxDim; }
          else { w = Math.round(w * maxDim / h); h = maxDim; }
        }
        var canvas = document.createElement('canvas');
        canvas.width = w; canvas.height = h;
        canvas.getContext('2d').drawImage(img, 0, 0, w, h);
        callback(canvas.toDataURL('image/jpeg', quality));
      };
      img.src = e.target.result;
    };
    reader.readAsDataURL(file);
  }

  async function handleInspectionSubmit(ev) {
    ev.preventDefault();
    if (!state.insp.assetTag) { toast('Please select an Asset Tag first.', 'err'); return; }

    var qs = state.questions.filter(function (q) { return q.category === state.insp.category && q.active; });
    for (var i = 0; i < qs.length; i++) {
      var q = qs[i], val = state.insp.answers[q.id];
      if (q.required && (!val || (Array.isArray(val) && val.length === 0))) {
        toast('Missing required answer: ' + q.label, 'err');
        scrollSmooth('qcard_' + q.id); return;
      }
      if (shouldShowConditional(q, val) && !(state.insp.answers[q.id + '__comment'] || '').trim()) {
        toast('Please enter required comment for: ' + q.label, 'err');
        scrollSmooth('qcard_' + q.id); return;
      }
    }

    var payload = {
      clientId: 'OFF-' + Date.now(),
      assetTag: state.insp.assetTag,
      inspectionDate: document.getElementById('inspDate').value,
      doneBy: document.getElementById('inspDoneBy').value.trim(),
      location: state.insp.location,
      photoBase64: state.insp.photoBase64,
      latitude: state.insp.latitude,
      longitude: state.insp.longitude,
      gpsAccuracy: state.insp.gpsAccuracy,
      generalComments: document.getElementById('inspGeneralComments').value.trim(),
      answers: state.insp.answers
    };

    if (!navigator.onLine) {
      enqueueOfflineInspection(payload);
      toast('Saved offline! Will sync when internet returns.', 'ok');
      resetInspectionForm(); return;
    }

    try {
      var res = await apiCall('submitInspection', payload);
      toast('Inspection saved (' + res.overallStatus + ') — ' + res.inspectionId, res.overallStatus === 'PASS' ? 'ok' : 'err');
      resetInspectionForm();
      await loadBootstrap(true);
      switchView('dashboard');
    } catch (err) {
      if (!navigator.onLine || String(err.message).indexOf('Failed to fetch') !== -1) {
        enqueueOfflineInspection(payload);
        toast('Network unavailable — queued offline safely.', 'ok');
        resetInspectionForm();
      } else {
        toast('Submission Error: ' + err.message, 'err');
      }
    }
  }

  /* ---- Offline Queue ---- */

  function getOfflineQueue() {
    try { return JSON.parse(localStorage.getItem(STORAGE.QUEUE) || '[]'); } catch (e) { return []; }
  }
  function enqueueOfflineInspection(item) {
    var q = getOfflineQueue(); q.push(item);
    localStorage.setItem(STORAGE.QUEUE, JSON.stringify(q));
    updateOfflineQueueBadge();
  }
  function updateOfflineQueueBadge() {
    var q = getOfflineQueue();
    document.getElementById('offlineQueueCount').textContent = q.length;
    document.getElementById('syncQueueBtn').classList.toggle('hidden', q.length === 0);
  }
  async function syncOfflineQueueNow() {
    var q = getOfflineQueue();
    if (q.length === 0) return;
    if (!navigator.onLine) { toast('Still offline. Connect to internet to sync.', 'err'); return; }
    try {
      var res = await apiCall('syncOfflineQueue', { items: q });
      var failedIds = new Set(res.results.filter(function (r) { return !r.ok; }).map(function (r) { return r.clientId; }));
      localStorage.setItem(STORAGE.QUEUE, JSON.stringify(q.filter(function (item) { return failedIds.has(item.clientId); })));
      updateOfflineQueueBadge();
      toast('Synced ' + res.synced + ' / ' + res.total + ' offline inspection(s).', 'ok');
      await loadBootstrap(true);
    } catch (err) { toast('Queue sync failed: ' + err.message, 'err'); }
  }

  /* ============================ MAP CALLBACKS ============================ */

  function openPinOnMap(tag) {
    switchView('map');
    setTimeout(function () { window.ATRMap.focusAndPinAsset(tag, null); }, 250);
  }
  async function saveMapPinToServer(pin, onDone) {
    try {
      await apiCall('updateAssetGPS', { assetTag: pin.tag, latitude: pin.lat, longitude: pin.lng, gpsAccuracy: pin.accuracy, floor: pin.floor });
      toast('Saved 3D GPS coordinates for ' + pin.tag + '!', 'ok');
      if (onDone) onDone();
      await loadBootstrap(true);
    } catch (err) { toast('Failed to save GPS: ' + err.message, 'err'); }
  }
  async function saveMapLayerToServer(layerObj, onDone) {
    try {
      await apiCall('saveMapLayer', layerObj);
      toast('Saved map layer: ' + layerObj.name, 'ok');
      if (onDone) onDone();
      await loadBootstrap(true);
    } catch (err) { toast('Failed to save map layer: ' + err.message, 'err'); }
  }
  async function deleteMapLayerOnServer(layerId) {
    if (!confirm('Delete this map layer permanently?')) return;
    try {
      await apiCall('deleteMapLayer', { id: layerId });
      toast('Map layer deleted.', 'ok');
      await loadBootstrap(true);
    } catch (err) { toast('Delete failed: ' + err.message, 'err'); }
  }

  /* ============================ VIEW 4: TAG & QR STUDIO ============================ */

  function renderTagStudio() {
    var catSel = document.getElementById('newAssetCategory');
    var qrCat = document.getElementById('qrCatFilter');
    var locSel = document.getElementById('newAssetLocation');

    if (catSel) {
      var prev = catSel.value;
      catSel.innerHTML = state.categories.filter(function (c) { return c.active; }).map(function (c) {
        return '<option value="' + esc(c.code) + '">' + esc(c.code) + ' — ' + esc(c.name) + ' (Next #' + c.nextNumber + ')</option>';
      }).join('');
      if (prev) catSel.value = prev;
    }
    if (qrCat) {
      var prevQ = qrCat.value;
      qrCat.innerHTML = '<option value="ALL">All Categories</option>' +
        state.categories.map(function (c) { return '<option value="' + esc(c.code) + '">' + esc(c.code) + ' — ' + esc(c.name) + '</option>'; }).join('');
      if (prevQ) qrCat.value = prevQ;
    }
    if (locSel) {
      // Group locations cleanly by Zone inside <optgroup>
      var byZone = {};
      state.locations.filter(function (l) { return l.active; }).forEach(function (l) {
        var z = l.zone || 'General';
        if (!byZone[z]) byZone[z] = [];
        byZone[z].push(l);
      });
      locSel.innerHTML = Object.keys(byZone).sort().map(function (z) {
        return '<optgroup label="' + esc(z) + '">' +
          byZone[z].map(function (l) { return '<option value="' + esc(l.name) + '">' + esc(l.name) + '</option>'; }).join('') +
          '</optgroup>';
      }).join('');
    }
    renderQrSelectorAndGrid();
  }

  function renderQrSelectorAndGrid() {
    var cat = (document.getElementById('qrCatFilter') || {}).value || 'ALL';
    var active = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE' && (cat === 'ALL' || a.category === cat); });

    var chipBox = document.getElementById('qrTagSelector');
    chipBox.innerHTML = active.map(function (a) {
      return '<button type="button" class="qr-chip' + (state.qrSelected.has(a.assetTag) ? ' active' : '') + '" data-qr-chip="' + esc(a.assetTag) + '">' + esc(a.assetTag) + '</button>';
    }).join('');

    chipBox.querySelectorAll('[data-qr-chip]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var t = btn.getAttribute('data-qr-chip');
        if (state.qrSelected.has(t)) state.qrSelected.delete(t); else state.qrSelected.add(t);
        renderQrSelectorAndGrid();
      });
    });

    var preview = document.getElementById('qrPrintPreview');
    var selectedAssets = state.assets.filter(function (a) { return state.qrSelected.has(a.assetTag); });
    if (selectedAssets.length === 0) {
      preview.innerHTML = '<div class="muted">Select one or more Asset Tags above to generate printable QR stickers.</div>';
      return;
    }

    var baseUrl = (state.config.FRONTEND_BASE_URL || (window.location.origin + window.location.pathname)).replace(/\?.*$/, '');
    preview.innerHTML = selectedAssets.map(function (a) {
      return '<div class="qr-sticker"><div class="qr-sticker-org">SOS GAZA — SECURITY ASSET</div>' +
        '<div class="qr-sticker-tag">' + esc(a.assetTag) + '</div>' +
        '<div class="qr-sticker-qr" id="qr_box_' + esc(a.assetTag) + '"></div>' +
        '<div class="qr-sticker-meta">' + esc(a.category) + ' | ' + esc(a.subType) + '</div>' +
        '<div class="qr-sticker-loc">' + esc(a.location) + '</div></div>';
    }).join('');

    if (typeof QRCode !== 'undefined') {
      selectedAssets.forEach(function (a) {
        var el = document.getElementById('qr_box_' + a.assetTag);
        if (el) new QRCode(el, { text: baseUrl + '?tag=' + encodeURIComponent(a.assetTag), width: 108, height: 108, correctLevel: QRCode.CorrectLevel.M });
      });
    }
  }

  async function handleCreateAssetSubmit(ev) {
    ev.preventDefault();
    var payload = {
      category: document.getElementById('newAssetCategory').value,
      subType: document.getElementById('newAssetSubType').value.trim(),
      location: document.getElementById('newAssetLocation').value,
      floor: document.getElementById('newAssetFloor').value,
      sizeSpecs: document.getElementById('newAssetSize').value.trim() || 'TBD',
      installDate: document.getElementById('newAssetInstallDate').value,
      expirationDate: document.getElementById('newAssetExpiryDate').value,
      notes: document.getElementById('newAssetNotes').value.trim(),
      unitPhotoBase64: state.newAssetPhotoBase64
    };
    try {
      var res = await apiCall('createAsset', payload);
      toast('Generated Unique Asset Tag: ' + res.assetTag, 'ok');
      document.getElementById('createAssetForm').reset();
      state.newAssetPhotoBase64 = '';
      document.getElementById('newAssetPhotoPreviewWrap').classList.add('hidden');
      state.qrSelected.add(res.assetTag);
      await loadBootstrap(true);
    } catch (err) { toast('Failed to create asset: ' + err.message, 'err'); }
  }

  /* ============================ VIEW 5: REPORTS, PDF, WORD (.DOCX) & OUTLOOK ============================ */

  function renderReportsView() {
    var mInp = document.getElementById('reportMonthInput');
    if (mInp && !mInp.value) mInp.value = state.selectedMonth || new Date().toISOString().slice(0, 7);

    var scopeSel = document.getElementById('reportScopeSelect');
    if (scopeSel) {
      var prev = scopeSel.value;
      scopeSel.innerHTML = '<option value="MASTER">Complete Master Report (All Categories)</option>' +
        state.categories.filter(function (c) { return c.active; }).map(function (c) {
          return '<option value="' + esc(c.code) + '">' + esc(c.code) + ' — ' + esc(c.name) + ' Report</option>';
        }).join('');
      if (prev) scopeSel.value = prev;
    }
    buildOutlookEmailPreview();
  }

  function buildOutlookEmailPreview() {
    var includeGps = document.getElementById('optIncludeGpsEmail').checked;
    var monthKey = document.getElementById('reportMonthInput').value || state.selectedMonth || '';
    var m = computeDashboardMetrics(monthKey);
    var active = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE'; });
    var failed = active.filter(function (a) { return getAssetMonthlyState(a, monthKey).status === 'FAIL'; });
    var expiring = active.filter(function (a) { return a.daysToExpiry !== '' && Number(a.daysToExpiry) <= 30; });

    document.getElementById('emailSubjectPreview').value =
      (state.config.EMAIL_SUBJECT_PREFIX || '[SOS Gaza Security] Monthly Fixed Assets Compliance Report') + ' — ' + monthKey;

    var catRows = state.categories.filter(function (c) { return c.active; }).map(function (c) {
      var list = active.filter(function (a) { return a.category === c.code; });
      if (list.length === 0) return '';
      var p = 0, f = 0;
      list.forEach(function (a) {
        var st = getAssetMonthlyState(a, monthKey).status;
        if (st === 'PASS') p++; else if (st === 'FAIL') f++;
      });
      var rate = (p + f) > 0 ? ((p / (p + f)) * 100).toFixed(1) + '%' : 'N/A';
      return '<tr><td style="padding:6px;border:1px solid #d1d5db;"><b>' + esc(c.code) + '</b> — ' + esc(c.name) + '</td>' +
        '<td style="padding:6px;border:1px solid #d1d5db;text-align:center;">' + list.length + '</td>' +
        '<td style="padding:6px;border:1px solid #d1d5db;text-align:center;color:#15803d;"><b>' + p + '</b></td>' +
        '<td style="padding:6px;border:1px solid #d1d5db;text-align:center;color:#b91c1c;"><b>' + f + '</b></td>' +
        '<td style="padding:6px;border:1px solid #d1d5db;text-align:center;"><b>' + rate + '</b></td></tr>';
    }).join('');

    var failRows = failed.length === 0
      ? '<p style="color:#15803d;"><b>No critical asset failures recorded.</b></p>'
      : '<table style="width:100%;border-collapse:collapse;font-size:12px;margin-bottom:12px;"><thead><tr style="background:#7f1d1d;color:#fff;">' +
        '<th style="padding:6px;text-align:left;">Asset Tag</th><th style="padding:6px;text-align:left;">Location</th><th style="padding:6px;text-align:left;">Defect / Failure</th>' +
        (includeGps ? '<th style="padding:6px;text-align:left;">Map</th>' : '') + '</tr></thead><tbody>' +
        failed.map(function (a) {
          var st = getAssetMonthlyState(a, monthKey);
          var mapCell = includeGps ? '<td style="padding:6px;border:1px solid #e5e7eb;">' + (a.latitude !== '' ? '<a href="https://www.google.com/maps?q=' + a.latitude + ',' + a.longitude + '">Open</a>' : '—') + '</td>' : '';
          return '<tr><td style="padding:6px;border:1px solid #e5e7eb;"><b>' + esc(a.assetTag) + '</b> (' + esc(a.subType) + ')</td>' +
            '<td style="padding:6px;border:1px solid #e5e7eb;">' + esc(a.location) + '</td>' +
            '<td style="padding:6px;border:1px solid #e5e7eb;color:#b91c1c;">' + esc(st.defects || st.remarks || 'Failed critical check') + '</td>' + mapCell + '</tr>';
        }).join('') + '</tbody></table>';

    var expHtml = expiring.length === 0 ? '' :
      '<h4 style="color:#b45309;margin:12px 0 6px;">Assets Expiring Within 30 Days (' + expiring.length + ')</h4><ul>' +
      expiring.map(function (a) { return '<li><b>' + esc(a.assetTag) + '</b> (' + esc(a.subType) + ' — ' + esc(a.location) + '): Expires <b>' + esc(a.expirationDate) + '</b> (' + a.daysToExpiry + ' days)</li>'; }).join('') + '</ul>';

    var intro = esc(state.config.EMAIL_INTRO || 'Dear Management Team,').replace(/\n/g, '<br>');
    var sig = esc(state.config.EMAIL_SIGNATURE || 'Best regards,\nAhmad Abu Jami').replace(/\n/g, '<br>');
    var footer = esc(state.config.FOOTER_TEXT || window.ATR_CONFIG.DEFAULT_FOOTER);

    document.getElementById('emailHtmlPreview').innerHTML =
      '<div style="font-family:Arial,Helvetica,sans-serif;color:#111827;font-size:13px;line-height:1.5;">' +
      '<p>' + intro + '</p>' +
      '<table style="width:100%;border-collapse:collapse;margin:12px 0;font-size:12px;"><tr>' +
      '<td style="padding:8px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;"><div style="font-size:16px;font-weight:bold;">' + m.total + '</div><div style="font-size:10px;color:#475569;">ACTIVE ASSETS</div></td>' +
      '<td style="padding:8px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;"><div style="font-size:16px;font-weight:bold;color:#005691;">' + m.coveragePct + '%</div><div style="font-size:10px;color:#475569;">MONTHLY COVERAGE</div></td>' +
      '<td style="padding:8px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;"><div style="font-size:16px;font-weight:bold;color:#15803d;">' + m.compliancePct + '%</div><div style="font-size:10px;color:#475569;">PURE COMPLIANCE</div></td>' +
      '<td style="padding:8px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;"><div style="font-size:16px;font-weight:bold;color:#b91c1c;">' + m.failed + '</div><div style="font-size:10px;color:#475569;">ACTION NEEDED</div></td>' +
      '</tr></table>' +
      '<h4 style="color:#005691;margin:12px 0 6px;">Compliance Breakdown by Category (' + esc(monthKey) + ')</h4>' +
      '<table style="width:100%;border-collapse:collapse;font-size:12px;margin-bottom:12px;"><thead><tr style="background:#0f172a;color:#fff;"><th style="padding:6px;text-align:left;">Category</th><th style="padding:6px;">Total</th><th style="padding:6px;">Passed</th><th style="padding:6px;">Failed</th><th style="padding:6px;">Compliance</th></tr></thead><tbody>' + catRows + '</tbody></table>' +
      '<h4 style="color:#b91c1c;margin:12px 0 6px;">Action Required / Critical Failures</h4>' + failRows + expHtml +
      '<p style="margin-top:14px;">The updated 5-sheet SharePoint Excel workbook and structured PDF/Word reports (including full inspection criteria &amp; defects) have been archived.</p>' +
      '<p style="margin-top:12px;">' + sig + '</p><hr style="border:0;border-top:1px solid #cbd5e1;margin:14px 0 8px;">' +
      '<p style="font-size:10px;color:#64748b;text-align:center;">' + footer + '</p></div>';
  }

  async function copyFormattedEmailForOutlook() {
    var box = document.getElementById('emailHtmlPreview');
    try {
      if (navigator.clipboard && window.ClipboardItem) {
        await navigator.clipboard.write([new ClipboardItem({
          'text/html': new Blob([box.innerHTML], { type: 'text/html' }),
          'text/plain': new Blob([box.innerText], { type: 'text/plain' })
        })]);
        toast('Formatted HTML email copied! Paste into Outlook (Ctrl+V).', 'ok');
        return;
      }
    } catch (e) {}
    var range = document.createRange(); range.selectNodeContents(box);
    var sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(range);
    document.execCommand('copy'); sel.removeAllRanges();
    toast('Formatted email copied! Paste into Outlook (Ctrl+V).', 'ok');
  }

  async function runExcelExport(fixedFilename) {
    try {
      var res = await apiCall('exportAuditExcel', {
        includeGPS: document.getElementById('optIncludeGpsExcel').checked,
        includeAuditLog: document.getElementById('optIncludeAuditExcel').checked,
        fixedFilename: fixedFilename
      });
      downloadBase64File(res.base64, res.fileName, res.mimeType);
      var box = document.getElementById('xlsxDriveLinkBox');
      if (box) {
        box.innerHTML = 'Saved to Drive &amp; Downloaded: <a href="' + esc(res.driveUrl) + '" target="_blank" rel="noopener">' + esc(res.fileName) + '</a>';
        box.classList.remove('hidden');
      }
      toast('Clean 5-sheet SharePoint Excel downloaded!', 'ok');
    } catch (err) { toast('Excel export failed: ' + err.message, 'err'); }
  }

  async function runDocumentExport(format, scopeOverride, assetTagOverride) {
    var scope = scopeOverride || document.getElementById('reportScopeSelect').value || 'MASTER';
    var monthKey = document.getElementById('reportMonthInput').value || state.selectedMonth;
    var includeGPS = scope === 'ASSET'
      ? document.getElementById('passportShowGpsChk').checked
      : document.getElementById('optIncludeGpsPdf').checked;
    var action = format === 'docx' ? 'exportWordReport' : 'exportMonthlyPdf';

    try {
      var res = await apiCall(action, {
        scope: scope,
        assetTag: assetTagOverride || '',
        monthKey: monthKey,
        includeGPS: includeGPS
      });
      downloadBase64File(res.base64, res.fileName, res.mimeType);
      var box = document.getElementById('pdfDriveLinkBox');
      if (box) {
        box.innerHTML = 'Saved to Drive &amp; Downloaded: <a href="' + esc(res.driveUrl) + '" target="_blank" rel="noopener">' + esc(res.fileName) + '</a>';
        box.classList.remove('hidden');
      }
      toast((format === 'docx' ? 'Word (.docx)' : 'PDF') + ' report generated with full criteria & defects!', 'ok');
    } catch (err) {
      toast('Report export failed: ' + err.message, 'err');
    }
  }

  /* ============================ ASSET PASSPORT & QR SCANNER ============================ */

  async function openPassport(tag) {
    try {
      state.passportData = await apiCall('getAssetHistory', { assetTag: tag });
      renderPassportContent();
      document.getElementById('passportModal').classList.remove('hidden');
    } catch (err) { toast('Could not load Asset Passport: ' + err.message, 'err'); }
  }

  async function renderPassportContent() {
    if (!state.passportData) return;
    var a = state.passportData.asset;
    var hist = state.passportData.history || [];
    var showGps = document.getElementById('passportShowGpsChk').checked;
    var canEditPhoto = state.user && state.user.role !== 'VIEWER';

    document.getElementById('passportTitle').textContent = 'Asset Passport — ' + a.assetTag;
    document.getElementById('passportSub').textContent = a.category + ' | ' + a.subType + ' | ' + a.location + ' (' + a.floor + ')';
    document.getElementById('passportInspectBtn').onclick = function () { startInspectionForTag(a.assetTag); };
    document.getElementById('passportPdfBtn').onclick = function () { runDocumentExport('pdf', 'ASSET', a.assetTag); };
    document.getElementById('passportDocxBtn').onclick = function () { runDocumentExport('docx', 'ASSET', a.assetTag); };

    var months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    var mMap = state.matrix[a.assetTag] || {};
    var matrixHtml = '<div class="matrix-12">' + months.map(function (m) {
      var st = mMap[m] || '—';
      return '<div class="m-cell ' + esc(st) + '"><div>' + m + '</div><div>' + esc(st) + '</div></div>';
    }).join('') + '</div>';

    var gpsRow = showGps
      ? '<div><span class="muted">GPS Coordinates:</span> <span class="mono-text">' +
        (a.latitude !== '' ? (a.latitude + ', ' + a.longitude + ' <a style="color:var(--cyan)" target="_blank" rel="noopener" href="https://www.google.com/maps?q=' + a.latitude + ',' + a.longitude + '">[Open Map]</a>') : 'Not pinned') + '</span></div>'
      : '<div><span class="muted">GPS Coordinates:</span> <span class="mono-text">Hidden (OPSEC)</span></div>';

    var histHtml = hist.length === 0
      ? '<div class="muted">No inspections recorded for this asset yet.</div>'
      : hist.map(function (h) {
        var ansList = Object.keys(h.answers || {}).filter(function (k) { return h.answers[k] !== ''; }).map(function (k) {
          return '<div><span class="muted">' + esc(k.replace(/^\[[^\]]+\]\s*/, '')) + ':</span> <b>' + esc(h.answers[k]) + '</b></div>';
        }).join('');
        return '<div class="history-card"><div class="card-top"><span class="mono-text"><b>' + esc(h.inspectionDate) + '</b> &bull; ' + esc(h.doneBy) + '</span>' +
          '<span class="badge ' + (h.overallStatus === 'PASS' ? 'badge-pass' : 'badge-fail') + '">' + esc(h.overallStatus) + '</span></div>' +
          (h.criticalFailures ? '<div style="color:var(--red);font-size:12px;margin:4px 0;"><b>Critical Defect:</b> ' + esc(h.criticalFailures) + '</div>' : '') +
          '<div style="font-size:12px;margin-top:6px;display:grid;grid-template-columns:repeat(auto-fill,minmax(220px,1fr));gap:4px;">' + ansList + '</div>' +
          (h.generalComments ? '<div style="margin-top:6px;font-size:12px;"><b>Comments:</b> ' + esc(h.generalComments) + '</div>' : '') +
          (h.photoUrl ? '<div style="margin-top:6px;"><a style="color:var(--cyan);font-size:12px;font-weight:700;" target="_blank" rel="noopener" href="' + esc(h.photoUrl) + '">Open Inspection Photo (Drive)</a></div>' : '') +
          '</div>';
      }).join('');

    var photoSectionHtml =
      '<div class="unit-ref-banner" style="margin-top:0;margin-bottom:14px;">' +
        '<div class="unit-ref-photo-box">' +
          '<img id="passportUnitPhotoImg" alt="Unit Photo" class="hidden">' +
          '<div id="passportUnitPhotoEmpty" class="unit-photo-placeholder">' + ((a.unitPhotoUrl || a.lastPhotoUrl) ? 'Loading photo...' : 'No Unit Photo Yet') + '</div>' +
          '<span class="unit-photo-tag-overlay">' + esc(a.assetTag) + '</span>' +
        '</div>' +
        '<div class="unit-ref-info">' +
          '<div class="unit-ref-title">' + esc(a.assetTag) + ' — ' + esc(a.subType) + '</div>' +
          '<div class="muted">' + esc(a.location) + ' [' + esc(a.floor) + ']</div>' +
          (canEditPhoto
            ? '<div class="btn-row" style="margin-top:8px;"><label class="btn btn-xs btn-cyan" style="cursor:pointer;">+ Add / Edit Unit Photo (Auto-Tag)<input type="file" id="passportQuickPhotoInput" accept="image/*" capture="environment" class="hidden"></label></div>'
            : '') +
        '</div>' +
      '</div>';

    document.getElementById('passportBody').innerHTML =
      photoSectionHtml +
      '<div class="passport-grid"><div style="display:flex;flex-direction:column;gap:5px;font-size:13px;">' +
      '<div><span class="muted">Status:</span> <b style="color:' + (a.lastStatus === 'PASS' ? 'var(--green)' : (a.lastStatus === 'FAIL' ? 'var(--red)' : 'var(--text-muted)')) + '">' + esc(a.lastStatus) + '</b> | <span class="muted">Compliance:</span> <b>' + (a.compliancePct === null ? 'N/A' : a.compliancePct + '%') + '</b> (' + a.passedInspections + '/' + a.totalInspections + ')</div>' +
      '<div><span class="muted">Specs / Size:</span> <b>' + esc(a.sizeSpecs) + '</b> | <span class="muted">Install Date:</span> ' + esc(a.installDate || '—') + '</div>' +
      '<div><span class="muted">Expiration Date:</span> <b>' + esc(a.expirationDate || 'TBD') + '</b> | <span class="muted">Next Maintenance:</span> ' + esc(a.nextMaintenance || '—') + '</div>' +
      gpsRow + (a.notes ? '<div><span class="muted">Notes:</span> ' + esc(a.notes) + '</div>' : '') + '</div>' +
      '<div style="background:#fff;padding:8px;border-radius:8px;text-align:center;align-self:start;border:1px solid #cbd5e1;">' +
      '<div id="passportQrBox" style="display:flex;justify-content:center;"></div>' +
      '<div style="color:#000;font-family:monospace;font-size:10px;font-weight:800;margin-top:4px;">' + esc(a.assetTag) + '</div></div></div>' +
      '<h4 style="color:var(--cyan);font-size:12.5px;margin-bottom:4px;">12-Month Compliance Matrix</h4>' + matrixHtml +
      '<h4 style="color:var(--cyan);font-size:12.5px;margin:14px 0 8px;">Recorded Q&amp;A Inspection History (' + hist.length + ')</h4>' + histHtml;

    if (typeof QRCode !== 'undefined') {
      var baseUrl = (state.config.FRONTEND_BASE_URL || (window.location.origin + window.location.pathname)).replace(/\?.*$/, '');
      new QRCode(document.getElementById('passportQrBox'), { text: baseUrl + '?tag=' + encodeURIComponent(a.assetTag), width: 110, height: 110 });
    }

    var pqInp = document.getElementById('passportQuickPhotoInput');
    if (pqInp) {
      pqInp.addEventListener('change', function (ev) {
        var f = ev.target.files && ev.target.files[0];
        if (f) {
          uploadQuickUnitPhoto(a.assetTag, f, function (dataUrl) {
            var pImg = document.getElementById('passportUnitPhotoImg');
            var pEmp = document.getElementById('passportUnitPhotoEmpty');
            if (pImg) { pImg.src = dataUrl; pImg.classList.remove('hidden'); }
            if (pEmp) pEmp.classList.add('hidden');
          });
        }
      });
    }

    if (a.unitPhotoUrl || a.lastPhotoUrl) {
      var dUrl = await fetchUnitPhotoDataUrl(a.assetTag);
      var imgEl = document.getElementById('passportUnitPhotoImg');
      var empEl = document.getElementById('passportUnitPhotoEmpty');
      if (dUrl && imgEl) {
        imgEl.src = dUrl;
        imgEl.classList.remove('hidden');
        if (empEl) empEl.classList.add('hidden');
      } else if (empEl) {
        empEl.textContent = 'No Unit Photo Yet';
      }
    }
  }

  function openQrScanner() {
    document.getElementById('qrScannerModal').classList.remove('hidden');
    document.getElementById('manualQrInput').value = '';
    if (typeof Html5Qrcode === 'undefined') return;
    try {
      state.qrScanner = new Html5Qrcode('qrReaderBox');
      state.qrScanner.start({ facingMode: 'environment' }, { fps: 10, qrbox: { width: 210, height: 210 } },
        function (decodedText) { stopQrScanner(); closeModal('qrScannerModal'); handleScannedQrValue(decodedText); },
        function () {}
      ).catch(function () {});
    } catch (e) {}
  }

  function stopQrScanner() {
    if (state.qrScanner) {
      state.qrScanner.stop().then(function () { state.qrScanner.clear(); state.qrScanner = null; }).catch(function () { state.qrScanner = null; });
    }
  }

  function handleScannedQrValue(raw) {
    var tag = String(raw || '').trim();
    var m = tag.match(/[?&]tag=([^&]+)/i);
    if (m) tag = decodeURIComponent(m[1]);
    tag = tag.toUpperCase();
    if (!findAsset(tag)) { toast('Scanned tag not found: ' + tag, 'err'); return; }
    // Always open Asset Passport first so the tagged unit photo & full details appear immediately, with 1-tap "+ Inspect" button
    openPassport(tag);
  }

  /* ============================ VIEW 6: NO-CODE ADMIN STUDIO ============================ */

  function renderAdminStudio() {
    var optsHtml = state.categories.map(function (c) { return '<option value="' + esc(c.code) + '">' + esc(c.code) + ' — ' + esc(c.name) + '</option>'; }).join('');
    document.getElementById('qbCategory').innerHTML = optsHtml;
    var fCat = document.getElementById('qbFilterCat'), prevFCat = fCat.value;
    fCat.innerHTML = optsHtml;
    if (prevFCat) fCat.value = prevFCat;

    var zFilter = document.getElementById('adminLocZoneFilter');
    if (zFilter) {
      var prevZ = zFilter.value;
      var zones = Array.from(new Set(state.locations.map(function (l) { return l.zone || 'General'; }))).sort();
      zFilter.innerHTML = '<option value="ALL">All Zones</option>' + zones.map(function (z) { return '<option value="' + esc(z) + '">' + esc(z) + '</option>'; }).join('');
      if (prevZ) zFilter.value = prevZ;
    }

    renderQuestionsAdminList(); renderCategoriesAdminList(); renderLocationsAdminList(); populateSettingsForm();
  }

  function renderQuestionsAdminList() {
    var cat = document.getElementById('qbFilterCat').value || (state.categories[0] && state.categories[0].code) || 'FE';
    var qs = state.questions.filter(function (q) { return q.category === cat; });
    var box = document.getElementById('qbListContainer');
    box.innerHTML = qs.map(function (q) {
      return '<div class="admin-row"><div><div><span class="mono-text" style="color:var(--cyan)">#' + q.order + ' [' + esc(q.id) + ']</span> <b>' + esc(q.label) + '</b></div>' +
        '<div class="muted">' + esc(q.fieldType) + (q.isCritical ? ' &bull; <span style="color:var(--amber)">CRITICAL</span>' : '') + (q.active ? '' : ' &bull; <span style="color:var(--red)">DISABLED</span>') + '</div></div>' +
        '<button class="btn btn-xs btn-ghost" data-edit-q="' + esc(q.id) + '">Edit</button></div>';
    }).join('');
    box.querySelectorAll('[data-edit-q]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var q = state.questions.find(function (x) { return x.id === btn.getAttribute('data-edit-q'); });
        if (!q) return;
        document.getElementById('qFormTitle').textContent = 'Edit Question: ' + q.id;
        document.getElementById('qbId').value = q.id;
        document.getElementById('qbCategory').value = q.category;
        document.getElementById('qbOrder').value = q.order;
        document.getElementById('qbLabel').value = q.label;
        document.getElementById('qbType').value = q.fieldType;
        document.getElementById('qbOptions').value = (q.options || []).join(', ');
        document.getElementById('qbRequired').checked = q.required;
        document.getElementById('qbCritical').checked = q.isCritical;
        document.getElementById('qbFailValues').value = (q.failValues || []).join(', ');
        document.getElementById('qbCondTrigger').value = (q.condTrigger || []).join(', ');
        document.getElementById('qbCondLabel').value = q.condLabel || '';
        document.getElementById('qbActive').checked = q.active;
      });
    });
  }

  function renderCategoriesAdminList() {
    var box = document.getElementById('catListContainer');
    box.innerHTML = state.categories.map(function (c) {
      return '<div class="admin-row"><div><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:' + esc(c.color) + ';margin-right:6px;"></span>' +
        '<b class="mono-text">' + esc(c.code) + '</b> — ' + esc(c.name) + '<div class="muted">Sheet: ' + esc(c.sheetName) + ' | Next #' + c.nextNumber + '</div></div>' +
        '<button class="btn btn-xs btn-ghost" data-edit-cat="' + esc(c.code) + '">Edit</button></div>';
    }).join('');
    box.querySelectorAll('[data-edit-cat]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var c = state.categories.find(function (x) { return x.code === btn.getAttribute('data-edit-cat'); });
        if (!c) return;
        document.getElementById('catCode').value = c.code;
        document.getElementById('catName').value = c.name;
        document.getElementById('catColor').value = c.color || '#00e5ff';
        document.getElementById('catActive').checked = c.active;
      });
    });
  }

  function renderLocationsAdminList() {
    var zVal = (document.getElementById('adminLocZoneFilter') || {}).value || 'ALL';
    var list = state.locations.filter(function (l) { return zVal === 'ALL' || (l.zone || 'General') === zVal; });
    var box = document.getElementById('locListContainer');
    box.innerHTML = list.map(function (l) {
      return '<div class="admin-row"><div><b>' + esc(l.name) + '</b><div class="muted">' + esc(l.id) + ' &bull; ' + esc(l.zone) + ' &bull; ' + esc(l.floor) + (l.active ? '' : ' (ARCHIVED)') + '</div></div>' +
        '<button class="btn btn-xs btn-ghost" data-edit-loc="' + esc(l.id) + '">Edit</button></div>';
    }).join('');
    box.querySelectorAll('[data-edit-loc]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var l = state.locations.find(function (x) { return x.id === btn.getAttribute('data-edit-loc'); });
        if (!l) return;
        document.getElementById('locId').value = l.id;
        document.getElementById('locName').value = l.name;
        document.getElementById('locZone').value = l.zone;
        document.getElementById('locFloor').value = l.floor;
        document.getElementById('locActive').checked = l.active;
      });
    });
  }

  function populateSettingsForm() {
    var c = state.config;
    document.getElementById('setAppTitle').value = c.APP_TITLE || '';
    document.getElementById('setTagPrefix').value = c.TAG_PREFIX || '';
    document.getElementById('setOrgName').value = c.ORG_NAME || '';
    document.getElementById('setSiteName').value = c.SITE_NAME || '';
    document.getElementById('setDefaultInspector').value = c.DEFAULT_INSPECTOR || '';
    document.getElementById('setFooterText').value = c.FOOTER_TEXT || '';
    document.getElementById('setMapLat').value = c.MAP_CENTER_LAT || '31.375864';
    document.getElementById('setMapLng').value = c.MAP_CENTER_LNG || '34.29109';
    document.getElementById('setMapZoom').value = c.MAP_DEFAULT_ZOOM || '19';
    document.getElementById('setFrontendUrl').value = c.FRONTEND_BASE_URL || (window.location.origin + window.location.pathname);
    document.getElementById('setEmailSubject').value = c.EMAIL_SUBJECT_PREFIX || '';
    document.getElementById('setEmailIntro').value = c.EMAIL_INTRO || '';
    document.getElementById('setEmailSig').value = c.EMAIL_SIGNATURE || '';
  }

  async function loadAdminUsers() {
    try {
      var res = await apiCall('listUsers', {}, true);
      var box = document.getElementById('usersListContainer');
      box.innerHTML = (res.users || []).map(function (u) {
        return '<div class="admin-row"><div><b>' + esc(u.fullName) + '</b> <span class="role-badge">' + esc(u.role) + '</span>' +
          '<div class="muted">' + esc(u.username) + ' &bull; ' + esc(u.jobTitle) + ' &bull; ' + esc(u.status) + ' &bull; Last: ' + esc(u.lastLogin || 'Never') + '</div></div>' +
          '<button class="btn btn-xs btn-ghost" data-edit-usr="' + esc(u.username) + '">Edit</button></div>';
      }).join('');
      box.querySelectorAll('[data-edit-usr]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          var u = res.users.find(function (x) { return x.username === btn.getAttribute('data-edit-usr'); });
          if (!u) return;
          document.getElementById('usrUsername').value = u.username;
          document.getElementById('usrFullName').value = u.fullName;
          document.getElementById('usrJobTitle').value = u.jobTitle;
          document.getElementById('usrRole').value = u.role;
          document.getElementById('usrStatus').value = u.status;
          document.getElementById('usrPassword').value = '';
        });
      });
    } catch (err) { toast('Failed to load users: ' + err.message, 'err'); }
  }

  async function loadAuditLogs() {
    try {
      var res = await apiCall('getAuditLogs', { limit: 150 });
      document.getElementById('auditLogsBody').innerHTML = (res.logs || []).map(function (l) {
        return '<tr><td class="mono-text">' + esc(l.timestamp) + '</td><td>' + esc(l.username) + '</td><td>' + esc(l.role) + '</td><td><b>' + esc(l.action) + '</b></td><td class="mono-text">' + esc(l.target) + '</td><td>' + esc(l.details) + '</td></tr>';
      }).join('');
    } catch (err) { toast('Failed to load audit logs: ' + err.message, 'err'); }
  }

  /* ============================ EVENT WIRING ============================ */

  function bindGlobalEvents() {
    window.addEventListener('online', updateNetworkBadge);
    window.addEventListener('offline', updateNetworkBadge);

    document.getElementById('themeToggleBtn').addEventListener('click', toggleTheme);
    document.getElementById('loginThemeToggleBtn').addEventListener('click', toggleTheme);

    document.getElementById('loginForm').addEventListener('submit', handleLoginSubmit);
    document.getElementById('menuToggleBtn').addEventListener('click', function () { toggleSidebar(); });
    document.getElementById('sidebarHideBtn').addEventListener('click', function () { toggleSidebar(false); });
    ['sidebarAutoHideChk', 'settingsAutoHideSidebarChk'].forEach(function (id) {
      var el = document.getElementById(id);
      if (el) {
        el.addEventListener('change', function () {
          var on = el.checked;
          applySidebarPrefs(on, on);
          toast(on ? 'Auto-hide sidebar enabled.' : 'Auto-hide sidebar disabled.', 'ok');
        });
      }
    });

    // Quick Unit Photo upload from Monthly Inspection Step 4
    document.getElementById('inspQuickUnitPhotoInput').addEventListener('change', function (ev) {
      var f = ev.target.files && ev.target.files[0];
      if (f && state.insp.assetTag) {
        uploadQuickUnitPhoto(state.insp.assetTag, f, function (dataUrl) {
          var imgEl = document.getElementById('inspUnitRefPhotoImg');
          var empEl = document.getElementById('inspUnitRefPhotoEmpty');
          if (imgEl) { imgEl.src = dataUrl; imgEl.classList.remove('hidden'); }
          if (empEl) empEl.classList.add('hidden');
        });
        ev.target.value = '';
      }
    });

    // Unit Photo upload inside Register New Asset (Tag Studio)
    document.getElementById('newAssetPhotoInput').addEventListener('change', function (ev) {
      var f = ev.target.files && ev.target.files[0];
      if (!f) return;
      var cat = document.getElementById('newAssetCategory').value || 'ASSET';
      var sub = document.getElementById('newAssetSubType').value.trim() || cat;
      var loc = document.getElementById('newAssetLocation').value || '';
      var prefix = (state.config.TAG_PREFIX || 'SOS-GZ') + '-' + cat + '-NEW';
      stampTagOnImageFile(f, prefix, sub + (loc ? ' | ' + loc : ''), function (dataUrl) {
        state.newAssetPhotoBase64 = dataUrl;
        document.getElementById('newAssetPhotoPreview').src = dataUrl;
        document.getElementById('newAssetPhotoPreviewWrap').classList.remove('hidden');
        toast('Unit photo tagged & ready to save.', 'ok');
      });
    });
    document.getElementById('newAssetClearPhotoBtn').addEventListener('click', function () {
      state.newAssetPhotoBase64 = '';
      document.getElementById('newAssetPhotoInput').value = '';
      document.getElementById('newAssetPhotoPreviewWrap').classList.add('hidden');
    });

    // Unit Photo upload inside Edit Asset Modal (Auto-Stamps exact Asset Tag!)
    document.getElementById('eaUnitPhotoInput').addEventListener('change', function (ev) {
      var f = ev.target.files && ev.target.files[0];
      if (!f) return;
      var tag = document.getElementById('eaTag').value;
      var sub = document.getElementById('eaSubType').value.trim();
      var loc = document.getElementById('eaLocation').value;
      stampTagOnImageFile(f, tag, sub + ' | ' + loc, function (dataUrl) {
        state.editAssetPhotoBase64 = dataUrl;
        document.getElementById('eaPhotoPreview').src = dataUrl;
        document.getElementById('eaPhotoPreviewWrap').classList.remove('hidden');
        toast('Photo stamped with ' + tag + '! Click Save Changes to upload.', 'ok');
      });
    });
    document.getElementById('eaClearPhotoBtn').addEventListener('click', function () {
      state.editAssetPhotoBase64 = '';
      document.getElementById('eaUnitPhotoInput').value = '';
      document.getElementById('eaPhotoPreviewWrap').classList.add('hidden');
    });
    document.getElementById('sidebarBackdrop').addEventListener('click', function () { toggleSidebar(false); });
    document.getElementById('brandHomeBtn').addEventListener('click', function () { closeCategoryReport(); switchView('dashboard'); });

    document.getElementById('logoutBtn').addEventListener('click', function () { clearSession(); showLogin(); toast('Signed out securely.', 'ok'); });
    document.getElementById('refreshBtn').addEventListener('click', function () { loadBootstrap(); });
    document.getElementById('syncQueueBtn').addEventListener('click', syncOfflineQueueNow);
    document.getElementById('quickScanBtn').addEventListener('click', openQrScanner);
    document.getElementById('inspScanQrBtn').addEventListener('click', openQrScanner);
    document.getElementById('changePwdBtn').addEventListener('click', function () { document.getElementById('passwordModal').classList.remove('hidden'); });

    document.querySelectorAll('.nav-item').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var v = btn.getAttribute('data-view');
        if (v === 'dashboard') closeCategoryReport();
        switchView(v);
      });
    });

    // Dashboard Hero & Master Controls
    document.getElementById('dashMonthSelect').addEventListener('change', function () {
      state.selectedMonth = document.getElementById('dashMonthSelect').value;
      document.getElementById('reportMonthInput').value = state.selectedMonth;
      renderDashboard();
      buildOutlookEmailPreview();
    });
    document.getElementById('dashNewInspectBtn').addEventListener('click', function () { switchView('inspect'); });
    document.getElementById('dashOpenExportBtn').addEventListener('click', function () { switchView('reports'); });
    document.getElementById('dashOpenFullGisBtn').addEventListener('click', function () { switchView('map'); });

    // Collapsed Master Report Toggle & Filter Pills
    document.getElementById('toggleMasterReportBtn').addEventListener('click', toggleMasterReport);
    document.getElementById('masterFilterPills').querySelectorAll('[data-master-filter]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        state.masterReportFilter = btn.getAttribute('data-master-filter');
        document.getElementById('masterFilterPills').querySelectorAll('[data-master-filter]').forEach(function (b) {
          b.classList.toggle('active', b === btn);
        });
        renderMasterSummaryReport();
      });
    });
    document.getElementById('dashMasterPdfBtn').addEventListener('click', function () { runDocumentExport('pdf', 'MASTER'); });
    document.getElementById('dashMasterDocxBtn').addEventListener('click', function () { runDocumentExport('docx', 'MASTER'); });
    document.getElementById('dashMasterXlsxBtn').addEventListener('click', function () { runExcelExport(true); });

    // Unified Category Report Controls
    document.getElementById('dashBackToHomeBtn').addEventListener('click', closeCategoryReport);
    document.getElementById('catReportPdfBtn').addEventListener('click', function () { runDocumentExport('pdf', state.activeCategoryReport); });
    document.getElementById('catReportDocxBtn').addEventListener('click', function () { runDocumentExport('docx', state.activeCategoryReport); });
    document.getElementById('catReportAddBtn').addEventListener('click', function () { openAddAssetForCategory(state.activeCategoryReport); });
    document.getElementById('catReportInspectBtn').addEventListener('click', function () { startInspectionForCategory(state.activeCategoryReport); });
    ['catRepSearch', 'catRepLocation', 'catRepStatus'].forEach(function (id) {
      document.getElementById(id).addEventListener('input', function () { if (state.activeCategoryReport) renderCategoryReportTable(state.activeCategoryReport); });
      document.getElementById(id).addEventListener('change', function () { if (state.activeCategoryReport) renderCategoryReportTable(state.activeCategoryReport); });
    });

    // Edit Asset Form
    document.getElementById('editAssetForm').addEventListener('submit', async function (ev) {
      ev.preventDefault();
      try {
        await apiCall('updateAsset', {
          assetTag: document.getElementById('eaTag').value,
          subType: document.getElementById('eaSubType').value.trim(),
          location: document.getElementById('eaLocation').value,
          floor: document.getElementById('eaFloor').value,
          sizeSpecs: document.getElementById('eaSize').value.trim(),
          expirationDate: document.getElementById('eaExpiry').value,
          nextMaintenance: document.getElementById('eaNextMaint').value,
          activeStatus: document.getElementById('eaStatus').value,
          notes: document.getElementById('eaNotes').value.trim(),
          unitPhotoBase64: state.editAssetPhotoBase64
        });
        if (state.editAssetPhotoBase64) state.photoCache[document.getElementById('eaTag').value] = state.editAssetPhotoBase64;
        state.editAssetPhotoBase64 = '';
        toast('Asset updated successfully!', 'ok');
        closeModal('editAssetModal');
        await loadBootstrap(true);
      } catch (err) { toast('Update failed: ' + err.message, 'err'); }
    });

    // Inspection Controls
    document.getElementById('inspResetBtn').addEventListener('click', resetInspectionForm);
    document.getElementById('inspLocSearch').addEventListener('input', renderInspectionLocations);
    document.getElementById('inspPhotoInput').addEventListener('change', handlePhotoSelected);
    document.getElementById('inspClearPhotoBtn').addEventListener('click', function () {
      state.insp.photoBase64 = ''; document.getElementById('inspPhotoInput').value = '';
      document.getElementById('inspPhotoPreviewWrap').classList.add('hidden');
    document.getElementById('inspSelectedUnitCard').classList.add('hidden');
    });
    document.getElementById('inspCaptureGpsBtn').addEventListener('click', function () {
      if (!navigator.geolocation) { toast('Geolocation unavailable.', 'err'); return; }
      navigator.geolocation.getCurrentPosition(function (pos) {
        state.insp.latitude = Math.round(pos.coords.latitude * 1000000) / 1000000;
        state.insp.longitude = Math.round(pos.coords.longitude * 1000000) / 1000000;
        state.insp.gpsAccuracy = Math.round(pos.coords.accuracy) + 'm GPS';
        document.getElementById('inspGpsDisplay').textContent = state.insp.latitude + ', ' + state.insp.longitude + ' (' + state.insp.gpsAccuracy + ')';
        toast('GPS coordinates attached to inspection.', 'ok');
      }, function (err) { toast('GPS Error: ' + err.message, 'err'); }, { enableHighAccuracy: true, timeout: 12000 });
    });
    document.getElementById('inspPickMapGpsBtn').addEventListener('click', function () {
      var tag = state.insp.assetTag;
      switchView('map');
      setTimeout(function () {
        window.ATRMap.focusAndPinAsset(tag, function (picked) {
          state.insp.latitude = picked.lat; state.insp.longitude = picked.lng; state.insp.gpsAccuracy = picked.accuracy;
          document.getElementById('inspGpsDisplay').textContent = picked.lat + ', ' + picked.lng + ' (' + picked.accuracy + ')';
          switchView('inspect');
          toast('3D Map coordinates attached to inspection!', 'ok');
        });
      }, 250);
    });
    document.getElementById('inspectionForm').addEventListener('submit', handleInspectionSubmit);

    // Tag & QR Studio
    document.getElementById('createAssetForm').addEventListener('submit', handleCreateAssetSubmit);
    document.getElementById('qrCatFilter').addEventListener('change', renderQrSelectorAndGrid);
    document.getElementById('qrSelectAllBtn').addEventListener('click', function () {
      var cat = document.getElementById('qrCatFilter').value;
      state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE' && (cat === 'ALL' || a.category === cat); })
        .forEach(function (a) { state.qrSelected.add(a.assetTag); });
      renderQrSelectorAndGrid();
    });
    document.getElementById('qrClearAllBtn').addEventListener('click', function () { state.qrSelected.clear(); renderQrSelectorAndGrid(); });
    document.getElementById('printQrSheetBtn').addEventListener('click', function () {
      if (state.qrSelected.size === 0) { toast('Select at least one asset tag to print.', 'err'); return; }
      window.print();
    });

    // Reports & Email
    document.getElementById('exportSharePointXlsxBtn').addEventListener('click', function () { runExcelExport(true); });
    document.getElementById('exportDatedXlsxBtn').addEventListener('click', function () { runExcelExport(false); });
    document.getElementById('exportMonthlyPdfBtn').addEventListener('click', function () { runDocumentExport('pdf'); });
    document.getElementById('exportMonthlyDocxBtn').addEventListener('click', function () { runDocumentExport('docx'); });
    document.getElementById('optIncludeGpsEmail').addEventListener('change', buildOutlookEmailPreview);
    document.getElementById('reportMonthInput').addEventListener('change', buildOutlookEmailPreview);
    document.getElementById('copyEmailSubjectBtn').addEventListener('click', function () {
      navigator.clipboard.writeText(document.getElementById('emailSubjectPreview').value);
      toast('Email subject copied.', 'ok');
    });
    document.getElementById('copyEmailHtmlBtn').addEventListener('click', copyFormattedEmailForOutlook);

    // Admin Subtabs & Forms
    document.querySelectorAll('.subtab').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var target = btn.getAttribute('data-subtab');
        document.querySelectorAll('.subtab').forEach(function (b) { b.classList.toggle('active', b === btn); });
        document.querySelectorAll('.subtab-pane').forEach(function (p) { p.classList.toggle('active', p.id === 'subtab-' + target); });
        if (target === 'users') loadAdminUsers();
        if (target === 'audit') loadAuditLogs();
      });
    });

    document.getElementById('qbFilterCat').addEventListener('change', renderQuestionsAdminList);
    document.getElementById('adminLocZoneFilter').addEventListener('change', renderLocationsAdminList);
    document.getElementById('qbResetBtn').addEventListener('click', function () {
      document.getElementById('questionBuilderForm').reset(); document.getElementById('qbId').value = '';
      document.getElementById('qFormTitle').textContent = 'Add / Edit Inspection Question';
    });
    document.getElementById('questionBuilderForm').addEventListener('submit', async function (ev) {
      ev.preventDefault();
      try {
        var res = await apiCall('saveQuestion', {
          id: document.getElementById('qbId').value.trim(), category: document.getElementById('qbCategory').value,
          order: Number(document.getElementById('qbOrder').value) || 1, label: document.getElementById('qbLabel').value.trim(),
          fieldType: document.getElementById('qbType').value, options: splitCsv(document.getElementById('qbOptions').value),
          required: document.getElementById('qbRequired').checked, isCritical: document.getElementById('qbCritical').checked,
          failValues: splitCsv(document.getElementById('qbFailValues').value), condTrigger: splitCsv(document.getElementById('qbCondTrigger').value),
          condLabel: document.getElementById('qbCondLabel').value.trim(), active: document.getElementById('qbActive').checked
        });
        toast('Question ' + res.id + ' saved & synced!', 'ok');
        document.getElementById('qbResetBtn').click();
        await loadBootstrap(true);
      } catch (err) { toast(err.message, 'err'); }
    });

    document.getElementById('categoryForm').addEventListener('submit', async function (ev) {
      ev.preventDefault();
      try {
        var res = await apiCall('saveCategory', {
          code: document.getElementById('catCode').value.trim().toUpperCase(), name: document.getElementById('catName').value.trim(),
          color: document.getElementById('catColor').value, active: document.getElementById('catActive').checked
        });
        toast('Category ' + res.code + ' saved' + (res.created ? ' & Sheet created!' : '!'), 'ok');
        document.getElementById('categoryForm').reset();
        await loadBootstrap(true);
      } catch (err) { toast(err.message, 'err'); }
    });

    document.getElementById('locResetBtn').addEventListener('click', function () { document.getElementById('locationForm').reset(); document.getElementById('locId').value = ''; });
    document.getElementById('locationForm').addEventListener('submit', async function (ev) {
      ev.preventDefault();
      try {
        await apiCall('saveLocation', {
          id: document.getElementById('locId').value.trim(), name: document.getElementById('locName').value.trim(),
          zone: document.getElementById('locZone').value.trim(), floor: document.getElementById('locFloor').value,
          active: document.getElementById('locActive').checked
        });
        toast('Location saved!', 'ok'); document.getElementById('locResetBtn').click();
        await loadBootstrap(true);
      } catch (err) { toast(err.message, 'err'); }
    });

    document.getElementById('settingsForm').addEventListener('submit', async function (ev) {
      ev.preventDefault();
      try {
        await apiCall('saveSettings', {
          settings: {
            APP_TITLE: document.getElementById('setAppTitle').value, TAG_PREFIX: document.getElementById('setTagPrefix').value,
            ORG_NAME: document.getElementById('setOrgName').value, SITE_NAME: document.getElementById('setSiteName').value,
            DEFAULT_INSPECTOR: document.getElementById('setDefaultInspector').value, FOOTER_TEXT: document.getElementById('setFooterText').value,
            MAP_CENTER_LAT: document.getElementById('setMapLat').value, MAP_CENTER_LNG: document.getElementById('setMapLng').value,
            MAP_DEFAULT_ZOOM: document.getElementById('setMapZoom').value, FRONTEND_BASE_URL: document.getElementById('setFrontendUrl').value,
            EMAIL_SUBJECT_PREFIX: document.getElementById('setEmailSubject').value, EMAIL_INTRO: document.getElementById('setEmailIntro').value,
            EMAIL_SIGNATURE: document.getElementById('setEmailSig').value
          }
        });
        toast('Live project settings saved!', 'ok'); await loadBootstrap(true);
      } catch (err) { toast(err.message, 'err'); }
    });

    document.getElementById('userForm').addEventListener('submit', async function (ev) {
      ev.preventDefault();
      try {
        await apiCall('saveUser', {
          username: document.getElementById('usrUsername').value.trim(), fullName: document.getElementById('usrFullName').value.trim(),
          jobTitle: document.getElementById('usrJobTitle').value.trim(), role: document.getElementById('usrRole').value,
          status: document.getElementById('usrStatus').value, password: document.getElementById('usrPassword').value
        });
        toast('User saved securely.', 'ok'); document.getElementById('userForm').reset(); loadAdminUsers();
      } catch (err) { toast(err.message, 'err'); }
    });

    document.getElementById('refreshAuditBtn').addEventListener('click', loadAuditLogs);
    document.getElementById('adminBackupBtn').addEventListener('click', async function () {
      try { var res = await apiCall('runBackup', {}); toast('Drive backup created: ' + res.backupName, 'ok'); }
      catch (err) { toast(err.message, 'err'); }
    });

    // Modals & Password Change
    document.querySelectorAll('[data-close-modal]').forEach(function (btn) {
      btn.addEventListener('click', function () { closeModal(btn.getAttribute('data-close-modal')); });
    });
    document.getElementById('passportShowGpsChk').addEventListener('change', renderPassportContent);
    document.getElementById('manualQrGoBtn').addEventListener('click', function () {
      var val = document.getElementById('manualQrInput').value.trim();
      if (!val) return;
      stopQrScanner(); closeModal('qrScannerModal'); handleScannedQrValue(val);
    });
    document.getElementById('changePasswordForm').addEventListener('submit', async function (ev) {
      ev.preventDefault();
      var p1 = document.getElementById('cpNew').value, p2 = document.getElementById('cpConfirm').value;
      if (p1 !== p2) { toast('New passwords do not match.', 'err'); return; }
      try {
        await apiCall('changeOwnPassword', { currentPassword: document.getElementById('cpCurrent').value, newPassword: p1 });
        toast('Password updated successfully!', 'ok'); document.getElementById('changePasswordForm').reset(); closeModal('passwordModal');
      } catch (err) { toast(err.message, 'err'); }
    });
  }

  /* ============================ UTILITIES ============================ */

  function closeModal(id) {
    if (id === 'qrScannerModal') stopQrScanner();
    var el = document.getElementById(id);
    if (el) el.classList.add('hidden');
  }

  function updateNetworkBadge() {
    var badge = document.getElementById('netStatusBadge');
    if (!badge) return;
    if (navigator.onLine) {
      badge.className = 'status-pill pill-online';
      badge.innerHTML = '<span class="pill-dot"></span><span class="hide-xs">ONLINE</span>';
    } else {
      badge.className = 'status-pill pill-offline';
      badge.innerHTML = '<span class="pill-dot"></span><span class="hide-xs">OFFLINE</span>';
    }
  }

  function findAsset(tag) {
    var t = String(tag || '').trim().toUpperCase();
    return state.assets.find(function (a) { return a.assetTag === t; }) || null;
  }
  function splitCsv(str) { return String(str || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean); }
  function scrollSmooth(id) { var el = document.getElementById(id); if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' }); }
  function showLoading(msg) { document.getElementById('loadingText').textContent = msg || 'Loading...'; document.getElementById('loadingOverlay').classList.remove('hidden'); }
  function hideLoading() { document.getElementById('loadingOverlay').classList.add('hidden'); }

  function toast(msg, type) {
    var cont = document.getElementById('toastContainer');
    var div = document.createElement('div');
    div.className = 'toast ' + (type || '');
    var span = document.createElement('span');
    span.textContent = msg;
    var btn = document.createElement('button');
    btn.className = 'toast-close';
    btn.innerHTML = '&times;';
    btn.onclick = function () { div.remove(); };
    div.appendChild(span);
    div.appendChild(btn);
    cont.appendChild(div);
    setTimeout(function () { if (div.parentNode) div.remove(); }, 4500);
  }

  function downloadBase64File(b64, fileName, mimeType) {
    var bin = atob(b64), bytes = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    var blob = new Blob([bytes], { type: mimeType });
    var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = fileName;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 600);
  }

  function esc(s) {
    return String(s === null || s === undefined ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  return {
    openPassport: openPassport,
    startInspectionForTag: startInspectionForTag,
    startInspectionForCategory: startInspectionForCategory,
    openCategoryReport: openCategoryReport,
    openAddAssetForCategory: openAddAssetForCategory,
    openEditAssetModal: openEditAssetModal,
    openPinOnMap: openPinOnMap
  };
})();
