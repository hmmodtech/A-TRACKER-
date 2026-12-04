/**
 * ============================================================================
 * A-TRACKER v1.1.0 — Core PWA Application Engine (app.js)
 * Features: Category Overview Cards -> Drill-down Units, Dual Theme (Dark/Light),
 *           Edit Asset Modal, Mobile-First Layout, Progressive Inspection, GIS
 * Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026
 * ============================================================================
 */
window.ATRApp = (function () {
  'use strict';

  var STORAGE = {
    SESSION: 'atr_session_v1',
    API_URL: 'atr_api_url_v1',
    CACHE: 'atr_bootstrap_cache_v1',
    QUEUE: 'atr_offline_queue_v1',
    THEME: 'atr_theme_v1'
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
    kpis: {},
    charts: { cat: null, status: null },
    qrSelected: new Set(),
    qrScanner: null,
    passportData: null,
    activeDashCategory: null, // null = Category Cards Level 1 | 'ALL' or 'FE'/'SD'/'AL'/'CC' = Drilldown Level 2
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
    if (metaTheme) metaTheme.setAttribute('content', t === 'light' ? '#ffffff' : '#080b10');

    var icon = t === 'light' ? '\u263E' : '\u2600'; // Moon when light, Sun when dark
    ['themeToggleBtn', 'loginThemeToggleBtn'].forEach(function (id) {
      var el = document.getElementById(id);
      if (el) el.textContent = icon;
    });

    if (rerenderCharts && state.assets.length > 0) {
      renderCharts();
    }
  }

  function toggleTheme() {
    var cur = document.documentElement.getAttribute('data-theme') || 'dark';
    applyTheme(cur === 'dark' ? 'light' : 'dark', true);
  }

  function registerServiceWorker() {
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('./sw.js').catch(function () { /* non-blocking */ });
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
      token: token,
      user: user,
      expiresAt: Date.now() + (expiresInMs || 8 * 3600 * 1000)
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

    var username = document.getElementById('loginUsername').value.trim();
    var password = document.getElementById('loginPassword').value;

    try {
      var res = await apiCall('login', { username: username, password: password });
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
      try { cached = JSON.parse(localStorage.getItem(STORAGE.CACHE) || 'null'); } catch (e) { /* ignore */ }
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
    state.kpis = data.kpis || {};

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
    if (document.getElementById('view-map').classList.contains('active')) window.ATRMap.refresh(state);
  }

  function applyRoleVisibility() {
    var role = state.user ? state.user.role : 'VIEWER';
    document.querySelectorAll('[data-roles]').forEach(function (el) {
      var allowed = el.getAttribute('data-roles').split(',');
      if (allowed.indexOf(role) === -1) el.classList.add('hidden');
      else el.classList.remove('hidden');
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

  function toggleSidebar(forceState) {
    var nav = document.getElementById('sidebarNav');
    var bd = document.getElementById('sidebarBackdrop');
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
    toggleSidebar(false);

    if (viewName === 'map') {
      window.ATRMap.init(state, {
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

  /* ============================ VIEW 1: DASHBOARD (CATEGORY CARDS -> DRILLDOWN) ============================ */

  function renderDashboard() {
    var k = state.kpis || {};
    document.getElementById('dashPeriodSub').textContent =
      'Period: ' + (k.currentMonthKey || '') + ' | ' + (state.config.ORG_NAME || "SOS Children's Villages Palestine");

    var kpiDefs = [
      { lbl: 'Active Assets', val: k.totalAssets || 0, sub: 'Registered units', accent: 'var(--cyan)' },
      { lbl: 'Monthly Coverage', val: (k.monthlyCoveragePct || 0) + '%', sub: (k.inspectedThisMonth || 0) + '/' + (k.totalAssets || 0) + ' checked', accent: 'var(--cyan)' },
      { lbl: 'Pure Compliance', val: (k.pureCompliancePct || 0) + '%', sub: (k.passedLatest || 0) + ' passed', accent: 'var(--green)' },
      { lbl: 'Action Needed', val: k.failedLatest || 0, sub: 'Critical failures', accent: 'var(--red)' },
      { lbl: 'Expiring <=30d', val: k.expiringSoon || 0, sub: 'Service due', accent: 'var(--amber)' },
      { lbl: 'GPS Pinned', val: (k.pinnedGPS || 0) + '/' + (k.totalAssets || 0), sub: 'Village GIS', accent: 'var(--green)' }
    ];

    document.getElementById('kpiGrid').innerHTML = kpiDefs.map(function (item) {
      return '<div class="kpi-card" style="--accent:' + item.accent + '">' +
        '<div class="kpi-label">' + item.lbl + '</div>' +
        '<div class="kpi-val">' + item.val + '</div>' +
        '<div class="kpi-sub">' + item.sub + '</div></div>';
    }).join('');

    // Populate drill-down filter dropdowns
    var catSel = document.getElementById('filterCategory');
    var prevCat = catSel.value;
    catSel.innerHTML = '<option value="ALL">All Categories</option>' +
      state.categories.map(function (c) { return '<option value="' + esc(c.code) + '">' + esc(c.code) + ' — ' + esc(c.name) + '</option>'; }).join('');
    if (state.activeDashCategory) catSel.value = state.activeDashCategory;
    else if (prevCat) catSel.value = prevCat;

    var locSel = document.getElementById('filterLocation');
    var prevLoc = locSel.value;
    var uniqueLocs = Array.from(new Set(state.assets.map(function (a) { return a.location; }))).sort();
    locSel.innerHTML = '<option value="ALL">All Locations</option>' +
      uniqueLocs.map(function (l) { return '<option value="' + esc(l) + '">' + esc(l) + '</option>'; }).join('');
    if (prevLoc) locSel.value = prevLoc;

    renderCategoryCards();
    renderCharts();

    if (state.activeDashCategory) {
      document.getElementById('dashCategoriesLevel').classList.add('hidden');
      document.getElementById('dashAssetsLevel').classList.remove('hidden');
      updateDrilldownHeader();
      renderAssetCards();
    } else {
      document.getElementById('dashCategoriesLevel').classList.remove('hidden');
      document.getElementById('dashAssetsLevel').classList.add('hidden');
    }
  }

  function renderCategoryCards() {
    var grid = document.getElementById('categoryCardsGrid');
    var activeAssets = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE'; });
    var isAdmin = state.user && state.user.role === 'ADMIN';
    var canInspect = state.user && state.user.role !== 'VIEWER';

    grid.innerHTML = state.categories.filter(function (c) { return c.active; }).map(function (c) {
      var list = activeAssets.filter(function (a) { return a.category === c.code; });
      var total = list.length;
      var pass = list.filter(function (a) { return a.lastStatus === 'PASS'; }).length;
      var fail = list.filter(function (a) { return a.lastStatus === 'FAIL'; }).length;
      var pend = total - pass - fail;
      var evalCnt = pass + fail;
      var compPct = evalCnt > 0 ? Math.round((pass / evalCnt) * 1000) / 10 : 0;
      var compLbl = evalCnt > 0 ? compPct + '%' : 'N/A';
      var barColor = evalCnt === 0 ? '#64748b' : (compPct >= 80 ? 'var(--green)' : (compPct >= 50 ? 'var(--amber)' : 'var(--red)'));

      // Sub-type summary string (e.g., "10 Powder (Manual) • 4 CO2 (Manual)")
      var subMap = {};
      list.forEach(function (a) { subMap[a.subType] = (subMap[a.subType] || 0) + 1; });
      var subSummary = Object.keys(subMap).map(function (st) { return subMap[st] + ' ' + st; }).join(' • ') || 'No units registered yet';

      return '<article class="cat-card" style="--cat-color:' + esc(c.color || '#00f0ff') + '">' +
        '<div class="cat-card-head" onclick="window.ATRApp.openCategoryDrilldown(\'' + esc(c.code) + '\')">' +
          '<div>' +
            '<span class="cat-code-pill">' + esc(c.code) + '</span>' +
            '<div class="cat-card-title">' + esc(c.name) + '</div>' +
          '</div>' +
          '<div class="cat-card-count">' + total + '<span>UNITS</span></div>' +
        '</div>' +
        '<div class="cat-subtypes">' + esc(subSummary) + '</div>' +
        '<div>' +
          '<div class="cat-comp-row"><span class="muted">Pure Compliance</span><span style="color:' + barColor + '">' + compLbl + '</span></div>' +
          '<div class="mini-bar"><div class="mini-bar-fill" style="width:' + compPct + '%;background:' + barColor + '"></div></div>' +
        '</div>' +
        '<div class="cat-metrics-strip">' +
          '<div><span class="cat-m-val" style="color:var(--green)">' + pass + '</span><span class="cat-m-lbl">Pass</span></div>' +
          '<div><span class="cat-m-val" style="color:var(--red)">' + fail + '</span><span class="cat-m-lbl">Fail</span></div>' +
          '<div><span class="cat-m-val">' + pend + '</span><span class="cat-m-lbl">Pending</span></div>' +
        '</div>' +
        '<div class="cat-card-actions">' +
          '<button class="btn btn-sm btn-cyan" onclick="window.ATRApp.openCategoryDrilldown(\'' + esc(c.code) + '\')">Open Units (' + total + ')</button>' +
          (isAdmin
            ? '<button class="btn btn-sm btn-green" onclick="window.ATRApp.openAddAssetForCategory(\'' + esc(c.code) + '\')">+ Add New Asset</button>'
            : (canInspect ? '<button class="btn btn-sm btn-green" onclick="window.ATRApp.startInspectionForCategory(\'' + esc(c.code) + '\')">+ Inspect</button>' : '')) +
        '</div>' +
      '</article>';
    }).join('');
  }

  function openCategoryDrilldown(catCode) {
    state.activeDashCategory = catCode;
    document.getElementById('filterCategory').value = catCode;
    document.getElementById('filterSearch').value = '';
    document.getElementById('filterStatus').value = 'ALL';
    document.getElementById('filterLocation').value = 'ALL';

    document.getElementById('dashCategoriesLevel').classList.add('hidden');
    document.getElementById('dashAssetsLevel').classList.remove('hidden');
    updateDrilldownHeader();
    renderAssetCards();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function closeCategoryDrilldown() {
    state.activeDashCategory = null;
    document.getElementById('dashAssetsLevel').classList.add('hidden');
    document.getElementById('dashCategoriesLevel').classList.remove('hidden');
    renderCharts();
  }

  function updateDrilldownHeader() {
    var code = state.activeDashCategory;
    var titleEl = document.getElementById('drillCategoryTitle');
    var subEl = document.getElementById('drillCategorySub');
    if (code === 'ALL') {
      titleEl.textContent = 'All Registered Security Assets';
      subEl.textContent = 'Showing all categories across SOS Gaza Village';
    } else {
      var cat = state.categories.find(function (c) { return c.code === code; });
      titleEl.textContent = cat ? (cat.code + ' — ' + cat.name) : code;
      subEl.textContent = 'Individual units, compliance, GPS pin & quick actions';
    }
  }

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

  function renderCharts() {
    if (typeof Chart === 'undefined') return;
    var isLight = document.documentElement.getAttribute('data-theme') === 'light';
    var tickColor = isLight ? '#334155' : '#94a3b8';
    var gridColor = isLight ? '#e2e8f0' : '#162235';
    var borderCol = isLight ? '#ffffff' : '#080b10';

    var active = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE'; });
    var labels = [], passData = [], failData = [], pendData = [];

    state.categories.forEach(function (c) {
      var list = active.filter(function (a) { return a.category === c.code; });
      if (list.length === 0) return;
      labels.push(c.code);
      passData.push(list.filter(function (a) { return a.lastStatus === 'PASS'; }).length);
      failData.push(list.filter(function (a) { return a.lastStatus === 'FAIL'; }).length);
      pendData.push(list.filter(function (a) { return a.lastStatus !== 'PASS' && a.lastStatus !== 'FAIL'; }).length);
    });

    if (state.charts.cat) state.charts.cat.destroy();
    var catCanvas = document.getElementById('catChart');
    if (catCanvas) {
      state.charts.cat = new Chart(catCanvas.getContext('2d'), {
        type: 'bar',
        data: {
          labels: labels,
          datasets: [
            { label: 'PASS', data: passData, backgroundColor: isLight ? '#15803d' : 'rgba(57, 255, 20, 0.78)' },
            { label: 'FAIL', data: failData, backgroundColor: isLight ? '#dc2626' : 'rgba(255, 59, 92, 0.85)' },
            { label: 'PENDING', data: pendData, backgroundColor: isLight ? '#94a3b8' : 'rgba(100, 116, 139, 0.65)' }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          scales: {
            x: { stacked: true, ticks: { color: tickColor }, grid: { color: gridColor } },
            y: { stacked: true, beginAtZero: true, ticks: { color: tickColor, precision: 0 }, grid: { color: gridColor } }
          },
          plugins: { legend: { labels: { color: tickColor, font: { size: 11 } } } }
        }
      });
    }

    if (state.charts.status) state.charts.status.destroy();
    var stCanvas = document.getElementById('statusChart');
    if (stCanvas) {
      state.charts.status = new Chart(stCanvas.getContext('2d'), {
        type: 'doughnut',
        data: {
          labels: ['PASS', 'FAIL', 'PENDING'],
          datasets: [{
            data: [state.kpis.passedLatest || 0, state.kpis.failedLatest || 0, state.kpis.pendingLatest || 0],
            backgroundColor: [isLight ? '#15803d' : '#39ff14', isLight ? '#dc2626' : '#ff3b5c', isLight ? '#94a3b8' : '#475569'],
            borderColor: borderCol,
            borderWidth: 2
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          cutout: '64%',
          plugins: { legend: { position: 'right', labels: { color: tickColor, font: { size: 11 } } } }
        }
      });
    }
  }

  function renderAssetCards() {
    var q = (document.getElementById('filterSearch').value || '').trim().toLowerCase();
    var cat = document.getElementById('filterCategory').value;
    var loc = document.getElementById('filterLocation').value;
    var st = document.getElementById('filterStatus').value;

    var filtered = state.assets.filter(function (a) {
      if (a.activeStatus !== 'ACTIVE') return false;
      if (cat !== 'ALL' && a.category !== cat) return false;
      if (loc !== 'ALL' && a.location !== loc) return false;
      if (st === 'PASS' && a.lastStatus !== 'PASS') return false;
      if (st === 'FAIL' && a.lastStatus !== 'FAIL') return false;
      if (st === 'PENDING' && a.lastStatus !== 'PENDING') return false;
      if (st === 'EXPIRING' && !(a.daysToExpiry !== '' && Number(a.daysToExpiry) <= 30)) return false;
      if (st === 'NO_GPS' && (a.latitude !== '' && a.longitude !== '')) return false;
      if (q) {
        var hay = (a.assetTag + ' ' + a.category + ' ' + a.subType + ' ' + a.location + ' ' + a.notes).toLowerCase();
        if (hay.indexOf(q) === -1) return false;
      }
      return true;
    });

    document.getElementById('filterCountBadge').textContent = filtered.length + ' Assets';
    var canInspect = state.user && state.user.role !== 'VIEWER';
    var isAdmin = state.user && state.user.role === 'ADMIN';

    var grid = document.getElementById('assetCardsGrid');
    if (filtered.length === 0) {
      grid.innerHTML = '<div class="glass-panel panel-pad muted">No assets match the selected filters.</div>';
      return;
    }

    grid.innerHTML = filtered.map(function (a) {
      var stLower = (a.lastStatus || 'PENDING').toLowerCase();
      var badgeCls = stLower === 'pass' ? 'badge-pass' : (stLower === 'fail' ? 'badge-fail' : 'badge-pending');
      var compPct = a.compliancePct === null ? 0 : a.compliancePct;
      var compLbl = a.compliancePct === null ? 'N/A' : compPct + '%';
      var barColor = a.compliancePct === null ? '#64748b' : (compPct >= 80 ? 'var(--green)' : (compPct >= 50 ? 'var(--amber)' : 'var(--red)'));
      var expText = a.daysToExpiry !== '' ? (a.daysToExpiry + 'd') : 'TBD';
      var expWarn = a.daysToExpiry !== '' && Number(a.daysToExpiry) <= 30;
      var hasGps = a.latitude !== '' && a.longitude !== '';

      return '<article class="asset-card status-' + stLower + '">' +
        '<div class="card-top">' +
          '<span class="tag-chip">' + esc(a.assetTag) + '</span>' +
          '<div class="btn-row">' +
            (expWarn ? '<span class="badge badge-warn">EXP ' + esc(expText) + '</span>' : '') +
            '<span class="badge ' + badgeCls + '">' + esc(a.lastStatus) + '</span>' +
          '</div>' +
        '</div>' +
        '<div class="card-meta"><b>' + esc(a.subType) + '</b>' +
          (a.sizeSpecs && a.sizeSpecs !== 'TBD' ? ' <span class="muted">(' + esc(a.sizeSpecs) + ')</span>' : '') +
          '<div class="card-loc">' + esc(a.location) + ' <span class="mono-text">[' + esc(a.floor) + ']</span></div>' +
        '</div>' +
        '<div class="card-stats">' +
          '<div><span class="card-stat-lbl">Compliance</span><span class="card-stat-val">' + compLbl + '</span></div>' +
          '<div><span class="card-stat-lbl">Last Check</span><span class="card-stat-val">' + esc(a.lastInspectionDate || 'Never') + '</span></div>' +
          '<div><span class="card-stat-lbl">GPS Pin</span><span class="card-stat-val" style="color:' + (hasGps ? 'var(--green)' : 'var(--amber)') + '">' + (hasGps ? 'PINNED' : 'MISSING') + '</span></div>' +
        '</div>' +
        '<div class="mini-bar"><div class="mini-bar-fill" style="width:' + compPct + '%;background:' + barColor + '"></div></div>' +
        '<div class="card-actions">' +
          (canInspect ? '<button class="btn btn-xs btn-green" onclick="window.ATRApp.startInspectionForTag(\'' + esc(a.assetTag) + '\')">+ Inspect</button>' : '') +
          '<button class="btn btn-xs btn-cyan" onclick="window.ATRApp.openPassport(\'' + esc(a.assetTag) + '\')">Report</button>' +
          (canInspect ? '<button class="btn btn-xs btn-ghost" onclick="window.ATRApp.openPinOnMap(\'' + esc(a.assetTag) + '\')">GPS Pin</button>' : '') +
          (isAdmin ? '<button class="btn btn-xs btn-ghost" onclick="window.ATRApp.openEditAssetModal(\'' + esc(a.assetTag) + '\')">Edit</button>' : '') +
        '</div>' +
      '</article>';
    }).join('');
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
      var extra = document.createElement('option');
      extra.value = a.location; extra.textContent = a.location;
      locSel.appendChild(extra);
    }
    locSel.value = a.location;

    document.getElementById('eaFloor').value = a.floor || 'Outdoor';
    document.getElementById('eaSize').value = a.sizeSpecs || '';
    document.getElementById('eaExpiry').value = a.expirationDate || '';
    document.getElementById('eaNextMaint').value = a.nextMaintenance || '';
    document.getElementById('eaStatus').value = a.activeStatus || 'ACTIVE';
    document.getElementById('eaNotes').value = a.notes || '';
    document.getElementById('editAssetModal').classList.remove('hidden');
  }

  /* ============================ VIEW 2: PROGRESSIVE INSPECTION ============================ */

  function initInspectionMeta() {
    var today = new Date().toISOString().slice(0, 10);
    var dateEl = document.getElementById('inspDate');
    if (dateEl && !dateEl.value) dateEl.value = today;

    var doneEl = document.getElementById('inspDoneBy');
    if (doneEl && !doneEl.value) {
      doneEl.value = state.config.DEFAULT_INSPECTOR || (state.user ? state.user.fullName + ' — ' + state.user.jobTitle : '');
    }
    renderInspectionCategories();
  }

  function resetInspectionForm() {
    state.insp = resetInspObj();
    document.getElementById('inspectionForm').reset();
    document.getElementById('inspDate').value = new Date().toISOString().slice(0, 10);
    document.getElementById('inspDoneBy').value = state.config.DEFAULT_INSPECTOR || '';
    document.getElementById('inspPhotoPreviewWrap').classList.add('hidden');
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
    toast('Loaded ' + asset.assetTag + ' for fast monthly inspection.', 'ok');
  }

  function renderInspectionCategories() {
    var box = document.getElementById('inspCategoryChoices');
    if (!box) return;
    box.innerHTML = state.categories.filter(function (c) { return c.active; }).map(function (c) {
      var sel = state.insp.category === c.code ? ' selected' : '';
      var count = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE' && a.category === c.code; }).length;
      return '<button type="button" class="choice-btn' + sel + '" data-insp-cat="' + esc(c.code) + '">' +
        '<div style="color:' + esc(c.color) + ';font-family:monospace;font-size:11px;">' + esc(c.code) + ' (' + count + ')</div>' +
        '<div>' + esc(c.name) + '</div></button>';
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
    var box = document.getElementById('inspLocationChoices');

    var catLocSet = new Set(
      state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE' && a.category === state.insp.category; })
        .map(function (a) { return a.location; })
    );
    var allLocNames = Array.from(new Set(
      Array.from(catLocSet).concat(state.locations.filter(function (l) { return l.active; }).map(function (l) { return l.name; }))
    ));

    var filtered = allLocNames.filter(function (name) { return !search || name.toLowerCase().indexOf(search) !== -1; });
    box.innerHTML = filtered.map(function (name) {
      var sel = state.insp.location === name ? ' selected' : '';
      var hasUnits = catLocSet.has(name);
      return '<button type="button" class="choice-btn' + sel + '" data-insp-loc="' + esc(name) + '">' +
        '<div>' + esc(name) + '</div>' +
        '<div class="muted">' + (hasUnits ? 'Assigned unit(s) here' : 'Other village area') + '</div></button>';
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
    renderDynamicQuestions(asset.category);
    document.getElementById('inspDynamicQuestions').classList.remove('hidden');
    document.getElementById('stepSubmitCard').classList.remove('hidden');
    updateInspectionProgress();
    updateLiveVerdict();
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
          var chk = arrVal.indexOf(opt) !== -1 ? 'checked' : '';
          return '<label class="choice-btn"><input type="checkbox" data-qchk="' + esc(q.id) + '" value="' + esc(opt) + '" ' + chk + '> ' + esc(opt) + '</label>';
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
        scrollSmooth('qcard_' + q.id);
        return;
      }
      if (shouldShowConditional(q, val) && !(state.insp.answers[q.id + '__comment'] || '').trim()) {
        toast('Please enter required comment for: ' + q.label, 'err');
        scrollSmooth('qcard_' + q.id);
        return;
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
      resetInspectionForm();
      return;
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
      toast('Saved GPS coordinates for ' + pin.tag + '!', 'ok');
      if (onDone) onDone();
      await loadBootstrap(true);
      window.ATRMap.refresh(state);
    } catch (err) { toast('Failed to save GPS: ' + err.message, 'err'); }
  }
  async function saveMapLayerToServer(layerObj, onDone) {
    try {
      await apiCall('saveMapLayer', layerObj);
      toast('Saved map layer: ' + layerObj.name, 'ok');
      if (onDone) onDone();
      await loadBootstrap(true);
      window.ATRMap.refresh(state);
    } catch (err) { toast('Failed to save map layer: ' + err.message, 'err'); }
  }
  async function deleteMapLayerOnServer(layerId) {
    if (!confirm('Delete this map layer permanently?')) return;
    try {
      await apiCall('deleteMapLayer', { id: layerId });
      toast('Map layer deleted.', 'ok');
      await loadBootstrap(true);
      window.ATRMap.refresh(state);
    } catch (err) { toast('Delete failed: ' + err.message, 'err'); }
  }

  /* ============================ VIEW 4: TAG & QR STUDIO ============================ */

  function renderTagStudio() {
    var catSel = document.getElementById('newAssetCategory');
    var qrCat = document.getElementById('qrCatFilter');
    var locSel = document.getElementById('newAssetLocation');

    if (catSel) {
      var prevNewCat = catSel.value;
      catSel.innerHTML = state.categories.filter(function (c) { return c.active; }).map(function (c) {
        return '<option value="' + esc(c.code) + '">' + esc(c.code) + ' — ' + esc(c.name) + ' (Next #' + c.nextNumber + ')</option>';
      }).join('');
      if (prevNewCat) catSel.value = prevNewCat;
    }
    if (qrCat) {
      var prev = qrCat.value;
      qrCat.innerHTML = '<option value="ALL">All Categories</option>' +
        state.categories.map(function (c) { return '<option value="' + esc(c.code) + '">' + esc(c.code) + ' — ' + esc(c.name) + '</option>'; }).join('');
      if (prev) qrCat.value = prev;
    }
    if (locSel) {
      locSel.innerHTML = state.locations.filter(function (l) { return l.active; }).map(function (l) {
        return '<option value="' + esc(l.name) + '">' + esc(l.name) + ' (' + esc(l.zone) + ')</option>';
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
      notes: document.getElementById('newAssetNotes').value.trim()
    };
    try {
      var res = await apiCall('createAsset', payload);
      toast('Generated Unique Asset Tag: ' + res.assetTag, 'ok');
      document.getElementById('createAssetForm').reset();
      state.qrSelected.add(res.assetTag);
      await loadBootstrap(true);
    } catch (err) { toast('Failed to create asset: ' + err.message, 'err'); }
  }

  /* ============================ VIEW 5: REPORTS, SHAREPOINT & OUTLOOK EMAIL ============================ */

  function renderReportsView() {
    var mInp = document.getElementById('reportMonthInput');
    if (mInp && !mInp.value) mInp.value = state.kpis.currentMonthKey || new Date().toISOString().slice(0, 7);
    buildOutlookEmailPreview();
  }

  function buildOutlookEmailPreview() {
    var includeGps = document.getElementById('optIncludeGpsEmail').checked;
    var monthKey = document.getElementById('reportMonthInput').value || state.kpis.currentMonthKey || '';
    var k = state.kpis || {};
    var active = state.assets.filter(function (a) { return a.activeStatus === 'ACTIVE'; });
    var failed = active.filter(function (a) { return a.lastStatus === 'FAIL'; });
    var expiring = active.filter(function (a) { return a.daysToExpiry !== '' && Number(a.daysToExpiry) <= 30; });

    document.getElementById('emailSubjectPreview').value =
      (state.config.EMAIL_SUBJECT_PREFIX || '[SOS Gaza Security] Monthly Fixed Assets Compliance Report') + ' — ' + monthKey;

    var catRows = state.categories.map(function (c) {
      var list = active.filter(function (a) { return a.category === c.code; });
      if (list.length === 0) return '';
      var p = list.filter(function (a) { return a.lastStatus === 'PASS'; }).length;
      var f = list.filter(function (a) { return a.lastStatus === 'FAIL'; }).length;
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
        '<th style="padding:6px;text-align:left;">Asset Tag</th><th style="padding:6px;text-align:left;">Type</th><th style="padding:6px;text-align:left;">Location</th><th style="padding:6px;text-align:left;">Last Check</th>' +
        (includeGps ? '<th style="padding:6px;text-align:left;">Map</th>' : '') + '</tr></thead><tbody>' +
        failed.map(function (a) {
          var mapCell = includeGps ? '<td style="padding:6px;border:1px solid #e5e7eb;">' + (a.latitude !== '' ? '<a href="https://www.google.com/maps?q=' + a.latitude + ',' + a.longitude + '">Open</a>' : '—') + '</td>' : '';
          return '<tr><td style="padding:6px;border:1px solid #e5e7eb;"><b>' + esc(a.assetTag) + '</b></td><td style="padding:6px;border:1px solid #e5e7eb;">' + esc(a.subType) + '</td><td style="padding:6px;border:1px solid #e5e7eb;">' + esc(a.location) + '</td><td style="padding:6px;border:1px solid #e5e7eb;">' + esc(a.lastInspectionDate || '—') + '</td>' + mapCell + '</tr>';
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
      '<td style="padding:8px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;"><div style="font-size:16px;font-weight:bold;">' + (k.totalAssets || 0) + '</div><div style="font-size:10px;color:#475569;">ACTIVE ASSETS</div></td>' +
      '<td style="padding:8px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;"><div style="font-size:16px;font-weight:bold;color:#005691;">' + (k.monthlyCoveragePct || 0) + '%</div><div style="font-size:10px;color:#475569;">MONTHLY COVERAGE</div></td>' +
      '<td style="padding:8px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;"><div style="font-size:16px;font-weight:bold;color:#15803d;">' + (k.pureCompliancePct || 0) + '%</div><div style="font-size:10px;color:#475569;">PURE COMPLIANCE</div></td>' +
      '<td style="padding:8px;border:1px solid #cbd5e1;background:#f8fafc;text-align:center;"><div style="font-size:16px;font-weight:bold;color:#b91c1c;">' + (k.failedLatest || 0) + '</div><div style="font-size:10px;color:#475569;">ACTION NEEDED</div></td>' +
      '</tr></table>' +
      '<h4 style="color:#005691;margin:12px 0 6px;">Compliance Breakdown by Category (' + esc(monthKey) + ')</h4>' +
      '<table style="width:100%;border-collapse:collapse;font-size:12px;margin-bottom:12px;"><thead><tr style="background:#0f172a;color:#fff;"><th style="padding:6px;text-align:left;">Category</th><th style="padding:6px;">Total</th><th style="padding:6px;">Passed</th><th style="padding:6px;">Failed</th><th style="padding:6px;">Compliance</th></tr></thead><tbody>' + catRows + '</tbody></table>' +
      '<h4 style="color:#b91c1c;margin:12px 0 6px;">Action Required / Failed Assets</h4>' + failRows + expHtml +
      '<p style="margin-top:14px;">The updated 5-sheet Master Audit Excel workbook and lightweight Monthly PDF have been published to the shared SharePoint folder.</p>' +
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
        toast('Formatted HTML email copied! Paste directly into Outlook (Ctrl+V).', 'ok');
        return;
      }
    } catch (e) { /* fallback */ }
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
      box.innerHTML = 'Saved to Drive &amp; Downloaded: <a href="' + esc(res.driveUrl) + '" target="_blank" rel="noopener">' + esc(res.fileName) + '</a>';
      box.classList.remove('hidden');
      toast('Clean 5-sheet SharePoint Excel downloaded!', 'ok');
    } catch (err) { toast('Excel export failed: ' + err.message, 'err'); }
  }

  async function runMonthlyPdfExport() {
    try {
      var res = await apiCall('exportMonthlyPdf', {
        includeGPS: document.getElementById('optIncludeGpsPdf').checked,
        monthKey: document.getElementById('reportMonthInput').value
      });
      downloadBase64File(res.base64, res.fileName, res.mimeType);
      var box = document.getElementById('pdfDriveLinkBox');
      box.innerHTML = 'Saved to Drive &amp; Downloaded: <a href="' + esc(res.driveUrl) + '" target="_blank" rel="noopener">' + esc(res.fileName) + '</a>';
      box.classList.remove('hidden');
      toast('Lightweight Monthly PDF downloaded!', 'ok');
    } catch (err) { toast('PDF export failed: ' + err.message, 'err'); }
  }

  /* ============================ ASSET PASSPORT & QR SCANNER ============================ */

  async function openPassport(tag) {
    try {
      state.passportData = await apiCall('getAssetHistory', { assetTag: tag });
      renderPassportContent();
      document.getElementById('passportModal').classList.remove('hidden');
    } catch (err) { toast('Could not load Asset Passport: ' + err.message, 'err'); }
  }

  function renderPassportContent() {
    if (!state.passportData) return;
    var a = state.passportData.asset;
    var hist = state.passportData.history || [];
    var showGps = document.getElementById('passportShowGpsChk').checked;

    document.getElementById('passportTitle').textContent = 'Asset Passport — ' + a.assetTag;
    document.getElementById('passportSub').textContent = a.category + ' | ' + a.subType + ' | ' + a.location + ' (' + a.floor + ')';
    document.getElementById('passportInspectBtn').onclick = function () { startInspectionForTag(a.assetTag); };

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
          (h.criticalFailures ? '<div style="color:var(--red);font-size:12px;margin:4px 0;"><b>Critical Failures:</b> ' + esc(h.criticalFailures) + '</div>' : '') +
          '<div style="font-size:12px;margin-top:6px;display:grid;grid-template-columns:repeat(auto-fill,minmax(220px,1fr));gap:4px;">' + ansList + '</div>' +
          (h.generalComments ? '<div style="margin-top:6px;font-size:12px;"><b>Comments:</b> ' + esc(h.generalComments) + '</div>' : '') +
          (h.photoUrl ? '<div style="margin-top:6px;"><a style="color:var(--cyan);font-size:12px;font-weight:700;" target="_blank" rel="noopener" href="' + esc(h.photoUrl) + '">Open Inspection Photo (Restricted Drive)</a></div>' : '') +
          '</div>';
      }).join('');

    document.getElementById('passportBody').innerHTML =
      '<div class="passport-grid"><div style="display:flex;flex-direction:column;gap:5px;font-size:13px;">' +
      '<div><span class="muted">Status:</span> <b style="color:' + (a.lastStatus === 'PASS' ? 'var(--green)' : (a.lastStatus === 'FAIL' ? 'var(--red)' : 'var(--text-muted)')) + '">' + esc(a.lastStatus) + '</b> | <span class="muted">Compliance:</span> <b>' + (a.compliancePct === null ? 'N/A' : a.compliancePct + '%') + '</b> (' + a.passedInspections + '/' + a.totalInspections + ')</div>' +
      '<div><span class="muted">Specs / Size:</span> <b>' + esc(a.sizeSpecs) + '</b> | <span class="muted">Install Date:</span> ' + esc(a.installDate || '—') + '</div>' +
      '<div><span class="muted">Expiration Date:</span> <b>' + esc(a.expirationDate || 'TBD') + '</b> | <span class="muted">Next Maintenance:</span> ' + esc(a.nextMaintenance || '—') + '</div>' +
      gpsRow + (a.notes ? '<div><span class="muted">Notes:</span> ' + esc(a.notes) + '</div>' : '') + '</div>' +
      '<div style="background:#fff;padding:8px;border-radius:8px;text-align:center;align-self:start;border:1px solid #cbd5e1;">' +
      '<div id="passportQrBox" style="display:flex;justify-content:center;"></div>' +
      '<div style="color:#000;font-family:monospace;font-size:10px;font-weight:800;margin-top:4px;">' + esc(a.assetTag) + '</div></div></div>' +
      '<h4 style="color:var(--cyan);font-size:12.5px;margin-bottom:4px;">12-Month Compliance Matrix</h4>' + matrixHtml +
      '<h4 style="color:var(--cyan);font-size:12.5px;margin:14px 0 8px;">Inspection History (' + hist.length + ')</h4>' + histHtml;

    if (typeof QRCode !== 'undefined') {
      var baseUrl = (state.config.FRONTEND_BASE_URL || (window.location.origin + window.location.pathname)).replace(/\?.*$/, '');
      new QRCode(document.getElementById('passportQrBox'), { text: baseUrl + '?tag=' + encodeURIComponent(a.assetTag), width: 110, height: 110 });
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
    if (state.user && state.user.role !== 'VIEWER') startInspectionForTag(tag);
    else openPassport(tag);
  }

  /* ============================ VIEW 6: NO-CODE ADMIN STUDIO ============================ */

  function renderAdminStudio() {
    var optsHtml = state.categories.map(function (c) { return '<option value="' + esc(c.code) + '">' + esc(c.code) + ' — ' + esc(c.name) + '</option>'; }).join('');
    document.getElementById('qbCategory').innerHTML = optsHtml;
    var fCat = document.getElementById('qbFilterCat'), prevFCat = fCat.value;
    fCat.innerHTML = optsHtml;
    if (prevFCat) fCat.value = prevFCat;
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
        document.getElementById('catColor').value = c.color || '#00f0ff';
        document.getElementById('catActive').checked = c.active;
      });
    });
  }

  function renderLocationsAdminList() {
    var box = document.getElementById('locListContainer');
    box.innerHTML = state.locations.map(function (l) {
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
    document.getElementById('sidebarBackdrop').addEventListener('click', function () { toggleSidebar(false); });
    document.getElementById('brandHomeBtn').addEventListener('click', function () { closeCategoryDrilldown(); switchView('dashboard'); });

    document.getElementById('logoutBtn').addEventListener('click', function () { clearSession(); showLogin(); toast('Signed out securely.', 'ok'); });
    document.getElementById('refreshBtn').addEventListener('click', function () { loadBootstrap(); });
    document.getElementById('syncQueueBtn').addEventListener('click', syncOfflineQueueNow);
    document.getElementById('quickScanBtn').addEventListener('click', openQrScanner);
    document.getElementById('inspScanQrBtn').addEventListener('click', openQrScanner);
    document.getElementById('changePwdBtn').addEventListener('click', function () { document.getElementById('passwordModal').classList.remove('hidden'); });

    document.querySelectorAll('.nav-item').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var v = btn.getAttribute('data-view');
        if (v === 'dashboard') closeCategoryDrilldown();
        switchView(v);
      });
    });

    // Dashboard & Drilldown Controls
    document.getElementById('dashNewInspectBtn').addEventListener('click', function () { switchView('inspect'); });
    document.getElementById('dashOpenExportBtn').addEventListener('click', function () { switchView('reports'); });
    document.getElementById('dashViewAllUnitsBtn').addEventListener('click', function () { openCategoryDrilldown('ALL'); });
    document.getElementById('dashBackToCatsBtn').addEventListener('click', closeCategoryDrilldown);
    document.getElementById('drillAddAssetBtn').addEventListener('click', function () { openAddAssetForCategory(state.activeDashCategory); });
    document.getElementById('drillInspectCatBtn').addEventListener('click', function () { startInspectionForCategory(state.activeDashCategory); });

    ['filterSearch', 'filterCategory', 'filterLocation', 'filterStatus'].forEach(function (id) {
      document.getElementById(id).addEventListener('input', renderAssetCards);
      document.getElementById(id).addEventListener('change', function () {
        if (id === 'filterCategory') {
          state.activeDashCategory = document.getElementById('filterCategory').value;
          updateDrilldownHeader();
        }
        renderAssetCards();
      });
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
          notes: document.getElementById('eaNotes').value.trim()
        });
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
          toast('Map coordinates attached to inspection!', 'ok');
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
    document.getElementById('exportMonthlyPdfBtn').addEventListener('click', runMonthlyPdfExport);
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
    document.getElementById('passportPrintBtn').addEventListener('click', function () { window.print(); });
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
    openCategoryDrilldown: openCategoryDrilldown,
    openAddAssetForCategory: openAddAssetForCategory,
    openEditAssetModal: openEditAssetModal,
    openPinOnMap: openPinOnMap
  };
})();
