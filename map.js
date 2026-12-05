/**
 * ============================================================================
 * A-TRACKER v2.1.0 — 3D Interactive GIS & Evacuation Map Engine (map.js)
 * Powered by MapLibre GL JS 4.7.1 | Real 3D Pitch/Rotation + Custom SVG Icons
 * Dual Instances: Dashboard Embedded 3D Map + Full GIS & Evacuation Studio
 * Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026
 * ============================================================================
 */
window.ATRMap = (function () {
  'use strict';

  var CATEGORY_DEFAULTS = {
    FE: '#ff4d6d',
    AL: '#ffb800',
    SD: '#00e5ff',
    CC: '#39ff14',
    FA: '#10b981',
    IF: '#f43f5e'
  };

  // Two independent 3D MapLibre instances
  var dashMap = null;
  var dashMarkers = [];
  var dashLocked = false;
  var dashIs3D = true;
  var dashControlsBound = false;

  var studioMap = null;
  var studioMarkers = [];
  var studioLocked = false;
  var studioIs3D = true;
  var studioControlsBound = false;

  var pinMarker = null;
  var pinModeActive = false;
  var pendingPin = null;
  var drawMode = null; // { type: 'EVAC_ROUTE' | 'BOUNDARY' | 'EXIT_POINT', points: [[lng,lat]...] }
  var inspectionPickCallback = null;

  var appStateRef = null;
  var appCallbacks = {};

  /* ============================ CUSTOM SVG EQUIPMENT ICONS ============================ */

  function getCategoryColor(code, categories) {
    if (categories && categories.length) {
      for (var i = 0; i < categories.length; i++) {
        if (categories[i].code === code && categories[i].color) return categories[i].color;
      }
    }
    return CATEGORY_DEFAULTS[code] || '#00e5ff';
  }

  function getCategoryIconSvg(code) {
    switch (String(code || '').toUpperCase()) {
      case 'FE': // Fire Extinguisher
        return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">' +
          '<path d="M9 6h6"/><path d="M12 3v3"/><path d="M15 4l3-1 1 3"/>' +
          '<path d="M9 6l-2 2v4"/><rect x="8" y="8" width="8" height="13" rx="3"/>' +
          '<line x1="8" y1="13" x2="16" y2="13"/></svg>';
      case 'AL': // Early Warning Alarm / Siren
        return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">' +
          '<path d="M18 8a6 6 0 0 0-12 0c0 7-3 9-3 9h18s-3-2-3-9"/>' +
          '<path d="M13.73 21a2 2 0 0 1-3.46 0"/>' +
          '<path d="M4.5 4.5l1.5 1.5"/><path d="M19.5 4.5L18 6"/></svg>';
      case 'SD': // Smoke Detector
        return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">' +
          '<path d="M4 7h16l-1.5 4h-13L4 7z"/>' +
          '<circle cx="12" cy="9" r="0.8" fill="currentColor"/>' +
          '<path d="M8 14c0 1.5 1.5 1.5 1.5 3S8 18.5 8 20"/>' +
          '<path d="M12 14c0 1.5 1.5 1.5 1.5 3S12 18.5 12 20"/>' +
          '<path d="M16 14c0 1.5 1.5 1.5 1.5 3S16 18.5 16 20"/></svg>';
      case 'CC': // CCTV Security Camera
        return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">' +
          '<path d="M3 8l13-3 3 7-13 3-3-7z"/>' +
          '<path d="M18 11l3 1.5v3l-3-1.5"/>' +
          '<path d="M7 14v5H4"/><circle cx="8" cy="10" r="1.2" fill="currentColor"/></svg>';
      case 'FA':
      case 'IF': // First Aid / IFAK
        return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">' +
          '<rect x="3" y="6" width="18" height="14" rx="2"/>' +
          '<path d="M9 6V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/>' +
          '<path d="M12 10v6"/><path d="M9 13h6"/></svg>';
      default: // Security Asset Shield
        return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">' +
          '<path d="M12 2l8 4v6c0 5-3.5 9-8 10-4.5-1-8-5-8-10V6l8-4z"/>' +
          '<circle cx="12" cy="12" r="2"/></svg>';
    }
  }

  /* ============================ MAPLIBRE STYLE BUILDER ============================ */

  function buildBaseStyle(initialLayer) {
    var init = initialLayer || 'satellite';
    return {
      version: 8,
      sources: {
        satellite: {
          type: 'raster',
          tiles: ['https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}'],
          tileSize: 256,
          maxzoom: 19,
          attribution: 'Esri World Imagery'
        },
        light: {
          type: 'raster',
          tiles: ['https://a.basemaps.cartocdn.com/light_all/{z}/{y}/{x}.png'],
          tileSize: 256,
          maxzoom: 20,
          attribution: 'CartoDB Light'
        },
        dark: {
          type: 'raster',
          tiles: ['https://a.basemaps.cartocdn.com/dark_all/{z}/{y}/{x}.png'],
          tileSize: 256,
          maxzoom: 20,
          attribution: 'CartoDB Dark'
        }
      },
      layers: [
        { id: 'base-satellite', type: 'raster', source: 'satellite', layout: { visibility: init === 'satellite' ? 'visible' : 'none' } },
        { id: 'base-light', type: 'raster', source: 'light', layout: { visibility: init === 'light' ? 'visible' : 'none' } },
        { id: 'base-dark', type: 'raster', source: 'dark', layout: { visibility: init === 'dark' ? 'visible' : 'none' } }
      ]
    };
  }

  function switchRasterLayer(m, layerName) {
    if (!m || !m.isStyleLoaded()) return;
    ['satellite', 'light', 'dark'].forEach(function (name) {
      var id = 'base-' + name;
      if (m.getLayer(id)) {
        m.setLayoutProperty(id, 'visibility', name === layerName ? 'visible' : 'none');
      }
    });
  }

  function ensureVectorSources(m) {
    if (!m.getSource('custom-layers')) {
      m.addSource('custom-layers', { type: 'geojson', data: { type: 'FeatureCollection', features: [] } });
      m.addLayer({
        id: 'custom-poly-fill',
        type: 'fill',
        source: 'custom-layers',
        filter: ['==', ['geometry-type'], 'Polygon'],
        paint: { 'fill-color': ['coalesce', ['get', 'color'], '#00e5ff'], 'fill-opacity': 0.18 }
      });
      m.addLayer({
        id: 'custom-line-stroke',
        type: 'line',
        source: 'custom-layers',
        filter: ['any', ['==', ['geometry-type'], 'LineString'], ['==', ['geometry-type'], 'Polygon']],
        paint: {
          'line-color': ['coalesce', ['get', 'color'], '#39ff14'],
          'line-width': 4,
          'line-dasharray': [2, 1.5]
        }
      });
      m.addLayer({
        id: 'custom-point-dot',
        type: 'circle',
        source: 'custom-layers',
        filter: ['==', ['geometry-type'], 'Point'],
        paint: {
          'circle-radius': 8,
          'circle-color': ['coalesce', ['get', 'color'], '#ffb800'],
          'circle-stroke-width': 2,
          'circle-stroke-color': '#111827'
        }
      });
    }

    if (!m.getSource('draw-preview')) {
      m.addSource('draw-preview', { type: 'geojson', data: { type: 'FeatureCollection', features: [] } });
      m.addLayer({
        id: 'draw-preview-line',
        type: 'line',
        source: 'draw-preview',
        paint: { 'line-color': '#39ff14', 'line-width': 3.5, 'line-dasharray': [2, 1] }
      });
      m.addLayer({
        id: 'draw-preview-pts',
        type: 'circle',
        source: 'draw-preview',
        paint: { 'circle-radius': 6, 'circle-color': '#ffb800', 'circle-stroke-width': 2, 'circle-stroke-color': '#111827' }
      });
    }
  }

  function buildCustomLayersFC(mapLayers) {
    var features = [];
    (mapLayers || []).forEach(function (lyr) {
      if (!lyr.geoJson) return;
      var color = lyr.color || '#39ff14';
      var list = lyr.geoJson.type === 'FeatureCollection'
        ? (lyr.geoJson.features || [])
        : (lyr.geoJson.type === 'Feature' ? [lyr.geoJson] : []);
      list.forEach(function (feat) {
        if (!feat || !feat.geometry) return;
        features.push({
          type: 'Feature',
          properties: Object.assign({}, feat.properties || {}, { name: lyr.name, layerType: lyr.layerType, color: color }),
          geometry: feat.geometry
        });
      });
    });
    return { type: 'FeatureCollection', features: features };
  }

  function createEquipmentMarkerElement(asset, color) {
    var el = document.createElement('div');
    el.className = 'atr-3d-marker';
    el.style.setProperty('--m-color', color);
    el.title = asset.assetTag + ' — ' + asset.location + ' (' + asset.lastStatus + ')';
    el.innerHTML = getCategoryIconSvg(asset.category) +
      '<span class="m-status-dot ' + esc(asset.lastStatus || 'PENDING') + '"></span>';
    return el;
  }

  function buildAssetPopupHtml(a, state) {
    var stColor = a.lastStatus === 'PASS' ? '#15803d' : (a.lastStatus === 'FAIL' ? '#dc2626' : '#64748b');
    return '<div style="font-family:Segoe UI,Arial,sans-serif;min-width:205px;color:#0f172a;">' +
      '<div style="font-weight:800;font-size:13px;color:#005691;">' + esc(a.assetTag) + '</div>' +
      '<div style="font-size:11.5px;margin:2px 0;"><b>' + esc(a.category) + '</b> — ' + esc(a.subType) + '</div>' +
      '<div style="font-size:11px;color:#334155;">' + esc(a.location) + ' (' + esc(a.floor) + ')</div>' +
      '<div style="font-size:11px;margin:4px 0;">Status: <b style="color:' + stColor + ';">' + esc(a.lastStatus) + '</b> | Last: ' + esc(a.lastInspectionDate || 'Never') + '</div>' +
      '<div style="font-size:10px;font-family:monospace;color:#64748b;">' + a.latitude + ', ' + a.longitude + '</div>' +
      '<div style="display:flex;gap:6px;margin-top:8px;">' +
      '<button onclick="window.ATRApp.openPassport(\'' + esc(a.assetTag) + '\')" style="flex:1;padding:5px 7px;border:none;border-radius:5px;background:#0f172a;color:#00e5ff;font-size:11px;font-weight:700;cursor:pointer;">Passport</button>' +
      (state.user && state.user.role !== 'VIEWER'
        ? '<button onclick="window.ATRApp.startInspectionForTag(\'' + esc(a.assetTag) + '\')" style="flex:1;padding:5px 7px;border:none;border-radius:5px;background:#15803d;color:#fff;font-size:11px;font-weight:700;cursor:pointer;">+ Inspect</button>'
        : '') +
      '</div></div>';
  }

  /* ============================ 1. DASHBOARD EMBEDDED 3D MAP ============================ */

  function initDashboardMap(state, callbacks) {
    appStateRef = state;
    if (callbacks) appCallbacks = Object.assign({}, appCallbacks, callbacks);
    if (typeof maplibregl === 'undefined') return;

    renderDashboardLegend(state);

    var container = document.getElementById('dashMap3DCanvas');
    if (!container) return;

    if (!dashControlsBound) {
      dashControlsBound = true;
      var tiltBtn = document.getElementById('dashMapTiltBtn');
      if (tiltBtn) {
        tiltBtn.addEventListener('click', function () {
          dashIs3D = !dashIs3D;
          if (dashMap) dashMap.easeTo({ pitch: dashIs3D ? 55 : 0, bearing: dashIs3D ? -18 : 0, duration: 550 });
        });
      }
      var lockBtn = document.getElementById('dashMapLockBtn');
      if (lockBtn) lockBtn.addEventListener('click', function () { setDashMapLocked(!dashLocked); });
      var unlockBtn = document.getElementById('dashMapUnlockBtn');
      if (unlockBtn) unlockBtn.addEventListener('click', function () { setDashMapLocked(false); });
    }

    if (dashMap) {
      renderDashboardMarkers(state);
      setTimeout(function () { dashMap.resize(); }, 180);
      return;
    }

    var lat = parseFloat(state.config.MAP_CENTER_LAT) || 31.375864;
    var lng = parseFloat(state.config.MAP_CENTER_LNG) || 34.29109;
    var zoom = Math.min(parseFloat(state.config.MAP_DEFAULT_ZOOM) || 18.5, 19);

    dashMap = new maplibregl.Map({
      container: 'dashMap3DCanvas',
      style: buildBaseStyle('satellite'),
      center: [lng, lat],
      zoom: zoom,
      pitch: 55,
      bearing: -18,
      maxZoom: 21,
      antialias: true
    });

    dashMap.addControl(new maplibregl.NavigationControl({ visualizePitch: true }), 'top-left');

    dashMap.on('load', function () {
      ensureVectorSources(dashMap);
      renderDashboardMarkers(appStateRef);
    });

    setDashMapLocked(window.innerWidth <= 820);
  }

  function setDashMapLocked(locked) {
    dashLocked = Boolean(locked);
    var guard = document.getElementById('dashMapScrollGuard');
    var btn = document.getElementById('dashMapLockBtn');
    if (guard) guard.classList.toggle('hidden', !dashLocked);
    if (btn) {
      btn.textContent = dashLocked ? 'Unlock 3D Map' : 'Lock Map';
      btn.className = dashLocked ? 'btn btn-xs btn-cyan' : 'btn btn-xs btn-amber';
    }
    toggleMapInteractions(dashMap, !dashLocked);
  }

  function renderDashboardLegend(state) {
    var box = document.getElementById('dashMapLegend');
    if (!box) return;
    box.innerHTML = (state.categories || []).filter(function (c) { return c.active; }).map(function (c) {
      var col = getCategoryColor(c.code, state.categories);
      return '<span class="legend-pill" style="border-color:' + esc(col) + ';color:' + esc(col) + ';">' +
        getCategoryIconSvg(c.code) + '<span style="color:var(--text-main);">' + esc(c.code) + ' — ' + esc(c.name) + '</span></span>';
    }).join('');
  }

  function renderDashboardMarkers(state) {
    if (!dashMap || !state) return;
    dashMarkers.forEach(function (m) { m.remove(); });
    dashMarkers = [];

    var active = (state.assets || []).filter(function (a) { return a.activeStatus === 'ACTIVE'; });
    var pinned = 0;

    active.forEach(function (a) {
      if (a.latitude !== '' && a.longitude !== '' && !isNaN(Number(a.latitude)) && !isNaN(Number(a.longitude))) {
        pinned++;
        var col = getCategoryColor(a.category, state.categories);
        var el = createEquipmentMarkerElement(a, col);
        var popup = new maplibregl.Popup({ offset: 22 }).setHTML(buildAssetPopupHtml(a, state));
        var mk = new maplibregl.Marker({ element: el })
          .setLngLat([Number(a.longitude), Number(a.latitude)])
          .setPopup(popup)
          .addTo(dashMap);
        dashMarkers.push(mk);
      }
    });

    var statEl = document.getElementById('dashMapPinnedStat');
    if (statEl) statEl.textContent = 'Pinned: ' + pinned + ' / ' + active.length;

    if (dashMap.isStyleLoaded() && dashMap.getSource('custom-layers')) {
      dashMap.getSource('custom-layers').setData(buildCustomLayersFC(state.mapLayers));
    }
  }

  /* ============================ 2. FULL 3D GIS & EVACUATION STUDIO ============================ */

  function initStudioMap(state, callbacks) {
    appStateRef = state;
    if (callbacks) appCallbacks = Object.assign({}, appCallbacks, callbacks);
    if (typeof maplibregl === 'undefined') return;

    if (!studioControlsBound) {
      studioControlsBound = true;
      bindStudioControls();
    }

    if (studioMap) {
      refreshStudio(state);
      setTimeout(function () { studioMap.resize(); }, 200);
      return;
    }

    var lat = parseFloat(state.config.MAP_CENTER_LAT) || 31.375864;
    var lng = parseFloat(state.config.MAP_CENTER_LNG) || 34.29109;
    var zoom = Math.min(parseFloat(state.config.MAP_DEFAULT_ZOOM) || 18.8, 19);

    studioMap = new maplibregl.Map({
      container: 'villageMapCanvas',
      style: buildBaseStyle('satellite'),
      center: [lng, lat],
      zoom: zoom,
      pitch: 52,
      bearing: -15,
      maxZoom: 21,
      antialias: true
    });

    studioMap.addControl(new maplibregl.NavigationControl({ visualizePitch: true }), 'top-left');

    studioMap.on('load', function () {
      ensureVectorSources(studioMap);
      refreshStudio(appStateRef);
    });

    studioMap.on('click', handleStudioClick);
    setStudioLocked(window.innerWidth <= 820);
  }

  function setStudioLocked(locked) {
    studioLocked = Boolean(locked);
    var guard = document.getElementById('mapScrollGuard');
    var btn = document.getElementById('mapLockToggleBtn');
    if (guard) guard.classList.toggle('hidden', !studioLocked);
    if (btn) {
      btn.textContent = studioLocked ? 'Unlock 3D Map' : 'Lock Map (Scroll)';
      btn.className = studioLocked ? 'btn btn-xs btn-cyan' : 'btn btn-xs btn-amber';
    }
    toggleMapInteractions(studioMap, !studioLocked);
  }

  function toggleMapInteractions(m, enabled) {
    if (!m) return;
    if (enabled) {
      m.dragPan.enable();
      m.scrollZoom.enable();
      m.touchZoomRotate.enable();
      m.dragRotate.enable();
    } else {
      m.dragPan.disable();
      m.scrollZoom.disable();
      m.touchZoomRotate.disable();
      m.dragRotate.disable();
    }
  }

  function bindStudioControls() {
    var tiltBtn = document.getElementById('mapTiltToggleBtn');
    if (tiltBtn) {
      tiltBtn.addEventListener('click', function () {
        studioIs3D = !studioIs3D;
        if (studioMap) studioMap.easeTo({ pitch: studioIs3D ? 55 : 0, bearing: studioIs3D ? -15 : 0, duration: 550 });
      });
    }

    var lockBtn = document.getElementById('mapLockToggleBtn');
    if (lockBtn) lockBtn.addEventListener('click', function () { setStudioLocked(!studioLocked); });
    var unlockBtn = document.getElementById('mapUnlockOverlayBtn');
    if (unlockBtn) unlockBtn.addEventListener('click', function () { setStudioLocked(false); });

    var baseSel = document.getElementById('mapBaseSelect');
    if (baseSel) baseSel.addEventListener('change', function () { switchRasterLayer(studioMap, baseSel.value); });

    ['mapCatFilter', 'mapFloorFilter', 'mapStatusFilter', 'mapShowLayersChk'].forEach(function (id) {
      var el = document.getElementById(id);
      if (el) el.addEventListener('change', function () { refreshStudio(appStateRef); });
    });

    var pinAssetSel = document.getElementById('mapPinAssetSelect');
    if (pinAssetSel) {
      pinAssetSel.addEventListener('change', function () {
        var asset = findAsset(pinAssetSel.value);
        if (asset) {
          var fl = document.getElementById('mapPinFloorSelect');
          if (fl && asset.floor) fl.value = asset.floor;
          if (asset.latitude !== '' && asset.longitude !== '') {
            if (studioMap) studioMap.flyTo({ center: [Number(asset.longitude), Number(asset.latitude)], zoom: 19.5 });
            setPinPreviewText(asset.assetTag + ' currently at ' + asset.latitude + ', ' + asset.longitude);
          } else {
            setPinPreviewText(asset.assetTag + ' has no GPS coordinates yet.');
          }
        }
      });
    }

    var gpsBtn = document.getElementById('mapUseMyGpsBtn');
    if (gpsBtn) gpsBtn.addEventListener('click', captureBrowserGpsForPin);

    var clickPinBtn = document.getElementById('mapClickPinBtn');
    if (clickPinBtn) {
      clickPinBtn.addEventListener('click', function () {
        var tag = document.getElementById('mapPinAssetSelect').value;
        if (!tag && !inspectionPickCallback) {
          appCallbacks.toast('Select an asset first.', 'err');
          return;
        }
        cancelDraw();
        setStudioLocked(false);
        pinModeActive = true;
        setPinPreviewText('Tap anywhere on the 3D map to place marker (draggable).');
        appCallbacks.toast('Pin mode active — tap on 3D map to place equipment icon.', 'ok');
      });
    }

    var savePinBtn = document.getElementById('mapSavePinBtn');
    if (savePinBtn) savePinBtn.addEventListener('click', saveActivePin);

    var evacBtn = document.getElementById('drawEvacRouteBtn');
    var bndBtn = document.getElementById('drawBoundaryBtn');
    var exitBtn = document.getElementById('drawExitPointBtn');
    if (evacBtn) evacBtn.addEventListener('click', function () { startDraw('EVAC_ROUTE', '#39ff14'); });
    if (bndBtn) bndBtn.addEventListener('click', function () { startDraw('BOUNDARY', '#00e5ff'); });
    if (exitBtn) exitBtn.addEventListener('click', function () { startDraw('EXIT_POINT', '#ffb800'); });

    var finDraw = document.getElementById('finishDrawBtn');
    var canDraw = document.getElementById('cancelDrawBtn');
    if (finDraw) finDraw.addEventListener('click', finishDraw);
    if (canDraw) canDraw.addEventListener('click', cancelDraw);

    var geoImport = document.getElementById('importGeoJsonInput');
    if (geoImport) geoImport.addEventListener('change', handleGeoJsonImport);

    var expGeo = document.getElementById('mapExportGeoJsonBtn');
    var expKml = document.getElementById('mapExportKmlBtn');
    var expCsv = document.getElementById('mapExportCsvBtn');
    if (expGeo) expGeo.addEventListener('click', function () { exportGeoJSON(appStateRef); });
    if (expKml) expKml.addEventListener('click', function () { exportKML(appStateRef); });
    if (expCsv) expCsv.addEventListener('click', function () { exportCSV(appStateRef); });
  }

  function refreshStudio(state) {
    appStateRef = state;
    if (!state) return;
    populateStudioSelectors(state);
    renderSavedLayersList(state);

    if (!studioMap) return;

    studioMarkers.forEach(function (m) { m.remove(); });
    studioMarkers = [];

    var catFilter = (document.getElementById('mapCatFilter') || {}).value || 'ALL';
    var floorFilter = (document.getElementById('mapFloorFilter') || {}).value || 'ALL';
    var statusFilter = (document.getElementById('mapStatusFilter') || {}).value || 'ALL';
    var showLayers = (document.getElementById('mapShowLayersChk') || { checked: true }).checked;

    var activeAssets = (state.assets || []).filter(function (a) { return a.activeStatus === 'ACTIVE'; });
    var pinnedTotal = 0;

    activeAssets.forEach(function (a) {
      if (a.latitude !== '' && a.longitude !== '' && !isNaN(Number(a.latitude)) && !isNaN(Number(a.longitude))) {
        pinnedTotal++;
        if (catFilter !== 'ALL' && a.category !== catFilter) return;
        if (floorFilter !== 'ALL' && a.floor !== floorFilter) return;
        if (statusFilter !== 'ALL' && a.lastStatus !== statusFilter) return;

        var col = getCategoryColor(a.category, state.categories);
        var el = createEquipmentMarkerElement(a, col);
        var popup = new maplibregl.Popup({ offset: 22 }).setHTML(buildAssetPopupHtml(a, state));
        var mk = new maplibregl.Marker({ element: el })
          .setLngLat([Number(a.longitude), Number(a.latitude)])
          .setPopup(popup)
          .addTo(studioMap);
        studioMarkers.push(mk);
      }
    });

    var statEl = document.getElementById('mapPinnedStat');
    if (statEl) statEl.textContent = 'Pinned: ' + pinnedTotal + ' / ' + activeAssets.length;

    if (studioMap.isStyleLoaded() && studioMap.getSource('custom-layers')) {
      studioMap.getSource('custom-layers').setData(showLayers ? buildCustomLayersFC(state.mapLayers) : { type: 'FeatureCollection', features: [] });
    }
  }

  function populateStudioSelectors(state) {
    var catSel = document.getElementById('mapCatFilter');
    if (catSel && catSel.options.length <= 1) {
      (state.categories || []).forEach(function (c) {
        var opt = document.createElement('option');
        opt.value = c.code; opt.textContent = c.code + ' — ' + c.name;
        catSel.appendChild(opt);
      });
    }

    var pinSel = document.getElementById('mapPinAssetSelect');
    if (pinSel) {
      var prev = pinSel.value;
      pinSel.innerHTML = '<option value="">-- Select Asset to Pin --</option>';
      (state.assets || []).filter(function (a) { return a.activeStatus === 'ACTIVE'; }).forEach(function (a) {
        var opt = document.createElement('option');
        opt.value = a.assetTag;
        var hasGps = a.latitude !== '' && a.longitude !== '';
        opt.textContent = (hasGps ? '[PINNED] ' : '[UNPINNED] ') + a.assetTag + ' — ' + a.location;
        pinSel.appendChild(opt);
      });
      if (prev) pinSel.value = prev;
    }
  }

  function renderSavedLayersList(state) {
    var listEl = document.getElementById('savedLayersList');
    if (!listEl) return;
    listEl.innerHTML = '';
    (state.mapLayers || []).forEach(function (lyr) {
      var item = document.createElement('div');
      item.className = 'layer-item';
      item.innerHTML =
        '<div><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:' + esc(lyr.color) + ';margin-right:6px;"></span>' +
        '<b>' + esc(lyr.name) + '</b> <span class="muted">(' + esc(lyr.layerType) + ')</span></div>' +
        '<button class="btn btn-xs btn-danger-outline" data-del-layer="' + esc(lyr.id) + '">Del</button>';
      listEl.appendChild(item);
    });
    listEl.querySelectorAll('[data-del-layer]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        if (appCallbacks.onDeleteLayer) appCallbacks.onDeleteLayer(btn.getAttribute('data-del-layer'));
      });
    });
  }

  function focusAndPinAsset(assetTag, onPickedForInspection) {
    inspectionPickCallback = onPickedForInspection || null;
    var pinSel = document.getElementById('mapPinAssetSelect');
    if (pinSel && assetTag) {
      pinSel.value = assetTag;
      pinSel.dispatchEvent(new Event('change'));
    }
    setStudioLocked(false);
    pinModeActive = true;
    setPinPreviewText('Tap 3D map or press Capture GPS for ' + (assetTag || 'selected asset'));
    if (studioMap) setTimeout(function () { studioMap.resize(); }, 220);
  }

  function handleStudioClick(e) {
    if (studioLocked) return;
    var lat = round6(e.lngLat.lat);
    var lng = round6(e.lngLat.lng);

    if (drawMode) {
      drawMode.points.push([lng, lat]);
      updateDrawPreview();
      document.getElementById('drawStatusHint').textContent = drawMode.type === 'EXIT_POINT'
        ? 'Point placed (' + lat + ', ' + lng + '). Enter name & click Save Layer.'
        : drawMode.points.length + ' points placed. Tap more points or Save Layer.';
      return;
    }

    if (pinModeActive) {
      placeDraggablePin(lat, lng, 'Manual Pin');
    }
  }

  function placeDraggablePin(lat, lng, accuracy) {
    var tag = document.getElementById('mapPinAssetSelect').value;
    var floor = document.getElementById('mapPinFloorSelect').value;
    pendingPin = { tag: tag, lat: round6(lat), lng: round6(lng), accuracy: accuracy, floor: floor };

    if (pinMarker) pinMarker.remove();
    pinMarker = new maplibregl.Marker({ color: '#00e5ff', draggable: true })
      .setLngLat([pendingPin.lng, pendingPin.lat])
      .addTo(studioMap);

    pinMarker.on('dragend', function () {
      var pos = pinMarker.getLngLat();
      pendingPin.lat = round6(pos.lat);
      pendingPin.lng = round6(pos.lng);
      pendingPin.accuracy = 'Manual Pin (Adjusted)';
      setPinPreviewText('Pinned: ' + pendingPin.lat + ', ' + pendingPin.lng + ' (drag to fine-tune)');
    });

    studioMap.flyTo({ center: [pendingPin.lng, pendingPin.lat], zoom: Math.max(studioMap.getZoom(), 19.2) });
    setPinPreviewText('Pinned: ' + pendingPin.lat + ', ' + pendingPin.lng + ' (' + accuracy + ')');
    var saveBtn = document.getElementById('mapSavePinBtn');
    if (saveBtn) {
      saveBtn.classList.remove('hidden');
      saveBtn.textContent = inspectionPickCallback ? 'Use Coordinates in Inspection' : 'Save Coordinates to DB';
    }
  }

  function captureBrowserGpsForPin() {
    if (!navigator.geolocation) { appCallbacks.toast('Geolocation not supported.', 'err'); return; }
    setStudioLocked(false);
    setPinPreviewText('Acquiring high-accuracy GPS lock...');
    navigator.geolocation.getCurrentPosition(
      function (pos) {
        pinModeActive = true;
        placeDraggablePin(pos.coords.latitude, pos.coords.longitude, Math.round(pos.coords.accuracy) + 'm GPS');
        appCallbacks.toast('GPS acquired (±' + Math.round(pos.coords.accuracy) + 'm). Drag pin to refine.', 'ok');
      },
      function (err) {
        setPinPreviewText('GPS failed: ' + err.message + '. Use Drop Pin on Map instead.');
        appCallbacks.toast('GPS Error: ' + err.message, 'err');
      },
      { enableHighAccuracy: true, timeout: 12000, maximumAge: 0 }
    );
  }

  function saveActivePin() {
    if (!pendingPin) return;
    pendingPin.floor = document.getElementById('mapPinFloorSelect').value;
    if (inspectionPickCallback) {
      var cb = inspectionPickCallback;
      inspectionPickCallback = null;
      clearTempPin();
      cb(pendingPin);
      return;
    }
    if (!pendingPin.tag) { appCallbacks.toast('Select an asset tag first.', 'err'); return; }
    if (appCallbacks.onSavePin) appCallbacks.onSavePin(pendingPin, function () { clearTempPin(); });
  }

  function clearTempPin() {
    pinModeActive = false;
    pendingPin = null;
    if (pinMarker) { pinMarker.remove(); pinMarker = null; }
    var saveBtn = document.getElementById('mapSavePinBtn');
    if (saveBtn) saveBtn.classList.add('hidden');
  }

  function startDraw(layerType, defaultColor) {
    clearTempPin(); cancelDraw(); setStudioLocked(false);
    drawMode = { type: layerType, points: [] };
    document.getElementById('drawLayerColor').value = defaultColor;
    document.getElementById('drawLayerName').value = '';
    document.getElementById('drawControlsBox').classList.remove('hidden');
    document.getElementById('drawStatusHint').textContent = layerType === 'EXIT_POINT'
      ? 'Tap 1 point on the map for Exit / Assembly Point.'
      : 'Tap multiple points on the map to trace ' + layerType + '.';
  }

  function updateDrawPreview() {
    if (!studioMap || !studioMap.getSource('draw-preview')) return;
    var feats = [];
    if (drawMode && drawMode.points.length > 0) {
      drawMode.points.forEach(function (pt) {
        feats.push({ type: 'Feature', properties: {}, geometry: { type: 'Point', coordinates: pt } });
      });
      if (drawMode.points.length >= 2) {
        feats.push({ type: 'Feature', properties: {}, geometry: { type: 'LineString', coordinates: drawMode.points } });
      }
    }
    studioMap.getSource('draw-preview').setData({ type: 'FeatureCollection', features: feats });
  }

  function finishDraw() {
    if (!drawMode || drawMode.points.length === 0) { appCallbacks.toast('Tap points on the map first.', 'err'); return; }
    var name = document.getElementById('drawLayerName').value.trim();
    if (!name) { appCallbacks.toast('Enter a layer name before saving.', 'err'); return; }
    var color = document.getElementById('drawLayerColor').value || '#39ff14';
    var geoJson;

    if (drawMode.type === 'EXIT_POINT') {
      var pt = drawMode.points[drawMode.points.length - 1];
      geoJson = { type: 'Feature', properties: { name: name, layerType: drawMode.type }, geometry: { type: 'Point', coordinates: pt } };
    } else if (drawMode.type === 'BOUNDARY') {
      if (drawMode.points.length < 3) { appCallbacks.toast('Boundary requires at least 3 points.', 'err'); return; }
      var ring = drawMode.points.slice(); ring.push(ring[0]);
      geoJson = { type: 'Feature', properties: { name: name, layerType: drawMode.type }, geometry: { type: 'Polygon', coordinates: [ring] } };
    } else {
      if (drawMode.points.length < 2) { appCallbacks.toast('Evacuation route requires at least 2 points.', 'err'); return; }
      geoJson = { type: 'Feature', properties: { name: name, layerType: drawMode.type }, geometry: { type: 'LineString', coordinates: drawMode.points } };
    }

    if (appCallbacks.onSaveLayer) {
      appCallbacks.onSaveLayer({ layerType: drawMode.type, name: name, color: color, geoJson: geoJson }, function () { cancelDraw(); });
    }
  }

  function cancelDraw() {
    drawMode = null;
    if (studioMap && studioMap.getSource('draw-preview')) {
      studioMap.getSource('draw-preview').setData({ type: 'FeatureCollection', features: [] });
    }
    var box = document.getElementById('drawControlsBox');
    if (box) box.classList.add('hidden');
  }

  function handleGeoJsonImport(ev) {
    var file = ev.target.files && ev.target.files[0];
    if (!file) return;
    var reader = new FileReader();
    reader.onload = function () {
      try {
        var parsed = JSON.parse(reader.result);
        var layerName = file.name.replace(/\.(geo)?json$/i, '');
        if (appCallbacks.onSaveLayer) {
          appCallbacks.onSaveLayer({ layerType: 'BOUNDARY', name: layerName, color: '#00e5ff', geoJson: parsed }, function () { ev.target.value = ''; });
        }
      } catch (e) { appCallbacks.toast('Invalid GeoJSON file: ' + e.message, 'err'); }
    };
    reader.readAsText(file);
  }

  function refreshAll(state) {
    appStateRef = state;
    renderDashboardLegend(state);
    if (dashMap) renderDashboardMarkers(state);
    if (studioMap) refreshStudio(state);
  }

  /* ============================ GIS EXPORTERS ============================ */

  function exportGeoJSON(state) {
    var features = [];
    (state.assets || []).forEach(function (a) {
      if (a.activeStatus === 'ACTIVE' && a.latitude !== '' && a.longitude !== '') {
        features.push({
          type: 'Feature',
          properties: { assetTag: a.assetTag, category: a.category, subType: a.subType, location: a.location, floor: a.floor, status: a.lastStatus, lastInspection: a.lastInspectionDate, expiry: a.expirationDate },
          geometry: { type: 'Point', coordinates: [Number(a.longitude), Number(a.latitude)] }
        });
      }
    });
    (state.mapLayers || []).forEach(function (lyr) {
      if (!lyr.geoJson) return;
      if (lyr.geoJson.type === 'FeatureCollection' && Array.isArray(lyr.geoJson.features)) features = features.concat(lyr.geoJson.features);
      else if (lyr.geoJson.type === 'Feature') features.push(lyr.geoJson);
    });
    var fc = {
      type: 'FeatureCollection',
      metadata: { generator: 'A-Tracker v2.1.0', attribution: state.config.FOOTER_TEXT || 'Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026', exportedAt: new Date().toISOString() },
      features: features
    };
    downloadTextFile('SOS_GZ_A-Tracker_GIS.geojson', JSON.stringify(fc, null, 2), 'application/geo+json');
    appCallbacks.toast('Exported ' + features.length + ' GIS features to GeoJSON.', 'ok');
  }

  function exportKML(state) {
    var placemarks = [];
    (state.assets || []).forEach(function (a) {
      if (a.activeStatus === 'ACTIVE' && a.latitude !== '' && a.longitude !== '') {
        placemarks.push('    <Placemark><name>' + escXml(a.assetTag) + '</name><description>' + escXml(a.category + ' | ' + a.subType + ' | ' + a.location + ' (' + a.floor + ') | Status: ' + a.lastStatus) + '</description><Point><coordinates>' + a.longitude + ',' + a.latitude + ',0</coordinates></Point></Placemark>');
      }
    });
    (state.mapLayers || []).forEach(function (lyr) {
      if (!lyr.geoJson || !lyr.geoJson.geometry) return;
      var g = lyr.geoJson.geometry;
      if (g.type === 'LineString' && Array.isArray(g.coordinates)) {
        placemarks.push('    <Placemark><name>' + escXml(lyr.name) + '</name><LineString><coordinates>' + g.coordinates.map(function (c) { return c[0] + ',' + c[1] + ',0'; }).join(' ') + '</coordinates></LineString></Placemark>');
      } else if (g.type === 'Polygon' && Array.isArray(g.coordinates) && g.coordinates[0]) {
        placemarks.push('    <Placemark><name>' + escXml(lyr.name) + '</name><Polygon><outerBoundaryIs><LinearRing><coordinates>' + g.coordinates[0].map(function (c) { return c[0] + ',' + c[1] + ',0'; }).join(' ') + '</coordinates></LinearRing></outerBoundaryIs></Polygon></Placemark>');
      } else if (g.type === 'Point' && Array.isArray(g.coordinates)) {
        placemarks.push('    <Placemark><name>' + escXml(lyr.name) + '</name><Point><coordinates>' + g.coordinates[0] + ',' + g.coordinates[1] + ',0</coordinates></Point></Placemark>');
      }
    });
    var kml = '<?xml version="1.0" encoding="UTF-8"?>\n<kml xmlns="http://www.opengis.net/kml/2.2">\n  <Document>\n    <name>SOS Gaza A-Tracker 3D Security Assets &amp; Evacuation Map</name>\n    <description>' + escXml(state.config.FOOTER_TEXT || 'Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026') + '</description>\n' + placemarks.join('\n') + '\n  </Document>\n</kml>';
    downloadTextFile('SOS_GZ_A-Tracker_Village_Map.kml', kml, 'application/vnd.google-earth.kml+xml');
    appCallbacks.toast('Exported KML for Google Earth / My Maps / Locus Map.', 'ok');
  }

  function exportCSV(state) {
    var rows = [['Asset_Tag', 'Category', 'Sub_Type', 'Location', 'Floor', 'Status', 'Latitude', 'Longitude', 'GPS_Accuracy', 'Last_Inspection', 'Expiry']];
    (state.assets || []).forEach(function (a) {
      if (a.activeStatus === 'ACTIVE' && a.latitude !== '' && a.longitude !== '') {
        rows.push([a.assetTag, a.category, a.subType, a.location, a.floor, a.lastStatus, a.latitude, a.longitude, a.gpsAccuracy, a.lastInspectionDate, a.expirationDate].map(csvEscape));
      }
    });
    downloadTextFile('SOS_GZ_A-Tracker_Coordinates.csv', rows.map(function (r) { return r.join(','); }).join('\n'), 'text/csv;charset=utf-8');
    appCallbacks.toast('Exported ' + (rows.length - 1) + ' pinned coordinates to CSV.', 'ok');
  }

  function findAsset(tag) {
    if (!appStateRef || !appStateRef.assets) return null;
    for (var i = 0; i < appStateRef.assets.length; i++) if (appStateRef.assets[i].assetTag === tag) return appStateRef.assets[i];
    return null;
  }
  function setPinPreviewText(txt) { var el = document.getElementById('mapPinPreview'); if (el) el.textContent = txt; }
  function round6(n) { return Math.round(Number(n) * 1000000) / 1000000; }
  function esc(s) { return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function escXml(s) { return esc(s).replace(/'/g, '&apos;'); }
  function csvEscape(v) { var s = String(v === null || v === undefined ? '' : v); return (s.indexOf(',') !== -1 || s.indexOf('"') !== -1 || s.indexOf('\n') !== -1) ? ('"' + s.replace(/"/g, '""') + '"') : s; }
  function downloadTextFile(name, content, mime) {
    var blob = new Blob([content], { type: mime });
    var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }

  return {
    initDashboardMap: initDashboardMap,
    initStudioMap: initStudioMap,
    refreshAll: refreshAll,
    focusAndPinAsset: focusAndPinAsset,
    getCategoryIconSvg: getCategoryIconSvg,
    getCategoryColor: getCategoryColor
  };
})();
