/**
 * ============================================================================
 * A-TRACKER v1.1.0 — Interactive Village GIS & Evacuation Map Module (map.js)
 * Built on Leaflet 1.9.4 | Satellite + Light + Dark Layers + Mobile Scroll Guard
 * Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026
 * ============================================================================
 */
window.ATRMap = (function () {
  'use strict';

  var map = null;
  var baseLayers = {};
  var currentBase = 'satellite';
  var assetMarkersGroup = null;
  var customLayersGroup = null;
  var pinMarker = null;
  var drawPreviewLayer = null;

  var mapLocked = false;
  var pinModeActive = false;
  var pendingPin = null;
  var drawMode = null;
  var inspectionPickCallback = null;

  var appStateRef = null;
  var appCallbacks = {};

  function init(state, callbacks) {
    appStateRef = state;
    appCallbacks = callbacks || {};

    if (map) {
      refresh(state);
      setTimeout(function () { map.invalidateSize(); }, 200);
      return;
    }

    var lat = parseFloat(state.config.MAP_CENTER_LAT) || 31.375864;
    var lng = parseFloat(state.config.MAP_CENTER_LNG) || 34.29109;
    var zoom = parseInt(state.config.MAP_DEFAULT_ZOOM, 10) || 19;

    map = L.map('villageMapCanvas', {
      center: [lat, lng],
      zoom: zoom,
      maxZoom: 21
    });

    baseLayers.satellite = L.tileLayer(
      'https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}',
      { maxZoom: 21, maxNativeZoom: 19, attribution: 'Esri World Imagery' }
    );
    baseLayers.light = L.tileLayer(
      'https://{s}.basemaps.cartocdn.com/light_all/{z}/{x}/{y}{r}.png',
      { maxZoom: 21, maxNativeZoom: 20, attribution: 'CartoDB Positron' }
    );
    baseLayers.dark = L.tileLayer(
      'https://{s}.basemaps.cartocdn.com/dark_all/{z}/{x}/{y}{r}.png',
      { maxZoom: 21, maxNativeZoom: 20, attribution: 'CartoDB Dark' }
    );
    baseLayers.satellite.addTo(map);

    customLayersGroup = L.layerGroup().addTo(map);
    assetMarkersGroup = L.layerGroup().addTo(map);

    map.on('click', handleMapClick);
    bindControls();

    // Default to scroll-safe locked mode on small mobile screens so page scrolling is never trapped
    setMapLocked(window.innerWidth <= 768);

    refresh(state);
    setTimeout(function () { map.invalidateSize(); }, 260);
  }

  function setMapLocked(locked) {
    mapLocked = Boolean(locked);
    var guard = document.getElementById('mapScrollGuard');
    var btn = document.getElementById('mapLockToggleBtn');
    if (guard) guard.classList.toggle('hidden', !mapLocked);
    if (btn) {
      btn.textContent = mapLocked ? 'Unlock Map (Interact)' : 'Lock Map (Scroll Page)';
      btn.className = mapLocked ? 'btn btn-xs btn-cyan' : 'btn btn-xs btn-amber';
    }
    if (map) {
      if (mapLocked) {
        map.dragging.disable();
        map.scrollWheelZoom.disable();
        map.touchZoom.disable();
      } else {
        map.dragging.enable();
        map.scrollWheelZoom.enable();
        map.touchZoom.enable();
      }
    }
  }

  function bindControls() {
    var lockBtn = document.getElementById('mapLockToggleBtn');
    if (lockBtn) lockBtn.addEventListener('click', function () { setMapLocked(!mapLocked); });

    var unlockOverlayBtn = document.getElementById('mapUnlockOverlayBtn');
    if (unlockOverlayBtn) unlockOverlayBtn.addEventListener('click', function () { setMapLocked(false); });

    var baseSel = document.getElementById('mapBaseSelect');
    if (baseSel) {
      baseSel.addEventListener('change', function () {
        if (!map) return;
        if (baseLayers[currentBase]) map.removeLayer(baseLayers[currentBase]);
        currentBase = baseSel.value;
        baseLayers[currentBase].addTo(map);
      });
    }

    ['mapCatFilter', 'mapFloorFilter', 'mapStatusFilter', 'mapShowLayersChk'].forEach(function (id) {
      var el = document.getElementById(id);
      if (el) el.addEventListener('change', function () { refresh(appStateRef); });
    });

    var pinAssetSel = document.getElementById('mapPinAssetSelect');
    if (pinAssetSel) {
      pinAssetSel.addEventListener('change', function () {
        var asset = findAsset(pinAssetSel.value);
        if (asset) {
          var fl = document.getElementById('mapPinFloorSelect');
          if (fl && asset.floor) fl.value = asset.floor;
          if (asset.latitude !== '' && asset.longitude !== '') {
            map.setView([asset.latitude, asset.longitude], 20);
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
        setMapLocked(false);
        pinModeActive = true;
        setPinPreviewText('Click anywhere on the map to drop pin (draggable).');
        appCallbacks.toast('Pin mode active — tap on map to place marker.', 'ok');
      });
    }

    var savePinBtn = document.getElementById('mapSavePinBtn');
    if (savePinBtn) savePinBtn.addEventListener('click', saveActivePin);

    var evacBtn = document.getElementById('drawEvacRouteBtn');
    var bndBtn = document.getElementById('drawBoundaryBtn');
    var exitBtn = document.getElementById('drawExitPointBtn');
    if (evacBtn) evacBtn.addEventListener('click', function () { startDraw('EVAC_ROUTE', '#39ff14'); });
    if (bndBtn) bndBtn.addEventListener('click', function () { startDraw('BOUNDARY', '#00f0ff'); });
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

  function refresh(state) {
    appStateRef = state;
    if (!map || !state) return;

    populateSelectors(state);
    assetMarkersGroup.clearLayers();
    customLayersGroup.clearLayers();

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

        var color = a.lastStatus === 'PASS' ? '#39ff14' : (a.lastStatus === 'FAIL' ? '#ff3b5c' : '#94a3b8');
        var icon = L.divIcon({
          className: 'atr-map-pin',
          html: '<div style="background:#080b10;border:2px solid ' + color + ';color:' + color + ';font-family:monospace;font-size:10px;font-weight:800;padding:2px 5px;border-radius:6px;box-shadow:0 0 8px ' + color + ';white-space:nowrap;">' + esc(a.category) + '</div>',
          iconSize: [34, 22],
          iconAnchor: [17, 11]
        });

        var marker = L.marker([Number(a.latitude), Number(a.longitude)], { icon: icon });
        var popupHtml =
          '<div style="font-family:Segoe UI,Arial,sans-serif;min-width:200px;color:#0f172a;">' +
          '<div style="font-weight:800;font-size:13px;color:#005691;">' + esc(a.assetTag) + '</div>' +
          '<div style="font-size:11.5px;margin:2px 0;"><b>' + esc(a.category) + '</b> — ' + esc(a.subType) + '</div>' +
          '<div style="font-size:11px;color:#334155;">' + esc(a.location) + ' (' + esc(a.floor) + ')</div>' +
          '<div style="font-size:11px;margin:4px 0;">Status: <b style="color:' + (a.lastStatus === 'PASS' ? '#15803d' : (a.lastStatus === 'FAIL' ? '#b91c1c' : '#475569')) + ';">' + esc(a.lastStatus) + '</b> | Last: ' + esc(a.lastInspectionDate || 'Never') + '</div>' +
          '<div style="font-size:10px;font-family:monospace;color:#64748b;">' + a.latitude + ', ' + a.longitude + '</div>' +
          '<div style="display:flex;gap:6px;margin-top:8px;">' +
          '<button onclick="window.ATRApp.openPassport(\'' + esc(a.assetTag) + '\')" style="flex:1;padding:5px 6px;border:none;border-radius:4px;background:#0f172a;color:#00f0ff;font-size:11px;font-weight:700;cursor:pointer;">Passport</button>' +
          (state.user && state.user.role !== 'VIEWER'
            ? '<button onclick="window.ATRApp.startInspectionForTag(\'' + esc(a.assetTag) + '\')" style="flex:1;padding:5px 6px;border:none;border-radius:4px;background:#15803d;color:#fff;font-size:11px;font-weight:700;cursor:pointer;">+ Inspect</button>'
            : '') +
          '</div></div>';

        marker.bindPopup(popupHtml);
        marker.addTo(assetMarkersGroup);
      }
    });

    var statEl = document.getElementById('mapPinnedStat');
    if (statEl) statEl.textContent = 'Pinned: ' + pinnedTotal + ' / ' + activeAssets.length;

    renderSavedLayers(state, showLayers);
  }

  function populateSelectors(state) {
    var catSel = document.getElementById('mapCatFilter');
    if (catSel && catSel.options.length <= 1) {
      (state.categories || []).forEach(function (c) {
        var opt = document.createElement('option');
        opt.value = c.code;
        opt.textContent = c.code + ' — ' + c.name;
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

  function renderSavedLayers(state, showOnMap) {
    var listEl = document.getElementById('savedLayersList');
    if (listEl) listEl.innerHTML = '';

    (state.mapLayers || []).forEach(function (lyr) {
      if (showOnMap && lyr.geoJson) {
        try {
          var gLayer = L.geoJSON(lyr.geoJson, {
            style: function () {
              return {
                color: lyr.color || '#39ff14',
                weight: lyr.layerType === 'EVAC_ROUTE' ? 4 : 2.5,
                dashArray: lyr.layerType === 'EVAC_ROUTE' ? '8, 6' : null,
                fillOpacity: lyr.layerType === 'BOUNDARY' ? 0.12 : 0.2
              };
            },
            pointToLayer: function (feature, latlng) {
              return L.circleMarker(latlng, {
                radius: 8,
                color: lyr.color || '#ffb800',
                fillColor: lyr.color || '#ffb800',
                fillOpacity: 0.85
              });
            }
          });
          gLayer.bindPopup('<b>' + esc(lyr.name) + '</b><br><small>' + esc(lyr.layerType) + '</small>');
          gLayer.addTo(customLayersGroup);
        } catch (e) { /* skip invalid geometry */ }
      }

      if (listEl) {
        var item = document.createElement('div');
        item.className = 'layer-item';
        item.innerHTML =
          '<div><span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:' + esc(lyr.color) + ';margin-right:6px;"></span>' +
          '<b>' + esc(lyr.name) + '</b> <span class="muted">(' + esc(lyr.layerType) + ')</span></div>' +
          '<button class="btn btn-xs btn-danger-outline" data-del-layer="' + esc(lyr.id) + '">Del</button>';
        listEl.appendChild(item);
      }
    });

    if (listEl) {
      listEl.querySelectorAll('[data-del-layer]').forEach(function (btn) {
        btn.addEventListener('click', function () {
          var id = btn.getAttribute('data-del-layer');
          if (appCallbacks.onDeleteLayer) appCallbacks.onDeleteLayer(id);
        });
      });
    }
  }

  function focusAndPinAsset(assetTag, onPickedForInspection) {
    inspectionPickCallback = onPickedForInspection || null;
    var pinSel = document.getElementById('mapPinAssetSelect');
    if (pinSel && assetTag) {
      pinSel.value = assetTag;
      pinSel.dispatchEvent(new Event('change'));
    }
    setMapLocked(false);
    pinModeActive = true;
    setPinPreviewText('Tap map or press Capture GPS for ' + (assetTag || 'selected asset'));
    if (map) setTimeout(function () { map.invalidateSize(); }, 220);
  }

  function handleMapClick(e) {
    if (mapLocked) return;
    var lat = round6(e.latlng.lat);
    var lng = round6(e.latlng.lng);

    if (drawMode) {
      drawMode.points.push([lat, lng]);
      updateDrawPreview();
      document.getElementById('drawStatusHint').textContent = drawMode.type === 'EXIT_POINT'
        ? 'Point placed (' + lat + ', ' + lng + '). Enter name & click Save Layer.'
        : drawMode.points.length + ' points placed. Click more points or Save Layer.';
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

    if (pinMarker) map.removeLayer(pinMarker);
    pinMarker = L.marker([pendingPin.lat, pendingPin.lng], { draggable: true }).addTo(map);
    pinMarker.on('dragend', function (ev) {
      var pos = ev.target.getLatLng();
      pendingPin.lat = round6(pos.lat);
      pendingPin.lng = round6(pos.lng);
      pendingPin.accuracy = 'Manual Pin (Adjusted)';
      setPinPreviewText('Pinned: ' + pendingPin.lat + ', ' + pendingPin.lng + ' (drag to fine-tune)');
    });

    map.setView([pendingPin.lat, pendingPin.lng], Math.max(map.getZoom(), 20));
    setPinPreviewText('Pinned: ' + pendingPin.lat + ', ' + pendingPin.lng + ' (' + accuracy + ')');
    var saveBtn = document.getElementById('mapSavePinBtn');
    if (saveBtn) {
      saveBtn.classList.remove('hidden');
      saveBtn.textContent = inspectionPickCallback ? 'Use Coordinates in Inspection' : 'Save Coordinates to DB';
    }
  }

  function captureBrowserGpsForPin() {
    if (!navigator.geolocation) {
      appCallbacks.toast('Geolocation not supported by this browser.', 'err');
      return;
    }
    setMapLocked(false);
    setPinPreviewText('Acquiring high-accuracy GPS lock...');
    navigator.geolocation.getCurrentPosition(
      function (pos) {
        var acc = Math.round(pos.coords.accuracy) + 'm GPS';
        pinModeActive = true;
        placeDraggablePin(pos.coords.latitude, pos.coords.longitude, acc);
        appCallbacks.toast('GPS acquired (±' + Math.round(pos.coords.accuracy) + 'm). Drag pin if needed.', 'ok');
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

    if (!pendingPin.tag) {
      appCallbacks.toast('Please select an asset tag from the dropdown.', 'err');
      return;
    }
    if (appCallbacks.onSavePin) {
      appCallbacks.onSavePin(pendingPin, function () { clearTempPin(); });
    }
  }

  function clearTempPin() {
    pinModeActive = false;
    pendingPin = null;
    if (pinMarker && map) {
      map.removeLayer(pinMarker);
      pinMarker = null;
    }
    var saveBtn = document.getElementById('mapSavePinBtn');
    if (saveBtn) saveBtn.classList.add('hidden');
  }

  function startDraw(layerType, defaultColor) {
    clearTempPin();
    cancelDraw();
    setMapLocked(false);
    drawMode = { type: layerType, points: [] };
    document.getElementById('drawLayerColor').value = defaultColor;
    document.getElementById('drawLayerName').value = '';
    document.getElementById('drawControlsBox').classList.remove('hidden');
    document.getElementById('drawStatusHint').textContent =
      layerType === 'EXIT_POINT'
        ? 'Tap 1 point on the map for Exit / Assembly Point.'
        : 'Tap multiple points on the map to trace ' + layerType + '.';
  }

  function updateDrawPreview() {
    if (drawPreviewLayer && map) map.removeLayer(drawPreviewLayer);
    if (!drawMode || drawMode.points.length === 0) return;
    var color = document.getElementById('drawLayerColor').value || '#39ff14';

    if (drawMode.type === 'EXIT_POINT') {
      drawPreviewLayer = L.circleMarker(drawMode.points[drawMode.points.length - 1], { radius: 8, color: color, fillColor: color, fillOpacity: 0.85 }).addTo(map);
    } else if (drawMode.type === 'BOUNDARY' && drawMode.points.length >= 3) {
      drawPreviewLayer = L.polygon(drawMode.points, { color: color, weight: 2.5, fillOpacity: 0.15 }).addTo(map);
    } else {
      drawPreviewLayer = L.polyline(drawMode.points, { color: color, weight: 4, dashArray: '8, 6' }).addTo(map);
    }
  }

  function finishDraw() {
    if (!drawMode || drawMode.points.length === 0) { appCallbacks.toast('Click points on the map first.', 'err'); return; }
    var name = document.getElementById('drawLayerName').value.trim();
    if (!name) { appCallbacks.toast('Enter a layer name before saving.', 'err'); return; }
    var color = document.getElementById('drawLayerColor').value || '#39ff14';
    var geoJson;

    if (drawMode.type === 'EXIT_POINT') {
      var pt = drawMode.points[drawMode.points.length - 1];
      geoJson = { type: 'Feature', properties: { name: name, layerType: drawMode.type }, geometry: { type: 'Point', coordinates: [pt[1], pt[0]] } };
    } else if (drawMode.type === 'BOUNDARY') {
      if (drawMode.points.length < 3) { appCallbacks.toast('A boundary polygon requires at least 3 points.', 'err'); return; }
      var ring = drawMode.points.map(function (p) { return [p[1], p[0]]; });
      ring.push(ring[0]);
      geoJson = { type: 'Feature', properties: { name: name, layerType: drawMode.type }, geometry: { type: 'Polygon', coordinates: [ring] } };
    } else {
      if (drawMode.points.length < 2) { appCallbacks.toast('An evacuation route requires at least 2 points.', 'err'); return; }
      var coords = drawMode.points.map(function (p) { return [p[1], p[0]]; });
      geoJson = { type: 'Feature', properties: { name: name, layerType: drawMode.type }, geometry: { type: 'LineString', coordinates: coords } };
    }

    if (appCallbacks.onSaveLayer) {
      appCallbacks.onSaveLayer({ layerType: drawMode.type, name: name, color: color, geoJson: geoJson }, function () { cancelDraw(); });
    }
  }

  function cancelDraw() {
    drawMode = null;
    if (drawPreviewLayer && map) { map.removeLayer(drawPreviewLayer); drawPreviewLayer = null; }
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
          appCallbacks.onSaveLayer({ layerType: 'BOUNDARY', name: layerName, color: '#00f0ff', geoJson: parsed }, function () { ev.target.value = ''; });
        }
      } catch (e) {
        appCallbacks.toast('Invalid GeoJSON file: ' + e.message, 'err');
      }
    };
    reader.readAsText(file);
  }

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
      metadata: { generator: 'A-Tracker v1.1.0', attribution: state.config.FOOTER_TEXT || 'Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026', exportedAt: new Date().toISOString() },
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
    var kml = '<?xml version="1.0" encoding="UTF-8"?>\n<kml xmlns="http://www.opengis.net/kml/2.2">\n  <Document>\n    <name>SOS Gaza A-Tracker Security Assets &amp; Evacuation Map</name>\n    <description>' + escXml(state.config.FOOTER_TEXT || 'Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026') + '</description>\n' + placemarks.join('\n') + '\n  </Document>\n</kml>';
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

  return { init: init, refresh: refresh, focusAndPinAsset: focusAndPinAsset };
})();
