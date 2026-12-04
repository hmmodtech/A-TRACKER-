/**
 * ============================================================================
 * A-TRACKER — SOS Children's Villages Palestine (Gaza)
 * Security Fixed Assets Management, Monthly Inspection, 3D GIS & Audit Backend
 * ============================================================================
 * Version: 2.0.0 (Executive PDF + Native Word .docx + Full Criteria Audit + Monthly Defects)
 * Architecture: GitHub Pages PWA <-> Google Apps Script <-> Google Drive/Sheets/Docs
 * Attribution: Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026
 * ============================================================================
 * DEPLOYMENT / UPGRADE STEPS:
 * 1. Fresh install: Paste into Code.gs, Save, Run `initSystem`, then Deploy -> Web app.
 * 2. Upgrading from v1.x:
 *      a) Replace all code in Code.gs with this file and Save (Ctrl+S).
 *      b) Select `upgradeToV20` in the toolbar and click Run (grant Docs scope for Word .docx).
 *      c) Click Deploy -> Manage deployments -> Edit (pencil) -> Version: New version -> Deploy.
 *         (Your existing /exec Web App URL stays unchanged!)
 * ============================================================================
 */

var APP_VERSION = '2.0.0';
var ROOT_FOLDER_NAME = 'SOS_GZ_A-Tracker';
var MASTER_DB_NAME = 'SOS_GZ_A-Tracker_Master_DB';
var SHAREPOINT_FIXED_XLSX = 'SOS_GZ_A-Tracker_Master_Audit.xlsx';

var TOKEN_TTL_MS = 8 * 60 * 60 * 1000;
var MAX_LOGIN_ATTEMPTS = 5;
var LOCKOUT_MS = 15 * 60 * 1000;
var HASH_ITERATIONS = 300;

var PROP_KEYS = {
  ROOT_ID: 'ATR_ROOT_FOLDER_ID',
  DB_FOLDER_ID: 'ATR_DB_FOLDER_ID',
  EXCEL_FOLDER_ID: 'ATR_EXCEL_FOLDER_ID',
  PDF_FOLDER_ID: 'ATR_PDF_FOLDER_ID',
  DOCX_FOLDER_ID: 'ATR_DOCX_FOLDER_ID',
  QR_FOLDER_ID: 'ATR_QR_FOLDER_ID',
  BACKUP_FOLDER_ID: 'ATR_BACKUP_FOLDER_ID',
  PHOTOS_FOLDER_ID: 'ATR_PHOTOS_FOLDER_ID',
  DB_SHEET_ID: 'ATR_MASTER_SHEET_ID',
  HMAC_SECRET: 'ATR_HMAC_SECRET'
};

var SHEETS = {
  DASHBOARD: '01_Executive_Dashboard',
  ASSETS: '02_Master_Asset_Register',
  MATRIX: '03_Monthly_Matrix',
  SYS_USERS: 'SYS_Users',
  SYS_SEQ: 'SYS_Sequences',
  SYS_CONFIG: 'SYS_Config',
  SYS_LOCS: 'SYS_Locations',
  SYS_QUEST: 'SYS_Questions',
  SYS_MAP: 'SYS_Map_Layers',
  SYS_AUDIT: 'SYS_Audit_Log'
};

var INSP_CORE_HEADERS = [
  'Inspection_ID', 'Inspection_Date', 'Month_Key', 'Done_By', 'Asset_Tag',
  'Location', 'Sub_Type', 'Overall_Status', 'Critical_Failures', 'Photo_URL', 'General_Comments'
];

var ASSET_HEADERS = [
  'Asset_Tag', 'Category', 'Sub_Type', 'Location', 'Floor', 'Size_Specs',
  'Install_Date', 'Expiration_Date', 'Next_Maintenance', 'Days_To_Expiry',
  'Last_Inspection_Date', 'Last_Status', 'Total_Inspections', 'Passed_Inspections',
  'Compliance_Pct', 'Last_Photo_URL', 'Latitude', 'Longitude', 'GPS_Accuracy_m',
  'Map_Link', 'Active_Status', 'Notes'
];

var MONTH_LABELS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

var EXPORT_SHEET_NAMES = {
  FE: 'Fire_Extinguishers',
  AL: 'Alarms',
  SD: 'Smoke_Detectors',
  CC: 'CCTV'
};
var EXPORT_ORDER = ['FE', 'AL', 'SD', 'CC'];

/* ============================ INITIALIZER & MIGRATION ============================ */

function initSystem() {
  var props = PropertiesService.getScriptProperties();

  if (!props.getProperty(PROP_KEYS.HMAC_SECRET)) {
    var entropy = Utilities.getUuid() + '-' + Utilities.getUuid() + '-' + Date.now();
    props.setProperty(PROP_KEYS.HMAC_SECRET, sha256Hex_(entropy));
  }

  var rootFolder = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME, PROP_KEYS.ROOT_ID);
  var dbFolder = getOrCreateFolder_(rootFolder, '01_Database', PROP_KEYS.DB_FOLDER_ID);
  getOrCreateFolder_(rootFolder, '02_Excel_Snapshots', PROP_KEYS.EXCEL_FOLDER_ID);
  getOrCreateFolder_(rootFolder, '03_Asset_Reports_PDF', PROP_KEYS.PDF_FOLDER_ID);
  getOrCreateFolder_(rootFolder, '04_QR_Tag_Sheets', PROP_KEYS.QR_FOLDER_ID);
  getOrCreateFolder_(rootFolder, '05_Automated_Backups', PROP_KEYS.BACKUP_FOLDER_ID);
  getOrCreateFolder_(rootFolder, '06_Inspection_Photos', PROP_KEYS.PHOTOS_FOLDER_ID);
  getOrCreateFolder_(rootFolder, '07_Word_Reports_DOCX', PROP_KEYS.DOCX_FOLDER_ID);

  var ss = getOrCreateMasterSpreadsheet_(dbFolder);

  initConfigSheet_(ss);
  initUsersSheet_(ss);
  initSequencesSheet_(ss);
  initLocationsSheet_(ss);
  initQuestionsSheet_(ss);
  initMapLayersSheet_(ss);
  initAuditSheet_(ss);

  initAssetsSheet_(ss);
  initCategoryInspectionSheets_(ss);
  initMonthlyMatrix_(ss);
  rebuildExecutiveDashboard_(ss);

  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  var orderedVisible = [SHEETS.DASHBOARD, SHEETS.ASSETS, SHEETS.MATRIX];
  for (var i = 0; i < orderedVisible.length; i++) {
    var sh = ss.getSheetByName(orderedVisible[i]);
    if (sh) {
      ss.setActiveSheet(sh);
      ss.moveActiveSheet(i + 1);
    }
  }

  var sysNames = [
    SHEETS.SYS_USERS, SHEETS.SYS_SEQ, SHEETS.SYS_CONFIG,
    SHEETS.SYS_LOCS, SHEETS.SYS_QUEST, SHEETS.SYS_MAP, SHEETS.SYS_AUDIT
  ];
  for (var j = 0; j < sysNames.length; j++) {
    var sysSh = ss.getSheetByName(sysNames[j]);
    if (sysSh) sysSh.hideSheet();
  }

  SpreadsheetApp.flush();
  logAudit_(ss, 'SYSTEM', 'ADMIN', 'INIT_SYSTEM', MASTER_DB_NAME, 'Initialized v' + APP_VERSION);
  Logger.log('A-Tracker Initialization Complete (v' + APP_VERSION + ')');
  return { ok: true, dbUrl: ss.getUrl(), folderUrl: rootFolder.getUrl() };
}

/**
 * Safe non-destructive upgrade from v1.x to v2.0.0.
 * Creates 07_Word_Reports_DOCX folder, ensures SD label is standardized,
 * and triggers Google Docs OAuth scope authorization for Word (.docx) reports.
 */
function upgradeToV20() {
  var ss = getMasterSS_();
  var rootFolder = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME, PROP_KEYS.ROOT_ID);
  var docxFolder = getOrCreateFolder_(rootFolder, '07_Word_Reports_DOCX', PROP_KEYS.DOCX_FOLDER_ID);

  // Trigger DocumentApp authorization check gracefully
  var testDoc = DocumentApp.create('TEMP_SCOPE_CHECK_' + Date.now());
  DriveApp.getFileById(testDoc.getId()).setTrashed(true);

  var sh = ss.getSheetByName(SHEETS.ASSETS);
  var updated = 0;
  if (sh && sh.getLastRow() > 1) {
    var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][1]).trim() === 'SD' && String(vals[i][2]).trim() === 'Standalone Battery') {
        sh.getRange(i + 2, 3).setValue('Standalone Smoke Detector');
        updated++;
      }
    }
  }
  SpreadsheetApp.flush();
  logAudit_(ss, 'SYSTEM', 'ADMIN', 'UPGRADE_V20', MASTER_DB_NAME, 'Upgraded to v2.0.0 | DOCX folder ready | SD updated=' + updated);
  Logger.log('Upgrade to v2.0.0 complete! DOCX Folder: ' + docxFolder.getUrl());
  return { ok: true, updated: updated, docxFolderUrl: docxFolder.getUrl() };
}

function setupWeeklyBackupTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'scheduledBackup_') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('scheduledBackup_')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(2)
    .create();
  Logger.log('Weekly backup trigger installed.');
}

function scheduledBackup_() {
  var ss = getMasterSS_();
  createDatabaseBackup_(ss, 'SYSTEM_TRIGGER', 'ADMIN');
}

/* ============================ HTTP ENTRYPOINTS ============================ */

function doGet() {
  return jsonResponse_({
    ok: true,
    app: 'A-Tracker',
    version: APP_VERSION,
    attribution: 'Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026',
    timestamp: new Date().toISOString()
  });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ ok: false, error: 'Empty request body.' });
    }
    var req = JSON.parse(e.postData.contents);
    var action = String(req.action || '').trim();
    var payload = req.payload || {};
    var token = String(req.token || '').trim();

    if (!action) return jsonResponse_({ ok: false, error: 'Missing action parameter.' });

    var ss = getMasterSS_();
    if (action === 'login') return jsonResponse_(handleLogin_(ss, payload));

    var session = verifyToken_(token);
    if (!session) {
      return jsonResponse_({ ok: false, code: 'UNAUTHORIZED', error: 'Session expired or invalid. Please sign in again.' });
    }

    var userRec = findUserByUsername_(ss, session.u);
    if (!userRec || userRec.status !== 'ACTIVE') {
      return jsonResponse_({ ok: false, code: 'UNAUTHORIZED', error: 'Account is disabled or unavailable.' });
    }

    var role = userRec.role;
    var result;

    switch (action) {
      case 'getBootstrap': result = handleGetBootstrap_(ss, userRec); break;
      case 'getAssetHistory': result = handleGetAssetHistory_(ss, payload); break;
      case 'submitInspection':
        requireRole_(role, ['ADMIN', 'INSPECTOR']);
        result = handleSubmitInspection_(ss, userRec, payload);
        break;
      case 'syncOfflineQueue':
        requireRole_(role, ['ADMIN', 'INSPECTOR']);
        result = handleSyncOfflineQueue_(ss, userRec, payload);
        break;
      case 'createAsset':
        requireRole_(role, ['ADMIN']);
        result = handleCreateAsset_(ss, userRec, payload);
        break;
      case 'updateAsset':
        requireRole_(role, ['ADMIN']);
        result = handleUpdateAsset_(ss, userRec, payload);
        break;
      case 'updateAssetGPS':
        requireRole_(role, ['ADMIN', 'INSPECTOR']);
        result = handleUpdateAssetGPS_(ss, userRec, payload);
        break;
      case 'saveCategory':
        requireRole_(role, ['ADMIN']);
        result = handleSaveCategory_(ss, userRec, payload);
        break;
      case 'saveQuestion':
        requireRole_(role, ['ADMIN']);
        result = handleSaveQuestion_(ss, userRec, payload);
        break;
      case 'saveLocation':
        requireRole_(role, ['ADMIN']);
        result = handleSaveLocation_(ss, userRec, payload);
        break;
      case 'saveSettings':
        requireRole_(role, ['ADMIN']);
        result = handleSaveSettings_(ss, userRec, payload);
        break;
      case 'saveMapLayer':
        requireRole_(role, ['ADMIN']);
        result = handleSaveMapLayer_(ss, userRec, payload);
        break;
      case 'deleteMapLayer':
        requireRole_(role, ['ADMIN']);
        result = handleDeleteMapLayer_(ss, userRec, payload);
        break;
      case 'listUsers':
        requireRole_(role, ['ADMIN']);
        result = handleListUsers_(ss);
        break;
      case 'saveUser':
        requireRole_(role, ['ADMIN']);
        result = handleSaveUser_(ss, userRec, payload);
        break;
      case 'changeOwnPassword':
        result = handleChangeOwnPassword_(ss, userRec, payload);
        break;
      case 'exportAuditExcel':
        result = handleExportAuditExcel_(ss, userRec, payload);
        break;
      case 'exportMonthlyPdf':
        result = handleExportMonthlyPdf_(ss, userRec, payload);
        break;
      case 'exportWordReport':
        result = handleExportWordReport_(ss, userRec, payload);
        break;
      case 'runBackup':
        requireRole_(role, ['ADMIN']);
        result = createDatabaseBackup_(ss, userRec.username, role);
        break;
      case 'getAuditLogs':
        requireRole_(role, ['ADMIN']);
        result = handleGetAuditLogs_(ss, payload);
        break;
      default:
        result = { ok: false, error: 'Unknown action: ' + action };
    }

    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

/* ============================ AUTH & CRYPTO ============================ */

function handleLogin_(ss, payload) {
  var username = String(payload.username || '').trim().toLowerCase();
  var password = String(payload.password || '');
  if (!username || !password) return { ok: false, error: 'Username and password are required.' };

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(SHEETS.SYS_USERS);
    var data = sh.getDataRange().getValues();
    for (var r = 1; r < data.length; r++) {
      if (String(data[r][1]).trim().toLowerCase() === username) {
        var status = String(data[r][7]).trim();
        var failed = Number(data[r][8]) || 0;
        var lockedUntil = Number(data[r][9]) || 0;

        if (status !== 'ACTIVE') {
          logAudit_(ss, username, String(data[r][4]), 'LOGIN_BLOCKED', 'AUTH', 'Disabled account');
          return { ok: false, error: 'Account is disabled. Contact Administrator.' };
        }
        if (lockedUntil > Date.now()) {
          var minsLeft = Math.ceil((lockedUntil - Date.now()) / 60000);
          return { ok: false, error: 'Account temporarily locked. Retry in ' + minsLeft + ' min(s).' };
        }

        var computedHash = hashPassword_(password, String(data[r][5]));
        if (!constantTimeEqual_(computedHash, String(data[r][6]))) {
          failed += 1;
          sh.getRange(r + 1, 9).setValue(failed);
          if (failed >= MAX_LOGIN_ATTEMPTS) {
            sh.getRange(r + 1, 10).setValue(Date.now() + LOCKOUT_MS);
            logAudit_(ss, username, String(data[r][4]), 'LOGIN_LOCKED', 'AUTH', 'Locked after ' + failed + ' attempts');
            return { ok: false, error: 'Too many failed attempts. Account locked for 15 minutes.' };
          }
          logAudit_(ss, username, String(data[r][4]), 'LOGIN_FAILED', 'AUTH', 'Attempt ' + failed + '/' + MAX_LOGIN_ATTEMPTS);
          return { ok: false, error: 'Invalid username or password.' };
        }

        sh.getRange(r + 1, 9, 1, 3).setValues([[0, 0, new Date()]]);
        sh.getRange(r + 1, 11).setNumberFormat('yyyy-mm-dd hh:mm:ss');

        var userObj = {
          id: String(data[r][0]), username: String(data[r][1]),
          fullName: String(data[r][2]), jobTitle: String(data[r][3]), role: String(data[r][4])
        };

        var token = signToken_(userObj);
        logAudit_(ss, userObj.username, userObj.role, 'LOGIN_SUCCESS', 'AUTH', 'Session issued');
        return { ok: true, token: token, expiresInMs: TOKEN_TTL_MS, user: userObj };
      }
    }
    return { ok: false, error: 'Invalid username or password.' };
  } finally {
    lock.releaseLock();
  }
}

function hashPassword_(password, salt) {
  var acc = salt + ':' + password + ':A-TRACKER';
  for (var i = 0; i < HASH_ITERATIONS; i++) acc = sha256Hex_(acc + ':' + salt);
  return acc;
}

function sha256Hex_(input) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(input), Utilities.Charset.UTF_8);
  var out = [];
  for (var i = 0; i < bytes.length; i++) {
    var b = (bytes[i] + 256) % 256;
    out.push((b < 16 ? '0' : '') + b.toString(16));
  }
  return out.join('');
}

function signToken_(userObj) {
  var secret = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.HMAC_SECRET);
  var payload = { u: userObj.username, r: userObj.role, n: userObj.fullName, iat: Date.now(), exp: Date.now() + TOKEN_TTL_MS };
  var encoded = Utilities.base64EncodeWebSafe(JSON.stringify(payload));
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(encoded, secret));
  return encoded + '.' + sig;
}

function verifyToken_(token) {
  if (!token || token.indexOf('.') === -1) return null;
  var parts = token.split('.');
  if (parts.length !== 2) return null;
  var secret = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.HMAC_SECRET);
  if (!secret) return null;
  var expectedSig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], secret));
  if (!constantTimeEqual_(parts[1], expectedSig)) return null;
  try {
    var payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
    if (!payload || !payload.exp || Date.now() > payload.exp) return null;
    return payload;
  } catch (e) {
    return null;
  }
}

function constantTimeEqual_(a, b) {
  a = String(a || ''); b = String(b || '');
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function requireRole_(actualRole, allowedRoles) {
  if (allowedRoles.indexOf(actualRole) === -1) throw new Error('Access denied: insufficient privileges.');
}

function findUserByUsername_(ss, username) {
  var data = ss.getSheetByName(SHEETS.SYS_USERS).getDataRange().getValues();
  var target = String(username || '').trim().toLowerCase();
  for (var r = 1; r < data.length; r++) {
    if (String(data[r][1]).trim().toLowerCase() === target) {
      return {
        row: r + 1, id: String(data[r][0]), username: String(data[r][1]),
        fullName: String(data[r][2]), jobTitle: String(data[r][3]),
        role: String(data[r][4]), status: String(data[r][7])
      };
    }
  }
  return null;
}

/* ============================ BOOTSTRAP & DEFECTS AGGREGATOR ============================ */

function handleGetBootstrap_(ss, userRec) {
  var config = readConfigMap_(ss);
  var categories = readCategories_(ss);
  var locations = readLocations_(ss);
  var questions = readQuestions_(ss);
  var assets = readAssets_(ss);
  var mapLayers = readMapLayers_(ss);
  var currentMonthKey = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
  var matrix = readMonthlyMatrixSummary_(ss);
  var inspSummaries = readLatestInspectionSummaries_(ss, categories);

  var activeAssets = assets.filter(function (a) { return a.activeStatus === 'ACTIVE'; });
  var totalActive = activeAssets.length;
  var inspectedThisMonth = 0, passedLatest = 0, failedLatest = 0, expiringSoon = 0, pinnedGPS = 0;

  for (var i = 0; i < activeAssets.length; i++) {
    var a = activeAssets[i];
    if (a.lastInspectionDate && a.lastInspectionDate.indexOf(currentMonthKey) === 0) inspectedThisMonth++;
    if (a.lastStatus === 'PASS') passedLatest++;
    if (a.lastStatus === 'FAIL') failedLatest++;
    if (a.daysToExpiry !== '' && a.daysToExpiry !== null && Number(a.daysToExpiry) <= 30) expiringSoon++;
    if (a.latitude !== '' && a.longitude !== '') pinnedGPS++;
  }

  var evaluated = passedLatest + failedLatest;
  return {
    ok: true, version: APP_VERSION,
    user: { id: userRec.id, username: userRec.username, fullName: userRec.fullName, jobTitle: userRec.jobTitle, role: userRec.role },
    config: config, categories: categories, locations: locations, questions: questions,
    assets: assets, mapLayers: mapLayers, matrix: matrix,
    latestByTag: inspSummaries.latestByTag,
    monthlyByTag: inspSummaries.monthlyByTag,
    kpis: {
      currentMonthKey: currentMonthKey, totalAssets: totalActive, inspectedThisMonth: inspectedThisMonth,
      monthlyCoveragePct: totalActive > 0 ? Math.round((inspectedThisMonth / totalActive) * 1000) / 10 : 0,
      passedLatest: passedLatest, failedLatest: failedLatest, pendingLatest: totalActive - evaluated,
      pureCompliancePct: evaluated > 0 ? Math.round((passedLatest / evaluated) * 1000) / 10 : 0,
      expiringSoon: expiringSoon, pinnedGPS: pinnedGPS
    }
  };
}

/**
 * Reads latest inspection defects, comments, and per-month results across all category sheets.
 * Enables instant monthly compliance switching and full defect visibility on Dashboard & Reports.
 */
function readLatestInspectionSummaries_(ss, categories) {
  var latestByTag = {};
  var monthlyByTag = {};
  var tz = Session.getScriptTimeZone();

  for (var c = 0; c < categories.length; c++) {
    var sh = ss.getSheetByName(categories[c].sheetName);
    if (!sh || sh.getLastRow() <= 1) continue;
    var data = sh.getDataRange().getValues();
    var headers = data[0];

    for (var r = 1; r < data.length; r++) {
      var tag = String(data[r][4] || '').trim().toUpperCase();
      if (!tag) continue;
      var dateStr = formatCellValue_(data[r][1], tz);
      var mKey = String(data[r][2] || '').trim() || (dateStr ? dateStr.substring(0, 7) : '');
      var status = String(data[r][7] || '').trim();
      var crit = String(data[r][8] || '').trim();
      var comm = String(data[r][10] || '').trim();

      // Collect any conditional [Note: ...] remarks from dynamic columns
      var notesList = [];
      if (comm) notesList.push(comm);
      for (var col = INSP_CORE_HEADERS.length; col < headers.length; col++) {
        var cellTxt = String(data[r][col] || '');
        if (cellTxt.indexOf('[Note:') !== -1) {
          var qClean = String(headers[col] || '').replace(/^\[[^\]]+\]\s*/, '');
          notesList.push(qClean + ': ' + cellTxt);
        }
      }

      var rec = {
        inspectionId: String(data[r][0]),
        date: dateStr,
        monthKey: mKey,
        doneBy: String(data[r][3] || ''),
        status: status,
        criticalFailures: crit,
        remarks: notesList.join(' | ')
      };

      if (!latestByTag[tag] || dateStr >= latestByTag[tag].date) {
        latestByTag[tag] = rec;
      }
      if (mKey) {
        if (!monthlyByTag[tag]) monthlyByTag[tag] = {};
        if (!monthlyByTag[tag][mKey] || dateStr >= monthlyByTag[tag][mKey].date) {
          monthlyByTag[tag][mKey] = rec;
        }
      }
    }
  }
  return { latestByTag: latestByTag, monthlyByTag: monthlyByTag };
}

function handleGetAssetHistory_(ss, payload) {
  var tag = String(payload.assetTag || '').trim().toUpperCase();
  if (!tag) throw new Error('Asset Tag is required.');
  var assets = readAssets_(ss);
  var asset = null;
  for (var i = 0; i < assets.length; i++) if (assets[i].assetTag === tag) { asset = assets[i]; break; }
  if (!asset) throw new Error('Asset not found: ' + tag);

  var catObj = findCategory_(ss, asset.category);
  var history = [];
  if (catObj) {
    var inspSh = ss.getSheetByName(catObj.sheetName);
    if (inspSh && inspSh.getLastRow() > 1) {
      var lastRow = inspSh.getLastRow();
      var data = inspSh.getDataRange().getValues();
      var photoFormulas = inspSh.getRange(1, 10, lastRow, 1).getFormulas();
      var headers = data[0];
      var tz = Session.getScriptTimeZone();
      for (var r = 1; r < data.length; r++) {
        if (String(data[r][4]).trim().toUpperCase() === tag) {
          var answers = {};
          for (var col = INSP_CORE_HEADERS.length; col < headers.length; col++) {
            var hName = String(headers[col] || '').trim();
            if (hName) answers[hName] = formatCellValue_(data[r][col], tz);
          }
          history.push({
            inspectionId: String(data[r][0]), inspectionDate: formatCellValue_(data[r][1], tz),
            monthKey: String(data[r][2]), doneBy: String(data[r][3]), assetTag: String(data[r][4]),
            location: String(data[r][5]), subType: String(data[r][6]), overallStatus: String(data[r][7]),
            criticalFailures: String(data[r][8]), photoUrl: extractHyperlinkUrl_(photoFormulas[r][0], data[r][9]),
            generalComments: String(data[r][10]), answers: answers
          });
        }
      }
    }
  }
  history.sort(function (a, b) { return a.inspectionDate < b.inspectionDate ? 1 : (a.inspectionDate > b.inspectionDate ? -1 : 0); });
  return { ok: true, asset: asset, history: history };
}

/* ============================ ASSET MANAGEMENT ============================ */

function handleCreateAsset_(ss, userRec, payload) {
  var category = String(payload.category || '').trim().toUpperCase();
  var subType = String(payload.subType || '').trim();
  var location = String(payload.location || '').trim();
  if (!category || !location) throw new Error('Category and Location are required.');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var seqSh = ss.getSheetByName(SHEETS.SYS_SEQ);
    var seqData = seqSh.getDataRange().getValues();
    var seqRow = -1, nextNum = 1;
    for (var r = 1; r < seqData.length; r++) {
      if (String(seqData[r][0]).trim().toUpperCase() === category) { seqRow = r + 1; nextNum = Number(seqData[r][4]) || 1; break; }
    }
    if (seqRow === -1) throw new Error('Category not registered: ' + category);

    var config = readConfigMap_(ss);
    var prefix = (config.TAG_PREFIX || 'SOS-GZ') + '-' + category + '-';
    var assetSh = ss.getSheetByName(SHEETS.ASSETS);
    var existingTags = {};
    if (assetSh.getLastRow() > 1) {
      var tagVals = assetSh.getRange(2, 1, assetSh.getLastRow() - 1, 1).getValues();
      for (var t = 0; t < tagVals.length; t++) existingTags[String(tagVals[t][0]).trim().toUpperCase()] = true;
    }

    var tag = '';
    do { tag = prefix + padNumber_(nextNum, 3); nextNum++; } while (existingTags[tag]);
    seqSh.getRange(seqRow, 5).setValue(nextNum);

    var newRow = assetSh.getLastRow() + 1;
    var rowVals = [
      tag, category, subType || 'Standard', location,
      String(payload.floor || 'Outdoor').trim(), String(payload.sizeSpecs || 'TBD').trim(),
      parseIsoDate_(payload.installDate), parseIsoDate_(payload.expirationDate), parseIsoDate_(payload.nextMaintenance),
      '=IF(ISNUMBER(H' + newRow + '),H' + newRow + '-TODAY(),"")', '', 'PENDING', 0, 0,
      '=IF(M' + newRow + '=0,"N/A",ROUND(N' + newRow + '/M' + newRow + '*100,1))', '',
      parseCoord_(payload.latitude), parseCoord_(payload.longitude),
      payload.gpsAccuracy !== undefined && payload.gpsAccuracy !== '' ? String(payload.gpsAccuracy) : '',
      '=IF(AND(ISNUMBER(Q' + newRow + '),ISNUMBER(R' + newRow + ')),HYPERLINK("https://www.google.com/maps?q="&Q' + newRow + '&","&R' + newRow + ',"Open Map"),"")',
      'ACTIVE', String(payload.notes || '').trim()
    ];

    assetSh.getRange(newRow, 1, 1, ASSET_HEADERS.length).setValues([rowVals]);
    formatAssetRow_(assetSh, newRow);
    appendAssetToMatrix_(ss, tag, category, location);
    SpreadsheetApp.flush();

    logAudit_(ss, userRec.username, userRec.role, 'CREATE_ASSET', tag, category + ' | ' + subType + ' | ' + location);
    return { ok: true, assetTag: tag, row: newRow };
  } finally {
    lock.releaseLock();
  }
}

function handleUpdateAsset_(ss, userRec, payload) {
  var tag = String(payload.assetTag || '').trim().toUpperCase();
  if (!tag) throw new Error('Asset Tag is required.');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(SHEETS.ASSETS);
    var row = findAssetRow_(sh, tag);
    if (row === -1) throw new Error('Asset not found: ' + tag);

    if (payload.subType !== undefined) sh.getRange(row, 3).setValue(String(payload.subType).trim());
    if (payload.location !== undefined) sh.getRange(row, 4).setValue(String(payload.location).trim());
    if (payload.floor !== undefined) sh.getRange(row, 5).setValue(String(payload.floor).trim());
    if (payload.sizeSpecs !== undefined) sh.getRange(row, 6).setValue(String(payload.sizeSpecs).trim());
    if (payload.installDate !== undefined) sh.getRange(row, 7).setValue(parseIsoDate_(payload.installDate));
    if (payload.expirationDate !== undefined) sh.getRange(row, 8).setValue(parseIsoDate_(payload.expirationDate));
    if (payload.nextMaintenance !== undefined) sh.getRange(row, 9).setValue(parseIsoDate_(payload.nextMaintenance));
    if (payload.latitude !== undefined) sh.getRange(row, 17).setValue(parseCoord_(payload.latitude));
    if (payload.longitude !== undefined) sh.getRange(row, 18).setValue(parseCoord_(payload.longitude));
    if (payload.gpsAccuracy !== undefined) sh.getRange(row, 19).setValue(String(payload.gpsAccuracy));
    if (payload.activeStatus !== undefined) sh.getRange(row, 21).setValue(String(payload.activeStatus).trim().toUpperCase());
    if (payload.notes !== undefined) sh.getRange(row, 22).setValue(String(payload.notes).trim());
    formatAssetRow_(sh, row);

    if (payload.location !== undefined) updateMatrixAssetLocation_(ss, tag, String(payload.location).trim());
    SpreadsheetApp.flush();
    logAudit_(ss, userRec.username, userRec.role, 'UPDATE_ASSET', tag, 'Updated asset metadata');
    return { ok: true, assetTag: tag };
  } finally {
    lock.releaseLock();
  }
}

function handleUpdateAssetGPS_(ss, userRec, payload) {
  var tag = String(payload.assetTag || '').trim().toUpperCase();
  var lat = parseCoord_(payload.latitude);
  var lng = parseCoord_(payload.longitude);
  if (!tag || lat === '' || lng === '') throw new Error('Asset Tag, Latitude, and Longitude are required.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(SHEETS.ASSETS);
    var row = findAssetRow_(sh, tag);
    if (row === -1) throw new Error('Asset not found: ' + tag);
    sh.getRange(row, 17, 1, 3).setValues([[lat, lng, String(payload.gpsAccuracy || 'Manual Pin')]]);
    if (payload.floor) sh.getRange(row, 5).setValue(String(payload.floor).trim());
    sh.getRange(row, 17, 1, 2).setNumberFormat('0.000000');
    SpreadsheetApp.flush();
    logAudit_(ss, userRec.username, userRec.role, 'UPDATE_GPS', tag, lat + ', ' + lng);
    return { ok: true, assetTag: tag, latitude: lat, longitude: lng };
  } finally {
    lock.releaseLock();
  }
}

/* ============================ INSPECTIONS ENGINE ============================ */

function handleSubmitInspection_(ss, userRec, payload) {
  var tag = String(payload.assetTag || '').trim().toUpperCase();
  var inspDateStr = String(payload.inspectionDate || '').trim();
  if (!tag || !inspDateStr) throw new Error('Asset Tag and Inspection Date are required.');

  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var assetSh = ss.getSheetByName(SHEETS.ASSETS);
    var assetRow = findAssetRow_(assetSh, tag);
    if (assetRow === -1) throw new Error('Asset not found: ' + tag);

    var assetValues = assetSh.getRange(assetRow, 1, 1, ASSET_HEADERS.length).getValues()[0];
    var category = String(assetValues[1]).trim().toUpperCase();
    var answers = payload.answers || {};

    var currentSubType = String(payload.subType || answers.Q_FE_004 || answers.Q_AL_001 || answers.Q_CC_001 || assetValues[2]).trim();
    var currentLocation = String(payload.location || assetValues[3]).trim();
    var sizeSpecsVal = String(payload.sizeSpecs || answers.Q_FE_003 || '').trim();
    var expDateVal = String(payload.expirationDate || answers.Q_FE_002 || '').trim();
    var nextMaintVal = String(payload.nextMaintenance || answers.Q_FE_009 || answers.Q_AL_007 || '').trim();

    var catObj = findCategory_(ss, category);
    if (!catObj) throw new Error('Category sheet configuration missing for: ' + category);
    var inspSh = ss.getSheetByName(catObj.sheetName) || createInspectionSheet_(ss, catObj.sheetName);

    var catQuestions = readQuestions_(ss).filter(function (q) { return q.category === category; });
    var colMap = ensureInspectionColumns_(inspSh, catQuestions);

    var monthKey = inspDateStr.substring(0, 7);
    var photoUrl = payload.photoBase64 ? saveInspectionPhoto_(tag, inspDateStr, monthKey, payload.photoBase64) : '';

    var criticalFailures = [];
    for (var qIdx = 0; qIdx < catQuestions.length; qIdx++) {
      var q = catQuestions[qIdx];
      if (!q.active) continue;
      var ansVal = answers[q.id];
      if (q.isCritical && q.failValues && q.failValues.length > 0 && ansVal !== undefined && ansVal !== null && ansVal !== '') {
        var valStr = Array.isArray(ansVal) ? ansVal.join(', ') : String(ansVal).trim();
        for (var fv = 0; fv < q.failValues.length; fv++) {
          if (valStr.toLowerCase() === String(q.failValues[fv]).toLowerCase()) {
            criticalFailures.push(q.label + ': ' + valStr);
            break;
          }
        }
      }
    }

    var overallStatus = criticalFailures.length > 0 ? 'FAIL' : 'PASS';
    var inspId = 'INSP-' + tag + '-' + inspDateStr.replace(/-/g, '') + '-' + Math.floor(100 + Math.random() * 900);
    var doneBy = String(payload.doneBy || (userRec.fullName + ' — ' + userRec.jobTitle)).trim();

    var totalCols = Math.max(inspSh.getLastColumn(), INSP_CORE_HEADERS.length);
    var rowArr = new Array(totalCols);
    for (var z = 0; z < totalCols; z++) rowArr[z] = '';

    rowArr[0] = inspId;
    rowArr[1] = parseIsoDate_(inspDateStr);
    rowArr[2] = monthKey;
    rowArr[3] = doneBy;
    rowArr[4] = tag;
    rowArr[5] = currentLocation;
    rowArr[6] = currentSubType;
    rowArr[7] = overallStatus;
    rowArr[8] = criticalFailures.join(' | ');
    rowArr[9] = photoUrl ? '=HYPERLINK("' + photoUrl + '","View Photo")' : '';
    rowArr[10] = String(payload.generalComments || '').trim();

    for (var i = 0; i < catQuestions.length; i++) {
      var qItem = catQuestions[i];
      var colIdx = colMap[qItem.id];
      if (!colIdx) continue;
      var rawVal = answers[qItem.id];
      var condVal = answers[qItem.id + '__comment'];
      var cellText = Array.isArray(rawVal) ? rawVal.join(', ') : (rawVal !== undefined && rawVal !== null ? String(rawVal).trim() : '');
      if (condVal && String(condVal).trim() !== '') {
        cellText = cellText ? (cellText + ' [Note: ' + String(condVal).trim() + ']') : String(condVal).trim();
      }
      rowArr[colIdx - 1] = cellText;
    }

    var newInspRow = inspSh.getLastRow() + 1;
    inspSh.getRange(newInspRow, 1, 1, rowArr.length).setValues([rowArr]);
    inspSh.getRange(newInspRow, 2).setNumberFormat('yyyy-mm-dd');
    inspSh.getRange(newInspRow, 8)
      .setBackground(overallStatus === 'PASS' ? '#d4edda' : '#f8d7da')
      .setFontColor(overallStatus === 'PASS' ? '#155724' : '#721c24')
      .setFontWeight('bold');

    var totalInsp = (Number(assetValues[12]) || 0) + 1;
    var passedInsp = (Number(assetValues[13]) || 0) + (overallStatus === 'PASS' ? 1 : 0);

    assetSh.getRange(assetRow, 3).setValue(currentSubType);
    assetSh.getRange(assetRow, 4).setValue(currentLocation);
    if (sizeSpecsVal) assetSh.getRange(assetRow, 6).setValue(sizeSpecsVal);
    if (expDateVal) assetSh.getRange(assetRow, 8).setValue(parseIsoDate_(expDateVal));
    if (nextMaintVal) assetSh.getRange(assetRow, 9).setValue(parseIsoDate_(nextMaintVal));

    assetSh.getRange(assetRow, 11).setValue(parseIsoDate_(inspDateStr)).setNumberFormat('yyyy-mm-dd');
    assetSh.getRange(assetRow, 12).setValue(overallStatus);
    assetSh.getRange(assetRow, 13).setValue(totalInsp);
    assetSh.getRange(assetRow, 14).setValue(passedInsp);
    if (photoUrl) assetSh.getRange(assetRow, 16).setFormula('=HYPERLINK("' + photoUrl + '","Latest Photo")');
    if (payload.latitude !== undefined && payload.longitude !== undefined && payload.latitude !== '' && payload.longitude !== '') {
      assetSh.getRange(assetRow, 17, 1, 3).setValues([[parseCoord_(payload.latitude), parseCoord_(payload.longitude), String(payload.gpsAccuracy || 'Inspection GPS')]]);
    }
    formatAssetRow_(assetSh, assetRow);
    updateMonthlyMatrixCell_(ss, tag, monthKey, overallStatus);

    SpreadsheetApp.flush();
    logAudit_(ss, userRec.username, userRec.role, 'SUBMIT_INSPECTION', tag, overallStatus + ' | ' + inspId);
    return { ok: true, inspectionId: inspId, assetTag: tag, overallStatus: overallStatus, criticalFailures: criticalFailures, photoUrl: photoUrl };
  } finally {
    lock.releaseLock();
  }
}

function handleSyncOfflineQueue_(ss, userRec, payload) {
  var items = payload.items || [];
  if (!Array.isArray(items) || items.length === 0) return { ok: true, synced: 0, total: 0, results: [] };
  var results = [], syncedCount = 0;
  for (var i = 0; i < items.length; i++) {
    try {
      var res = handleSubmitInspection_(ss, userRec, items[i]);
      results.push({ clientId: items[i].clientId || i, ok: true, inspectionId: res.inspectionId, status: res.overallStatus });
      syncedCount++;
    } catch (err) {
      results.push({ clientId: items[i].clientId || i, ok: false, error: err.message });
    }
  }
  return { ok: true, synced: syncedCount, total: items.length, results: results };
}

function saveInspectionPhoto_(tag, dateStr, monthKey, base64Data) {
  var props = PropertiesService.getScriptProperties();
  var photosRoot = DriveApp.getFolderById(props.getProperty(PROP_KEYS.PHOTOS_FOLDER_ID));
  var monthFolder = getOrCreateChildFolder_(photosRoot, monthKey);
  var cleanB64 = String(base64Data), mime = 'image/jpeg';
  var match = cleanB64.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
  if (match) { mime = match[1]; cleanB64 = match[2]; }
  var ext = mime === 'image/png' ? 'png' : 'jpg';
  var fileName = tag + '_' + dateStr + '_' + Date.now() + '.' + ext;
  var file = monthFolder.createFile(Utilities.newBlob(Utilities.base64Decode(cleanB64), mime, fileName));
  return file.getUrl();
}

/* ============================ NO-CODE BUILDER & ADMIN STUDIO ============================ */

function handleSaveCategory_(ss, userRec, payload) {
  var code = String(payload.code || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  var name = String(payload.name || '').trim();
  if (!code || code.length < 2 || code.length > 4 || !name) throw new Error('Category code (2-4 letters) and Name are required.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(SHEETS.SYS_SEQ);
    var data = sh.getDataRange().getValues();
    var existingRow = -1;
    for (var r = 1; r < data.length; r++) if (String(data[r][0]).trim().toUpperCase() === code) { existingRow = r + 1; break; }
    var icon = String(payload.icon || 'shield').trim();
    var color = String(payload.color || '#00f0ff').trim();
    var active = payload.active === false ? 'FALSE' : 'TRUE';

    if (existingRow > -1) {
      sh.getRange(existingRow, 2, 1, 3).setValues([[name, icon, color]]);
      sh.getRange(existingRow, 7).setValue(active);
      rebuildExecutiveDashboard_(ss);
      logAudit_(ss, userRec.username, userRec.role, 'UPDATE_CATEGORY', code, name);
      return { ok: true, code: code, created: false };
    }

    var sheetName = padNumber_(data.length + 3, 2) + '_Insp_' + code;
    sh.appendRow([code, name, icon, color, 1, sheetName, active]);
    createInspectionSheet_(ss, sheetName);
    rebuildExecutiveDashboard_(ss);
    SpreadsheetApp.flush();
    logAudit_(ss, userRec.username, userRec.role, 'CREATE_CATEGORY', code, name + ' -> ' + sheetName);
    return { ok: true, code: code, sheetName: sheetName, created: true };
  } finally {
    lock.releaseLock();
  }
}

function handleSaveQuestion_(ss, userRec, payload) {
  var category = String(payload.category || '').trim().toUpperCase();
  var label = String(payload.label || '').trim();
  var fieldType = String(payload.fieldType || 'yes_no').trim();
  if (!category || !label) throw new Error('Category and Question Label are required.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(SHEETS.SYS_QUEST);
    var data = sh.getDataRange().getValues();
    var qId = String(payload.id || '').trim();
    var existingRow = -1;

    if (qId) {
      for (var r = 1; r < data.length; r++) if (String(data[r][0]).trim() === qId) { existingRow = r + 1; break; }
    } else {
      var maxSeq = 0, prefix = 'Q_' + category + '_';
      for (var i = 1; i < data.length; i++) {
        var existingId = String(data[i][0]);
        if (existingId.indexOf(prefix) === 0) {
          var num = parseInt(existingId.replace(prefix, ''), 10) || 0;
          if (num > maxSeq) maxSeq = num;
        }
      }
      qId = prefix + padNumber_(maxSeq + 1, 3);
    }

    var rowVals = [
      qId, category, Number(payload.order) || data.length, label, fieldType,
      JSON.stringify(Array.isArray(payload.options) ? payload.options : []),
      payload.required === false ? 'FALSE' : 'TRUE',
      payload.isCritical ? 'TRUE' : 'FALSE',
      JSON.stringify(Array.isArray(payload.failValues) ? payload.failValues : []),
      JSON.stringify(Array.isArray(payload.condTrigger) ? payload.condTrigger : []),
      String(payload.condLabel || 'Comments / Details').trim(),
      payload.active === false ? 'FALSE' : 'TRUE'
    ];

    if (existingRow > -1) sh.getRange(existingRow, 1, 1, rowVals.length).setValues([rowVals]);
    else sh.appendRow(rowVals);

    var catObj = findCategory_(ss, category);
    if (catObj) {
      var inspSh = ss.getSheetByName(catObj.sheetName) || createInspectionSheet_(ss, catObj.sheetName);
      ensureInspectionColumns_(inspSh, readQuestions_(ss).filter(function (q) { return q.category === category; }));
    }

    SpreadsheetApp.flush();
    logAudit_(ss, userRec.username, userRec.role, existingRow > -1 ? 'UPDATE_QUESTION' : 'CREATE_QUESTION', qId, category + ' | ' + label);
    return { ok: true, id: qId };
  } finally {
    lock.releaseLock();
  }
}

function handleSaveLocation_(ss, userRec, payload) {
  var name = String(payload.name || '').trim();
  if (!name) throw new Error('Location name is required.');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(SHEETS.SYS_LOCS);
    var data = sh.getDataRange().getValues();
    var locId = String(payload.id || '').trim();
    var zone = String(payload.zone || 'General').trim();
    var floor = String(payload.floor || 'Outdoor').trim();
    var active = payload.active === false ? 'FALSE' : 'TRUE';

    if (locId) {
      for (var r = 1; r < data.length; r++) {
        if (String(data[r][0]).trim() === locId) {
          sh.getRange(r + 1, 2, 1, 4).setValues([[name, zone, floor, active]]);
          logAudit_(ss, userRec.username, userRec.role, 'UPDATE_LOCATION', locId, name);
          return { ok: true, id: locId };
        }
      }
    }
    locId = 'LOC-' + padNumber_(data.length, 3);
    sh.appendRow([locId, name, zone, floor, active]);
    logAudit_(ss, userRec.username, userRec.role, 'CREATE_LOCATION', locId, name);
    return { ok: true, id: locId };
  } finally {
    lock.releaseLock();
  }
}

function handleSaveSettings_(ss, userRec, payload) {
  var updates = payload.settings || {};
  var allowedKeys = [
    'APP_TITLE', 'ORG_NAME', 'SITE_NAME', 'TAG_PREFIX', 'DEFAULT_INSPECTOR', 'FOOTER_TEXT',
    'MAP_CENTER_LAT', 'MAP_CENTER_LNG', 'MAP_DEFAULT_ZOOM', 'EMAIL_SUBJECT_PREFIX',
    'EMAIL_INTRO', 'EMAIL_SIGNATURE', 'FRONTEND_BASE_URL'
  ];
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(SHEETS.SYS_CONFIG);
    var data = sh.getDataRange().getValues();
    var keyRowMap = {};
    for (var r = 1; r < data.length; r++) keyRowMap[String(data[r][0]).trim()] = r + 1;

    var changed = [];
    for (var i = 0; i < allowedKeys.length; i++) {
      var k = allowedKeys[i];
      if (updates[k] !== undefined) {
        var val = String(updates[k]).trim();
        if (keyRowMap[k]) sh.getRange(keyRowMap[k], 2).setValue(val);
        else sh.appendRow([k, val, 'Custom setting']);
        changed.push(k);
      }
    }
    if (changed.length > 0) {
      rebuildExecutiveDashboard_(ss);
      SpreadsheetApp.flush();
      logAudit_(ss, userRec.username, userRec.role, 'UPDATE_SETTINGS', 'SYS_CONFIG', changed.join(', '));
    }
    return { ok: true, updated: changed };
  } finally {
    lock.releaseLock();
  }
}

/* ============================ MAP LAYERS & USERS ============================ */

function handleSaveMapLayer_(ss, userRec, payload) {
  var name = String(payload.name || '').trim();
  var layerType = String(payload.layerType || 'EVAC_ROUTE').trim().toUpperCase();
  var geoJsonStr = typeof payload.geoJson === 'string' ? payload.geoJson : JSON.stringify(payload.geoJson || {});
  if (!name || !geoJsonStr) throw new Error('Layer name and GeoJSON geometry are required.');
  JSON.parse(geoJsonStr);

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(SHEETS.SYS_MAP);
    var data = sh.getDataRange().getValues();
    var layerId = String(payload.id || '').trim();
    var color = String(payload.color || '#39ff14').trim();
    var notes = String(payload.notes || '').trim();
    var now = new Date();

    if (layerId) {
      for (var r = 1; r < data.length; r++) {
        if (String(data[r][0]).trim() === layerId) {
          sh.getRange(r + 1, 2, 1, 7).setValues([[layerType, name, color, geoJsonStr, notes, userRec.username, now]]);
          logAudit_(ss, userRec.username, userRec.role, 'UPDATE_MAP_LAYER', layerId, layerType + ' | ' + name);
          return { ok: true, id: layerId };
        }
      }
    }
    layerId = 'LYR-' + Date.now();
    sh.appendRow([layerId, layerType, name, color, geoJsonStr, notes, userRec.username, now]);
    logAudit_(ss, userRec.username, userRec.role, 'CREATE_MAP_LAYER', layerId, layerType + ' | ' + name);
    return { ok: true, id: layerId };
  } finally {
    lock.releaseLock();
  }
}

function handleDeleteMapLayer_(ss, userRec, payload) {
  var layerId = String(payload.id || '').trim();
  if (!layerId) throw new Error('Layer ID is required.');
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(SHEETS.SYS_MAP);
    var data = sh.getDataRange().getValues();
    for (var r = 1; r < data.length; r++) {
      if (String(data[r][0]).trim() === layerId) {
        sh.deleteRow(r + 1);
        logAudit_(ss, userRec.username, userRec.role, 'DELETE_MAP_LAYER', layerId, 'Deleted map layer');
        return { ok: true, id: layerId };
      }
    }
    throw new Error('Map layer not found: ' + layerId);
  } finally {
    lock.releaseLock();
  }
}

function handleListUsers_(ss) {
  var data = ss.getSheetByName(SHEETS.SYS_USERS).getDataRange().getValues();
  var tz = Session.getScriptTimeZone();
  var users = [];
  for (var r = 1; r < data.length; r++) {
    users.push({
      id: String(data[r][0]), username: String(data[r][1]), fullName: String(data[r][2]),
      jobTitle: String(data[r][3]), role: String(data[r][4]), status: String(data[r][7]),
      lastLogin: formatCellValue_(data[r][10], tz, 'yyyy-MM-dd HH:mm')
    });
  }
  return { ok: true, users: users };
}

function handleSaveUser_(ss, adminRec, payload) {
  var username = String(payload.username || '').trim().toLowerCase();
  var fullName = String(payload.fullName || '').trim();
  var jobTitle = String(payload.jobTitle || 'Security Team').trim();
  var role = String(payload.role || 'INSPECTOR').trim().toUpperCase();
  var status = String(payload.status || 'ACTIVE').trim().toUpperCase();
  var password = String(payload.password || '');

  if (!username || !fullName) throw new Error('Username and Full Name are required.');
  if (['ADMIN', 'INSPECTOR', 'VIEWER'].indexOf(role) === -1) throw new Error('Invalid role.');

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = ss.getSheetByName(SHEETS.SYS_USERS);
    var data = sh.getDataRange().getValues();
    var existingRow = -1;
    for (var r = 1; r < data.length; r++) if (String(data[r][1]).trim().toLowerCase() === username) { existingRow = r + 1; break; }

    if (existingRow > -1) {
      sh.getRange(existingRow, 3, 1, 3).setValues([[fullName, jobTitle, role]]);
      sh.getRange(existingRow, 8).setValue(status);
      sh.getRange(existingRow, 9, 1, 2).setValues([[0, 0]]);
      if (password && password.length >= 8) {
        var newSalt = Utilities.getUuid().replace(/-/g, '').substring(0, 16);
        sh.getRange(existingRow, 6, 1, 2).setValues([[newSalt, hashPassword_(password, newSalt)]]);
      }
      logAudit_(ss, adminRec.username, adminRec.role, 'UPDATE_USER', username, role + ' | ' + status);
      return { ok: true, username: username, created: false };
    }
    if (password.length < 8) throw new Error('New user password must be at least 8 characters.');
    var uid = 'USR-' + padNumber_(data.length, 3);
    var salt = Utilities.getUuid().replace(/-/g, '').substring(0, 16);
    sh.appendRow([uid, username, fullName, jobTitle, role, salt, hashPassword_(password, salt), status, 0, 0, '']);
    logAudit_(ss, adminRec.username, adminRec.role, 'CREATE_USER', username, role);
    return { ok: true, username: username, created: true };
  } finally {
    lock.releaseLock();
  }
}

function handleChangeOwnPassword_(ss, userRec, payload) {
  var oldPass = String(payload.currentPassword || '');
  var newPass = String(payload.newPassword || '');
  if (newPass.length < 8) throw new Error('New password must be at least 8 characters.');

  var sh = ss.getSheetByName(SHEETS.SYS_USERS);
  var rowVals = sh.getRange(userRec.row, 1, 1, 8).getValues()[0];
  if (!constantTimeEqual_(hashPassword_(oldPass, String(rowVals[5])), String(rowVals[6]))) {
    throw new Error('Current password is incorrect.');
  }
  var newSalt = Utilities.getUuid().replace(/-/g, '').substring(0, 16);
  sh.getRange(userRec.row, 6, 1, 2).setValues([[newSalt, hashPassword_(newPass, newSalt)]]);
  logAudit_(ss, userRec.username, userRec.role, 'CHANGE_PASSWORD', userRec.username, 'Self-service password update');
  return { ok: true };
}

/* ============================ CLEAN 5-SHEET SHAREPOINT EXCEL EXPORT ============================ */

function handleExportAuditExcel_(ss, userRec, payload) {
  var includeGPS = payload.includeGPS !== false;
  var includeAuditLog = payload.includeAuditLog === true;
  var fixedFilename = payload.fixedFilename !== false;

  var props = PropertiesService.getScriptProperties();
  var exportFolder = DriveApp.getFolderById(props.getProperty(PROP_KEYS.EXCEL_FOLDER_ID));
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var fileName = fixedFilename ? SHAREPOINT_FIXED_XLSX : ('SOS_GZ_A-Tracker_Audit_' + stamp + '.xlsx');

  var config = readConfigMap_(ss);
  var allCategories = readCategories_(ss).filter(function (c) { return c.active; });
  var allAssets = readAssets_(ss).filter(function (a) { return a.activeStatus === 'ACTIVE'; });
  var matrixMap = readMonthlyMatrixSummary_(ss);

  allCategories.sort(function (a, b) {
    var ia = EXPORT_ORDER.indexOf(a.code), ib = EXPORT_ORDER.indexOf(b.code);
    return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
  });

  var tempSS = SpreadsheetApp.create('TEMP_SHAREPOINT_EXPORT_' + Date.now());
  var tempFile = DriveApp.getFileById(tempSS.getId());
  try {
    var dashSh = tempSS.getSheets()[0];
    dashSh.setName('Dashboard');
    var catMetaList = [];

    for (var i = 0; i < allCategories.length; i++) {
      var cat = allCategories[i];
      var tabName = EXPORT_SHEET_NAMES[cat.code] || cat.name.replace(/[^A-Za-z0-9_ -]/g, '').replace(/\s+/g, '_').substring(0, 28);
      var sh = tempSS.insertSheet(tabName);
      var catAssets = allAssets.filter(function (a) { return a.category === cat.code; });
      var endAssetRow = buildCleanCategoryExportSheet_(ss, sh, cat, catAssets, matrixMap, includeGPS, config);
      catMetaList.push({ code: cat.code, name: cat.name, tabName: tabName, startRow: 4, endRow: endAssetRow, count: catAssets.length });
    }

    buildCleanExportDashboard_(dashSh, catMetaList, config, includeGPS);

    if (includeAuditLog) {
      var srcAudit = ss.getSheetByName(SHEETS.SYS_AUDIT);
      if (srcAudit && srcAudit.getLastRow() > 0) {
        var audSh = tempSS.insertSheet('Audit_Log');
        var audVals = srcAudit.getDataRange().getValues();
        audSh.getRange(1, 1, audVals.length, audVals[0].length).setValues(audVals);
        styleHeaderRow_(audSh, audVals[0].length);
        audSh.setFrozenRows(1);
      }
    }

    tempSS.setActiveSheet(dashSh);
    SpreadsheetApp.flush();

    var exportUrl = 'https://docs.google.com/spreadsheets/d/' + tempSS.getId() + '/export?format=xlsx';
    var resp = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) throw new Error('Excel export failed with HTTP ' + resp.getResponseCode());

    var xlsxBlob = resp.getBlob().setName(fileName);
    if (fixedFilename) {
      var existing = exportFolder.getFilesByName(fileName);
      while (existing.hasNext()) existing.next().setTrashed(true);
    }
    var savedFile = exportFolder.createFile(xlsxBlob);
    logAudit_(ss, userRec.username, userRec.role, 'EXPORT_EXCEL', fileName, 'CleanSheets=' + (catMetaList.length + 1) + ', GPS=' + includeGPS);

    return {
      ok: true, fileName: fileName, driveUrl: savedFile.getUrl(),
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      base64: Utilities.base64Encode(xlsxBlob.getBytes())
    };
  } finally {
    tempFile.setTrashed(true);
  }
}

function buildCleanCategoryExportSheet_(ss, sh, cat, catAssets, matrixMap, includeGPS, config) {
  var baseHeaders = [
    'Asset_Tag', 'Sub_Type', 'Location', 'Floor', 'Size_Specs',
    'Expiration_Date', 'Next_Maintenance', 'Days_To_Expiry',
    'Last_Inspection', 'Status', 'Compliance_%', 'Latest_Photo'
  ].concat(MONTH_LABELS);
  if (includeGPS) baseHeaders = baseHeaders.concat(['Latitude', 'Longitude', 'Map_Link']);
  baseHeaders.push('Notes');

  var totalCols = baseHeaders.length;
  sh.getRange(1, 1, 1, totalCols).merge()
    .setValue(cat.code + ' — ' + cat.name.toUpperCase() + ' | ' + (config.SITE_NAME || 'SOS Gaza Village'))
    .setBackground('#0f172a').setFontColor('#00f0ff').setFontSize(13).setFontWeight('bold').setHorizontalAlignment('left');
  sh.setRowHeight(1, 30);

  sh.getRange(2, 1, 1, totalCols).merge()
    .setValue('SECTION A: REGISTERED ASSETS & MONTHLY COMPLIANCE MATRIX (' + catAssets.length + ' Active Units)')
    .setBackground('#1e293b').setFontColor('#39ff14').setFontWeight('bold').setFontSize(10);

  sh.getRange(3, 1, 1, totalCols).setValues([baseHeaders]);
  sh.getRange(3, 1, 1, totalCols).setBackground('#0b2545').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);
  sh.setRowHeight(3, 28);
  sh.setFrozenRows(3);
  sh.setFrozenColumns(3);

  var rows = [];
  for (var i = 0; i < catAssets.length; i++) {
    var a = catAssets[i];
    var rNum = 4 + i;
    var mObj = matrixMap[a.assetTag] || {};
    var row = [
      a.assetTag, a.subType, a.location, a.floor, a.sizeSpecs,
      parseIsoDate_(a.expirationDate), parseIsoDate_(a.nextMaintenance),
      '=IF(ISNUMBER(F' + rNum + '),F' + rNum + '-TODAY(),"")',
      parseIsoDate_(a.lastInspectionDate), a.lastStatus || 'PENDING',
      a.compliancePct === null ? 'N/A' : a.compliancePct,
      a.lastPhotoUrl ? '=HYPERLINK("' + a.lastPhotoUrl + '","View Photo")' : ''
    ];
    for (var m = 0; m < 12; m++) row.push(mObj[MONTH_LABELS[m]] || '');
    if (includeGPS) {
      row.push(a.latitude === '' ? '' : a.latitude);
      row.push(a.longitude === '' ? '' : a.longitude);
      row.push(a.latitude !== '' && a.longitude !== '' ? '=HYPERLINK("https://www.google.com/maps?q=' + a.latitude + ',' + a.longitude + '","Open Map")' : '');
    }
    row.push(a.notes || '');
    rows.push(row);
  }

  var endAssetRow = 3 + rows.length;
  if (rows.length > 0) {
    sh.getRange(4, 1, rows.length, totalCols).setValues(rows);
    sh.getRange(4, 6, rows.length, 2).setNumberFormat('yyyy-mm-dd');
    sh.getRange(4, 9, rows.length, 1).setNumberFormat('yyyy-mm-dd');
    sh.getRange(4, 10, rows.length, 1).setHorizontalAlignment('center');
    sh.getRange(4, 13, rows.length, 12).setHorizontalAlignment('center');

    var statusRange = sh.getRange(4, 10, rows.length, 1);
    var matrixRange = sh.getRange(4, 13, rows.length, 12);
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('PASS').setBackground('#d4edda').setFontColor('#155724').setBold(true).setRanges([statusRange, matrixRange]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('FAIL').setBackground('#f8d7da').setFontColor('#721c24').setBold(true).setRanges([statusRange, matrixRange]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('PENDING').setBackground('#e2e8f0').setFontColor('#475569').setRanges([statusRange]).build()
    ]);
  }

  var srcInsp = ss.getSheetByName(cat.sheetName);
  if (srcInsp && srcInsp.getLastRow() > 1) {
    var logStart = endAssetRow + 3;
    var inspVals = srcInsp.getDataRange().getValues();
    var inspCols = inspVals[0].length;
    sh.getRange(logStart, 1, 1, Math.max(totalCols, inspCols)).merge()
      .setValue('SECTION B: DETAILED MONTHLY INSPECTION LOG (' + (inspVals.length - 1) + ' Records)')
      .setBackground('#1e293b').setFontColor('#00f0ff').setFontWeight('bold').setFontSize(10);

    inspVals[0] = inspVals[0].map(function (h) { return String(h || '').replace(/^\[[^\]]+\]\s*/, ''); });
    sh.getRange(logStart + 1, 1, inspVals.length, inspCols).setValues(inspVals);
    sh.getRange(logStart + 1, 1, 1, inspCols).setBackground('#0b2545').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
    sh.getRange(logStart + 2, 2, inspVals.length - 1, 1).setNumberFormat('yyyy-mm-dd');
  }

  sh.setColumnWidth(1, 145); sh.setColumnWidth(2, 175); sh.setColumnWidth(3, 280);
  for (var mc = 13; mc <= 24; mc++) sh.setColumnWidth(mc, 56);
  return endAssetRow;
}

function buildCleanExportDashboard_(sh, catMetaList, config, includeGPS) {
  sh.getRange('A1:G1').merge()
    .setValue((config.APP_TITLE || 'A-Tracker') + ' — EXECUTIVE SECURITY ASSETS AUDIT DASHBOARD')
    .setBackground('#0f172a').setFontColor('#00f0ff').setFontSize(15).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 36);

  sh.getRange('A2:G2').merge()
    .setValue((config.ORG_NAME || "SOS Children's Villages Palestine") + ' | ' + (config.SITE_NAME || 'SOS Gaza Village') + ' | GPS Mode: ' + (includeGPS ? 'INCLUDED' : 'HIDDEN (OPSEC)'))
    .setBackground('#1e293b').setFontColor('#e2e8f0').setFontSize(10).setHorizontalAlignment('center');

  var startRow = 9;
  var endCatRow = startRow + catMetaList.length - 1;

  sh.getRange('A4:G4').setValues([[
    'Total Active Assets', 'Passed (Latest)', 'Failed / Action Needed',
    'Pending First Check', 'Pure Compliance %', 'Expiring <= 30 Days', 'Export Date'
  ]]).setBackground('#0b2545').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');

  sh.getRange('A5:G5').setValues([[
    '=SUM(C' + startRow + ':C' + endCatRow + ')',
    '=SUM(D' + startRow + ':D' + endCatRow + ')',
    '=SUM(E' + startRow + ':E' + endCatRow + ')',
    '=SUM(F' + startRow + ':F' + endCatRow + ')',
    '=IFERROR(ROUND(B5/(B5+C5)*100,1),0)',
    catMetaList.map(function (cm) { return cm.count > 0 ? ('COUNTIF(\'' + cm.tabName + '\'!H4:H' + cm.endRow + ',"<=30")') : '0'; }).join('+').replace(/^/, '='),
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')
  ]]).setBackground('#f8fafc').setFontSize(13).setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange('B5').setFontColor('#15803d'); sh.getRange('C5').setFontColor('#b91c1c');
  sh.getRange('E5').setNumberFormat('0.0"%"').setFontColor('#005691'); sh.setRowHeight(5, 30);

  sh.getRange('A7:G7').merge().setValue('COMPLIANCE SUMMARY BY ASSET CATEGORY (LINKED TO SHEETS)').setBackground('#1e293b').setFontColor('#39ff14').setFontWeight('bold');
  sh.getRange('A8:G8').setValues([['Code', 'Sheet / Category', 'Total Units', 'Passed', 'Failed', 'Pending', 'Pure Compliance %']])
    .setBackground('#0b2545').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');

  for (var i = 0; i < catMetaList.length; i++) {
    var cm = catMetaList[i], r = startRow + i, ref = '\'' + cm.tabName + '\'!';
    sh.getRange(r, 1, 1, 7).setValues([[
      cm.code, cm.name + ' (' + cm.tabName + ')',
      cm.count > 0 ? '=COUNTA(' + ref + 'A4:A' + cm.endRow + ')' : 0,
      cm.count > 0 ? '=COUNTIF(' + ref + 'J4:J' + cm.endRow + ',"PASS")' : 0,
      cm.count > 0 ? '=COUNTIF(' + ref + 'J4:J' + cm.endRow + ',"FAIL")' : 0,
      cm.count > 0 ? '=COUNTIF(' + ref + 'J4:J' + cm.endRow + ',"PENDING")' : 0,
      '=IFERROR(ROUND(D' + r + '/(D' + r + '+E' + r + ')*100,1),0)'
    ]]);
    sh.getRange(r, 3, 1, 5).setHorizontalAlignment('center');
    sh.getRange(r, 7).setNumberFormat('0.0"%"').setFontWeight('bold');
  }

  var ftrRow = endCatRow + 3;
  sh.getRange(ftrRow, 1, 1, 7).merge()
    .setValue(config.FOOTER_TEXT || 'Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026')
    .setBackground('#0f172a').setFontColor('#94a3b8').setFontStyle('italic').setHorizontalAlignment('center');
  sh.setColumnWidth(1, 110); sh.setColumnWidth(2, 290);
  for (var col = 3; col <= 7; col++) sh.setColumnWidth(col, 140);
}

/* ============================ EXECUTIVE REPORT BUILDER (SHARED FOR PDF & WORD) ============================ */

/**
 * Builds structured dataset for MASTER, CATEGORY, or INDIVIDUAL ASSET reports,
 * ALWAYS including: Executive KPIs, Defects/Remarks, Grouped Categories, and
 * the FULL Inspection Evaluation Criteria / Questions table (and exact answers for single asset).
 */
function buildReportDataset_(ss, payload) {
  var tz = Session.getScriptTimeZone();
  var monthKey = String(payload.monthKey || Utilities.formatDate(new Date(), tz, 'yyyy-MM')).trim();
  var scope = String(payload.scope || 'MASTER').trim().toUpperCase();
  var assetTag = String(payload.assetTag || '').trim().toUpperCase();
  var includeGPS = payload.includeGPS === true;

  var config = readConfigMap_(ss);
  var allCategories = readCategories_(ss).filter(function (c) { return c.active; });
  allCategories.sort(function (a, b) {
    var ia = EXPORT_ORDER.indexOf(a.code), ib = EXPORT_ORDER.indexOf(b.code);
    return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
  });

  var allQuestions = readQuestions_(ss).filter(function (q) { return q.active; });
  var allAssets = readAssets_(ss).filter(function (a) { return a.activeStatus === 'ACTIVE'; });
  var summaries = readLatestInspectionSummaries_(ss, allCategories);

  var targetCategories = allCategories;
  var targetAssets = allAssets;
  var singleHistory = [];
  var reportTitle = 'Complete Master Security Assets Audit Report';
  var filePrefix = 'SOS_GZ_A-Tracker_Master_Report_' + monthKey;

  if (scope === 'ASSET' && assetTag) {
    var histRes = handleGetAssetHistory_(ss, { assetTag: assetTag });
    targetAssets = [histRes.asset];
    singleHistory = histRes.history || [];
    targetCategories = allCategories.filter(function (c) { return c.code === histRes.asset.category; });
    reportTitle = 'Individual Asset Audit Passport — ' + assetTag;
    filePrefix = 'SOS_GZ_A-Tracker_Passport_' + assetTag + '_' + monthKey;
  } else if (scope !== 'MASTER') {
    targetCategories = allCategories.filter(function (c) { return c.code === scope; });
    targetAssets = allAssets.filter(function (a) { return a.category === scope; });
    var catName = targetCategories.length > 0 ? targetCategories[0].name : scope;
    reportTitle = catName + ' (' + scope + ') — Monthly Compliance Audit Report';
    filePrefix = 'SOS_GZ_A-Tracker_' + scope + '_Report_' + monthKey;
  }

  // Enrich each asset with monthly/latest inspection status, defects & remarks
  var total = targetAssets.length, passed = 0, failed = 0, pending = 0, covered = 0, expiring = 0;
  var defectsList = [];
  var enrichedByCat = {};

  for (var i = 0; i < targetAssets.length; i++) {
    var a = targetAssets[i];
    var mRec = (summaries.monthlyByTag[a.assetTag] && summaries.monthlyByTag[a.assetTag][monthKey]) || null;
    var lRec = summaries.latestByTag[a.assetTag] || null;
    var activeRec = mRec || lRec;

    var effStatus = mRec ? mRec.status : (a.lastStatus || 'PENDING');
    var effDate = mRec ? mRec.date : (a.lastInspectionDate || '—');
    var effDefects = activeRec ? activeRec.criticalFailures : '';
    var effRemarks = activeRec ? activeRec.remarks : '';

    if (mRec) covered++;
    if (effStatus === 'PASS') passed++;
    else if (effStatus === 'FAIL') failed++;
    else pending++;
    if (a.daysToExpiry !== '' && Number(a.daysToExpiry) <= 30) expiring++;

    if (effStatus === 'FAIL' || effDefects || effRemarks) {
      defectsList.push({
        assetTag: a.assetTag,
        category: a.category,
        subType: a.subType,
        location: a.location,
        status: effStatus,
        date: effDate,
        criticalFailures: effDefects,
        remarks: effRemarks
      });
    }

    if (!enrichedByCat[a.category]) enrichedByCat[a.category] = [];
    enrichedByCat[a.category].push({
      asset: a,
      effStatus: effStatus,
      effDate: effDate,
      effDefects: effDefects,
      effRemarks: effRemarks
    });
  }

  var evaluated = passed + failed;
  var compliancePct = evaluated > 0 ? ((passed / evaluated) * 100).toFixed(1) : '0.0';
  var coveragePct = total > 0 ? ((covered / total) * 100).toFixed(1) : '0.0';

  return {
    tz: tz,
    generatedAt: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm'),
    monthKey: monthKey,
    scope: scope,
    assetTag: assetTag,
    includeGPS: includeGPS,
    config: config,
    reportTitle: reportTitle,
    filePrefix: filePrefix,
    categories: targetCategories,
    questions: allQuestions,
    enrichedByCat: enrichedByCat,
    defectsList: defectsList,
    singleHistory: singleHistory,
    stats: {
      total: total, passed: passed, failed: failed, pending: pending,
      covered: covered, expiring: expiring, compliancePct: compliancePct, coveragePct: coveragePct
    }
  };
}

/**
 * Generates Executive Audit PDF with clear category dividers, active defects & remarks,
 * and the complete Inspection Criteria / Questions methodology table.
 */
function handleExportMonthlyPdf_(ss, userRec, payload) {
  var d = buildReportDataset_(ss, payload);
  var cfg = d.config;
  var footerText = cfg.FOOTER_TEXT || 'Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026';

  var catSummaryRows = '';
  for (var c = 0; c < d.categories.length; c++) {
    var cat = d.categories[c];
    var list = d.enrichedByCat[cat.code] || [];
    var cP = list.filter(function (x) { return x.effStatus === 'PASS'; }).length;
    var cF = list.filter(function (x) { return x.effStatus === 'FAIL'; }).length;
    var cPend = list.length - cP - cF;
    var cRate = (cP + cF) > 0 ? ((cP / (cP + cF)) * 100).toFixed(1) + '%' : 'N/A';
    catSummaryRows += '<tr><td><b>' + escHtml_(cat.code) + '</b> — ' + escHtml_(cat.name) + '</td>' +
      '<td class="num">' + list.length + '</td><td class="num pass"><b>' + cP + '</b></td>' +
      '<td class="num fail"><b>' + cF + '</b></td><td class="num">' + cPend + '</td><td class="num"><b>' + cRate + '</b></td></tr>';
  }

  // Defects & Remarks Block
  var defectsHtml = '';
  if (d.defectsList.length === 0) {
    defectsHtml = '<div class="ok-box">No critical defects or negative remarks recorded for the selected reporting scope.</div>';
  } else {
    var dRows = d.defectsList.map(function (df) {
      return '<tr><td><b>' + escHtml_(df.assetTag) + '</b> (' + escHtml_(df.category) + ')</td>' +
        '<td>' + escHtml_(df.location) + '</td>' +
        '<td class="num ' + (df.status === 'FAIL' ? 'fail' : 'pend') + '"><b>' + escHtml_(df.status) + '</b></td>' +
        '<td>' + escHtml_(df.criticalFailures || '—') + '</td>' +
        '<td>' + escHtml_(df.remarks || '—') + '</td></tr>';
    }).join('');
    defectsHtml = '<table class="grid"><thead><tr class="warn-hdr"><th>Asset</th><th>Location</th><th class="num">Status</th><th>Critical Failures</th><th>Remarks / Suggestions</th></tr></thead><tbody>' + dRows + '</tbody></table>';
  }

  // Per-Category Divided Sections (Register + Inspection Criteria/Questions Table!)
  var categorySectionsHtml = '';
  for (var i = 0; i < d.categories.length; i++) {
    var cObj = d.categories[i];
    var cItems = d.enrichedByCat[cObj.code] || [];
    var cQs = d.questions.filter(function (q) { return q.category === cObj.code; });

    var unitRows = cItems.length === 0
      ? '<tr><td colspan="' + (d.includeGPS ? 8 : 7) + '" class="num pend">No active units registered in this category yet.</td></tr>'
      : cItems.map(function (it) {
          var a = it.asset;
          var cls = it.effStatus === 'PASS' ? 'pass' : (it.effStatus === 'FAIL' ? 'fail' : 'pend');
          var noteTxt = [it.effDefects, it.effRemarks].filter(Boolean).join(' | ') || 'Compliant / None';
          return '<tr><td><b>' + escHtml_(a.assetTag) + '</b></td><td>' + escHtml_(a.subType) + '</td>' +
            '<td>' + escHtml_(a.location) + ' [' + escHtml_(a.floor) + ']</td>' +
            '<td class="num">' + escHtml_(a.expirationDate || 'TBD') + '</td>' +
            '<td class="num">' + escHtml_(it.effDate) + '</td>' +
            '<td class="num ' + cls + '"><b>' + escHtml_(it.effStatus) + '</b></td>' +
            '<td>' + escHtml_(noteTxt) + '</td>' +
            (d.includeGPS ? '<td class="num">' + (a.latitude !== '' ? (a.latitude + ', ' + a.longitude) : '—') + '</td>' : '') + '</tr>';
        }).join('');

    var qRows = cQs.map(function (q, idx) {
      var failSpec = q.isCritical && q.failValues.length > 0 ? ('FAIL if: ' + q.failValues.join(', ')) : 'Informational / Advisory';
      return '<tr><td class="num">' + (idx + 1) + '</td><td><b>' + escHtml_(q.id) + '</b></td>' +
        '<td>' + escHtml_(q.label) + '</td><td class="num">' + escHtml_(q.fieldType) + '</td>' +
        '<td class="num ' + (q.isCritical ? 'fail' : 'pend') + '"><b>' + (q.isCritical ? 'CRITICAL' : 'Standard') + '</b></td>' +
        '<td>' + escHtml_(failSpec) + '</td></tr>';
    }).join('');

    categorySectionsHtml +=
      '<div class="cat-block">' +
      '<div class="cat-divider-bar"><span class="cat-pill">' + escHtml_(cObj.code) + '</span> ' + escHtml_(cObj.name) + ' &mdash; ' + cItems.length + ' Active Unit(s)</div>' +
      '<table class="grid"><thead><tr><th>Asset Tag</th><th>Sub-Type</th><th>Location &amp; Floor</th><th class="num">Expiry</th><th class="num">Last Check</th><th class="num">Status</th><th>Defects / Remarks</th>' +
      (d.includeGPS ? '<th class="num">GPS</th>' : '') + '</tr></thead><tbody>' + unitRows + '</tbody></table>' +
      '<p class="criteria-title">Evaluation Criteria &amp; Checklist Questions Applied to ' + escHtml_(cObj.name) + ' (' + cQs.length + ' Items):</p>' +
      '<table class="grid q-grid"><thead><tr><th class="num">#</th><th>Code</th><th>Inspection Question</th><th class="num">Type</th><th class="num">Severity</th><th>Pass / Fail Rule</th></tr></thead><tbody>' + qRows + '</tbody></table>' +
      '</div>';
  }

  // Individual Asset Detailed Q&A Inspection History (for Passport PDF)
  var singleHistHtml = '';
  if (d.scope === 'ASSET') {
    singleHistHtml += '<div class="cat-block"><div class="cat-divider-bar">Recorded Inspection Question-by-Question History (' + d.singleHistory.length + ' Check(s))</div>';
    if (d.singleHistory.length === 0) {
      singleHistHtml += '<p class="pend">No monthly inspections recorded yet for this unit.</p>';
    } else {
      for (var h = 0; h < d.singleHistory.length; h++) {
        var rec = d.singleHistory[h];
        var ansRows = Object.keys(rec.answers || {}).map(function (k) {
          return '<tr><td>' + escHtml_(k.replace(/^\[[^\]]+\]\s*/, '')) + '</td><td><b>' + escHtml_(rec.answers[k] || '—') + '</b></td></tr>';
        }).join('');
        singleHistHtml +=
          '<div class="hist-box">' +
          '<p class="hist-hdr"><b>Date:</b> ' + escHtml_(rec.inspectionDate) + ' | <b>Inspector:</b> ' + escHtml_(rec.doneBy) +
          ' | <b>Verdict:</b> <span class="' + (rec.overallStatus === 'PASS' ? 'pass' : 'fail') + '">' + escHtml_(rec.overallStatus) + '</span></p>' +
          (rec.criticalFailures ? '<p class="fail"><b>Critical Failures:</b> ' + escHtml_(rec.criticalFailures) + '</p>' : '') +
          (rec.generalComments ? '<p><b>General Comments:</b> ' + escHtml_(rec.generalComments) + '</p>' : '') +
          '<table class="grid q-grid"><thead><tr><th>Inspection Question</th><th>Recorded Answer</th></tr></thead><tbody>' + ansRows + '</tbody></table>' +
          '</div>';
      }
    }
    singleHistHtml += '</div>';
  }

  var html = '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,Helvetica,sans-serif;color:#111827;font-size:9.5px;margin:20px;line-height:1.4;}' +
    'table.hdr{width:100%;border-bottom:3px solid #005691;margin-bottom:14px;padding-bottom:8px;}' +
    '.title{font-size:15px;font-weight:bold;color:#005691;margin:0;}.sub{font-size:9.5px;color:#4b5563;margin:3px 0 0;}' +
    'table.kpis{width:100%;border-collapse:separate;border-spacing:6px 0;margin:8px -6px 14px;}' +
    '.kpi{background:#f1f5f9;border:1px solid #cbd5e1;padding:8px;text-align:center;}.kpi .v{font-size:15px;font-weight:bold;color:#0f172a;}.kpi .l{font-size:8px;color:#64748b;text-transform:uppercase;}' +
    'h3{font-size:11px;color:#0f172a;border-left:4px solid #005691;padding-left:7px;margin:16px 0 7px;text-transform:uppercase;}' +
    '.cat-block{margin-top:18px;padding-top:12px;border-top:2px solid #cbd5e1;page-break-inside:avoid;}' +
    '.cat-divider-bar{background:#0f172a;color:#ffffff;padding:6px 10px;font-size:11px;font-weight:bold;margin-bottom:8px;border-left:5px solid #00b4d8;}' +
    '.cat-pill{background:#00b4d8;color:#0f172a;padding:1px 6px;margin-right:6px;font-weight:bold;}' +
    '.criteria-title{font-size:9.5px;font-weight:bold;color:#005691;margin:8px 0 4px;}' +
    'table.grid{width:100%;border-collapse:collapse;margin-bottom:8px;}' +
    'table.grid th{background:#1e293b;color:#ffffff;padding:5px 6px;text-align:left;font-size:8.5px;}' +
    'table.grid tr.warn-hdr th{background:#991b1b;}' +
    'table.q-grid th{background:#334155;}' +
    'table.grid td{border-bottom:1px solid #e2e8f0;padding:4px 6px;font-size:8.5px;vertical-align:top;}' +
    'table.grid tr:nth-child(even){background:#f8fafc;}' +
    '.ok-box{background:#ecfdf5;border:1px solid #10b981;color:#065f46;padding:8px 10px;font-weight:bold;margin-bottom:10px;}' +
    '.hist-box{border:1px solid #cbd5e1;padding:8px;margin-bottom:10px;background:#ffffff;}' +
    '.hist-hdr{margin:0 0 6px;font-size:9.5px;}' +
    '.num{text-align:center;}.pass{color:#15803d;}.fail{color:#b91c1c;}.pend{color:#64748b;}' +
    '.ftr{margin-top:20px;border-top:2px solid #005691;padding-top:7px;font-size:8.5px;color:#475569;text-align:center;}' +
    '</style></head><body>' +
    '<table class="hdr"><tr><td><p class="title">' + escHtml_(d.reportTitle) + '</p>' +
    '<p class="sub">' + escHtml_(cfg.ORG_NAME || "SOS Children's Villages Palestine") + ' | ' + escHtml_(cfg.SITE_NAME || 'SOS Gaza Village') + '</p></td>' +
    '<td style="text-align:right;font-size:8.5px;"><b>Period:</b> ' + escHtml_(d.monthKey) + '<br><b>Generated:</b> ' + escHtml_(d.generatedAt) + '<br><b>Security Officer:</b> ' + escHtml_(cfg.DEFAULT_INSPECTOR || '') + '</td></tr></table>' +
    '<table class="kpis"><tr>' +
    '<td class="kpi"><div class="v">' + d.stats.total + '</div><div class="l">Active Units</div></td>' +
    '<td class="kpi"><div class="v">' + d.stats.coveragePct + '%</div><div class="l">Monthly Coverage</div></td>' +
    '<td class="kpi"><div class="v pass">' + d.stats.compliancePct + '%</div><div class="l">Pure Compliance</div></td>' +
    '<td class="kpi"><div class="v fail">' + d.stats.failed + '</div><div class="l">Action Needed</div></td>' +
    '<td class="kpi"><div class="v">' + d.stats.expiring + '</div><div class="l">Expiring &le;30d</div></td></tr></table>' +
    (d.scope === 'MASTER' ? '<h3>Executive Compliance Overview by Category</h3><table class="grid"><thead><tr><th>Category</th><th class="num">Total</th><th class="num">Passed</th><th class="num">Failed</th><th class="num">Pending</th><th class="num">Compliance</th></tr></thead><tbody>' + catSummaryRows + '</tbody></table>' : '') +
    '<h3>Active Defects, Critical Failures &amp; Field Remarks (' + d.defectsList.length + ')</h3>' + defectsHtml +
    categorySectionsHtml + singleHistHtml +
    '<div class="ftr">' + escHtml_(footerText) + '</div></body></html>';

  var fileName = d.filePrefix + '.pdf';
  var pdfBlob = Utilities.newBlob(html, 'text/html', 'report.html').getAs('application/pdf').setName(fileName);
  var props = PropertiesService.getScriptProperties();
  var savedFile = DriveApp.getFolderById(props.getProperty(PROP_KEYS.PDF_FOLDER_ID)).createFile(pdfBlob);
  logAudit_(ss, userRec.username, userRec.role, 'EXPORT_PDF', fileName, 'Scope=' + d.scope + ', GPS=' + d.includeGPS);

  return { ok: true, fileName: fileName, driveUrl: savedFile.getUrl(), mimeType: 'application/pdf', base64: Utilities.base64Encode(pdfBlob.getBytes()) };
}

/**
 * Generates a native, cleanly formatted Microsoft Word (.docx) Audit Report
 * using Google Docs DocumentApp + Drive DOCX export, featuring horizontal dividers,
 * styled tables, Defects Summary, and full Inspection Questions/Criteria tables.
 */
function handleExportWordReport_(ss, userRec, payload) {
  var d = buildReportDataset_(ss, payload);
  var cfg = d.config;
  var footerText = cfg.FOOTER_TEXT || 'Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026';

  var props = PropertiesService.getScriptProperties();
  var rootFolder = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME, PROP_KEYS.ROOT_ID);
  var docxFolder = getOrCreateFolder_(rootFolder, '07_Word_Reports_DOCX', PROP_KEYS.DOCX_FOLDER_ID);

  var tempDoc = DocumentApp.create('TEMP_DOCX_' + Date.now());
  var tempFile = DriveApp.getFileById(tempDoc.getId());

  try {
    var body = tempDoc.getBody();
    body.setMarginTop(40).setMarginBottom(40).setMarginLeft(40).setMarginRight(40);

    // Header Title & Metadata
    var pTitle = body.appendParagraph(d.reportTitle);
    pTitle.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    pTitle.editAsText().setForegroundColor('#005691').setBold(true).setFontSize(16);

    var pSub = body.appendParagraph(
      (cfg.ORG_NAME || "SOS Children's Villages Palestine") + ' | ' + (cfg.SITE_NAME || 'SOS Gaza Village') +
      '\nReporting Period: ' + d.monthKey + '   |   Generated: ' + d.generatedAt +
      '\nPrepared By: ' + (cfg.DEFAULT_INSPECTOR || userRec.fullName)
    );
    pSub.editAsText().setFontSize(9.5).setForegroundColor('#475569');
    body.appendHorizontalRule();

    // Executive KPI Table
    var kpiTable = body.appendTable([
      ['Active Units', 'Monthly Coverage', 'Pure Compliance', 'Action Needed', 'Expiring <=30d'],
      [String(d.stats.total), d.stats.coveragePct + '%', d.stats.compliancePct + '%', String(d.stats.failed), String(d.stats.expiring)]
    ]);
    styleDocTable_(kpiTable, '#0f172a', '#f1f5f9');

    // Active Defects & Remarks Section
    var pDef = body.appendParagraph('Active Defects, Critical Failures & Remarks (' + d.defectsList.length + ')');
    pDef.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    pDef.editAsText().setForegroundColor('#b91c1c').setFontSize(12);

    if (d.defectsList.length === 0) {
      var pOk = body.appendParagraph('No critical defects or negative remarks recorded for this reporting scope.');
      pOk.editAsText().setForegroundColor('#15803d').setBold(true).setFontSize(10);
    } else {
      var defRows = [['Asset Tag', 'Location', 'Status', 'Critical Failures', 'Remarks']];
      for (var df = 0; df < d.defectsList.length; df++) {
        var item = d.defectsList[df];
        defRows.push([item.assetTag + ' (' + item.category + ')', item.location, item.status, item.criticalFailures || '—', item.remarks || '—']);
      }
      styleDocTable_(body.appendTable(defRows), '#991b1b', '#fff5f5');
    }

    // Per-Category Divided Sections (Units Register + Evaluation Criteria Questions)
    for (var i = 0; i < d.categories.length; i++) {
      var cObj = d.categories[i];
      var cItems = d.enrichedByCat[cObj.code] || [];
      var cQs = d.questions.filter(function (q) { return q.category === cObj.code; });

      body.appendParagraph('');
      body.appendHorizontalRule();

      var pCat = body.appendParagraph(cObj.code + ' — ' + cObj.name + ' (' + cItems.length + ' Active Units)');
      pCat.setHeading(DocumentApp.ParagraphHeading.HEADING2);
      pCat.editAsText().setForegroundColor('#005691').setBold(true).setFontSize(13);

      var uHeaders = ['Asset Tag', 'Sub-Type', 'Location / Floor', 'Expiry', 'Last Check', 'Status', 'Defects / Remarks'];
      if (d.includeGPS) uHeaders.push('GPS');
      var uRows = [uHeaders];

      if (cItems.length === 0) {
        var emptyRow = ['No active units registered yet'];
        while (emptyRow.length < uHeaders.length) emptyRow.push('—');
        uRows.push(emptyRow);
      } else {
        for (var u = 0; u < cItems.length; u++) {
          var a = cItems[u].asset;
          var noteTxt = [cItems[u].effDefects, cItems[u].effRemarks].filter(Boolean).join(' | ') || 'Compliant';
          var rArr = [a.assetTag, a.subType, a.location + ' [' + a.floor + ']', a.expirationDate || 'TBD', cItems[u].effDate, cItems[u].effStatus, noteTxt];
          if (d.includeGPS) rArr.push(a.latitude !== '' ? (a.latitude + ', ' + a.longitude) : '—');
          uRows.push(rArr);
        }
      }
      styleDocTable_(body.appendTable(uRows), '#0b2545', '#f8fafc');

      var pCrit = body.appendParagraph('Inspection Criteria & Questions Basis — ' + cObj.name + ' (' + cQs.length + ' Checklist Items)');
      pCrit.setHeading(DocumentApp.ParagraphHeading.HEADING3);
      pCrit.editAsText().setForegroundColor('#1e293b').setFontSize(10.5);

      var qRows = [['#', 'Code', 'Inspection Question', 'Type', 'Severity', 'Evaluation Rule']];
      for (var q = 0; q < cQs.length; q++) {
        var qo = cQs[q];
        qRows.push([
          String(q + 1), qo.id, qo.label, qo.fieldType,
          qo.isCritical ? 'CRITICAL' : 'Standard',
          qo.isCritical && qo.failValues.length > 0 ? ('FAIL if: ' + qo.failValues.join(', ')) : 'Advisory / Record'
        ]);
      }
      styleDocTable_(body.appendTable(qRows), '#334155', '#f8fafc');
    }

    // Individual Asset Q&A History
    if (d.scope === 'ASSET' && d.singleHistory.length > 0) {
      body.appendHorizontalRule();
      var pHist = body.appendParagraph('Detailed Question-by-Question Inspection History');
      pHist.setHeading(DocumentApp.ParagraphHeading.HEADING2);
      pHist.editAsText().setForegroundColor('#005691').setFontSize(12);

      for (var h = 0; h < d.singleHistory.length; h++) {
        var rec = d.singleHistory[h];
        var pRec = body.appendParagraph('Inspection Date: ' + rec.inspectionDate + ' | Inspector: ' + rec.doneBy + ' | Verdict: ' + rec.overallStatus);
        pRec.editAsText().setBold(true).setFontSize(9.5).setForegroundColor(rec.overallStatus === 'PASS' ? '#15803d' : '#b91c1c');
        var aRows = [['Inspection Question', 'Recorded Answer']];
        var keys = Object.keys(rec.answers || {});
        for (var k = 0; k < keys.length; k++) {
          aRows.push([keys[k].replace(/^\[[^\]]+\]\s*/, ''), rec.answers[keys[k]] || '—']);
        }
        styleDocTable_(body.appendTable(aRows), '#1e293b', '#f8fafc');
      }
    }

    // Global Footer
    body.appendParagraph('');
    body.appendHorizontalRule();
    var pFtr = body.appendParagraph(footerText);
    pFtr.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    pFtr.editAsText().setFontSize(8.5).setItalic(true).setForegroundColor('#64748b');

    tempDoc.saveAndClose();

    var exportUrl = 'https://docs.google.com/document/d/' + tempDoc.getId() + '/export?format=docx';
    var resp = UrlFetchApp.fetch(exportUrl, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) throw new Error('Word (.docx) export failed with HTTP ' + resp.getResponseCode());

    var fileName = d.filePrefix + '.docx';
    var docxBlob = resp.getBlob().setName(fileName);
    var savedFile = docxFolder.createFile(docxBlob);

    logAudit_(ss, userRec.username, userRec.role, 'EXPORT_WORD', fileName, 'Scope=' + d.scope + ', GPS=' + d.includeGPS);

    return {
      ok: true,
      fileName: fileName,
      driveUrl: savedFile.getUrl(),
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      base64: Utilities.base64Encode(docxBlob.getBytes())
    };
  } finally {
    tempFile.setTrashed(true);
  }
}

function styleDocTable_(table, headerBg, zebraBg) {
  table.setBorderColor('#cbd5e1');
  table.setBorderWidth(0.5);
  var numRows = table.getNumRows();
  for (var r = 0; r < numRows; r++) {
    var row = table.getRow(r);
    var numCells = row.getNumCells();
    for (var c = 0; c < numCells; c++) {
      var cell = row.getCell(c);
      cell.setPaddingTop(4).setPaddingBottom(4).setPaddingLeft(5).setPaddingRight(5);
      var txt = cell.editAsText();
      if (r === 0) {
        cell.setBackgroundColor(headerBg);
        txt.setForegroundColor('#ffffff').setBold(true).setFontSize(8.5);
      } else {
        if (r % 2 === 0) cell.setBackgroundColor(zebraBg);
        txt.setForegroundColor('#0f172a').setFontSize(8.5);
      }
    }
  }
}

function createDatabaseBackup_(ss, username, role) {
  var props = PropertiesService.getScriptProperties();
  var backupFolder = DriveApp.getFolderById(props.getProperty(PROP_KEYS.BACKUP_FOLDER_ID));
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');
  var copyName = 'BACKUP_' + MASTER_DB_NAME + '_' + stamp;
  var copy = DriveApp.getFileById(ss.getId()).makeCopy(copyName, backupFolder);

  var files = [];
  var iter = backupFolder.getFiles();
  while (iter.hasNext()) files.push(iter.next());
  files.sort(function (a, b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });
  for (var i = 12; i < files.length; i++) files[i].setTrashed(true);

  logAudit_(ss, username, role, 'BACKUP_DB', copyName, 'Database snapshot created');
  return { ok: true, backupName: copyName, driveUrl: copy.getUrl() };
}

function handleGetAuditLogs_(ss, payload) {
  var limit = Math.min(Number(payload.limit) || 100, 500);
  var sh = ss.getSheetByName(SHEETS.SYS_AUDIT);
  var lastRow = sh.getLastRow();
  if (lastRow <= 1) return { ok: true, logs: [] };
  var startRow = Math.max(2, lastRow - limit + 1);
  var data = sh.getRange(startRow, 1, lastRow - startRow + 1, 6).getValues();
  var tz = Session.getScriptTimeZone();
  var logs = [];
  for (var r = data.length - 1; r >= 0; r--) {
    logs.push({
      timestamp: formatCellValue_(data[r][0], tz, 'yyyy-MM-dd HH:mm:ss'),
      username: String(data[r][1]), role: String(data[r][2]),
      action: String(data[r][3]), target: String(data[r][4]), details: String(data[r][5])
    });
  }
  return { ok: true, logs: logs };
}

/* ============================ SHEET BUILDERS & SEEDERS ============================ */

function initConfigSheet_(ss) {
  if (ss.getSheetByName(SHEETS.SYS_CONFIG)) return;
  var sh = ss.insertSheet(SHEETS.SYS_CONFIG);
  var rows = [
    ['Key', 'Value', 'Description'],
    ['APP_TITLE', 'A-Tracker', 'Application Display Name'],
    ['ORG_NAME', "SOS Children's Villages Palestine", 'Organization Name'],
    ['SITE_NAME', 'SOS Gaza Village — Al-Mawasi, Khan Yunis', 'Facility / Village Name'],
    ['TAG_PREFIX', 'SOS-GZ', 'Global Unique Asset Tag Prefix'],
    ['DEFAULT_INSPECTOR', 'Ahmad Abu Jami — Safety & Security Officer', 'Auto-fill Done By Value'],
    ['FOOTER_TEXT', 'Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026', 'Global Footer Attribution'],
    ['MAP_CENTER_LAT', '31.375864', 'Village Default Map Center Latitude'],
    ['MAP_CENTER_LNG', '34.29109', 'Village Default Map Center Longitude'],
    ['MAP_DEFAULT_ZOOM', '19', 'Default Satellite Map Zoom'],
    ['EMAIL_SUBJECT_PREFIX', '[SOS Gaza Security] Monthly Fixed Assets Compliance Report', 'Management Email Subject Prefix'],
    ['EMAIL_INTRO', "Dear Management Team,\n\nPlease find below the monthly safety and security fixed assets inspection summary for SOS Children's Villages Gaza.", 'Executive Email Opening'],
    ['EMAIL_SIGNATURE', "Best regards,\nAhmad Abu Jami\nSafety & Security Officer\nSOS Children's Villages Palestine — Gaza", 'Executive Email Signature'],
    ['FRONTEND_BASE_URL', '', 'GitHub Pages App URL for QR Deep Links']
  ];
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  styleHeaderRow_(sh, 3);
}

function initUsersSheet_(ss) {
  if (ss.getSheetByName(SHEETS.SYS_USERS)) return;
  var sh = ss.insertSheet(SHEETS.SYS_USERS);
  sh.getRange(1, 1, 1, 11).setValues([[
    'User_ID', 'Username', 'Full_Name', 'Job_Title', 'Role',
    'Salt', 'Password_Hash', 'Status', 'Failed_Attempts', 'Locked_Until', 'Last_Login'
  ]]);
  styleHeaderRow_(sh, 11);
  var salt = Utilities.getUuid().replace(/-/g, '').substring(0, 16);
  sh.appendRow(['USR-001', 'admin', 'Ahmad Abu Jami', 'Safety & Security Officer', 'ADMIN', salt, hashPassword_('SOS@Admin2026!', salt), 'ACTIVE', 0, 0, '']);
}

function initSequencesSheet_(ss) {
  if (ss.getSheetByName(SHEETS.SYS_SEQ)) return;
  var sh = ss.insertSheet(SHEETS.SYS_SEQ);
  var rows = [
    ['Category_Code', 'Category_Name', 'Icon', 'Color', 'Next_Number', 'Sheet_Name', 'Active'],
    ['FE', 'Fire Extinguishers', 'extinguisher', '#ff4d6d', 20, '04_Insp_FE', 'TRUE'],
    ['AL', 'Alarm Units / Early Warning', 'alarm', '#ffb800', 11, '06_Insp_AL', 'TRUE'],
    ['SD', 'Smoke Detectors', 'smoke', '#00e5ff', 11, '05_Insp_SD', 'TRUE'],
    ['CC', 'CCTV & NVR/DVR System', 'cctv', '#39ff14', 1, '07_Insp_CC', 'TRUE']
  ];
  sh.getRange(1, 1, rows.length, 7).setValues(rows);
  styleHeaderRow_(sh, 7);
}

function initLocationsSheet_(ss) {
  if (ss.getSheetByName(SHEETS.SYS_LOCS)) return;
  var sh = ss.insertSheet(SHEETS.SYS_LOCS);
  var locs = [
    ['Location_ID', 'Location_Name', 'Zone', 'Floor', 'Active'],
    ['LOC-001', 'Caravan #1', 'Residential', 'Ground', 'TRUE'],
    ['LOC-002', 'Caravan #2', 'Residential', 'Ground', 'TRUE'],
    ['LOC-003', 'Caravan #3', 'Residential', 'Ground', 'TRUE'],
    ['LOC-004', 'Caravan #4', 'Residential', 'Ground', 'TRUE'],
    ['LOC-005', 'Caravan #5', 'Residential', 'Ground', 'TRUE'],
    ['LOC-006', 'Caravan #6', 'Residential', 'Ground', 'TRUE'],
    ['LOC-007', 'Caravan #7', 'Residential', 'Ground', 'TRUE'],
    ['LOC-008', 'Between Caravan #1 & Caravan #2', 'Residential', 'Outdoor', 'TRUE'],
    ['LOC-009', 'Between Caravan #3 & Caravan #4', 'Residential', 'Outdoor', 'TRUE'],
    ['LOC-010', 'Between Caravan #4 & Caravan #5', 'Residential', 'Outdoor', 'TRUE'],
    ['LOC-011', 'Between Caravan #6 & Caravan #7', 'Residential', 'Outdoor', 'TRUE'],
    ['LOC-012', 'Tent #8 (Caregiver Tent)', 'Residential', 'Ground', 'TRUE'],
    ['LOC-013', "Aunts' Tent", 'Residential', 'Ground', 'TRUE'],
    ['LOC-014', "Between Tent #8 & Aunts' Tent", 'Residential', 'Outdoor', 'TRUE'],
    ['LOC-015', 'Health Tent', 'Services', 'Ground', 'TRUE'],
    ['LOC-016', "Adolescents' Tent", 'Residential', 'Ground', 'TRUE'],
    ['LOC-017', 'Activity Tent A', 'Program', 'Ground', 'TRUE'],
    ['LOC-018', 'Activity Tent B', 'Program', 'Ground', 'TRUE'],
    ['LOC-019', 'Psychosocial Tent A', 'Program', 'Ground', 'TRUE'],
    ['LOC-020', 'Psychosocial Tent B', 'Program', 'Ground', 'TRUE'],
    ['LOC-021', 'Building A - Ground Floor', 'Administration', 'Ground Floor', 'TRUE'],
    ['LOC-022', 'Building A - Ground Floor (Electric Control Room & Small Store)', 'Administration', 'Ground Floor', 'TRUE'],
    ['LOC-023', 'Building A - First Floor', 'Administration', '1st Floor', 'TRUE'],
    ['LOC-024', 'Building A - Second Floor', 'Administration', '2nd Floor', 'TRUE'],
    ['LOC-025', 'Building A - Procurement Room', 'Administration', 'Ground Floor', 'TRUE'],
    ['LOC-026', 'UNICEF Staff Area', 'Staff', 'Outdoor', 'TRUE'],
    ['LOC-027', 'Village Courtyard (Front of Building A)', 'Common Area', 'Outdoor', 'TRUE'],
    ['LOC-028', 'Village Courtyard (Between Staff Area & Activity Tents)', 'Common Area', 'Outdoor', 'TRUE'],
    ['LOC-029', 'Generators Area', 'Utilities', 'Outdoor', 'TRUE'],
    ['LOC-030', 'Fuel Storage Area', 'Utilities', 'Outdoor', 'TRUE'],
    ['LOC-031', 'Ground Warehouse 1', 'Logistics', 'Ground', 'TRUE'],
    ['LOC-032', 'Pool / Al-Baraka Warehouse', 'Logistics', 'Ground', 'TRUE'],
    ['LOC-033', 'Main Entrance - Security Post', 'Perimeter', 'Outdoor', 'TRUE'],
    ['LOC-034', 'Emergency Exit', 'Perimeter', 'Outdoor', 'TRUE'],
    ['LOC-035', 'Solar Panel Arrays', 'Utilities', 'Outdoor', 'TRUE'],
    ['LOC-036', 'Water Purification Unit', 'Utilities', 'Outdoor', 'TRUE']
  ];
  sh.getRange(1, 1, locs.length, 5).setValues(locs);
  styleHeaderRow_(sh, 5);
}

function initQuestionsSheet_(ss) {
  if (ss.getSheetByName(SHEETS.SYS_QUEST)) return;
  var sh = ss.insertSheet(SHEETS.SYS_QUEST);
  var rows = [
    ['Question_ID', 'Category_Code', 'Order_Num', 'Label', 'Field_Type', 'Options_JSON', 'Required', 'Is_Critical', 'Fail_Values_JSON', 'Cond_Trigger_JSON', 'Cond_Label', 'Active'],
    ['Q_FE_001', 'FE', 1, 'Is the asset tag available and identical?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["No"]', 'Describe tag issue', 'TRUE'],
    ['Q_FE_002', 'FE', 2, 'Expiration Date', 'date', '[]', 'TRUE', 'FALSE', '[]', '[]', '', 'TRUE'],
    ['Q_FE_003', 'FE', 3, 'Size / Capacity', 'choice', '["1 kg","2 kg","3 kg","5 kg","6 kg","12 kg","Other"]', 'TRUE', 'FALSE', '[]', '["Other"]', 'Specify exact size', 'TRUE'],
    ['Q_FE_004', 'FE', 4, 'Extinguisher Type', 'choice', '["Powder (Manual)","Powder (Auto)","CO2 (Manual)","CO2 (Auto)","Others"]', 'TRUE', 'FALSE', '[]', '["Others"]', 'Specify extinguisher type', 'TRUE'],
    ['Q_FE_005', 'FE', 5, 'Pressure Gauge Status', 'choice', '["Green","Red","Orange","White / N/A"]', 'TRUE', 'TRUE', '["Red"]', '["Red","Orange"]', 'Pressure fault comments', 'TRUE'],
    ['Q_FE_006', 'FE', 6, 'Is the safety seal and/or pin intact?', 'choice', '["Yes","No","N/A (Auto)"]', 'TRUE', 'TRUE', '["No"]', '["No"]', 'Seal / pin issue comments', 'TRUE'],
    ['Q_FE_007', 'FE', 7, 'Is the unit accessible, visible & properly mounted?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["No"]', 'Access / mounting comments', 'TRUE'],
    ['Q_FE_008', 'FE', 8, 'Is there any physical damage (cylinder/hose/nozzle/bulb)?', 'yes_no', '["Yes","No"]', 'TRUE', 'TRUE', '["Yes"]', '["Yes"]', 'Describe physical damage', 'TRUE'],
    ['Q_FE_009', 'FE', 9, 'Next Maintenance Date', 'date', '[]', 'TRUE', 'FALSE', '[]', '[]', '', 'TRUE'],
    ['Q_SD_001', 'SD', 1, 'Is the asset tag available and identical?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["No"]', 'Describe tag issue', 'TRUE'],
    ['Q_SD_002', 'SD', 2, 'After testing, is it working well?', 'yes_no', '["Yes","No"]', 'TRUE', 'TRUE', '["No"]', '["No"]', 'Describe test failure', 'TRUE'],
    ['Q_SD_003', 'SD', 3, 'Is power LED normal & sensor clean (no dust)?', 'yes_no', '["Yes","No"]', 'TRUE', 'TRUE', '["No"]', '["No"]', 'Power / sensor comments', 'TRUE'],
    ['Q_SD_004', 'SD', 4, 'Is there any physical damage?', 'yes_no', '["Yes","No"]', 'TRUE', 'TRUE', '["Yes"]', '["Yes"]', 'Describe physical damage', 'TRUE'],
    ['Q_SD_005', 'SD', 5, 'Any new places suggested?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["Yes"]', 'Specify suggested location & reason', 'TRUE'],
    ['Q_AL_001', 'AL', 1, 'Alarm Unit Sub-Type', 'choice', '["External Alarm Unit","Early Warning Siren","Strobe & Horn","Manual Call Point","Control Panel (FACP)","Others"]', 'TRUE', 'FALSE', '[]', '["Others"]', 'Specify alarm type', 'TRUE'],
    ['Q_AL_002', 'AL', 2, 'Is the asset tag available and identical?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["No"]', 'Describe tag issue', 'TRUE'],
    ['Q_AL_003', 'AL', 3, 'Is primary power & backup battery working (no fault)?', 'yes_no', '["Yes","No"]', 'TRUE', 'TRUE', '["No"]', '["No"]', 'Power / battery comments', 'TRUE'],
    ['Q_AL_004', 'AL', 4, 'After test, is sound audible & visual alert clear?', 'yes_no', '["Yes","No"]', 'TRUE', 'TRUE', '["No"]', '["No"]', 'Audible / visual test failure details', 'TRUE'],
    ['Q_AL_005', 'AL', 5, 'Is the unit accessible, unobstructed & intact?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["No"]', 'Access comments', 'TRUE'],
    ['Q_AL_006', 'AL', 6, 'Is there any physical/weather damage or exposed wiring?', 'yes_no', '["Yes","No"]', 'TRUE', 'TRUE', '["Yes"]', '["Yes"]', 'Describe damage / wiring issue', 'TRUE'],
    ['Q_AL_007', 'AL', 7, 'Next Maintenance / Battery Check Date', 'date', '[]', 'FALSE', 'FALSE', '[]', '[]', '', 'TRUE'],
    ['Q_AL_008', 'AL', 8, 'Any new coverage areas suggested?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["Yes"]', 'Specify suggested area & reason', 'TRUE'],
    ['Q_CC_001', 'CC', 1, 'Camera / Recorder Sub-Type', 'choice', '["Outdoor Bullet","Indoor Dome","PTZ Camera","NVR / DVR Recorder","Others"]', 'TRUE', 'FALSE', '[]', '["Others"]', 'Specify unit type', 'TRUE'],
    ['Q_CC_002', 'CC', 2, 'Is the asset tag available and identical?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["No"]', 'Describe tag issue', 'TRUE'],
    ['Q_CC_003', 'CC', 3, 'Is the camera online with clear live feed (NVR / Hik-Connect)?', 'yes_no', '["Yes","No"]', 'TRUE', 'TRUE', '["No"]', '["No"]', 'Live feed / connectivity comments', 'TRUE'],
    ['Q_CC_004', 'CC', 4, 'Is viewing angle correct, lens clean & unobstructed?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["No"]', 'Angle / obstruction comments', 'TRUE'],
    ['Q_CC_005', 'CC', 5, 'Is Night Vision (IR) functioning properly?', 'choice', '["Yes","No","N/A"]', 'TRUE', 'TRUE', '["No"]', '["No"]', 'Night vision issue comments', 'TRUE'],
    ['Q_CC_006', 'CC', 6, 'Storage Unit Type', 'choice', '["NVR Internal HDD","DVR Internal HDD","SSD","MicroSD Card","Cloud / NAS","N/A (Camera Only)","Other"]', 'TRUE', 'FALSE', '[]', '["Other"]', 'Specify storage type', 'TRUE'],
    ['Q_CC_007', 'CC', 7, 'Storage Capacity', 'choice', '["64 GB","128 GB","256 GB","1 TB","2 TB","4 TB","6 TB","8 TB","N/A","Other"]', 'TRUE', 'FALSE', '[]', '["Other"]', 'Specify storage capacity', 'TRUE'],
    ['Q_CC_008', 'CC', 8, 'Is the storage unit healthy & recording with no errors?', 'choice', '["Yes","No","N/A"]', 'TRUE', 'TRUE', '["No"]', '["No"]', 'Describe storage / recording issue', 'TRUE'],
    ['Q_CC_009', 'CC', 9, 'Is date/time accurately synced on recordings?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["No"]', 'Time sync comments', 'TRUE'],
    ['Q_CC_010', 'CC', 10, 'Is power supply / solar / UPS & cabling intact without damage?', 'yes_no', '["Yes","No"]', 'TRUE', 'TRUE', '["No"]', '["No"]', 'Describe power / cabling issue', 'TRUE'],
    ['Q_CC_011', 'CC', 11, 'Any new suggested places for cameras?', 'yes_no', '["Yes","No"]', 'TRUE', 'FALSE', '[]', '["Yes"]', 'Specify suggested camera location & blind spot', 'TRUE']
  ];
  sh.getRange(1, 1, rows.length, 12).setValues(rows);
  styleHeaderRow_(sh, 12);
}

function initMapLayersSheet_(ss) {
  if (ss.getSheetByName(SHEETS.SYS_MAP)) return;
  var sh = ss.insertSheet(SHEETS.SYS_MAP);
  sh.getRange(1, 1, 1, 8).setValues([['Layer_ID', 'Layer_Type', 'Name', 'Color', 'GeoJSON_Text', 'Notes', 'Updated_By', 'Updated_At']]);
  styleHeaderRow_(sh, 8);
}

function initAuditSheet_(ss) {
  if (ss.getSheetByName(SHEETS.SYS_AUDIT)) return;
  var sh = ss.insertSheet(SHEETS.SYS_AUDIT);
  sh.getRange(1, 1, 1, 6).setValues([['Timestamp', 'Username', 'Role', 'Action', 'Target', 'Details']]);
  styleHeaderRow_(sh, 6);
  sh.setColumnWidths(1, 6, 160);
  sh.setColumnWidth(6, 320);
}

function initAssetsSheet_(ss) {
  if (ss.getSheetByName(SHEETS.ASSETS)) return;
  var sh = ss.insertSheet(SHEETS.ASSETS);
  sh.getRange(1, 1, 1, ASSET_HEADERS.length).setValues([ASSET_HEADERS]);
  styleHeaderRow_(sh, ASSET_HEADERS.length);
  sh.setFrozenRows(1); sh.setFrozenColumns(2);

  var seed = [
    ['SOS-GZ-AL-001', 'AL', 'External Alarm Unit', 'Between Caravan #6 & Caravan #7', 'Outdoor'],
    ['SOS-GZ-AL-002', 'AL', 'External Alarm Unit', 'Between Caravan #3 & Caravan #4', 'Outdoor'],
    ['SOS-GZ-AL-003', 'AL', 'External Alarm Unit', 'Between Caravan #1 & Caravan #2', 'Outdoor'],
    ['SOS-GZ-AL-004', 'AL', 'External Alarm Unit', 'UNICEF Staff Area', 'Outdoor'],
    ['SOS-GZ-AL-005', 'AL', 'External Alarm Unit', 'Generators Area', 'Outdoor'],
    ['SOS-GZ-AL-006', 'AL', 'External Alarm Unit', 'Village Courtyard (Between Staff Area & Activity Tents)', 'Outdoor'],
    ['SOS-GZ-AL-007', 'AL', 'External Alarm Unit', 'Building A - First Floor', '1st Floor'],
    ['SOS-GZ-AL-008', 'AL', 'External Alarm Unit', 'Building A - Second Floor', '2nd Floor'],
    ['SOS-GZ-AL-009', 'AL', 'External Alarm Unit', 'Building A - Procurement Room', 'Ground Floor'],
    ['SOS-GZ-AL-010', 'AL', 'External Alarm Unit', 'Main Entrance - Security Post', 'Outdoor'],
    ['SOS-GZ-SD-001', 'SD', 'Standalone Smoke Detector', 'Caravan #2', 'Ground'],
    ['SOS-GZ-SD-002', 'SD', 'Standalone Smoke Detector', 'Caravan #1', 'Ground'],
    ['SOS-GZ-SD-003', 'SD', 'Standalone Smoke Detector', 'Caravan #3', 'Ground'],
    ['SOS-GZ-SD-004', 'SD', 'Standalone Smoke Detector', 'Caravan #4', 'Ground'],
    ['SOS-GZ-SD-005', 'SD', 'Standalone Smoke Detector', 'Caravan #5', 'Ground'],
    ['SOS-GZ-SD-006', 'SD', 'Standalone Smoke Detector', 'Caravan #6', 'Ground'],
    ['SOS-GZ-SD-007', 'SD', 'Standalone Smoke Detector', 'Caravan #7', 'Ground'],
    ['SOS-GZ-SD-008', 'SD', 'Standalone Smoke Detector', 'Tent #8 (Caregiver Tent)', 'Ground'],
    ['SOS-GZ-SD-009', 'SD', 'Standalone Smoke Detector', "Aunts' Tent", 'Ground'],
    ['SOS-GZ-SD-010', 'SD', 'Standalone Smoke Detector', 'Building A - Second Floor', '2nd Floor'],
    ['SOS-GZ-FE-001', 'FE', 'CO2 (Auto)', 'Building A - Ground Floor (Electric Control Room & Small Store)', 'Ground Floor'],
    ['SOS-GZ-FE-002', 'FE', 'Powder (Auto)', 'Generators Area', 'Outdoor'],
    ['SOS-GZ-FE-003', 'FE', 'Powder (Auto)', 'Generators Area', 'Outdoor'],
    ['SOS-GZ-FE-004', 'FE', 'Powder (Auto)', 'Fuel Storage Area', 'Outdoor'],
    ['SOS-GZ-FE-005', 'FE', 'Powder (Auto)', 'Fuel Storage Area', 'Outdoor'],
    ['SOS-GZ-FE-006', 'FE', 'Powder (Manual)', 'Between Caravan #3 & Caravan #4', 'Outdoor'],
    ['SOS-GZ-FE-007', 'FE', 'Powder (Manual)', 'Between Caravan #1 & Caravan #2', 'Outdoor'],
    ['SOS-GZ-FE-008', 'FE', 'Powder (Manual)', 'Between Caravan #6 & Caravan #7', 'Outdoor'],
    ['SOS-GZ-FE-009', 'FE', 'Powder (Manual)', 'Between Caravan #4 & Caravan #5', 'Outdoor'],
    ['SOS-GZ-FE-010', 'FE', 'Powder (Manual)', 'UNICEF Staff Area', 'Outdoor'],
    ['SOS-GZ-FE-011', 'FE', 'Powder (Manual)', "Between Tent #8 & Aunts' Tent", 'Outdoor'],
    ['SOS-GZ-FE-012', 'FE', 'Powder (Manual)', 'Village Courtyard (Front of Building A)', 'Outdoor'],
    ['SOS-GZ-FE-013', 'FE', 'Powder (Manual)', 'Ground Warehouse 1', 'Ground'],
    ['SOS-GZ-FE-014', 'FE', 'Powder (Manual)', 'Pool / Al-Baraka Warehouse', 'Ground'],
    ['SOS-GZ-FE-015', 'FE', 'Powder (Manual)', 'Main Entrance - Security Post', 'Outdoor'],
    ['SOS-GZ-FE-016', 'FE', 'CO2 (Manual)', 'Building A - Ground Floor', 'Ground Floor'],
    ['SOS-GZ-FE-017', 'FE', 'CO2 (Manual)', 'Building A - First Floor', '1st Floor'],
    ['SOS-GZ-FE-018', 'FE', 'CO2 (Manual)', 'Building A - Second Floor', '2nd Floor'],
    ['SOS-GZ-FE-019', 'FE', 'CO2 (Manual)', 'Building A - Procurement Room', 'Ground Floor']
  ];

  var unitNotes = {
    'SOS-GZ-FE-002': 'Above Generators (Unit 1 of 2)',
    'SOS-GZ-FE-003': 'Above Generators (Unit 2 of 2)',
    'SOS-GZ-FE-004': 'Above Fuel Tanks (Unit 1 of 2)',
    'SOS-GZ-FE-005': 'Above Fuel Tanks (Unit 2 of 2)'
  };

  var rows = [];
  for (var i = 0; i < seed.length; i++) {
    var rNum = i + 2;
    rows.push([
      seed[i][0], seed[i][1], seed[i][2], seed[i][3], seed[i][4], 'TBD', '', '', '',
      '=IF(ISNUMBER(H' + rNum + '),H' + rNum + '-TODAY(),"")', '', 'PENDING', 0, 0,
      '=IF(M' + rNum + '=0,"N/A",ROUND(N' + rNum + '/M' + rNum + '*100,1))', '', '', '', '',
      '=IF(AND(ISNUMBER(Q' + rNum + '),ISNUMBER(R' + rNum + ')),HYPERLINK("https://www.google.com/maps?q="&Q' + rNum + '&","&R' + rNum + ',"Open Map"),"")',
      'ACTIVE', unitNotes[seed[i][0]] || ''
    ]);
  }
  sh.getRange(2, 1, rows.length, ASSET_HEADERS.length).setValues(rows);
  for (var k = 0; k < rows.length; k++) formatAssetRow_(sh, k + 2);

  var statusRange = sh.getRange('L2:L500');
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('PASS').setBackground('#d4edda').setFontColor('#155724').setBold(true).setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('FAIL').setBackground('#f8d7da').setFontColor('#721c24').setBold(true).setRanges([statusRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('PENDING').setBackground('#e2e8f0').setFontColor('#475569').setRanges([statusRange]).build()
  ]);
  sh.setColumnWidth(1, 145); sh.setColumnWidth(3, 185); sh.setColumnWidth(4, 290); sh.setColumnWidth(22, 220);
}

function initCategoryInspectionSheets_(ss) {
  var categories = readCategories_(ss);
  var allQuestions = readQuestions_(ss);
  for (var i = 0; i < categories.length; i++) {
    var cat = categories[i];
    var sh = ss.getSheetByName(cat.sheetName) || createInspectionSheet_(ss, cat.sheetName);
    ensureInspectionColumns_(sh, allQuestions.filter(function (q) { return q.category === cat.code; }));
  }
}

function createInspectionSheet_(ss, sheetName) {
  var sh = ss.insertSheet(sheetName);
  sh.getRange(1, 1, 1, INSP_CORE_HEADERS.length).setValues([INSP_CORE_HEADERS]);
  styleHeaderRow_(sh, INSP_CORE_HEADERS.length);
  sh.setFrozenRows(1); sh.setFrozenColumns(5);
  sh.setColumnWidth(1, 190); sh.setColumnWidth(4, 220); sh.setColumnWidth(5, 145); sh.setColumnWidth(6, 250); sh.setColumnWidth(11, 220);
  return sh;
}

function ensureInspectionColumns_(inspSh, catQuestions) {
  var lastCol = Math.max(inspSh.getLastColumn(), INSP_CORE_HEADERS.length);
  var headers = inspSh.getRange(1, 1, 1, lastCol).getValues()[0];
  var idToCol = {};
  for (var c = INSP_CORE_HEADERS.length; c < headers.length; c++) {
    var m = String(headers[c] || '').match(/^\[([^\]]+)\]/);
    if (m) idToCol[m[1]] = c + 1;
  }
  for (var i = 0; i < catQuestions.length; i++) {
    var q = catQuestions[i];
    var expectedHeader = '[' + q.id + '] ' + q.label;
    if (idToCol[q.id]) {
      var existingCol = idToCol[q.id];
      if (String(headers[existingCol - 1]) !== expectedHeader) inspSh.getRange(1, existingCol).setValue(expectedHeader);
    } else {
      lastCol++;
      inspSh.getRange(1, lastCol).setValue(expectedHeader).setBackground('#0b2545').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
      inspSh.setColumnWidth(lastCol, 180);
      idToCol[q.id] = lastCol;
    }
  }
  return idToCol;
}

function initMonthlyMatrix_(ss) {
  if (ss.getSheetByName(SHEETS.MATRIX)) return;
  var sh = ss.insertSheet(SHEETS.MATRIX);
  var headers = ['Asset_Tag', 'Category', 'Location'].concat(MONTH_LABELS).concat(['Inspected_Months', 'Passed_Months', 'Compliance_%']);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  styleHeaderRow_(sh, headers.length);
  sh.setFrozenRows(1); sh.setFrozenColumns(3);

  var assets = readAssets_(ss);
  var rows = [];
  for (var i = 0; i < assets.length; i++) {
    var rNum = i + 2;
    var row = [assets[i].assetTag, assets[i].category, assets[i].location];
    for (var m = 0; m < 12; m++) row.push('');
    row.push('=COUNTIF(D' + rNum + ':O' + rNum + ',"PASS")+COUNTIF(D' + rNum + ':O' + rNum + ',"FAIL")');
    row.push('=COUNTIF(D' + rNum + ':O' + rNum + ',"PASS")');
    row.push('=IF(P' + rNum + '=0,"N/A",ROUND(Q' + rNum + '/P' + rNum + '*100,1))');
    rows.push(row);
  }
  if (rows.length > 0) sh.getRange(2, 1, rows.length, headers.length).setValues(rows);

  var matrixRange = sh.getRange('D2:O500');
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('PASS').setBackground('#d4edda').setFontColor('#155724').setBold(true).setRanges([matrixRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('FAIL').setBackground('#f8d7da').setFontColor('#721c24').setBold(true).setRanges([matrixRange]).build()
  ]);
  sh.setColumnWidth(1, 145); sh.setColumnWidth(3, 270);
  for (var c = 4; c <= 15; c++) sh.setColumnWidth(c, 68);
}

function rebuildExecutiveDashboard_(ss) {
  var sh = ss.getSheetByName(SHEETS.DASHBOARD) || ss.insertSheet(SHEETS.DASHBOARD);
  sh.clear();
  var config = readConfigMap_(ss);
  var categories = readCategories_(ss);

  sh.getRange('A1:G1').merge().setValue((config.APP_TITLE || 'A-Tracker') + ' — EXECUTIVE SECURITY ASSETS DASHBOARD')
    .setBackground('#0f172a').setFontColor('#00f0ff').setFontSize(15).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 36);
  sh.getRange('A2:G2').merge().setValue((config.ORG_NAME || "SOS Children's Villages Palestine") + ' | ' + (config.SITE_NAME || 'Gaza Village'))
    .setBackground('#1e293b').setFontColor('#e2e8f0').setFontSize(10).setHorizontalAlignment('center');

  var kpiHeaders = [['Total Active Assets', 'Passed (Latest)', 'Failed / Action Needed', 'Pending First Check', 'Pure Compliance %', 'Expiring <= 30 Days', 'GPS Pinned Units']];
  var kpiFormulas = [[
    '=COUNTIF(\'02_Master_Asset_Register\'!U2:U500,"ACTIVE")',
    '=COUNTIFS(\'02_Master_Asset_Register\'!U2:U500,"ACTIVE",\'02_Master_Asset_Register\'!L2:L500,"PASS")',
    '=COUNTIFS(\'02_Master_Asset_Register\'!U2:U500,"ACTIVE",\'02_Master_Asset_Register\'!L2:L500,"FAIL")',
    '=COUNTIFS(\'02_Master_Asset_Register\'!U2:U500,"ACTIVE",\'02_Master_Asset_Register\'!L2:L500,"PENDING")',
    '=IFERROR(ROUND(B5/(B5+C5)*100,1),0)',
    '=COUNTIFS(\'02_Master_Asset_Register\'!U2:U500,"ACTIVE",\'02_Master_Asset_Register\'!J2:J500,"<=30")',
    '=COUNTIFS(\'02_Master_Asset_Register\'!U2:U500,"ACTIVE",\'02_Master_Asset_Register\'!Q2:Q500,"<>")'
  ]];
  sh.getRange('A4:G4').setValues(kpiHeaders).setBackground('#0b2545').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange('A5:G5').setFormulas(kpiFormulas).setBackground('#f8fafc').setFontSize(14).setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange('B5').setFontColor('#15803d'); sh.getRange('C5').setFontColor('#b91c1c');
  sh.getRange('E5').setNumberFormat('0.0"%"').setFontColor('#005691'); sh.setRowHeight(5, 30);

  sh.getRange('A7:G7').merge().setValue('COMPLIANCE BREAKDOWN BY ASSET CATEGORY').setBackground('#1e293b').setFontColor('#39ff14').setFontWeight('bold');
  sh.getRange('A8:G8').setValues([['Code', 'Asset Category', 'Total Active', 'Passed', 'Failed', 'Pending', 'Pure Compliance %']])
    .setBackground('#0b2545').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');

  var startRow = 9;
  for (var i = 0; i < categories.length; i++) {
    var r = startRow + i;
    sh.getRange(r, 1, 1, 7).setValues([[
      categories[i].code, categories[i].name,
      '=COUNTIFS(\'02_Master_Asset_Register\'!$U$2:$U$500,"ACTIVE",\'02_Master_Asset_Register\'!$B$2:$B$500,A' + r + ')',
      '=COUNTIFS(\'02_Master_Asset_Register\'!$U$2:$U$500,"ACTIVE",\'02_Master_Asset_Register\'!$B$2:$B$500,A' + r + ',\'02_Master_Asset_Register\'!$L$2:$L$500,"PASS")',
      '=COUNTIFS(\'02_Master_Asset_Register\'!$U$2:$U$500,"ACTIVE",\'02_Master_Asset_Register\'!$B$2:$B$500,A' + r + ',\'02_Master_Asset_Register\'!$L$2:$L$500,"FAIL")',
      '=COUNTIFS(\'02_Master_Asset_Register\'!$U$2:$U$500,"ACTIVE",\'02_Master_Asset_Register\'!$B$2:$B$500,A' + r + ',\'02_Master_Asset_Register\'!$L$2:$L$500,"PENDING")',
      '=IFERROR(ROUND(D' + r + '/(D' + r + '+E' + r + ')*100,1),0)'
    ]]);
    sh.getRange(r, 3, 1, 5).setHorizontalAlignment('center');
    sh.getRange(r, 7).setNumberFormat('0.0"%"').setFontWeight('bold');
  }

  var ftrRow = startRow + categories.length + 2;
  sh.getRange(ftrRow, 1, 1, 7).merge().setValue(config.FOOTER_TEXT || 'Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026')
    .setBackground('#0f172a').setFontColor('#94a3b8').setFontStyle('italic').setHorizontalAlignment('center');
  sh.setColumnWidth(1, 130); sh.setColumnWidth(2, 230);
  for (var col = 3; col <= 7; col++) sh.setColumnWidth(col, 140);
}

/* ============================ HELPER UTILITIES ============================ */

function getMasterSS_() {
  var id = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.DB_SHEET_ID);
  if (!id) throw new Error('System not initialized. Run initSystem() in Apps Script first.');
  return SpreadsheetApp.openById(id);
}

function getOrCreateFolder_(parentFolder, name, propKey) {
  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty(propKey);
  if (savedId) { try { return DriveApp.getFolderById(savedId); } catch (e) {} }
  var folder = getOrCreateChildFolder_(parentFolder, name);
  props.setProperty(propKey, folder.getId());
  return folder;
}

function getOrCreateChildFolder_(parentFolder, name) {
  var iter = parentFolder.getFoldersByName(name);
  return iter.hasNext() ? iter.next() : parentFolder.createFolder(name);
}

function getOrCreateMasterSpreadsheet_(dbFolder) {
  var props = PropertiesService.getScriptProperties();
  var savedId = props.getProperty(PROP_KEYS.DB_SHEET_ID);
  if (savedId) { try { return SpreadsheetApp.openById(savedId); } catch (e) {} }
  var iter = dbFolder.getFilesByName(MASTER_DB_NAME);
  if (iter.hasNext()) {
    var existing = iter.next();
    props.setProperty(PROP_KEYS.DB_SHEET_ID, existing.getId());
    return SpreadsheetApp.openById(existing.getId());
  }
  var ss = SpreadsheetApp.create(MASTER_DB_NAME);
  DriveApp.getFileById(ss.getId()).moveTo(dbFolder);
  props.setProperty(PROP_KEYS.DB_SHEET_ID, ss.getId());
  return ss;
}

function readConfigMap_(ss) {
  var data = ss.getSheetByName(SHEETS.SYS_CONFIG).getDataRange().getValues();
  var map = {};
  for (var r = 1; r < data.length; r++) map[String(data[r][0]).trim()] = String(data[r][1]);
  return map;
}

function readCategories_(ss) {
  var data = ss.getSheetByName(SHEETS.SYS_SEQ).getDataRange().getValues();
  var list = [];
  for (var r = 1; r < data.length; r++) {
    list.push({
      code: String(data[r][0]).trim(), name: String(data[r][1]).trim(), icon: String(data[r][2]).trim(),
      color: String(data[r][3]).trim(), nextNumber: Number(data[r][4]) || 1,
      sheetName: String(data[r][5]).trim(), active: String(data[r][6]).toUpperCase() !== 'FALSE'
    });
  }
  return list;
}

function findCategory_(ss, code) {
  var list = readCategories_(ss);
  for (var i = 0; i < list.length; i++) if (list[i].code === code) return list[i];
  return null;
}

function readLocations_(ss) {
  var data = ss.getSheetByName(SHEETS.SYS_LOCS).getDataRange().getValues();
  var list = [];
  for (var r = 1; r < data.length; r++) {
    list.push({ id: String(data[r][0]).trim(), name: String(data[r][1]).trim(), zone: String(data[r][2]).trim(), floor: String(data[r][3]).trim(), active: String(data[r][4]).toUpperCase() !== 'FALSE' });
  }
  return list;
}

function readQuestions_(ss) {
  var data = ss.getSheetByName(SHEETS.SYS_QUEST).getDataRange().getValues();
  var list = [];
  for (var r = 1; r < data.length; r++) {
    list.push({
      id: String(data[r][0]).trim(), category: String(data[r][1]).trim(), order: Number(data[r][2]) || r,
      label: String(data[r][3]).trim(), fieldType: String(data[r][4]).trim(), options: safeJsonParse_(data[r][5], []),
      required: String(data[r][6]).toUpperCase() !== 'FALSE', isCritical: String(data[r][7]).toUpperCase() === 'TRUE',
      failValues: safeJsonParse_(data[r][8], []), condTrigger: safeJsonParse_(data[r][9], []),
      condLabel: String(data[r][10]).trim(), active: String(data[r][11]).toUpperCase() !== 'FALSE'
    });
  }
  list.sort(function (a, b) { return a.order - b.order; });
  return list;
}

function readAssets_(ss) {
  var sh = ss.getSheetByName(SHEETS.ASSETS);
  if (!sh || sh.getLastRow() <= 1) return [];
  var data = sh.getDataRange().getValues();
  var formulas = sh.getRange(1, 16, data.length, 1).getFormulas();
  var tz = Session.getScriptTimeZone();
  var list = [];
  for (var r = 1; r < data.length; r++) {
    list.push({
      assetTag: String(data[r][0]).trim(), category: String(data[r][1]).trim(), subType: String(data[r][2]).trim(),
      location: String(data[r][3]).trim(), floor: String(data[r][4]).trim(), sizeSpecs: String(data[r][5]).trim(),
      installDate: formatCellValue_(data[r][6], tz), expirationDate: formatCellValue_(data[r][7], tz),
      nextMaintenance: formatCellValue_(data[r][8], tz), daysToExpiry: data[r][9] === '' ? '' : Number(data[r][9]),
      lastInspectionDate: formatCellValue_(data[r][10], tz), lastStatus: String(data[r][11]).trim() || 'PENDING',
      totalInspections: Number(data[r][12]) || 0, passedInspections: Number(data[r][13]) || 0,
      compliancePct: data[r][14] === 'N/A' || data[r][14] === '' ? null : Number(data[r][14]),
      lastPhotoUrl: extractHyperlinkUrl_(formulas[r][0], data[r][15]),
      latitude: data[r][16] === '' ? '' : Number(data[r][16]), longitude: data[r][17] === '' ? '' : Number(data[r][17]),
      gpsAccuracy: String(data[r][18] || ''), activeStatus: String(data[r][20] || 'ACTIVE').trim(), notes: String(data[r][21] || '').trim()
    });
  }
  return list;
}

function readMapLayers_(ss) {
  var sh = ss.getSheetByName(SHEETS.SYS_MAP);
  if (!sh || sh.getLastRow() <= 1) return [];
  var data = sh.getDataRange().getValues();
  var tz = Session.getScriptTimeZone();
  var list = [];
  for (var r = 1; r < data.length; r++) {
    list.push({
      id: String(data[r][0]), layerType: String(data[r][1]), name: String(data[r][2]), color: String(data[r][3]),
      geoJson: safeJsonParse_(data[r][4], null), notes: String(data[r][5]), updatedBy: String(data[r][6]), updatedAt: formatCellValue_(data[r][7], tz)
    });
  }
  return list;
}

function readMonthlyMatrixSummary_(ss) {
  var sh = ss.getSheetByName(SHEETS.MATRIX);
  if (!sh || sh.getLastRow() <= 1) return {};
  var data = sh.getDataRange().getValues();
  var map = {};
  for (var r = 1; r < data.length; r++) {
    var tag = String(data[r][0]).trim();
    if (!tag) continue;
    var months = {};
    for (var m = 0; m < 12; m++) if (data[r][3 + m]) months[MONTH_LABELS[m]] = String(data[r][3 + m]);
    map[tag] = months;
  }
  return map;
}

function findAssetRow_(assetSh, tag) {
  var lastRow = assetSh.getLastRow();
  if (lastRow <= 1) return -1;
  var vals = assetSh.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) if (String(vals[i][0]).trim().toUpperCase() === tag) return i + 2;
  return -1;
}

function appendAssetToMatrix_(ss, tag, category, location) {
  var sh = ss.getSheetByName(SHEETS.MATRIX);
  if (!sh) return;
  var rNum = sh.getLastRow() + 1;
  var row = [tag, category, location, '', '', '', '', '', '', '', '', '', '', '', '',
    '=COUNTIF(D' + rNum + ':O' + rNum + ',"PASS")+COUNTIF(D' + rNum + ':O' + rNum + ',"FAIL")',
    '=COUNTIF(D' + rNum + ':O' + rNum + ',"PASS")',
    '=IF(P' + rNum + '=0,"N/A",ROUND(Q' + rNum + '/P' + rNum + '*100,1))'
  ];
  sh.getRange(rNum, 1, 1, row.length).setValues([row]);
}

function updateMatrixAssetLocation_(ss, tag, newLocation) {
  var sh = ss.getSheetByName(SHEETS.MATRIX);
  if (!sh || sh.getLastRow() <= 1) return;
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim().toUpperCase() === tag) { sh.getRange(i + 2, 3).setValue(newLocation); return; }
  }
}

function updateMonthlyMatrixCell_(ss, tag, monthKey, status) {
  var sh = ss.getSheetByName(SHEETS.MATRIX);
  if (!sh || sh.getLastRow() <= 1) return;
  var monthNum = parseInt(String(monthKey).split('-')[1], 10);
  if (!monthNum || monthNum < 1 || monthNum > 12) return;
  var col = 3 + monthNum;
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim().toUpperCase() === tag) { sh.getRange(i + 2, col).setValue(status); return; }
  }
}

function extractHyperlinkUrl_(formulaStr, rawVal) {
  var m = String(formulaStr || '').match(/HYPERLINK\("([^"]+)"/i);
  if (m) return m[1];
  var v = String(rawVal || '').trim();
  return v.indexOf('http') === 0 ? v : '';
}

function styleHeaderRow_(sh, numCols) {
  sh.getRange(1, 1, 1, numCols).setBackground('#0f172a').setFontColor('#00f0ff').setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);
  sh.setRowHeight(1, 28);
}

function formatAssetRow_(sh, row) {
  sh.getRange(row, 7, 1, 3).setNumberFormat('yyyy-mm-dd');
  sh.getRange(row, 11).setNumberFormat('yyyy-mm-dd');
  sh.getRange(row, 17, 1, 2).setNumberFormat('0.000000');
}

function logAudit_(ss, username, role, action, target, details) {
  var sh = ss.getSheetByName(SHEETS.SYS_AUDIT);
  if (!sh) return;
  sh.appendRow([new Date(), username, role, action, target, String(details || '')]);
  sh.getRange(sh.getLastRow(), 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
}

function parseIsoDate_(val) {
  if (!val) return '';
  if (val instanceof Date) return val;
  var m = String(val).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : '';
}

function parseCoord_(val) {
  if (val === '' || val === null || val === undefined) return '';
  var n = Number(val);
  return isNaN(n) ? '' : Math.round(n * 1000000) / 1000000;
}

function formatCellValue_(val, tz, pattern) {
  if (val === '' || val === null || val === undefined) return '';
  return val instanceof Date ? Utilities.formatDate(val, tz, pattern || 'yyyy-MM-dd') : String(val);
}

function padNumber_(num, size) {
  var s = String(num);
  while (s.length < size) s = '0' + s;
  return s;
}

function safeJsonParse_(str, fallback) {
  try { return str ? JSON.parse(String(str)) : fallback; } catch (e) { return fallback; }
}

function escHtml_(str) {
  return String(str || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
