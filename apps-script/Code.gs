// ── Seller Guardian Performance Tracker — Google Apps Script ──────────
// Deploy: Extensions > Apps Script > Deploy > New Deployment > Web App
// Execute as: Me | Who has access: Anyone in your organisation

var SHEET_NAME     = 'RAW';
var INSCOPE_FILTER = 'Part of pickup problem';
var LAST_ROW_SEEN = 0;
var HUB_CONFIG_SEEN = null;
var HUBS_SHEET_NAME = 'HUBS';   // optional tab: hub name | city | inscope Yes/No | reduction target %
var SPREADSHEET_ID = '1elO5ICVOZ4aWhbvnJeliPpwoV20wnJdfjxZvQZKk3i0';

var HUB_ORDER = ["AgraHub_AGR_PL", "AgraTempHub_AGR_PL", "ERAgraOPH_AGR_PL", "ERAgraophhub_agr_pl", "SFXAgraOPH_AGR_PL", "SikandraNH2Hub_AGR_PL", "SRCVAgraHub_AGR_OPH_PL", "Alipur_DEL_PL", "AshokviharHub_DEL_PL", "BadshahpurHub_DEL_PL", "BallabhgarhHub_Del_PL", "BandelHub_BND_PL", "BawanaHub_DEL_PL", "BhiwaniHub_DEL_PL", "BijwasanHub_DEL_PL", "Britania_DEL_PL", "BudhViharHub_DEL_PL", "BurariHub_DEL_PL", "ChanakyapuriHub_DEL_PL", "Chhatarpur_DEL_PL", "DasnaHub_DEL_PL", "FaridabadHub_DEL_PL", "GandhinagarHub_DEL_PL", "GeetaColonyHub_DEL_PL", "GurgaonHub_DEL_PL", "IPextension_DEL_PL", "JasolaHub_DEL_PL", "Jhilmil_DEL_PL", "KanjhawalaHub_DEL_PL", "KarolbaghHub_DEL_PL", "LoniHub_DEL_PL", "MangolpuriHub_DEL_PL", "MangolpurisplitHub_DEL_PL", "Motibaghhub_DEL_PL", "MundkaHub_DEL_PL", "NajafgarhHub_DEL_PL", "NangloiMPHub_DEL_PL", "NehruPlaceHub_DEL_PL", "NewDelhiHub_DEL_PL", "NoidaHub_DEL_PL", "PaharganjHub_DEL_PL", "Peeragarhi_DEL_PL", "Phase3NoidaHub_DEL_PL", "Pitampurahub_DEL_PL", "PrahladPur_DEL_PL", "Ramaroadhub_DEL_PL", "RamaViharHub_DEL_PL", "RamaViharMPHub_DEL_PL", "RanibaghHub_DEL_PL", "Rohinihub_DEL_PL", "SahibabadHub_DEL_PL", "SangamviharHub_DEL_PL", "SantNagarHub_DEL_PL", "ShalimarGardenHub_DEL_PL", "SwaroopNagarHub_DEL_PL", "UdhyogNagarMPHub_DEL_PL", "UttamNagarHub_DEL_PL", "VasundharaHub_DEL_PL", "VikasNagarHub_DEL_PL", "WelcomeHub_DEL_PL", "YamunaViharHub_DEL_PL", "YashobhoomiHub_DEL_PL", "BhankrotaHub_JAI_PL", "ChoumuHub_JAI_PL", "HawamahalHub_JAI_PL", "JaipurGlaxihub_JAI_PL", "JaipurHub_JAI_PL", "Jhotawarahub_JAI_PL", "MalviyaNagarhub_JAI_PL", "NiwaruHub_JAI_PL", "ShyamnagarHub_JAI_PL", "SitapuraHub_JAI_PL", "VKIAHub_JAI_PL", "CABTJalandharOPH_JLR_PL", "JalandharSplitHub_JLR_PL", "JalandharSplitOPH_JLR_PL", "BuddhiViharHub_MRD_PL", "MoradabadHub_MRD_PL", "MoradabadTempHub_MRD_PL", "RajkotHub_RAJ_PL", "Rajkotsplithub_RAJ_PL", "AmroliHub_STV_PL", "DindoliHub_STV_PL", "kosadhub_stv_pl", "Motavarachahub_STV_PL", "motavarachhasplithub_stv_pl", "NavsariHub_STV_PL", "Punagam_stv_pl", "PunagamHub_STV_PL", "SachinHub_STV_PL", "SaniyaHub_STV_PL", "SaroliHub_STV_PL", "SaroliHubSplit_STV_PL", "singapurhub_stv_pl", "StationTempHub_STV_PL", "SuratHub_STV_PL", "SuratTempHub_STV", "UdhnaHub_STV_PL", "VarachhaHub_STV_PL", "Ved_stv_pl", "VedHub_STV_PL", "YogiChowkTempHub_STV_PL", "SFXAgraOPHhub_AGR_PL", "KamrejHub_STV_PL", "SaparOPH_IPH_PL", "VavdiOPH_IPH_PL", "MoradabadHubTempBBD26_MRD_PL", "KalwarroadHub_JAI_PL", "JagatpuraHub_JAI_PL"];

// Only incidents raised in this year are counted (incident id = IN + yy + mm + dd). Stops Dec 2025 rows adding into Dec 2026.
var TRACK_YY = '26';
var TRACK_YEARS = ['26', '27'];   // incident years kept: 2026 and 2027 (2027 months are named 'January 2027' etc.)
// Bump this string whenever Code.gs logic changes: the dashboard then rebuilds the stored copy automatically
var CODE_VERSION = '2026-12-30-a';
var MONTH_ORDER = ['January','February','March','April','May','June','July','August','September','October','November','December',
  'January 2027','February 2027','March 2027','April 2027','May 2027','June 2027','July 2027','August 2027','September 2027','October 2027','November 2027','December 2027'];

// ── Entry point ────────────────────────────────────────────────────────
function doGet(e) {
  try {
    // Normal page load: read the pre-calculated data (a few seconds).
    // ?refresh=1 (or no cache yet): calculate now from the RAW sheet (2-3 minutes) and store it.
    var force = !!(e && e.parameter && e.parameter.refresh === '1');
    var pkg = force ? null : loadCache_();
    var source = 'stored copy';
    if (!pkg) {
      source = 'calculated live';
      pkg = buildPackage_();
      try { saveCache_(pkg); }
      catch (err) { PropertiesService.getScriptProperties().setProperty('LAST_CACHE_ERROR', new Date().toISOString() + ' - ' + err.message); }
    }
    var html = HtmlService.createHtmlOutputFromFile('Index').getContent();
    var dataStr = JSON.stringify(pkg.data);
    html = html.replace('"GS_DATA_PLACEHOLDER"', function(){ return dataStr; });
    var cfgJs = pkg.hubCfg ? JSON.stringify(pkg.hubCfg.map(function(r){ return [r.hub, r.city, r.inscope, r.target]; })) : 'null';
    var inject = '<script>window.__GS_UPDATED__ = "' + pkg.updated + '"; window.__SHEET_LAST_ROW__ = ' + (pkg.lastRow || 0) + '; window.__GS_SOURCE__ = "' + source + '"; window.__HUB_CONFIG__ = ' + cfgJs + ';</script>';
    html = html.replace('</head>', function(){ return inject + '</head>'; });
    return HtmlService.createHtmlOutput(html)
      .setTitle('Seller Guardian Performance Tracker')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return HtmlService.createHtmlOutput(
      '<h2 style="color:red;font-family:Arial;padding:20px">Error: ' + err.message + '<br><pre>' + err.stack + '</pre></h2>'
    );
  }
}

// ── JSON API for the Vercel site ───────────────────────────────────────
// The Vercel site calls this through its /api/gs function, which adds the secret token.
// Setup: Project Settings > Script Properties > add API_TOKEN (same value as GS_API_TOKEN on Vercel).
// Then Deploy > New deployment > Web app | Execute as: Me | Who has access: Anyone.
var API_FUNCTIONS = {
  getData: apiGetData_,
  getIncidentDetails: getIncidentDetails,
  getSellerDownload: getSellerDownload,
  scanBlock: scanBlock,
  getRowsChunk: getRowsChunk,
  getVisits: getVisits,
  getDataFreshness: getDataFreshness,
  startAutoRefresh: startAutoRefresh,
  refreshVisitsNow: refreshVisitsNow
};
var API_GZIP_OVER = 200000;   // larger results are sent gzip+base64 to stay under Vercel's response size limit

function doPost(e) {
  try {
    var expected = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
    if (!expected) return apiJson_({ error: 'API_TOKEN is not set in Script Properties' });
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (typeof body.token !== 'string' || body.token !== expected) return apiJson_({ error: 'unauthorized' });
    var fn = API_FUNCTIONS.hasOwnProperty(body.fn) ? API_FUNCTIONS[body.fn] : null;
    if (!fn) return apiJson_({ error: 'unknown function' });
    var args = Array.isArray(body.args) ? body.args : [];
    var json = JSON.stringify(fn.apply(null, args));
    if (json === undefined) json = 'null';
    if (json.length > API_GZIP_OVER) {
      var gz = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(json, 'application/json', 'r.json')).getBytes());
      return apiJson_({ gz: gz });
    }
    return ContentService.createTextOutput('{"result":' + json + '}').setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return apiJson_({ error: String(err && err.message || err) });
  }
}

function apiJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Same data the dashboard page gets from doGet()
function apiGetData_() {
  var pkg = loadCache_();
  var source = 'stored copy';
  if (!pkg) {
    source = 'calculated live';
    pkg = buildPackage_();
    try { saveCache_(pkg); }
    catch (err) { PropertiesService.getScriptProperties().setProperty('LAST_CACHE_ERROR', new Date().toISOString() + ' - ' + err.message); }
  }
  return {
    data: pkg.data,
    hubCfg: pkg.hubCfg ? pkg.hubCfg.map(function(r){ return [r.hub, r.city, r.inscope, r.target]; }) : null,
    lastRow: pkg.lastRow || 0,
    updated: pkg.updated,
    source: source
  };
}

// ── Compute data matching DEFAULT_DATA structure ───────────────────────
function computeData() {
  var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);
  var hubCfg = loadHubConfig_(ss);          // hub list from the HUBS tab (falls back to the built-in list)
  HUB_CONFIG_SEEN = hubCfg;
  var HUB_LIST = hubCfg ? hubCfg.map(function(r){ return r.hub; }) : HUB_ORDER;
  if (!sheet) return {};

  var lastRow = sheet.getLastRow();
  LAST_ROW_SEEN = lastRow;
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) return {};

  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });
  function ci(name) { return headers.indexOf(name); }

  var COL_HUB      = ci('first_partner_queue_name');
  var COL_MONTH    = ci('Month2');
  var COL_WEEK     = ci('Week2');
  var COL_BUCKET   = ci('Bucket');
  var COL_SELLER   = ci('seller_id');
  var COL_INSCOPE  = ci('Inscope Issue Types');
  var COL_INCIDENT = ci('incident_id');

  if (COL_HUB === -1)   throw new Error('"first_partner_queue_name" not found.');
  if (COL_MONTH === -1) throw new Error('"Month2" not found.');

  if (COL_INSCOPE === -1) throw new Error('"Inscope Issue Types" column not found.');

  // Read ONLY the columns we need (one column at a time) instead of every column of every row.
  // The sheet has ~195k rows x 58 columns, so this is roughly 8x less data to load.
  var nRows = lastRow - 1;
  function colVals(idx) { return idx >= 0 ? readCol_(sheet, idx, 2, nRows) : null; }
  var vHub = colVals(COL_HUB), vMonth = colVals(COL_MONTH), vWeek = colVals(COL_WEEK),
      vBucket = colVals(COL_BUCKET), vSeller = colVals(COL_SELLER),
      vInscope = colVals(COL_INSCOPE), vInc = colVals(COL_INCIDENT);

  var rows = [];
  for (var i = 0; i < nRows; i++) {
    if (String(vInscope[i] || '').trim() !== INSCOPE_FILTER) continue;
    var hub = String(vHub[i] || '').trim();
    if (!hub) continue;
    var inc = vInc ? String(vInc[i] || '').trim() : '';
    var yyM = /^IN(\d{2})/.exec(inc);
    if (yyM && TRACK_YEARS.indexOf(yyM[1]) < 0) continue;
    rows.push({
      hub:         hub,
      month:       normMonth_(vMonth[i], inc),
      week:        vWeek ? Number(vWeek[i] || 0) : 0,
      bucket:      vBucket ? String(vBucket[i] || '').trim() : '',
      seller:      vSeller ? String(vSeller[i] || '').trim() : '',
      incident_id: inc,
      row:         i + 2
    });
  }

  if (rows.length === 0) throw new Error('No rows found. Check "Inscope Issue Types" = "Part of pickup problem". Total rows: ' + (allData.length-1));

  // Global seller map for cross-hub tracking
  var globalSelMap = {};
  rows.forEach(function(r) {
    if (!r.seller || !r.month) return;
    var k = r.month + '|' + r.seller;
    globalSelMap[k] = (globalSelMap[k]||0) + 1;
  });

  var out = {};

  HUB_LIST.forEach(function(hub) {
    var hr = rows.filter(function(r) { return r.hub === hub; });

    var inflow = {};
    MONTH_ORDER.forEach(function(m) {
      inflow[m] = hr.filter(function(r) { return r.month === m; }).length;
    });

    var monthly_weekly = {};
    MONTH_ORDER.forEach(function(m) {
      var wkMap = {};
      hr.filter(function(r) { return r.month === m; }).forEach(function(r) {
        if (r.week > 0) wkMap[String(r.week)] = (wkMap[String(r.week)]||0) + 1;
      });
      monthly_weekly[m] = wkMap;
    });

    var hubSelMap = {};
    hr.forEach(function(r) {
      if (!r.seller || !r.month) return;
      if (!hubSelMap[r.month]) hubSelMap[r.month] = {};
      hubSelMap[r.month][r.seller] = (hubSelMap[r.month][r.seller]||0) + 1;
    });

    var repeat_sellers = {};
    var monthly_sellers_data = {};
    MONTH_ORDER.forEach(function(m, i) {
      var sc = hubSelMap[m] || {};
      var reps = Object.keys(sc).filter(function(s) { return sc[s] > 2; });
      var counts = reps.map(function(s) { return sc[s]; });
      repeat_sellers[m] = reps.length;
      monthly_sellers_data[m] = {
        total: reps.length,
        gt5:   counts.filter(function(n) { return n >= 5; }).length,
        t34:   counts.filter(function(n) { return n >= 3 && n <= 4; }).length,
        t12:   Object.keys(sc).filter(function(s) { return sc[s] <= 2; }).length,
        tracking_next: {}
      };
      if (i + 1 < MONTH_ORDER.length) {
        var nextM = MONTH_ORDER[i+1];
        var returned = [];
        reps.forEach(function(seller) {
          var gk = nextM + '|' + seller;
          if (globalSelMap[gk]) returned.push(globalSelMap[gk]);
        });
        monthly_sellers_data[m].tracking_next = {
          total_returned: returned.length,
          gt5: returned.filter(function(n) { return n >= 5; }).length,
          t34: returned.filter(function(n) { return n >= 3 && n <= 4; }).length,
          t12: returned.filter(function(n) { return n >= 1 && n <= 2; }).length
        };
      }
    });

    var monthly_tat = {};
    var tat_breach_lists = {};
    var tat_unresolved_lists = {};
    MONTH_ORDER.forEach(function(m) {
      var mr = hr.filter(function(r) { return r.month === m; });
      var breachRows = mr.filter(function(r) { return r.bucket === 'Solved after 2 days'; });
      monthly_tat[m] = {
        total: mr.length,
        breach: breachRows.length,                                                                  // Solved after 2 days
        before: mr.filter(function(r) { return r.bucket === 'Solved before 2 days'; }).length,
        unresolved: mr.filter(function(r) { return r.bucket === 'Unresolved'; }).length
      };
      // Unresolved tickets grouped by seller (a blank seller id is kept, not dropped)
      var uSelMap = {};
      mr.filter(function(r) { return r.bucket === 'Unresolved'; }).forEach(function(r) {
        var k = r.seller || '';
        if(!uSelMap[k]) uSelMap[k] = {count:0, rows:[]};
        uSelMap[k].count++;
        uSelMap[k].rows.push(r.row);
      });
      tat_unresolved_lists[m] = Object.keys(uSelMap)
        .map(function(s){ return {seller_id:s, ticket_count:uSelMap[s].count, rows:uSelMap[s].rows}; })
        .sort(function(a,b){ return b.ticket_count - a.ticket_count; });
      // Build breach list grouped by seller with incident IDs
      var bSelMap = {};
      breachRows.forEach(function(r) {
        var bk = r.seller || '';          // keep tickets that have no seller id, so the download matches the table count
        if(!bSelMap[bk]) bSelMap[bk] = {count:0, incidents:[], rows:[]};
        bSelMap[bk].count++;
        bSelMap[bk].incidents.push(r.incident_id);
        bSelMap[bk].rows.push(r.row);
      });
      tat_breach_lists[m] = Object.keys(bSelMap)
        .map(function(s){ return {seller_id:s, ticket_count:bSelMap[s].count, incident_ids:bSelMap[s].incidents, rows:bSelMap[s].rows}; })
        .sort(function(a,b){ return b.ticket_count - a.ticket_count; });
    });

    // Build monthly seller lists with incident IDs
    var monthly_seller_lists = {};
    var monthly_small_rows = {};
    MONTH_ORDER.forEach(function(m) {
      var mrows = hr.filter(function(r) { return r.month === m; });
      var selMap = {};
      mrows.forEach(function(r) {
        if(!r.seller) return;
        if(!selMap[r.seller]) selMap[r.seller] = {count:0, incidents:[], rows:[]};
        selMap[r.seller].count++;
        selMap[r.seller].incidents.push(r.incident_id);
        selMap[r.seller].rows.push(r.row);
      });
      monthly_seller_lists[m] = Object.keys(selMap)
        .filter(function(s){ return selMap[s].count > 2; })
        .map(function(s){ return {seller_id:s, ticket_count:selMap[s].count, incident_ids:selMap[s].incidents, rows:selMap[s].rows}; })
        .sort(function(a,b){ return b.ticket_count - a.ticket_count; });
      monthly_small_rows[m] = Object.keys(selMap)
        .filter(function(s){ return selMap[s].count <= 2; })
        .map(function(s){ return [s].concat(selMap[s].rows); });
    });

    var augSc = hubSelMap['August'] || {};
    var aug_seller_list = monthly_seller_lists['August'] || Object.keys(augSc)
      .filter(function(s) { return augSc[s] > 2; })
      .map(function(s) { return { seller_id: s, ticket_count: augSc[s], incident_ids: [] }; })
      .sort(function(a,b) { return b.ticket_count - a.ticket_count; });

    var julSc     = hubSelMap['July']   || {};
    var julCounts = Object.keys(julSc).filter(function(s){return julSc[s]>2;}).map(function(s){return julSc[s];});
    var augCounts = Object.keys(augSc).filter(function(s){return augSc[s]>2;}).map(function(s){return augSc[s];});

    out[hub] = {
      inflow:              inflow,
      monthly_weekly:      monthly_weekly,
      aug_weekly:          monthly_weekly['August'] || {},
      july_baseline:       inflow['July'] || 0,
      repeat_sellers:      repeat_sellers,
      monthly_sellers_data:monthly_sellers_data,
      jul_repeat_gt5:      julCounts.filter(function(n){return n>=5;}).length,
      jul_repeat_t34:      julCounts.filter(function(n){return n>=3&&n<=4;}).length,
      jul_repeat_t2:       0,
      aug_repeat_gt5:      augCounts.filter(function(n){return n>=5;}).length,
      aug_repeat_t34:      augCounts.filter(function(n){return n>=3&&n<=4;}).length,
      aug_repeat_t2:       0,
      aug_repeat_actual:   aug_seller_list.length,
      monthly_seller_lists:monthly_seller_lists,
      monthly_small_rows:  monthly_small_rows,
      aug_seller_list:     aug_seller_list,
      g1_seller_list:      aug_seller_list,
      tat_july_total:      monthly_tat['July']   ? monthly_tat['July'].total    : 0,
      tat_july_breach:     monthly_tat['July']   ? monthly_tat['July'].breach   : 0,
      tat_august_total:    monthly_tat['August'] ? monthly_tat['August'].total  : 0,
      tat_august_breach:   monthly_tat['August'] ? monthly_tat['August'].breach : 0,
      monthly_tat:         monthly_tat,
      tat_breach_lists:    tat_breach_lists,
      tat_unresolved_lists:tat_unresolved_lists
    };
  });

  return out;
}

// ── Test function — run this in Apps Script editor to verify data ──────
// Click Run > testData to see what months are being read from the sheet
function testData() {
  var data = computeData();
  var result = {};
  Object.keys(data).forEach(function(hub) {
    result[hub] = data[hub].inflow;
  });
  Logger.log(JSON.stringify(result, null, 2));
  // Check September specifically
  var sepTotal = 0;
  Object.keys(data).forEach(function(hub) {
    sepTotal += (data[hub].inflow['September'] || 0);
  });
  Logger.log('September total across all hubs: ' + sepTotal);
  return result;
}


// ── Returns full sheet rows for the requested incident IDs (called from the dashboard download) ──
function getIncidentDetails(ids) {
  var idSet = {};
  (ids || []).forEach(function(i){ idSet[String(i).trim()] = true; });
  var sheet   = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  var rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(function(h){ return String(h).replace(/["\t]/g, '').trim(); });
  var incIdx = rawHeaders.indexOf('incident_id');
  var keep = [];
  rawHeaders.forEach(function(h, i){ if (h !== 'Visit Stamp') keep.push(i); });
  var headers = keep.map(function(i){ return rawHeaders[i]; });
  if (lastRow < 2) return { headers: headers, rows: [] };

  // read ONLY the incident_id column to find matching rows (fast)
  var col = readCol_(sheet, incIdx, 2, lastRow - 1);
  var rowNums = [];
  for (var r = 0; r < col.length; r++) {
    if (idSet[String(col[r]).trim()]) rowNums.push(r + 2);
  }
  var got = fetchRows_(sheet, rowNums, lastCol, keep, rawHeaders);
  var rows = rowNums.map(function(n){ return got[n]; }).filter(function(x){ return x; });
  return { headers: headers, rows: rows };
}


// ── Goal 2 download: sellers with >= minTickets in a month for the given hubs, with full incident rows ──
function getSellerDownload(hubs, month, minTickets) {
  var hubSet = {};
  (hubs || []).forEach(function(h){ hubSet[h] = true; });
  var sheet   = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  var rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(function(h){ return String(h).replace(/["\t]/g, '').trim(); });
  var iHub = rawHeaders.indexOf('first_partner_queue_name');
  var iMonth = rawHeaders.indexOf('Month2');
  var iSeller = rawHeaders.indexOf('seller_id');
  var iInscope = rawHeaders.indexOf('Inscope Issue Types');
  var keep = [];
  rawHeaders.forEach(function(h, i){ if (h !== 'Visit Stamp') keep.push(i); });
  var headers = keep.map(function(i){ return rawHeaders[i]; });
  if (lastRow < 2) return { headers: headers, summary: [], incidents: [] };

  // read only the 4 columns needed to find matching rows (fast)
  var n = lastRow - 1;
  var cHub     = readCol_(sheet, iHub, 2, n);
  var cMonth   = readCol_(sheet, iMonth, 2, n);
  var cSeller  = readCol_(sheet, iSeller, 2, n);
  var cInscope = readCol_(sheet, iInscope, 2, n);

  var groups = {};
  for (var r = 0; r < n; r++) {
    if (String(cInscope[r] || '').trim() !== INSCOPE_FILTER) continue;
    if (String(cMonth[r] || '').trim() !== month) continue;
    var hub = String(cHub[r] || '').trim();
    if (!hubSet[hub]) continue;
    var seller = String(cSeller[r] || '').trim();
    if (!seller) continue;
    var key = hub + '|' + seller;
    if (!groups[key]) groups[key] = { hub: hub, seller: seller, rowNums: [] };
    groups[key].rowNums.push(r + 2);
  }
  var hubOrder = {};
  (hubs || []).forEach(function(h, i){ hubOrder[h] = i; });
  var list = Object.keys(groups).map(function(k){ return groups[k]; })
    .filter(function(g){ return g.rowNums.length >= minTickets; })
    .sort(function(a, b){
      if (a.hub !== b.hub) return hubOrder[a.hub] - hubOrder[b.hub];
      return b.rowNums.length - a.rowNums.length;
    });

  var allRows = [];
  list.forEach(function(g){ g.rowNums.forEach(function(x){ allRows.push(x); }); });
  var got = fetchRows_(sheet, allRows, lastCol, keep, rawHeaders);   // fetch full rows only for qualifying sellers

  var summary = [], incidents = [];
  list.forEach(function(g){
    summary.push([g.hub, g.seller, g.rowNums.length]);
    g.rowNums.forEach(function(x){ if (got[x]) incidents.push(got[x]); });
  });
  return { headers: headers, summary: summary, incidents: incidents };
}

// Reads full rows for the given sheet row numbers, merging nearby rows into few range reads
function fetchRows_(sheet, rowNums, lastCol, keep, rawHeaders) {
  var out = {};
  var lastRowNow = sheet.getLastRow();
  rowNums = (rowNums || []).filter(function(n){ return n >= 2 && n <= lastRowNow; });
  if (!rowNums.length) return out;
  rowNums = rowNums.slice().sort(function(a, b){ return a - b; });
  var iInc = rawHeaders ? rawHeaders.indexOf('incident_id') : -1;
  var DATE_COLS = {};
  ['incident_date_created', 'incident_date_closed', 'Date', 'escalated_tol3date', 'Escalated date'].forEach(function(nm){
    var i = rawHeaders ? rawHeaders.indexOf(nm) : -1;
    if (i >= 0) DATE_COLS[i] = true;
  });
  var GAP = 300, MAXCHUNK = 2000;
  var runs = [], s = rowNums[0], e = rowNums[0];
  for (var i = 1; i < rowNums.length; i++) {
    if (rowNums[i] - e <= GAP) { e = rowNums[i]; }
    else { runs.push([s, e]); s = e = rowNums[i]; }
  }
  runs.push([s, e]);
  var need = {};
  rowNums.forEach(function(x){ need[x] = true; });
  runs.forEach(function(run){
    for (var st = run[0]; st <= run[1]; st += MAXCHUNK) {
      var cnt = Math.min(MAXCHUNK, run[1] - st + 1);
      var data = sheet.getRange(st, 1, cnt, lastCol).getValues();
      for (var k = 0; k < data.length; k++) {
        var rn = st + k;
        if (!need[rn]) continue;
        var row = data[k];
        var idDate = iInc >= 0 ? idDate_(row[iInc]) : null;
        out[rn] = keep.map(function(c){
          var v = row[c];
          if (v instanceof Date) return DATE_COLS[c] ? fixDate_(v, idDate) : Utilities.formatDate(v, 'Asia/Kolkata', 'dd-MM-yyyy HH:mm');
          return (v === null || v === undefined) ? '' : v;
        });
      }
    }
  });
  return out;
}

// Date encoded in the incident id: IN + yyMMdd + ...
function idDate_(id) {
  var m = /^IN(\d{2})(\d{2})(\d{2})/.exec(String(id || '').trim());
  if (!m) return null;
  var mo = +m[2], d = +m[3];
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  return { y: 2000 + (+m[1]), m: mo, d: d };
}

// The sheet reads dd-mm-yyyy text as mm-dd-yyyy, so e.g. 03-10-2026 became 10-Mar-2026.
// Pick whichever of (as stored / day-month swapped) lands on or just after the incident creation date.
function fixDate_(v, idDate) {
  var tz = 'Asia/Kolkata';
  var y = +Utilities.formatDate(v, tz, 'yyyy'), m = +Utilities.formatDate(v, tz, 'M'), d = +Utilities.formatDate(v, tz, 'd');
  var hm = Utilities.formatDate(v, tz, 'HH:mm');
  var best = [y, m, d];
  if (idDate && d <= 12 && m !== d) {
    var base = Date.UTC(idDate.y, idDate.m - 1, idDate.d);
    var dA = Date.UTC(y, m - 1, d) - base;
    var dS = Date.UTC(y, d - 1, m) - base;
    if (dS >= 0 && (dA < 0 || dS < dA)) best = [y, d, m];
    else if (dS < 0 && dA < 0 && Math.abs(dS) < Math.abs(dA)) best = [y, d, m];
  }
  function p(n){ return ('0' + n).slice(-2); }
  return p(best[2]) + '-' + p(best[1]) + '-' + best[0] + (hm !== '00:00' ? ' ' + hm : '');
}


// ── Parallel download helpers (called several times at once from the dashboard) ──
// Step 1: scan one block of rows (4 columns only) and return [rowNum, hub, seller] for matches
function scanBlock(startRow, endRow, hubs, month) {
  var sheet   = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (startRow < 2) startRow = 2;
  if (endRow > lastRow) endRow = lastRow;
  if (endRow < startRow) return [];
  var h = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(function(x){ return String(x).replace(/["\t]/g, '').trim(); });
  var iHub = h.indexOf('first_partner_queue_name'), iMonth = h.indexOf('Month2'),
      iSeller = h.indexOf('seller_id'), iInscope = h.indexOf('Inscope Issue Types');
  var n = endRow - startRow + 1;
  var cHub     = readCol_(sheet, iHub, startRow, n);
  var cMonth   = readCol_(sheet, iMonth, startRow, n);
  var cSeller  = readCol_(sheet, iSeller, startRow, n);
  var cInscope = readCol_(sheet, iInscope, startRow, n);
  var hubSet = {};
  (hubs || []).forEach(function(x){ hubSet[x] = true; });
  var out = [];
  for (var r = 0; r < n; r++) {
    if (String(cInscope[r] || '').trim() !== INSCOPE_FILTER) continue;
    if (String(cMonth[r] || '').trim() !== month) continue;
    var hub = String(cHub[r] || '').trim();
    if (!hubSet[hub]) continue;
    var seller = String(cSeller[r] || '').trim();
    if (!seller) continue;
    out.push([startRow + r, hub, seller]);
  }
  return out;
}

// Step 2: fetch full rows for the given sheet row numbers (result aligned with the input order)
function getRowsChunk(rowNums, expectSellers) {
  var sheet   = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  var lastCol = sheet.getLastColumn();
  var raw = sheet.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(function(x){ return String(x).replace(/["\t]/g, '').trim(); });
  var keep = [];
  raw.forEach(function(x, i){ if (x !== 'Visit Stamp') keep.push(i); });
  var headers = keep.map(function(i){ return raw[i]; });
  var got = fetchRows_(sheet, rowNums || [], lastCol, keep, raw);
  var pos = headers.indexOf('seller_id');
  var stale = false;
  var rows = (rowNums || []).map(function(n, i){
    var r = got[n] || null;
    if (expectSellers) {
      if (!r) stale = true;
      else if (pos >= 0 && String(r[pos]).trim() !== String(expectSellers[i]).trim()) stale = true;
    }
    return r;
  });
  return { headers: headers, rows: rows, stale: stale };
}


// ── Hub list from the "HUBS" tab: current_queue | Inscope Hubs | City | Reduction Target % (optional) ──
function loadHubConfig_(ss) {
  var sh = ss.getSheetByName(HUBS_SHEET_NAME);
  if (!sh) return null;
  var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return null;
  var vals = sh.getRange(1, 1, lastRow, lastCol).getValues();
  var head = vals[0].map(function(x){ return String(x).toLowerCase().replace(/[^a-z0-9%]/g, ''); });
  function col(names){ for (var i = 0; i < names.length; i++) { var k = head.indexOf(names[i]); if (k >= 0) return k; } return -1; }
  var cHub = col(['currentqueue', 'hubname', 'hub', 'firstpartnerqueuename']);
  var cCity = col(['city']);
  var cIn = col(['inscopehubs', 'inscopehub', 'inscope']);
  var cTgt = col(['reductiontarget%', 'reductiontarget', 'target%', 'target']);
  if (cHub < 0 || cCity < 0 || cIn < 0) return null;
  var seen = {}, out = [];
  for (var r = 1; r < vals.length; r++) {
    var hub = String(vals[r][cHub] || '').trim();
    if (!hub || seen[hub]) continue;
    seen[hub] = true;
    var t = cTgt >= 0 ? parseFloat(vals[r][cTgt]) : NaN;
    out.push({
      hub: hub,
      city: String(vals[r][cCity] || '').trim(),
      inscope: String(vals[r][cIn] || '').trim().toLowerCase() === 'yes',
      target: isFinite(t) ? t : null
    });
  }
  return out.length ? out : null;
}

// Run this from the Apps Script editor to spot hub-name mismatches between the hub list and the RAW data
function checkHubs() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var cfg = loadHubConfig_(ss);
  var list = cfg ? cfg.map(function(r){ return r.hub; }) : HUB_ORDER;
  var sheet = ss.getSheetByName(SHEET_NAME);
  var lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
  var hdr = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).replace(/["\t]/g, '').trim(); });
  var iHub = hdr.indexOf('first_partner_queue_name');
  var col = sheet.getRange(2, iHub + 1, lastRow - 1, 1).getValues();
  var inData = {};
  col.forEach(function(v){ var s = String(v[0] || '').trim(); if (s) inData[s] = (inData[s] || 0) + 1; });
  var listSet = {}, lower = {};
  list.forEach(function(h){ listSet[h] = true; lower[h.toLowerCase()] = h; });
  var notInList = Object.keys(inData).filter(function(h){ return !listSet[h]; }).sort();
  var noData = list.filter(function(h){ return !inData[h]; });
  var caseOnly = notInList.filter(function(h){ return lower[h.toLowerCase()]; })
    .map(function(h){ return h + '  (list has: ' + lower[h.toLowerCase()] + ')'; });
  Logger.log('Hub list source: ' + (cfg ? 'HUBS tab (' + cfg.length + ' hubs)' : 'built-in list (' + HUB_ORDER.length + ' hubs)'));
  Logger.log('In RAW but NOT in the hub list (' + notInList.length + '): ' + notInList.join(', '));
  Logger.log('Spelling/case differences: ' + (caseOnly.length ? caseOnly.join(' | ') : 'none'));
  Logger.log('In the hub list but NO rows in RAW (' + noData.length + '): ' + noData.join(', '));
}


// Month name from the Month2 cell; if it is blank / abbreviated / not a month name, fall back to the month in the incident id (IN + yyMMdd...)
function normMonth_(v, incId) {
  var base = normMonthName_(v, incId);
  var y = /^IN(\d{2})/.exec(String(incId || ''));
  if (y && y[1] === '27' && MONTH_ORDER.indexOf(base) >= 0 && MONTH_ORDER.indexOf(base) < 12) return base + ' 2027';
  return base;
}

function normMonthName_(v, incId) {
  var s = String(v === null || v === undefined ? '' : v).trim();
  if (s) {
    var low = s.toLowerCase();
    for (var k = 0; k < 12; k++) {
      if (MONTH_ORDER[k].toLowerCase() === low || MONTH_ORDER[k].slice(0, 3).toLowerCase() === low) return MONTH_ORDER[k];
    }
  }
  var m = /^IN\d{2}(\d{2})/.exec(String(incId || ''));
  if (m) { var n = +m[1]; if (n >= 1 && n <= 12) return MONTH_ORDER[n - 1]; }
  return s;
}

// Run this in the Apps Script editor (select checkMonths -> Run -> View logs) to see what the Oct/Nov rows look like in RAW
function checkMonths() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);
  var lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn(), n = lastRow - 1;
  var hdr = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).replace(/["\t]/g, '').trim(); });
  function col(name) { var i = hdr.indexOf(name); if (i < 0) throw new Error('Column not found: ' + name); return readCol_(sheet, i, 2, n); }
  var inc = col('incident_id'), hub = col('first_partner_queue_name'), mon = col('Month2'),
      ins = col('Inscope Issue Types'), bkt = col('Bucket'), wk = col('Week2');
  var cfg = loadHubConfig_(ss);
  var list = {}; (cfg ? cfg.map(function(r){ return r.hub; }) : HUB_ORDER).forEach(function(h){ list[h] = true; });
  var stat = {}, blank = {month: 0, inscope: 0, bucket: 0, week: 0}, mismatch = 0, mismatchSample = [], inscopeValues = {};
  for (var i = 0; i < n; i++) {
    var m = String(mon[i] || '').trim(), s = String(ins[i] || '').trim();
    if (!m) blank.month++; if (!s) blank.inscope++;
    if (!String(bkt[i] || '').trim()) blank.bucket++; if (wk[i] === '' || wk[i] === null) blank.week++;
    var idm = /^IN\d{2}(\d{2})/.exec(String(inc[i] || ''));
    if (idm && m && +idm[1] >= 1 && +idm[1] <= 12 && MONTH_ORDER[+idm[1] - 1] !== m.replace(' 2027', '')) { mismatch++; if (mismatchSample.length < 5) mismatchSample.push('row ' + (i + 2) + ': ' + inc[i] + ' -> Month2=' + m); }
    var key = m || '(blank)';
    if (!stat[key]) stat[key] = {all: 0, inscope: 0, inList: 0, first: i + 2, last: i + 2};
    stat[key].all++; stat[key].last = i + 2;
    inscopeValues[s || '(blank)'] = (inscopeValues[s || '(blank)'] || 0) + 1;
    if (s === INSCOPE_FILTER) { stat[key].inscope++; if (list[String(hub[i] || '').trim()]) stat[key].inList++; }
  }
  Logger.log('Rows: ' + n + ' (sheet rows 2-' + lastRow + ')');
  Logger.log('Blank cells -> Month2: ' + blank.month + ' | Inscope Issue Types: ' + blank.inscope + ' | Bucket: ' + blank.bucket + ' | Week2: ' + blank.week);
  Object.keys(stat).forEach(function(k){ var x = stat[k]; Logger.log(k + ': all ' + x.all + ' | "Part of pickup problem" ' + x.inscope + ' | in hub list ' + x.inList + ' | sheet rows ' + x.first + '-' + x.last); });
  Logger.log('Values in Inscope Issue Types: ' + Object.keys(inscopeValues).map(function(k){ return '"' + k + '" x' + inscopeValues[k]; }).join(' | '));
  Logger.log('Month2 different from the month in the incident id: ' + mismatch + (mismatchSample.length ? '  e.g. ' + mismatchSample.join(' ; ') : ''));
  Logger.log('Last 5 rows: ' + [n - 5, n - 4, n - 3, n - 2, n - 1].filter(function(k){ return k >= 0; }).map(function(k){ return (k + 2) + ': ' + inc[k] + ' | ' + hub[k] + ' | Month2=' + mon[k] + ' | Inscope=' + ins[k] + ' | Bucket=' + bkt[k]; }).join('\n   '));
}


// Run from the editor: shows, for every IN26 (2026) row, why it is or is not counted in the dashboard
function checkDec() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);
  var lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn(), n = lastRow - 1;
  var hdr = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).replace(/["\t]/g, '').trim(); });
  function col(name) { var i = hdr.indexOf(name); if (i < 0) throw new Error('Column not found: ' + name); return readCol_(sheet, i, 2, n); }
  var inc = col('incident_id'), hub = col('first_partner_queue_name'), mon = col('Month2'), ins = col('Inscope Issue Types');
  var cfg = loadHubConfig_(ss);
  var list = {}; (cfg ? cfg.map(function(r){ return r.hub; }) : HUB_ORDER).forEach(function(h){ list[h] = true; });
  var total = 0, raw = {}, reasons = {}, insVals = {};
  for (var i = 0; i < n; i++) {
    var id = String(inc[i] || '').trim();
    if (!/^IN26/.test(id)) continue;
    total++;
    var rv = String(mon[i] || '').trim() || '(blank)'; raw[rv] = (raw[rv] || 0) + 1;
    var iv = String(ins[i] || '').trim() || '(blank)'; insVals[iv] = (insVals[iv] || 0) + 1;
    var mk = normMonth_(mon[i], id), h = String(hub[i] || '').trim();
    var why = iv !== INSCOPE_FILTER ? 'Inscope label is not "' + INSCOPE_FILTER + '"'
      : !list[h] ? 'hub not in hub list: ' + h
      : MONTH_ORDER.indexOf(mk) < 0 ? 'month not recognised: ' + mk
      : 'COUNTED as ' + mk;
    reasons[why] = (reasons[why] || 0) + 1;
  }
  Logger.log('IN26 rows: ' + total);
  Logger.log('Month2 raw values: ' + Object.keys(raw).map(function(k){ return '"' + k + '" x' + raw[k]; }).join(' | '));
  Logger.log('Inscope values: ' + Object.keys(insVals).map(function(k){ return '"' + k + '" x' + insVals[k]; }).join(' | '));
  Object.keys(reasons).forEach(function(k){ Logger.log(reasons[k] + ' rows: ' + k); });
}

// Reads ONE column in chunks and returns a flat array. A single huge read fails with
// "Requested data exceeds the maximum allowed size", so if a chunk is refused the chunk size is halved and retried.
function readCol_(sheet, col0, startRow, count) {
  var props = PropertiesService.getScriptProperties();
  var chunk = Number(props.getProperty('READ_CHUNK')) || 100000;   // largest read size that worked last time
  var out = new Array(count), done = 0, shrunk = false;
  while (done < count) {
    var n = Math.min(chunk, count - done), vals;
    try {
      vals = sheet.getRange(startRow + done, col0 + 1, n, 1).getValues();
    } catch (e) {
      if (chunk > 1000) { chunk = Math.floor(chunk / 2); shrunk = true; continue; }
      throw e;
    }
    for (var i = 0; i < n; i++) out[done + i] = vals[i][0];
    done += n;
  }
  if (shrunk) props.setProperty('READ_CHUNK', String(chunk));
  return out;
}


// ================= Pre-calculated data (so the page opens in seconds) =================
// refreshData() runs on a timer, calculates everything from RAW and stores it (compressed) in a small helper
// spreadsheet. doGet() just reads it back. Run setupRefresh() ONCE to create the timer and the first copy.

function buildPackage_() {
  var data = computeData();
  return {
    data: data,
    hubCfg: HUB_CONFIG_SEEN,
    lastRow: LAST_ROW_SEEN,
    updated: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a')
  };
}

function refreshData() {
  var props = PropertiesService.getScriptProperties();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) { Logger.log('Another refresh is already running - skipped.'); return; }
  var t0 = new Date();
  try {
    var pkg = buildPackage_();
    saveCache_(pkg);
    props.deleteProperty('LAST_CACHE_ERROR');
    var secs = Math.round((new Date() - t0) / 1000);
    props.setProperty('LAST_REFRESH_OK', new Date().toISOString() + ' | took ' + secs + ' s | data as of ' + pkg.updated);
    Logger.log('Cache refreshed in ' + secs + ' s | data as of ' + pkg.updated);
  } catch (err) {
    // any failure (read, calculate, save, time limit) is recorded so checkCache shows it
    props.setProperty('LAST_CACHE_ERROR', new Date().toISOString() + ' - ' + err.message);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

// Run this ONCE from the editor: creates a timer (every 30 minutes) and builds the first copy now (2-3 minutes)
// Call-outs rebuild on its own timer (reads only the tracker sheets from the stored copy, so it is quick)
function setupVisitsTrigger() {
  ScriptApp.newTrigger('refreshVisitsNow').timeBased().everyMinutes(30).create();
}

function setupRefresh() {
  ScriptApp.getProjectTriggers().forEach(function(t){ if (t.getHandlerFunction() === 'refreshData') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('refreshData').timeBased().everyMinutes(30).create();
  Logger.log('Timer created: refreshData runs every 30 minutes. Building the first copy now (2-3 minutes)...');
  refreshData();
  Logger.log('Done. Now: Deploy > Manage deployments > Edit > New version > Deploy.');
}

function cacheSheet_(create, tab) {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('CACHE_SS_ID');
  var ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; } }
  if (!ss) {
    if (!create) return null;
    ss = SpreadsheetApp.create('Seller Guardian - Dashboard cache (auto-generated, do not edit)');
    props.setProperty('CACHE_SS_ID', ss.getId());
  }
  if (!tab) return ss.getSheets()[0];
  var sh = ss.getSheetByName(tab);
  if (!sh && create) sh = ss.insertSheet(tab);
  return sh || null;
}

// Stores the package as gzip+base64 text, 45,000 characters per cell. Row 1 = marker | run id | chunk count | size.
// A run id on every row lets readers detect a half-written copy.
function saveCache_(pkg) {
  saveCacheTo_(cacheSheet_(true), pkg);
  PropertiesService.getScriptProperties().setProperty('CACHE_TS', String(new Date().getTime()));   // when the stored copy was built
  PropertiesService.getScriptProperties().setProperty('CACHE_VER', CODE_VERSION);                  // which code built it
}

// Called by the dashboard on open and every 10 minutes: is the master sheet newer than the stored copy?
function getDataFreshness() {
  var props = PropertiesService.getScriptProperties();
  var sheetT = DriveApp.getFileById(SPREADSHEET_ID).getLastUpdated().getTime();
  var cacheT = Number(props.getProperty('CACHE_TS') || 0);
  var lastAuto = Number(props.getProperty('LAST_AUTO_REFRESH') || 0);
  var recently = (new Date().getTime() - lastAuto) < 30 * 60 * 1000;   // at most one automatic rebuild per 30 minutes
  var codeChanged = props.getProperty('CACHE_VER') !== CODE_VERSION;   // code updated since the stored copy was built
  var tooOld = (new Date().getTime() - cacheT) > 2 * 60 * 60 * 1000;   // stored copy older than 2 hours: rebuild even if the timer missed
  return { stale: !recently && (sheetT > cacheT + 60000 || codeChanged || tooOld), sheetT: sheetT, cacheT: cacheT, codeChanged: codeChanged };
}

// Called by the dashboard when it finds newer sheet data: records the attempt, then rebuilds
function startAutoRefresh() {
  PropertiesService.getScriptProperties().setProperty('LAST_AUTO_REFRESH', String(new Date().getTime()));
  refreshData();
}

function saveCacheTo_(sh, pkg) {
  var json = JSON.stringify(pkg);
  var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(json, 'application/json', 'data.json')).getBytes());
  var CH = 45000, chunks = [];
  for (var i = 0; i < b64.length; i += CH) chunks.push('Z' + b64.substr(i, CH));   // 'Z' prefix: never read as a number/formula
  var runId = 'r' + new Date().getTime();
  var prevN = Number(sh.getRange(1, 3).getValue()) || 0;
  if (sh.getMaxRows() < chunks.length + 1) sh.insertRowsAfter(sh.getMaxRows(), chunks.length + 1 - sh.getMaxRows());
  var B = 20;
  for (var s = 0; s < chunks.length; s += B) {
    var part = chunks.slice(s, s + B).map(function(c){ return [c, runId]; });
    sh.getRange(2 + s, 1, part.length, 2).setValues(part);
  }
  sh.getRange(1, 1, 1, 4).setValues([['SGPT_CACHE', runId, chunks.length, json.length]]);   // written last = "copy is complete"
  if (prevN > chunks.length) sh.getRange(2 + chunks.length, 1, prevN - chunks.length, 2).clearContent();
  SpreadsheetApp.flush();
}

function loadCache_() { return loadCacheFrom_(function(){ return cacheSheet_(false); }); }

function loadCacheFrom_(getSheet) {
  for (var attempt = 0; attempt < 3; attempt++) {
    var sh = getSheet();
    if (!sh) return null;
    var meta = sh.getRange(1, 1, 1, 4).getValues()[0];
    if (meta[0] !== 'SGPT_CACHE') return null;
    var runId = String(meta[1]), n = Number(meta[2]);
    if (!n) return null;
    var parts = [], ok = true, B = 20;
    for (var s = 0; s < n && ok; s += B) {
      var cnt = Math.min(B, n - s);
      var vals = sh.getRange(2 + s, 1, cnt, 2).getValues();
      for (var i = 0; i < cnt; i++) {
        if (String(vals[i][1]) !== runId || String(vals[i][0]).charAt(0) !== 'Z') { ok = false; break; }
        parts.push(String(vals[i][0]).substr(1));
      }
    }
    if (ok) {
      var json = Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(parts.join('')), 'application/x-gzip', 'data.gz')).getDataAsString();
      return JSON.parse(json);
    }
    Utilities.sleep(4000);   // a refresh is writing right now - wait a moment and try again
  }
  return null;
}


// Run this from the editor to see whether the timer and the stored copy are in place
var MONTHS_CHK = ['January','February','March','April','May','June','July','August','September','October','November','December'];
function checkCache() {
  var props = PropertiesService.getScriptProperties();
  var timers = ScriptApp.getProjectTriggers().filter(function(t){ return t.getHandlerFunction() === 'refreshData'; });
  Logger.log('Timer (refreshData every 30 min): ' + (timers.length ? 'YES' : 'NO - run setupRefresh'));
  var id = props.getProperty('CACHE_SS_ID');
  Logger.log('Stored-copy file: ' + (id ? 'https://docs.google.com/spreadsheets/d/' + id : 'NOT CREATED YET - run setupRefresh'));
  var err = props.getProperty('LAST_CACHE_ERROR');
  if (err) Logger.log('Last problem saving the stored copy: ' + err);
  Logger.log('Last successful refresh: ' + (props.getProperty('LAST_REFRESH_OK') || 'NEVER'));
  Logger.log('Code version: ' + CODE_VERSION + ' | stored copy built with: ' + (props.getProperty('CACHE_VER') || 'unknown') + (props.getProperty('CACHE_VER') === CODE_VERSION ? ' (match)' : ' (MISMATCH - run refreshData)'));
  if (!id) return;
  var t0 = new Date();
  var pkg = loadCache_();
  var secs = ((new Date() - t0) / 1000).toFixed(1);
  if (!pkg) { Logger.log('Stored copy is EMPTY or half-written - run refreshData.'); return; }
  var meta = cacheSheet_(false).getRange(1, 1, 1, 4).getValues()[0];
  var built = new Date(Number(String(meta[1]).replace('r', '')));
  var tot = {}, hubsWith = {};
  Object.keys(pkg.data || {}).forEach(function(h){ var inf = (pkg.data[h] || {}).inflow; if(!inf) return; Object.keys(inf).forEach(function(m){ tot[m] = (tot[m] || 0) + (inf[m] || 0); hubsWith[m] = (hubsWith[m] || 0) + 1; }); });
  Logger.log('Stored copy, inflow by month (total | hubs): ' + MONTHS_CHK.filter(function(m){ return tot[m] != null; }).map(function(m){ return m + ' ' + tot[m] + ' | ' + hubsWith[m]; }).join(' ; ') + ' | RAW last row ' + pkg.lastRow);
  Logger.log('Stored copy OK: data as of ' + pkg.updated + ' | ' + meta[2] + ' cells | ' + (Number(meta[3]) / 1e6).toFixed(1) + ' MB before compression | read back in ' + secs + ' s | age ' + Math.round((new Date() - built) / 60000) + ' min');
}


// ================= SG call-outs: visits & calls logged in the city trackers =================
// Each city tracker has a "Visits" tab (RCA / Solved Y-N / Next Action ...). They are read on every refresh,
// normalised and stored in a second tab of the cache spreadsheet. The page loads them on demand via getVisits().
var TRACKERS = [
  { city: 'Surat',     id: '1d1eCGAQzF4Gsjbguo2wqbaG7Pq5ivD39q_JqxPNbVV0', gid: 599323391 },
  { city: 'Jaipur',    id: '1S4r6i29-3xaTyncshbm_FCySCedhbljN7kryswClVXk', gid: 655899729 },
  { city: 'Rajkot',    id: '1QqaPTqFsplDtA5EiFEl8FkCzP85w-gPxd7mEAUEJXsk', gid: 655899729 },
  { city: 'Agra',      id: '1-JuLcXqI5WoIPTovXSlqkYq9Ps-JSs0Mkq-2zJvltfU', gid: 1787362798 },
  { city: 'Delhi',     id: '1ULKtP-4huMlcCz50Y16Afl9efGbc4jpOOzYinJAw2t4', gid: 835930988 },
  { city: 'Moradabad', id: '1TuIUPRxC-3bCgYTwzYZNC75TkgQwMscWLy0TBUhLDV4', gid: 1787362798 },
  { city: 'Gurgaon',   id: '1nUQcRDuBA8giyxPeFarcqtCd_u9zYJiDqRJ-V56dCMw', gid: 1874434830 },
  { city: 'Noida',     id: '1wVrp_hV97mJBzFQqif3ZI5-hYeA2KEk0o6UQ8PqYGDY', gid: 835930988 }
];

function norm_(s) { return String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase(); }
function clean_(s) { return String(s === null || s === undefined ? '' : s).replace(/\s+$/g, '').replace(/^\s+/g, ''); }
function p2_(n) { return ('0' + n).slice(-2); }

function findVisitsSheet_(ss, gid) {
  var sheets = ss.getSheets();
  var exact = sheets.filter(function(s){ return /^visits?$/i.test(String(s.getName()).trim()); });
  if (exact.length) return exact[0];
  var like = sheets.filter(function(s){ return /visit/i.test(String(s.getName())); });
  if (like.length) return like[0];
  var byGid = sheets.filter(function(s){ return s.getSheetId() === gid; });
  return byGid.length ? byGid[0] : null;
}

// header row = first row (within the top 12) that has both a "Seller Id" and an "RCA" cell
function visitsHeader_(vals) {
  for (var r = 0; r < Math.min(60, vals.length); r++) {
    var h = vals[r].map(norm_);
    var hasSeller = h.some(function(x){ return x === 'seller id' || x === 'sellerid' || x === 'seller_id'; });
    var hasRca = h.some(function(x){ return x === 'rca'; });
    if (hasSeller && hasRca) return { row: r, hdr: h };
  }
  return null;
}
function visitsCols_(h) {
  function find(pred) { for (var i = 0; i < h.length; i++) if (pred(h[i])) return i; return -1; }
  var c = {
    week: find(function(x){ return x === 'week'; }), day: find(function(x){ return x === 'day'; }),
    hub: find(function(x){ return x === 'hub'; }),
    seller: find(function(x){ return x === 'seller id' || x === 'sellerid' || x === 'seller_id'; }),
    mode: find(function(x){ return x.indexOf('mode of communication') === 0 || /^mode\b/.test(x) || /visit\s*\/\s*call|call\s*\/\s*visit/.test(x); }),
    date: find(function(x){ return x.indexOf('if call') === 0 || x.indexOf('call date') >= 0 || x.indexOf('visit date') >= 0 || x.indexOf('date of') === 0; }),
    person: find(function(x){ return x.indexOf('person contacted') === 0; }),
    rca: find(function(x){ return x === 'rca'; }), solved: find(function(x){ return x.indexOf('solved') === 0; }),
    next: find(function(x){ return x.indexOf('next action') === 0; }), comments: find(function(x){ return x === 'comments'; }),
    dep: find(function(x){ return x === 'dependency type'; }), reason: find(function(x){ return x === 'reason'; }),
    sub: find(function(x){ return x === 'sub reason'; })
  };
  if (c.date < 0) c.date = find(function(x){ return /\bdate\b/.test(x) && x.indexOf('next') < 0; });   // any other "...date..." header
  if (c.week < 0 && h.length && h[0] === '') c.week = 0;   // some trackers leave the first header blank (it holds the week no.)
  return c;
}

function isoWeekDate_(week, dayName) {
  var w = parseInt(String(week || '').replace(/[^0-9]/g, ''), 10);
  if (!w || w < 1 || w > 53) return '';
  var y = new Date().getFullYear();
  var jan4 = new Date(Date.UTC(y, 0, 4)), dow = (jan4.getUTCDay() + 6) % 7;
  var mon1 = Date.UTC(y, 0, 4 - dow);
  var di = { mon: 0, tue: 1, wed: 2, thu: 3, fri: 4, sat: 5, sun: 6 }[String(dayName || '').trim().toLowerCase().slice(0, 3)];
  if (di === undefined) di = 0;
  var t = new Date(mon1 + ((w - 1) * 7 + di) * 86400000);
  return t.getUTCFullYear() + '-' + p2_(t.getUTCMonth() + 1) + '-' + p2_(t.getUTCDate());
}
// "23-09-2026", "07/08/2026", "7.8.26" are day-month-year; falls back to week + day when the date is missing
var MON_ = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
// handles 23-09-2026, 07/08/2026, 7.8.26, 05-Nov-26, 5 Nov 2026, Thu, 05-Nov-2026, 2026-11-05 and 05-Nov (no year).
// Day-month-year order is assumed. Falls back to week + day when the date cell is empty / unreadable.
function parseVisitDate_(txt, week, day) {
  var s = String(txt || '').replace(/^[A-Za-z]{3,9}\.?,?\s+(?=\d)/, '').trim(), m, d = 0, mo = 0, y = 0, thisYear = new Date().getFullYear();
  if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else if ((m = /^(\d{1,2})[-\/. ]+([A-Za-z]{3,9})\.?(?:[-\/. ,]+(\d{2,4}))?/.exec(s)) && MON_[m[2].slice(0, 3).toLowerCase()]) { d = +m[1]; mo = MON_[m[2].slice(0, 3).toLowerCase()]; y = m[3] ? +m[3] : thisYear; }
  else if ((m = /^(\d{1,2})[-\/.](\d{1,2})(?:[-\/.](\d{2,4}))?/.exec(s))) { d = +m[1]; mo = +m[2]; y = m[3] ? +m[3] : thisYear; if (mo > 12 && d <= 12) { var t = d; d = mo; mo = t; } }
  if (y) {
    if (y < 100) y += 2000;
    if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return y + '-' + p2_(mo) + '-' + p2_(d);
  }
  return isoWeekDate_(week, day);
}

var NOT_REACHED_RE = /(unanswer|unasnw|unanswe|not reachable|switch(ed)?\s*off|went busy|call\s*back|callback|out of network|incoming (call )?not|not responding|can'?t rec|number not)/i;

function sellerHubMap_(dataObj) {
  var count = {};
  function inc(s, hub, n) { s = String(s || '').toLowerCase(); if (!s) return; (count[s] = count[s] || {})[hub] = (count[s][hub] || 0) + (n || 1); }
  Object.keys(dataObj || {}).forEach(function(hub) {
    var d = dataObj[hub] || {}, ml = d.monthly_seller_lists || {}, ms = d.monthly_small_rows || {};
    Object.keys(ml).forEach(function(m){ (ml[m] || []).forEach(function(s){ inc(s.seller_id, hub, s.ticket_count); }); });
    Object.keys(ms).forEach(function(m){ (ms[m] || []).forEach(function(t){ inc(t[0], hub, t.length - 1); }); });
  });
  var out = {};
  Object.keys(count).forEach(function(s){
    var best = '', bn = 0;
    Object.keys(count[s]).forEach(function(h){ if (count[s][h] > bn) { bn = count[s][h]; best = h; } });
    out[s] = best;
  });
  return out;
}

function loadTrackerVisits_(tr, hubLower, sellerHub) {
  var ss = SpreadsheetApp.openById(tr.id);
  var sh = findVisitsSheet_(ss, tr.gid);
  if (!sh) throw new Error('No "Visits" tab found in ' + ss.getName());
  var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return { rows: [], tab: sh.getName(), source: ss.getName(), dated: 0, bad: [] };
  var vals = sh.getRange(1, 1, Math.min(lastRow, 20000), lastCol).getDisplayValues();   // as displayed: no date-parsing surprises
  var hd = visitsHeader_(vals);
  if (!hd) throw new Error('Visits tab "' + sh.getName() + '": could not find the header row (needs "Seller Id" and "RCA")');
  var c = visitsCols_(hd.hdr), rows = [], seen = {}, dated = 0, bad = [], lastWeek = '', lastDay = '';
  function cell(row, i) { return i >= 0 && i < row.length ? clean_(row[i]) : ''; }
  for (var r = hd.row + 1; r < vals.length; r++) {
    var row = vals[r], seller = cell(row, c.seller).toLowerCase();
    var wk = cell(row, c.week), dy = cell(row, c.day);
    if (wk && wk !== '-') lastWeek = wk;            // week / day are often merged cells: only the first row of a group has them
    if (dy && dy !== '-') lastDay = dy;
    if (seller.length < 6 || seller === '-') continue;
    var hubTxt = cell(row, c.hub), hub = hubLower[hubTxt.toLowerCase()] || '';
    if (!hub && sellerHub && sellerHub[seller]) hub = sellerHub[seller];
    if (!hub) hub = hubTxt;
    var modeTxt = cell(row, c.mode).toLowerCase(), rca = cell(row, c.rca), comments = cell(row, c.comments);
    var type = /site|visit/.test(modeTxt) ? 'visit' : (/call/.test(modeTxt) ? 'call' : '');
    if (!type) type = /^(belongs to|migrated to)/i.test(rca || comments) ? 'redirect' : 'logged';
    var sv = cell(row, c.solved).toUpperCase().charAt(0), solved = sv === 'Y' ? 'Y' : (sv === 'N' ? 'N' : '');
    var connected = !(rca.length < 90 && NOT_REACHED_RE.test(rca)) ? 1 : 0;
    var rawDate = cell(row, c.date);
    var date = parseVisitDate_(rawDate, wk || lastWeek, dy || lastDay);
    if (date) dated++; else if (bad.length < 5) bad.push(rawDate || '(blank)');
    var key = seller + '|' + date + '|' + type + '|' + rca.substr(0, 80);
    if (seen[key]) continue;
    seen[key] = true;
    rows.push([tr.city, hub, seller, date, wk || lastWeek, type, cell(row, c.person), solved, connected, rca,
               cell(row, c.next), comments, cell(row, c.dep), cell(row, c.reason), cell(row, c.sub), ss.getName()]);
  }
  return { rows: rows, tab: sh.getName(), source: ss.getName(), dated: dated, bad: bad, dateHeader: c.date >= 0 ? hd.hdr[c.date] : '(no date column found)' };
}

function buildVisitsPackage_(dataObj) {
  var hubLower = {};
  (dataObj ? Object.keys(dataObj) : HUB_ORDER).forEach(function(h){ hubLower[h.toLowerCase()] = h; });
  var sellerHub = dataObj ? sellerHubMap_(dataObj) : null;
  var rows = [], info = [];
  TRACKERS.forEach(function(tr) {
    try {
      var res = loadTrackerVisits_(tr, hubLower, sellerHub);
      rows = rows.concat(res.rows);
      info.push({ city: tr.city, rows: res.rows.length, undated: res.rows.filter(function(x){ return !x[3]; }).length, tab: res.tab, source: res.source });
    } catch (err) {
      info.push({ city: tr.city, rows: 0, error: String(err && err.message || err) });
    }
  });
  return { updated: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a'), rows: rows, info: info };
}

function refreshVisits_(dataObj) {
  var props = PropertiesService.getScriptProperties();
  try {
    saveCacheTo_(cacheSheet_(true, 'visits'), buildVisitsPackage_(dataObj));
    props.deleteProperty('LAST_VISITS_ERROR');
  } catch (err) {
    props.setProperty('LAST_VISITS_ERROR', new Date().toISOString() + ' - ' + (err && err.message || err));
    Logger.log('Call-outs refresh failed: ' + (err && err.message || err));
  }
}

// called from the dashboard page (google.script.run) - returns the stored call-outs
function getVisits() {
  var v = null;
  try { v = loadCacheFrom_(function(){ return cacheSheet_(false, 'visits'); }); } catch (e) { v = null; }
  if (!v) {
    var base = null;
    try { var p = loadCache_(); base = p && p.data; } catch (e2) { base = null; }
    v = buildVisitsPackage_(base);
    try { saveCacheTo_(cacheSheet_(true, 'visits'), v); } catch (e3) {}
  }
  return v;
}

// Run from the editor: shows, for every city tracker, whether the Visits tab and its columns are found
function checkVisits() {
  TRACKERS.forEach(function(tr) {
    try {
      var ss = SpreadsheetApp.openById(tr.id), sh = findVisitsSheet_(ss, tr.gid);
      if (!sh) { Logger.log(tr.city + ': NO Visits tab. Tabs: ' + ss.getSheets().map(function(s){ return s.getName(); }).join(' | ')); return; }
      var vals = sh.getRange(1, 1, Math.min(sh.getLastRow(), 20000), sh.getLastColumn()).getDisplayValues();
      var hd = visitsHeader_(vals);
      if (!hd) { Logger.log(tr.city + ': tab "' + sh.getName() + '" found but no header row with "Seller Id" + "RCA"'); return; }
      var c = visitsCols_(hd.hdr);
      var missing = Object.keys(c).filter(function(k){ return c[k] < 0; });
      var res = loadTrackerVisits_(tr, {}, null);
      Logger.log(tr.city + ': "' + ss.getName() + '" / tab "' + sh.getName() + '" | header row ' + (hd.row + 1) + ' | call-outs read: ' + res.rows.length + ' (with a readable date: ' + res.rows.filter(function(x){ return x[3]; }).length + ') | date column: "' + res.dateHeader + '"' + (res.bad.length ? ' | unreadable date examples: ' + res.bad.join(' ; ') : '') +
                 ' | columns not found: ' + (missing.length ? missing.join(', ') : 'none'));
    } catch (err) { Logger.log(tr.city + ': ERROR ' + (err && err.message || err)); }
  });
  var e = PropertiesService.getScriptProperties().getProperty('LAST_VISITS_ERROR');
  if (e) Logger.log('Last call-outs refresh problem: ' + e);
}

// Run from the editor: rebuilds ONLY the call-outs (takes seconds, no need to wait for the 4-minute full refresh)
function refreshVisitsNow() {
  var p = null;
  try { p = loadCache_(); } catch (e) { p = null; }
  refreshVisits_(p && p.data);
  var err = PropertiesService.getScriptProperties().getProperty('LAST_VISITS_ERROR');
  Logger.log(err ? 'Call-outs refresh problem: ' + err : 'Call-outs refreshed.');
}
