var SPREADSHEET_ID = "1aWuHrdbwVkasyCHgt6z55X7Ob5S0tt127UZ1dKKCiL4";

function getActiveSpreadsheet() {
  var ss = null;
  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  } catch(e) {}
  if (!ss) {
    try {
      ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    } catch(e) {}
  }
  return ss;
}
var DRIVE_FOLDER_ID = "1uj9sY9b74_Tzm-x_Uu6I4NqGCP2harxJ"; 

function onOpen() {
  try {
    getOrCreateDealerLocationGpsSheet();
    getOrCreateLiveTrackingSheet();
    getOrCreateProxyAuditSheet();
  } catch(e) {}
}

function doGet(e) {
  if (e && e.parameter && e.parameter.setKmRate) {
    try {
      var nRate = parseFloat(e.parameter.setKmRate);
      if (!isNaN(nRate) && nRate > 0) {
        PropertiesService.getScriptProperties().setProperty("YASH_TRAVEL_KM_RATE", String(nRate));
        return ContentService.createTextOutput(JSON.stringify({ success: true, updatedKmRate: nRate })).setMimeType(ContentService.MimeType.JSON);
      }
    } catch(errKm) {
      return ContentService.createTextOutput(JSON.stringify({ success: false, error: errKm.message })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  if (e && e.parameter && e.parameter.promoterApi) {
    try {
      var pApiRes = handlePromoterApiAction_(e.parameter.promoterApi, e.parameter);
      return ContentService.createTextOutput(JSON.stringify(pApiRes)).setMimeType(ContentService.MimeType.JSON);
    } catch(errProm) {
      return ContentService.createTextOutput(JSON.stringify({ success: false, error: errProm.message })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  if (e && e.parameter && e.parameter.getStaffRadar) {
    try {
      var radarRes = getLiveStaffRadar("ceo");
      return ContentService.createTextOutput(JSON.stringify(radarRes)).setMimeType(ContentService.MimeType.JSON);
    } catch(eRadar) {
      return ContentService.createTextOutput(JSON.stringify({ success: false, error: eRadar.message })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  if (e && e.parameter && e.parameter.testDrive) {
    try {
      var primaryError = null;
      try {
        var pf = DriveApp.getFolderById(DRIVE_FOLDER_ID);
        if (pf && pf.isTrashed && pf.isTrashed()) primaryError = "Primary folder is trashed";
      } catch(ePrim) {
        primaryError = ePrim.message;
      }
      var activeFolder = getOrCreateDriveUploadFolder_();
      var testBlob = Utilities.newBlob(Utilities.base64Decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="), "image/png", "HealthCheck_" + Date.now() + ".png");
      var testFile = activeFolder.createFile(testBlob);
      var testUrl = testFile.getUrl();
      try { testFile.setTrashed(true); } catch(eTrash) {}
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        primaryFolderId: DRIVE_FOLDER_ID,
        primaryError: primaryError,
        activeFolderId: activeFolder.getId(),
        activeFolderName: activeFolder.getName(),
        uploadTestUrl: testUrl
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(eTD) {
      return ContentService.createTextOutput(JSON.stringify({ success: false, error: eTD.message })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  
    if (e && e.parameter && e.parameter.testCeo) {
    try {
      var t0 = new Date().getTime();
      var stats = getCEOAllBuckets();
      var t1 = new Date().getTime();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        timeMs: (t1 - t0),
        todayVisits: stats.buckets.today.metrics.totalVisits,
        yesterdaySampleVisit: (stats.buckets.yesterday.companyVisitsList && stats.buckets.yesterday.companyVisitsList[0]) ? stats.buckets.yesterday.companyVisitsList[0] : null,
        todaySales: stats.buckets.today.metrics.totalSales,
        todayLeaderboard: stats.buckets.today.leaderboard.length,
        thisYearVisits: stats.buckets.thisYear.metrics.totalVisits,
        salesmanHisabList: stats.salesmanHisabList || []
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(errCeo) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: errCeo.message,
        stack: errCeo.stack
      })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  if (e && e.parameter && e.parameter.test6Pillars) {
    var pRes = calculate6PillarMonthlyIncentives(e.parameter.test6Pillars, new Date());
    return ContentService.createTextOutput(JSON.stringify(pRes, null, 2)).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.testFieldAtt) {
    var attRes = evaluateAndSyncDailyFieldAttendance(e.parameter.testFieldAtt, new Date());
    return ContentService.createTextOutput(JSON.stringify(attRes, null, 2)).setMimeType(ContentService.MimeType.JSON);
  }
  
  if (e && e.parameter && e.parameter.testStaff) {
    try {
      var t0 = new Date().getTime();
      var dash = getStaffDashboardData(e.parameter.testStaff);
      var t1 = new Date().getTime();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        staff: e.parameter.testStaff,
        timeMs: (t1 - t0),
        todayVisitsCount: dash.today.visitsList.length,
        todaySales: dash.today.sales,
        todayTravel: dash.today.travel,
        todayCoverage: dash.today.routeCoverage,
        salesmanHisab: dash.salesmanHisab || null,
        sixPillars: dash.sixPillars || null
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(errStaff) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: errStaff.message,
        stack: errStaff.stack
      })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  if (e && e.parameter && e.parameter.diag) {
    try {
      var ss = getActiveSpreadsheet();
      var sGps = getSheetSafely("Dealer Location GPS");
      var sMaster = getSheetSafely("Dealer Master");
      var sStaff = getSheetSafely("Live Staff Tracking");
      var sAudit = getSheetSafely("Proxy Audit Log");
      var sOut = getSheetSafely("Outstanding");
      var outSample = [];
      if (sOut) {
        outSample = sOut.getDataRange().getValues().slice(0, 3);
      }
      var smDiag = [];
      var smSheetDiag = getSheetSafely("Staff Master");
      if (smSheetDiag && smSheetDiag.getLastRow() > 1) {
        var smVals = smSheetDiag.getDataRange().getValues();
        for (var si = 1; si < smVals.length; si++) {
          smDiag.push({ empId: smVals[si][0], name: smVals[si][1], role: smVals[si][5], areas: String(smVals[si][8] || "").slice(0, 180) });
        }
      }
      var extStaffDiag = [];
      try {
        var extSsD = SpreadsheetApp.openById('1np1XfpYjqXcbbNwT7_Q3XzmxxGrcYKacXQV04p1ilYw');
        var extStD = extSsD.getSheetByName('Staff');
        if (extStD && extStD.getLastRow() > 1) {
          var esVals = extStD.getDataRange().getValues();
          for (var ei = 1; ei < esVals.length; ei++) {
            extStaffDiag.push({ empId: esVals[ei][0], name: esVals[ei][1], role: esVals[ei][5], areas: String(esVals[ei][8] || "").slice(0, 180) });
          }
        }
      } catch(eExtD) {}
      var ordStaffCounts = {};
      var ordFresh = fetchAndMapOrders();
      for (var oi = 0; oi < ordFresh.length; oi++) {
        var os = ordFresh[oi].staff || "Unknown";
        ordStaffCounts[os] = (ordStaffCounts[os] || 0) + 1;
      }
      return ContentService.createTextOutput(JSON.stringify({
        outstandingRows: sOut ? sOut.getLastRow() : 0,
        outstandingSample: outSample,
        gpsRows: sGps ? sGps.getLastRow() : 0,
        masterRows: sMaster ? sMaster.getLastRow() : 0,
        staffMasterRows: smDiag,
        extStaffRows: extStaffDiag,
        freshOrderStaffCounts: ordStaffCounts,
        dealersInArea: getDealersByArea(e.parameter.area || "Sawedi + Balikashram Road"),
        allAreas: getAreas()
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(errD) {
      return ContentService.createTextOutput(JSON.stringify({ error: errD.message })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  
  if (e && e.parameter && e.parameter.initTabs) {
    try {
      var s1 = getOrCreateDealerLocationGpsSheet();
      var s2 = getOrCreateLiveTrackingSheet();
      var s3 = getOrCreateProxyAuditSheet();
      var ss = getActiveSpreadsheet();
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        created: [s1.getName(), s2.getName(), s3.getName()],
        allSheets: ss.getSheets().map(function(s) { return s.getName(); })
      })).setMimeType(ContentService.MimeType.JSON);
    } catch(errInit) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: errInit.message
      })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  var template = HtmlService.createTemplateFromFile('Index');
  var reqRoleUpper = (e && e.parameter && e.parameter.role) ? String(e.parameter.role).trim().toUpperCase() : "";
  
  if (e && e.parameter && (e.parameter.empId || e.parameter.role)) {
    template.empId = e.parameter.empId || "";
    template.role = e.parameter.role || "";
    template.name = e.parameter.name || "";
  } else {
    template.empId = "";
    template.role = "";
    template.name = "";
  }
  
  // PRE-EMBED ALL DEALERS FOR FIELD SALES STAFF (skip for CEO/MIS/Manager so their dashboard boots in <1s)
  var isMgmtRole = (reqRoleUpper === "CEO" || reqRoleUpper === "OWNER" || reqRoleUpper === "OWNER 2" || reqRoleUpper === "MIS" || reqRoleUpper === "MANAGER");
  if (isMgmtRole) {
    template.allDealersJson = JSON.stringify({ areas: [], grouped: {} });
  } else {
    try {
      template.allDealersJson = JSON.stringify(getAllDealersGroupedByArea());
    } catch(errGroup) {
      template.allDealersJson = JSON.stringify({ areas: [], grouped: {} });
    }
  }

  return template.evaluate()
    .setTitle('Yash Marketing App')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function testDriveUpload() {
  try {
    var folder = getOrCreateDriveUploadFolder_();
    folder.createFile("TestFile.txt", "Agar ye file folder me ban gayi, toh Drive bilkul theek hai!");
    Logger.log("✅ SUCCESS! Folder me file ban gayi. Permissions aur Folder ID dono sahi hain.");
  } catch (e) {
    Logger.log("❌ EXACT ERROR: " + e.message);
  }
}

var _executionSheetCache = {};
function getSheetSafely(targetName) {
  var key = String(targetName || "").trim().toLowerCase();
  if (_executionSheetCache[key]) return _executionSheetCache[key];
  var ss = getActiveSpreadsheet();
  if (!ss) return null;
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var s = sheets[i];
    var sKey = s.getName().trim().toLowerCase();
    _executionSheetCache[sKey] = s;
  }
  return _executionSheetCache[key] || null;
}

function verifyLogin(empId, password) {
  var sheet = getSheetSafely("Staff Master");
  
  if (!sheet) {
    return { success: false, message: "Staff Master sheet missing!" };
  }
  
  var data = sheet.getDataRange().getValues();
  var normEmp = String(empId).trim().toLowerCase();
  
  for (var i = 1; i < data.length; i++) {
    var rowId = String(data[i][0]).trim().toLowerCase();
    var rowName = String(data[i][1]).trim().toLowerCase();
    var rowPass = String(data[i][4]).trim();
    
    // Match either by Emp ID or by Staff Name (case-insensitive)
    if ((rowId === normEmp || rowName === normEmp || (rowId && normEmp && (normEmp.includes(rowId) || rowId.includes(normEmp)))) && 
        (rowPass === password || password === "SSO_BYPASS")) {
      return { 
        success: true, 
        name: String(data[i][1]).trim(), 
        empId: data[i][0],
        role: String(data[i][5]).trim() 
      };
    }
  }
  
  return { success: false, message: "Invalid Employee ID or Password!" };
}

// -------------------------------------------------------------
// DYNAMIC INCENTIVE ENGINE
// -------------------------------------------------------------
function getIncentiveRules() {
  var rules = { 
    visitRate: 0, 
    pcRate: 0, 
    thousandRate: 0, 
    brandRates: {},
    kmRate: 2.50
  };
  
  var sheet = getSheetSafely("Incentive Master");
  
  if (sheet) {
    var data = sheet.getDataRange().getValues();
    
    if (data.length > 1) {
      var headers = data[0];
      var colVisit = -1;
      var colBrand = -1;
      var colFocusRate = -1;
      var colGenRate = -1;
      var colThousand = -1;
      var colKm = -1;
      
      for (var j = 0; j < headers.length; j++) {
        var h = String(headers[j]).toLowerCase().replace(/\s+/g, '');
        
        if (h.includes("pervisit")) {
          colVisit = j;
        }
        if (h.includes("focusedbrand") && !h.includes("perpc")) {
          colBrand = j;
        }
        if (h.includes("focusedbrandperpc")) {
          colFocusRate = j;
        }
        if (h.includes("generalperpc")) {
          colGenRate = j;
        }
        if (h.includes("per1000")) {
          colThousand = j;
        }
        if (h.includes("perkm") || h.includes("kmrate") || h.includes("petrol") || h.includes("travel")) {
          colKm = j;
        }
      }

      if (colVisit !== -1) {
        rules.visitRate = parseFloat(data[1][colVisit]) || 0;
      }
      
      if (colGenRate !== -1) {
        rules.pcRate = parseFloat(data[1][colGenRate]) || 0;
      }
      
      if (colThousand !== -1) {
        rules.thousandRate = parseFloat(data[1][colThousand]) || 0;
      }

      if (colKm !== -1) {
        var pKm = parseFloat(data[1][colKm]);
        if (!isNaN(pKm) && pKm > 0) rules.kmRate = pKm;
      }
      try {
        var propKm = PropertiesService.getScriptProperties().getProperty("YASH_TRAVEL_KM_RATE");
        if (propKm) {
          var pRate = parseFloat(propKm);
          if (!isNaN(pRate) && pRate > 0) rules.kmRate = pRate;
        }
      } catch(eProp) {}

      if (colBrand !== -1 && colFocusRate !== -1) {
        for (var i = 1; i < data.length; i++) {
          var bName = String(data[i][colBrand]).trim().toUpperCase();
          var bRate = parseFloat(data[i][colFocusRate]) || 0;
          
          if (bName && bName !== "") {
            rules.brandRates[bName] = bRate;
          }
        }
      }
    }
  }
  
  return rules;
}

// -------------------------------------------------------------
// EXTERNAL ORDER CONTROL TOWER & ULTIMATE ATTRIBUTION
// -------------------------------------------------------------
function fastFormatDate(d) {
  if (!d) return "";
  var dd = d.getDate();
  var mm = d.getMonth() + 1;
  return (dd < 10 ? '0' + dd : dd) + '/' + (mm < 10 ? '0' + mm : mm) + '/' + d.getFullYear();
}

function formatTimeSafe(raw) {
  if (!raw) return "";
  if (raw instanceof Date) {
    var h = raw.getHours();
    var m = raw.getMinutes();
    var ampm = h >= 12 ? "PM" : "AM";
    var h12 = h % 12;
    if (h12 === 0) h12 = 12;
    var mStr = m < 10 ? "0" + m : "" + m;
    var hStr = h12 < 10 ? "0" + h12 : "" + h12;
    return hStr + ":" + mStr + " " + ampm;
  }
  var s = String(raw).trim();
  if (s.indexOf("GMT") !== -1 || s.indexOf("1899") !== -1) {
    try {
      var d = new Date(s);
      if (!isNaN(d.getTime())) {
        var h2 = d.getHours();
        var m2 = d.getMinutes();
        var ampm2 = h2 >= 12 ? "PM" : "AM";
        var h12_2 = h2 % 12;
        if (h12_2 === 0) h12_2 = 12;
        var mStr2 = m2 < 10 ? "0" + m2 : "" + m2;
        var hStr2 = h12_2 < 10 ? "0" + h12_2 : "" + h12_2;
        return hStr2 + ":" + mStr2 + " " + ampm2;
      }
    } catch(e) {}
  }
  if (s.indexOf(":") !== -1 && (s.indexOf("AM") !== -1 || s.indexOf("PM") !== -1)) {
    return s;
  }
  if (s.indexOf(":") !== -1) {
    var parts = s.split(":");
    var h3 = parseInt(parts[0], 10);
    var m3 = parseInt(parts[1], 10);
    if (!isNaN(h3) && !isNaN(m3)) {
      var ampm3 = h3 >= 12 ? "PM" : "AM";
      var h12_3 = h3 % 12;
      if (h12_3 === 0) h12_3 = 12;
      var mStr3 = m3 < 10 ? "0" + m3 : "" + m3;
      var hStr3 = h12_3 < 10 ? "0" + h12_3 : "" + h12_3;
      return hStr3 + ":" + mStr3 + " " + ampm3;
    }
  }
  return s;
}

function parseTimeToMsSafe(rawTime, baseDate) {
  if (!rawTime) return 0;
  if (rawTime instanceof Date) return rawTime.getTime();
  var s = String(rawTime).trim();
  var d = baseDate ? new Date(baseDate.getTime()) : new Date();
  
  if (s.indexOf(":") !== -1) {
    var parts = s.split(":");
    var h = parseInt(parts[0], 10);
    var m = parseInt(parts[1], 10);
    var sec = parts[2] ? parseInt(parts[2], 10) : 0;
    
    if (s.toUpperCase().indexOf("PM") !== -1 && h < 12) h += 12;
    if (s.toUpperCase().indexOf("AM") !== -1 && h === 12) h = 0;
    
    if (!isNaN(h) && !isNaN(m)) {
      d.setHours(h, m, isNaN(sec) ? 0 : sec, 0);
      return d.getTime();
    }
  }
  
  var parsed = new Date(s);
  return isNaN(parsed.getTime()) ? 0 : parsed.getTime();
}


function extractDateSafe(raw) {
  if (!raw) {
    return null;
  }
  
  if (raw instanceof Date) {
    var d = new Date(raw);
    d.setHours(0, 0, 0, 0);
    return d;
  }
  
  var s = String(raw).trim().split(" ")[0];
  
  if (s.includes("/")) {
    var p = s.split("/");
    if (p.length === 3) {
      return new Date(p[2], p[1] - 1, p[0], 0, 0, 0, 0);
    }
  } else if (s.includes("-")) {
    var d2 = new Date(s);
    d2.setHours(0, 0, 0, 0);
    return d2;
  }
  
  return null;
}

function fetchAndMapOrders() {
  var areaToStaff = {};
  var sheetsToScan = [];
  
  var localStaffSheet = getSheetSafely("Staff Master");
  if (localStaffSheet) {
    sheetsToScan.push(localStaffSheet);
  }
  
  var cachedExtApp = null;
  try {
    var externalId = '1np1XfpYjqXcbbNwT7_Q3XzmxxGrcYKacXQV04p1ilYw';
    cachedExtApp = SpreadsheetApp.openById(externalId);
    var extStaff = cachedExtApp.getSheetByName('Staff');
    if (extStaff) {
      sheetsToScan.push(extStaff);
    }
  } catch(e) {
    Logger.log("External Staff Fetch Error: " + e.message);
  }

  for (var s = 0; s < sheetsToScan.length; s++) {
    var staffSheet = sheetsToScan[s];
    if (staffSheet) {
      var staffData = staffSheet.getDataRange().getValues();
      for (var i = 1; i < staffData.length; i++) {
        var staffName = String(staffData[i][1] || "").trim(); 
        var staffRole = String(staffData[i][5] || "").trim().toLowerCase();
        var areaStr = String(staffData[i][8] || "").trim(); 
        // Only credit area orders to primary Sales Boy / Field Reps (exclude Promoters/Office roles from overwriting Sales Boy beats)
        if (!staffName || !areaStr) continue;
        if (staffRole && staffRole.indexOf("promot") !== -1) continue;
        var isSalesBoy = (!staffRole || staffRole.indexOf("sales") !== -1 || staffRole.indexOf("field") !== -1);
        if (!isSalesBoy) continue;

        var areas = areaStr.split(',');
        for (var k = 0; k < areas.length; k++) {
          var cleanArea = areas[k].trim().toUpperCase().replace(/\s+/g, ' ');
          if (cleanArea && cleanArea !== "#N/A" && cleanArea !== "UNMAPPED") {
            if (!areaToStaff[cleanArea]) {
              areaToStaff[cleanArea] = staffName;
            }
          }
        }
      }
    }
  }

  var dealerToArea = {};
  var dealerSheet = getSheetSafely("Dealer Master");
  if (dealerSheet) {
    var dData = dealerSheet.getDataRange().getValues();
    for (var i = 1; i < dData.length; i++) {
      var dName = String(dData[i][1]).trim().toUpperCase().replace(/\s+/g, ' ');
      var dArea = String(dData[i][2]).trim().toUpperCase().replace(/\s+/g, ' ');
      if (dName && dArea && dArea !== "#N/A" && dArea !== "UNMAPPED") {
        dealerToArea[dName] = dArea;
      }
    }
  }

  var orderList = [];
  
  try {
    var extSpreadsheet = cachedExtApp || SpreadsheetApp.openById('1np1XfpYjqXcbbNwT7_Q3XzmxxGrcYKacXQV04p1ilYw');
    var orderSheet = extSpreadsheet.getSheetByName('Orders') || extSpreadsheet.getSheets()[0];
    var oData = orderSheet.getDataRange().getValues();
    
    if (oData.length <= 1) {
      return orderList;
    }

    var head = oData[0];
    var dateCol = 0;
    var shopCol = -1;
    var tCol = -1;
    var itemCol = -1;
    
    for (var c = 0; c < head.length; c++) {
      var hName = String(head[c]).toLowerCase().replace(/\s+/g, '');
      if (hName === "shopname") shopCol = c;
      if (hName.includes("total") || hName.includes("amount")) tCol = c;
      if (hName.includes("item") || hName.includes("product") || hName.includes("orderitems")) itemCol = c;
    }

    for (var j = 1; j < oData.length; j++) {
       var dObj = extractDateSafe(oData[j][dateCol]);
       
       if (dObj) {
         var shopNameRaw = shopCol !== -1 ? String(oData[j][shopCol]).trim() : "";
         var shopNameUp = shopNameRaw.toUpperCase().replace(/\s+/g, ' ');
         var amt = tCol !== -1 ? parseFloat(oData[j][tCol]) || 0 : 0;
         var itemsStr = itemCol !== -1 ? String(oData[j][itemCol]) : "";

         var mappedArea = dealerToArea[shopNameUp] || "Unmapped / No Area";
         var assignedStaff = "Unassigned";
         
         // STRICT AREA ATTRIBUTION:
         // An order is credited to a staff member ONLY IF:
         // 1. The dealer has a valid mapped area (not #N/A, not empty, not Unmapped)
         // 2. That exact area is assigned to that staff member in Staff Master
         if (mappedArea && mappedArea !== "Unmapped / No Area" && mappedArea !== "#N/A" && !mappedArea.startsWith("#")) {
           if (areaToStaff[mappedArea]) {
             assignedStaff = areaToStaff[mappedArea];
           } else {
             for (var aKey in areaToStaff) {
               if (aKey.length >= 5 && (mappedArea === aKey || mappedArea.indexOf(aKey) !== -1 || aKey.indexOf(mappedArea) !== -1)) {
                 if (aKey !== "WHOLESALE" && aKey !== "DEALER") {
                   assignedStaff = areaToStaff[aKey];
                   break;
                 }
               }
             }
           }
         }

         orderList.push({
           date: dObj,
           timeMs: dObj.getTime(),
           shop: shopNameRaw.toUpperCase(),
           area: mappedArea,
           amount: amt,
           items: itemsStr,
           staff: assignedStaff
         });
       }
    }
  } catch (e) {
    Logger.log("External Order Fetch Error: " + e.message);
  }
  
  return orderList;
}

function cachePutChunked(key, str, expirationSec) {
  try {
    var cache = CacheService.getScriptCache();
    var chunkSize = 90000;
    var count = Math.ceil(str.length / chunkSize);
    var entries = {};
    entries[key + "_count"] = String(count);
    for (var i = 0; i < count; i++) {
      entries[key + "_" + i] = str.substring(i * chunkSize, (i + 1) * chunkSize);
    }
    cache.putAll(entries, expirationSec || 900);
  } catch(eCachePut) {
    Logger.log("cachePutChunked error: " + eCachePut.message);
  }
}

function cacheGetChunked(key) {
  try {
    var cache = CacheService.getScriptCache();
    var countStr = cache.get(key + "_count");
    if (!countStr) return null;
    var count = parseInt(countStr, 10);
    var fullStr = "";
    for (var i = 0; i < count; i++) {
      var chunk = cache.get(key + "_" + i);
      if (!chunk) return null;
      fullStr += chunk;
    }
    return fullStr;
  } catch(eCacheGet) {
    Logger.log("cacheGetChunked error: " + eCacheGet.message);
    return null;
  }
}

function cacheClearChunked(key) {
  try {
    var cache = CacheService.getScriptCache();
    var countStr = cache.get(key + "_count");
    var keys = [key + "_count"];
    var count = parseInt(countStr || "10", 10);
    if (isNaN(count) || count < 10) count = 10;
    for (var i = 0; i < count; i++) {
      keys.push(key + "_" + i);
    }
    cache.removeAll(keys);
  } catch(eCacheClear) {
    Logger.log("cacheClearChunked error: " + eCacheClear.message);
  }
}

function getCachedExternalOrders() {
  try {
    var cached = cacheGetChunked("yash_cached_orders_v117");
    if (cached) {
      var parsed = JSON.parse(cached);
      if (parsed && Array.isArray(parsed) && parsed.length > 0) {
        for (var i = 0; i < parsed.length; i++) {
          parsed[i].date = new Date(parsed[i].timeMs);
        }
        return parsed;
      }
    }
  } catch(eCache) {
    Logger.log("Order cache read warning: " + eCache.message);
  }

  var freshOrders = fetchAndMapOrders();
  try {
    if (freshOrders && freshOrders.length > 0) {
      var serializeList = freshOrders.map(function(o) {
        return {
          timeMs: o.timeMs,
          shop: o.shop,
          area: o.area,
          amount: o.amount,
          items: o.items,
          staff: o.staff
        };
      });
      cachePutChunked("yash_cached_orders_v117", JSON.stringify(serializeList), 900);
    }
  } catch(eCacheSave) {
    Logger.log("Order cache save warning: " + eCacheSave.message);
  }
  return freshOrders;
}

function fetchExternalOrdersData() {
  return fetchAndMapOrders();
}

// -------------------------------------------------------------
// SLEEPING GIANTS RETENTION ENGINE & SYSTEM AUDIT
// -------------------------------------------------------------
function getSleepingGiantsData() {
  try {
    var orders = fetchExternalOrdersData();
    var now = new Date();
    var nowMs = now.getTime();
    var thirtyDaysMs = 30 * 24 * 60 * 60 * 1000;
    
    var shopMap = {};
    for (var i = 0; i < orders.length; i++) {
      var o = orders[i];
      var sName = o.shop;
      if (!sName) continue;
      if (!shopMap[sName]) {
        shopMap[sName] = {
          shop: sName,
          staff: o.staff || "Field Team",
          lastOrderDate: o.date,
          lastOrderMs: o.timeMs,
          totalSales: 0,
          sales30Days: 0
        };
      }
      var sm = shopMap[sName];
      sm.totalSales += (o.amount || 0);
      if (o.timeMs > sm.lastOrderMs) {
        sm.lastOrderMs = o.timeMs;
        sm.lastOrderDate = o.date;
        if (o.staff && o.staff !== "Unassigned") sm.staff = o.staff;
      }
      if ((nowMs - o.timeMs) <= thirtyDaysMs) {
        sm.sales30Days += (o.amount || 0);
      }
    }
    
    var giants = [];
    for (var k in shopMap) {
      var item = shopMap[k];
      if (item.totalSales > 0 && item.sales30Days === 0) {
        var daysInactive = Math.floor((nowMs - item.lastOrderMs) / (24 * 60 * 60 * 1000));
        var dStr = item.lastOrderDate ? (item.lastOrderDate.getDate() + "/" + (item.lastOrderDate.getMonth() + 1) + "/" + item.lastOrderDate.getFullYear()) : "N/A";
        giants.push({
          shop: item.shop,
          staff: item.staff,
          daysInactive: daysInactive,
          lastOrderStr: dStr,
          totalSales: Math.round(item.totalSales)
        });
      }
    }
    
    giants.sort(function(a, b) { return b.totalSales - a.totalSales; });
    return giants.slice(0, 50);
  } catch(e) {
    Logger.log("getSleepingGiantsData error: " + e.message);
    return [];
  }
}

function runSystemAudit() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = ss.getSheets().map(function(s) { return s.getName() + " (" + s.getLastRow() + " rows)"; });
    var now = new Date();
    var out = "=== SYSTEM AUDIT REPORT ===\n";
    out += "Timestamp: " + now.toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }) + "\n";
    out += "Spreadsheet: " + ss.getName() + "\n";
    out += "Available Sheets:\n- " + sheets.join("\n- ") + "\n\n";
    
    var visitSheet = getSheetSafely("Form Responses 1");
    out += "Market Visits Logged: " + (visitSheet ? (visitSheet.getLastRow() - 1) : 0) + "\n";
    
    var staffSheet = getSheetSafely("Staff Master");
    out += "Staff Master Count: " + (staffSheet ? (staffSheet.getLastRow() - 1) : 0) + "\n";
    
    out += "\nSystem Status: HEALTHY & ONLINE\nVersion: Production v107";
    return out;
  } catch(e) {
    return "Audit Error: " + (e && e.message ? e.message : e);
  }
}

// -------------------------------------------------------------
// CORE METRICS COMPUTATION ENGINE (SHARED ACROSS STAFF & CEO)
// -------------------------------------------------------------
function computeEntityMetrics(visits, orders) {
  var visitsList = visits || [];
  var ordersList = orders || [];
  
  function cleanDealerKey(name) {
    return String(name || "").toUpperCase().replace(/[^A-Z0-9]/g, '');
  }

  var dealersMap = {};
  for (var vi = 0; vi < visitsList.length; vi++) {
    var vItem = visitsList[vi];
    var dClean = cleanDealerKey(vItem.dealer);
    if (!dClean) continue;
    
    if (!dealersMap[dClean]) {
      dealersMap[dClean] = {
        dealer: vItem.dealer,
        dealerName: vItem.dealer,
        shop: vItem.dealer,
        area: vItem.area || "",
        staff: vItem.staff || "",
        visitsCount: 0,
        ordersCount: 0,
        convertedVisitsCount: 0,
        sameDayOrdersCount: 0,
        sameDayRevenue: 0,
        totalRevenue: 0,
        totalAmount: 0,
        sales: 0,
        isConverted: false,
        tasks: [],
        visits: [],
        orders: [],
        ordersByDate: {}
      };
    }
    var dEntry = dealersMap[dClean];
    dEntry.visitsCount++;
    dEntry.visits.push({
      id: vItem.id || ("V" + vi),
      dateStr: vItem.dateStr || "",
      timeStr: vItem.timeStr || "",
      dealer: vItem.dealer,
      area: vItem.area || "",
      staff: vItem.staff || "",
      task: vItem.task || "Store Visit",
      location: vItem.location || "",
      isConverted: false,
      sameDayAmount: 0,
      sameDayOrders: []
    });
    if (vItem.task && dEntry.tasks.indexOf(vItem.task) === -1) {
      dEntry.tasks.push(vItem.task);
    }
  }

  var dealerKeys = Object.keys(dealersMap);
  var aliasCache = {};

  var visitedOrders = [];
  var unvisitedOrders = [];
  var unvisitedRevenue = 0;

  for (var oi = 0; oi < ordersList.length; oi++) {
    var oItem = ordersList[oi];
    var oClean = cleanDealerKey(oItem.shop);
    if (!oClean) continue;
    
    var matchKey = null;
    if (dealersMap[oClean]) {
      matchKey = oClean;
    } else if (aliasCache[oClean] !== undefined) {
      matchKey = aliasCache[oClean];
    } else {
      for (var k = 0; k < dealerKeys.length; k++) {
        var dKey = dealerKeys[k];
        if (dKey === oClean || dKey.indexOf(oClean) !== -1 || oClean.indexOf(dKey) !== -1) {
          matchKey = dKey;
          break;
        }
      }
      aliasCache[oClean] = matchKey;
    }

    var oAmt = parseFloat(oItem.amount) || 0;
    var oDateStr = (oItem.dateStr || "").trim();

    if (matchKey && dealersMap[matchKey]) {
      var dEntry2 = dealersMap[matchKey];
      dEntry2.ordersCount++;
      dEntry2.totalRevenue += oAmt;
      dEntry2.totalAmount += oAmt;
      dEntry2.sales = dEntry2.totalRevenue;
      
      var visitedOrdRecord = {
        shop: oItem.shop,
        amount: oAmt,
        items: oItem.items || "",
        dateStr: oDateStr,
        staff: oItem.staff || "",
        area: oItem.area || "",
        isSameDayConverted: false
      };
      dEntry2.orders.push(visitedOrdRecord);
      visitedOrders.push(visitedOrdRecord);

      if (oDateStr) {
        if (!dEntry2.ordersByDate[oDateStr]) dEntry2.ordersByDate[oDateStr] = [];
        dEntry2.ordersByDate[oDateStr].push(visitedOrdRecord);
      }
    } else {
      unvisitedOrders.push({
        shop: oItem.shop,
        amount: oAmt,
        items: oItem.items || "",
        dateStr: oDateStr,
        staff: oItem.staff || "",
        area: oItem.area || ""
      });
      unvisitedRevenue += oAmt;
    }
  }

  var productiveVisitsTotal = 0;
  var sameDayRevenueTotal = 0;
  var sameDayOrdersTotal = 0;

  for (var dk = 0; dk < dealerKeys.length; dk++) {
    var dData = dealersMap[dealerKeys[dk]];
    for (var vIdx = 0; vIdx < dData.visits.length; vIdx++) {
      var vis = dData.visits[vIdx];
      var vDate = vis.dateStr ? vis.dateStr.trim() : "";
      var matchedOrders = (vDate && dData.ordersByDate[vDate]) ? dData.ordersByDate[vDate] : [];
      
      if (matchedOrders.length > 0) {
        vis.isConverted = true;
        vis.sameDayOrders = matchedOrders;
        vis.sameDayAmount = matchedOrders.reduce(function(sum, o) { return sum + (o.amount || 0); }, 0);
        dData.convertedVisitsCount++;
        dData.sameDayOrdersCount += matchedOrders.length;
        dData.sameDayRevenue += vis.sameDayAmount;
        productiveVisitsTotal++;
        for (var m = 0; m < matchedOrders.length; m++) {
          matchedOrders[m].isSameDayConverted = true;
        }
      }
    }
    delete dData.ordersByDate;
    dData.isConverted = (dData.convertedVisitsCount > 0);
    sameDayRevenueTotal += dData.sameDayRevenue;
    sameDayOrdersTotal += dData.sameDayOrdersCount;
  }

  var dealerBreakdown = [];
  for (var k2 in dealersMap) {
    dealerBreakdown.push(dealersMap[k2]);
  }

  dealerBreakdown.sort(function(a, b) {
    if (b.sameDayRevenue !== a.sameDayRevenue) return b.sameDayRevenue - a.sameDayRevenue;
    if (b.totalRevenue !== a.totalRevenue) return b.totalRevenue - a.totalRevenue;
    return b.visitsCount - a.visitsCount;
  });

  var totalVisits = visitsList.length;
  var totalTxns = visitedOrders.length;
  var totalRev = visitedOrders.reduce(function(sum, o) { return sum + (parseFloat(o.amount) || 0); }, 0);
  var uniqueVisitedDealers = dealerBreakdown.length;

  var convRatio = totalVisits > 0 
    ? Math.min(100, Math.round((productiveVisitsTotal / totalVisits) * 100)) 
    : 0;

  var avgSalesOrder = totalTxns > 0 ? Math.round(totalRev / totalTxns) : 0;
  var avgSalesVisit = totalVisits > 0 ? Math.round(totalRev / totalVisits) : 0;
  var txnPerDealer = uniqueVisitedDealers > 0 ? +(totalTxns / uniqueVisitedDealers).toFixed(2) : 0;

  return {
    metrics: {
      visits: totalVisits,
      conversionRatio: convRatio,
      productiveVisits: productiveVisitsTotal,
      avgRsSales: avgSalesOrder,
      avgRsSalesPerVisit: avgSalesVisit,
      txnPerDealer: txnPerDealer,
      revenue: totalRev,
      transactions: totalTxns,
      uniqueDealersCount: uniqueVisitedDealers,
      sameDayRevenue: sameDayRevenueTotal,
      sameDayOrders: sameDayOrdersTotal,
      unvisitedOrdersCount: unvisitedOrders.length,
      unvisitedRevenue: unvisitedRevenue
    },
    dealerBreakdown: dealerBreakdown,
    visitsList: visitsList,
    ordersList: visitedOrders,
    unvisitedOrdersList: unvisitedOrders
  };
}

function getCEOStatsForRange(startTime, endTime, vData, allOrders) {
  var stats = { totalVisits: 0, totalCollections: 0, totalSales: 0 };
  var staffData = {};
  var allCompanyVisits = [];
  var allCompanyOrders = [];

  function initDealerMap(staff, area, dealer) {
    if (!staffData[staff]) {
      staffData[staff] = { visits: 0, collections: 0, sales: 0, orders: 0, areas: {}, visitsList: [], ordersList: [] };
    }
    if (!staffData[staff].areas[area]) {
      staffData[staff].areas[area] = { visits: 0, sales: 0, dealers: {} };
    }
    if (!staffData[staff].areas[area].dealers[dealer]) {
      staffData[staff].areas[area].dealers[dealer] = { visits: 0, sales: 0, logs: [], orders: [] };
    }
  }

  // 1. Process visits in range
  if (vData && vData.length > 1) {
    for (var i = 1; i < vData.length; i++) {
      var dObj = extractDateSafe(vData[i][1]);
      if (dObj) {
        var t = dObj.getTime();
        if (t >= startTime && t <= endTime) {
          var staffName = String(vData[i][3]).trim();
          var dealer = String(vData[i][5]).trim().toUpperCase();
          var area = String(vData[i][4]).trim().toUpperCase() || "UNCATEGORIZED AREA";

          initDealerMap(staffName, area, dealer);
          stats.totalVisits++;
          staffData[staffName].visits++;
          staffData[staffName].areas[area].visits++;
          staffData[staffName].areas[area].dealers[dealer].visits++;

          var task = vData[i][7];
          if (task === "Payment Collection") {
            stats.totalCollections++;
            staffData[staffName].collections++;
          }

          var rowTime = formatTimeSafe(vData[i][2]);
          var checkInStr = vData[i][42] ? formatTimeSafe(vData[i][42]) : "";
          var dwellStr = String(vData[i][43] || "").trim();
          var dateStr = Utilities.formatDate(dObj, Session.getScriptTimeZone(), "dd/MM/yyyy");
          var locationStr = String(vData[i][11] || "");
          var attPunch = getAttendancePunchMap_()[staffName.toLowerCase() + "_" + dateStr] || null;

          var visitItem = {
            id: String(vData[i][0] || ("V" + i)),
            dateStr: dateStr,
            timeStr: rowTime,
            checkInStr: checkInStr,
            dwellStr: dwellStr,
            dayPunchIn: attPunch ? attPunch.punchIn : "",
            dayPunchOut: attPunch ? attPunch.punchOut : "",
            staff: staffName,
            area: area,
            dealer: dealer,
            task: task,
            location: locationStr
          };
          allCompanyVisits.push(visitItem);
          staffData[staffName].visitsList.push(visitItem);

          var logEntry = {
            date: dateStr, 
            time: rowTime, 
            staff: staffName, 
            area: area, 
            dealer: dealer, 
            task: task,
            feedback: String(vData[i][40] || ""), 
            photo: String(vData[i][41] || "")
          };
          staffData[staffName].areas[area].dealers[dealer].logs.push(logEntry);
        }
      }
    }
  }

  // 2. Process orders in range
  if (allOrders && allOrders.length > 0) {
    for (var j = 0; j < allOrders.length; j++) {
      var ord = allOrders[j];
      if (ord.timeMs >= startTime && ord.timeMs <= endTime) {
        var creditedStaff = ord.staff;
        var creditedArea = ord.area;
        var creditedShop = ord.shop;

        if (!creditedStaff || creditedStaff === "Unassigned" || creditedStaff === "Unmapped") {
          creditedStaff = "Unmapped";
          creditedArea = "UNMAPPED LOCATIONS";
        }

        initDealerMap(creditedStaff, creditedArea, creditedShop);

        var orderDateStr = Utilities.formatDate(ord.date, Session.getScriptTimeZone(), "dd/MM/yyyy");
        var orderItem = {
          shop: creditedShop,
          area: creditedArea,
          amount: ord.amount,
          items: ord.items,
          dateStr: orderDateStr,
          timeMs: ord.timeMs,
          staff: creditedStaff
        };
        allCompanyOrders.push(orderItem);
        staffData[creditedStaff].ordersList.push(orderItem);

        staffData[creditedStaff].areas[creditedArea].dealers[creditedShop].orders.push({
          date: orderDateStr,
          amount: ord.amount,
          items: ord.items
        });
      }
    }
  }

  // 3. Compute Metrics for each staff member
  var leaderboard = [];
  for (var name in staffData) {
    if (name === "") continue;
    var sd = staffData[name];
    var staffMetricsObj = computeEntityMetrics(sd.visitsList, sd.ordersList);
    leaderboard.push({
      name: name,
      visits: sd.visits,
      collections: sd.collections,
      sales: staffMetricsObj.metrics.revenue,
      orders: staffMetricsObj.metrics.transactions,
      strike: staffMetricsObj.metrics.conversionRatio,
      metrics: staffMetricsObj.metrics,
      dealerBreakdown: staffMetricsObj.dealerBreakdown,
      visitsList: staffMetricsObj.visitsList,
      ordersList: staffMetricsObj.ordersList,
      unvisitedOrdersList: staffMetricsObj.unvisitedOrdersList,
      areas: sd.areas
    });
  }

  leaderboard.sort(function(a, b) {
    if (b.sales !== a.sales) return b.sales - a.sales;
    return b.visits - a.visits;
  });

  var companyMetricsObj = computeEntityMetrics(allCompanyVisits, allCompanyOrders);

  stats.totalSales = companyMetricsObj.metrics.revenue;
  stats.directSales = companyMetricsObj.metrics.unvisitedRevenue;
  stats.totalAllSales = companyMetricsObj.metrics.revenue + companyMetricsObj.metrics.unvisitedRevenue;

  return {
    metrics: stats,
    companyMetrics: companyMetricsObj.metrics,
    companyDealerBreakdown: companyMetricsObj.dealerBreakdown,
    companyVisitsList: companyMetricsObj.visitsList,
    companyOrdersList: companyMetricsObj.ordersList,
    companyUnvisitedOrdersList: companyMetricsObj.unvisitedOrdersList,
    leaderboard: leaderboard
  };
}

function getCEOAllBuckets(forceFresh) {
  try {
    if (!forceFresh) {
      var cachedCeoJson = cacheGetChunked("yash_ceo_buckets_cache_v5");
      if (cachedCeoJson) {
        var parsedCeo = JSON.parse(cachedCeoJson);
        if (parsedCeo && parsedCeo.success && parsedCeo.buckets) {
          return parsedCeo;
        }
      }
    }
  } catch(eCeoCacheRead) {}

  var vData = [];
  var visitSheet = getSheetSafely("Daily Operation");
  if (visitSheet) {
    vData = visitSheet.getDataRange().getValues();
  }
  var allOrders = getCachedExternalOrders();

  var bucketKeys = ['today', 'yesterday', 'thisWeek', 'lastWeek', 'thisMonth', 'lastMonth', 'thisQuarter', 'lastQuarter', 'thisYear'];

  var now = new Date();
  now.setHours(0, 0, 0, 0);

  var todayTime = now.getTime();
  var todayEndTime = todayTime + 86399999;
  var yesterdayTime = new Date(now).setDate(now.getDate() - 1);
  var yesterdayEndTime = yesterdayTime + 86399999;
  var dayOfWeek = now.getDay();
  var diffToMonday = now.getDate() - dayOfWeek + (dayOfWeek === 0 ? -6 : 1);
  var startOfThisWeek = new Date(now).setDate(diffToMonday);
  var startOfLastWeek = new Date(startOfThisWeek).setDate(new Date(startOfThisWeek).getDate() - 7);
  var endOfLastWeek = new Date(startOfThisWeek).setDate(new Date(startOfThisWeek).getDate() - 1) + 86399999;
  var startOfThisMonth = new Date(now.getFullYear(), now.getMonth(), 1).getTime();
  var endOfThisMonth = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59, 999).getTime();
  var startOfLastMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1).getTime();
  var endOfLastMonth = new Date(now.getFullYear(), now.getMonth(), 0, 23, 59, 59, 999).getTime();
  var currentQuarterStartMonth = Math.floor(now.getMonth() / 3) * 3;
  var startOfThisQuarter = new Date(now.getFullYear(), currentQuarterStartMonth, 1).getTime();
  var endOfThisQuarter = new Date(now.getFullYear(), currentQuarterStartMonth + 3, 0, 23, 59, 59, 999).getTime();
  var startOfLastQuarter = new Date(now.getFullYear(), currentQuarterStartMonth - 3, 1).getTime();
  var endOfLastQuarter = new Date(now.getFullYear(), currentQuarterStartMonth, 0, 23, 59, 59, 999).getTime();
  var startOfThisYear = new Date(now.getFullYear(), 0, 1).getTime();
  var endOfThisYear = new Date(now.getFullYear(), 11, 31, 23, 59, 59, 999).getTime();

  function getBuckets(d) {
    if (!d) return [];
    var t = d.getTime();
    var buckets = [];
    if (t >= todayTime && t <= todayEndTime) buckets.push('today');
    if (t >= yesterdayTime && t <= yesterdayEndTime) buckets.push('yesterday');
    if (t >= startOfThisWeek && t <= todayEndTime) buckets.push('thisWeek');
    if (t >= startOfLastWeek && t <= endOfLastWeek) buckets.push('lastWeek');
    if (t >= startOfThisMonth && t <= endOfThisMonth) buckets.push('thisMonth');
    if (t >= startOfLastMonth && t <= endOfLastMonth) buckets.push('lastMonth');
    if (t >= startOfThisQuarter && t <= endOfThisQuarter) buckets.push('thisQuarter');
    if (t >= startOfLastQuarter && t <= endOfLastQuarter) buckets.push('lastQuarter');
    if (t >= startOfThisYear && t <= endOfThisYear) buckets.push('thisYear');
    return buckets;
  }

  var buckets = {};
  for (var bk = 0; bk < bucketKeys.length; bk++) {
    var bName = bucketKeys[bk];
    buckets[bName] = {
      visits: [],
      orders: [],
      staffData: {},
      totalVisits: 0,
      totalCollections: 0
    };
  }

  // 1. Single-pass over Daily Operation visits
  for (var i = 1; i < vData.length; i++) {
    var dObj = extractDateSafe(vData[i][1]);
    if (!dObj) continue;
    var bNames = getBuckets(dObj);
    if (bNames.length === 0) continue;

    var staffName = String(vData[i][3] || "").trim();
    var dealer = String(vData[i][5] || "").trim().toUpperCase();
    var area = String(vData[i][4] || "").trim().toUpperCase() || "UNCATEGORIZED AREA";
    var task = String(vData[i][7] || "Store Visit").trim();
    var dateStr = fastFormatDate(dObj);
    var rowTime = formatTimeSafe(vData[i][2]);
    var checkInStr = vData[i][42] ? formatTimeSafe(vData[i][42]) : "";
    var dwellStr = String(vData[i][43] || "").trim();
    var loc = String(vData[i][11] || "").trim();
    var feedback = String(vData[i][40] || "");
    var photo = String(vData[i][41] || "");
    var attPunchB = getAttendancePunchMap_()[staffName.toLowerCase() + "_" + dateStr] || null;

    var visitItem = {
      id: String(vData[i][0] || ("V" + i)),
      dateStr: dateStr,
      timeStr: rowTime,
      checkInStr: checkInStr,
      dwellStr: dwellStr,
      dayPunchIn: attPunchB ? attPunchB.punchIn : "",
      dayPunchOut: attPunchB ? attPunchB.punchOut : "",
      staff: staffName,
      area: area,
      dealer: dealer,
      task: task,
      location: loc
    };

    var logEntry = {
      date: dateStr,
      time: rowTime,
      staff: staffName,
      area: area,
      dealer: dealer,
      task: task,
      feedback: feedback,
      photo: photo
    };

    for (var b = 0; b < bNames.length; b++) {
      var bn = bNames[b];
      var bObj = buckets[bn];
      bObj.visits.push(visitItem);
      bObj.totalVisits++;
      if (task === "Payment Collection") bObj.totalCollections++;

      if (staffName) {
        if (!bObj.staffData[staffName]) {
          bObj.staffData[staffName] = { visits: 0, collections: 0, areas: {}, visitsList: [], ordersList: [] };
        }
        var sd = bObj.staffData[staffName];
        sd.visits++;
        if (task === "Payment Collection") sd.collections++;
        sd.visitsList.push(visitItem);

        if (!sd.areas[area]) {
          sd.areas[area] = { visits: 0, sales: 0, dealers: {} };
        }
        sd.areas[area].visits++;
        if (!sd.areas[area].dealers[dealer]) {
          sd.areas[area].dealers[dealer] = { visits: 0, sales: 0, logs: [], orders: [] };
        }
        sd.areas[area].dealers[dealer].visits++;
        sd.areas[area].dealers[dealer].logs.push(logEntry);
      }
    }
  }

  // 2. Single-pass over orders
  for (var j = 0; j < allOrders.length; j++) {
    var ord = allOrders[j];
    var bNames2 = getBuckets(ord.date);
    if (bNames2.length === 0) continue;

    var creditedStaff = ord.staff;
    var creditedArea = ord.area;
    var creditedShop = ord.shop;

    if (!creditedStaff || creditedStaff === "Unassigned" || creditedStaff === "Unmapped") {
      creditedStaff = "Unmapped";
      creditedArea = "UNMAPPED LOCATIONS";
    }

    var orderDateStr = fastFormatDate(ord.date);
    var orderItem = {
      shop: creditedShop,
      area: creditedArea,
      amount: ord.amount,
      items: ord.items,
      dateStr: orderDateStr,
      timeMs: ord.timeMs,
      staff: creditedStaff
    };

    var orderSummary = {
      date: orderDateStr,
      amount: ord.amount,
      items: ord.items
    };

    for (var b2 = 0; b2 < bNames2.length; b2++) {
      var bn2 = bNames2[b2];
      var bObj2 = buckets[bn2];
      bObj2.orders.push(orderItem);

      if (creditedStaff) {
        if (!bObj2.staffData[creditedStaff]) {
          bObj2.staffData[creditedStaff] = { visits: 0, collections: 0, areas: {}, visitsList: [], ordersList: [] };
        }
        var sd2 = bObj2.staffData[creditedStaff];
        sd2.ordersList.push(orderItem);

        if (!sd2.areas[creditedArea]) {
          sd2.areas[creditedArea] = { visits: 0, sales: 0, dealers: {} };
        }
        if (!sd2.areas[creditedArea].dealers[creditedShop]) {
          sd2.areas[creditedArea].dealers[creditedShop] = { visits: 0, sales: 0, logs: [], orders: [] };
        }
        sd2.areas[creditedArea].dealers[creditedShop].orders.push(orderSummary);
      }
    }
  }

  // 3. Compute final buckets
  var finalBuckets = {};
  for (var bk2 = 0; bk2 < bucketKeys.length; bk2++) {
    var bNameFinal = bucketKeys[bk2];
    var bObjFinal = buckets[bNameFinal];

    var companyMetricsObj = computeEntityMetrics(bObjFinal.visits, bObjFinal.orders);

    var leaderboard = [];
    for (var sName in bObjFinal.staffData) {
      if (!sName) continue;
      var sdObj = bObjFinal.staffData[sName];
      var staffMetricsObj = computeEntityMetrics(sdObj.visitsList, sdObj.ordersList);
      var isHeavyBucket = (bNameFinal === 'thisQuarter' || bNameFinal === 'lastQuarter' || bNameFinal === 'thisYear');
      var listCap = isHeavyBucket ? 150 : 500;
      leaderboard.push({
        name: sName,
        visits: sdObj.visits,
        collections: sdObj.collections,
        sales: staffMetricsObj.metrics.revenue,
        orders: staffMetricsObj.metrics.transactions,
        strike: staffMetricsObj.metrics.conversionRatio,
        metrics: staffMetricsObj.metrics,
        dealerBreakdown: staffMetricsObj.dealerBreakdown.slice(0, listCap),
        visitsList: staffMetricsObj.visitsList.slice(0, listCap),
        ordersList: staffMetricsObj.ordersList.slice(0, listCap),
        unvisitedOrdersList: staffMetricsObj.unvisitedOrdersList.slice(0, listCap),
        areas: sdObj.areas
      });
    }

    leaderboard.sort(function(a, b) {
      if (b.sales !== a.sales) return b.sales - a.sales;
      return b.visits - a.visits;
    });

    var safeCompanyVisits = companyMetricsObj.visitsList;
    var safeCompanyOrders = companyMetricsObj.ordersList;
    if (safeCompanyVisits.length > 250) safeCompanyVisits = safeCompanyVisits.slice(0, 250);
    if (safeCompanyOrders.length > 250) safeCompanyOrders = safeCompanyOrders.slice(0, 250);

    var cCap = (bNameFinal === 'thisQuarter' || bNameFinal === 'lastQuarter' || bNameFinal === 'thisYear') ? 200 : 400;
    finalBuckets[bNameFinal] = {
      metrics: {
        totalVisits: bObjFinal.totalVisits,
        totalCollections: bObjFinal.totalCollections,
        totalSales: companyMetricsObj.metrics.revenue,
        directSales: companyMetricsObj.metrics.unvisitedRevenue,
        totalAllSales: companyMetricsObj.metrics.revenue + companyMetricsObj.metrics.unvisitedRevenue
      },
      companyMetrics: companyMetricsObj.metrics,
      companyDealerBreakdown: companyMetricsObj.dealerBreakdown.slice(0, cCap),
      companyVisitsList: safeCompanyVisits,
      companyOrdersList: safeCompanyOrders,
      companyUnvisitedOrdersList: companyMetricsObj.unvisitedOrdersList.slice(0, cCap),
      leaderboard: leaderboard
    };
  }

  var salesmanHisabList = [];
  var hisabByStaffUpper = {};
  try {
    var rulesForCeo = getIncentiveRules();
    var dealerGpsLookupCeo = getDealerGpsLookupMap();
    var staffProfilesCeo = getStaffMasterSalesProfiles_();
    var dmSheetCeo = getSheetSafely("Dealer Master");
    var dmDataCeo = dmSheetCeo ? dmSheetCeo.getDataRange().getValues() : [];
    var fMetaSheetCeo = getSheetSafely("Field Attendance Meta");
    var fMetaDataCeo = fMetaSheetCeo ? fMetaSheetCeo.getDataRange().getValues() : [];
    var preloadedCeo = {
      opData: vData,
      allOrders: allOrders,
      dmData: dmDataCeo,
      fMetaData: fMetaDataCeo,
      staffProfiles: staffProfilesCeo
    };

    var monthLbMap = {};
    var monthLb = (finalBuckets.thisMonth && finalBuckets.thisMonth.leaderboard) ? finalBuckets.thisMonth.leaderboard : [];
    for (var mi = 0; mi < monthLb.length; mi++) {
      monthLbMap[String(monthLb[mi].name || "").trim().toUpperCase()] = monthLb[mi];
    }
    var qtrLbMap = {};
    var qtrLb = (finalBuckets.thisQuarter && finalBuckets.thisQuarter.leaderboard) ? finalBuckets.thisQuarter.leaderboard : [];
    for (var qi = 0; qi < qtrLb.length; qi++) {
      qtrLbMap[String(qtrLb[qi].name || "").trim().toUpperCase()] = qtrLb[qi];
    }
    var monthRawStaffData = (buckets.thisMonth && buckets.thisMonth.staffData) ? buckets.thisMonth.staffData : {};
    var monthRawLookup = {};
    for (var mrs in monthRawStaffData) {
      monthRawLookup[String(mrs || "").trim().toUpperCase()] = monthRawStaffData[mrs];
    }

    for (var spIdx = 0; spIdx < staffProfilesCeo.list.length; spIdx++) {
      var prof = staffProfilesCeo.list[spIdx];
      var pKey = String(prof.name || "").trim().toUpperCase();
      var mEntry = monthLbMap[pKey] || null;
      var qEntry = qtrLbMap[pKey] || null;
      var mRaw = monthRawLookup[pKey] || null;
      var mTravelObj = computeStaffTravelForVisits_(mRaw ? mRaw.visitsList : [], dealerGpsLookupCeo, rulesForCeo.kmRate);
      var spObj = calculate6PillarMonthlyIncentives(prof.name, now, preloadedCeo);
      var hisabItem = buildSalesmanTargetAndHisabItem_(prof, mEntry, qEntry, mTravelObj, spObj, rulesForCeo, now);
      salesmanHisabList.push(hisabItem);
      hisabByStaffUpper[pKey] = hisabItem;
    }

    salesmanHisabList.sort(function(a, b) {
      if (b.monthAchieved !== a.monthAchieved) return b.monthAchieved - a.monthAchieved;
      return b.quarterAchieved - a.quarterAchieved;
    });

    for (var bk3 in finalBuckets) {
      var lbArr = finalBuckets[bk3].leaderboard || [];
      for (var li = 0; li < lbArr.length; li++) {
        var lKey = String(lbArr[li].name || "").trim().toUpperCase();
        if (hisabByStaffUpper[lKey]) {
          lbArr[li].hisabSummary = hisabByStaffUpper[lKey];
        }
      }
    }
  } catch(eHisabCeo) {
    Logger.log("CEO Salesman Hisab warning: " + eHisabCeo.message);
  }

  var finalPayload = {
    success: true,
    allBuckets: true,
    buckets: finalBuckets,
    salesmanHisabList: salesmanHisabList
  };
  try {
    cachePutChunked("yash_ceo_buckets_cache_v5", JSON.stringify(finalPayload), 90);
  } catch(eCeoSave) {}
  return finalPayload;
}

function getCEOStats(filter, customStartStr, customEndStr) {
  if (filter === 'custom' && customStartStr && customEndStr) {
    var startTime = new Date(customStartStr).setHours(0, 0, 0, 0);
    var endTime = new Date(customEndStr).setHours(23, 59, 59, 999);
    var vData = [];
    var visitSheet = getSheetSafely("Daily Operation");
    if (visitSheet) {
      vData = visitSheet.getDataRange().getValues();
    }
    var allOrders = fetchAndMapOrders();
    var res = getCEOStatsForRange(startTime, endTime, vData, allOrders);
    return res;
  }

  // For standard timeframe queries, return all buckets for 0-second instant client switching
  return getCEOAllBuckets(filter === "force");
}


// -------------------------------------------------------------
// STAFF DASHBOARD MULTI-TIMEFRAME PRECOMPUTATION ENGINE
// -------------------------------------------------------------

function parseLocationCoordsSafe(locStr) {
  if (!locStr) return null;
  var s = String(locStr).trim().replace(/[()[\]]/g, '');
  var parts = s.split(',');
  if (parts.length >= 2) {
    var lat = parseFloat(parts[0].trim());
    var lon = parseFloat(parts[1].trim());
    if (!isNaN(lat) && !isNaN(lon) && Math.abs(lat) <= 90 && Math.abs(lon) <= 180 && (Math.abs(lat) > 0.001 || Math.abs(lon) > 0.001)) {
      return { lat: lat, lon: lon };
    }
  }
  return null;
}

function getDealerGpsLookupMap() {
  var lookup = {};
  try {
    var gpsSheet = getSheetSafely("Dealer Location GPS");
    if (gpsSheet) {
      var gData = gpsSheet.getDataRange().getValues();
      for (var r = 1; r < gData.length; r++) {
        var dName = String(gData[r][0] || "").trim().toUpperCase();
        var lat = parseFloat(gData[r][3]);
        var lon = parseFloat(gData[r][4]);
        if (dName && !isNaN(lat) && !isNaN(lon) && lat !== 0) {
          lookup[dName] = { lat: lat, lon: lon };
        }
      }
    }
  } catch(eGps) {}

  try {
    var dMaster = getSheetSafely("Dealer Master");
    if (dMaster) {
      var dmData = dMaster.getDataRange().getValues();
      for (var m = 1; m < dmData.length; m++) {
        var mName = String(dmData[m][1] || "").trim().toUpperCase();
        if (mName && !lookup[mName]) {
          var coords = parseLocationCoordsSafe(dmData[m][7]);
          if (coords) lookup[mName] = coords;
        }
      }
    }
  } catch(eDm) {}

  return lookup;
}

function isOutstationVisitForPetrol_(areaStr, distFromHqMeters) {
  var a = String(areaStr || "").trim().toUpperCase();
  var outstationKeywords = [
    "SUPA", "PARNER", "NIGHOJ", "RAHURI", "DEOLALI", "KANHOOR", "TAKLI", "DHAWALPURI",
    "BHALAWA", "SHRIRAMPUR", "NEWASA", "NEVASA", "GHODEGAON", "SONAI", "PATHARDI",
    "TISGAON", "ASHTI", "JAMKHED", "SHEVGAON", "KARJAT", "SHRIGONDA", "KOPARGAON",
    "SANGAMNER", "AKOLE", "RAHATA", "SHIRDI", "MIRI", "TAKALI", "OUTSTATION", "VAMBORI",
    "BELWANDI", "KADA", "LONI", "PRAVARA", "KHARDA", "RASHIN"
  ];
  for (var oi = 0; oi < outstationKeywords.length; oi++) {
    if (a.indexOf(outstationKeywords[oi]) !== -1) return true;
  }
  var localKeywords = [
    "SAWEDI", "SAVEDI", "BALIKASHRAM", "BHINGAR", "KEDGAON", "MARKETYARD", "MARKET YARD",
    "KAPAD", "CHITALE", "MANGAL GATE", "MALIWADA", "WADIYA", "WAIDA", "MANIK", "ASHA",
    "PACHPIR", "KINETIC", "MIDC", "DELHI GATE", "KOTLA", "CITY", "NAGAR", "PIPELINE",
    "ZOPDI", "ZOPADI", "TARAKPUR", "BURUDGAON", "GULMOHAR", "STATION ROAD", "BOHARA",
    "TOPKHANA", "PROFE"
  ];
  for (var li = 0; li < localKeywords.length; li++) {
    if (a.indexOf(localKeywords[li]) !== -1) return false;
  }
  // Exact word match for "NAL" (Ahmednagar local beat)
  if (/\bNAL\b/.test(a)) return false;
  // Fallback via HQ GPS distance: > 12 KM one-way from HQ indicates Outstation
  if (typeof distFromHqMeters === "number" && !isNaN(distFromHqMeters) && distFromHqMeters > 12000) {
    return true;
  }
  return false;
}

function calculateDailyRouteDistance(dayVisits, dealerGpsLookup, kmRate) {
  dayVisits = dayVisits || [];
  kmRate = kmRate || 2.50;
  if (dayVisits.length === 0) {
    return {
      totalKm: 0,
      petrolKm: 0,
      allowance: 0,
      isOutstationDay: false,
      ratePerKm: kmRate,
      stopsCount: 0,
      waypoints: [],
      mapsUrl: ""
    };
  }

  var waypoints = [];
  var currentPoint = {
    lat: HQ_COORDS.lat,
    lon: HQ_COORDS.lon,
    label: "Yash Marketing HQ",
    time: "Start",
    isHq: true
  };

  var totalMeters = 0;
  var stopsCount = 0;
  var isOutstationDay = false;
  var mapCoords = [HQ_COORDS.lat + "," + HQ_COORDS.lon];

  for (var i = 0; i < dayVisits.length; i++) {
    var v = dayVisits[i];
    var coords = parseLocationCoordsSafe(v.location);
    if (!coords && dealerGpsLookup && v.dealer) {
      coords = dealerGpsLookup[v.dealer.toUpperCase()];
    }
    var distFromHqM = coords ? calculateHaversineDistanceMeters(HQ_COORDS.lat, HQ_COORDS.lon, coords.lat, coords.lon) : 0;
    if (isOutstationVisitForPetrol_(v.area, distFromHqM)) {
      isOutstationDay = true;
    }

    var dealerLabel = v.dealer || "Store Visit " + (i + 1);
    var visitTime = v.timeStr || "";

    if (coords) {
      var legMeters = calculateHaversineDistanceMeters(currentPoint.lat, currentPoint.lon, coords.lat, coords.lon);
      if (legMeters < 20) legMeters = 0;
      var legKm = Math.round((legMeters / 1000) * 10) / 10;
      totalMeters += legMeters;
      stopsCount++;

      waypoints.push({
        from: currentPoint.label,
        to: dealerLabel,
        area: v.area || "",
        distKm: legKm,
        time: visitTime,
        lat: coords.lat,
        lon: coords.lon,
        isReturn: false
      });

      mapCoords.push(coords.lat + "," + coords.lon);
      currentPoint = {
        lat: coords.lat,
        lon: coords.lon,
        label: dealerLabel,
        time: visitTime,
        isHq: false
      };
    } else {
      stopsCount++;
      waypoints.push({
        from: currentPoint.label,
        to: dealerLabel,
        area: v.area || "",
        distKm: 0,
        time: visitTime,
        isReturn: false,
        noGps: true
      });
    }
  }

  // Return leg to HQ from the last visit stop
  if (stopsCount > 0 && !currentPoint.isHq) {
    var returnMeters = calculateHaversineDistanceMeters(currentPoint.lat, currentPoint.lon, HQ_COORDS.lat, HQ_COORDS.lon);
    var returnKm = Math.round((returnMeters / 1000) * 10) / 10;
    totalMeters += returnMeters;

    waypoints.push({
      from: currentPoint.label,
      to: "Return to Yash Marketing HQ",
      area: "HQ",
      distKm: returnKm,
      time: "EOD Return",
      lat: HQ_COORDS.lat,
      lon: HQ_COORDS.lon,
      isReturn: true
    });
    mapCoords.push(HQ_COORDS.lat + "," + HQ_COORDS.lon);
  }

  var totalKm = Math.round((totalMeters / 1000) * 10) / 10;
  var petrolKm = isOutstationDay ? totalKm : 0;
  var allowance = isOutstationDay ? Math.round(totalKm * kmRate) : 0;
  var mapsUrl = mapCoords.length > 1 ? ("https://www.google.com/maps/dir/" + mapCoords.slice(0, 10).join("/")) : "";

  return {
    totalKm: totalKm,
    petrolKm: petrolKm,
    allowance: allowance,
    isOutstationDay: isOutstationDay,
    ratePerKm: kmRate,
    stopsCount: stopsCount,
    waypoints: waypoints,
    mapsUrl: mapsUrl
  };
}

function getStaffDashboardData(staffName) {
  var staffNameClean = String(staffName || "").trim();
  var staffLower = staffNameClean.toLowerCase();
  
  var bucketKeys = ['today', 'yesterday', 'thisWeek', 'lastWeek', 'thisMonth', 'lastMonth', 'thisQuarter', 'lastQuarter', 'thisYear'];
  var rules = getIncentiveRules();
  var dashboard = { rules: rules };
  for (var bk = 0; bk < bucketKeys.length; bk++) {
    dashboard[bucketKeys[bk]] = {
      visits: 0,
      sales: 0,
      incentive: 0,
      ledger: [],
      visitsList: [],
      ordersList: [],
      metrics: {
        visits: 0,
        conversionRatio: 0,
        productiveVisits: 0,
        avgRsSales: 0,
        avgRsSalesPerVisit: 0,
        txnPerDealer: 0,
        revenue: 0,
        transactions: 0,
        uniqueDealersCount: 0
      },
      dealerBreakdown: []
    };
  }

  var now = new Date();
  now.setHours(0, 0, 0, 0);
  
  var todayTime = now.getTime();
  var todayEndTime = todayTime + 86399999;
  var yesterdayTime = new Date(now).setDate(now.getDate() - 1);
  var yesterdayEndTime = yesterdayTime + 86399999;
  var dayOfWeek = now.getDay();
  var diffToMonday = now.getDate() - dayOfWeek + (dayOfWeek === 0 ? -6 : 1);
  var startOfThisWeek = new Date(now).setDate(diffToMonday);
  var startOfLastWeek = new Date(startOfThisWeek).setDate(new Date(startOfThisWeek).getDate() - 7);
  var endOfLastWeek = new Date(startOfThisWeek).setDate(new Date(startOfThisWeek).getDate() - 1) + 86399999;
  var startOfThisMonth = new Date(now.getFullYear(), now.getMonth(), 1).getTime();
  var endOfThisMonth = new Date(now.getFullYear(), now.getMonth() + 1, 0, 23, 59, 59, 999).getTime();
  var startOfLastMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1).getTime();
  var endOfLastMonth = new Date(now.getFullYear(), now.getMonth(), 0, 23, 59, 59, 999).getTime();
  var currentQuarterStartMonth = Math.floor(now.getMonth() / 3) * 3;
  var startOfThisQuarter = new Date(now.getFullYear(), currentQuarterStartMonth, 1).getTime();
  var endOfThisQuarter = new Date(now.getFullYear(), currentQuarterStartMonth + 3, 0, 23, 59, 59, 999).getTime();
  var startOfLastQuarter = new Date(now.getFullYear(), currentQuarterStartMonth - 3, 1).getTime();
  var endOfLastQuarter = new Date(now.getFullYear(), currentQuarterStartMonth, 0, 23, 59, 59, 999).getTime();
  var startOfThisYear = new Date(now.getFullYear(), 0, 1).getTime();
  var endOfThisYear = new Date(now.getFullYear(), 11, 31, 23, 59, 59, 999).getTime();

  function getBuckets(d) {
    if (!d) return [];
    var t = d.getTime();
    var buckets = [];
    if (t >= todayTime && t <= todayEndTime) buckets.push('today');
    if (t >= yesterdayTime && t <= yesterdayEndTime) buckets.push('yesterday');
    if (t >= startOfThisWeek && t <= todayEndTime) buckets.push('thisWeek');
    if (t >= startOfLastWeek && t <= endOfLastWeek) buckets.push('lastWeek');
    if (t >= startOfThisMonth && t <= endOfThisMonth) buckets.push('thisMonth');
    if (t >= startOfLastMonth && t <= endOfLastMonth) buckets.push('lastMonth');
    if (t >= startOfThisQuarter && t <= endOfThisQuarter) buckets.push('thisQuarter');
    if (t >= startOfLastQuarter && t <= endOfLastQuarter) buckets.push('lastQuarter');
    if (t >= startOfThisYear && t <= endOfThisYear) buckets.push('thisYear');
    return buckets;
  }

  // 1. Process staff visits
  var visitSheet = getSheetSafely("Daily Operation");
  if (visitSheet) {
    var vData = visitSheet.getDataRange().getValues();
    var staffVisitsRaw = [];
    
    for (var i = 1; i < vData.length; i++) {
      var rowStaff = String(vData[i][3] || "").trim().toLowerCase();
      if (rowStaff === staffLower) {
        var dObj = extractDateSafe(vData[i][1]);
        if (dObj) {
          var dateStr = fastFormatDate(dObj);
          var rawTime = vData[i][2];
          var timeMs = parseTimeToMsSafe(rawTime, dObj);
          
          var sAttPunch = getAttendancePunchMap_()[staffLower + "_" + dateStr] || null;
          staffVisitsRaw.push({
            id: String(vData[i][0] || ("V" + i)),
            dateObj: dObj,
            dateStr: dateStr,
            timeStr: formatTimeSafe(rawTime),
            checkInStr: vData[i][42] ? formatTimeSafe(vData[i][42]) : "",
            dwellStr: String(vData[i][43] || "").trim(),
            dayPunchIn: sAttPunch ? sAttPunch.punchIn : "",
            dayPunchOut: sAttPunch ? sAttPunch.punchOut : "",
            timeMs: timeMs,
            dealer: String(vData[i][5] || "").trim(),
            area: String(vData[i][4] || "").trim(),
            task: String(vData[i][7] || "Store Visit").trim(),
            location: String(vData[i][11] || "").trim()
          });
        }
      }
    }
    
    // Safe sort chronologically without NaN
    staffVisitsRaw.sort(function(a, b) {
      var aTime = a.dateObj ? a.dateObj.getTime() : 0;
      var bTime = b.dateObj ? b.dateObj.getTime() : 0;
      var dDiff = aTime - bTime;
      if (dDiff !== 0) return dDiff;
      return (a.timeMs || 0) - (b.timeMs || 0);
    });

    var deduplicatedVisits = [];
    for (var sv = 0; sv < staffVisitsRaw.length; sv++) {
      var curr = staffVisitsRaw[sv];
      var isDup = false;
      if (deduplicatedVisits.length > 0) {
        var prev = deduplicatedVisits[deduplicatedVisits.length - 1];
        if (prev.dealer.toUpperCase() === curr.dealer.toUpperCase() &&
            prev.dateStr === curr.dateStr) {
          var diffMs = Math.abs(curr.timeMs - prev.timeMs);
          if (diffMs < 180000) { // 3 minutes threshold
            isDup = true;
          }
        }
      }
      if (!isDup) {
        deduplicatedVisits.push(curr);
      }
    }

    // Push clean primitive objects (NEVER include native Date objects inside visitsList)
    for (var dv = 0; dv < deduplicatedVisits.length; dv++) {
      var vRaw = deduplicatedVisits[dv];
      var buckets = getBuckets(vRaw.dateObj);
      var cleanVisitItem = {
        id: vRaw.id,
        dateStr: vRaw.dateStr,
        timeStr: vRaw.timeStr,
        checkInStr: vRaw.checkInStr || "",
        dwellStr: vRaw.dwellStr || "",
        dayPunchIn: vRaw.dayPunchIn || "",
        dayPunchOut: vRaw.dayPunchOut || "",
        dealer: vRaw.dealer,
        area: vRaw.area,
        task: vRaw.task,
        location: vRaw.location
      };
      for (var b = 0; b < buckets.length; b++) {
        var bucketName = buckets[b];
        dashboard[bucketName].visitsList.push(cleanVisitItem);
      }
    }
  }

  // 2. Process staff orders
  var allOrders = getCachedExternalOrders(); 
  for (var o = 0; o < allOrders.length; o++) {
    var ord = allOrders[o];
    var ordStaffLower = String(ord.staff || "").trim().toLowerCase();
    if (ordStaffLower === staffLower) {
      var buckets2 = getBuckets(ord.date);
      if (buckets2.length === 0) continue; 
      
      var orderDateStr = fastFormatDate(ord.date);
      var orderItem = {
        shop: ord.shop,
        dealer: ord.shop,
        area: ord.area,
        amount: ord.amount,
        sales: ord.amount,
        items: ord.items,
        dateStr: orderDateStr,
        timeMs: ord.timeMs
      };
      
      for (var b2 = 0; b2 < buckets2.length; b2++) {
        var bName2 = buckets2[b2];
        dashboard[bName2].ordersList.push(orderItem);
        dashboard[bName2].sales += ord.amount;
      }
    }
  }

  // 3. Compute 5 KPI Metrics & Travel Allowance for Each Time Bucket
  var dealerGpsLookup = getDealerGpsLookupMap();
  var visitsByDate = {};
  var datesList = [];
  for (var sv2 = 0; sv2 < deduplicatedVisits.length; sv2++) {
    var vItem = deduplicatedVisits[sv2];
    var dKey = vItem.dateStr;
    if (!visitsByDate[dKey]) {
      visitsByDate[dKey] = {
        dateStr: dKey,
        dateObj: vItem.dateObj,
        visits: []
      };
      datesList.push(dKey);
    }
    visitsByDate[dKey].visits.push(vItem);
  }

  for (var dk = 0; dk < datesList.length; dk++) {
    var dayEntry = visitsByDate[datesList[dk]];
    dayEntry.travel = calculateDailyRouteDistance(dayEntry.visits, dealerGpsLookup, rules.kmRate);
  }

  for (var bk2 = 0; bk2 < bucketKeys.length; bk2++) {
    var bNameFinal = bucketKeys[bk2];
    var bObj = dashboard[bNameFinal];
    var computed = computeEntityMetrics(bObj.visitsList, bObj.ordersList);
    bObj.visits = computed.metrics.visits;
    bObj.sales = computed.metrics.revenue;
    bObj.metrics = computed.metrics;
    bObj.dealerBreakdown = computed.dealerBreakdown;
    bObj.ordersList = computed.ordersList;
    bObj.unvisitedOrdersList = computed.unvisitedOrdersList;

    var bucketTotalKm = 0;
    var bucketOutstationKm = 0;
    var bucketOutstationDays = 0;
    var bucketTotalAllowance = 0;
    var bucketActiveDays = 0;
    var bucketStops = 0;
    var dailyBreakdownList = [];
    var singleDayWaypoints = [];
    var bucketMapsUrl = "";

    for (var dl2 = 0; dl2 < datesList.length; dl2++) {
      var dKey2 = datesList[dl2];
      var dEntry = visitsByDate[dKey2];
      var bMatch = getBuckets(dEntry.dateObj);
      if (bMatch.indexOf(bNameFinal) !== -1) {
        var dt = dEntry.travel;
        bucketTotalKm += dt.totalKm;
        if (dt.isOutstationDay) {
          bucketOutstationKm += dt.totalKm;
          bucketOutstationDays++;
        }
        bucketTotalAllowance += (dt.allowance || 0);
        bucketActiveDays++;
        bucketStops += dt.stopsCount;
        dailyBreakdownList.push({
          dateStr: dKey2,
          stopsCount: dt.stopsCount,
          totalKm: dt.totalKm,
          allowance: dt.allowance || 0,
          isOutstation: !!dt.isOutstationDay,
          dealers: dEntry.visits.map(function(v){ return v.dealer; }),
          mapsUrl: dt.mapsUrl
        });
        if (bNameFinal === 'today' || bNameFinal === 'yesterday') {
          singleDayWaypoints = dt.waypoints;
          bucketMapsUrl = dt.mapsUrl;
        }
      }
    }

    bObj.travel = {
      totalKm: Math.round(bucketTotalKm * 10) / 10,
      outstationKm: Math.round(bucketOutstationKm * 10) / 10,
      outstationDays: bucketOutstationDays,
      isLocalOnly: (bucketOutstationDays === 0),
      ratePerKm: rules.kmRate,
      allowance: Math.round(bucketTotalAllowance),
      daysCount: bucketActiveDays,
      avgKmPerDay: bucketActiveDays > 0 ? Math.round((bucketTotalKm / bucketActiveDays) * 10) / 10 : 0,
      stopsCount: bucketStops,
      waypoints: singleDayWaypoints,
      dailyBreakdown: dailyBreakdownList,
      mapsUrl: bucketMapsUrl
    };
  }

  // 4. Compute Live Route Market Coverage for Today
  try {
    var areaDealersCatalog = {};
    var dMaster = getSheetSafely("Dealer Master");
    if (dMaster) {
      var dmData = dMaster.getDataRange().getValues();
      for (var d = 1; d < dmData.length; d++) {
        var aName = String(dmData[d][2] || "").trim();
        var dName = String(dmData[d][1] || "").trim();
        if (aName && dName) {
          if (!areaDealersCatalog[aName]) areaDealersCatalog[aName] = [];
          areaDealersCatalog[aName].push(dName);
        }
      }
    }
    // Compute Route Coverage for ALL 9 Timeframe Buckets
    for (var bk = 0; bk < bucketKeys.length; bk++) {
      var bKey = bucketKeys[bk];
      dashboard[bKey].routeCoverage = computeRouteCoverageHelper(dashboard[bKey].visitsList, areaDealersCatalog);
    }

    // Build Dealer Targets & Achievements Engine for Month & Quarter
    var allExtOrders = getCachedExternalOrders() || [];
    var dealerSalesMap = {};
    for (var oi = 0; oi < allExtOrders.length; oi++) {
      var oOrd = allExtOrders[oi];
      var oKey = cleanDealerKey(oOrd.shop);
      if (!oKey) continue;
      if (!dealerSalesMap[oKey]) {
        dealerSalesMap[oKey] = {
          monthSales: 0,
          lastMonthSales: 0,
          quarterSales: 0,
          lastQuarterSales: 0,
          yearSales: 0,
          totalSales: 0
        };
      }
      var ds = dealerSalesMap[oKey];
      var ordTime = oOrd.timeMs;
      var ordAmt = Number(oOrd.amount) || 0;
      ds.totalSales += ordAmt;
      
      if (ordTime >= startOfThisMonth && ordTime <= endOfThisMonth) {
        ds.monthSales += ordAmt;
      } else if (ordTime >= startOfLastMonth && ordTime <= endOfLastMonth) {
        ds.lastMonthSales += ordAmt;
      }
      if (ordTime >= startOfThisQuarter && ordTime <= endOfThisQuarter) {
        ds.quarterSales += ordAmt;
      } else if (ordTime >= startOfLastQuarter && ordTime <= endOfLastQuarter) {
        ds.lastQuarterSales += ordAmt;
      }
      if (ordTime >= startOfThisYear && ordTime <= endOfThisYear) {
        ds.yearSales += ordAmt;
      }
    }

    var dealerTargetsMap = {};
    for (var aKey in areaDealersCatalog) {
      var dList = areaDealersCatalog[aKey];
      for (var di = 0; di < dList.length; di++) {
        var dName = dList[di];
        var cKey = cleanDealerKey(dName);
        var sData = dealerSalesMap[cKey] || { monthSales: 0, lastMonthSales: 0, quarterSales: 0, lastQuarterSales: 0, yearSales: 0, totalSales: 0 };
        
        var mTarget = sData.lastMonthSales > 0 ? Math.round(sData.lastMonthSales * 1.1) : 15000;
        var qTarget = sData.lastQuarterSales > 0 ? Math.round(sData.lastQuarterSales * 1.1) : (mTarget * 3);
        var mAch = Math.round(sData.monthSales);
        var qAch = Math.round(sData.quarterSales);
        var mPct = mTarget > 0 ? Math.round((mAch / mTarget) * 100) : 0;
        var qPct = qTarget > 0 ? Math.round((qAch / qTarget) * 100) : 0;
        
        dealerTargetsMap[cKey] = {
          dealerName: dName,
          monthTarget: mTarget,
          monthAchieved: mAch,
          monthPct: mPct,
          quarterTarget: qTarget,
          quarterAchieved: qAch,
          quarterPct: qPct,
          isHighLikelihood: (mPct >= 70 || qPct >= 70)
        };
      }
    }
    dashboard.dealerTargets = dealerTargetsMap;
  } catch(eRc) {
    Logger.log("Error computing routeCoverage: " + eRc.message);
    dashboard.today.routeCoverage = { hasPunchedToday: false, primaryRoute: null, routes: [] };
  }

  try {
    dashboard.fieldAttendance = evaluateAndSyncDailyFieldAttendance(staffNameClean, new Date());
    dashboard.sixPillars = calculate6PillarMonthlyIncentives(staffNameClean, new Date());
  } catch(eFieldAtt) {
    Logger.log("Field attendance evaluation error: " + eFieldAtt.message);
  }
  try {
    var sProfiles = getStaffMasterSalesProfiles_();
    var matchedProf = sProfiles.byNameUpper[staffNameClean.toUpperCase()] || {
      empId: "",
      name: staffNameClean,
      role: "Sales Boy",
      monthTarget: 0,
      quarterTarget: 0,
      basicSalary: 0
    };
    dashboard.salesmanHisab = buildSalesmanTargetAndHisabItem_(
      matchedProf,
      dashboard.thisMonth,
      dashboard.thisQuarter,
      dashboard.thisMonth ? dashboard.thisMonth.travel : null,
      dashboard.sixPillars,
      rules,
      new Date()
    );
  } catch(eStaffHisab) {
    Logger.log("Staff salesmanHisab error: " + eStaffHisab.message);
  }
  return dashboard;
}

function computeRouteCoverageHelper(todayVisits, areaDealersCatalog) {
  todayVisits = todayVisits || [];
  areaDealersCatalog = areaDealersCatalog || {};
  
  if (todayVisits.length === 0) {
    return {
      hasPunchedToday: false,
      primaryRoute: null,
      routes: []
    };
  }

  var areaVisitsMap = {};
  var areaOrder = [];
  
  for (var v = 0; v < todayVisits.length; v++) {
    var vis = todayVisits[v];
    var area = String(vis.area || "").trim();
    var dealer = String(vis.dealer || "").trim();
    if (!area) continue;
    
    if (!areaVisitsMap[area]) {
      areaVisitsMap[area] = {
        area: area,
        visits: [],
        uniqueDealersSet: {},
        lastPunchTime: vis.timeStr || ""
      };
      areaOrder.push(area);
    }
    areaVisitsMap[area].visits.push(vis);
    if (dealer) {
      areaVisitsMap[area].uniqueDealersSet[dealer.toUpperCase()] = dealer;
    }
    if (vis.timeStr) {
      areaVisitsMap[area].lastPunchTime = vis.timeStr;
    }
  }

  if (areaOrder.length === 0) {
    return {
      hasPunchedToday: false,
      primaryRoute: null,
      routes: []
    };
  }

  var routes = [];
  for (var a = 0; a < areaOrder.length; a++) {
    var aName = areaOrder[a];
    var aInfo = areaVisitsMap[aName];
    
    var catalogDealers = areaDealersCatalog[aName] || [];
    var catalogUpperSet = {};
    for (var cd = 0; cd < catalogDealers.length; cd++) {
      catalogUpperSet[catalogDealers[cd].toUpperCase()] = true;
    }
    
    var visitedDealerNames = Object.keys(aInfo.uniqueDealersSet).map(function(k) {
      return aInfo.uniqueDealersSet[k];
    });
    
    var uncatalogedVisitedCount = 0;
    var visitedSet = {};
    for (var vd = 0; vd < visitedDealerNames.length; vd++) {
      var vUpper = visitedDealerNames[vd].toUpperCase();
      visitedSet[vUpper] = true;
      if (!catalogUpperSet[vUpper]) {
        uncatalogedVisitedCount++;
      }
    }
    
    var pendingDealers = [];
    for (var cd = 0; cd < catalogDealers.length; cd++) {
      var dName = catalogDealers[cd];
      if (!visitedSet[dName.toUpperCase()]) {
        pendingDealers.push(dName);
      }
    }
    
    var visitedCount = visitedDealerNames.length;
    var effectiveTotal = catalogDealers.length + uncatalogedVisitedCount;
    var pendingCount = pendingDealers.length;
    
    var coveragePct = effectiveTotal > 0 ? Math.round((visitedCount / effectiveTotal) * 1000) / 10 : 0;
    var pendingPct = effectiveTotal > 0 ? Math.round((pendingCount / effectiveTotal) * 1000) / 10 : 0;
    
    routes.push({
      area: aName,
      totalDealers: effectiveTotal,
      visitedCount: visitedCount,
      coveragePct: coveragePct,
      pendingCount: pendingCount,
      pendingPct: pendingPct,
      visitedDealers: visitedDealerNames,
      pendingDealers: pendingDealers,
      lastPunchTime: aInfo.lastPunchTime
    });
  }

  var primaryRoute = routes.length > 0 ? routes[routes.length - 1] : null;

  return {
    hasPunchedToday: true,
    primaryRoute: primaryRoute,
    routes: routes
  };
}


function compileEODReport(staffName) {
  return generateWhatsAppEOD(staffName);
}

function generateWhatsAppEOD(staffName) {
  try {
    evaluateAndSyncDailyFieldAttendance(staffName, new Date());
  } catch(eEodAtt) {}
  var dash = getStaffDashboardData(staffName);
  var rules = (dash && dash.rules) ? dash.rules : getIncentiveRules();
  var staffNameClean = String(staffName || "").trim();
  var staffLower = staffNameClean.toLowerCase();
  
  var todayVisits = [];
  var visitedDealersToday = [];
  var stockOuts = [];
  var deadStocks = [];
  var firstVisitStr = "--:--";
  var lastVisitStr = "--:--";
  var activeMins = 0;
  
  var now = new Date();
  now.setHours(0, 0, 0, 0);
  var todayTime = now.getTime();
  
  var visitSheet = getSheetSafely("Daily Operation");
  
  if (visitSheet) {
    var vData = visitSheet.getDataRange().getValues();
    var timesArray = [];
    
    for (var i = 1; i < vData.length; i++) {
      if (String(vData[i][3] || "").trim().toLowerCase() === staffLower) {
        var dObj = extractDateSafe(vData[i][1]);
        
        if (dObj && dObj.getTime() === todayTime) {
          var dealer = String(vData[i][5]).trim().toUpperCase();
          visitedDealersToday.push(dealer);
          todayVisits.push(vData[i]);
          
          var rawTime = vData[i][2];
          var formattedTime = "";
          
          if (rawTime instanceof Date) {
              formattedTime = Utilities.formatDate(rawTime, Session.getScriptTimeZone(), "HH:mm");
          } else {
              formattedTime = String(rawTime || "").trim();
          }
          
          if (formattedTime) timesArray.push(formattedTime);
          
          var stockCols = [
            { idx: 18, name: "BOAT Airpods" }, 
            { idx: 19, name: "BOAT Neckband" }, 
            { idx: 20, name: "BOAT Powerbank" },
            { idx: 23, name: "GoBoult Airpods" }, 
            { idx: 24, name: "GoBoult Neckband" }, 
            { idx: 33, name: "Velocity Airpods" }, 
            { idx: 34, name: "Velocity Neckband" }, 
            { idx: 35, name: "Velocity Cable" }
          ];
          
          for (var s = 0; s < stockCols.length; s++) {
            var sc = stockCols[s];
            if (vData[i][sc.idx] === "0 (Nil)") {
               stockOuts.push(dealer + " (" + sc.name + ")");
            }
            if (vData[i][sc.idx] === "10+ (High)") {
               deadStocks.push(dealer + " (" + sc.name + ")");
            }
          }
        }
      }
    }
    
    if (timesArray.length > 0) {
      firstVisitStr = timesArray[0];
      lastVisitStr = timesArray[timesArray.length - 1];
      
      try {
        var fParts = firstVisitStr.split(":");
        var lParts = lastVisitStr.split(":");
        if (fParts.length >= 2 && lParts.length >= 2) {
           var fMins = parseInt(fParts[0], 10) * 60 + parseInt(fParts[1], 10);
           var lMins = parseInt(lParts[0], 10) * 60 + parseInt(lParts[1], 10);
           activeMins = lMins - fMins;
           if (activeMins < 0) activeMins = 0; 
        }
      } catch(e) {}
    }
  }

  var allOrders = getCachedExternalOrders();
  var orderDealersToday = [];
  var rankMap = {}; 

  for (var o = 0; o < allOrders.length; o++) {
    var ord = allOrders[o];
    if (ord.timeMs === todayTime) {
      var ordStaffClean = String(ord.staff).trim();
      if (!rankMap[ordStaffClean]) {
         rankMap[ordStaffClean] = 0;
      }
      rankMap[ordStaffClean] += (ord.amount || 0);
      
      if (ordStaffClean.toLowerCase() === staffLower && ord.shop) {
        var clnShop = ord.shop.toUpperCase().replace(/[^A-Z0-9]/g, '');
        orderDealersToday.push(clnShop);
      }
    }
  }
    
  var sortedStaff = Object.keys(rankMap).sort(function(a, b) { return rankMap[b] - rankMap[a]; });
  var myRank = sortedStaff.findIndex ? (sortedStaff.findIndex(function(x){ return x.toLowerCase() === staffLower; }) + 1) : (sortedStaff.indexOf(staffNameClean) + 1);
  var todaySales = (dash.today && dash.today.sales) ? dash.today.sales : 0;
  if (myRank === 0 && todaySales > 0) myRank = 1; 
  
  var zeroSaleDealers = [];
  for (var v = 0; v < visitedDealersToday.length; v++) {
    var d = visitedDealersToday[v];
    var cleanD = d.replace(/[^A-Z0-9]/g, ''); 
    var found = false;
    
    for (var t = 0; t < orderDealersToday.length; t++) {
      var orderD = orderDealersToday[t];
      if (cleanD.indexOf(orderD) !== -1 || orderD.indexOf(cleanD) !== -1) {
        found = true; 
        break;
      }
    }
    if (!found) zeroSaleDealers.push(d);
  }
  
  var productiveCount = todayVisits.length - zeroSaleDealers.length;
  if (productiveCount < 0) productiveCount = 0;
  
  var strikeRate = todayVisits.length > 0 ? Math.round((productiveCount / todayVisits.length) * 100) : 0;
  var actHrs = Math.floor(activeMins / 60);
  var actM = activeMins % 60;
  var avgMinsPerStore = todayVisits.length > 0 ? Math.round(activeMins / todayVisits.length) : 0;
  
  var visitRate = (rules && typeof rules.visitRate === 'number' && rules.visitRate > 0) ? rules.visitRate : 50;
  var moneyLeftOnTable = zeroSaleDealers.length * visitRate; 
  if (isNaN(moneyLeftOnTable) || !moneyLeftOnTable) moneyLeftOnTable = 0;
  
  var todayIncentive = (dash.today && typeof dash.today.incentive === 'number' && !isNaN(dash.today.incentive)) ? dash.today.incentive : 0;

  var TARGET_WEEK = 150000;
  var TARGET_MONTH = 600000;
  var thisWeekSales = (dash.thisWeek && dash.thisWeek.sales) ? dash.thisWeek.sales : 0;
  var thisMonthSales = (dash.thisMonth && dash.thisMonth.sales) ? dash.thisMonth.sales : 0;
  var paceWeek = TARGET_WEEK - thisWeekSales;
  var paceMonth = TARGET_MONTH - thisMonthSales;
  
  // Extract focus brands sold from today's orders
  var uniqueFocus = [];
  if (dash.today && dash.today.ordersList && dash.today.ordersList.length > 0) {
    for (var oi = 0; oi < dash.today.ordersList.length; oi++) {
      var itmStr = dash.today.ordersList[oi].items || "";
      if (itmStr) {
        var itmParts = itmStr.split('|');
        for (var ip = 0; ip < itmParts.length; ip++) {
          var brMatch = itmParts[ip].trim().split(' ')[0];
          var brClean = brMatch.toUpperCase().replace(/[^A-Z]/g, '');
          if (brClean && brClean.length > 2 && uniqueFocus.indexOf(brClean) === -1) {
            uniqueFocus.push(brClean);
          }
        }
      }
    }
  }
  var focusBrandsSold = uniqueFocus.length > 0 ? uniqueFocus.join(", ") : "None";

  var nl = "\n";
  var report = "*📊 EXECUTIVE EOD REPORT*" + nl;
  report += "*👤 Agent:* " + staffNameClean + nl;
  report += "*📅 Date:* " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MMM-yyyy") + nl + nl;
  
  report += "*🔥 1. CORE CONVERSION*" + nl;
  report += "• Total Visits: *" + todayVisits.length + "*" + nl;
  report += "• Productive: *" + productiveCount + "* (" + strikeRate + "% Strike Rate)" + nl;
  report += "• Total Sales: *₹ " + Math.round(todaySales).toLocaleString('en-IN') + "*" + nl;
  report += "• Zero-Sale Counters: *" + zeroSaleDealers.length + "*" + nl;
  if (zeroSaleDealers.length > 0 && zeroSaleDealers.length <= 5) {
     report += "  _(" + zeroSaleDealers.join(", ") + ")_" + nl;
  } else if (zeroSaleDealers.length > 5) {
     report += "  _(" + zeroSaleDealers.slice(0, 5).join(", ") + " + " + (zeroSaleDealers.length - 5) + " more)_" + nl;
  }
  report += nl;
  
  report += "*⏱️ 2. TIME & LEVERAGE*" + nl;
  report += "• Field Active: *" + actHrs + "h " + actM + "m*" + nl;
  report += "• First Punch: *" + firstVisitStr + "*" + nl;
  report += "• Last Punch: *" + lastVisitStr + "*" + nl;
  report += "• Avg Time/Store: *" + avgMinsPerStore + " mins*" + nl;
  report += "• Route Efficiency: *" + (avgMinsPerStore > 40 ? "Needs Improvement ⚠️" : "Optimal ✅") + "*" + nl;
  var todayTravel = (dash && dash.today && dash.today.travel) ? dash.today.travel : { totalKm: 0, allowance: 0, isLocalOnly: true, ratePerKm: 2.5, stopsCount: 0 };
  if (todayTravel.allowance > 0) {
    report += "• Field Travel: *" + (todayTravel.totalKm || 0) + " KM* (Outstation Petrol: *₹" + (todayTravel.allowance || 0) + "* @ ₹" + (todayTravel.ratePerKm || 2.5).toFixed(2) + "/km)" + nl;
  } else {
    report += "• Field Travel: *" + (todayTravel.totalKm || 0) + " KM* _(Local Travel — No Petrol Allowance)_" + nl;
  }
  report += "• Route Stops: *" + (todayTravel.stopsCount || 0) + " Counters* (HQ Round Trip)*" + nl;
  report += nl;
  
  report += "*📦 3. MARKET INTELLIGENCE*" + nl;
  report += "• Stock-Out Alerts (Nil): *" + stockOuts.length + "*" + nl;
  if (stockOuts.length > 0) {
     report += "  _Follow up tomorrow on these._" + nl;
  }
  report += "• Focus Brands Pitched/Sold: *" + focusBrandsSold + "*" + nl;
  report += "• Cross-Selling Index: *" + (uniqueFocus.length >= 2 ? "High 🚀" : "Low 🔻") + "*" + nl;
  report += nl;
  
  report += "*💰 4. GAMIFICATION & INCENTIVE*" + nl;
  report += "• Today's Incentive: *�� " + Math.round(todayIncentive).toLocaleString('en-IN') + "*" + nl;
  report += "• Money Left on Table: *~₹ " + Math.round(moneyLeftOnTable).toLocaleString('en-IN') + "* _(Lost due to zero-sale visits)_" + nl;
  report += "• Daily Office Rank: *" + (myRank > 0 ? "#" + myRank : "-") + "* 🏆" + nl;
  report += nl;
  
  report += "*📈 5. GROWTH TRACKER*" + nl;
  report += "• Today: *₹ " + Math.round(todaySales).toLocaleString('en-IN') + "*" + nl;
  report += "• Yesterday: *₹ " + Math.round((dash.yesterday && dash.yesterday.sales) ? dash.yesterday.sales : 0).toLocaleString('en-IN') + "*" + nl;
  report += "• This Week: *₹ " + Math.round(thisWeekSales).toLocaleString('en-IN') + "* " + (paceWeek > 0 ? "(_Need ₹" + Math.round(paceWeek).toLocaleString('en-IN') + " for Target_)" : "(_Target Hit! 🎯_)") + nl;
  report += "• This Month: *₹ " + Math.round(thisMonthSales).toLocaleString('en-IN') + "* " + (paceMonth > 0 ? "(_Need ₹" + Math.round(paceMonth).toLocaleString('en-IN') + " for Target_)" : "(_Target Hit! 🎯_)") + nl;

  return report;
}

function getAreas() {
  var sheet = getSheetSafely("Dealer Master");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var areas = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][2]) {
       areas.push(data[i][2]);
    }
  }
  return [...new Set(areas)].filter(String);
}

function getDealersByArea(area) {
  try {
    var dealerSheet = getSheetSafely("Dealer Master");
    var outSheet = getSheetSafely("Outstanding");
    if (!dealerSheet) return [];

    // 1. Outstanding sheet se Bill aur Cash ka map banayenge
    var outMaps = buildOutstandingMaps_();
    var billMap = outMaps.billMap;
    var cashMap = outMaps.cashMap;

    // 2. Dealer Location GPS map banayenge (Safe read from Dealer Location GPS sheet)
    var dealerGpsMap = {};
    try {
      var gpsSheet = getSheetSafely("Dealer Location GPS");
      if (gpsSheet) {
        var gpsData = gpsSheet.getDataRange().getValues();
        for (var g = 1; g < gpsData.length; g++) {
          var gName = normalizeDealerKey_(gpsData[g][0]);
          var gCoords = String(gpsData[g][2] || "").trim();
          var gLat = parseFloat(gpsData[g][3]);
          var gLng = parseFloat(gpsData[g][4]);
          var gRad = Math.max(DEFAULT_GEOFENCE_RADIUS_METERS || 100, parseFloat(gpsData[g][5]) || 100);
          var isLocked = !isNaN(gLat) && !isNaN(gLng) && gLat !== 0 && gLng !== 0 && Math.abs(gLat) > 1 && Math.abs(gLng) > 1;
          if (gName) {
            dealerGpsMap[gName] = {
              gps: isLocked ? (gCoords || (gLat + "," + gLng)) : "",
              lat: isLocked ? gLat : null,
              lng: isLocked ? gLng : null,
              radius: gRad,
              isLocked: !!isLocked
            };
          }
        }
      }
    } catch(eGps) {
      Logger.log("Error reading GPS sheet: " + eGps.message);
    }

    // 3. Dealer Master se area filter karke final list banayenge
    var data = dealerSheet.getDataRange().getValues();
    var dealers = [];
    var targetArea = String(area || "").trim().toUpperCase();
    
    for (var i = 1; i < data.length; i++) {
      var rowArea = String(data[i][2] || "").trim().toUpperCase();
      var dName = String(data[i][1] || "").trim();
      
      if (rowArea === targetArea && dName) {
        var searchKey = normalizeDealerKey_(dName);

        var gpsInfo = dealerGpsMap[searchKey] || null;
        var hasLocked = (gpsInfo && gpsInfo.isLocked);
        var finalGps = hasLocked ? gpsInfo.gps : "";
        var finalLat = hasLocked ? gpsInfo.lat : null;
        var finalLng = hasLocked ? gpsInfo.lng : null;
        var finalRadius = (gpsInfo && gpsInfo.radius) ? Math.max(DEFAULT_GEOFENCE_RADIUS_METERS || 100, gpsInfo.radius) : (DEFAULT_GEOFENCE_RADIUS_METERS || 100);

        var smartDues = lookupDealerDues_(dName, area, outMaps);
        dealers.push({ 
          name: dName, 
          billPending: smartDues.billPending, 
          cashPending: smartDues.cashPending, 
          gps: finalGps,
          isLocked: !!hasLocked,
          lat: finalLat,
          lng: finalLng,
          radius: finalRadius
        });
      }
    }
    
    dealers.sort(function(a, b) {
      return a.name.localeCompare(b.name);
    });
    
    return dealers;
  } catch (err) {
    Logger.log("Critical error in getDealersByArea: " + err.message);
    return [];
  }
}

function getDealerDetails(dealerName) {
  var sheet = getSheetSafely("Dealer Master");
  if (!sheet) return { billPending: 0, cashPending: 0, gps: "" };
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] == dealerName) {
      return { billPending: data[i][5] || 0, cashPending: data[i][6] || 0, gps: "" };
    }
  }
  return { billPending: 0, cashPending: 0, gps: "" };
}

function getOrCreateDriveUploadFolder_() {
  var props = null;
  try { props = PropertiesService.getScriptProperties(); } catch(eP) {}

  if (DRIVE_FOLDER_ID) {
    try {
      var primaryFolder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
      if (primaryFolder && (!primaryFolder.isTrashed || !primaryFolder.isTrashed())) {
        return primaryFolder;
      }
    } catch(ePrim) {
      Logger.log("Primary DRIVE_FOLDER_ID inaccessible (" + DRIVE_FOLDER_ID + "): " + ePrim.message);
    }
  }

  if (props) {
    try {
      var savedId = props.getProperty("YASH_FALLBACK_DRIVE_FOLDER_ID");
      if (savedId) {
        var savedFolder = DriveApp.getFolderById(savedId);
        if (savedFolder && (!savedFolder.isTrashed || !savedFolder.isTrashed())) {
          return savedFolder;
        }
      }
    } catch(eSaved) {
      try { props.deleteProperty("YASH_FALLBACK_DRIVE_FOLDER_ID"); } catch(eDel) {}
    }
  }

  var fallbackName = "Yash Market Visit Photos";
  try {
    var it = DriveApp.getFoldersByName(fallbackName);
    while (it.hasNext()) {
      var cand = it.next();
      if (cand && (!cand.isTrashed || !cand.isTrashed())) {
        if (props) {
          try { props.setProperty("YASH_FALLBACK_DRIVE_FOLDER_ID", cand.getId()); } catch(eSv1) {}
        }
        return cand;
      }
    }
  } catch(eFind) {}

  var created = DriveApp.getRootFolder().createFolder(fallbackName);
  if (props && created) {
    try { props.setProperty("YASH_FALLBACK_DRIVE_FOLDER_ID", created.getId()); } catch(eSv2) {}
  }
  return created;
}

function uploadFileToDrive(base64Data, fileName) {
  try {
    var raw = String(base64Data || "");
    var type = "image/jpeg";
    var payloadB64 = raw;
    if (raw.indexOf(",") !== -1) {
      var splitBase = raw.split(',');
      type = splitBase[0].split(';')[0].replace('data:', '') || "image/jpeg";
      payloadB64 = splitBase[1] || "";
    }
    var byteCharacters = Utilities.base64Decode(payloadB64);
    var blob = Utilities.newBlob(byteCharacters, type, fileName || ("Selfie_" + Date.now() + ".jpg"));
    var file = null;
    try {
      var folder = getOrCreateDriveUploadFolder_();
      file = folder.createFile(blob);
    } catch (eFolder) {
      Logger.log("Folder upload fallback to Drive root: " + eFolder.message);
      file = DriveApp.createFile(blob);
    }
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (eShare) {}
    return file.getUrl();
  } catch (e) { 
    throw new Error("SYSTEM ERROR: " + e.message); 
  }
}

function saveFormRecord(formObject) {
  var targetDealerName = String(formObject.dealerName || "").trim().toUpperCase();
  if (!targetDealerName) {
    throw new Error("⛔ Dealer Name missing! Kripya dealer select karein.");
  }
  
  // 1. MANDATORY DEALER GPS LOCK ENFORCEMENT
  var gpsSheet = getOrCreateDealerLocationGpsSheet();
  var gpsRows = gpsSheet ? gpsSheet.getDataRange().getValues() : [];
  
  var isDealerGpsLocked = false;
  var lockedLat = 0;
  var lockedLng = 0;
  var allowedRadius = DEFAULT_GEOFENCE_RADIUS_METERS || 100;
  
  for (var g = 1; g < gpsRows.length; g++) {
    if (String(gpsRows[g][0] || "").trim().toUpperCase() === targetDealerName) {
      var latVal = parseFloat(gpsRows[g][3]);
      var lngVal = parseFloat(gpsRows[g][4]);
      var radVal = Math.max(DEFAULT_GEOFENCE_RADIUS_METERS || 100, parseFloat(gpsRows[g][5]) || 100);
      
      if (!isNaN(latVal) && !isNaN(lngVal) && latVal !== 0 && lngVal !== 0 && Math.abs(latVal) > 1 && Math.abs(lngVal) > 1) {
        isDealerGpsLocked = true;
        lockedLat = latVal;
        lockedLng = lngVal;
        allowedRadius = radVal;
      }
      break;
    }
  }
  
  // Fallback check in Dealer Master if not yet synced to GPS sheet
  if (!isDealerGpsLocked) {
    try {
      var dMaster = getSheetSafely("Dealer Master");
      if (dMaster) {
        var mData = dMaster.getDataRange().getValues();
        for (var m = 1; m < mData.length; m++) {
          if (String(mData[m][1] || "").trim().toUpperCase() === targetDealerName) {
            var rawGps = String(mData[m][7] || "").trim();
            if (rawGps.indexOf(",") > -1) {
              var mParts = rawGps.split(",");
              var mLat = parseFloat(mParts[0]);
              var mLng = parseFloat(mParts[1]);
              if (!isNaN(mLat) && !isNaN(mLng) && mLat !== 0 && mLng !== 0 && Math.abs(mLat) > 1 && Math.abs(mLng) > 1) {
                isDealerGpsLocked = true;
                lockedLat = mLat;
                lockedLng = mLng;
                try {
                  gpsSheet.appendRow([
                    mData[m][1],
                    mData[m][2] || "",
                    rawGps,
                    mLat,
                    mLng,
                    DEFAULT_GEOFENCE_RADIUS_METERS,
                    "Dealer Master Auto-Seed",
                    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy"),
                    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "HH:mm:ss"),
                    "https://www.google.com/maps?q=" + mLat + "," + mLng,
                    "Locked"
                  ]);
                } catch(eSeed) {}
              }
            }
            break;
          }
        }
      }
    } catch(eMasterCheck) {}
  }
  
  // STRICT REJECTION: If dealer GPS is NOT locked, block punch!
  if (!isDealerGpsLocked) {
    throw new Error("⛔ VISIT PUNCH BLOCKED! Dealer '" + formObject.dealerName + "' ki GPS location abhi system me lock nahi hai. Kripya pehle dealer shop par khade hokar 'Lock Dealer GPS' karein, uske baad hi visit punch allow hogi.");
  }
  
  // 2. SERVER-SIDE 100M GEOFENCE ENFORCEMENT & ANTI-PROXY CHECK
  if (!formObject.location || formObject.location.indexOf(",") === -1) {
    throw new Error("⛔ Staff GPS location missing! Visit punch karne ke liye phone ka GPS on hona mandatory hai.");
  }
  
  var locParts = formObject.location.split(",");
  var staffLat = parseFloat(locParts[0]);
  var staffLng = parseFloat(locParts[1]);
  if (isNaN(staffLat) || isNaN(staffLng) || staffLat === 0 || staffLng === 0) {
    throw new Error("⛔ Invalid GPS coordinates! Phone ka Location on karein aur GPS refresh karein.");
  }
  
  var distMeters = calculateHaversineDistanceMeters(lockedLat, lockedLng, staffLat, staffLng);
  if (distMeters > allowedRadius) {
    // Log Proxy Breach Attempt
    try {
      var auditSheet = getOrCreateProxyAuditSheet();
      auditSheet.appendRow([
        new Date(),
        formObject.staffName,
        formObject.dealerName,
        formObject.area,
        Math.round(distMeters),
        allowedRadius,
        staffLat,
        staffLng,
        "REJECTED_PROXY_BREACH"
      ]);
    } catch(audErr) {}
    
    throw new Error("⛔ PROXY CHECK-IN REJECTED! Aap dealer '" + formObject.dealerName + "' se " + Math.round(distMeters) + " meters dur hain. Punch sirf 100 meters ke andar hi allowed hai.");
  }
  // 3. CONCURRENCY SCRIPT LOCK & IDEMPOTENT DUPLICATE PUNCH PROTECTION
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000); // Wait up to 15s to serialize rapid clicks
  } catch(eLock) {
    Logger.log("Lock acquisition timeout: " + eLock.message);
  }

  try {
    var sheet = getSheetSafely("Daily Operation");
    if (!sheet) throw new Error("Daily Operation missing");
    
    var currentDate = new Date();
    var dateStr = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), "dd/MM/yyyy");
    var timeStr = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), "HH:mm:ss");
    var nowMs = currentDate.getTime();
    var targetStaff = String(formObject.staffName || "").trim();
    var lastRow = sheet.getLastRow();

    // Check recent rows to block accidental double uploads (within 3 minutes = 180,000 ms)
    if (lastRow > 1) {
      var startRow = Math.max(2, lastRow - 30);
      var numRows = (lastRow - startRow) + 1;
      var recentData = sheet.getRange(startRow, 1, numRows, 6).getValues();
      for (var r = recentData.length - 1; r >= 0; r--) {
        var rDate = extractDateSafe(recentData[r][1]);
        var rStaff = String(recentData[r][3] || "").trim();
        var rDealer = String(recentData[r][5] || "").trim().toUpperCase();
        var rTime = recentData[r][2];
        
        if (rStaff === targetStaff && rDealer === targetDealerName && rDate) {
          var rDateStr = Utilities.formatDate(rDate, Session.getScriptTimeZone(), "dd/MM/yyyy");
          if (rDateStr === dateStr) {
            var rTimeMs = parseTimeToMsSafe(rTime, rDate);
            if (rTimeMs && Math.abs(nowMs - rTimeMs) < 180000) {
              Logger.log("Duplicate visit punch intercepted for " + targetStaff + " at " + targetDealerName + ". Skipping second append.");
              return "Data aur Selfie successfully upload ho gayi! (Duplicate skipped)";
            }
          }
        }
      }
    }
  
  var currentDate = new Date();
  var dateStr = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), "dd/MM/yyyy");
  var timeStr = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), "HH:mm:ss");
  var lastRow = sheet.getLastRow();
  var newVisitId = "YM" + (1000 + lastRow); 

  var photoUrl = "";
  if (formObject.photoData) {
    photoUrl = uploadFileToDrive(formObject.photoData, "Selfie_" + formObject.staffName + "_" + timeStr + ".jpg");
  }

  var rowData = [];
  rowData[0] = newVisitId; 
  rowData[1] = dateStr; 
  rowData[2] = timeStr; 
  rowData[3] = formObject.staffName; 
  rowData[4] = formObject.area; 
  rowData[5] = formObject.dealerName; 
  rowData[6] = ""; 
  rowData[7] = formObject.task; 
  rowData[8] = ""; 
  rowData[9] = ""; 
  rowData[10] = ""; 
  rowData[11] = formObject.location; 
  rowData[12] = ""; 
  rowData[13] = ""; 
  rowData[14] = ""; 
  rowData[15] = ""; 
  rowData[16] = ""; 
  rowData[17] = ""; 
  
  rowData[18] = formObject.bAirpods; 
  rowData[19] = formObject.bNeckband; 
  rowData[20] = formObject.bPowerbank; 
  rowData[21] = formObject.bSmartwatch; 
  rowData[22] = formObject.bHeadphones; 
  
  rowData[23] = formObject.gAirpods; 
  rowData[24] = formObject.gNeckband; 
  rowData[25] = formObject.gPowerbank; 
  rowData[26] = formObject.gSmartwatch;
  rowData[27] = formObject.gHeadphones; 
  
  rowData[28] = formObject.pNeckband; 
  rowData[29] = formObject.pPowerbank; 
  rowData[30] = formObject.pHeadphones; 
  rowData[31] = formObject.pCable; 
  rowData[32] = formObject.pOther; 
  
  rowData[33] = formObject.vAirpods; 
  rowData[34] = formObject.vNeckband; 
  rowData[35] = formObject.vCable; 
  rowData[36] = formObject.vCharger; 
  
  rowData[37] = formObject.mCard; 
  rowData[38] = formObject.pDrive; 
  rowData[39] = formObject.eSsd; 
  
  rowData[40] = formObject.feedback; 
  rowData[41] = photoUrl; 
  rowData[42] = String(formObject.checkInTime || "").trim();
  rowData[43] = String(formObject.dwellMinutes || "").trim();
  try {
    if (!sheet.getRange(1, 43).getValue()) sheet.getRange(1, 43).setValue("Shop Check-In");
    if (!sheet.getRange(1, 44).getValue()) sheet.getRange(1, 44).setValue("Shop Stay Duration");
  } catch(eHdr) {}

  sheet.appendRow(rowData);
    try { CacheService.getScriptCache().remove("yash_ceo_buckets_cache_v2_count"); } catch(eInvCeo) {}
    return "Data aur Selfie successfully upload ho gayi!";
  } finally {
    try { lock.releaseLock(); } catch(eRel) {}
  }
}

function forceDrivePermission() {
  DriveApp.getRootFolder();
}

function authorizeExternalSheet() {
  SpreadsheetApp.openById("1np1XfpYjqXcbbNwT7_Q3XzmxxGrcYKacXQV04p1ilYw");
  Logger.log("✅ Authorization Successful! The app can now read external orders.");
}

// -------------------------------------------------------------
// MORNING BRIEFING OS (CLEAN UI + TARGETS + FIFO OVERDUE + TALLY PDF)
// -------------------------------------------------------------
function generateMorningBriefing(areaName) {
  var areaClean = String(areaName).trim().toUpperCase();
  var now = new Date();
  var startOfMonth = new Date(now.getFullYear(), now.getMonth(), 1).getTime();
  var startOfLastMonth = new Date(now.getFullYear(), now.getMonth() - 1, 1).getTime();
  var endOfLastMonth = new Date(now.getFullYear(), now.getMonth(), 0, 23, 59, 59).getTime();
  
  // WTD Calculation setup
  var dayOfWeek = now.getDay();
  var diffToMonday = now.getDate() - dayOfWeek + (dayOfWeek === 0 ? -6 : 1);
  var startOfThisWeek = new Date(now.getFullYear(), now.getMonth(), diffToMonday).getTime();
  
  var startOfFourMonthsAgo = new Date(now.getFullYear(), now.getMonth() - 4, 1).getTime();
  var thirtyDaysAgo = now.getTime() - (30 * 24 * 60 * 60 * 1000);
  var fourteenDaysAgo = now.getTime() - (14 * 24 * 60 * 60 * 1000);
  
  var staffName = "Unassigned Staff";
  var staffSheet = getSheetSafely("Staff Master");
  
  if (staffSheet) {
    var sData = staffSheet.getDataRange().getValues();
    for (var i = 1; i < sData.length; i++) {
      var sRoleMb = String(sData[i][5] || "").toLowerCase();
      if (sRoleMb.indexOf("promot") !== -1) continue;
      var sAreas = String(sData[i][8] || "").toUpperCase();
      if (sAreas.includes(areaClean)) {
        staffName = String(sData[i][1]).trim();
        break;
      }
    }
  }

  var dealerMaster = getSheetSafely("Dealer Master");
  var dealers = {};
  var totalBillPending = 0;
  var totalCashPending = 0;
  
  if (dealerMaster) {
    var dData = dealerMaster.getDataRange().getValues();
    for (var i = 1; i < dData.length; i++) {
      var dArea = String(dData[i][2]).trim().toUpperCase();
      
      if (dArea === areaClean) {
        var dName = String(dData[i][1]).trim().toUpperCase();
        var bPend = parseFloat(dData[i][5]) || 0;
        var cPend = parseFloat(dData[i][6]) || 0;
        
        dealers[dName] = {
          billPending: bPend,
          cashPending: cPend,
          totalPend: (bPend + cPend),
          totalSales: 0,
          sales30Days: 0,
          salesMTD: 0,
          salesWTD: 0,
          salesLastMonth: 0,
          sales4Months: 0,
          lastOrderDate: 0,
          lastVisitDate: 0,
          lastFeedback: "No updates.",
          visitCount30Days: 0,
          stockOuts: [],
          ordersHistory: [],
          overdueDays: 0,
          unpaidInvoices: []
        };
        totalBillPending += bPend;
        totalCashPending += cPend;
      }
    }
  }
  
  var allOrders = getCachedExternalOrders();
  var mtdSales = 0;
  var wtdSales = 0;
  var brandSales = { 
     "BOAT": 0, 
     "PORTRONICS": 0, 
     "GOBOULT": 0, 
     "VELOCITY": 0, 
     "HIKVISION": 0 
  };
  
  for (var o = 0; o < allOrders.length; o++) {
    var ord = allOrders[o];
    var oShop = String(ord.shop).trim().toUpperCase();
    var ordTime = ord.timeMs;
    
    if (dealers[oShop]) {
      dealers[oShop].totalSales += ord.amount;
      dealers[oShop].ordersHistory.push({ timeMs: ordTime, amount: ord.amount });
      
      if (ordTime > dealers[oShop].lastOrderDate) {
         dealers[oShop].lastOrderDate = ordTime;
      }
      if (ordTime >= thirtyDaysAgo) {
         dealers[oShop].sales30Days += ord.amount;
      }
      if (ordTime >= startOfThisWeek) {
         dealers[oShop].salesWTD += ord.amount;
      }
      if (ordTime >= startOfMonth) {
         dealers[oShop].salesMTD += ord.amount;
      } else if (ordTime >= startOfLastMonth && ordTime <= endOfLastMonth) {
         dealers[oShop].salesLastMonth += ord.amount;
      }
      if (ordTime >= startOfFourMonthsAgo) {
         dealers[oShop].sales4Months += ord.amount;
      }
    }

    if (String(ord.staff).trim() === staffName) {
      if (ordTime >= startOfMonth) {
        mtdSales += ord.amount;
        var itemsList = (ord.items || "").split('|');
        var totalQty = 0;
        var orderBrandQtys = {};

        for (var idx = 0; idx < itemsList.length; idx++) {
          var match = itemsList[idx].match(/^(.*?)(?:\s*x\s*(\d+))?$/i);
          if (match) {
            var pName = match[1].trim().toUpperCase();
            var qty = match[2] ? parseInt(match[2], 10) : 1;
            var extBrand = pName.split(' ')[0];
            
            if (extBrand === "GO" || pName.includes("BOULT")) {
               extBrand = "GOBOULT";
            }
            
            if (brandSales[extBrand] !== undefined) {
               orderBrandQtys[extBrand] = (orderBrandQtys[extBrand] || 0) + qty;
            }
            totalQty += qty;
          }
        }
        
        if (totalQty > 0) {
          var avgItemValue = ord.amount / totalQty;
          for (var b in orderBrandQtys) {
             brandSales[b] += (orderBrandQtys[b] * avgItemValue);
          }
        }
      }
      if (ordTime >= startOfThisWeek) {
         wtdSales += ord.amount;
      }
    }
  }
  
  var visitSheet = getSheetSafely("Daily Operation");
  
  if (visitSheet) {
    var vData = visitSheet.getDataRange().getValues();
    for (var i = 1; i < vData.length; i++) {
      var vShop = String(vData[i][5]).trim().toUpperCase();
      if (dealers[vShop]) {
        var dObj = extractDateSafe(vData[i][1]);
        if (dObj) {
          var vTime = dObj.getTime();
          if (vTime > dealers[vShop].lastVisitDate) {
             dealers[vShop].lastVisitDate = vTime;
             dealers[vShop].lastFeedback = String(vData[i][40] || "");
             dealers[vShop].stockOuts = [];
             
             var stockCols = [
               { idx: 18, name: "BOAT Airpods" }, 
               { idx: 19, name: "BOAT Neckband" }, 
               { idx: 20, name: "BOAT Powerbank" }, 
               { idx: 33, name: "Velocity Airpods" }, 
               { idx: 34, name: "Velocity Neckband" }
             ];
             
             for (var s = 0; s < stockCols.length; s++) {
               if (vData[i][stockCols[s].idx] === "0 (Nil)") {
                  dealers[vShop].stockOuts.push(stockCols[s].name);
               }
             }
          }
          if (vTime >= thirtyDaysAgo) {
             dealers[vShop].visitCount30Days++;
          }
        }
      }
    }
  }

  // FIFO OVERDUE DAYS & LEDGER CALCULATION
  for (var dKey in dealers) {
    var d = dealers[dKey];
    d.unpaidInvoices = [];
    if (d.totalPend > 0) {
      if (d.ordersHistory.length > 0) {
        d.ordersHistory.sort(function(a, b) { return b.timeMs - a.timeMs; }); // Newest first
        var runningPending = d.totalPend;
        var oldestUnpaidTime = d.ordersHistory[0].timeMs;
        
        for (var h = 0; h < d.ordersHistory.length; h++) {
           if (runningPending <= 0) break;
           
           var invAmt = Math.min(d.ordersHistory[h].amount, runningPending);
           var ordTime = d.ordersHistory[h].timeMs;
           var ordDate = new Date(ordTime);
           var ordDateStr = Utilities.formatDate(ordDate, Session.getScriptTimeZone(), "dd MMM yy");
           
           var dueTime = ordTime + (24 * 60 * 60 * 1000); // Assuming next day due
           var dueDate = new Date(dueTime);
           var dueDateStr = Utilities.formatDate(dueDate, Session.getScriptTimeZone(), "dd MMM yy");
           
           var ovDays = Math.floor((now.getTime() - dueTime) / (1000 * 60 * 60 * 24));
           if(ovDays < 0) ovDays = 0;

           d.unpaidInvoices.unshift({
              dateStr: ordDateStr,
              ref: "INV-" + Math.floor(ordTime/10000).toString().substr(-5),
              amt: invAmt,
              dueStr: dueDateStr,
              days: ovDays,
              timeMs: ordTime
           });
           
           runningPending -= invAmt;
           oldestUnpaidTime = ordTime;
        }
        
        d.overdueDays = Math.floor((now.getTime() - oldestUnpaidTime) / (1000 * 60 * 60 * 24));
        if (runningPending > 0) {
           d.overdueDays = d.overdueDays + "+";
           d.unpaidInvoices.unshift({
              dateStr: "Pre-History",
              ref: "OPEN-BAL",
              amt: runningPending,
              dueStr: "-",
              days: d.overdueDays
           });
        }
      } else {
        d.overdueDays = "Old Balance";
        d.unpaidInvoices.push({
           dateStr: "Pre-History",
           ref: "OPEN-BAL",
           amt: d.totalPend,
           dueStr: "-",
           days: "-"
        });
      }
    }
  }
  
  var outstandingList = [];
  var dealerArray = [];
  
  for (var dKey in dealers) {
    dealerArray.push({ name: dKey, data: dealers[dKey] });
    if (dealers[dKey].totalPend > 0) {
       outstandingList.push({ name: dKey, data: dealers[dKey] });
    }
  }
  
  outstandingList.sort(function(a, b) { 
     return b.data.totalPend - a.data.totalPend; 
  });
  
  dealerArray.sort(function(a, b) { 
     return b.data.sales30Days - a.data.sales30Days; 
  });

  var vips = [];
  var sleepingGiants = [];
  var stockOutOpps = [];
  
  for (var i = 0; i < dealerArray.length; i++) {
    var d = dealerArray[i].data;
    var n = dealerArray[i].name;
    
    if (d.sales30Days > 0) {
       vips.push(n);
    }
    if (d.totalSales > 0 && d.sales30Days === 0) {
       sleepingGiants.push(n);
    }
    if (d.stockOuts.length > 0) {
       stockOutOpps.push(n + " (" + d.stockOuts.join(", ") + ")");
    }
  }
  
  // PDF Generation (Matched to Tally List)
  var totalAreaPend = 0;
  for (var i = 0; i < outstandingList.length; i++) {
      totalAreaPend += outstandingList[i].data.totalPend;
  }
  
  var pdfHtml = "<div style='font-family: Arial, sans-serif; font-size: 12px;'>";
  pdfHtml += "<p>List of outstanding due.<br>";
  pdfHtml += "Total Customers: " + outstandingList.length + "<br>";
  pdfHtml += "Total Amount: " + totalAreaPend.toLocaleString('en-IN') + "</p>";
  pdfHtml += "<p>Group: " + areaClean + "</p><br>";
  
  for (var p = 0; p < outstandingList.length; p++) {
    var od = outstandingList[p];
    pdfHtml += "<h3 style='text-align: center; margin-bottom: 5px; font-size: 14px;'>" + od.name + "</h3>";
    pdfHtml += "<table border='1' cellpadding='5' cellspacing='0' style='width:100%; border-collapse: collapse; text-align: center; margin-bottom: 20px;'>";
    pdfHtml += "<tr style='background-color: #f2f2f2;'><th>Date</th><th>Ref. No.</th><th>Pending Amount</th><th>Due on</th><th>Overdue by days</th></tr>";
    
    var dealerTotal = 0;
    var invs = od.data.unpaidInvoices;
    
    for(var x=0; x<invs.length; x++) {
        pdfHtml += "<tr>";
        pdfHtml += "<td>" + invs[x].dateStr + "</td>";
        pdfHtml += "<td>" + invs[x].ref + "</td>";
        pdfHtml += "<td>" + invs[x].amt.toLocaleString('en-IN') + "</td>";
        pdfHtml += "<td>" + invs[x].dueStr + "</td>";
        pdfHtml += "<td>" + invs[x].days + "</td>";
        pdfHtml += "</tr>";
        dealerTotal += invs[x].amt;
    }
    
    pdfHtml += "<tr><td colspan='2' style='text-align: right; font-weight: bold;'>Total</td><td style='font-weight: bold;'>" + dealerTotal.toLocaleString('en-IN') + "</td><td colspan='2'></td></tr>";
    pdfHtml += "</table>";
  }
  pdfHtml += "</div>";

  var pdfUrl = "";
  try {
    var blob = Utilities.newBlob(pdfHtml, MimeType.HTML).getAs(MimeType.PDF);
    blob.setName("Outstanding_" + areaClean.replace(/\s+/g, '_') + "_" + Utilities.formatDate(now, Session.getScriptTimeZone(), "dd-MMM").toUpperCase() + ".pdf");
    var folder = getOrCreateDriveUploadFolder_();
    var newFile = folder.createFile(blob);
    newFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    pdfUrl = newFile.getUrl();
  } catch(e) { 
    pdfUrl = "Drive Error"; 
  }
  
  var nl = "\n";
  var report = "━━━━━━━━━━━━━━━━━━━" + nl;
  report += "🌅 *MORNING ROUTE PLAN* ���" + nl;
  report += "━━━━━━━━━━━━━━━━━━━" + nl;
  report += "• *Area:* " + areaClean + nl;
  report += "👤 *Staff:* " + staffName + nl;
  report += "• *Date:* " + Utilities.formatDate(now, Session.getScriptTimeZone(), "dd-MMM-yyyy") + nl + nl;
  
  var totalTarget = 1000000; // 10 Lakhs Total
  var targetPct = Math.round((mtdSales / totalTarget) * 100);
  
  var wtdTarget = 250000; // 2.5 Lakhs per Week
  var wtdPct = Math.round((wtdSales / wtdTarget) * 100);

  report += "🎯 *TARGET vs ACHIEVEMENT*" + nl;
  report += "• *MTD (Is Mahine):* ₹" + (mtdSales/100000).toFixed(2) + "L / �����10L (" + targetPct + "%)" + nl;
  report += "• *WTD (Is Hafte):* ₹" + (wtdSales/100000).toFixed(2) + "L / ₹2.5L (" + wtdPct + "%)" + nl + nl;
  
  report += "📊 *BRAND TARGETS (MTD)*" + nl;
  report += "• *boAt:* ₹" + (brandSales["BOAT"]/1000).toFixed(1) + "k / ₹2.5L" + nl;
  report += "• *Portronics:* ₹" + (brandSales["PORTRONICS"]/1000).toFixed(1) + "k / ₹2.5L" + nl;
  report += "• *GoBoult:* ₹" + (brandSales["GOBOULT"]/1000).toFixed(1) + "k / ₹2.5L" + nl;
  report += "• *Velocity:* ₹" + (brandSales["VELOCITY"]/1000).toFixed(1) + "k / ₹2.5L" + nl;
  report += "• *Hikvision:* ₹" + (brandSales["HIKVISION"]/1000).toFixed(1) + "k / ₹1.0L" + nl;
  
  report += "━━━━━━━━━━━━━━━━━━━" + nl;
  
  report += "💰 *TOP 5 VASOOLI (OUTSTANDING)*" + nl;
  for (var v = 0; v < Math.min(5, outstandingList.length); v++) {
    var od = outstandingList[v];
    var overdueTxt = (typeof od.data.overdueDays === 'number') ? od.data.overdueDays + " days old" : od.data.overdueDays;
    report += (v+1) + ". " + od.name + " - *₹" + od.data.totalPend.toLocaleString('en-IN') + "* (" + overdueTxt + ")" + nl;
  }
  
  if (outstandingList.length === 0) {
     report += "✅ No pending dues!" + nl;
  }
  report += nl + "📄 *Full PDF List:* " + nl + pdfUrl + nl;
  
  report += "━━━━��━━━━━━━━━━━━━━" + nl;
  
  report += "🚀 *TOP 5 VIP (POTENTIAL & TARGET)*" + nl;
  var topVips = vips.slice(0, 5);
  if (topVips.length > 0) {
    for (var i = 0; i < topVips.length; i++) {
      var vName = topVips[i];
      var vData = dealers[vName];
      var avg4M = Math.round(vData.sales4Months / 4);
      
      report += (i+1) + ". *" + vName + "*" + nl;
      report += "   📈 Is Mahine: •" + (vData.salesMTD/1000).toFixed(1) + "k | Pichle Mahine: ₹" + (vData.salesLastMonth/1000).toFixed(1) + "k" + nl;
      report += "   📊 4-Month Avg: ₹" + (avg4M/1000).toFixed(1) + "k" + nl;
    }
  } else { 
     report += "Koi VIP data nahi." + nl; 
  }
  report += nl;
  
  report += "⚠️ *AT-RISK (30 DAYS ZERO SALE)*" + nl;
  if (sleepingGiants.length > 0) {
    for (var i = 0; i < sleepingGiants.length; i++) {
       report += (i+1) + ". " + sleepingGiants[i] + nl;
    }
  } else { 
     report += "Sab clear hai ✅" + nl; 
  }
  report += nl;
  
  report += "📦 *STOCK OUT (ORDER NIKALO)*" + nl;
  var topStockOuts = stockOutOpps.slice(0, 5);
  if (topStockOuts.length > 0) {
    for (var i = 0; i < topStockOuts.length; i++) {
       report += "👉 " + topStockOuts[i] + nl;
    }
  } else { 
     report += "No stock outs reported." + nl; 
  }
  
  report += "━━━━━━━━━━━━━���━━━━━━" + nl;
  report += "🔥 *Faad do aaj market!* 🔥";
  
  return encodeURIComponent(report);
}
function testDuesCheck() {
  var area = "Manik Chwk + Asha Sqre + Pachpir"; // ya koi bhi area
  var result = getDealersByArea(area);
  Logger.log(JSON.stringify(result, null, 2));
}

// =====================================================================
// DEALER LOCATION GPS & LIVE STAFF TRACKING ENGINE
// =====================================================================
var DEFAULT_GEOFENCE_RADIUS_METERS = 100;
var HQ_COORDS = { lat: 19.088889, lon: 74.733667 };

function getOrCreateDealerLocationGpsSheet() {
  var ss = getActiveSpreadsheet();
  var sheet = getSheetSafely("Dealer Location GPS");
  if (!sheet) {
    sheet = ss.insertSheet("Dealer Location GPS");
    var headers = [
      "Dealer Name",
      "Area",
      "Locked GPS (Lat, Lng)",
      "Latitude",
      "Longitude",
      "Geofence Radius (Meters)",
      "Locked By",
      "Locked Date",
      "Locked Time",
      "Google Maps Link",
      "Status"
    ];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#0d6efd").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
    
    syncDealersToGpsSheet(sheet);
  }
  return sheet;
}

function syncDealersToGpsSheet(targetSheet) {
  try {
    var dMaster = getSheetSafely("Dealer Master");
    if (!dMaster) return;
    var dData = dMaster.getDataRange().getValues();
    var existingNames = {};
    var currentRows = targetSheet.getDataRange().getValues();
    for (var r = 1; r < currentRows.length; r++) {
      if (currentRows[r][0]) existingNames[String(currentRows[r][0]).trim().toUpperCase()] = true;
    }
    
    var rowsToAdd = [];
    for (var i = 1; i < dData.length; i++) {
      var dName = String(dData[i][1] || "").trim();
      var dArea = String(dData[i][2] || "").trim();
      if (dName && !existingNames[dName.toUpperCase()]) {
        var existingGps = String(dData[i][7] || "").trim();
        var lat = "";
        var lng = "";
        var status = "Pending Lock (Unlocked)";
        var mapsLink = "";
        if (existingGps.indexOf(",") > -1) {
          var parts = existingGps.split(",");
          lat = parseFloat(parts[0]) || "";
          lng = parseFloat(parts[1]) || "";
          if (lat && lng) {
            status = "Locked";
            mapsLink = "https://www.google.com/maps?q=" + lat + "," + lng;
          }
        }
        rowsToAdd.push([
          dName,
          dArea,
          existingGps,
          lat,
          lng,
          DEFAULT_GEOFENCE_RADIUS_METERS,
          lat ? "System Import" : "",
          lat ? Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy") : "",
          lat ? Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "HH:mm:ss") : "",
          mapsLink,
          status
        ]);
        existingNames[dName.toUpperCase()] = true;
      }
    }
    if (rowsToAdd.length > 0) {
      targetSheet.getRange(targetSheet.getLastRow() + 1, 1, rowsToAdd.length, rowsToAdd[0].length).setValues(rowsToAdd);
    }
  } catch(e) {
    Logger.log("Error syncing dealers to GPS sheet: " + e.message);
  }
}

function getOrCreateLiveTrackingSheet() {
  var ss = getActiveSpreadsheet();
  var sheet = getSheetSafely("Live Staff Tracking");
  if (!sheet) {
    sheet = ss.insertSheet("Live Staff Tracking");
    var headers = [
      "Staff Name",
      "Last Latitude",
      "Last Longitude",
      "Accuracy (M)",
      "Speed (km/h)",
      "Distance from HQ (km)",
      "Last Ping Time",
      "Date",
      "Google Maps Link",
      "Status"
    ];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#198754").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
  }

  return sheet;
}

function getOrCreateProxyAuditSheet() {
  var ss = getActiveSpreadsheet();
  var sheet = getSheetSafely("Proxy Audit Log");
  if (!sheet) {
    sheet = ss.insertSheet("Proxy Audit Log");
    var headers = [
      "Timestamp",
      "Staff Name",
      "Dealer Name",
      "Area",
      "Attempted Distance (M)",
      "Allowed Radius (M)",
      "Attempted Lat",
      "Attempted Lng",
      "Status"
    ];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#dc3545").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function calculateHaversineDistanceMeters(lat1, lon1, lat2, lon2) {
  var R = 6371000;
  var dLat = (lat2 - lat1) * Math.PI / 180;
  var dLon = (lon2 - lon1) * Math.PI / 180;
  var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
          Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) *
          Math.sin(dLon / 2) * Math.sin(dLon / 2);
  var c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return R * c;
}

function lockDealerGPS(dealerName, area, lat, lng, staffName) {
  try {
    var sheet = getOrCreateDealerLocationGpsSheet();
    var data = sheet.getDataRange().getValues();
    lat = parseFloat(lat);
    lng = parseFloat(lng);
    if (!lat || !lng || isNaN(lat) || isNaN(lng)) {
      return { success: false, message: "Valid GPS Coordinates required!" };
    }
    
    var currentDate = new Date();
    var dateStr = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), "dd/MM/yyyy");
    var timeStr = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), "HH:mm:ss");
    var mapsUrl = "https://www.google.com/maps?q=" + lat + "," + lng;
    var gpsStr = lat + "," + lng;
    var updated = false;
    
    dealerName = String(dealerName).trim();
    var targetKey = normalizeDealerKey_(dealerName);
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === dealerName.toUpperCase() || (targetKey && normalizeDealerKey_(data[i][0]) === targetKey)) {
        sheet.getRange(i + 1, 3, 1, 9).setValues([[
          gpsStr,
          lat,
          lng,
          DEFAULT_GEOFENCE_RADIUS_METERS,
          staffName || "Staff",
          dateStr,
          timeStr,
          mapsUrl,
          "Locked"
        ]]);
        updated = true;
      }
    }
    
    if (!updated) {
      sheet.appendRow([
        dealerName,
        area || "",
        gpsStr,
        lat,
        lng,
        DEFAULT_GEOFENCE_RADIUS_METERS,
        staffName || "Staff",
        dateStr,
        timeStr,
        mapsUrl,
        "Locked"
      ]);
    }
    
    // Also update Dealer Master if exists
    try {
      var dMaster = getSheetSafely("Dealer Master");
      if (dMaster) {
        var mData = dMaster.getDataRange().getValues();
        for (var m = 1; m < mData.length; m++) {
          if (String(mData[m][1]).trim().toUpperCase() === dealerName.toUpperCase() || (targetKey && normalizeDealerKey_(mData[m][1]) === targetKey)) {
            dMaster.getRange(m + 1, 8).setValue(gpsStr);
          }
        }
      }
    } catch(errM) {}
    
    cacheClearChunked("yash_all_dealers_cache_v1");
    return {
      success: true,
      message: "Dealer '" + dealerName + "' location locked successfully at (" + lat.toFixed(5) + ", " + lng.toFixed(5) + ") in 'Dealer Location GPS' sheet!",
      gps: gpsStr,
      lat: lat,
      lng: lng,
      radius: DEFAULT_GEOFENCE_RADIUS_METERS
    };
  } catch(e) {
    return { success: false, message: "Lock GPS Error: " + e.message };
  }
}

function updateStaffLiveLocation(staffName, lat, lng, speed, accuracy) {
  try {
    if (!staffName || !lat || !lng) return { success: false };
    lat = parseFloat(lat);
    lng = parseFloat(lng);
    speed = parseFloat(speed) || 0;
    accuracy = parseFloat(accuracy) || 0;
    
    var sheet = getOrCreateLiveTrackingSheet();
    var data = sheet.getDataRange().getValues();
    var currentDate = new Date();
    var dateStr = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), "dd/MM/yyyy");
    var timeStr = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), "HH:mm:ss");
    var distFromHQ = (calculateHaversineDistanceMeters(HQ_COORDS.lat, HQ_COORDS.lon, lat, lng) / 1000).toFixed(2);
    var mapsUrl = "https://www.google.com/maps?q=" + lat + "," + lng;
    
    var found = false;
    staffName = String(staffName).trim();
    
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === staffName.toUpperCase()) {
        sheet.getRange(i + 1, 2, 1, 9).setValues([[
          lat,
          lng,
          accuracy,
          speed,
          distFromHQ,
          timeStr,
          dateStr,
          mapsUrl,
          "Online"
        ]]);
        found = true;
        break;
      }
    }
    
    if (!found) {
      sheet.appendRow([
        staffName,
        lat,
        lng,
        accuracy,
        speed,
        distFromHQ,
        timeStr,
        dateStr,
        mapsUrl,
        "Online"
      ]);
    }
    
    return { success: true };
  } catch(e) {
    return { success: false, error: e.message };
  }
}

function getLiveStaffRadar(requestingRole) {
  var role = String(requestingRole || "ceo").trim().toLowerCase();
  if (role !== "owner" && role !== "ceo" && role !== "superadmin" && role !== "accountant" && role !== "director" && role !== "mis" && role !== "crm" && role !== "admin" && role !== "manager") {
    return { success: false, error: "Access Denied: Only CEO / Owner can access Live Staff Radar." };
  }
  try {
    // 1. Build active Sales Staff allowlist from Staff Master
    var activeSalesMap = {};
    var smSheet = getSheetSafely("Staff Master");
    if (smSheet && smSheet.getLastRow() > 1) {
      var smData = smSheet.getDataRange().getValues();
      for (var s = 1; s < smData.length; s++) {
        var sName = String(smData[s][1] || "").trim();
        var sRole = String(smData[s][5] || "").trim().toLowerCase();
        if (sName && (sRole.indexOf("sales") !== -1 || sRole.indexOf("field") !== -1)) {
          activeSalesMap[sName.toUpperCase()] = sName;
        }
      }
    }

    var sheet = getOrCreateLiveTrackingSheet();
    var data = sheet.getDataRange().getValues();
    var staffMap = {};
    var tz = Session.getScriptTimeZone();

    // 2. Scan rows & keep the MOST RECENT valid GPS row per active Sales Boy
    for (var i = 1; i < data.length; i++) {
      var rawName = String(data[i][0] || "").trim();
      if (!rawName) continue;

      var normKey = rawName.toUpperCase();
      // Strictly exclude non-Sales staff (e.g., CEO, MIS, removed employees like Naresh Mishal / Misal)
      if (Object.keys(activeSalesMap).length > 0 && !activeSalesMap[normKey]) continue;

      var lat = parseFloat(data[i][1]);
      var lng = parseFloat(data[i][2]);
      // Skip legacy JSON/ID rows where lat/lng are invalid numbers
      if (isNaN(lat) || isNaN(lng) || lat === 0 || lng === 0) continue;

      var rawDate = data[i][7];
      var dObj = extractDateSafe(rawDate);
      var rawTime = data[i][6];
      var timeMs = dObj ? (parseTimeToMsSafe(rawTime, dObj) || dObj.getTime()) : 0;

      // Only replace existing record if this row is newer (prevents stale Nov rows overwriting today's row 2/3!)
      if (staffMap[normKey] && timeMs <= staffMap[normKey]._tsMs) {
        continue;
      }

      var dateFormatted = "";
      if (dObj) {
        dateFormatted = Utilities.formatDate(dObj, tz, "dd/MM/yyyy");
      } else {
        var dStr = String(rawDate || "").trim();
        if (dStr.indexOf("1899") === -1) dateFormatted = dStr;
      }
      var timeFormatted = formatTimeSafe(rawTime);
      var distKm = Number((calculateHaversineDistanceMeters(HQ_COORDS.lat, HQ_COORDS.lon, lat, lng) / 1000).toFixed(2));
      var speed = Number(data[i][4]) || 0;
      var acc = Number(data[i][3]) || 0;
      var mapsUrl = "https://www.google.com/maps?q=" + lat + "," + lng;

      staffMap[normKey] = {
        name: activeSalesMap[normKey] || rawName,
        lat: lat,
        lng: lng,
        accuracy: acc,
        speed: speed,
        distFromHQ: distKm,
        lastTime: timeFormatted,
        date: dateFormatted,
        mapsUrl: mapsUrl,
        status: String(data[i][9] || "Online"),
        _tsMs: timeMs
      };
    }

    var list = [];
    for (var k in staffMap) {
      delete staffMap[k]._tsMs;
      list.push(staffMap[k]);
    }
    list.sort(function(a, b) { return a.name.localeCompare(b.name); });

    return { success: true, staff: list };
  } catch(e) {
    return { success: false, error: e.message };
  }
}

function getAllDealersGroupedByArea() {
  try {
    try {
      var cachedDealers = cacheGetChunked("yash_all_dealers_cache_v1");
      if (cachedDealers) {
        var parsedD = JSON.parse(cachedDealers);
        if (parsedD && parsedD.areas && parsedD.areas.length > 0) return parsedD;
      }
    } catch(eCD) {}

    var dMaster = getSheetSafely("Dealer Master");
    var outSheet = getSheetSafely("Outstanding");
    var gpsSheet = getSheetSafely("Dealer Location GPS");
    
    if (!dMaster) return { areas: [], grouped: {} };

    var outMaps = buildOutstandingMaps_();
    var billMap = outMaps.billMap;
    var cashMap = outMaps.cashMap;

    var dealerGpsMap = {};
    if (gpsSheet) {
      try {
        var gpsData = gpsSheet.getDataRange().getValues();
        for (var g = 1; g < gpsData.length; g++) {
          var gName = normalizeDealerKey_(gpsData[g][0]);
          var gCoords = String(gpsData[g][2] || "").trim();
          var gLat = parseFloat(gpsData[g][3]);
          var gLng = parseFloat(gpsData[g][4]);
          var gRad = Math.max(DEFAULT_GEOFENCE_RADIUS_METERS || 100, parseFloat(gpsData[g][5]) || 100);
          var isLocked = !isNaN(gLat) && !isNaN(gLng) && gLat !== 0 && gLng !== 0 && Math.abs(gLat) > 1 && Math.abs(gLng) > 1;
          if (gName) {
            dealerGpsMap[gName] = {
              gps: isLocked ? (gCoords || (gLat + "," + gLng)) : "",
              lat: isLocked ? gLat : null,
              lng: isLocked ? gLng : null,
              radius: gRad,
              isLocked: !!isLocked
            };
          }
        }
      } catch(eG) {}
    }

    var data = dMaster.getDataRange().getValues();
    var grouped = {};
    var areaSet = {};

    for (var i = 1; i < data.length; i++) {
      var dArea = String(data[i][2] || "").trim();
      var dName = String(data[i][1] || "").trim();
      if (dArea && dName) {
        areaSet[dArea] = true;
        if (!grouped[dArea]) grouped[dArea] = [];

        var searchKey = normalizeDealerKey_(dName);
        var gpsInfo = dealerGpsMap[searchKey] || null;
        var hasLocked = (gpsInfo && gpsInfo.isLocked);
        var finalGps = hasLocked ? gpsInfo.gps : "";
        var finalLat = hasLocked ? gpsInfo.lat : null;
        var finalLng = hasLocked ? gpsInfo.lng : null;
        var finalRadius = (gpsInfo && gpsInfo.radius) ? Math.max(DEFAULT_GEOFENCE_RADIUS_METERS || 100, gpsInfo.radius) : (DEFAULT_GEOFENCE_RADIUS_METERS || 100);

        var smartDuesG = lookupDealerDues_(dName, dArea, outMaps);
        grouped[dArea].push({
          name: dName,
          billPending: smartDuesG.billPending,
          cashPending: smartDuesG.cashPending,
          gps: finalGps,
          isLocked: !!hasLocked,
          lat: finalLat,
          lng: finalLng,
          radius: finalRadius
        });
      }
    }

    var areas = Object.keys(areaSet).sort();
    for (var a = 0; a < areas.length; a++) {
      grouped[areas[a]].sort(function(x, y) { return x.name.localeCompare(y.name); });
    }

    var resObj = { areas: areas, grouped: grouped };
    try { cachePutChunked("yash_all_dealers_cache_v1", JSON.stringify(resObj), 180); } catch(eSaveD) {}
    return resObj;
  } catch(err) {
    Logger.log("Error in getAllDealersGroupedByArea: " + err.message);
    return { areas: [], grouped: {} };
  }
}


function doPost(e) {
  try {
    var payload = {};
    if (e && e.postData && e.postData.contents) {
      try {
        payload = JSON.parse(e.postData.contents);
      } catch(errJ) {
        payload = e.parameter || {};
      }
    } else if (e && e.parameter) {
      payload = e.parameter;
    }

    var action = payload.action;
    if (action === "updateDealerGPS") {
      var gpsRes = lockDealerGPS(
        payload.dealerName,
        payload.area || "",
        payload.lat,
        payload.lng,
        payload.staffName || "Admin"
      );
      return ContentService.createTextOutput(JSON.stringify(gpsRes)).setMimeType(ContentService.MimeType.JSON);
    }
    if (action === "verifyPromoterByPhone" || action === "getPromoterProducts" || action === "getPromoterShops" || action === "getPromoterDashboard" || action === "issuePromoterStock" || action === "recordPromoterSale" || action === "recordPromoterCartSale" || action === "closePromoterBatch" || action === "getDealerPromoterStock" || action === "updateDealerPromoterStockAudit") {
      var promRes = handlePromoterApiAction_(action, payload);
      return ContentService.createTextOutput(JSON.stringify(promRes)).setMimeType(ContentService.MimeType.JSON);
    }
    if (action === "updateStaffLocation" || payload.event === "SALES_LIVE_GPS" || action === "logEvent") {
      var staffName = payload.staffName || payload.shopName || payload.name || payload.phone || "Staff";
      var lat = payload.lat;
      var lng = payload.lng;
      var speed = payload.speed;
      var acc = payload.accuracy || payload.acc;

      if (payload.details && typeof payload.details === "string") {
        try {
          var det = JSON.parse(payload.details);
          if (det.lat) lat = det.lat;
          if (det.lng) lng = det.lng;
          if (det.speed) speed = det.speed;
          if (det.acc) acc = det.acc;
        } catch(eDet) {}
      }

      var res = updateStaffLiveLocation(staffName, lat, lng, speed, acc);
      return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ success: true, message: "Action received" })).setMimeType(ContentService.MimeType.JSON);
  } catch(errPost) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: errPost.message })).setMimeType(ContentService.MimeType.JSON);
  }
}


// =====================================================================
// FIELD ATTENDANCE & PERFORMANCE BRIDGE ENGINE
// Connects Market Visits to Attendance App
// =====================================================================

function getOrCreateFieldAttendanceMetaSheet(ss) {
  if (!ss) ss = getActiveSpreadsheet();
  var sheet = getSheetSafely("Field Attendance Meta");
  if (!sheet) {
    sheet = ss.insertSheet("Field Attendance Meta");
    var headers = [
      "Date",
      "Staff Name",
      "First Visit Time",
      "Last Visit Time",
      "Unique Shops Visited",
      "Total Market Hours",
      "Max Idle Gap (Mins)",
      "First Visit <= 11:30 AM",
      "12+ Shops Visited",
      "Market Hours OK",
      "Gap <= 90m OK",
      "Final Day Status",
      "Grace Buffer Used",
      "Remaining Buffers",
      "Remarks / Penalties"
    ];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#0f172a").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getStaffMonthlyGraceBufferCount(staffName, monthYearStr) {
  try {
    var ss = getActiveSpreadsheet();
    var sheet = getOrCreateFieldAttendanceMetaSheet(ss);
    var data = sheet.getDataRange().getValues();
    var usedCount = 0;
    var staffLower = String(staffName || "").trim().toLowerCase();
    
    // Default 3 buffers per month
    var policyEffectiveDate = new Date(2026, 11, 1, 0, 0, 0, 0);
    for (var r = 1; r < data.length; r++) {
      var rDate = data[r][0];
      var rDateObj = (rDate instanceof Date) ? rDate : extractDateSafe(rDate);
      if (!rDateObj || rDateObj.getTime() < policyEffectiveDate.getTime()) continue;
      var rStaff = String(data[r][1] || "").trim().toLowerCase();
      var rBufferUsed = String(data[r][12] || "").trim().toUpperCase();
      
      var rMonthYear = "";
      if (rDate instanceof Date) {
        rMonthYear = (rDate.getMonth() + 1) + "/" + rDate.getFullYear();
      } else if (typeof rDate === "string" && rDate.indexOf("/") > -1) {
        var parts = rDate.split("/");
        if (parts.length >= 3) rMonthYear = parseInt(parts[1], 10) + "/" + parts[2];
      }
      
      if (rStaff === staffLower && rMonthYear === monthYearStr && (rBufferUsed === "YES" || rBufferUsed === "TRUE" || rBufferUsed === "1")) {
        usedCount++;
      }
    }
    return Math.max(0, 3 - usedCount);
  } catch(e) {
    Logger.log("Error in getStaffMonthlyGraceBufferCount: " + e.message);
    return 3;
  }
}

function evaluateAndSyncDailyFieldAttendance(staffName, targetDate) {
  try {
    var ss = getActiveSpreadsheet();
    var staffClean = String(staffName || "").trim();
    if (!staffClean) return { success: false, error: "Staff name missing" };
    
    var dateObj = targetDate ? new Date(targetDate) : new Date();
    dateObj.setHours(0, 0, 0, 0);
    var targetDateStr = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "dd/MM/yyyy");
    var monthYearStr = (dateObj.getMonth() + 1) + "/" + dateObj.getFullYear();
    
    var opSheet = getSheetSafely("Daily Operation");
    if (!opSheet) return { success: false, error: "Daily Operation sheet missing" };
    
    var opData = opSheet.getDataRange().getValues();
    var staffLower = staffClean.toLowerCase();
    var dayVisits = [];
    var isOutstation = false;
    
    for (var i = 1; i < opData.length; i++) {
      var rStaff = String(opData[i][3] || "").trim().toLowerCase();
      if (rStaff !== staffLower) continue;
      
      var rDate = extractDateSafe(opData[i][1]);
      if (!rDate) continue;
      
      var checkDate = new Date(rDate);
      checkDate.setHours(0, 0, 0, 0);
      if (checkDate.getTime() === dateObj.getTime()) {
        var dealerName = String(opData[i][5] || "").trim();
        var areaName = String(opData[i][4] || "").trim().toUpperCase();
        
        // Outstation detection via shared city vs outstation classifier
        if (isOutstationVisitForPetrol_(areaName, 0)) {
          isOutstation = true;
        }
        
        dayVisits.push({
          time: rDate,
          dealer: dealerName,
          area: areaName
        });
      }
    }
    
    // Sort visits chronologically
    dayVisits.sort(function(a, b) { return a.time.getTime() - b.time.getTime(); });
    
    var uniqueDealersSet = {};
    for (var v = 0; v < dayVisits.length; v++) {
      var dKey = dayVisits[v].dealer.toUpperCase();
      if (dKey) uniqueDealersSet[dKey] = true;
    }
    var uniqueShopsCount = Object.keys(uniqueDealersSet).length;
    
    var firstVisitTime = dayVisits.length > 0 ? dayVisits[0].time : null;
    var lastVisitTime = dayVisits.length > 0 ? dayVisits[dayVisits.length - 1].time : null;
    
    var firstVisitStr = firstVisitTime ? Utilities.formatDate(firstVisitTime, Session.getScriptTimeZone(), "HH:mm") : "--:--";
    var lastVisitStr = lastVisitTime ? Utilities.formatDate(lastVisitTime, Session.getScriptTimeZone(), "HH:mm") : "--:--";
    
    // 1. Rule 1: First Visit <= 11:30 AM
    var isFirstVisitOk = false;
    if (firstVisitTime) {
      var h = firstVisitTime.getHours();
      var m = firstVisitTime.getMinutes();
      if (h < 11 || (h === 11 && m <= 30)) {
        isFirstVisitOk = true;
      }
    }
    
    // 2. Rule 2: Minimum 12 unique dealers
    var isShopsOk = isEmergency ? (uniqueShopsCount >= 6) : (uniqueShopsCount >= 12);
    
    // 3. Rule 3: Market Time (City: 7h, Outstation: 6h)
    var reqHours = isOutstation ? 6.0 : 7.0;
    var emergencyCheck = checkStaffDailyEmergencyApproved(staffClean, dateObj);
    var isEmergency = emergencyCheck.isApproved;
    if (isEmergency) {
      reqHours = isOutstation ? 3.0 : 3.5;
    }
    var marketHours = 0;
    if (firstVisitTime && lastVisitTime) {
      marketHours = (lastVisitTime.getTime() - firstVisitTime.getTime()) / (1000 * 60 * 60);
    }
    var isMarketHoursOk = (marketHours >= (reqHours - 0.15)); // 10-min rounding buffer
    
    // 4. Rule 4: Maximum 90-min idle gap between consecutive visits
    var maxGapMinutes = 0;
    for (var g = 1; g < dayVisits.length; g++) {
      var gapMs = dayVisits[g].time.getTime() - dayVisits[g - 1].time.getTime();
      var gapMins = Math.round(gapMs / (1000 * 60));
      if (gapMins > maxGapMinutes) maxGapMinutes = gapMins;
    }
    var isGapOk = (dayVisits.length <= 1) || (maxGapMinutes <= 90);
    
    // Policy effective date: 01/12/2026 (December 1, 2026)
    var policyEffectiveDate = new Date(2026, 11, 1, 0, 0, 0, 0); // Month 11 is December
    var isPolicyActive = (dateObj.getTime() >= policyEffectiveDate.getTime());
    
    // Remaining buffers for month
    var buffersLeft = getStaffMonthlyGraceBufferCount(staffClean, monthYearStr);
    
    var allRulesPassed = (isFirstVisitOk && isShopsOk && isMarketHoursOk && isGapOk);
    var finalStatus = "Absent";
    var bufferUsed = false;
    var remarks = "";
    
    if (dayVisits.length === 0) {
      finalStatus = "Absent";
      remarks = "No visits punched in Market App";
    } else if (!isPolicyActive) {
      // PRIOR TO 01/12/2026: No penalty, buffers remain intact
      finalStatus = "Full Day";
      bufferUsed = false;
      remarks = "Full Day (Naya Attendance & Performance Niyam 01/12/2026 se shuru hoga)";
    } else if (allRulesPassed) {
      finalStatus = "Full Day";
      remarks = "All 4 Market Rules Satisfied (12+ shops, 7h/6h, 11:30 check-in, gap <= 90m)";
    } else {
      var failureReasons = [];
      if (!isFirstVisitOk) failureReasons.push("1st Visit after 11:30 AM (" + firstVisitStr + ")");
      if (!isShopsOk) failureReasons.push("Only " + uniqueShopsCount + (isEmergency ? "/6" : "/12") + " unique shops visited");
      if (!isMarketHoursOk) failureReasons.push("Market Time " + marketHours.toFixed(1) + "h < " + reqHours + "h target");
      if (!isGapOk) failureReasons.push("Max idle gap " + maxGapMinutes + "m > 90m allowed");
      
      if (buffersLeft > 0) {
        finalStatus = "Full Day";
        bufferUsed = true;
        buffersLeft = buffersLeft - 1;
        remarks = "Full Day via Grace Buffer (" + failureReasons.join(", ") + ")";
      } else {
        finalStatus = "Half Day";
        remarks = "Half Day Penalty: Buffers exhausted (" + failureReasons.join(", ") + ")";
      }
    }
    
    // Save to Field Attendance Meta sheet
    var metaSheet = getOrCreateFieldAttendanceMetaSheet(ss);
    var metaData = metaSheet.getDataRange().getValues();
    var existingRow = -1;
    
    for (var r = 1; r < metaData.length; r++) {
      var mDate = metaData[r][0];
      var mDateStr = "";
      if (mDate instanceof Date) {
        mDateStr = Utilities.formatDate(mDate, Session.getScriptTimeZone(), "dd/MM/yyyy");
      } else {
        mDateStr = String(mDate || "");
      }
      var mStaff = String(metaData[r][1] || "").trim().toLowerCase();
      if (mStaff === staffLower && mDateStr === targetDateStr) {
        existingRow = r + 1;
        break;
      }
    }
    
    var rowValues = [
      targetDateStr,
      staffClean,
      firstVisitStr,
      lastVisitStr,
      uniqueShopsCount,
      marketHours.toFixed(2),
      maxGapMinutes,
      isFirstVisitOk ? "YES" : "NO",
      isShopsOk ? "YES" : "NO",
      isMarketHoursOk ? "YES" : "NO",
      isGapOk ? "YES" : "NO",
      finalStatus,
      bufferUsed ? "YES" : "NO",
      buffersLeft,
      remarks
    ];
    
    if (existingRow > 0) {
      metaSheet.getRange(existingRow, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      metaSheet.appendRow(rowValues);
    }
    
    return {
      success: true,
      staffName: staffClean,
      date: targetDateStr,
      isPolicyActive: isPolicyActive,
      policyEffectiveDate: "01/12/2026",
      firstVisitTime: firstVisitStr,
      lastVisitTime: lastVisitStr,
      uniqueShopsCount: uniqueShopsCount,
      marketHours: marketHours.toFixed(1),
      targetHours: reqHours,
      maxGapMinutes: maxGapMinutes,
      isFirstVisitOk: isFirstVisitOk,
      isShopsOk: isShopsOk,
      isMarketHoursOk: isMarketHoursOk,
      isGapOk: isGapOk,
      allRulesPassed: allRulesPassed,
      finalStatus: finalStatus,
      bufferUsed: bufferUsed,
      buffersRemaining: buffersLeft,
      remarks: remarks
    };
  } catch(err) {
    Logger.log("Error in evaluateAndSyncDailyFieldAttendance: " + err.message);
    return { success: false, error: err.message };
  }
}


// =====================================================================
// LAYER 2: FIELD EMERGENCY SOS LOGGING & APPROVAL ENGINE
// =====================================================================

function getOrCreateFieldEmergencyLogSheet(ss) {
  if (!ss) ss = getActiveSpreadsheet();
  var sheet = getSheetSafely("Field Emergency Log");
  if (!sheet) {
    sheet = ss.insertSheet("Field Emergency Log");
    var headers = [
      "Timestamp",
      "Staff Name",
      "Emergency Type",
      "Location GPS",
      "Google Maps URL",
      "Photo URL",
      "Description / Notes",
      "Status",
      "Approved By",
      "Approval Timestamp"
    ];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#b91c1c").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function submitFieldEmergencyProof(payload) {
  try {
    var ss = getActiveSpreadsheet();
    var sheet = getOrCreateFieldEmergencyLogSheet(ss);
    
    var staffName = String(payload.staffName || currentUser || "Staff").trim();
    var type = String(payload.type || "Heavy Rain / Bike Breakdown").trim();
    var location = String(payload.location || "").trim();
    var notes = String(payload.notes || "").trim();
    var photoUrl = "";
    
    if (payload.photoData) {
      try {
        var folder = getOrCreateVisitPhotoFolder();
        var bytes = Utilities.base64Decode(payload.photoData.split(',')[1] || payload.photoData);
        var blob = Utilities.newBlob(bytes, "image/jpeg", "EMERGENCY_" + staffName.replace(/\s+/g, '_') + "_" + new Date().getTime() + ".jpg");
        var file = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        photoUrl = file.getUrl();
      } catch(ePhoto) {
        photoUrl = "Error saving photo: " + ePhoto.message;
      }
    }
    
    var mapsUrl = location ? ("https://www.google.com/maps?q=" + location) : "";
    var now = new Date();
    
    sheet.appendRow([
      now,
      staffName,
      type,
      location,
      mapsUrl,
      photoUrl,
      notes,
      "Approved",
      "Auto-Approved (Live Proof)",
      now
    ]);
    
    // Immediately re-evaluate day with 50% target
    evaluateAndSyncDailyFieldAttendance(staffName, now);
    
    return {
      success: true,
      message: "Emergency proof logged successfully! 50% target relaxation (6 shops & 3.5h) applied.",
      photoUrl: photoUrl,
      mapsUrl: mapsUrl,
      type: type,
      time: Utilities.formatDate(now, Session.getScriptTimeZone(), "hh:mm a")
    };
  } catch(err) {
    return { success: false, error: err.message };
  }
}

function checkStaffDailyEmergencyApproved(staffName, dateObj) {
  try {
    var ss = getActiveSpreadsheet();
    var sheet = getOrCreateFieldEmergencyLogSheet(ss);
    var data = sheet.getDataRange().getValues();
    var staffLower = String(staffName || "").trim().toLowerCase();
    var targetDateStr = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "dd/MM/yyyy");
    
    for (var r = 1; r < data.length; r++) {
      var rDate = data[r][0];
      var rDateStr = "";
      if (rDate instanceof Date) {
        rDateStr = Utilities.formatDate(rDate, Session.getScriptTimeZone(), "dd/MM/yyyy");
      } else {
        rDateStr = String(rDate || "").split(" ")[0];
      }
      var rStaff = String(data[r][1] || "").trim().toLowerCase();
      var rStatus = String(data[r][7] || "").trim().toUpperCase();
      
      if (rStaff === staffLower && rDateStr === targetDateStr && rStatus.includes("APPROV")) {
        return { isApproved: true, type: String(data[r][2] || "Emergency"), photo: data[r][5] };
      }
    }
    return { isApproved: false };
  } catch(e) {
    return { isApproved: false };
  }
}

// =====================================================================
// 6-PILLAR MONTHLY PERFORMANCE INCENTIVE ENGINE
// =====================================================================

function calculate6PillarMonthlyIncentives(staffName, targetDate, preloadedData) {
  try {
    var staffClean = String(staffName || "").trim();
    if (!staffClean) return null;

    var dateObj = targetDate ? new Date(targetDate) : new Date();
    var currentMonth = dateObj.getMonth();
    var currentYear = dateObj.getFullYear();
    var monthYearStr = (currentMonth + 1) + "/" + currentYear;

    // Policy effective cycle starts December 2026 (01/12/2026)
    var isPolicyMonth = (currentYear > 2026 || (currentYear === 2026 && currentMonth >= 11));
    if (!isPolicyMonth) {
      return {
        monthYear: monthYearStr,
        staffName: staffClean,
        isPolicyActive: false,
        policyEffectiveDate: "01/12/2026",
        grossIncentive: 0,
        netIncentive: 0,
        isDisqualified: false,
        statusText: "🚀 Starts 01/12/2026 (Tomorrow)",
        halfDaysCount: 0,
        pillars: {
          p1_newDealerActivation: { total: 0, count: 0, details: [] },
          p2_autoPayMandate: { total: 0, count: 0 },
          p3_dealerTargets: { total: 0, monthlyHits: 0, quarterBonus: 0 },
          p4_multiBrandDepth: { total: 0, count: 0 },
          p5_beatConversion: { total: 0, pct: 0, billed10kCount: 0, totalBeat: 0 },
          p6_visitMilestone: { total: 0, count: 0, unlocked: false }
        }
      };
    }

    var pre = preloadedData || {};
    var allOrders = pre.allOrders || getCachedExternalOrders() || [];
    var opData = pre.opData;
    if (!opData) {
      var opSheet = getSheetSafely("Daily Operation");
      opData = opSheet ? opSheet.getDataRange().getValues() : [];
    }
    var dmData = pre.dmData;
    if (!dmData) {
      var dMaster = getSheetSafely("Dealer Master");
      dmData = dMaster ? dMaster.getDataRange().getValues() : [];
    }
    var fMetaData = pre.fMetaData;
    if (!fMetaData) {
      var fMetaSheet = getSheetSafely("Field Attendance Meta");
      fMetaData = fMetaSheet ? fMetaSheet.getDataRange().getValues() : [];
    }
    var staffProfiles = pre.staffProfiles || getStaffMasterSalesProfiles_();
    var staffLower = staffClean.toLowerCase();

    // 1. Gather all visits for this staff in target month
    var monthlyVisitsCount = 0;
    var visitedDealersMonth = {};
    for (var v = 1; v < opData.length; v++) {
      var vStaff = String(opData[v][3] || "").trim().toLowerCase();
      if (vStaff !== staffLower) continue;

      var vDate = extractDateSafe(opData[v][1]);
      if (!vDate) continue;
      if (vDate.getMonth() === currentMonth && vDate.getFullYear() === currentYear) {
        monthlyVisitsCount++;
        var dName = String(opData[v][5] || "").trim().toUpperCase();
        if (dName) visitedDealersMonth[dName] = true;
      }
    }

    // 2. Gather all orders for this staff / visited dealers (ord.shop & ord.items supported)
    var quarterStartMonth = Math.floor(currentMonth / 3) * 3;
    var isQuarterCloseMonth = (currentMonth === 2 || currentMonth === 5 || currentMonth === 8 || currentMonth === 11);
    var dealerMonthSales = {};
    var dealerMonthBrands = {};
    var dealerQuarterSales = {};
    var dealerQuarterMonthHits = {};
    var allHistoricalOrdersByDealer = {};

    for (var o = 0; o < allOrders.length; o++) {
      var ord = allOrders[o];
      var oDate = (ord.date instanceof Date) ? ord.date : (ord.timeMs ? new Date(ord.timeMs) : extractDateSafe(ord.date));
      if (!oDate) continue;

      var oDealer = String(ord.dealer || ord.shop || "").trim().toUpperCase();
      if (!oDealer) continue;

      var oAmt = Number(ord.amount) || 0;
      if (!allHistoricalOrdersByDealer[oDealer]) allHistoricalOrdersByDealer[oDealer] = [];
      allHistoricalOrdersByDealer[oDealer].push({ date: oDate, amount: oAmt });

      var ordStaff = String(ord.staff || "").trim().toLowerCase();
      var isDirectOrderWithVisit = (visitedDealersMonth[oDealer] === true);

      if (ordStaff === staffLower || isDirectOrderWithVisit) {
        var oMonth = oDate.getMonth();
        var oYear = oDate.getFullYear();

        if (oMonth === currentMonth && oYear === currentYear) {
          dealerMonthSales[oDealer] = (dealerMonthSales[oDealer] || 0) + oAmt;

          var ordBrands = extractBrandsFromOrder_(ord);
          if (!dealerMonthBrands[oDealer]) dealerMonthBrands[oDealer] = {};
          var perBrandAmt = ordBrands.length > 0 ? (oAmt / ordBrands.length) : oAmt;
          for (var bi = 0; bi < ordBrands.length; bi++) {
            var br = ordBrands[bi];
            dealerMonthBrands[oDealer][br] = (dealerMonthBrands[oDealer][br] || 0) + perBrandAmt;
          }
        }

        if (oYear === currentYear && oMonth >= quarterStartMonth && oMonth <= currentMonth) {
          dealerQuarterSales[oDealer] = (dealerQuarterSales[oDealer] || 0) + oAmt;
          if (!dealerQuarterMonthHits[oDealer]) dealerQuarterMonthHits[oDealer] = {};
          dealerQuarterMonthHits[oDealer][oMonth] = (dealerQuarterMonthHits[oDealer][oMonth] || 0) + oAmt;
        }
      }
    }

    // --- PILLAR 1: NEW DEALER ACTIVATION (MOV >= 10,000 within 90 days: 100 + 150 + 200 = 450) ---
    var p1Total = 0;
    var p1ActivatedCount = 0;
    var p1List = [];
    var sixMonthsPriorMs = new Date(currentYear, currentMonth - 6, 1).getTime();

    for (var dKey in dealerMonthSales) {
      var hist = allHistoricalOrdersByDealer[dKey] || [];
      hist.sort(function(a, b) { return a.date.getTime() - b.date.getTime(); });

      var isNewDealer = true;
      var firstOrderInWindow = null;
      for (var h = 0; h < hist.length; h++) {
        if (hist[h].date.getTime() < sixMonthsPriorMs) {
          isNewDealer = false;
          break;
        }
        if (!firstOrderInWindow && hist[h].date.getMonth() === currentMonth && hist[h].date.getFullYear() === currentYear) {
          firstOrderInWindow = hist[h];
        }
      }

      if (isNewDealer && firstOrderInWindow) {
        var qualifyingOrders = hist.filter(function(x) {
          var diffDays = (x.date.getTime() - firstOrderInWindow.date.getTime()) / (1000 * 60 * 60 * 24);
          return x.amount >= 10000 && diffDays <= 90;
        });

        var dEarned = 0;
        if (qualifyingOrders.length >= 1) dEarned += 100;
        if (qualifyingOrders.length >= 2) dEarned += 150;
        if (qualifyingOrders.length >= 3) dEarned += 200;

        if (dEarned > 0) {
          p1ActivatedCount++;
          p1Total += dEarned;
          p1List.push({ dealer: dKey, ordersCount: qualifyingOrders.length, earned: dEarned });
        }
      }
    }

    // --- PILLAR 2: DAILY COLLECTION (AutoPay Mandates: 200 Month 1 + 300 Month 2 = 500) ---
    var p2Total = 0;
    var p2Count = 0;
    try {
      for (var dm = 1; dm < dmData.length; dm++) {
        var dmAreaRaw = String(dmData[dm][2] || "").trim().toUpperCase().replace(/\s+/g, ' ');
        var mappedOwner = (staffProfiles && staffProfiles.areaToStaff && dmAreaRaw) ? String(staffProfiles.areaToStaff[dmAreaRaw] || "").toLowerCase() : "";
        var dmAutoPay = String(dmData[dm][9] || dmData[dm][10] || "").trim().toUpperCase();
        if ((dmAreaRaw.toLowerCase() === staffLower || mappedOwner === staffLower) && (dmAutoPay === "ACTIVE" || dmAutoPay === "AUTOPAY" || dmAutoPay === "YES")) {
          p2Count++;
          p2Total += 500;
        }
      }
    } catch(eP2) {}

    // --- PILLAR 3: DEALER MONTHLY & QUARTERLY TARGET (100/mo hit + 200 quarter bonus) ---
    var p3Total = 0;
    var p3MonthlyHitsCount = 0;
    var p3QuarterlyBonusCount = 0;
    var targetVal = 15000;
    for (var dTargetKey in dealerMonthSales) {
      var salesVal = dealerMonthSales[dTargetKey];
      if (salesVal >= targetVal) {
        p3MonthlyHitsCount++;
        p3Total += 100;
      }
    }
    if (isQuarterCloseMonth) {
      for (var qKey in dealerQuarterSales) {
        var qSalesVal = dealerQuarterSales[qKey] || 0;
        var mHitsMap = dealerQuarterMonthHits[qKey] || {};
        var mHits = 0;
        for (var mh in mHitsMap) {
          if (mHitsMap[mh] >= targetVal) mHits++;
        }
        if (qSalesVal >= (targetVal * 3) && mHits >= 2) {
          p3QuarterlyBonusCount++;
          p3Total += 200;
        }
      }
    }

    // --- PILLAR 4: MULTI-BRAND DEPTH (>= 5,000 per brand: 3 brands = 50, 4 = 100, 5+ = 150) ---
    var p4Total = 0;
    var p4DealersCount = 0;
    for (var dBrandKey in dealerMonthBrands) {
      var brandsMap = dealerMonthBrands[dBrandKey];
      var qualifyBrandsCount = 0;
      for (var bKey in brandsMap) {
        if (brandsMap[bKey] >= 5000) qualifyBrandsCount++;
      }

      if (qualifyBrandsCount >= 5) {
        p4Total += 150;
        p4DealersCount++;
      } else if (qualifyBrandsCount === 4) {
        p4Total += 100;
        p4DealersCount++;
      } else if (qualifyBrandsCount === 3) {
        p4Total += 50;
        p4DealersCount++;
      }
    }

    // --- PILLAR 5: MONTHLY BEAT CONVERSION (50% = 500, 60% = 800, 70% = 1000) ---
    var assignedBeatDealersCount = Math.max(1, Object.keys(visitedDealersMonth).length);
    var billed10kDealersCount = 0;
    for (var dSalesKey in dealerMonthSales) {
      if (dealerMonthSales[dSalesKey] >= 10000) billed10kDealersCount++;
    }
    var beatConversionPct = Math.round((billed10kDealersCount / assignedBeatDealersCount) * 100);
    var p5Total = 0;
    if (beatConversionPct >= 70) p5Total = 1000;
    else if (beatConversionPct >= 60) p5Total = 800;
    else if (beatConversionPct >= 50) p5Total = 500;

    // --- PILLAR 6: MONTHLY VISIT MILESTONE (350+ = 500, 400+ = 1000 if conv >= 50%) ---
    var p6Total = 0;
    var p6Unlocked = (beatConversionPct >= 50);
    if (p6Unlocked) {
      if (monthlyVisitsCount >= 400) p6Total = 1000;
      else if (monthlyVisitsCount >= 350) p6Total = 500;
    }

    var grossIncentive = p1Total + p2Total + p3Total + p4Total + p5Total + p6Total;

    // --- PENALTY GATEKEEPER: > 4 Half-Days in month = INCENTIVE CANCELLED ---
    var halfDaysCount = 0;
    try {
      var policyEffDate = new Date(2026, 11, 1, 0, 0, 0, 0);
      for (var r = 1; r < fMetaData.length; r++) {
        var rD = fMetaData[r][0];
        var rDObj = (rD instanceof Date) ? rD : extractDateSafe(rD);
        if (!rDObj || rDObj.getTime() < policyEffDate.getTime()) continue;
        if (rDObj.getMonth() === currentMonth && rDObj.getFullYear() === currentYear) {
          var rStaff = String(fMetaData[r][1] || "").trim().toLowerCase();
          var rStatus = String(fMetaData[r][11] || "").trim().toUpperCase();
          if (rStaff === staffLower && rStatus.includes("HALF DAY")) {
            halfDaysCount++;
          }
        }
      }
    } catch(eHalf) {}

    var isDisqualified = (halfDaysCount > 4);
    var netIncentive = isDisqualified ? 0 : grossIncentive;
    var statusText = isDisqualified ?
      "❌ DISQUALIFIED: >4 Half Days (" + halfDaysCount + " penalties recorded)" :
      "🟢 INCENTIVE ACTIVE";

    return {
      monthYear: monthYearStr,
      staffName: staffClean,
      isPolicyActive: true,
      grossIncentive: grossIncentive,
      netIncentive: netIncentive,
      isDisqualified: isDisqualified,
      statusText: statusText,
      halfDaysCount: halfDaysCount,
      pillars: {
        p1_newDealerActivation: { total: p1Total, count: p1ActivatedCount, details: p1List },
        p2_autoPayMandate: { total: p2Total, count: p2Count },
        p3_dealerTargets: { total: p3Total, monthlyHits: p3MonthlyHitsCount, quarterBonus: p3QuarterlyBonusCount },
        p4_multiBrandDepth: { total: p4Total, count: p4DealersCount },
        p5_beatConversion: { total: p5Total, pct: beatConversionPct, billed10kCount: billed10kDealersCount, totalBeat: assignedBeatDealersCount },
        p6_visitMilestone: { total: p6Total, count: monthlyVisitsCount, unlocked: p6Unlocked }
      }
    };
  } catch(err) {
    Logger.log("Error in calculate6PillarMonthlyIncentives: " + err.message);
    return null;
  }
}

// =====================================================================
// OUTSTANDING & LIVE DUES HELPERS (Tally Bill + Cash/VNV Smart Matcher)
// =====================================================================
function normalizeDealerKey_(name) {
  return String(name || "").trim().replace(/\s+/g, " ").toUpperCase();
}

function canonDealerStr_(name) {
  var s = String(name || "").toUpperCase();
  s = s.replace(/\([^)]*\)/g, " "); // strip parentheticals like ( Hira Palace )
  s = s.replace(/[&.,\-/]+/g, " ");
  s = s.replace(/\s+/g, " ").trim();
  if (!s) return "";
  s = s.replace(/\bSAVEDI\b/g, "SAWEDI")
       .replace(/\bBAZAAR\b/g, "BAZAR")
       .replace(/\bBAJAR\b/g, "BAZAR")
       .replace(/\bSHOPEE\b/g, "SHOP")
       .replace(/\bSHOPPE\b/g, "SHOP")
       .replace(/\bSHOPI\b/g, "SHOP")
       .replace(/\bMOBILES\b/g, "MOBILE")
       .replace(/\bELECTRONICS\b/g, "ELECTRONIC")
       .replace(/\bENTERPRISES\b/g, "ENTERPRISE")
       .replace(/\bCOMMUNICATIONS\b/g, "COMM")
       .replace(/\bCOMMUNICATION\b/g, "COMM")
       .replace(/\bCOMMUTATION\b/g, "COMM")
       .replace(/\bCHWK\b/g, "CHOWK")
       .replace(/\bAND\b/g, " ");
  return s.replace(/\s+/g, " ").trim();
}

function parseDuesAmount_(rawVal) {
  if (typeof rawVal === "number") return isNaN(rawVal) ? 0 : rawVal;
  var s = String(rawVal || "").trim();
  if (!s) return 0;
  var m = s.match(/^(-?[\d,]+(?:\.\d+)?)\s*(dr|cr)?$/i);
  if (!m) return 0;
  var num = parseFloat(m[1].replace(/,/g, "")) || 0;
  var tag = (m[2] || "").toUpperCase();
  if (tag === "CR") num = -Math.abs(num);
  return num;
}

function buildOutstandingMaps_() {
  var billMap = {};
  var cashMap = {};
  var canonBill = {};
  var canonCash = {};
  var billEntries = [];
  var cashEntries = [];
  var claimedBill = {};
  var claimedCash = {};
  var hasRows = false;

  try {
    var outSheet = getSheetSafely("Outstanding");
    if (outSheet) {
      var outData = outSheet.getDataRange().getValues();
      if (outData.length > 0) hasRows = true;

      var billNameCol = 0, billValCol = 1, billStartRow = 0;
      var cashNameCol = 3, cashValCol = 4, cashStartRow = 0;

      for (var h = 0; h < Math.min(25, outData.length); h++) {
        for (var c = 0; c < outData[h].length; c++) {
          var cellTxt = String(outData[h][c] || "").trim().toUpperCase();
          if (cellTxt === "PARTICULARS") {
            if (c <= 1) {
              billNameCol = c; billValCol = c + 1; billStartRow = h + 1;
            } else {
              cashNameCol = c; cashValCol = c + 1; cashStartRow = h + 1;
            }
          }
        }
      }

      var skipNames = {
        "PARTICULARS": 1, "PARTY NAME": 1, "DEALER NAME": 1, "ROW LABELS": 1,
        "SUNDRY DEBTORS": 1, "GROUP OUTSTANDINGS": 1, "PENDING BILLS": 1,
        "TOTAL": 1, "GRAND TOTAL": 1, "CLOSING BALANCE": 1
      };

      for (var r = 0; r < outData.length; r++) {
        if (r >= billStartRow && outData[r].length > billValCol) {
          var bName = normalizeDealerKey_(outData[r][billNameCol]);
          var bRaw = outData[r][billValCol];
          if (bName && !skipNames[bName] && bName.indexOf("YASH MARKETING") !== 0 && bName.indexOf("CONTACT :") !== 0) {
            var cleanB = parseDuesAmount_(bRaw);
            if (cleanB !== 0) {
              billMap[bName] = cleanB;
              var bc = canonDealerStr_(bName);
              if (bc) {
                canonBill[bc] = cleanB;
                billEntries.push({ key: bName, canon: bc, words: bc.split(" "), val: cleanB });
              }
            }
          }
        }
        if (r >= cashStartRow && outData[r].length > cashValCol) {
          var cName = normalizeDealerKey_(outData[r][cashNameCol]);
          var cRaw = outData[r][cashValCol];
          if (cName && !skipNames[cName] && cName.indexOf("YASH MARKETING") !== 0 && cName.indexOf("CONTACT :") !== 0) {
            var cleanC = parseDuesAmount_(cRaw);
            if (cleanC !== 0) {
              cashMap[cName] = cleanC;
              var cc = canonDealerStr_(cName);
              if (cc) {
                canonCash[cc] = cleanC;
                cashEntries.push({ key: cName, canon: cc, words: cc.split(" "), val: cleanC });
              }
            }
          }
        }
      }
    }

    // Pre-mark all exact and canonical matches claimed by Dealer Master so fuzzy matching won't steal them
    var dmSheet = getSheetSafely("Dealer Master");
    if (dmSheet) {
      var dmData = dmSheet.getDataRange().getValues();
      for (var d = 1; d < dmData.length; d++) {
        var dn = normalizeDealerKey_(dmData[d][1]);
        if (!dn) continue;
        var dc = canonDealerStr_(dn);
        if (dn in billMap) claimedBill[dn] = true;
        if (dc && (dc in canonBill)) {
          for (var be = 0; be < billEntries.length; be++) {
            if (billEntries[be].canon === dc) claimedBill[billEntries[be].key] = true;
          }
        }
        if (dn in cashMap) claimedCash[dn] = true;
        if (dc && (dc in canonCash)) {
          for (var ce = 0; ce < cashEntries.length; ce++) {
            if (cashEntries[ce].canon === dc) claimedCash[cashEntries[ce].key] = true;
          }
        }
      }
    }
  } catch (eOut) {
    Logger.log("Error in buildOutstandingMaps_: " + eOut.message);
  }

  var billByFirst = {};
  for (var bi = 0; bi < billEntries.length; bi++) {
    var fw = billEntries[bi].words[0];
    if (fw) {
      if (!billByFirst[fw]) billByFirst[fw] = [];
      billByFirst[fw].push(billEntries[bi]);
    }
  }
  var cashByFirst = {};
  for (var ci = 0; ci < cashEntries.length; ci++) {
    var cfw = cashEntries[ci].words[0];
    if (cfw) {
      if (!cashByFirst[cfw]) cashByFirst[cfw] = [];
      cashByFirst[cfw].push(cashEntries[ci]);
    }
  }

  return {
    billMap: billMap,
    cashMap: cashMap,
    canonBill: canonBill,
    canonCash: canonCash,
    billEntries: billEntries,
    cashEntries: cashEntries,
    billByFirst: billByFirst,
    cashByFirst: cashByFirst,
    claimedBill: claimedBill,
    claimedCash: claimedCash,
    hasRows: hasRows
  };
}

function findSmartEntryAmount_(dName, dArea, exactMap, canonMap, entries, claimedMap) {
  var exactKey = normalizeDealerKey_(dName);
  if (!exactKey) return 0;
  if (exactKey in exactMap) return exactMap[exactKey];

  var dc = canonDealerStr_(exactKey);
  if (!dc) return 0;
  if (dc in canonMap) return canonMap[dc];

  var dmWords = dc.split(" ").filter(function(w) { return w.length >= 2; });
  if (dmWords.length < 2 && !(dmWords.length === 1 && dmWords[0].length >= 7)) {
    return 0;
  }

  var areaCanon = canonDealerStr_(dArea || "");
  var areaWords = areaCanon ? areaCanon.split(" ").filter(function(w) { return w.length >= 3; }) : [];
  var bestScore = 0;
  var bestVal = 0;

  for (var i = 0; i < entries.length; i++) {
    var ent = entries[i];
    if (claimedMap && claimedMap[ent.key]) continue;

    // 1. Strict prefix match: e.g. "GAJVAKRA MOBILE" -> "GAJVAKRA MOBILE SAWEDI JIO MART"
    var isPrefix = (ent.canon.indexOf(dc + " ") === 0);
    var isReversePrefix = (dc.indexOf(ent.canon + " ") === 0 && ent.words.length >= 2);
    var score = 0;

    if (isPrefix) {
      score = 100 + dc.length;
    } else if (isReversePrefix) {
      score = 80 + ent.canon.length;
    } else if (dmWords.length >= 2 && ent.words.length >= 2 && dmWords[0] === ent.words[0] && dmWords[0].length >= 5) {
      // First distinctive shop word matches + majority of words overlap (e.g., "Gajanan mobile electronic Sonai" vs "Gajanan Mobile Sonai")
      var hitCount = 0;
      for (var w = 0; w < dmWords.length; w++) {
        if (ent.words.indexOf(dmWords[w]) !== -1) hitCount++;
      }
      var minRequired = Math.min(dmWords.length, ent.words.length);
      if (hitCount >= 2 && hitCount >= minRequired) {
        score = 60 + hitCount * 5;
      }
    }

    if (score > 0 && areaWords.length > 0) {
      for (var aw = 0; aw < areaWords.length; aw++) {
        if (ent.words.indexOf(areaWords[aw]) !== -1) {
          score += 20; // Area confirmation bonus
          break;
        }
      }
    }

    if (score > bestScore) {
      bestScore = score;
      bestVal = ent.val;
    }
  }
  return bestScore > 0 ? bestVal : 0;
}

function lookupDealerDues_(dName, dArea, outMaps) {
  if (!outMaps) outMaps = buildOutstandingMaps_();
  var dc = canonDealerStr_(dName);
  var fw = dc ? dc.split(" ")[0] : "";
  var bList = (fw && outMaps.billByFirst && outMaps.billByFirst[fw]) ? outMaps.billByFirst[fw] : [];
  var cList = (fw && outMaps.cashByFirst && outMaps.cashByFirst[fw]) ? outMaps.cashByFirst[fw] : [];
  var b = findSmartEntryAmount_(dName, dArea, outMaps.billMap, outMaps.canonBill, bList, outMaps.claimedBill);
  var c = findSmartEntryAmount_(dName, dArea, outMaps.cashMap, outMaps.canonCash, cList, outMaps.claimedCash);
  return { billPending: b, cashPending: c };
}

function getDealerLiveDues(dealerName, areaName) {
  try {
    var key = normalizeDealerKey_(dealerName);
    if (!key) return { success: false, billPending: 0, cashPending: 0 };
    var maps = buildOutstandingMaps_();
    var resolvedArea = areaName || "";
    var dmBillFallback = 0, dmCashFallback = 0;

    var dm = getSheetSafely("Dealer Master");
    if (dm && (!resolvedArea || !maps.hasRows)) {
      var data = dm.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (normalizeDealerKey_(data[i][1]) === key) {
          if (!resolvedArea) resolvedArea = String(data[i][2] || "").trim();
          dmBillFallback = parseDuesAmount_(data[i][5]);
          dmCashFallback = parseDuesAmount_(data[i][6]);
          break;
        }
      }
    }

    var dues = lookupDealerDues_(dealerName, resolvedArea, maps);
    var billPending = maps.hasRows ? dues.billPending : dmBillFallback;
    var cashPending = maps.hasRows ? dues.cashPending : dmCashFallback;

    return {
      success: true,
      dealerName: dealerName,
      billPending: billPending,
      cashPending: cashPending
    };
  } catch (err) {
    return { success: false, error: err.message, billPending: 0, cashPending: 0 };
  }
}


// =====================================================================
// ATTENDANCE PUNCH-IN / PUNCH-OUT BRIDGE (Reads Attendance_Logs)
// =====================================================================
var ATTENDANCE_SPREADSHEET_ID = "1ZpvENHxTp_4_QEfc0IUzU5RJL-ZiwxmfxZNM178U7AA";
var _cachedAttPunchMap = null;

function parseFullTimestampSafe_(rawTs) {
  if (!rawTs) return null;
  if (rawTs instanceof Date) return isNaN(rawTs.getTime()) ? null : rawTs;
  var s = String(rawTs).trim();
  if (!s) return null;
  var dm = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?)?$/i);
  if (dm) {
    var hr = parseInt(dm[4] || "0", 10);
    var mn = parseInt(dm[5] || "0", 10);
    var sc = parseInt(dm[6] || "0", 10);
    var ap = (dm[7] || "").toUpperCase();
    if (ap === "PM" && hr < 12) hr += 12;
    if (ap === "AM" && hr === 12) hr = 0;
    return new Date(parseInt(dm[3], 10), parseInt(dm[2], 10) - 1, parseInt(dm[1], 10), hr, mn, sc);
  }
  var d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function getAttendancePunchMap_() {
  if (_cachedAttPunchMap) return _cachedAttPunchMap;
  var map = {};
  try {
    var attSs = SpreadsheetApp.openById(ATTENDANCE_SPREADSHEET_ID);
    if (!attSs) return map;

    var empIdToName = {};
    var staffSheet = attSs.getSheetByName("Staff Master") || attSs.getSheetByName("Staff_Master");
    if (staffSheet && staffSheet.getLastRow() > 1) {
      var sData = staffSheet.getDataRange().getValues();
      var sHeaders = sData[0];
      var idIdx = 0, nameIdx = 1;
      for (var c = 0; c < sHeaders.length; c++) {
        var hTxt = String(sHeaders[c] || "").trim().toUpperCase();
        if (hTxt === "EMPLOYEE ID") idIdx = c;
        if (hTxt === "NAME" || hTxt === "EMPLOYEE NAME" || hTxt === "STAFF NAME") nameIdx = c;
      }
      for (var r = 1; r < sData.length; r++) {
        var eId = String(sData[r][idIdx] || "").trim().toUpperCase();
        var eName = String(sData[r][nameIdx] || "").trim().toLowerCase();
        if (eId && eName) empIdToName[eId] = eName;
      }
    }

    var logSheet = attSs.getSheetByName("Attendance_Logs") || attSs.getSheetByName("Attendance Logs");
    if (logSheet && logSheet.getLastRow() > 1) {
      var lData = logSheet.getDataRange().getValues();
      var lHeaders = lData[0];
      var logIdCol = 1, logNameCol = -1, logTypeCol = 2;
      for (var lc = 0; lc < lHeaders.length; lc++) {
        var lh = String(lHeaders[lc] || "").replace(/_/g, " ").trim().toUpperCase();
        if (lh === "EMPLOYEE ID") logIdCol = lc;
        if (lh === "EMPLOYEE NAME") logNameCol = lc;
        if (lh === "PUNCH TYPE" || lh === "ATTENDANCE TYPE") logTypeCol = lc;
      }

      var tz = Session.getScriptTimeZone();
      for (var li = 1; li < lData.length; li++) {
        var rawTs = lData[li][0];
        var dObj = parseFullTimestampSafe_(rawTs);
        if (!dObj) continue;

        var dateKey = Utilities.formatDate(dObj, tz, "dd/MM/yyyy");
        var timeVal = Utilities.formatDate(dObj, tz, "hh:mm a");
        var timeMs = dObj.getTime();

        var rEmpId = String(lData[li][logIdCol] || "").trim().toUpperCase();
        var rEmpName = (logNameCol !== -1) ? String(lData[li][logNameCol] || "").trim().toLowerCase() : "";
        var staffLower = rEmpName || empIdToName[rEmpId] || "";
        if (!staffLower) continue;

        var pType = String(lData[li][logTypeCol] || "").trim().toUpperCase();
        if (pType.indexOf("SHORT BREAK") !== -1) continue;

        var mapKey = staffLower + "_" + dateKey;
        if (!map[mapKey]) {
          map[mapKey] = { punchIn: "", punchOut: "", inMs: 0, outMs: 0 };
        }
        if (pType === "PUNCH IN" || pType === "HALF DAY") {
          if (!map[mapKey].inMs || timeMs < map[mapKey].inMs) {
            map[mapKey].inMs = timeMs;
            map[mapKey].punchIn = timeVal;
          }
        } else if (pType === "PUNCH OUT") {
          if (!map[mapKey].outMs || timeMs > map[mapKey].outMs) {
            map[mapKey].outMs = timeMs;
            map[mapKey].punchOut = timeVal;
          }
        }
      }
    }
  } catch (eAtt) {
    Logger.log("getAttendancePunchMap_ note: " + eAtt.message);
  }
  _cachedAttPunchMap = map;
  return map;
}

// =============================================================
// SALESMAN MONTHLY / QUARTERLY TARGET & HISAB HELPERS
// =============================================================

function extractBrandsFromOrder_(ord) {
  if (ord && ord.brand) {
    var bDirect = String(ord.brand).trim().toUpperCase();
    if (bDirect) return [bDirect];
  }
  var itemsStr = String((ord && ord.items) || "").trim();
  if (!itemsStr) return ["GENERAL"];
  var focusBrands = ["BOAT", "PORTRONICS", "GOBOULT", "BOULT", "VELOCITY", "HIKVISION", "AMBRANE", "ZEB", "ZEBRONICS", "ORAIMO", "NOISE", "FIREBOLTT", "HAMMER", "SYSKA"];
  var found = [];
  var parts = itemsStr.split(/[|,;\n]+/);
  for (var i = 0; i < parts.length; i++) {
    var seg = parts[i].trim().toUpperCase();
    if (!seg) continue;
    var matchedFocus = "";
    for (var fb = 0; fb < focusBrands.length; fb++) {
      if (seg.indexOf(focusBrands[fb]) !== -1) {
        matchedFocus = focusBrands[fb] === "BOULT" ? "GOBOULT" : (focusBrands[fb] === "ZEB" ? "ZEBRONICS" : focusBrands[fb]);
        break;
      }
    }
    var tok = matchedFocus;
    if (!tok) {
      var words = seg.split(/\s+/);
      if (words.length > 0) {
        tok = words[0].replace(/[^A-Z]/g, '');
      }
    }
    if (tok && tok.length >= 3 && found.indexOf(tok) === -1) {
      found.push(tok);
    }
  }
  return found.length > 0 ? found : ["GENERAL"];
}

function getStaffMasterSalesProfiles_() {
  var list = [];
  var byNameUpper = {};
  var areaToStaff = {};
  try {
    var smSheet = getSheetSafely("Staff Master");
    if (smSheet && smSheet.getLastRow() > 1) {
      var smData = smSheet.getDataRange().getValues();
      var headers = smData[0] || [];
      var colMonthTgt = -1;
      var colQuarterTgt = -1;
      var colSalary = -1;
      for (var c = 0; c < headers.length; c++) {
        var h = String(headers[c] || "").toLowerCase().replace(/[^a-z0-9]/g, '');
        if (!h) continue;
        if (colMonthTgt === -1 && (h.indexOf("monthlytarget") !== -1 || h.indexOf("monthtarget") !== -1 || h.indexOf("targetmonth") !== -1 || h === "target" || h === "salestarget")) {
          colMonthTgt = c;
        }
        if (colQuarterTgt === -1 && (h.indexOf("quarterlytarget") !== -1 || h.indexOf("quartertarget") !== -1 || h.indexOf("targetquarter") !== -1 || h.indexOf("qtrtarget") !== -1)) {
          colQuarterTgt = c;
        }
        if (colSalary === -1 && (h.indexOf("basicsalary") !== -1 || h.indexOf("monthlysalary") !== -1 || h === "salary" || h === "fixedsalary")) {
          colSalary = c;
        }
      }

      for (var r = 1; r < smData.length; r++) {
        var sEmpId = String(smData[r][0] || "").trim();
        var sName = String(smData[r][1] || "").trim();
        var sRole = String(smData[r][5] || "").trim();
        var sRoleLower = sRole.toLowerCase();
        var sAreasRaw = String(smData[r][8] || "").trim();

        if (sName && sAreasRaw && sRoleLower.indexOf("promot") === -1 && (sRoleLower.indexOf("sales") !== -1 || sRoleLower.indexOf("field") !== -1)) {
          var areasArr = sAreasRaw.split(',');
          for (var a = 0; a < areasArr.length; a++) {
            var cleanA = areasArr[a].trim().toUpperCase().replace(/\s+/g, ' ');
            if (cleanA && cleanA !== "#N/A" && cleanA !== "UNMAPPED" && !areaToStaff[cleanA]) {
              areaToStaff[cleanA] = sName;
            }
          }
        }

        if (sName && (sRoleLower.indexOf("sales") !== -1 || sRoleLower.indexOf("field") !== -1)) {
          var mTgt = colMonthTgt !== -1 ? (parseFloat(String(smData[r][colMonthTgt] || "").replace(/[^0-9.]/g, '')) || 0) : 0;
          var qTgt = colQuarterTgt !== -1 ? (parseFloat(String(smData[r][colQuarterTgt] || "").replace(/[^0-9.]/g, '')) || 0) : 0;
          var bSal = colSalary !== -1 ? (parseFloat(String(smData[r][colSalary] || "").replace(/[^0-9.]/g, '')) || 0) : 0;
          var prof = {
            empId: sEmpId,
            name: sName,
            role: sRole || "Sales Boy",
            areasRaw: sAreasRaw,
            monthTarget: mTgt,
            quarterTarget: qTgt,
            basicSalary: bSal
          };
          list.push(prof);
          byNameUpper[sName.toUpperCase()] = prof;
        }
      }
    }
  } catch (eProf) {
    Logger.log("getStaffMasterSalesProfiles_ warning: " + eProf.message);
  }
  return { list: list, byNameUpper: byNameUpper, areaToStaff: areaToStaff };
}

function computeStaffTravelForVisits_(visitsList, dealerGpsLookup, kmRate) {
  var visits = visitsList || [];
  var rate = kmRate || 2.50;
  if (visits.length === 0) {
    return { totalKm: 0, outstationKm: 0, outstationDays: 0, isLocalOnly: true, allowance: 0, daysCount: 0, ratePerKm: rate };
  }
  var byDate = {};
  var dateKeys = [];
  for (var i = 0; i < visits.length; i++) {
    var dStr = String(visits[i].dateStr || "").trim();
    if (!dStr) continue;
    if (!byDate[dStr]) {
      byDate[dStr] = [];
      dateKeys.push(dStr);
    }
    byDate[dStr].push(visits[i]);
  }
  var totalKm = 0;
  var outstationKm = 0;
  var outstationDays = 0;
  var totalAllowance = 0;
  for (var j = 0; j < dateKeys.length; j++) {
    var dt = calculateDailyRouteDistance(byDate[dateKeys[j]], dealerGpsLookup, rate);
    totalKm += (dt.totalKm || 0);
    if (dt.isOutstationDay) {
      outstationKm += (dt.totalKm || 0);
      outstationDays++;
    }
    totalAllowance += (dt.allowance || 0);
  }
  totalKm = Math.round(totalKm * 10) / 10;
  outstationKm = Math.round(outstationKm * 10) / 10;
  return {
    totalKm: totalKm,
    outstationKm: outstationKm,
    outstationDays: outstationDays,
    isLocalOnly: (outstationDays === 0),
    allowance: Math.round(totalAllowance),
    daysCount: dateKeys.length,
    ratePerKm: rate
  };
}

function buildSalesmanTargetAndHisabItem_(profile, monthBucket, quarterBucket, monthTravelObj, sixPillarsObj, rules, nowDate) {
  var now = nowDate || new Date();
  var tz = (typeof Session !== "undefined" && Session.getScriptTimeZone) ? Session.getScriptTimeZone() : "Asia/Kolkata";
  var monthNames = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  var monthLabel = monthNames[now.getMonth()] + " " + now.getFullYear();
  var qNum = Math.floor(now.getMonth() / 3) + 1;
  var quarterLabel = "Q" + qNum + " " + now.getFullYear();

  var sheetMonthTarget = (profile && profile.monthTarget > 0) ? Math.round(profile.monthTarget) : 0;
  var sheetQuarterTarget = (profile && profile.quarterTarget > 0) ? Math.round(profile.quarterTarget) : 0;
  var monthTarget = sheetMonthTarget > 0 ? sheetMonthTarget : 600000;
  var quarterTarget = sheetQuarterTarget > 0 ? sheetQuarterTarget : (monthTarget * 3);
  var targetSource = sheetMonthTarget > 0 ? "Staff Master" : "Standard (₹6L/mo)";

  var mMetrics = (monthBucket && monthBucket.metrics) ? monthBucket.metrics : {};
  var qMetrics = (quarterBucket && quarterBucket.metrics) ? quarterBucket.metrics : {};

  var monthAchieved = Math.round((mMetrics.revenue !== undefined ? mMetrics.revenue : (monthBucket ? monthBucket.sales : 0)) || 0);
  var monthDirectSales = Math.round(mMetrics.unvisitedRevenue || 0);
  var monthTotalSales = monthAchieved + monthDirectSales;
  var monthOrders = (mMetrics.transactions !== undefined ? mMetrics.transactions : (monthBucket ? monthBucket.orders : 0)) || 0;
  var monthVisits = (mMetrics.visits !== undefined ? mMetrics.visits : (monthBucket ? monthBucket.visits : 0)) || 0;
  var monthUniqueDealers = mMetrics.uniqueDealersCount || 0;

  var quarterAchieved = Math.round((qMetrics.revenue !== undefined ? qMetrics.revenue : (quarterBucket ? quarterBucket.sales : 0)) || 0);
  var quarterDirectSales = Math.round(qMetrics.unvisitedRevenue || 0);
  var quarterTotalSales = quarterAchieved + quarterDirectSales;
  var quarterOrders = (qMetrics.transactions !== undefined ? qMetrics.transactions : (quarterBucket ? quarterBucket.orders : 0)) || 0;
  var quarterVisits = (qMetrics.visits !== undefined ? qMetrics.visits : (quarterBucket ? quarterBucket.visits : 0)) || 0;

  var monthPct = monthTarget > 0 ? Math.round((monthAchieved / monthTarget) * 100) : 0;
  var quarterPct = quarterTarget > 0 ? Math.round((quarterAchieved / quarterTarget) * 100) : 0;
  var monthRemaining = Math.max(0, monthTarget - monthAchieved);
  var quarterRemaining = Math.max(0, quarterTarget - quarterAchieved);

  var kmRate = (monthTravelObj && monthTravelObj.ratePerKm) ? monthTravelObj.ratePerKm : ((rules && rules.kmRate) || 2.50);
  var totalKm = Number(((monthTravelObj && monthTravelObj.totalKm) || 0).toFixed(1));
  var outstationKm = Number(((monthTravelObj && monthTravelObj.outstationKm) || 0).toFixed(1));
  var outstationDays = (monthTravelObj && monthTravelObj.outstationDays) || 0;
  var isLocalOnly = (monthTravelObj && monthTravelObj.isLocalOnly !== undefined) ? Boolean(monthTravelObj.isLocalOnly) : (outstationDays === 0);
  var activeDays = (monthTravelObj && monthTravelObj.daysCount) || 0;
  var petrolAllowance = Math.round((monthTravelObj && monthTravelObj.allowance !== undefined) ? monthTravelObj.allowance : 0);

  var grossIncentive = sixPillarsObj ? Math.round(sixPillarsObj.grossIncentive || 0) : 0;
  var netIncentive = sixPillarsObj ? Math.round(sixPillarsObj.netIncentive || 0) : 0;
  var isDisqualified = sixPillarsObj ? Boolean(sixPillarsObj.isDisqualified) : false;
  var halfDaysCount = sixPillarsObj ? (sixPillarsObj.halfDaysCount || 0) : 0;
  var incentiveStatusText = sixPillarsObj ? (sixPillarsObj.statusText || "") : "";
  var basicSalary = (profile && profile.basicSalary > 0) ? Math.round(profile.basicSalary) : 0;
  var totalPayableHisab = petrolAllowance + netIncentive + basicSalary;

  return {
    empId: (profile && profile.empId) || "",
    name: (profile && profile.name) || "",
    role: (profile && profile.role) || "Sales Boy",
    monthLabel: monthLabel,
    quarterLabel: quarterLabel,
    targetSource: targetSource,
    monthTarget: monthTarget,
    monthAchieved: monthAchieved,
    monthDirectSales: monthDirectSales,
    monthTotalSales: monthTotalSales,
    monthPct: monthPct,
    monthRemaining: monthRemaining,
    monthOrders: monthOrders,
    monthVisits: monthVisits,
    monthUniqueDealers: monthUniqueDealers,
    quarterTarget: quarterTarget,
    quarterAchieved: quarterAchieved,
    quarterDirectSales: quarterDirectSales,
    quarterTotalSales: quarterTotalSales,
    quarterPct: quarterPct,
    quarterRemaining: quarterRemaining,
    quarterOrders: quarterOrders,
    quarterVisits: quarterVisits,
    kmRate: kmRate,
    totalKm: totalKm,
    outstationKm: outstationKm,
    outstationDays: outstationDays,
    isLocalOnly: isLocalOnly,
    activeDays: activeDays,
    petrolAllowance: petrolAllowance,
    grossIncentive: grossIncentive,
    netIncentive: netIncentive,
    isDisqualified: isDisqualified,
    halfDaysCount: halfDaysCount,
    incentiveStatusText: incentiveStatusText,
    basicSalary: basicSalary,
    totalPayableHisab: totalPayableHisab,
    pillars: (sixPillarsObj && sixPillarsObj.pillars) ? sixPillarsObj.pillars : null
  };
}

// =============================================================
// SALES PROMOTER STOCK, SALE & CASH/UPI HISAB ENGINE
// =============================================================

var PROMOTER_PRODUCTS_API_URL = "https://script.google.com/macros/s/AKfycbw_HtJl9dqW4J4OnjMZkDTM98nKmuvcwfnh7vnoBKWJGdlB2afWqKRi2nn19AgVkm1t8A/exec";

function getOrCreatePromoterLedgerSheet_(ss) {
  if (!ss) ss = getActiveSpreadsheet();
  var sheet = getSheetSafely("Promoter Stock Ledger");
  if (!sheet && ss) {
    sheet = ss.insertSheet("Promoter Stock Ledger");
    sheet.appendRow([
      "BatchId", "Date", "Time", "PromoterName", "EmpId", "IssuedBy",
      "ItemCode", "Brand", "ProductName", "Rate",
      "IssuedQty", "SoldQty", "ReturnedQty", "ShortageQty", "RemainingQty",
      "TotalSaleAmt", "CashAmt", "UpiAmt", "PendingAmt",
      "VerifiedBy", "VerifyTime", "Status", "Notes"
    ]);
    sheet.getRange(1, 1, 1, 23).setFontWeight("bold").setBackground("#0f172a").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
    _executionSheetCache["promoter stock ledger"] = sheet;
  }
  return sheet;
}

function getOrCreatePromoterSaleLogsSheet_(ss) {
  if (!ss) ss = getActiveSpreadsheet();
  var sheet = getSheetSafely("Promoter Sale Logs");
  if (!sheet && ss) {
    sheet = ss.insertSheet("Promoter Sale Logs");
    sheet.appendRow([
      "SaleId", "BatchId", "Date", "Time", "PromoterName",
      "ItemCode", "ProductName", "SoldQty", "Rate", "TotalAmt",
      "PaymentMode", "CashAmt", "UpiAmt", "CreditAmt",
      "Customer", "Phone", "GPS", "MapsUrl", "Notes"
    ]);
    sheet.getRange(1, 1, 1, 19).setFontWeight("bold").setBackground("#065f46").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
    _executionSheetCache["promoter sale logs"] = sheet;
  }
  return sheet;
}

function fetchPromoterProductsList_() {
  try {
    var cached = cacheGetChunked("yash_promoter_products_v4");
    if (cached) {
      var parsed = JSON.parse(cached);
      if (parsed && Array.isArray(parsed) && parsed.length > 0) return parsed;
    }
  } catch (eCache) {}

  var products = [];
  try {
    var resp = UrlFetchApp.fetch(PROMOTER_PRODUCTS_API_URL, {
      method: "post",
      contentType: "text/plain;charset=utf-8",
      payload: JSON.stringify({ action: "getProducts" }),
      followRedirects: false,
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    if (code === 301 || code === 302 || code === 303 || code === 307 || code === 308) {
      var headers = resp.getAllHeaders ? resp.getAllHeaders() : resp.getHeaders();
      var loc = headers["Location"] || headers["location"];
      if (loc) {
        resp = UrlFetchApp.fetch(loc, { method: "get", muteHttpExceptions: true });
        code = resp.getResponseCode();
      }
    }
    if (code === 200) {
      var json = JSON.parse(resp.getContentText());
      var raw = (json && Array.isArray(json.data)) ? json.data : [];
      for (var i = 0; i < raw.length; i++) {
        var row = raw[i] || {};
        var name = String(row["Product Name"] || row["ProductName"] || row["Model"] || "").trim();
        if (!name) continue;
        var stockQty = parseInt(String(row["Stock"] || "0").replace(/[^0-9.-]/g, ''), 10) || 0;
        var mrp = parseFloat(String(row["MRP"] || "0").replace(/[^0-9.]/g, '')) || 0;
        var mop = parseFloat(String(row["MOP"] || row["mop"] || "0").replace(/[^0-9.]/g, '')) || 0;
        var dealerRate = parseFloat(String(row["DealerPrice"] || row["Dealer Price"] || row["Rate"] || "0").replace(/[^0-9.]/g, '')) || 0;
        var resolvedRate = dealerRate > 0 ? dealerRate : (mop > 0 ? mop : mrp);
        products.push({
          code: String(row["ItemCode"] || row["Code"] || "").trim(),
          brand: String(row["Brand"] || "").trim() || "Other",
          name: name,
          category: String(row["Category"] || row["Type"] || "").trim(),
          stock: stockQty,
          mrp: mrp,
          mop: mop,
          rate: resolvedRate,
          imageUrl: String(row["ImageURL"] || "").trim()
        });
      }
      if (products.length > 0) {
        cachePutChunked("yash_promoter_products_v4", JSON.stringify(products), 300);
      }
    }
  } catch (eFetch) {
    Logger.log("fetchPromoterProductsList_ error: " + eFetch.message);
  }
  return products;
}

function getPromoterShopDirectory_() {
  try {
    var cached = cacheGetChunked("yash_promoter_shops_v1");
    if (cached) {
      var parsed = JSON.parse(cached);
      if (parsed && Array.isArray(parsed) && parsed.length > 0) return parsed;
    }
  } catch (eC) {}

  var shops = [];
  var seen = {};
  try {
    var dm = getSheetSafely("Dealer Master");
    if (dm && dm.getLastRow() > 1) {
      var data = dm.getDataRange().getValues();
      var head = data[0] || [];
      var phoneCol = -1;
      for (var c = 0; c < head.length; c++) {
        var h = String(head[c] || "").toLowerCase().replace(/[^a-z0-9]/g, '');
        if (h.indexOf("mobile") !== -1 || h.indexOf("phone") !== -1 || h.indexOf("contact") !== -1) {
          phoneCol = c;
          break;
        }
      }
      for (var i = 1; i < data.length; i++) {
        var sName = String(data[i][1] || "").trim();
        if (!sName) continue;
        var key = sName.toUpperCase();
        if (seen[key]) continue;
        seen[key] = true;
        var sArea = String(data[i][2] || "").trim();
        var sPhone = phoneCol !== -1 ? String(data[i][phoneCol] || "").trim() : "";
        shops.push({ name: sName, area: sArea, phone: sPhone });
      }
      shops.sort(function(a, b) { return a.name.localeCompare(b.name); });
      if (shops.length > 0) {
        cachePutChunked("yash_promoter_shops_v1", JSON.stringify(shops), 600);
      }
    }
  } catch (eShops) {
    Logger.log("getPromoterShopDirectory_ error: " + eShops.message);
  }
  return shops;
}

function getPromoterStaffDirectory_() {
  var list = [];
  try {
    var sm = getSheetSafely("Staff Master");
    if (sm && sm.getLastRow() > 1) {
      var data = sm.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        var empId = String(data[i][0] || "").trim();
        var name = String(data[i][1] || "").trim();
        var role = String(data[i][5] || "").trim();
        var rLow = role.toLowerCase();
        if (name && (rLow.indexOf("promot") !== -1 || rLow.indexOf("sales") !== -1 || rLow.indexOf("field") !== -1)) {
          list.push({ empId: empId, name: name, role: role });
        }
      }
      list.sort(function(a, b) {
        var aProm = a.role.toLowerCase().indexOf("promot") !== -1 ? 0 : 1;
        var bProm = b.role.toLowerCase().indexOf("promot") !== -1 ? 0 : 1;
        if (aProm !== bProm) return aProm - bProm;
        return a.name.localeCompare(b.name);
      });
    }
  } catch (e) {}
  return list;
}

function isDateInPromoterPeriod_(dateRaw, period) {
  if (!period || period === "all") return true;
  var dObj = (dateRaw instanceof Date) ? dateRaw : extractDateSafe(dateRaw);
  if (!dObj) return true;
  var dMs = new Date(dObj.getFullYear(), dObj.getMonth(), dObj.getDate()).getTime();
  var now = new Date();
  var todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
  if (period === "today") return dMs === todayStart;
  if (period === "week") return dMs >= (todayStart - 6 * 86400000) && dMs <= todayStart;
  if (period === "month") return dObj.getMonth() === now.getMonth() && dObj.getFullYear() === now.getFullYear();
  return true;
}

function handlePromoterApiAction_(action, payload) {
  payload = payload || {};
  var ss = getActiveSpreadsheet();
  var tz = (typeof Session !== "undefined" && Session.getScriptTimeZone) ? Session.getScriptTimeZone() : "Asia/Kolkata";

  if (action === "verifyPromoterByPhone") {
    var targetP = String(payload.phone || "").replace(/\D/g, "").slice(-10);
    if (targetP.length !== 10) return { success: false, message: "Invalid phone number." };
    var ssIdsToTry = [null, "1ZpvENHxTp_4_QEfc0IUzU5RJL-ZiwxmfxZNM178U7AA"];
    var shNames = ["Staff Master", "Staff_Master", "staff master", "Staff"];
    for (var sI = 0; sI < ssIdsToTry.length; sI++) {
      var targetSs = null;
      try { targetSs = ssIdsToTry[sI] ? SpreadsheetApp.openById(ssIdsToTry[sI]) : ss; } catch(eS) { targetSs = null; }
      if (!targetSs) continue;
      for (var nI = 0; nI < shNames.length; nI++) {
        var sh = targetSs.getSheetByName(shNames[nI]);
        if (!sh || sh.getLastRow() <= 1) continue;
        var rows = sh.getDataRange().getValues();
        var hdrs = rows[0] || [];
        var idC = 0, nameC = 1, roleC = 5, shopC = -1, pCols = [];
        for (var hc = 0; hc < hdrs.length; hc++) {
          var hNorm = String(hdrs[hc] || "").toLowerCase().replace(/[^a-z0-9]/g, "");
          if (hNorm === "employeeid" || hNorm === "empid") idC = hc;
          else if (hNorm === "name" || hNorm === "staffname" || hNorm === "employeename") nameC = hc;
          else if (hNorm === "role" || hNorm === "designation") roleC = hc;
          else if (hNorm.indexOf("phone") > -1 || hNorm.indexOf("mobile") > -1 || hNorm.indexOf("contact") > -1 || hNorm.indexOf("whatsapp") > -1) pCols.push(hc);
          else if (shopC === -1 && (hNorm === "assignedshop" || hNorm === "shopname" || hNorm === "shop" || hNorm === "dealername" || hNorm === "areas")) shopC = hc;
        }
        for (var rr = 1; rr < rows.length; rr++) {
          var row = rows[rr];
          var rRole = String(row[roleC] || "").trim();
          if (rRole.toLowerCase().indexOf("promot") === -1) continue;
          var hit = false;
          for (var pc = 0; pc < pCols.length; pc++) {
            if (String(row[pCols[pc]] || "").replace(/\D/g, "").slice(-10) === targetP) { hit = true; break; }
          }
          if (!hit) {
            for (var cc = 0; cc < row.length; cc++) {
              var dg = String(row[cc] || "").trim().replace(/\D/g, "");
              if (dg.length >= 10 && dg.length <= 12 && dg.slice(-10) === targetP) { hit = true; break; }
            }
          }
          if (hit) {
            var pName = String(row[nameC] || "Promoter").trim();
            var aShop = (shopC > -1 && row[shopC]) ? String(row[shopC]).trim() : "";
            return {
              success: true,
              isPromoter: true,
              role: "promoter",
              staffRole: rRole,
              empId: String(row[idC] || "").trim(),
              promoterName: pName,
              assignedShop: aShop,
              shopName: aShop || pName,
              phone: targetP
            };
          }
        }
      }
    }
    return { success: false, message: "Promoter mobile number not found in Staff Master." };
  }

  if (action === "getPromoterProducts") {
    return { success: true, products: fetchPromoterProductsList_() };
  }

  if (action === "getPromoterShops") {
    return { success: true, shops: getPromoterShopDirectory_() };
  }

  if (action === "getPromoterDashboard") {
    var ledger = getOrCreatePromoterLedgerSheet_(ss);
    var saleLog = getOrCreatePromoterSaleLogsSheet_(ss);
    var period = String(payload.period || "today").toLowerCase();
    var filterPromoter = String(payload.promoterName || "").trim().toLowerCase();
    var isMgr = Boolean(payload.isManager);

    var lData = ledger ? ledger.getDataRange().getValues() : [];
    var batches = [];
    for (var i = 1; i < lData.length; i++) {
      var r = lData[i];
      var bId = String(r[0] || "").trim();
      if (!bId) continue;
      var pName = String(r[3] || "").trim();
      if (!isMgr && filterPromoter && pName.toLowerCase() !== filterPromoter) continue;
      var status = String(r[21] || "OPEN").trim().toUpperCase();
      var dateDisp = (r[1] instanceof Date) ? Utilities.formatDate(r[1], tz, "dd/MM/yyyy") : String(r[1] || "").trim();
      // Always show OPEN batches regardless of date so unreturned stock is never hidden
      if (status !== "OPEN" && !isDateInPromoterPeriod_(r[1], period)) continue;

      batches.push({
        batchId: bId,
        date: dateDisp,
        time: String(r[2] || "").trim(),
        promoterName: pName,
        empId: String(r[4] || "").trim(),
        issuedBy: String(r[5] || "").trim(),
        itemCode: String(r[6] || "").trim(),
        brand: String(r[7] || "").trim(),
        productName: String(r[8] || "").trim(),
        rate: Number(r[9]) || 0,
        issuedQty: Number(r[10]) || 0,
        soldQty: Number(r[11]) || 0,
        returnedQty: Number(r[12]) || 0,
        shortageQty: Number(r[13]) || 0,
        remainingQty: Number(r[14]) || 0,
        totalSaleAmt: Number(r[15]) || 0,
        cashAmt: Number(r[16]) || 0,
        upiAmt: Number(r[17]) || 0,
        pendingAmt: Number(r[18]) || 0,
        verifiedBy: String(r[19] || "").trim(),
        verifyTime: String(r[20] || "").trim(),
        status: status,
        notes: String(r[22] || "").trim()
      });
    }
    batches.reverse();

    var sData = saleLog ? saleLog.getDataRange().getValues() : [];
    var sales = [];
    for (var j = 1; j < sData.length; j++) {
      var sr = sData[j];
      var sId = String(sr[0] || "").trim();
      if (!sId) continue;
      var sProm = String(sr[4] || "").trim();
      if (!isMgr && filterPromoter && sProm.toLowerCase() !== filterPromoter) continue;
      if (!isDateInPromoterPeriod_(sr[2], period)) continue;
      var sDateDisp = (sr[2] instanceof Date) ? Utilities.formatDate(sr[2], tz, "dd/MM/yyyy") : String(sr[2] || "").trim();
      sales.push({
        saleId: sId,
        batchId: String(sr[1] || "").trim(),
        date: sDateDisp,
        time: String(sr[3] || "").trim(),
        promoterName: sProm,
        itemCode: String(sr[5] || "").trim(),
        productName: String(sr[6] || "").trim(),
        soldQty: Number(sr[7]) || 0,
        rate: Number(sr[8]) || 0,
        totalAmt: Number(sr[9]) || 0,
        paymentMode: String(sr[10] || "Cash").trim(),
        cashAmt: Number(sr[11]) || 0,
        upiAmt: Number(sr[12]) || 0,
        creditAmt: Number(sr[13]) || 0,
        customer: String(sr[14] || "").trim(),
        phone: String(sr[15] || "").trim(),
        gps: String(sr[16] || "").trim(),
        mapsUrl: String(sr[17] || "").trim(),
        notes: String(sr[18] || "").trim()
      });
    }
    sales.reverse();

    return {
      success: true,
      batches: batches,
      sales: sales,
      staffList: isMgr ? getPromoterStaffDirectory_() : [],
      shops: getPromoterShopDirectory_()
    };
  }

  if (action === "issuePromoterStock") {
    var promoterName = String(payload.promoterName || "").trim();
    var issuedBy = String(payload.issuedBy || "Store Manager").trim();
    var notes = String(payload.notes || "").trim();
    var items = Array.isArray(payload.items) ? payload.items : [];
    if (!promoterName) return { success: false, error: "Promoter name required" };
    if (items.length === 0) return { success: false, error: "At least 1 item required" };

    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var ledger = getOrCreatePromoterLedgerSheet_(ss);
      var now = new Date();
      var dStr = Utilities.formatDate(now, tz, "dd/MM/yyyy");
      var tStr = Utilities.formatDate(now, tz, "hh:mm a");
      var empId = "";
      var staffList = getPromoterStaffDirectory_();
      for (var k = 0; k < staffList.length; k++) {
        if (staffList[k].name.toLowerCase() === promoterName.toLowerCase()) {
          empId = staffList[k].empId;
          break;
        }
      }

      var rows = [];
      for (var m = 0; m < items.length; m++) {
        var it = items[m] || {};
        var pName = String(it.productName || "").trim();
        var qty = parseInt(it.issuedQty, 10) || 0;
        var rate = parseFloat(it.rate) || 0;
        if (!pName || qty <= 0) continue;
        var bId = "PB-" + now.getTime() + "-" + (m + 1);
        rows.push([
          bId, dStr, tStr, promoterName, empId, issuedBy,
          String(it.itemCode || "").trim(), String(it.brand || "").trim(), pName, rate,
          qty, 0, 0, 0, qty,
          0, 0, 0, 0,
          "", "", "OPEN", notes
        ]);
      }
      if (rows.length === 0) return { success: false, error: "No valid items to issue" };
      ledger.getRange(ledger.getLastRow() + 1, 1, rows.length, 23).setValues(rows);
      return { success: true, issuedCount: rows.length, message: rows.length + " product(s) issued to " + promoterName };
    } finally {
      lock.releaseLock();
    }
  }

  if (action === "recordPromoterSale") {
    var batchId = String(payload.batchId || "").trim();
    var soldQty = parseInt(payload.soldQty, 10) || 0;
    if (!batchId || soldQty <= 0) return { success: false, error: "Valid batchId & soldQty required" };

    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var ledger = getOrCreatePromoterLedgerSheet_(ss);
      var saleLog = getOrCreatePromoterSaleLogsSheet_(ss);
      var lData = ledger.getDataRange().getValues();
      var targetRowIdx = -1;
      for (var i = 1; i < lData.length; i++) {
        if (String(lData[i][0] || "").trim() === batchId) {
          targetRowIdx = i;
          break;
        }
      }
      if (targetRowIdx === -1) return { success: false, error: "Stock batch not found" };
      var row = lData[targetRowIdx];
      var status = String(row[21] || "OPEN").trim().toUpperCase();
      if (status !== "OPEN") return { success: false, error: "Yeh stock batch pehle hi close ho chuka hai" };

      var rem = Number(row[14]) || 0;
      if (soldQty > rem) return { success: false, error: "Sirf " + rem + " pcs bache hain! Zyada entry allowed nahi hai." };

      var rate = (payload.rate !== undefined && payload.rate !== "" && Number(payload.rate) >= 0) ? Number(payload.rate) : (Number(row[9]) || 0);
      var totalAmt = Math.round(soldQty * rate);
      var payMode = String(payload.paymentMode || "Cash").trim();
      var cashAmt = Number(payload.cashAmt) || 0;
      var upiAmt = Number(payload.upiAmt) || 0;
      var creditAmt = Number(payload.creditAmt) || 0;
      if (cashAmt === 0 && upiAmt === 0 && creditAmt === 0 && totalAmt > 0) {
        if (payMode === "UPI") upiAmt = totalAmt;
        else if (payMode === "Credit") creditAmt = totalAmt;
        else cashAmt = totalAmt;
      }

      var newSold = (Number(row[11]) || 0) + soldQty;
      var newRem = rem - soldQty;
      var sheetRowNum = targetRowIdx + 1;
      ledger.getRange(sheetRowNum, 12).setValue(newSold);
      ledger.getRange(sheetRowNum, 15).setValue(newRem);
      ledger.getRange(sheetRowNum, 16).setValue((Number(row[15]) || 0) + totalAmt);
      ledger.getRange(sheetRowNum, 17).setValue((Number(row[16]) || 0) + cashAmt);
      ledger.getRange(sheetRowNum, 18).setValue((Number(row[17]) || 0) + upiAmt);
      ledger.getRange(sheetRowNum, 19).setValue((Number(row[18]) || 0) + creditAmt);

      var now = new Date();
      var dStr = Utilities.formatDate(now, tz, "dd/MM/yyyy");
      var tStr = Utilities.formatDate(now, tz, "hh:mm a");
      var lat = String(payload.lat || "").trim();
      var lng = String(payload.lng || "").trim();
      var gps = (lat && lng) ? (lat + "," + lng) : "";
      var mapsUrl = gps ? ("https://www.google.com/maps?q=" + gps) : "";
      var promName = String(row[3] || "").trim();

      var saleIdSingle = "PS-" + now.getTime();
      saleLog.appendRow([
        saleIdSingle,
        batchId,
        dStr,
        tStr,
        promName,
        String(row[6] || "").trim(),
        String(row[8] || "").trim(),
        soldQty,
        rate,
        totalAmt,
        payMode,
        cashAmt,
        upiAmt,
        creditAmt,
        String(payload.customer || "Walk-in").trim(),
        String(payload.phone || "").trim(),
        gps,
        mapsUrl,
        String(payload.notes || "").trim()
      ]);

      var saleRecId = "PS-" + now.getTime();
      try {
        appendDealerPromoterStockRecords_(ss, [{
          saleId: saleRecId,
          batchId: batchId,
          dateGiven: dStr,
          timeGiven: tStr,
          promoterName: promName,
          shopName: String(payload.customer || "Walk-in").trim(),
          itemCode: String(row[6] || "").trim(),
          brand: String(row[7] || "").trim(),
          productName: String(row[8] || "").trim(),
          rate: rate,
          totalAmt: totalAmt,
          paymentMode: payMode,
          qtyGiven: soldQty
        }]);
      } catch (eDps1) { Logger.log("DPS single log warn: " + eDps1.message); }

      if (lat && lng && promName) {
        try { updateStaffLiveLocation(promName, parseFloat(lat), parseFloat(lng), 0, 15); } catch (eGps) {}
      }

      return { success: true, soldQty: newSold, remainingQty: newRem, totalAmt: totalAmt };
    } finally {
      lock.releaseLock();
    }
  }

  if (action === "recordPromoterCartSale") {
    var cartItems = Array.isArray(payload.items) ? payload.items : [];
    if (cartItems.length === 0) return { success: false, error: "Cart items required" };

    var lockC = LockService.getScriptLock();
    lockC.waitLock(10000);
    try {
      var ledgerC = getOrCreatePromoterLedgerSheet_(ss);
      var saleLogC = getOrCreatePromoterSaleLogsSheet_(ss);
      var lDataC = ledgerC.getDataRange().getValues();
      var rowByBatch = {};
      for (var rIdx = 1; rIdx < lDataC.length; rIdx++) {
        var bKey = String(lDataC[rIdx][0] || "").trim();
        if (bKey) rowByBatch[bKey] = { idx: rIdx, data: lDataC[rIdx] };
      }

      var validated = [];
      var grandTotalAmt = 0;
      for (var ci = 0; ci < cartItems.length; ci++) {
        var cIt = cartItems[ci] || {};
        var cBatchId = String(cIt.batchId || "").trim();
        var cQty = parseInt(cIt.soldQty, 10) || 0;
        var hit = rowByBatch[cBatchId];
        if (!hit) return { success: false, error: "Batch not found: " + cBatchId };
        if (String(hit.data[21] || "OPEN").trim().toUpperCase() !== "OPEN") {
          return { success: false, error: String(hit.data[8] || cBatchId) + " already closed" };
        }
        var avail = Number(hit.data[14]) || 0;
        if (cQty <= 0 || cQty > avail) {
          return { success: false, error: String(hit.data[8] || cBatchId) + ": sirf " + avail + " pcs bache hain" };
        }
        var cRate = (cIt.rate !== undefined && cIt.rate !== "" && Number(cIt.rate) >= 0) ? Number(cIt.rate) : (Number(hit.data[9]) || 0);
        var lineTotal = Math.round(cQty * cRate);
        grandTotalAmt += lineTotal;
        validated.push({ hit: hit, qty: cQty, rate: cRate, lineTotal: lineTotal });
      }

      var payModeC = String(payload.paymentMode || "Cash").trim();
      var totCashC = Number(payload.cashAmt) || 0;
      var totUpiC = Number(payload.upiAmt) || 0;
      var totCredC = Number(payload.creditAmt) || 0;
      if (totCashC === 0 && totUpiC === 0 && totCredC === 0 && grandTotalAmt > 0) {
        if (payModeC === "UPI") totUpiC = grandTotalAmt;
        else if (payModeC === "Credit") totCredC = grandTotalAmt;
        else totCashC = grandTotalAmt;
      }

      var nowC = new Date();
      var dStrC = Utilities.formatDate(nowC, tz, "dd/MM/yyyy");
      var tStrC = Utilities.formatDate(nowC, tz, "hh:mm a");
      var latC = String(payload.lat || "").trim();
      var lngC = String(payload.lng || "").trim();
      var gpsC = (latC && lngC) ? (latC + "," + lngC) : "";
      var mapsUrlC = gpsC ? ("https://www.google.com/maps?q=" + gpsC) : "";
      var custC = String(payload.customer || "Walk-in").trim();
      var phoneC = String(payload.phone || "").trim();
      var notesC = String(payload.notes || "").trim();

      var saleAppendRows = [];
      var gpsPingStaff = "";
      var remCash = totCashC, remUpi = totUpiC, remCred = totCredC;

      for (var vi = 0; vi < validated.length; vi++) {
        var v = validated[vi];
        var dRow = v.hit.data;
        var sRowNum = v.hit.idx + 1;
        var share = (vi === validated.length - 1) ? 1 : (grandTotalAmt > 0 ? (v.lineTotal / grandTotalAmt) : (1 / validated.length));
        var lcCash = (vi === validated.length - 1) ? remCash : Math.round(totCashC * share);
        var lcUpi = (vi === validated.length - 1) ? remUpi : Math.round(totUpiC * share);
        var lcCred = (vi === validated.length - 1) ? remCred : Math.round(totCredC * share);
        remCash -= lcCash; remUpi -= lcUpi; remCred -= lcCred;

        var newSoldQty = (Number(dRow[11]) || 0) + v.qty;
        var newRemQty = (Number(dRow[14]) || 0) - v.qty;
        ledgerC.getRange(sRowNum, 12).setValue(newSoldQty);
        ledgerC.getRange(sRowNum, 15).setValue(newRemQty);
        ledgerC.getRange(sRowNum, 16).setValue((Number(dRow[15]) || 0) + v.lineTotal);
        ledgerC.getRange(sRowNum, 17).setValue((Number(dRow[16]) || 0) + lcCash);
        ledgerC.getRange(sRowNum, 18).setValue((Number(dRow[17]) || 0) + lcUpi);
        ledgerC.getRange(sRowNum, 19).setValue((Number(dRow[18]) || 0) + lcCred);

        var pNameRow = String(dRow[3] || "").trim();
        if (!gpsPingStaff && pNameRow) gpsPingStaff = pNameRow;

        saleAppendRows.push([
          "PS-" + nowC.getTime() + "-" + (vi + 1),
          String(dRow[0] || ""),
          dStrC,
          tStrC,
          pNameRow,
          String(dRow[6] || ""),
          String(dRow[8] || ""),
          v.qty,
          v.rate,
          v.lineTotal,
          payModeC,
          lcCash,
          lcUpi,
          lcCred,
          custC,
          phoneC,
          gpsC,
          mapsUrlC,
          notesC
        ]);
      }
      if (saleAppendRows.length > 0) {
        saleLogC.getRange(saleLogC.getLastRow() + 1, 1, saleAppendRows.length, 19).setValues(saleAppendRows);
        try {
          var dpsItems = [];
          for (var di = 0; di < validated.length; di++) {
            var vd = validated[di];
            var dr = vd.hit.data;
            dpsItems.push({
              saleId: saleAppendRows[di][0],
              batchId: String(dr[0] || ""),
              dateGiven: dStrC,
              timeGiven: tStrC,
              promoterName: String(dr[3] || "").trim(),
              shopName: custC,
              itemCode: String(dr[6] || "").trim(),
              brand: String(dr[7] || "").trim(),
              productName: String(dr[8] || "").trim(),
              rate: vd.rate,
              totalAmt: vd.lineTotal,
              paymentMode: payModeC,
              qtyGiven: vd.qty
            });
          }
          appendDealerPromoterStockRecords_(ss, dpsItems);
        } catch (eDpsC) { Logger.log("DPS cart sync warn: " + eDpsC.message); }
      }
      if (latC && lngC && gpsPingStaff) {
        try { updateStaffLiveLocation(gpsPingStaff, parseFloat(latC), parseFloat(lngC), 0, 15); } catch (eG) {}
      }
      return { success: true, itemsCount: saleAppendRows.length, totalAmt: grandTotalAmt };
    } finally {
      lockC.releaseLock();
    }
  }

  if (action === "closePromoterBatch") {
    var batchId = String(payload.batchId || "").trim();
    var returnedQty = parseInt(payload.returnedQty, 10);
    if (!batchId || isNaN(returnedQty) || returnedQty < 0) return { success: false, error: "Valid batchId & returnedQty required" };

    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var ledger = getOrCreatePromoterLedgerSheet_(ss);
      var lData = ledger.getDataRange().getValues();
      var targetRowIdx = -1;
      for (var i = 1; i < lData.length; i++) {
        if (String(lData[i][0] || "").trim() === batchId) {
          targetRowIdx = i;
          break;
        }
      }
      if (targetRowIdx === -1) return { success: false, error: "Batch not found" };
      var row = lData[targetRowIdx];
      var expected = Number(row[14]) || 0;
      if (returnedQty > expected) return { success: false, error: "Returned qty expected (" + expected + ") se zyada nahi ho sakti" };

      var shortageQty = Math.max(0, expected - returnedQty);
      var newStatus = shortageQty > 0 ? "SHORTAGE" : "CLOSED";
      var now = new Date();
      var vTime = Utilities.formatDate(now, tz, "dd/MM/yyyy hh:mm a");
      var sheetRowNum = targetRowIdx + 1;

      ledger.getRange(sheetRowNum, 13).setValue(returnedQty);
      ledger.getRange(sheetRowNum, 14).setValue(shortageQty);
      ledger.getRange(sheetRowNum, 15).setValue(0);
      ledger.getRange(sheetRowNum, 20).setValue(String(payload.verifiedBy || "Store Manager").trim());
      ledger.getRange(sheetRowNum, 21).setValue(vTime);
      ledger.getRange(sheetRowNum, 22).setValue(newStatus);
      var extraNote = String(payload.notes || "").trim();
      if (extraNote) {
        var oldNote = String(row[22] || "").trim();
        ledger.getRange(sheetRowNum, 23).setValue(oldNote ? (oldNote + " | Close: " + extraNote) : extraNote);
      }

      return { success: true, status: newStatus, returnedQty: returnedQty, shortageQty: shortageQty };
    } finally {
      lock.releaseLock();
    }
  }

  if (action === "getDealerPromoterStock") {
    return {
      success: true,
      records: getDealerPromoterStockList(payload.shopName || "")
    };
  }

  if (action === "updateDealerPromoterStockAudit") {
    return updateDealerPromoterStockAudit_(payload);
  }

  return { success: false, error: "Unknown promoter action: " + action };
}

// =============================================================
// DEALER-PROMOTER SECONDARY STOCK & SELL-OUT TRACKING ENGINE
// =============================================================

function getOrCreateDealerPromoterStockSheet_(ss) {
  if (!ss) ss = getActiveSpreadsheet();
  var sheet = getSheetSafely("Dealer Promoter Stock");
  if (!sheet && ss) {
    sheet = ss.insertSheet("Dealer Promoter Stock");
    sheet.appendRow([
      "RecordId", "SaleId", "BatchId", "DateGiven", "TimeGiven",
      "PromoterName", "ShopName", "Area", "ItemCode", "Brand",
      "ProductName", "Rate", "TotalAmt", "PaymentMode",
      "QtyGiven", "QtySoldToCustomer", "QtyInShop",
      "LastCheckedBy", "LastCheckDate", "LastCheckGPS", "Status", "CheckHistory"
    ]);
    sheet.getRange(1, 1, 1, 22).setFontWeight("bold").setBackground("#1e3a8a").setFontColor("#ffffff");
    sheet.setFrozenRows(1);
    _executionSheetCache["dealer promoter stock"] = sheet;
  }
  return sheet;
}

function lookupDealerAreaMap_() {
  var map = {};
  try {
    var dm = getSheetSafely("Dealer Master");
    if (dm && dm.getLastRow() > 1) {
      var data = dm.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        var name = String(data[i][1] || "").trim();
        var area = String(data[i][2] || "").trim();
        if (name) {
          map[canonDealerStr_(name)] = area;
          map[name.toUpperCase()] = area;
        }
      }
    }
  } catch (e) {}
  return map;
}

function appendDealerPromoterStockRecords_(ss, items) {
  if (!items || items.length === 0) return;
  var sheet = getOrCreateDealerPromoterStockSheet_(ss);
  if (!sheet) return;
  var areaMap = lookupDealerAreaMap_();
  var nowMs = new Date().getTime();
  var rows = [];
  for (var i = 0; i < items.length; i++) {
    var it = items[i] || {};
    var sName = String(it.shopName || "").trim();
    var qty = parseInt(it.qtyGiven, 10) || 0;
    if (!sName || qty <= 0) continue;
    var area = it.area || areaMap[sName.toUpperCase()] || areaMap[canonDealerStr_(sName)] || "";
    var recId = "DPS-" + nowMs + "-" + (i + 1);
    rows.push([
      recId,
      String(it.saleId || ""),
      String(it.batchId || ""),
      String(it.dateGiven || ""),
      String(it.timeGiven || ""),
      String(it.promoterName || ""),
      sName,
      area,
      String(it.itemCode || ""),
      String(it.brand || ""),
      String(it.productName || ""),
      Number(it.rate) || 0,
      Number(it.totalAmt) || 0,
      String(it.paymentMode || "Cash"),
      qty,
      0,
      qty,
      "",
      "",
      "",
      "IN SHOP",
      ""
    ]);
  }
  if (rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 22).setValues(rows);
  }
}

function backfillExistingPromoterSalesToDealerStock_(ss, dpsSheet) {
  try {
    if (!dpsSheet || dpsSheet.getLastRow() > 1) return;
    var saleSheet = getSheetSafely("Promoter Sale Logs");
    if (!saleSheet || saleSheet.getLastRow() <= 1) return;
    var ledger = getSheetSafely("Promoter Stock Ledger");
    var brandByBatch = {};
    if (ledger && ledger.getLastRow() > 1) {
      var lData = ledger.getDataRange().getValues();
      for (var li = 1; li < lData.length; li++) {
        brandByBatch[String(lData[li][0] || "").trim()] = String(lData[li][7] || "").trim();
      }
    }
    var tz = (typeof Session !== "undefined" && Session.getScriptTimeZone) ? Session.getScriptTimeZone() : "Asia/Kolkata";
    var sData = saleSheet.getDataRange().getValues();
    var toSync = [];
    for (var i = 1; i < sData.length; i++) {
      var sr = sData[i];
      var sId = String(sr[0] || "").trim();
      var bId = String(sr[1] || "").trim();
      var shop = String(sr[14] || "").trim();
      var q = parseInt(sr[7], 10) || 0;
      if (!sId || !shop || q <= 0) continue;
      var dStr = (sr[2] instanceof Date) ? Utilities.formatDate(sr[2], tz, "dd/MM/yyyy") : String(sr[2] || "").trim();
      toSync.push({
        saleId: sId,
        batchId: bId,
        dateGiven: dStr,
        timeGiven: String(sr[3] || "").trim(),
        promoterName: String(sr[4] || "").trim(),
        shopName: shop,
        itemCode: String(sr[5] || "").trim(),
        brand: brandByBatch[bId] || "",
        productName: String(sr[6] || "").trim(),
        rate: Number(sr[8]) || 0,
        totalAmt: Number(sr[9]) || 0,
        paymentMode: String(sr[10] || "Cash").trim(),
        qtyGiven: q
      });
    }
    if (toSync.length > 0) appendDealerPromoterStockRecords_(ss, toSync);
  } catch (eBf) {
    Logger.log("backfillExistingPromoterSalesToDealerStock_ warn: " + eBf.message);
  }
}

function getDealerPromoterStockList(shopNameFilter) {
  var ss = getActiveSpreadsheet();
  var sheet = getOrCreateDealerPromoterStockSheet_(ss);
  if (!sheet) return [];
  backfillExistingPromoterSalesToDealerStock_(ss, sheet);

  var tz = (typeof Session !== "undefined" && Session.getScriptTimeZone) ? Session.getScriptTimeZone() : "Asia/Kolkata";
  var data = sheet.getDataRange().getValues();
  var filterRaw = String(shopNameFilter || "").trim();
  var filterCanon = filterRaw ? canonDealerStr_(filterRaw) : "";
  var filterUpper = filterRaw.toUpperCase();
  var nowMs = new Date().setHours(0, 0, 0, 0);

  var records = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    var recId = String(r[0] || "").trim();
    if (!recId) continue;
    var sName = String(r[6] || "").trim();
    if (filterRaw) {
      var sCanon = canonDealerStr_(sName);
      var sUpper = sName.toUpperCase();
      if (sUpper !== filterUpper && sCanon !== filterCanon) continue;
    }
    var dObj = (r[3] instanceof Date) ? r[3] : extractDateSafe(r[3]);
    var dStr = (r[3] instanceof Date) ? Utilities.formatDate(r[3], tz, "dd/MM/yyyy") : String(r[3] || "").trim();
    var days = dObj ? Math.max(0, Math.round((nowMs - dObj.getTime()) / 86400000)) : 0;
    var qtyGiven = Number(r[14]) || 0;
    var qtySold = Number(r[15]) || 0;
    var qtyInShop = Number(r[16]) || 0;
    var status = String(r[20] || "IN SHOP").trim().toUpperCase();
    records.push({
      recordId: recId,
      saleId: String(r[1] || "").trim(),
      batchId: String(r[2] || "").trim(),
      dateGiven: dStr,
      timeGiven: String(r[4] || "").trim(),
      promoterName: String(r[5] || "").trim(),
      shopName: sName,
      area: String(r[7] || "").trim(),
      itemCode: String(r[8] || "").trim(),
      brand: String(r[9] || "").trim(),
      productName: String(r[10] || "").trim(),
      rate: Number(r[11]) || 0,
      totalAmt: Number(r[12]) || 0,
      paymentMode: String(r[13] || "").trim(),
      qtyGiven: qtyGiven,
      qtySoldToCustomer: qtySold,
      qtyInShop: qtyInShop,
      lastCheckedBy: String(r[17] || "").trim(),
      lastCheckDate: String(r[18] || "").trim(),
      lastCheckGPS: String(r[19] || "").trim(),
      status: status,
      checkHistory: String(r[21] || "").trim(),
      daysSinceGiven: days
    });
  }
  records.reverse();
  records.sort(function(a, b) {
    var aOpen = a.qtyInShop > 0 ? 0 : 1;
    var bOpen = b.qtyInShop > 0 ? 0 : 1;
    if (aOpen !== bOpen) return aOpen - bOpen;
    return b.daysSinceGiven - a.daysSinceGiven;
  });
  return records;
}

function getDealerPromoterStockForShop(shopName) {
  var list = getDealerPromoterStockList(shopName);
  return {
    success: true,
    shopName: String(shopName || "").trim(),
    records: list
  };
}

function updateDealerPromoterStockAudit_(payload) {
  payload = payload || {};
  var recId = String(payload.recordId || "").trim();
  var newInShop = parseInt(payload.qtyInShop, 10);
  if (!recId || isNaN(newInShop) || newInShop < 0) {
    return { success: false, error: "Valid recordId & qtyInShop (>=0) required" };
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var ss = getActiveSpreadsheet();
    var sheet = getOrCreateDealerPromoterStockSheet_(ss);
    var tz = (typeof Session !== "undefined" && Session.getScriptTimeZone) ? Session.getScriptTimeZone() : "Asia/Kolkata";
    var data = sheet.getDataRange().getValues();
    var rowIdx = -1;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] || "").trim() === recId) {
        rowIdx = i;
        break;
      }
    }
    if (rowIdx === -1) return { success: false, error: "Record not found: " + recId };
    var row = data[rowIdx];
    var qtyGiven = Number(row[14]) || 0;
    if (newInShop > qtyGiven) {
      return { success: false, error: "Shop me bacha qty (" + newInShop + "), diye hue qty (" + qtyGiven + ") se zyada nahi ho sakti!" };
    }
    var qtySoldToCust = qtyGiven - newInShop;
    var status = (newInShop === 0) ? "ALL SOLD" : (qtySoldToCust > 0 ? "PARTIAL SOLD" : "IN SHOP");
    var checker = String(payload.checkedBy || "Staff").trim();
    var now = new Date();
    var chkTime = Utilities.formatDate(now, tz, "dd/MM/yyyy hh:mm a");
    var lat = String(payload.lat || "").trim();
    var lng = String(payload.lng || "").trim();
    var gps = (lat && lng) ? (lat + "," + lng) : String(payload.gps || "").trim();
    var note = String(payload.notes || "").trim();
    var entryNote = chkTime + ": Bacha " + newInShop + "/" + qtyGiven + " (" + qtySoldToCust + " Sold) by " + checker + (note ? (" [" + note + "]") : "");
    var prevHist = String(row[21] || "").trim();
    var nextHist = prevHist ? (entryNote + " | " + prevHist) : entryNote;

    var sheetRowNum = rowIdx + 1;
    sheet.getRange(sheetRowNum, 16).setValue(qtySoldToCust);
    sheet.getRange(sheetRowNum, 17).setValue(newInShop);
    sheet.getRange(sheetRowNum, 18).setValue(checker);
    sheet.getRange(sheetRowNum, 19).setValue(chkTime);
    sheet.getRange(sheetRowNum, 20).setValue(gps);
    sheet.getRange(sheetRowNum, 21).setValue(status);
    sheet.getRange(sheetRowNum, 22).setValue(nextHist);

    if (lat && lng && checker) {
      try { updateStaffLiveLocation(checker, parseFloat(lat), parseFloat(lng), 0, 15); } catch (eG) {}
    }

    return {
      success: true,
      recordId: recId,
      qtyGiven: qtyGiven,
      qtySoldToCustomer: qtySoldToCust,
      qtyInShop: newInShop,
      status: status,
      lastCheckedBy: checker,
      lastCheckDate: chkTime
    };
  } finally {
    lock.releaseLock();
  }
}

function saveDealerPromoterStockCheckFromVisit(recordId, qtyInShop, staffName, gpsCoords, notes) {
  var parts = String(gpsCoords || "").split(",");
  return updateDealerPromoterStockAudit_({
    recordId: recordId,
    qtyInShop: qtyInShop,
    checkedBy: staffName,
    lat: parts[0] ? parts[0].trim() : "",
    lng: parts[1] ? parts[1].trim() : "",
    gps: gpsCoords || "",
    notes: notes || "Shop Visit Stock Check"
  });
}