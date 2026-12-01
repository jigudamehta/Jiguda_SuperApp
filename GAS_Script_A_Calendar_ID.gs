// ═══════════════════════════════════════════════════════════════════
// RMS SUPER APP — GAS SCRIPT A  v5.2
// Handles: ID Manager (Tab 1) + Calendar Links (Tab 2) + Auto Google Docs + Cleanup Docs
//
// Deploy: Extensions → Apps Script → Deploy → New deployment
//         Type: Web App | Execute as: Me | Who has access: Anyone
// ═══════════════════════════════════════════════════════════════════

var ID_TAB_NAME       = 'ID Manager';      // First tab — search by NAME
var CALENDAR_TAB_NAME = 'Calendar Links';  // Second tab — search by NAME
var HOLIDAY_TAB_NAME  = 'Holidays';        // Third tab — custom synced holidays

var ID_HEADERS  = ['ID','Username','Password','Name','Mobile','Email',
                   'Email Password','Aadhar','Status','Type','Note','Last Modified'];
var CAL_HEADERS = ['Date','URL','Title','Updated'];
var HOL_HEADERS = ['Date','Name','Type','Color'];

// ── CORS headers — required for GitHub Pages fetch to work ────────
var CORS_HEADERS = {
  'Access-Control-Allow-Origin':  '*',
  'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
  'Access-Control-Allow-Headers': 'Content-Type, Authorization'
};

// ── Response helpers ──────────────────────────────────────────────
function jsonResponse(data) {
  var output = ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
  return output;
}

// ── Handle CORS preflight (OPTIONS request) ───────────────────────
function doOptions(e) {
  return ContentService.createTextOutput('')
    .setMimeType(ContentService.MimeType.TEXT);
}

// ── Parse POST body ───────────────────────────────────────────────
function parseBody(e) {
  if (e && e.postData && e.postData.contents && e.postData.contents.trim()) {
    try {
      var parsed = JSON.parse(e.postData.contents);
      Logger.log('Body parsed from postData.contents, action=' + (parsed.action||'?'));
      return parsed;
    } catch(x) {
      Logger.log('postData.contents not valid JSON: ' + e.postData.contents.substring(0,100));
    }
  }
  if (e && e.parameter && e.parameter.action) {
    Logger.log('Body parsed from e.parameter, action=' + e.parameter.action);
    return e.parameter;
  }
  Logger.log('WARNING: Empty body — postData=' + JSON.stringify(e && e.postData));
  return {};
}

// ── doGet: ping / read / create_doc ──────────────────────────────
function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || 'ping';
  try {
    if (action === 'ping') {
      return jsonResponse({
        success: true, version: 'A-5.1',
        sheets: SpreadsheetApp.getActiveSpreadsheet().getSheets().map(function(s){return s.getName();})
      });
    }
    if (action === 'read') {
      var c = readCredentials();
      return jsonResponse({ success:true, credentials:c, count:c.length });
    }
    if (action === 'read_calendar') {
      var l = readCalendarLinks();
      return jsonResponse({ success:true, calLinks:l, count:Object.keys(l).length });
    }
    if (action === 'read_holidays') {
      var h = readHolidays();
      return jsonResponse({ success:true, holidays:h, count:Object.keys(h).length });
    }
    if (action === 'create_doc' || action === 'create_document') {
      var docDate  = String((e.parameter && e.parameter.date)  || '').trim();
      var docTitle = String((e.parameter && e.parameter.title) || docDate).trim();
      var docFUrl  = String((e.parameter && e.parameter.folderUrl) || '').trim();
      var docHol   = String((e.parameter && e.parameter.holidayHeading) || '').trim();
      if (!docTitle) return jsonResponse({ success:false, error:'No title provided.' });
      Logger.log('doGet create_doc: date=' + docDate + ' title=' + docTitle + ' hol=' + docHol);
      var createResult = createGoogleDoc(docDate, docTitle, docFUrl, docHol);
      if (createResult.success && createResult.url && docDate) {
        try {
          var normDate = normalizeDate(docDate);
          if (normDate) {
            var updTs = new Date().toISOString();
            upsertCalendarLink(normDate, createResult.url, docTitle, updTs);
            createResult.updated = updTs;
          }
        } catch(linkErr) {
          Logger.log('create_doc GET auto-link error (non-fatal): ' + linkErr.message);
          createResult.autoLinkError = linkErr.message;
        }
      }
      return jsonResponse(createResult);
    }
    if (action === 'delete_doc' || action === 'delete_document') {
      var delDate = String((e.parameter && e.parameter.date) || '').trim();
      var delUrl  = String((e.parameter && e.parameter.url)  || '').trim();
      var delId   = String((e.parameter && e.parameter.docId) || '').trim();
      var trashDrive = String((e.parameter && e.parameter.deleteDriveFile) || 'true') !== 'false';
      var delRes = deleteCalendarDoc(delDate, delUrl, delId, trashDrive);
      return jsonResponse(delRes);
    }
    if (action === 'clean_old_calendar_docs' || action === 'delete_old_docs') {
      var days = parseInt((e.parameter && e.parameter.daysOlderThan) || '0', 10);
      var cutoff = String((e.parameter && e.parameter.cutoffDate) || '').trim();
      var trashDrive = String((e.parameter && e.parameter.deleteDriveFiles) || 'true') !== 'false';
      var cleanRes = cleanOldCalendarDocs(days, cutoff, trashDrive);
      return jsonResponse(cleanRes);
    }
    return jsonResponse({ success:false, error:'Unknown GET action: '+action });
  } catch(err) {
    Logger.log('doGet ERROR: '+err.message);
    return jsonResponse({ success:false, error:err.message });
  }
}

// ── doPost: write / write_calendar / create_doc ──────────────────
function doPost(e) {
  try {
    var body   = parseBody(e);
    var action = body.action || '';
    Logger.log('doPost: action="'+action+'" keys=['+Object.keys(body).join(',')+']');

    if (action === 'ping') {
      return jsonResponse({ success:true, message:'POST ping ok v5.1' });
    }

    if (action === 'write') {
      var creds = body.credentials;
      if (typeof creds === 'string') creds = JSON.parse(creds);
      if (!Array.isArray(creds)) creds = [];
      writeCredentials(creds);
      return jsonResponse({ success:true, written:creds.length });
    }

    if (action === 'write_calendar') {
      var links = body.calLinks;
      if (typeof links === 'string') links = JSON.parse(links);
      if (!links || typeof links !== 'object' || Array.isArray(links)) links = {};
      var count = Object.keys(links).length;
      Logger.log('write_calendar: received '+count+' links, keys: '+Object.keys(links).slice(0,5).join(','));
      writeCalendarLinks(links);
      return jsonResponse({ success:true, written:count });
    }

    if (action === 'create_doc' || action === 'create_document') {
      var docDate = String(body.date || '').trim();
      var docTitle = String(body.title || docDate).trim();
      var docFolderUrl = String(body.folderUrl || '').trim();
      var docHolidayHeading = String(body.holidayHeading || '').trim();
      if (!docTitle) return jsonResponse({ success:false, error:'No title provided.' });
      Logger.log('create_doc: date=' + docDate + ' title=' + docTitle + ' hol=' + docHolidayHeading);
      var createResult = createGoogleDoc(docDate, docTitle, docFolderUrl, docHolidayHeading);
      if (createResult.success && createResult.url && docDate) {
        try {
          var normDate = normalizeDate(docDate);
          if (normDate) {
            var updatedTs = new Date().toISOString();
            upsertCalendarLink(normDate, createResult.url, docTitle, updatedTs);
            createResult.updated = updatedTs;
            Logger.log('create_doc: auto-linked ' + normDate + ' => ' + createResult.url);
          }
        } catch (linkErr) {
          Logger.log('create_doc auto-link error (non-fatal): ' + linkErr.message);
          createResult.autoLinkError = linkErr.message;
        }
      }
      return jsonResponse(createResult);
    }

    if (action === 'delete_doc' || action === 'delete_document') {
      var delDate = String(body.date || '').trim();
      var delUrl  = String(body.url  || '').trim();
      var delId   = String(body.docId || '').trim();
      var trashDrive = String(body.deleteDriveFile !== undefined ? body.deleteDriveFile : 'true') !== 'false';
      var delRes = deleteCalendarDoc(delDate, delUrl, delId, trashDrive);
      return jsonResponse(delRes);
    }

    if (action === 'clean_old_calendar_docs' || action === 'delete_old_docs') {
      var days = parseInt(body.daysOlderThan || '0', 10);
      var cutoff = String(body.cutoffDate || '').trim();
      var trashDrive = String(body.deleteDriveFiles !== undefined ? body.deleteDriveFiles : 'true') !== 'false';
      var cleanRes = cleanOldCalendarDocs(days, cutoff, trashDrive);
      return jsonResponse(cleanRes);
    }

    if (action === 'write_holidays') {
      var hols = body.holidays;
      if (typeof hols === 'string') hols = JSON.parse(hols);
      if (!hols || typeof hols !== 'object' || Array.isArray(hols)) hols = {};
      var hCount = writeHolidays(hols);
      return jsonResponse({ success:true, written:hCount });
    }

    return jsonResponse({
      success:false,
      error:'Unknown action: '+action,
      hint:'Expected: write | write_calendar | write_holidays | read | read_calendar | read_holidays | create_doc | delete_doc | clean_old_calendar_docs | ping',
      received: JSON.stringify(body).substring(0,300)
    });

  } catch(err) {
    Logger.log('doPost ERROR: '+err.message+'\n'+err.stack);
    return jsonResponse({ success:false, error:err.message });
  }
}

// ── Read credentials (Tab 1) ──────────────────────────────────────
function readCredentials() {
  var sheet = getSheet(0, ID_TAB_NAME);
  ensureHeaders(sheet, ID_HEADERS, '#1a0a10');
  var last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2,1,last-1,ID_HEADERS.length).getValues()
    .filter(function(r){ return r[0]||r[1]; })
    .map(function(r){
      return {
        id:S(r[0]),username:S(r[1]),password:S(r[2]),name:S(r[3]),
        mobile:S(r[4]),email:S(r[5]),emailPwd:S(r[6]),aadhar:S(r[7]),
        status:S(r[8])||'unverified',fakeGenuine:S(r[9])||'genuine',
        note:S(r[10]),lastModified:S(r[11])
      };
    });
}

// ── Write credentials (Tab 1) ─────────────────────────────────────
function writeCredentials(creds) {
  var sheet = getSheet(0, ID_TAB_NAME);
  ensureHeaders(sheet, ID_HEADERS, '#1a0a10');
  var last = sheet.getLastRow();
  if (last > 1) sheet.getRange(2,1,last-1,ID_HEADERS.length).clearContent();
  if (!creds.length) return;
  var rows = creds.map(function(c){
    return [c.id||'',c.username||'',c.password||'',c.name||'',c.mobile||'',
            c.email||'',c.emailPwd||'',c.aadhar||'',c.status||'unverified',
            c.fakeGenuine||'genuine',c.note||'',c.lastModified||new Date().toISOString()];
  });
  sheet.getRange(2,1,rows.length,ID_HEADERS.length).setValues(rows);
  try { sheet.autoResizeColumns(1,ID_HEADERS.length); } catch(e){}
  Logger.log('writeCredentials: wrote '+rows.length+' rows');
}

// ── Read calendar links ─────────────────────────────────
function readCalendarLinks() {
  var sheet = getCalendarSheet();
  ensureHeaders(sheet, CAL_HEADERS, '#0f2b27');
  var last = sheet.getLastRow();
  if (last < 2) return {};
  var result = {};
  var range = sheet.getRange(2, 1, last - 1, CAL_HEADERS.length);
  var values = range.getValues();
  var formulas = range.getFormulas();

  values.forEach(function(r, i){
    var rawDate = S(r[0]).trim();
    var date    = normalizeDate(rawDate);
    if (!date) return;

    var rawUrl = S(r[1]).trim();
    var formula = S(formulas[i][1]).trim();
    var finalUrl = '';

    if (formula && formula.toUpperCase().indexOf('HYPERLINK') !== -1) {
      var match = formula.match(/HYPERLINK\(\s*"([^"]+)"/i);
      if (match && match[1]) {
        finalUrl = match[1].trim();
      }
    }

    if (!finalUrl && (rawUrl.indexOf('http://') === 0 || rawUrl.indexOf('https://') === 0)) {
      finalUrl = rawUrl;
    }

    if (!finalUrl) return;

    finalUrl = finalUrl.replace(/\/u\/\d+\//, '/');
    var docIdMatch = finalUrl.match(/docs\.google\.com\/document\/d\/([a-zA-Z0-9_-]+)/);
    if (docIdMatch && docIdMatch[1]) {
      finalUrl = 'https://docs.google.com/document/d/' + docIdMatch[1] + '/edit';
    }

    var existing = result[date];
    if (!existing || new Date(S(r[3])) >= new Date(existing.updated||0)) {
      result[date] = { url: finalUrl, title: S(r[2]), updated: S(r[3]) };
    }
  });
  Logger.log('readCalendarLinks: found ' + Object.keys(result).length + ' unique entries');
  return result;
}

// ── Write calendar links ─────────────────────────────────
function writeCalendarLinks(links) {
  var sheet = getCalendarSheet();
  ensureHeaders(sheet, CAL_HEADERS, '#0f2b27');

  var last = sheet.getLastRow();
  if (last > 1) sheet.getRange(2,1,last-1,CAL_HEADERS.length).clearContent();

  var normalized = {};
  Object.keys(links).forEach(function(rawDate) {
    var lnk  = links[rawDate];
    if (!lnk || !lnk.url) return;
    var date = normalizeDate(rawDate);
    if (!date) return;
    var cleanUrl = String(lnk.url || '').replace(/\/u\/\d+\//, '/');
    var docIdMatch = cleanUrl.match(/docs\.google\.com\/document\/d\/([a-zA-Z0-9_-]+)/);
    if (docIdMatch && docIdMatch[1]) {
      cleanUrl = 'https://docs.google.com/document/d/' + docIdMatch[1] + '/edit';
    }
    lnk.url = cleanUrl;
    if (!normalized[date] || new Date(lnk.updated||0) >= new Date(normalized[date].updated||0)) {
      normalized[date] = lnk;
    }
  });

  var entries = Object.keys(normalized).sort();
  if (!entries.length) return;

  var rows = entries.map(function(date){
    var lnk = normalized[date];
    return [date, lnk.url||'', lnk.title||'', lnk.updated||new Date().toISOString()];
  });
  sheet.getRange(2,1,rows.length,CAL_HEADERS.length).setValues(rows);

  try {
    entries.forEach(function(date,i){
      var lnk = normalized[date];
      if (!lnk.url) return;
      var cleanUrl = lnk.url;
      var label = '🏷️ ' + (lnk.title||cleanUrl.substring(0,50)).replace(/"/g,'""');
      sheet.getRange(i+2,2).setFormula('=HYPERLINK("'+cleanUrl+'","'+label+'")');
    });
  } catch(e){ Logger.log('Hyperlink (non-fatal): '+e.message); }

  try { sheet.autoResizeColumns(1,CAL_HEADERS.length); } catch(e){}
  Logger.log('writeCalendarLinks: done, wrote to "'+sheet.getName()+'"');
}

// ── Helpers ────────────────────────────────────
function S(v){ return String(v||''); }

function normalizeDate(dateStr) {
  if (!dateStr) return '';
  var s = String(dateStr).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  try {
    var d = new Date(s);
    if (!isNaN(d.getTime())) {
      var y  = d.getFullYear();
      var mo = String(d.getMonth() + 1).padStart(2, '0');
      var dy = String(d.getDate()).padStart(2, '0');
      return y + '-' + mo + '-' + dy;
    }
  } catch(e) {}
  return '';
}

function getCalendarSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var namesToTry = ['Calendar Links', 'CalendarLinks', 'calendar', 'Calendar'];
  for (var i = 0; i < namesToTry.length; i++) {
    var s = ss.getSheetByName(namesToTry[i]);
    if (s) return s;
  }
  var sheets = ss.getSheets();
  if (sheets.length > 1) return sheets[1];
  var newSheet = ss.insertSheet('Calendar Links');
  return newSheet;
}

function getSheet(index, name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (name) {
    var n = ss.getSheetByName(name);
    if (n) return n;
  }
  var sheets = ss.getSheets();
  if (index >= sheets.length) throw new Error('Sheet index '+index+' not found ('+sheets.length+' sheets exist)');
  return sheets[index];
}

function ensureHeaders(sheet, headers, bg) {
  var row1 = sheet.getRange(1,1,1,headers.length).getValues()[0];
  if (row1.some(function(v){return v!=='';})) return;
  var r = sheet.getRange(1,1,1,headers.length);
  r.setValues([headers]).setBackground(bg||'#1a0a10').setFontColor('#fff').setFontWeight('bold');
  sheet.setFrozenRows(1);
}

// ── Menu & Debug ──────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('RMS Tools v5')
    .addItem('1. Setup Sheets',                       'setupSheets')
    .addItem('2. Test Ping',                          'testPing')
    .addItem('3. Test Read IDs',                      'testReadIds')
    .addItem('4. Test Read Calendar',                 'testReadCal')
    .addItem('5. Show All Sheet Names',               'showSheetNames')
    .addSeparator()
    .addItem('6. 🔐 Authorize Doc Creation Permissions','authorizePermissions')
    .addItem('7. Debug: Simulate write_calendar',     'debugWriteCalendar')
    .addItem('8. Debug: Show last logs',              'showLogs')
    .addSeparator()
    .addItem('9. 🗑️ Clean Old Docs & Calendar Links', 'menuCleanOldDocs')
    .addToUi();
}

function authorizePermissions() {
  try {
    var tempDoc = DocumentApp.create('RMS Authorization Test');
    var docId = tempDoc.getId();
    var file = DriveApp.getFileById(docId);
    file.setTrashed(true);
    var msg = '✅ SUCCESS! Google Docs & Drive permissions authorized successfully. Now click Deploy → New deployment!';
    Logger.log(msg);
    try { SpreadsheetApp.getUi().alert(msg); } catch(uiErr) {}
    return msg;
  } catch (err) {
    Logger.log('Authorization Error: ' + err.message);
    try { SpreadsheetApp.getUi().alert('❌ Authorization Error: ' + err.message); } catch(uiErr) {}
    return 'Error: ' + err.message;
  }
}

function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  if (sheets[0].getName() !== 'ID Manager') sheets[0].setName('ID Manager');
  ensureHeaders(sheets[0], ID_HEADERS, '#1a0a10');
  var calSheet = ss.getSheetByName('Calendar Links') || ss.getSheetByName('CalendarLinks');
  if (!calSheet) calSheet = sheets.length > 1 ? sheets[1] : ss.insertSheet('Calendar Links');
  ensureHeaders(calSheet, CAL_HEADERS, '#0f2b27');
  SpreadsheetApp.getUi().alert('✅ Setup Done!');
}

function showSheetNames() {
  var sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  var msg = 'Your sheet has '+sheets.length+' tab(s):\n';
  sheets.forEach(function(s, i){ msg += (i+1)+'. "'+s.getName()+'"\n'; });
  SpreadsheetApp.getUi().alert(msg);
}

function testPing() { SpreadsheetApp.getUi().alert('✅ Script A v5.1 OK'); }
function testReadIds()  { SpreadsheetApp.getUi().alert('IDs: '+readCredentials().length+' found'); }
function testReadCal()  { SpreadsheetApp.getUi().alert('Calendar: '+Object.keys(readCalendarLinks()).length+' entries found'); }
function showLogs() { SpreadsheetApp.getUi().alert('Check View → Executions in Apps Script editor for full logs.'); }

// ── upsertCalendarLink: safe single-row append/update ──────────────
function upsertCalendarLink(dateStr, url, title, updated) {
  var sheet = getCalendarSheet();
  ensureHeaders(sheet, CAL_HEADERS, '#0f2b27');
  var last = sheet.getLastRow();
  var cleanUrl = String(url || '').replace(/\/u\/\d+\//, '/');
  var docIdMatch = cleanUrl.match(/docs\.google\.com\/document\/d\/([a-zA-Z0-9_-]+)/);
  if (docIdMatch && docIdMatch[1]) {
    cleanUrl = 'https://docs.google.com/document/d/' + docIdMatch[1] + '/edit';
  }
  var label = '🏷️ ' + (title || cleanUrl.substring(0,50)).replace(/"/g,'""');

  if (last >= 2) {
    var dateCol = sheet.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < dateCol.length; i++) {
      var rowDate = normalizeDate(String(dateCol[i][0] || '').trim());
      if (rowDate === dateStr) {
        var rowNum = i + 2;
        sheet.getRange(rowNum, 1, 1, CAL_HEADERS.length).setValues([[dateStr, cleanUrl, title||'', updated||new Date().toISOString()]]);
        try { sheet.getRange(rowNum, 2).setFormula('=HYPERLINK("'+cleanUrl+'","'+label+'")'); } catch(e){}
        return;
      }
    }
  }

  var newRow = last + 1;
  sheet.getRange(newRow, 1, 1, CAL_HEADERS.length).setValues([[dateStr, cleanUrl, title||'', updated||new Date().toISOString()]]);
  try { sheet.getRange(newRow, 2).setFormula('=HYPERLINK("'+cleanUrl+'","'+label+'")'); } catch(e){}
  try { sheet.autoResizeColumns(1, CAL_HEADERS.length); } catch(e){}
}

// ── Auto-create Google Doc in Drive Folder ────────────────────────
function createGoogleDoc(dateStr, titleStr, folderUrlStr, holidayHeadingStr) {
  try {
    var folder = null;
    var defaultFolderId = '1wqw1iOdJa99WNKkhJjhuaEkjYJKTbIFv';
    
    if (folderUrlStr && folderUrlStr.indexOf('/folders/') !== -1) {
      var match = folderUrlStr.match(/\/folders\/([a-zA-Z0-9_-]+)/);
      if (match && match[1]) {
        try { folder = DriveApp.getFolderById(match[1]); } catch (fe) {}
      }
    }

    if (!folder && defaultFolderId) {
      try { folder = DriveApp.getFolderById(defaultFolderId); } catch (e2) {}
    }

    var doc = DocumentApp.create(titleStr);
    var file = DriveApp.getFileById(doc.getId());

    if (folder) file.moveTo(folder);

    // ── Enable Link Sharing so document opens seamlessly on any device / multi-account session ──
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
    } catch(shareErr) {
      Logger.log('Sharing permissions warning: ' + shareErr.message);
    }

    var docId = doc.getId();
    var docUrl = 'https://docs.google.com/document/d/' + docId + '/edit';
    var body = doc.getBody();

    // ── Blank Document format ──
    body.clear();

    // ── Insert Holiday Heading if present (D-0 to D-3) ──
    if (holidayHeadingStr && holidayHeadingStr.trim()) {
      var headingPara = body.appendParagraph(holidayHeadingStr.trim());
      headingPara.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    }

    // ── Insert Blank 4x4 Table ──
    var tableData = [
      ['', '', '', ''],
      ['', '', '', ''],
      ['', '', '', ''],
      ['', '', '', '']
    ];
    var table = body.appendTable(tableData);

    Logger.log('createGoogleDoc: Success! URL=' + docUrl);
    return {
      success: true,
      url: docUrl,
      docId: doc.getId(),
      date: dateStr,
      title: titleStr
    };
  } catch (err) {
    Logger.log('createGoogleDoc ERROR: ' + err.message);
    return {
      success: false,
      error: err.message
    };
  }
}

// ── Delete a single linked document from Drive and/or Calendar Sheet ──
function deleteCalendarDoc(dateStr, urlStr, docIdStr, trashDrive) {
  var normDate = normalizeDate(dateStr);
  var docId = docIdStr;
  var sheet = getCalendarSheet();
  var last = sheet.getLastRow();
  var deletedFromSheet = false;

  // Extract docId from url if not provided
  if (!docId && urlStr) {
    var match = urlStr.match(/docs\.google\.com\/document\/d\/([a-zA-Z0-9_-]+)/);
    if (match && match[1]) docId = match[1];
  }

  if (last >= 2) {
    var range = sheet.getRange(2, 1, last - 1, CAL_HEADERS.length);
    var values = range.getValues();
    var formulas = range.getFormulas();
    var rowsToKeep = [];

    for (var i = 0; i < values.length; i++) {
      var rDate = normalizeDate(String(values[i][0] || '').trim());
      var rUrl = String(values[i][1] || '').trim();
      var formula = String(formulas[i][1] || '').trim();
      var cleanUrl = rUrl;
      if (formula && formula.toUpperCase().indexOf('HYPERLINK') !== -1) {
        var m = formula.match(/HYPERLINK\(\s*"([^"]+)"/i);
        if (m && m[1]) cleanUrl = m[1].trim();
      }

      var matchRow = false;
      if (normDate && rDate === normDate) matchRow = true;
      else if (docId && cleanUrl.indexOf(docId) !== -1) matchRow = true;
      else if (urlStr && cleanUrl === urlStr) matchRow = true;

      if (matchRow) {
        deletedFromSheet = true;
        if (!docId) {
          var idMatch = cleanUrl.match(/docs\.google\.com\/document\/d\/([a-zA-Z0-9_-]+)/);
          if (idMatch && idMatch[1]) docId = idMatch[1];
        }
      } else {
        rowsToKeep.push({
          date: rDate,
          url: cleanUrl,
          title: String(values[i][2] || ''),
          updated: String(values[i][3] || '')
        });
      }
    }

    if (deletedFromSheet) {
      sheet.getRange(2, 1, last - 1, CAL_HEADERS.length).clearContent();
      if (rowsToKeep.length > 0) {
        var newRows = rowsToKeep.map(function(r) {
          return [r.date, r.url, r.title, r.updated];
        });
        sheet.getRange(2, 1, newRows.length, CAL_HEADERS.length).setValues(newRows);
        try {
          newRows.forEach(function(r, idx) {
            if (r[1]) {
              var lbl = '🏷️ ' + (r[2] || r[1].substring(0, 50)).replace(/"/g, '""');
              sheet.getRange(idx + 2, 2).setFormula('=HYPERLINK("' + r[1] + '","' + lbl + '")');
            }
          });
        } catch(e) {}
      }
      try { sheet.autoResizeColumns(1, CAL_HEADERS.length); } catch(e) {}
    }
  }

  // Trash from Drive if requested and docId identified
  var trashed = false;
  var trashError = null;
  if (trashDrive !== false && docId) {
    try {
      var file = DriveApp.getFileById(docId);
      file.setTrashed(true);
      trashed = true;
      Logger.log('deleteCalendarDoc: Drive file trashed: ' + docId);
    } catch(err) {
      Logger.log('deleteCalendarDoc: Drive trash error: ' + err.message);
      trashError = err.message;
    }
  }

  return {
    success: true,
    date: normDate,
    docId: docId,
    deletedFromSheet: deletedFromSheet,
    trashedFromDrive: trashed,
    trashError: trashError
  };
}

// ── Clean / delete calendar links and linked Google Docs older than X days ──
function cleanOldCalendarDocs(daysOlderThan, cutoffDateStr, trashDrive) {
  var cutoff = cutoffDateStr;
  if (!cutoff && daysOlderThan > 0) {
    var target = new Date();
    target.setDate(target.getDate() - daysOlderThan);
    var y = target.getFullYear();
    var mo = String(target.getMonth() + 1).padStart(2, '0');
    var dy = String(target.getDate()).padStart(2, '0');
    cutoff = y + '-' + mo + '-' + dy;
  }
  if (!cutoff) {
    return { success: false, error: 'Please specify daysOlderThan (e.g. 30) or cutoffDate (YYYY-MM-DD).' };
  }

  var sheet = getCalendarSheet();
  var last = sheet.getLastRow();
  if (last < 2) {
    return {
      success: true,
      cutoffDate: cutoff,
      deletedCount: 0,
      trashedDriveCount: 0,
      remainingCount: 0,
      deletedDates: []
    };
  }

  var range = sheet.getRange(2, 1, last - 1, CAL_HEADERS.length);
  var values = range.getValues();
  var formulas = range.getFormulas();

  var rowsToKeep = [];
  var rowsToDelete = [];
  var trashedCount = 0;
  var deletedDates = [];

  for (var i = 0; i < values.length; i++) {
    var rawDate = String(values[i][0] || '').trim();
    var normDate = normalizeDate(rawDate);
    var rawUrl = String(values[i][1] || '').trim();
    var formula = String(formulas[i][1] || '').trim();
    var cleanUrl = rawUrl;
    if (formula && formula.toUpperCase().indexOf('HYPERLINK') !== -1) {
      var match = formula.match(/HYPERLINK\(\s*"([^"]+)"/i);
      if (match && match[1]) cleanUrl = match[1].trim();
    }

    if (normDate && normDate < cutoff) {
      rowsToDelete.push({
        date: normDate,
        url: cleanUrl,
        title: String(values[i][2] || '')
      });
      deletedDates.push(normDate);

      // Trash Google Doc from Google Drive
      if (trashDrive !== false && cleanUrl) {
        var docIdMatch = cleanUrl.match(/docs\.google\.com\/document\/d\/([a-zA-Z0-9_-]+)/);
        if (docIdMatch && docIdMatch[1]) {
          try {
            var file = DriveApp.getFileById(docIdMatch[1]);
            file.setTrashed(true);
            trashedCount++;
          } catch(de) {
            Logger.log('Drive trash error for ' + docIdMatch[1] + ': ' + de.message);
          }
        }
      }
    } else {
      rowsToKeep.push({
        date: normDate || rawDate,
        url: cleanUrl,
        title: String(values[i][2] || ''),
        updated: String(values[i][3] || '')
      });
    }
  }

  // Clear and rewrite sheet with remaining rows
  sheet.getRange(2, 1, last - 1, CAL_HEADERS.length).clearContent();
  if (rowsToKeep.length > 0) {
    var newRows = rowsToKeep.map(function(r) {
      return [r.date, r.url, r.title, r.updated];
    });
    sheet.getRange(2, 1, newRows.length, CAL_HEADERS.length).setValues(newRows);
    try {
      newRows.forEach(function(r, idx) {
        if (r[1]) {
          var lbl = '🏷️ ' + (r[2] || r[1].substring(0, 50)).replace(/"/g, '""');
          sheet.getRange(idx + 2, 2).setFormula('=HYPERLINK("' + r[1] + '","' + lbl + '")');
        }
      });
    } catch(e) {}
  }
  try { sheet.autoResizeColumns(1, CAL_HEADERS.length); } catch(e) {}

  Logger.log('cleanOldCalendarDocs: cutoff=' + cutoff + ' deleted=' + rowsToDelete.length + ' trashedDrive=' + trashedCount + ' remaining=' + rowsToKeep.length);

  return {
    success: true,
    cutoffDate: cutoff,
    deletedCount: rowsToDelete.length,
    trashedDriveCount: trashedCount,
    remainingCount: rowsToKeep.length,
    deletedDates: deletedDates
  };
}

// ── Google Sheet UI Menu Command ──
function menuCleanOldDocs() {
  var ui = SpreadsheetApp.getUi();
  var prompt = ui.prompt(
    'Clear Old Calendar Docs',
    'Enter number of days (e.g. 30 to remove docs and calendar links older than 30 days):',
    ui.ButtonSet.OK_CANCEL
  );
  if (prompt.getSelectedButton() !== ui.Button.OK) return;
  var days = parseInt(prompt.getResponseText().trim(), 10);
  if (isNaN(days) || days <= 0) {
    ui.alert('❌ Please enter a valid number of days (greater than 0).');
    return;
  }
  var confirm = ui.alert(
    'Confirm Deletion',
    'Are you sure you want to delete calendar links and move linked Google Docs older than ' + days + ' days to Drive Trash?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  var res = cleanOldCalendarDocs(days, '', true);
  if (res.success) {
    ui.alert('✅ Done! Removed ' + res.deletedCount + ' calendar link(s) and trashed ' + res.trashedDriveCount + ' Google Doc(s) in Drive (older than ' + res.cutoffDate + '). ' + res.remainingCount + ' links remaining.');
  } else {
    ui.alert('❌ Error: ' + res.error);
  }
}

// ── Holidays Sync (Tab 3: Holidays) ───────────────────────────────
function getHolidaySheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(HOLIDAY_TAB_NAME);
  if (!s) s = ss.insertSheet(HOLIDAY_TAB_NAME);
  ensureHeaders(s, HOL_HEADERS, '#1e1b4b');
  return s;
}

function readHolidays() {
  var sheet = getHolidaySheet();
  var last = sheet.getLastRow();
  if (last < 2) return {};
  var values = sheet.getRange(2, 1, last - 1, HOL_HEADERS.length).getValues();
  var result = {};
  values.forEach(function(r) {
    var dt = normalizeDate(S(r[0]).trim());
    var name = S(r[1]).trim();
    if (!dt || !name) return;
    result[dt] = {
      name: name,
      type: S(r[2]).trim() || 'festival',
      color: S(r[3]).trim() || '#f39c12'
    };
  });
  return result;
}

function writeHolidays(hols) {
  var sheet = getHolidaySheet();
  var last = sheet.getLastRow();
  if (last > 1) sheet.getRange(2, 1, last - 1, HOL_HEADERS.length).clearContent();
  var keys = Object.keys(hols || {}).filter(function(k){ return /^\d{4}-\d{2}-\d{2}$/.test(k) && hols[k] && hols[k].name; }).sort();
  if (!keys.length) return 0;
  var rows = keys.map(function(k) {
    var h = hols[k];
    return [k, h.name || '', h.type || 'festival', h.color || '#f39c12'];
  });
  sheet.getRange(2, 1, rows.length, HOL_HEADERS.length).setValues(rows);
  try { sheet.autoResizeColumns(1, HOL_HEADERS.length); } catch(e) {}
  return rows.length;
}


