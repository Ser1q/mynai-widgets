// MynAI Token Balance — Google Apps Script
// Вставь этот код в Apps Script и задеплой как Web App

var SHEET_NAME = "tokens";

function doGet(e) {
  var data = getData();
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    saveData(body);
    return ContentService
      .createTextOutput(JSON.stringify({status: "ok"}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({status: "error", message: err.toString()}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(ss);
  var row = sheet.getRange(2, 1, 1, 5).getValues()[0];
  if (!row[0]) {
    return {total: 150000, spent: 11490, daily: 4900, ts: null};
  }
  return {
    total: row[0],
    spent: row[1],
    daily: row[2],
    ts:    row[3],
    note:  row[4]
  };
}

function saveData(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = getOrCreateSheet(ss);
  sheet.getRange(2, 1, 1, 5).setValues([[
    data.total  || 0,
    data.spent  || 0,
    data.daily  || 4900,
    data.ts     || new Date().toISOString(),
    data.note   || ""
  ]]);
}

function getOrCreateSheet(ss) {
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.getRange(1, 1, 1, 5).setValues([["total","spent","daily","ts","note"]]);
    sheet.getRange(1, 1, 1, 5).setFontWeight("bold");
  }
  return sheet;
}
