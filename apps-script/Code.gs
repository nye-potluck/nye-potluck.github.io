// Backend for the New Year's Eve RSVP site. Stores RSVPs in a Google Sheet
// and returns the potluck list to the site.
var HEADERS = ['Timestamp', 'Name', 'Party size', 'Bringing', 'Dish', 'Coming Dec 31'];
var CATEGORIES = ['Main dish', 'Rice/Roti', 'Dessert', 'Snack', 'Tea', 'Drinks', 'Disposable utensils', 'Nothing'];
var ATTENDANCE = ['Yes', 'No', 'Maybe'];

// Run once from the editor to create the sheet and grant access.
function setup() {
  var sheet = getSheet_();
  Logger.log(sheet.getParent().getUrl());
}

function getSheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id).getSheets()[0];
  var ss = SpreadsheetApp.create("New Year's Eve Party RSVPs");
  var sheet = ss.getSheets()[0];
  sheet.setName('RSVPs');
  sheet.appendRow(HEADERS);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  props.setProperty('SHEET_ID', ss.getId());
  return sheet;
}

function clean_(value, max) {
  var s = String(value == null ? '' : value).replace(/\s+/g, ' ').trim().slice(0, max);
  // Stop spreadsheet formula injection.
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  var sheet = getSheet_();
  var rows = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length).getValues() : [];
  var items = [];
  var guests = 0;
  rows.forEach(function (r) {
    if (r[5] === 'No') return;
    if (r[5] === 'Yes') guests += Number(r[2]) || 0;
    if (r[3] && r[3] !== 'Nothing') {
      items.push({ name: String(r[1]).replace(/^'/, ''), category: r[3], dish: String(r[4]).replace(/^'/, '') });
    }
  });
  return json_({ ok: true, items: items, guests: guests });
}

function doPost(e) {
  var d;
  try {
    d = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'Bad request' });
  }
  var name = clean_(d.name, 80);
  var size = Math.floor(Number(d.size));
  var category = CATEGORIES.indexOf(d.category) >= 0 ? d.category : 'Nothing';
  var dish = category === 'Nothing' ? '' : clean_(d.dish, 120);
  var coming = ATTENDANCE.indexOf(d.coming) >= 0 ? d.coming : '';
  if (!name || !(size >= 1 && size <= 30) || !coming) {
    return json_({ ok: false, error: 'Please fill in every required field.' });
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    getSheet_().appendRow([new Date(), name, size, category, dish, coming]);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}
