// «Алтын сандық» — шақыру сайты. Жауаптар осы кестенің «Жауаптар» парағына жазылады.
var SHEET_NAME = 'Жауаптар';
var HEADERS = ['Уақыты', 'Аты-жөні', 'Келеді ме', 'Адам саны', 'Нөмірлер', 'Тілек', 'Құрылғы'];

function doGet() {
  return ContentService.createTextOutput('Алтын сандық: жұмыс істеп тұр ✓');
}

// Сайт на GitHub жіберетін жауаптарды қабылдау
function doPost(e) {
  var d = {};
  try { d = JSON.parse(e.postData.contents); } catch (err) { d = {}; }
  var res;
  try { res = submitRsvp(d); } catch (err) { res = { ok: false }; }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

function numbersOf_(cell) {
  var m = String(cell || '').match(/\d+/g);
  return m ? m.map(Number) : [];
}

function submitRsvp(d) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_();
    var rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues() : [];
    var device = String(d.deviceId || '').slice(0, 64);

    // Same phone answered before: return the same result, never a new number.
    for (var i = 0; i < rows.length; i++) {
      if (device && rows[i][6] === device) {
        return { ok: true, coming: rows[i][2] === 'Иә', numbers: numbersOf_(rows[i][4]), repeat: true };
      }
    }

    var coming = !!d.coming;
    var numbers = [];
    if (coming) {
      var max = 0;
      rows.forEach(function (r) { numbersOf_(r[4]).forEach(function (n) { if (n > max) max = n; }); });
      var count = Math.min(Math.max(parseInt(d.count, 10) || 1, 1), 2);
      for (var k = 1; k <= count; k++) numbers.push(max + k);
    }
    sh.appendRow([
      new Date(),
      String(d.name || '').slice(0, 100),
      coming ? 'Иә' : 'Жоқ',
      numbers.length,
      numbers.map(function (n) { return '№' + (n < 10 ? '0' : '') + n; }).join(' '),
      String(d.wish || '').slice(0, 500),
      device
    ]);
    return { ok: true, coming: coming, numbers: numbers };
  } finally {
    lock.releaseLock();
  }
}
