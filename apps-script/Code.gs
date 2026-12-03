// «Алтын сандық» — шақыру сайты. Жауаптар осы кестенің «Жауаптар» парағына жазылады.
var SHEET_NAME = 'Жауаптар';
var HEADERS = ['Уақыты', 'Аты-жөні', 'Келеді ме', 'Адам саны', 'Кодтар', 'Ескерту', 'Құрылғы'];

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

var MAX_CODE = 13;

// Random unused code 1..13; if all are taken, continue with 14, 15...
function pickCode_(used) {
  var free = [];
  for (var n = 1; n <= MAX_CODE; n++) if (!used[n]) free.push(n);
  var pick;
  if (free.length) pick = free[Math.floor(Math.random() * free.length)];
  else { pick = MAX_CODE + 1; while (used[pick]) pick++; }
  used[pick] = true;
  return pick;
}

function codesOf_(cell) {
  var m = String(cell || '').match(/№(\d+)/g);
  return m ? m.map(function (x) { return Number(x.slice(1)); }) : [];
}

function namesOf_(cell) {
  return String(cell || '').split(', ').map(function (p) { return p.replace(/^№\d+\s*/, ''); });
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
        return { ok: true, coming: rows[i][2] === 'Иә', numbers: codesOf_(rows[i][4]), names: namesOf_(rows[i][4]), repeat: true };
      }
    }

    var coming = !!d.coming;
    var name1 = String(d.name || '').slice(0, 60);
    var name2 = String(d.name2 || '').slice(0, 60);
    var numbers = [];
    if (coming) {
      var used = {};
      rows.forEach(function (r) { codesOf_(r[4]).forEach(function (n) { used[n] = true; }); });
      var count = Math.min(Math.max(parseInt(d.count, 10) || 1, 1), 2);
      for (var k = 0; k < count; k++) numbers.push(pickCode_(used));
    }
    var names = numbers.length === 2 ? [name1, name2] : [name1];
    sh.appendRow([
      new Date(),
      names.join(' / '),
      coming ? 'Иә' : 'Жоқ',
      numbers.length,
      numbers.map(function (n, i) { return '№' + (n < 10 ? '0' : '') + n + (names[i] ? ' ' + names[i] : ''); }).join(', '),
      '',
      device
    ]);
    return { ok: true, coming: coming, numbers: numbers, names: names };
  } finally {
    lock.releaseLock();
  }
}
