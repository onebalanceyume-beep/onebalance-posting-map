// ポスティング塗り地図 共有保存用（Google Apps Script / APIキー不要）
// 保存先：初回アクセス時に自動で作られるスプレッドシート「ポスティング塗り地図_保存データ」
var SHEET_NAME = '塗り';
var PROP_KEY = 'SHEET_ID';
var CHUNK_MAX = 400;

function getSheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(PROP_KEY);
  var ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('ポスティング塗り地図_保存データ（消さないでください）');
    props.setProperty(PROP_KEY, ss.getId());
  }
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.getSheets()[0];
    sh.setName(SHEET_NAME);
    sh.getRange(1, 1, 1, 3).setValues([['マス番号', '配布済み(1=配った)', '更新日時']]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.action === 'load') {
      var sh = getSheet_();
      var n = sh.getLastRow() - 1;
      var out = [];
      if (n > 0) {
        var v = sh.getRange(2, 1, n, 2).getValues();
        for (var i = 0; i < v.length; i++) if (String(v[i][1]) === '1') out.push(String(v[i][0]));
      }
      return json_({ ok: true, p: out });
    }
    if (p.action === 'set') {
      var keys = String(p.keys || '').split(';').filter(function (k) { return /^-?\d+,-?\d+$/.test(k); }).slice(0, CHUNK_MAX);
      var on = p.on === '1' ? 1 : 0;
      var lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        var sh2 = getSheet_();
        var last = sh2.getLastRow();
        var index = {};
        if (last > 1) {
          var col = sh2.getRange(2, 1, last - 1, 1).getValues();
          for (var r = 0; r < col.length; r++) index[String(col[r][0])] = r + 2;
        }
        var now = new Date();
        var appendRows = [];
        keys.forEach(function (k) {
          if (index[k]) {
            sh2.getRange(index[k], 2, 1, 2).setValues([[on, now]]);
          } else if (on) {
            appendRows.push([k, on, now]);
          }
        });
        if (appendRows.length) sh2.getRange(sh2.getLastRow() + 1, 1, appendRows.length, 3).setValues(appendRows);
      } finally {
        lock.releaseLock();
      }
      return json_({ ok: true, n: keys.length });
    }
    return json_({ ok: true, msg: 'posting map api' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}
