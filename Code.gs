// E-DESIGN PR tracker: shared storage in this Google Sheet.
var PLAT = ['web', 'fb', 'ig', 'x', 'yt'];
var NAMES = {web: 'Website', fb: 'Facebook', ig: 'Instagram', x: 'X', yt: 'YouTube'};
var HEAD = ['month', 'platform', 'audience', 'reach', 'engagement'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('E-DESIGN PR Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function sh_(name, head) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); }
  s.getRange('A:A').setNumberFormat('@');
  return s;
}
function mk_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM');
  return String(v).trim();
}
function pid_(name) {
  var n = String(name).trim().toLowerCase();
  for (var i = 0; i < PLAT.length; i++) {
    if (PLAT[i] === n || NAMES[PLAT[i]].toLowerCase() === n) return PLAT[i];
  }
  return null;
}
function has_(x) { return x !== '' && x !== null && x !== undefined; }

function loadAll() {
  var out = {data: {}, notes: {}, goals: {}};
  var d = sh_('Data', HEAD).getDataRange().getValues();
  for (var i = 1; i < d.length; i++) {
    var m = mk_(d[i][0]), p = pid_(d[i][1]);
    if (!m || !p) continue;
    out.data[m] = out.data[m] || {};
    out.data[m][p] = {a: d[i][2], r: d[i][3], e: d[i][4]};
  }
  var n = sh_('Notes', ['month', 'note']).getDataRange().getValues();
  for (var j = 1; j < n.length; j++) {
    if (n[j][0] !== '' && n[j][1] !== '') out.notes[mk_(n[j][0])] = String(n[j][1]);
  }
  var g = sh_('Targets', ['platform', 'audience %', 'reach %', 'engagement %']).getDataRange().getValues();
  for (var k = 1; k < g.length; k++) {
    var q = pid_(g[k][0]);
    if (q) out.goals[q] = {a: Number(g[k][1]), r: Number(g[k][2]), e: Number(g[k][3])};
  }
  return JSON.stringify(out);
}

function saveMonth(m, valsJson, note) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var vals = JSON.parse(valsJson);
    var s = sh_('Data', HEAD), d = s.getDataRange().getValues();
    for (var i = d.length - 1; i >= 1; i--) {
      if (mk_(d[i][0]) === m) s.deleteRow(i + 1);
    }
    if (vals) {
      var rows = [];
      PLAT.forEach(function (p) {
        var v = vals[p];
        if (v && (has_(v.a) || has_(v.r) || has_(v.e))) rows.push([m, NAMES[p], v.a, v.r, v.e]);
      });
      if (rows.length) s.getRange(s.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
    }
    var ns = sh_('Notes', ['month', 'note']), nd = ns.getDataRange().getValues(), row = 0;
    for (var j = 1; j < nd.length; j++) { if (mk_(nd[j][0]) === m) { row = j + 1; break; } }
    if (note) {
      if (row) ns.getRange(row, 2).setValue(note); else ns.appendRow([m, note]);
    } else if (row) {
      ns.deleteRow(row);
    }
  } finally {
    lock.releaseLock();
  }
}

function saveGoals(goalsJson) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var g = JSON.parse(goalsJson);
    var s = sh_('Targets', ['platform', 'audience %', 'reach %', 'engagement %']);
    var rows = PLAT.map(function (p) { return [NAMES[p], g[p].a, g[p].r, g[p].e]; });
    s.getRange(2, 1, rows.length, 4).setValues(rows);
  } finally {
    lock.releaseLock();
  }
}
