/***********************************************************
 * FAZ CRM - Backend v1
 * Google Apps Script web app. Sheet-as-database, token auth.
 * Tabs: Proyectos, Draws, Gastos, PagosCuadrilla, Documentos
 * Patron replicado del Gap Crm / Costa Pacifica.
 *
 * DESPLIEGUE:
 * 1. Crear el proyecto en script.google.com (standalone o bound
 *    a la hoja "Faz Crm") y pegar este codigo.
 * 2. En Project Settings > Script Properties agregar:
 *      FAZ_API_TOKEN = <el token del CFG del frontend>
 *    (o ejecutar setupToken() y copiar el token generado al
 *     frontend — deben coincidir).
 * 3. Deploy > Web app: Execute as = Me, Access = Anyone.
 ***********************************************************/

var SPREADSHEET_ID = '15alexGZGAWZIdgP-ffCJT0Prbx3X9y9EGUMIJqQUsMw';
var TOKEN_PROP = 'FAZ_API_TOKEN';

var TABS = {
  proyectos:      { sheet: 'Proyectos',      prefix: 'P' },
  draws:          { sheet: 'Draws',          prefix: 'D' },
  gastos:         { sheet: 'Gastos',         prefix: 'G' },
  pagoscuadrilla: { sheet: 'PagosCuadrilla', prefix: 'PC' },
  documentos:     { sheet: 'Documentos',     prefix: 'DOC' }
};

function getToken() {
  return PropertiesService.getScriptProperties().getProperty(TOKEN_PROP) || '';
}

function checkAuth(token) {
  var expected = getToken();
  return expected !== '' && token === expected;
}

function sheetFor(tab) {
  var cfg = TABS[tab];
  if (!cfg) throw new Error('Tab desconocida: ' + tab);
  var sh = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(cfg.sheet);
  if (!sh) throw new Error('Hoja no encontrada: ' + cfg.sheet);
  return { sh: sh, cfg: cfg };
}

function headersOf(sh) {
  var lastCol = sh.getLastColumn();
  if (lastCol < 1) return [];
  return sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h).trim(); });
}

function rowsAsObjects(tab) {
  var s = sheetFor(tab);
  var sh = s.sh;
  var headers = headersOf(sh);
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  var vals = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var obj = { _row: i + 2 };
    var empty = true;
    for (var j = 0; j < headers.length; j++) {
      var v = vals[i][j];
      if (v instanceof Date) v = Utilities.formatDate(v, sh.getParent().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
      obj[headers[j]] = v;
      if (v !== '' && v !== null) empty = false;
    }
    if (!empty) out.push(obj);
  }
  return out;
}

function nextId(tab) {
  var s = sheetFor(tab);
  var sh = s.sh;
  var lastRow = sh.getLastRow();
  var max = 0;
  if (lastRow >= 2) {
    var ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      var m = String(ids[i][0]).match(/-(\d+)$/);
      if (m) max = Math.max(max, parseInt(m[1], 10));
    }
  }
  return s.cfg.prefix + '-' + (max + 1);
}

function createRecord(tab, record) {
  var s = sheetFor(tab);
  var sh = s.sh;
  var headers = headersOf(sh);
  var id = nextId(tab);
  var row = headers.map(function(h) {
    if (h === 'id') return id;
    var v = record[h];
    return (v === undefined || v === null) ? '' : v;
  });
  sh.appendRow(row);
  return id;
}

function findRowById(tab, id) {
  var s = sheetFor(tab);
  var sh = s.sh;
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return -1;
  var ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function updateRecord(tab, id, fields) {
  var s = sheetFor(tab);
  var sh = s.sh;
  var rowNum = findRowById(tab, id);
  if (rowNum < 0) throw new Error('No existe id ' + id + ' en ' + tab);
  var headers = headersOf(sh);
  delete fields.id;
  delete fields._row;
  for (var k in fields) {
    var col = headers.indexOf(k);
    if (col >= 0) sh.getRange(rowNum, col + 1).setValue(fields[k]);
  }
  return true;
}

function deleteRecord(tab, id) {
  var s = sheetFor(tab);
  var sh = s.sh;
  var rowNum = findRowById(tab, id);
  if (rowNum < 0) throw new Error('No existe id ' + id + ' en ' + tab);
  sh.deleteRow(rowNum);
  return true;
}

function handle(action, p) {
  switch (action) {
    case 'ping': return { ok: true, time: new Date().toISOString() };
    case 'list': return { ok: true, rows: rowsAsObjects(p.tab) };
    case 'get': {
      var rows = rowsAsObjects(p.tab).filter(function(r){ return String(r.id) === String(p.id); });
      return { ok: true, row: rows.length ? rows[0] : null };
    }
    case 'create': return { ok: true, id: createRecord(p.tab, p.record || {}) };
    case 'update': return { ok: true, updated: updateRecord(p.tab, p.id, p.fields || {}) };
    case 'delete': return { ok: true, deleted: deleteRecord(p.tab, p.id) };
    case 'tabs': return { ok: true, tabs: Object.keys(TABS) };
    default: throw new Error('Acción desconocida: ' + action);
  }
}

function respond(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (!checkAuth(p.token)) return respond({ ok: false, error: 'No autorizado' });
    var action = p.action || 'ping';
    var params = {};
    for (var k in p) { if (k !== 'action' && k !== 'token') params[k] = p[k]; }
    if (params.record) { try { params.record = JSON.parse(params.record); } catch (err) {} }
    if (params.fields) { try { params.fields = JSON.parse(params.fields); } catch (err) {} }
    return respond(handle(action, params));
  } catch (err) {
    return respond({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    var body = {};
    try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
    catch (err) { body = (e && e.parameter) || {}; }
    if (!checkAuth(body.token)) return respond({ ok: false, error: 'No autorizado' });
    return respond(handle(body.action || 'ping', body));
  } catch (err) {
    return respond({ ok: false, error: String(err && err.message || err) });
  }
}

/** Genera un token nuevo y lo guarda en Script Properties.
 * Ejecutar una vez desde el editor si no se configuro a mano;
 * el token del Log debe copiarse al CFG del frontend. */
function setupToken() {
  var chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  var t = '';
  for (var i = 0; i < 48; i++) t += chars.charAt(Math.floor(Math.random() * chars.length));
  PropertiesService.getScriptProperties().setProperty(TOKEN_PROP, t);
  Logger.log('TOKEN: ' + t);
}
