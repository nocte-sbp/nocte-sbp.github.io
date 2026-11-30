/**
 * Nocte: registro de ventas en Google Sheets.
 * Se despliega como aplicación web ligada a la planilla "Nocte - Registro de ventas".
 * Cada disco tiene su pestaña, que se crea sola la primera vez que llega un dato de ese local.
 */
var KEY = 'nocte-sheets-2026';
var HEAD = ['Fecha y hora', 'Código QR', 'Cliente', 'Correo del cliente', 'Detalle del pedido', 'Unidades', 'Importe (CLP)', 'Medio de pago', 'Estado', 'Entregado por', 'Fecha de entrega'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var p = JSON.parse(e.postData.contents);
    if (p.key !== KEY) return out('clave');
    var ss = SpreadsheetApp.openById('1akW4UnwSajmJPfCqiQilvWwJgri3QbXIFk0C6ByZzqo');
    if (p.action === 'club') { tab(ss, p.club); return out('ok'); }
    if (p.action === 'sale') {
      var sh = tab(ss, p.club), r = p.row;
      r[0] = r[0] ? new Date(r[0]) : '';
      r[10] = r[10] ? new Date(r[10]) : '';
      var at = find(sh, r[1]);
      if (at) sh.getRange(at, 1, 1, HEAD.length).setValues([r]);
      else sh.getRange(sh.getLastRow() + 1, 1, 1, HEAD.length).setValues([r]);
      return out('ok');
    }
    if (p.action === 'drop') {
      ss.getSheets().forEach(function (sh) { var at = find(sh, p.code); if (at) sh.deleteRow(at); });
      return out('ok');
    }
    return out('accion');
  } finally { lock.releaseLock(); }
}

function out(t) { return ContentService.createTextOutput(t); }

function find(sh, code) {
  if (sh.getName() === 'Resumen' || sh.getLastRow() < 2) return 0;
  var v = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]) === code) return i + 2;
  return 0;
}

function tab(ss, name) {
  name = String(name).replace(/[\[\]\*\?:\/\\]/g, '').slice(0, 90) || 'Disco';
  var sh = ss.getSheetByName(name);
  if (sh) return sh;
  var model = ss.getSheets().filter(function (s) { return s.getName() !== 'Resumen'; })[0];
  sh = model ? model.copyTo(ss).setName(name) : ss.insertSheet(name);
  if (model && sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  ss.setActiveSheet(sh); ss.moveActiveSheet(ss.getSheets().length);
  var res = ss.getSheetByName('Resumen');
  if (res) {
    var row = res.getLastRow(); // la fila Total pasa a ser la siguiente al nuevo disco
    res.insertRowBefore(row);
    var n = "'" + name.replace(/'/g, "''") + "'!";
    res.getRange(row, 1).setValue(name);
    res.getRange(row, 2).setFormula('=COUNTIFS(' + n + 'B2:B;"<>";' + n + 'I2:I;"<>Anulado")'); // con ; porque la planilla usa configuración regional es_ES
    res.getRange(row, 3).setFormula('=SUMIFS(' + n + 'F2:F;' + n + 'I2:I;"<>Anulado")');
    res.getRange(row, 4).setFormula('=SUMIFS(' + n + 'G2:G;' + n + 'I2:I;"<>Anulado")');
    res.getRange(row, 5).setFormula('=COUNTIF(' + n + 'I2:I;"Entregado")');
    res.getRange(row, 1, 1, 5).setFontWeight('normal').setBackground(null);
    ['B', 'C', 'D', 'E'].forEach(function (c) { res.getRange(row + 1, c.charCodeAt(0) - 64).setFormula('=SUM(' + c + '4:' + c + row + ')'); });
  }
  return sh;
}
