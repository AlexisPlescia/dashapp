// ══════════════════════════════════════════════════════
//  FinControl v3 — Apps Script Backend — FIX: Mes como Date
//  Planilla: base de datos app
// ══════════════════════════════════════════════════════
const SS_ID = '1xRXArDPXg8cF-wqolzpCYG3LQ3tIR4DgpSEQ3zrRJT0';

function doGet(e) {
  const ss = SpreadsheetApp.openById(SS_ID);
  const p  = e.parameter;
  const cb = p.callback;
  let result;

  try {
    switch (p.action) {
      case 'getAll':         result = getAll(ss);                                      break;
      case 'addGasto':       result = addGasto(ss, p);                                 break;
      case 'deleteGasto':    result = deleteGasto(ss, p.id);                           break;
      case 'setSueldo':      result = setSueldo(ss, p.mes, parseFloat(p.sueldo));      break;
      case 'setPresupuesto': result = setPresupuesto(ss, p.mes, p.rubro, parseFloat(p.monto)); break;
      case 'addDeuda':       result = addDeuda(ss, p);                                 break;
      case 'pagarDeuda':     result = pagarDeuda(ss, p.id, parseFloat(p.pago));        break;
      case 'deleteDeuda':    result = deleteDeuda(ss, p.id);                           break;
      default:               result = { error: 'Accion desconocida' };
    }
  } catch (err) {
    result = { error: err.message };
  }

  const json = JSON.stringify(result);
  if (cb) {
    return ContentService
      .createTextOutput(cb + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

// ── GET ALL ─────────────────────────────────────────
function getAll(ss) {
  return {
    gastos:      getGastos(ss),
    sueldos:     getSueldos(ss),
    presupuesto: getPresupuesto(ss),
    deudas:      getDeudas(ss)
  };
}

// ── HELPER: formatear cualquier valor de celda a string YYYY-MM ──
function toMesStr(val) {
  if (!val && val !== 0) return '';
  if (val instanceof Date) {
    // Google Sheets convierte "2026-03" a Date automáticamente
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM');
  }
  const s = String(val).trim();
  // Si tiene formato YYYY-MM-DD, recortamos a YYYY-MM
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s.slice(0, 7);
  // Si ya tiene formato YYYY-MM, lo devolvemos
  if (/^\d{4}-\d{2}$/.test(s)) return s;
  return s;
}

// ── HELPER: formatear cualquier valor de celda a string YYYY-MM-DD ──
function toFechaStr(val) {
  if (!val && val !== 0) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val).trim().slice(0, 10);
}

// ── GASTOS ──────────────────────────────────────────
function getGastos(ss) {
  const sheet = getSheet(ss, 'Gastos', ['ID','Mes','Fecha','Descripcion','Rubro','Tipo','Monto']);
  const rows  = sheet.getDataRange().getValues();
  const list  = [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;

    const mes   = toMesStr(r[1]);    // ← FIX: formatea correctamente aunque sea Date
    const fecha = toFechaStr(r[2]);  // ← FIX: igual para fecha

    list.push({
      id:    String(r[0]),
      mes:   mes,
      fecha: fecha,
      desc:  String(r[3] || ''),
      rubro: String(r[4] || ''),
      tipo:  String(r[5] || ''),
      monto: parseFloat(r[6]) || 0
    });
  }
  return list;
}

function addGasto(ss, p) {
  const sheet = getSheet(ss, 'Gastos', ['ID','Mes','Fecha','Descripcion','Rubro','Tipo','Monto']);
  const id    = Date.now().toString();
  // Guardar mes y fecha como texto plano para evitar conversión automática
  sheet.appendRow([id, p.mes, p.fecha, p.desc, p.rubro, p.tipo, parseFloat(p.monto)]);
  
  // Forzar formato texto en las celdas de Mes y Fecha recién agregadas
  const lastRow = sheet.getLastRow();
  sheet.getRange(lastRow, 2).setNumberFormat('@'); // Mes como texto
  sheet.getRange(lastRow, 3).setNumberFormat('@'); // Fecha como texto
  
  return { ok: true, id };
}

function deleteGasto(ss, id) {
  const sheet = ss.getSheetByName('Gastos');
  if (!sheet) return { ok: false };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: 'No encontrado' };
}

// ── SUELDOS ─────────────────────────────────────────
function getSueldos(ss) {
  const sheet = getSheet(ss, 'Sueldos', ['Mes','Sueldo']);
  const rows  = sheet.getDataRange().getValues();
  const obj   = {};
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    const mes = toMesStr(rows[i][0]); // ← FIX
    obj[mes]  = parseFloat(rows[i][1]) || 0;
  }
  return obj;
}

function setSueldo(ss, mes, sueldo) {
  const sheet = getSheet(ss, 'Sueldos', ['Mes','Sueldo']);
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (toMesStr(data[i][0]) === mes) { // ← FIX: comparar normalizados
      sheet.getRange(i + 1, 2).setValue(sueldo);
      return { ok: true };
    }
  }
  sheet.appendRow([mes, sueldo]);
  const lastRow = sheet.getLastRow();
  sheet.getRange(lastRow, 1).setNumberFormat('@'); // Mes como texto
  return { ok: true };
}

// ── PRESUPUESTO ─────────────────────────────────────
function getPresupuesto(ss) {
  const sheet = getSheet(ss, 'Presupuesto', ['Mes','Rubro','Previsto']);
  const rows  = sheet.getDataRange().getValues();
  const obj   = {};
  for (let i = 1; i < rows.length; i++) {
    const mes   = toMesStr(rows[i][0]); // ← FIX
    const rubro = String(rows[i][1] || '');
    const monto = parseFloat(rows[i][2]) || 0;
    if (!mes || !rubro) continue;
    if (!obj[mes]) obj[mes] = {};
    obj[mes][rubro] = monto;
  }
  return obj;
}

function setPresupuesto(ss, mes, rubro, monto) {
  const sheet = getSheet(ss, 'Presupuesto', ['Mes','Rubro','Previsto']);
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (toMesStr(data[i][0]) === mes && String(data[i][1]) === rubro) { // ← FIX
      sheet.getRange(i + 1, 3).setValue(monto);
      return { ok: true };
    }
  }
  sheet.appendRow([mes, rubro, monto]);
  const lastRow = sheet.getLastRow();
  sheet.getRange(lastRow, 1).setNumberFormat('@');
  return { ok: true };
}

// ── DEUDAS ──────────────────────────────────────────
function getDeudas(ss) {
  const sheet = getSheet(ss, 'Deudas', ['ID','Persona','Concepto','Total','Pagado','Fecha','Estado']);
  const rows  = sheet.getDataRange().getValues();
  const list  = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    list.push({
      id:      String(r[0]),
      persona: String(r[1] || ''),
      concepto:String(r[2] || ''),
      total:   parseFloat(r[3]) || 0,
      pagado:  parseFloat(r[4]) || 0,
      fecha:   toFechaStr(r[5]),
      estado:  String(r[6] || 'activa')
    });
  }
  return list;
}

function addDeuda(ss, p) {
  const sheet = getSheet(ss, 'Deudas', ['ID','Persona','Concepto','Total','Pagado','Fecha','Estado']);
  const id    = Date.now().toString();
  const fecha = new Date().toISOString().slice(0, 10);
  sheet.appendRow([id, p.persona, p.concepto, parseFloat(p.total), 0, fecha, 'activa']);
  return { ok: true, id };
}

function pagarDeuda(ss, id, pago) {
  const sheet = ss.getSheetByName('Deudas');
  if (!sheet) return { ok: false };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      const nuevoPagado = (parseFloat(data[i][4]) || 0) + pago;
      const total       = parseFloat(data[i][3]) || 0;
      sheet.getRange(i + 1, 5).setValue(nuevoPagado);
      if (nuevoPagado >= total) sheet.getRange(i + 1, 7).setValue('pagada');
      return { ok: true, pagado: nuevoPagado };
    }
  }
  return { ok: false, error: 'No encontrada' };
}

function deleteDeuda(ss, id) {
  const sheet = ss.getSheetByName('Deudas');
  if (!sheet) return { ok: false };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false };
}

// ── HELPER: obtener o crear hoja ─────────────────────
function getSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#1a237e')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

// ── TEST: función para debuggear desde el editor ─────
function testGetAll() {
  const ss   = SpreadsheetApp.openById(SS_ID);
  const data = getAll(ss);
  Logger.log('Gastos count: ' + data.gastos.length);
  Logger.log('Primer gasto: ' + JSON.stringify(data.gastos[0]));
  Logger.log('Sueldos: ' + JSON.stringify(data.sueldos));
}
