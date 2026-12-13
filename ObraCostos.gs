/**
 * COSTOS DE OBRA — Backend Google Sheets + Apps Script (JSONP)
 * ------------------------------------------------------------
 * 1) Pegá este código en Extensiones > Apps Script del Sheet de la obra.
 * 2) Ejecutá la función  setup  una vez (te pide permisos).
 * 3) Implementar > Nueva implementación > Aplicación web
 *      Ejecutar como: Yo   |   Quién tiene acceso: Cualquier usuario
 * 4) Copiá la URL /exec y pegala en Ajustes de la app.
 * Para otra obra: hacé una copia del Sheet (se copia el script) y repetí 2 a 4.
 */

const CFG_DEFAULT = { nombre: 'Mi obra', inicio: '2026-11-11', meses: 8 };
const RUBROS = [
  { k: 'alb', n: 'Albañilería' },
  { k: 'ele', n: 'Electricidad' },
  { k: 'pin', n: 'Pintura' },
  { k: 'cer', n: 'Cerámicos' },
  { k: 'plo', n: 'Plomería' }
];
const SH = { compras: 'Compras', serv: 'Servicios y honorarios', mo: 'Mano de obra', conf: 'Config', res: 'Resumen' };
const DIAS = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
const FMT_ARS = '"$" #,##0.00';
const FMT_USD = '"US$" #,##0.00';

// Columnas Mano de obra: A Fecha | B Día | C..L (cant, $) x5 | M Dólar oficial | N Dólar blue
//                        O Total $ | P Total US$ oficial | Q Total US$ blue | R Jornales | S Notas
const MO_COLS = 19;
// Columnas Compras: A ID | B Fecha | C Descripción | D Importe $ | E Importe US$ | F Dólar oficial
//                   G Dólar blue | H Total $ | I Total US$ oficial | J Total US$ blue
const CO_COLS = 10;
// Columnas Servicios y honorarios: A ID | B Fecha | C Categoría | D Detalle | E Importe $ | F Importe US$
//                   G Dólar oficial | H Dólar blue | I Total $ | J Total US$ oficial | K Total US$ blue
const SV_COLS = 11;

/* ===================== MENÚ ===================== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Obra')
    .addItem('Preparar hojas (setup)', 'setup')
    .addItem('Agregar un mes más de días', 'agregarMes')
    .addItem('Actualizar dólar en Config', 'probarDolar')
    .addToUi();
}

/* ===================== SETUP ===================== */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const conf = hoja_(SH.conf);
  if (conf.getLastRow() < 2) {
    conf.getRange(1, 1, 4, 2).setValues([
      ['Clave', 'Valor'],
      ['nombre', CFG_DEFAULT.nombre],
      ['inicio', CFG_DEFAULT.inicio],
      ['meses', CFG_DEFAULT.meses]
    ]);
    conf.getRange('B3').setNumberFormat('@');
  }
  const cfg = leerConfig_();

  // Compras
  const co = hoja_(SH.compras);
  if (co.getLastRow() < 1) {
    co.getRange(1, 1, 1, CO_COLS).setValues([[
      'ID', 'Fecha', 'Descripción', 'Importe $', 'Importe US$', 'Dólar oficial', 'Dólar blue',
      'Total $', 'Total US$ (oficial)', 'Total US$ (blue)'
    ]]);
    estiloEncabezado_(co, CO_COLS);
    co.getRange('B:B').setNumberFormat('dd/mm/yyyy');
    co.getRange('D:D').setNumberFormat(FMT_ARS);
    co.getRange('E:E').setNumberFormat(FMT_USD);
    co.getRange('F:G').setNumberFormat(FMT_ARS);
    co.getRange('H:H').setNumberFormat(FMT_ARS);
    co.getRange('I:J').setNumberFormat(FMT_USD);
    co.setColumnWidth(3, 320);
    co.hideColumns(1);
  }

  // Servicios y honorarios
  const sv = hoja_(SH.serv);
  if (sv.getLastRow() < 1) {
    sv.getRange(1, 1, 1, SV_COLS).setValues([[
      'ID', 'Fecha', 'Categoría', 'Detalle', 'Importe $', 'Importe US$', 'Dólar oficial', 'Dólar blue',
      'Total $', 'Total US$ (oficial)', 'Total US$ (blue)'
    ]]);
    estiloEncabezado_(sv, SV_COLS);
    sv.getRange('B:B').setNumberFormat('dd/mm/yyyy');
    sv.getRange('E:E').setNumberFormat(FMT_ARS);
    sv.getRange('F:F').setNumberFormat(FMT_USD);
    sv.getRange('G:I').setNumberFormat(FMT_ARS);
    sv.getRange('J:K').setNumberFormat(FMT_USD);
    sv.setColumnWidth(3, 200);
    sv.setColumnWidth(4, 300);
    sv.hideColumns(1);
  }

  // Mano de obra
  const mo = hoja_(SH.mo);
  if (mo.getLastRow() < 1) {
    const h = ['Fecha', 'Día'];
    RUBROS.forEach(r => h.push(r.n + ' (gente)', r.n + ' $'));
    h.push('Dólar oficial', 'Dólar blue', 'Total $', 'Total US$ (oficial)', 'Total US$ (blue)', 'Jornales', 'Notas');
    mo.getRange(1, 1, 1, MO_COLS).setValues([h]);
    estiloEncabezado_(mo, MO_COLS);
    mo.getRange('A:A').setNumberFormat('dd/mm/yyyy');
    [4, 6, 8, 10, 12, 13, 14, 15].forEach(c => mo.getRange(1, c, mo.getMaxRows()).setNumberFormat(FMT_ARS));
    [16, 17].forEach(c => mo.getRange(1, c, mo.getMaxRows()).setNumberFormat(FMT_USD));
    mo.getRange(1, 1, 1, MO_COLS).setNumberFormat('@');
  }
  if (mo.getLastRow() < 2) {
    const ini = aFecha_(cfg.inicio);
    const fin = new Date(ini); fin.setMonth(fin.getMonth() + Number(cfg.meses));
    agregarDias_(mo, ini, fin);
  }

  crearResumen_();
  SpreadsheetApp.getActive().toast('Hojas listas. Ahora implementá como aplicación web.', 'Obra', 6);
}

function agregarMes() {
  const mo = hoja_(SH.mo);
  const last = mo.getLastRow();
  if (last < 2) return setup();
  const ult = mo.getRange(last, 1).getValue();
  const ini = new Date(ult); ini.setDate(ini.getDate() + 1);
  const fin = new Date(ini); fin.setMonth(fin.getMonth() + 1);
  agregarDias_(mo, ini, fin);
  const cfg = leerConfig_();
  guardarConfig_({ meses: Number(cfg.meses) + 1 });
}

function agregarDias_(mo, ini, finExclusivo) {
  const filas = [];
  for (let d = new Date(ini); d < finExclusivo; d.setDate(d.getDate() + 1)) {
    filas.push([new Date(d), DIAS[d.getDay()]]);
  }
  if (!filas.length) return;
  const start = mo.getLastRow() + 1;
  mo.getRange(start, 1, filas.length, 2).setValues(filas);
  formulasMO_(mo, start, filas.length);
}

function formulasMO_(mo, start, n) {
  const f = [];
  for (let i = 0; i < n; i++) {
    f.push([
      '=RC4+RC6+RC8+RC10+RC12',
      '=IFERROR(RC15/RC13,0)',
      '=IFERROR(RC15/RC14,0)',
      '=RC3+RC5+RC7+RC9+RC11'
    ]);
  }
  mo.getRange(start, 15, n, 4).setFormulasR1C1(f);
}

function crearResumen_() {
  const ss = SpreadsheetApp.getActive();
  let r = ss.getSheetByName(SH.res);
  if (!r) r = ss.insertSheet(SH.res, 0);
  r.clear();
  const M = "'" + SH.mo + "'!";
  const V = "'" + SH.serv + "'!";
  const rows = [['Concepto', 'Total $', 'Total US$ (oficial)', 'Total US$ (blue)', 'Jornales']];
  rows.push(['Materiales', '=SUM(Compras!H2:H)', '=SUM(Compras!I2:I)', '=SUM(Compras!J2:J)', '']);
  rows.push(['Servicios y honorarios', '=SUM(' + V + 'I2:I)', '=SUM(' + V + 'J2:J)', '=SUM(' + V + 'K2:K)', '']);
  const colsPesos = ['D', 'F', 'H', 'J', 'L'];
  const colsCant = ['C', 'E', 'G', 'I', 'K'];
  RUBROS.forEach((ru, i) => {
    const c = colsPesos[i];
    rows.push([
      'Mano de obra: ' + ru.n,
      '=SUM(' + M + c + '2:' + c + ')',
      '=SUM(ARRAYFORMULA(IFERROR(' + M + c + '2:' + c + '/' + M + 'M2:M,0)))',
      '=SUM(ARRAYFORMULA(IFERROR(' + M + c + '2:' + c + '/' + M + 'N2:N,0)))',
      '=SUM(' + M + colsCant[i] + '2:' + colsCant[i] + ')'
    ]);
  });
  rows.push(['Mano de obra total', '=SUM(B4:B8)', '=SUM(C4:C8)', '=SUM(D4:D8)', '=SUM(E4:E8)']);
  rows.push(['COSTO TOTAL DE LA CASA', '=B2+B3+B9', '=C2+C3+C9', '=D2+D3+D9', '']);
  r.getRange(1, 1, rows.length, 5).setValues(rows);
  estiloEncabezado_(r, 5);
  r.getRange('B2:B10').setNumberFormat(FMT_ARS);
  r.getRange('C2:D10').setNumberFormat(FMT_USD);
  r.getRange('A10:E10').setFontWeight('bold').setBackground('#F2B705');
  r.setColumnWidth(1, 260);
  r.setColumnWidths(2, 4, 160);
}

/* ===================== API (JSONP) ===================== */
function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    const data = p.data ? JSON.parse(p.data) : {};
    out = { ok: true, result: ruta_(p.action || 'ping', data) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  const json = JSON.stringify(out);
  if (p.callback) {
    return ContentService.createTextOutput(p.callback + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function ruta_(action, d) {
  switch (action) {
    case 'ping': return { ok: true, obra: leerConfig_().nombre };
    case 'all': return { config: leerConfig_(), compras: leerCompras_(), servicios: leerServicios_(), mo: leerMO_(), dolar: getDolar_() };
    case 'dolar': return getDolar_();
    case 'saveCompra': return conLock_(() => guardarCompra_(d));
    case 'delCompra': return conLock_(() => borrarCompra_(d.id));
    case 'saveServicio': return conLock_(() => guardarServicio_(d));
    case 'delServicio': return conLock_(() => borrarServicio_(d.id));
    case 'saveDia': return conLock_(() => guardarDia_(d));
    case 'setConfig': return conLock_(() => guardarConfig_(d));
    default: throw new Error('Acción desconocida: ' + action);
  }
}

function conLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ===================== CONFIG ===================== */
function leerConfig_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.conf);
  const cfg = Object.assign({}, CFG_DEFAULT);
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(([k, v]) => {
    if (!k) return;
    if (v instanceof Date) v = iso_(v);
    cfg[k] = v;
  });
  cfg.meses = Number(cfg.meses) || CFG_DEFAULT.meses;
  return cfg;
}

function guardarConfig_(d) {
  const sh = hoja_(SH.conf);
  const vals = sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
  Object.keys(d || {}).forEach(k => {
    const i = vals.findIndex(r => r[0] === k);
    if (i >= 0) sh.getRange(i + 2, 2).setValue(d[k]);
    else { sh.appendRow([k, d[k]]); vals.push([k, d[k]]); }
  });
  return leerConfig_();
}

/* ===================== COMPRAS ===================== */
function leerCompras_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.compras);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues()
    .filter(r => r[0] !== '')
    .map(r => ({
      id: String(r[0]), fecha: r[1] instanceof Date ? iso_(r[1]) : String(r[1]),
      desc: String(r[2]), ars: num_(r[3]), usd: num_(r[4]), of: num_(r[5]), bl: num_(r[6])
    }));
}

function guardarCompra_(c) {
  if (!c || !c.id) throw new Error('Compra sin ID');
  const sh = hoja_(SH.compras);
  const fila = [c.id, aFecha_(c.fecha), c.desc || '', num_(c.ars), num_(c.usd), num_(c.of), num_(c.bl)];
  let row = buscarFila_(sh, 1, c.id);
  if (row < 0) row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 7).setValues([fila]);
  sh.getRange(row, 8, 1, 3).setFormulasR1C1([[
    '=RC4+RC5*RC6', '=IFERROR(RC5+RC4/RC6,0)', '=IFERROR(RC5+RC4/RC7,0)'
  ]]);
  return { id: c.id, row: row };
}

function borrarCompra_(id) {
  const sh = hoja_(SH.compras);
  const row = buscarFila_(sh, 1, id);
  if (row > 0) sh.deleteRow(row);
  return { id: id, borrado: row > 0 };
}

/* ===================== SERVICIOS Y HONORARIOS ===================== */
function leerServicios_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.serv);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues()
    .filter(r => r[0] !== '')
    .map(r => ({
      id: String(r[0]), fecha: r[1] instanceof Date ? iso_(r[1]) : String(r[1]),
      cat: String(r[2]), desc: String(r[3]), ars: num_(r[4]), usd: num_(r[5]), of: num_(r[6]), bl: num_(r[7])
    }));
}

function guardarServicio_(c) {
  if (!c || !c.id) throw new Error('Gasto sin ID');
  const sh = hoja_(SH.serv);
  const fila = [c.id, aFecha_(c.fecha), c.cat || 'Otros', c.desc || '', num_(c.ars), num_(c.usd), num_(c.of), num_(c.bl)];
  let row = buscarFila_(sh, 1, c.id);
  if (row < 0) row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 8).setValues([fila]);
  sh.getRange(row, 9, 1, 3).setFormulasR1C1([[
    '=RC5+RC6*RC7', '=IFERROR(RC6+RC5/RC7,0)', '=IFERROR(RC6+RC5/RC8,0)'
  ]]);
  return { id: c.id, row: row };
}

function borrarServicio_(id) {
  const sh = hoja_(SH.serv);
  const row = buscarFila_(sh, 1, id);
  if (row > 0) sh.deleteRow(row);
  return { id: id, borrado: row > 0 };
}

/* ===================== MANO DE OBRA ===================== */
function leerMO_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.mo);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, MO_COLS).getValues().forEach(r => {
    if (!(r[0] instanceof Date)) return;
    const dia = { r: {}, of: num_(r[12]), bl: num_(r[13]), notas: String(r[18] || '') };
    let hay = !!dia.notas;
    RUBROS.forEach((ru, i) => {
      const c = num_(r[2 + i * 2]), p = num_(r[3 + i * 2]);
      if (c || p) { dia.r[ru.k] = [c, p]; hay = true; }
    });
    if (hay) out[iso_(r[0])] = dia;
  });
  return out;
}

function guardarDia_(d) {
  if (!d || !d.fecha) throw new Error('Día sin fecha');
  const sh = hoja_(SH.mo);
  let row = -1;
  if (sh.getLastRow() >= 2) {
    const fechas = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    const i = fechas.findIndex(f => f[0] instanceof Date && iso_(f[0]) === d.fecha);
    if (i >= 0) row = i + 2;
  }
  const nueva = row < 0;
  if (nueva) {
    row = sh.getLastRow() + 1;
    const f = aFecha_(d.fecha);
    sh.getRange(row, 1, 1, 2).setValues([[f, DIAS[f.getDay()]]]);
    formulasMO_(sh, row, 1);
  }
  const vals = [];
  RUBROS.forEach(ru => {
    const v = (d.r && d.r[ru.k]) || [0, 0];
    vals.push(num_(v[0]) || '', num_(v[1]) || '');
  });
  sh.getRange(row, 3, 1, 10).setValues([vals]);
  sh.getRange(row, 13, 1, 2).setValues([[num_(d.of) || '', num_(d.bl) || '']]);
  sh.getRange(row, 19).setValue(d.notas || '');
  if (nueva && sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, MO_COLS).sort(1);
  return { fecha: d.fecha };
}

/* ===================== DÓLAR ===================== */
function getDolar_() {
  const cache = CacheService.getScriptCache();
  const enCache = cache.get('dolar');
  if (enCache) return JSON.parse(enCache);
  const props = PropertiesService.getScriptProperties();
  try {
    const res = UrlFetchApp.fetch('https://dolarapi.com/v1/dolares', { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
    const arr = JSON.parse(res.getContentText());
    const of = arr.find(x => x.casa === 'oficial');
    const bl = arr.find(x => x.casa === 'blue');
    if (!of || !bl) throw new Error('Respuesta sin oficial/blue');
    const d = {
      oficial: Number(of.venta), blue: Number(bl.venta),
      actualizado: bl.fechaActualizacion || new Date().toISOString(), fuente: 'dolarapi.com'
    };
    props.setProperty('ultimoDolar', JSON.stringify(d));
    cache.put('dolar', JSON.stringify(d), 1800);
    return d;
  } catch (err) {
    const ult = props.getProperty('ultimoDolar');
    if (ult) { const d = JSON.parse(ult); d.viejo = true; return d; }
    return null;
  }
}

function probarDolar() {
  CacheService.getScriptCache().remove('dolar');
  const d = getDolar_();
  if (!d) return SpreadsheetApp.getActive().toast('No se pudo traer la cotización', 'Obra', 6);
  guardarConfig_({ dolar_oficial: d.oficial, dolar_blue: d.blue, dolar_fecha: d.actualizado });
  SpreadsheetApp.getActive().toast('Oficial $' + d.oficial + '  |  Blue $' + d.blue, 'Dólar', 6);
}

/* ===================== UTILIDADES ===================== */
function hoja_(nombre) {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(nombre) || ss.insertSheet(nombre);
}
function estiloEncabezado_(sh, n) {
  sh.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#1F4E4A').setFontColor('#FFFFFF').setWrap(true);
  sh.setFrozenRows(1);
}
function buscarFila_(sh, col, valor) {
  if (sh.getLastRow() < 2) return -1;
  const v = sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues();
  const i = v.findIndex(r => String(r[0]) === String(valor));
  return i < 0 ? -1 : i + 2;
}
function num_(v) {
  if (v === '' || v === null || v === undefined) return 0;
  const n = Number(v);
  return isFinite(n) ? n : 0;
}
function iso_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function aFecha_(s) {
  if (s instanceof Date) return s;
  const p = String(s).split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]);
}
