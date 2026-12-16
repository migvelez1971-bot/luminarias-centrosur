// Registro de actividades — puente entre la app, Google Sheets y Google Drive (v8: con historial, 2 fotos y novedad de cierre)
// Hoja: Luminarias_CENTROSUR (pestañas: datos activos, Config, Historial, Resumen) · Fotos: carpeta «Fotos_Luminarias_CENTROSUR» en Drive
const SHEET_ID = '14RW1abDSfvjWIZz2HAgL5fXmhmm8iqsg4PXVQb94qEo';
const CLAVE = 'Migvelez2026';   // clave de acceso de los grupos (puede cambiarla aquí)
const CARPETA = 'Fotos_Luminarias_CENTROSUR';
const COLS = ['id','t','cat','poste','lat','lon','utm','falla','mant','tipo','grupo','obs','actualizado','foto','fotoid','plan','cierre'];   // plan = fecha de la jornada (yyyy-MM-dd) en que se marcó la actividad
const IFOTO = COLS.indexOf('foto');
const IFID = COLS.indexOf('fotoid');
const AUX = ['Config', 'Historial', 'Resumen', 'Agencias', 'Grupos'];
const TZ = 'America/Guayaquil';
// Historial: una fila por actividad, que NUNCA se borra (aunque se elimine de la lista activa)
const HCOLS = ['id','categoria','poste','lat','lon','utm','falla_actividad','tipo_luminaria','grupo','observacion','estado','fecha_creacion','fecha_ejecucion','fecha_baja','mes_creacion','mes_ejecucion','foto_tomada','actualizado','novedad_cierre'];
const H = {};
HCOLS.forEach(function (c, i) { H[c] = i; });
const RES_FILA = 18;     // primera fila de las tablas por mes y por grupo
const RES_MAX = 300;     // filas reservadas para esas tablas

function sh_() {
  const s = SpreadsheetApp.openById(SHEET_ID).getSheets().filter(function (h) { return AUX.indexOf(h.getName()) < 0; })[0];
  const head = s.getLastColumn() >= COLS.length ? s.getRange(1, 1, 1, COLS.length).getValues()[0] : [];
  if (head.join('|') !== COLS.join('|')) {
    s.getRange('A:D').setNumberFormat('@');
    s.getRange('G:G').setNumberFormat('@');
    s.getRange('K:Q').setNumberFormat('@');
    s.getRange('B:B').setNumberFormat('0');
    s.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}

// Escribe una fila de la lista activa forzando texto en las columnas de texto (lat, lon y t quedan numéricos)
function activaEscribir_(s, fila, line) {
  s.getRange(fila, 1, 1, 1).setNumberFormat('@');
  s.getRange(fila, 3, 1, 2).setNumberFormat('@');
  s.getRange(fila, 7, 1, COLS.length - 6).setNumberFormat('@');
  s.getRange(fila, 1, 1, COLS.length).setValues([line]);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function readAll_(s) {
  const n = s.getLastRow();
  if (n < 2) return [];
  const v = s.getRange(2, 1, n - 1, COLS.length).getValues();
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    const o = {};
    COLS.forEach(function (c, i) { o[c] = r[i]; });
    o.id = String(o.id); o.poste = String(o.poste); o.grupo = String(o.grupo); o.obs = String(o.obs);
    o.utm = String(o.utm); o.t = Number(o.t); o.lat = Number(o.lat); o.lon = Number(o.lon);
    o.actualizado = normFecha_(o.actualizado) || String(o.actualizado);
    o.foto = String(o.foto || ''); o.fotoid = String(o.fotoid || '');
    o.plan = normDia_(o.plan);
    o.cierre = String(o.cierre || '');
    return o;
  });
}


// ---- Configuración compartida (p. ej. la coordenada de la agencia de partida) en la hoja «Config»
function cfgSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let c = ss.getSheetByName('Config');
  if (!c) {
    c = ss.insertSheet('Config', ss.getNumSheets());
    c.getRange('A:B').setNumberFormat('@');
    c.getRange(1, 1, 1, 2).setValues([['clave', 'valor']]).setFontWeight('bold');
  }
  return c;
}

function cfgRead_() {
  const c = cfgSheet_(), n = c.getLastRow(), o = {};
  if (n >= 2) {
    c.getRange(2, 1, n - 1, 2).getValues().forEach(function (r) {
      if (r[0] === '') return;
      try { o[String(r[0])] = JSON.parse(r[1]); } catch (e) { o[String(r[0])] = r[1]; }
    });
  }
  return o;
}

function cfgWrite_(k, v) {
  const c = cfgSheet_(), n = c.getLastRow(), val = JSON.stringify(v);
  let row = 0;
  if (n >= 2) {
    const ks = c.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < ks.length; i++) { if (String(ks[i][0]) === k) { row = i + 2; break; } }
  }
  if (row) c.getRange(row, 2).setValue(val); else c.appendRow([k, val]);
}

// Carpeta de fotos en Drive (se crea la primera vez)
function carpeta_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('CARPETA_ID');
  if (id) {
    try {
      const f = DriveApp.getFolderById(id);
      if (!f.isTrashed()) return f;
    } catch (e) { /* se vuelve a buscar o crear */ }
  }
  const it = DriveApp.getFoldersByName(CARPETA);
  const f = it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA);
  props.setProperty('CARPETA_ID', f.getId());
  return f;
}

// Ids de fotos de un registro (hasta 2, separados por coma)
function idsFoto_(v) {
  return String(v || '').split(',').map(function (x) { return x.trim(); }).filter(function (x) { return x; });
}

// Borra la foto de forma definitiva (libera espacio de inmediato); si no puede, la envía a la papelera
function borrarArchivo_(id) {
  try {
    const r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(id), {
      method: 'delete',
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    const c = r.getResponseCode();
    if (c === 204 || c === 200 || c === 404) return;
  } catch (e) { /* se usa el respaldo */ }
  DriveApp.getFileById(id).setTrashed(true);
}

// Ejecutar UNA VEZ desde el editor para conceder los permisos de Drive
function autorizar() {
  sh_();
  carpeta_();
  UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/about?fields=user', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  Logger.log('Permisos concedidos. Carpeta de fotos: ' + carpeta_().getName());
}


// ---- Historial de actividades (hoja «Historial») y resumen (hoja «Resumen») ----
function fmt_(ms) { return Utilities.formatDate(new Date(ms), TZ, 'yyyy-MM-dd HH:mm:ss'); }

// ---- Fechas: Google Sheets a veces convierte el texto «2026-11-29 10:43:39» en una fecha real o en texto largo de JavaScript.
// normFecha_ devuelve siempre 'yyyy-MM-dd HH:mm:ss' (hora local) sin importar cómo llegó el dato.
const MESES_EN = { Jan: 1, Feb: 2, Mar: 3, Apr: 4, May: 5, Jun: 6, Jul: 7, Aug: 8, Sep: 9, Oct: 10, Nov: 11, Dec: 12 };
function pad2_(n) { return (n < 10 ? '0' : '') + n; }
function normFecha_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return '';
    return Utilities.formatDate(v, SpreadsheetApp.openById(SHEET_ID).getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  }
  const s = String(v).trim();
  let m = /^(\d{4})-(\d{2})-(\d{2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?/.exec(s);
  if (m) return m[1] + '-' + m[2] + '-' + m[3] + ' ' + pad2_(Number(m[4])) + ':' + m[5] + ':' + (m[6] || '00');
  m = /^[A-Za-z]{3} ([A-Za-z]{3}) (\d{1,2}) (\d{4}) (\d{2}):(\d{2}):(\d{2})/.exec(s);
  if (m && MESES_EN[m[1]]) return m[3] + '-' + pad2_(MESES_EN[m[1]]) + '-' + pad2_(Number(m[2])) + ' ' + m[4] + ':' + m[5] + ':' + m[6];
  return '';
}
function mesDe_(f) { return f ? String(f).slice(0, 7) : ''; }
// Día de la jornada: siempre 'yyyy-MM-dd' (vacío si no hay marca)
function normDia_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (!(v instanceof Date)) {
    const s = String(v).trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  }
  const f = normFecha_(v);
  return f ? f.slice(0, 10) : '';
}

function histSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let h = ss.getSheetByName('Historial');
  if (h) {   // hoja ya existente: agrega la columna «novedad_cierre» si falta
    const hd = h.getLastColumn() >= HCOLS.length ? h.getRange(1, 1, 1, HCOLS.length).getValues()[0] : [];
    if (hd.join('|') !== HCOLS.join('|')) {
      h.getRange(1, HCOLS.length, h.getMaxRows(), 1).setNumberFormat('@');
      h.getRange(1, 1, 1, HCOLS.length).setValues([HCOLS]).setFontWeight('bold');
    }
    return h;
  }
  h = ss.insertSheet('Historial', ss.getNumSheets());
  h.getRange('A:C').setNumberFormat('@');
  h.getRange('F:S').setNumberFormat('@');
  h.getRange(1, 1, 1, HCOLS.length).setValues([HCOLS]).setFontWeight('bold');
  h.setFrozenRows(1);
  histRelleno_(h);
  return h;
}

// Arma la fila del historial a partir de un registro activo
function histLinea_(r, prev, ahora) {
  const L = prev ? prev.slice() : HCOLS.map(function () { return ''; });
  L[H.fecha_creacion] = normFecha_(L[H.fecha_creacion]);
  L[H.fecha_ejecucion] = normFecha_(L[H.fecha_ejecucion]);
  const cat = r.cat || 'luminaria';
  L[H.id] = String(r.id);
  L[H.categoria] = String(cat);
  L[H.poste] = String(r.poste === undefined || r.poste === null ? '' : r.poste);
  L[H.lat] = r.lat; L[H.lon] = r.lon;
  L[H.utm] = String(r.utm || '');
  L[H.falla_actividad] = String(r.falla || '');
  L[H.tipo_luminaria] = cat === 'luminaria' ? String(r.tipo || '') : '';
  L[H.grupo] = String(r.grupo || '');
  L[H.observacion] = String(r.obs || '');
  if (!L[H.fecha_creacion]) {
    const t = Number(r.t);
    L[H.fecha_creacion] = (isFinite(t) && t > 0) ? fmt_(t) : ahora;
  }
  if (String(r.mant) === 'Ejecutado') {
    if (!L[H.fecha_ejecucion]) L[H.fecha_ejecucion] = ahora;
    L[H.estado] = 'Ejecutada';
    const cierre = String(r.cierre || '').trim();
    if (cierre) L[H.novedad_cierre] = cierre;   // si la app no la envía (versión antigua) se conserva la anterior
  } else {
    L[H.fecha_ejecucion] = '';
    L[H.estado] = 'Pendiente';
    L[H.novedad_cierre] = '';
  }
  L[H.fecha_baja] = '';   // si vuelve a la lista activa, deja de estar dado de baja
  L[H.mes_creacion] = mesDe_(L[H.fecha_creacion]);
  L[H.mes_ejecucion] = mesDe_(L[H.fecha_ejecucion]);
  if (!L[H.foto_tomada]) L[H.foto_tomada] = (r.fotoid || r.foto) ? 'Sí' : 'No';
  L[H.actualizado] = ahora;
  return L;
}

// Primera vez: copia al historial los registros que hoy están en la lista activa
function histRelleno_(h) {
  const filas = readAll_(sh_());
  if (!filas.length) return;
  const L = filas.map(function (o) { return histLinea_(o, null, o.actualizado || fmt_(Date.now())); });
  h.getRange(2, 1, L.length, 3).setNumberFormat('@');
  h.getRange(2, 6, L.length, HCOLS.length - 5).setNumberFormat('@');
  h.getRange(2, 1, L.length, HCOLS.length).setValues(L);
}

// Escribe una fila del historial forzando formato de texto (appendRow convierte las fechas en fechas reales)
function histEscribir_(h, fila, L) {
  h.getRange(fila, 1, 1, 3).setNumberFormat('@');
  h.getRange(fila, 6, 1, HCOLS.length - 5).setNumberFormat('@');
  h.getRange(fila, 1, 1, HCOLS.length).setValues([L]);
}

function histGuardar_(h, hidx, r, ahora) {
  const hr = hidx[String(r.id)];
  const prev = hr ? h.getRange(hr, 1, 1, HCOLS.length).getValues()[0] : null;
  const L = histLinea_(r, prev, ahora);
  if (hr) {
    histEscribir_(h, hr, L);
  } else {
    const fila = h.getLastRow() + 1;
    histEscribir_(h, fila, L);
    hidx[String(r.id)] = fila;
  }
}

function histFoto_(h, hidx, id) {
  const hr = hidx[String(id)];
  if (hr) h.getRange(hr, H.foto_tomada + 1).setValue('Sí');
}

// Baja = el registro sale de la lista activa; el historial lo conserva
function histBaja_(h, hidx, id, filaActiva, ahora) {
  const hr = hidx[String(id)];
  let L;
  if (hr) {
    L = h.getRange(hr, 1, 1, HCOLS.length).getValues()[0];
    L[H.fecha_creacion] = normFecha_(L[H.fecha_creacion]);
    L[H.fecha_ejecucion] = normFecha_(L[H.fecha_ejecucion]);
    L[H.mes_creacion] = mesDe_(L[H.fecha_creacion]);
    L[H.mes_ejecucion] = mesDe_(L[H.fecha_ejecucion]);
  } else {
    const o = {};
    COLS.forEach(function (c, i) { o[c] = filaActiva[i]; });
    L = histLinea_(o, null, ahora);
  }
  L[H.fecha_baja] = ahora;
  if (L[H.estado] === 'Pendiente') L[H.estado] = 'Eliminada sin ejecutar';
  L[H.actualizado] = ahora;
  if (hr) {
    histEscribir_(h, hr, L);
  } else {
    const fila = h.getLastRow() + 1;
    histEscribir_(h, fila, L);
    hidx[String(id)] = fila;
  }
}

function rg_(col) { return 'Historial!$' + col + '$2:$' + col + '$50000'; }

function resumenSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let r = ss.getSheetByName('Resumen');
  if (r) return r;
  r = ss.insertSheet('Resumen', ss.getNumSheets());
  r.getRange(1, 1).setValue('Resumen de actividades (se actualiza solo desde la hoja Historial)').setFontWeight('bold');
  r.getRange(3, 1, 1, 2).setValues([['Indicador', 'Cantidad']]).setFontWeight('bold');
  r.getRange(4, 1, 5, 1).setValues([['Total registradas'], ['Pendientes'], ['Ejecutadas'], ['Eliminadas sin ejecutar'], ['% ejecutadas sobre el total']]);
  r.getRange(4, 2, 5, 1).setFormulas([
    ['=COUNTA(' + rg_('A') + ')'],
    ['=COUNTIFS(' + rg_('K') + ',"Pendiente")'],
    ['=COUNTIFS(' + rg_('K') + ',"Ejecutada")'],
    ['=COUNTIFS(' + rg_('K') + ',"Eliminada sin ejecutar")'],
    ['=IF(B4=0,0,B6/B4)']
  ]);
  r.getRange('B8').setNumberFormat('0.0%');
  r.getRange(10, 1).setValue('Por categoría').setFontWeight('bold');
  r.getRange(11, 1, 1, 5).setValues([['Categoría', 'Total', 'Pendientes', 'Ejecutadas', 'Eliminadas sin ejecutar']]).setFontWeight('bold');
  resumenCategorias_(r);
  r.getRange(16, 1).setValue('Por mes').setFontWeight('bold');
  r.getRange(17, 1, 1, 3).setValues([['Mes', 'Registradas', 'Ejecutadas']]).setFontWeight('bold');
  r.getRange(16, 6).setValue('Por grupo operativo').setFontWeight('bold');
  r.getRange(17, 6, 1, 4).setValues([['Grupo', 'Total asignadas', 'Pendientes', 'Ejecutadas']]).setFontWeight('bold');
  return r;
}


// Tabla «Por categoría» (se reescribe en cada actualización para que las hojas ya creadas reciban las categorías nuevas)
function resumenCategorias_(r) {
  const cats = ['luminaria', 'redes', 'comercial', 'incidente'];
  r.getRange(12, 1, cats.length, 1).setValues(cats.map(function (c) { return [c]; }));
  r.getRange(12, 2, cats.length, 4).setFormulas(cats.map(function (c, i) {
    const f = 12 + i;
    return [
      '=COUNTIFS(' + rg_('B') + ',$A' + f + ')',
      '=COUNTIFS(' + rg_('B') + ',$A' + f + ',' + rg_('K') + ',"Pendiente")',
      '=COUNTIFS(' + rg_('B') + ',$A' + f + ',' + rg_('K') + ',"Ejecutada")',
      '=COUNTIFS(' + rg_('B') + ',$A' + f + ',' + rg_('K') + ',"Eliminada sin ejecutar")'
    ];
  }));
}

// Vuelve a escribir las etiquetas de las tablas por mes y por grupo (las cifras son fórmulas)
function resumenActualizar_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const h = ss.getSheetByName('Historial');
  const r = resumenSheet_();
  resumenCategorias_(r);
  const n = h.getLastRow();
  const meses = {}, grupos = {};
  if (n > 1) {
    h.getRange(2, 1, n - 1, HCOLS.length).getValues().forEach(function (f) {
      [mesDe_(normFecha_(f[H.fecha_creacion])), mesDe_(normFecha_(f[H.fecha_ejecucion]))].forEach(function (m) { if (m) meses[m] = 1; });
      const g = String(f[H.grupo] || '').trim();
      if (g) grupos[g] = 1;
    });
  }
  const M = Object.keys(meses).sort(), G = Object.keys(grupos).sort();
  r.getRange(RES_FILA, 1, RES_MAX, 3).clearContent();
  r.getRange(RES_FILA, 6, RES_MAX, 4).clearContent();
  r.getRange('A' + RES_FILA + ':A' + (RES_FILA + RES_MAX)).setNumberFormat('@');
  r.getRange('F' + RES_FILA + ':F' + (RES_FILA + RES_MAX)).setNumberFormat('@');
  if (M.length) {
    r.getRange(RES_FILA, 1, M.length, 1).setValues(M.map(function (m) { return [m]; }));
    r.getRange(RES_FILA, 2, M.length, 2).setFormulas(M.map(function (m, i) {
      const f = RES_FILA + i;
      return ['=SUMPRODUCT(--(' + rg_('O') + '=$A' + f + '))', '=SUMPRODUCT(--(' + rg_('P') + '=$A' + f + '))'];
    }));
  }
  if (G.length) {
    r.getRange(RES_FILA, 6, G.length, 1).setValues(G.map(function (g) { return [g]; }));
    r.getRange(RES_FILA, 7, G.length, 3).setFormulas(G.map(function (g, i) {
      const f = RES_FILA + i;
      return [
        '=SUMPRODUCT(--(' + rg_('I') + '=$F' + f + '))',
        '=SUMPRODUCT((' + rg_('I') + '=$F' + f + ')*(' + rg_('K') + '="Pendiente"))',
        '=SUMPRODUCT((' + rg_('I') + '=$F' + f + ')*(' + rg_('K') + '="Ejecutada"))'
      ];
    }));
  }
}

// Lee la hoja Historial como lista de objetos (para el panel de gestión)
function histLeer_(h) {
  const n = h.getLastRow();
  if (n < 2) return [];
  return h.getRange(2, 1, n - 1, HCOLS.length).getValues()
    .filter(function (f) { return f[0] !== ''; })
    .map(function (f) {
      const o = {};
      HCOLS.forEach(function (c, i) {
        const v = f[i];
        if (c === 'lat' || c === 'lon') o[c] = Number(v);
        else if (c === 'fecha_creacion' || c === 'fecha_ejecucion' || c === 'fecha_baja' || c === 'actualizado') o[c] = normFecha_(v);
        else o[c] = (v === null || v === undefined) ? '' : String(v);
      });
      // Ejecutada sin fecha de ejecución: se toma la de baja o la última actualización
      if (o.estado === 'Ejecutada' && !o.fecha_ejecucion) o.fecha_ejecucion = o.fecha_baja || o.actualizado || o.fecha_creacion;
      o.mes_creacion = mesDe_(o.fecha_creacion);
      o.mes_ejecucion = mesDe_(o.fecha_ejecucion);
      return o;
    });
}

// Ejecutar UNA VEZ si el historial ya tiene fechas con formatos mezclados: las normaliza todas y reconstruye el Resumen
function repararHistorial() {
  const h = histSheet_();
  const n = h.getLastRow();
  let corregidas = 0;
  if (n >= 2) {
    const v = h.getRange(2, 1, n - 1, HCOLS.length).getValues();
    const L = v.map(function (f) {
      const o = f.slice();
      o[H.id] = String(f[H.id]);
      o[H.categoria] = String(f[H.categoria] || '');
      o[H.poste] = String(f[H.poste] === null || f[H.poste] === undefined ? '' : f[H.poste]);
      o[H.fecha_creacion] = normFecha_(f[H.fecha_creacion]);
      o[H.fecha_ejecucion] = normFecha_(f[H.fecha_ejecucion]);
      o[H.fecha_baja] = normFecha_(f[H.fecha_baja]);
      o[H.actualizado] = normFecha_(f[H.actualizado]) || String(f[H.actualizado] || '');
      if (String(f[H.estado]) === 'Ejecutada' && !o[H.fecha_ejecucion]) {
        o[H.fecha_ejecucion] = o[H.fecha_baja] || o[H.actualizado] || o[H.fecha_creacion];
      }
      o[H.mes_creacion] = mesDe_(o[H.fecha_creacion]);
      o[H.mes_ejecucion] = mesDe_(o[H.fecha_ejecucion]);
      for (let i = 0; i < HCOLS.length; i++) {
        if (i !== H.lat && i !== H.lon && String(o[i]) !== String(f[i])) { corregidas++; break; }
      }
      return o;
    });
    h.getRange(2, 1, n - 1, 3).setNumberFormat('@');
    h.getRange(2, 6, n - 1, HCOLS.length - 5).setNumberFormat('@');
    h.getRange(2, 1, n - 1, HCOLS.length).setValues(L);
  }
  resumenSheet_();
  resumenActualizar_();
  SpreadsheetApp.flush();
  Logger.log('Historial reparado: ' + (n >= 2 ? n - 1 : 0) + ' filas revisadas, ' + corregidas + ' corregidas.');
}

// Ejecutar UNA VEZ desde el editor para crear las hojas Historial y Resumen sin esperar a la app
function prepararHistorial() {
  histSheet_();
  resumenSheet_();
  repararHistorial();
  Logger.log('Historial y Resumen listos.');
}


// ---- Agencias (punto de partida de la ruta) y Grupos por agencia: hojas que el usuario edita en Sheets ----
// Conversión lat/lon -> UTM (WGS84), misma fórmula que usa la app
function utmDe_(lat, lon) {
  const a = 6378137, f = 1 / 298.257223563, k = 0.9996, e2 = f * (2 - f), ep = e2 / (1 - e2);
  const z = Math.floor((lon + 180) / 6) + 1, l0 = ((z - 1) * 6 - 180 + 3) * Math.PI / 180;
  const p = lat * Math.PI / 180, l = lon * Math.PI / 180;
  const N = a / Math.sqrt(1 - e2 * Math.pow(Math.sin(p), 2)), T = Math.pow(Math.tan(p), 2), C = ep * Math.pow(Math.cos(p), 2), A = Math.cos(p) * (l - l0);
  const M = a * ((1 - e2 / 4 - 3 * e2 * e2 / 64 - 5 * Math.pow(e2, 3) / 256) * p - (3 * e2 / 8 + 3 * e2 * e2 / 32 + 45 * Math.pow(e2, 3) / 1024) * Math.sin(2 * p) + (15 * e2 * e2 / 256 + 45 * Math.pow(e2, 3) / 1024) * Math.sin(4 * p) - (35 * Math.pow(e2, 3) / 3072) * Math.sin(6 * p));
  const E = k * N * (A + (1 - T + C) * Math.pow(A, 3) / 6 + (5 - 18 * T + T * T + 72 * C - 58 * ep) * Math.pow(A, 5) / 120) + 5e5;
  let Nn = k * (M + N * Math.tan(p) * (A * A / 2 + (5 - T + 9 * C + 4 * C * C) * Math.pow(A, 4) / 24 + (61 - 58 * T + T * T + 600 * C - 330 * ep) * Math.pow(A, 6) / 720));
  if (lat < 0) Nn += 1e7;
  return { e: E, n: Nn };
}

function listaSheet_(nombre, encabezado, semilla) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let s = ss.getSheetByName(nombre);
  if (s) return s;
  s = ss.insertSheet(nombre, ss.getNumSheets());
  s.getRange(1, 1, 1, encabezado.length).setValues([encabezado]).setFontWeight('bold');
  s.setFrozenRows(1);
  s.getRange('A:A').setNumberFormat('@');
  if (nombre === 'Grupos') s.getRange('B:B').setNumberFormat('@');
  if (semilla && semilla.length) {
    s.getRange(2, 1, semilla.length, 1).setNumberFormat('@');
    s.getRange(2, 1, semilla.length, encabezado.length).setValues(semilla);
  }
  return s;
}

function agenciasSheet_() {
  let semilla = null;
  if (!SpreadsheetApp.openById(SHEET_ID).getSheetByName('Agencias')) {
    let lat = -2.7167, lon = -78.8833;   // centro de Biblián (aproximado) si no hay una partida guardada antes
    try {
      const c = cfgRead_();
      if (c.partida && isFinite(c.partida.lat) && isFinite(c.partida.lon)) { lat = Number(c.partida.lat); lon = Number(c.partida.lon); }
    } catch (e) { /* se usa el valor aproximado */ }
    const u = utmDe_(lat, lon);
    semilla = [['Agencia CENTROSUR Biblián', Math.round(u.e * 10) / 10, Math.round(u.n * 10) / 10]];
  }
  return listaSheet_('Agencias', ['agencia', 'este', 'norte'], semilla);
}

function gruposSheet_() {
  let semilla = null;
  if (!SpreadsheetApp.openById(SHEET_ID).getSheetByName('Grupos')) {
    const vistos = {};
    const add = function (g) { g = String(g || '').trim(); const k = g.toLowerCase().replace(/\s+/g, ''); if (g && !vistos[k]) vistos[k] = g; };
    try { readAll_(sh_()).forEach(function (r) { add(r.grupo); }); } catch (e) { /* sin datos */ }
    try {
      const h = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Historial');
      if (h) histLeer_(h).forEach(function (r) { add(r.grupo); });
    } catch (e) { /* sin historial */ }
    semilla = Object.keys(vistos).sort().map(function (k) { return ['Agencia CENTROSUR Biblián', vistos[k]]; });
  }
  return listaSheet_('Grupos', ['agencia', 'grupo'], semilla);
}

function agenciasLeer_() {
  const s = agenciasSheet_(), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, 3).getValues()
    .map(function (f) { return { agencia: String(f[0] || '').trim(), este: Number(f[1]), norte: Number(f[2]) }; })
    .filter(function (a) { return a.agencia && isFinite(a.este) && isFinite(a.norte) && a.este > 1e5 && a.este < 9e5 && a.norte > 0 && a.norte < 1e7; });
}

function gruposLeer_() {
  const s = gruposSheet_(), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, 2).getValues()
    .map(function (f) { return { agencia: String(f[0] || '').trim(), grupo: String(f[1] === null || f[1] === undefined ? '' : f[1]).trim() }; })
    .filter(function (g) { return g.grupo; });
}

// Ejecutar UNA VEZ (opcional) para crear las hojas Agencias y Grupos sin esperar a la app
function prepararAgencias() {
  agenciasSheet_();
  gruposSheet_();
  Logger.log('Hojas Agencias y Grupos listas: agregue una fila por agencia (nombre, este, norte en UTM zona 17 Sur) y una por grupo.');
}

// Lectura: ?key=CLAVE
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== CLAVE) return out_({ ok: false, error: 'clave' });
  if (p.accion === 'historial') {
    const hh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Historial');
    return out_({ ok: true, v: 6, hist: true, plan: true, accion: 'historial', existe: !!hh, rows: hh ? histLeer_(hh) : [] });
  }
  return out_({ ok: true, v: 8, fotos: true, fotos2: true, cierre: true, cfg: true, hist: true, plan: true, agencias: agenciasLeer_(), grupos: gruposLeer_(), rows: readAll_(sh_()), config: cfgRead_() });
}

// Escritura: cuerpo JSON {key, ops:[{op:'set',row} | {op:'del',id} | {op:'foto',id,data} | {op:'cfg',k,v}]}
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'json' }); }
  if (b.key !== CLAVE) return out_({ ok: false, error: 'clave' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sh_();
    const n = s.getLastRow();
    const idx = {};
    if (n > 1) s.getRange(2, 1, n - 1, 1).getValues().forEach(function (r, i) { idx[String(r[0])] = i + 2; });
    const stamp = Utilities.formatDate(new Date(), 'America/Guayaquil', 'yyyy-MM-dd HH:mm:ss');
    const errs = [];
    let hh = null, histCambio = false;
    const hidx = {};
    if ((b.ops || []).some(function (o) { return o.op === 'set' || o.op === 'del' || o.op === 'foto'; })) {
      try {
        hh = histSheet_();
        const nh = hh.getLastRow();
        if (nh > 1) hh.getRange(2, 1, nh - 1, 1).getValues().forEach(function (f, i) { hidx[String(f[0])] = i + 2; });
      } catch (err) { errs.push('Historial: ' + String((err && err.message) || err)); hh = null; }
    }
    (b.ops || []).forEach(function (op) {
      try {
        if (op.op === 'set' && op.row && op.row.id) {
          const r = op.row;
          const cur = idx[r.id] ? s.getRange(idx[r.id], 1, 1, COLS.length).getValues()[0] : null;
          const line = COLS.map(function (c, i) {
            if (c === 'actualizado') return stamp;
            if (c === 'foto' || c === 'fotoid') return cur ? cur[i] : '';   // la foto solo la cambia la operación 'foto'
            return (r[c] === undefined || r[c] === null) ? '' : r[c];
          });
          if (cur) {
            activaEscribir_(s, idx[r.id], line);
          } else {
            const fila = s.getLastRow() + 1;
            activaEscribir_(s, fila, line);
            idx[r.id] = fila;
          }
          if (hh) {
            try { histGuardar_(hh, hidx, r, stamp); histCambio = true; }
            catch (err) { errs.push('Historial: ' + String((err && err.message) || err)); }
          }
        } else if (op.op === 'foto' && op.id && op.data) {
          const row = idx[op.id];
          if (!row) { errs.push('Foto: el registro ' + op.id + ' no existe en la hoja'); return; }
          const ids = idsFoto_(s.getRange(row, IFID + 1).getValue());   // hasta 2 fotos por registro (ids separados por coma)
          const blob = Utilities.newBlob(Utilities.base64Decode(op.data), 'image/jpeg', op.id + '.jpg');
          const f = carpeta_().createFile(blob);
          f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
          let n = (Number(op.n) === 2) ? 2 : 1;
          if (n > ids.length + 1) n = ids.length + 1;               // sin huecos: la 2.ª foto va después de la 1.ª
          const anterior = ids[n - 1] || '';
          ids[n - 1] = f.getId();
          s.getRange(row, IFOTO + 1, 1, 2).setValues([[ids.map(function (x) { return 'https://drive.google.com/file/d/' + x + '/view'; }).join(' | '), ids.join(',')]]);
          if (anterior) borrarArchivo_(anterior);   // foto reemplazada: se elimina la anterior
          if (hh) {
            try { histFoto_(hh, hidx, op.id); histCambio = true; }
            catch (err) { errs.push('Historial: ' + String((err && err.message) || err)); }
          }
        } else if (op.op === 'cfg' && op.k) {
          cfgWrite_(String(op.k), op.v);
        } else if (op.op === 'del' && op.id) {
          const row = idx[op.id];
          if (row) {
            const fids = idsFoto_(s.getRange(row, IFID + 1).getValue());
            const filaActiva = s.getRange(row, 1, 1, COLS.length).getValues()[0];
            if (s.getLastRow() <= 2) {
              // última fila de datos: se vacía (Google no permite borrar todas las filas no inmovilizadas)
              s.getRange(row, 1, 1, COLS.length).clearContent();
            } else {
              s.deleteRow(row);
            }
            delete idx[op.id];
            Object.keys(idx).forEach(function (k) { if (idx[k] > row) idx[k]--; });
            if (hh) {
              try { histBaja_(hh, hidx, op.id, filaActiva, stamp); histCambio = true; }
              catch (err) { errs.push('Historial: ' + String((err && err.message) || err)); }
            }
            fids.forEach(function (x) { borrarArchivo_(x); });   // registro eliminado: se eliminan sus fotos (el historial se conserva)
          }
        }
      } catch (err) {
        errs.push(String((err && err.message) || err));
      }
    });
    if (hh && histCambio) {
      try { resumenActualizar_(); } catch (err) { errs.push('Resumen: ' + String((err && err.message) || err)); }
    }
    SpreadsheetApp.flush();
    return out_({ ok: true, v: 8, fotos: true, fotos2: true, cierre: true, cfg: true, hist: true, plan: true, rows: readAll_(s), config: cfgRead_(), errs: errs });
  } finally {
    lock.releaseLock();
  }
}
