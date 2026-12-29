// OreLog v2.2 — receptor en Google Sheets (registros, perforación, ASANA, estado, correos)
// Hoja: https://docs.google.com/spreadsheets/d/1005ay9El35-pgjZYZYmuOE49pjOOq_fLk8ul4mlcZIU/edit
// 1) Abre esa hoja > Extensiones > Apps Script. Borra todo y pega este código. Guarda.
// 2) Elige la función crearResumen y presiona Ejecutar (autoriza los permisos).
//    Esto crea las hojas, los gráficos y los avisos automáticos (domingo y día 1 de cada mes).
// 3) Implementar > Nueva implementación > tipo "Aplicación web".
//    Ejecutar como: Yo. Quién tiene acceso: Cualquier persona.
// 4) Copia la URL que termina en /exec y pégala en la app (Nube).
// Si cambias el código después: Implementar > Gestionar implementaciones > Editar > Versión nueva.

const SHEET_ID = '1005ay9El35-pgjZYZYmuOE49pjOOq_fLk8ul4mlcZIU';
const CORREO_POR_DEFECTO = 'lalvarezq2808@gmail.com';
const COLS = ['id','fecha','semana','persona','sondaje','kpi','desde','hasta','box_inicio','box_final','cantidad','unidad','nota','hora_inicio','hora_fin','fotos','actualizado'];
const COLS_SSO = ['fecha','tema','responsable','actualizado'];
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function libro() { return SpreadsheetApp.openById(SHEET_ID); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = libro();
    if (d.registros && d.registros.length) guardarRegistros(ss, d.registros);
    if (d.borrados && d.borrados.length) borrarRegistros(ss, d.borrados);
    if (d.sso && d.sso.length) guardarSSO(ss, d.sso);
    if (d.config) guardarConfig(ss, d.config);
    if (d.tablas) guardarTablas(ss, d.tablas);
    if (d.accion === 'solicitud') return salida({ ok: true, mensaje: enviarSolicitud(d.solicitud || {}) });
    if (d.correo) enviarCorreo(d.correo);
    if (d.foto) return salida({ ok: true, url: guardarFoto(d.foto) });
    if (d.accion === 'aviso') return salida({ ok: true, mensaje: avisoRitmo(true) });
    if (d.accion === 'mensual') return salida({ ok: true, mensaje: reporteMensual() });
    return salida({ ok: true });
  } catch (err) {
    return salida({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// La app pide aquí todos los datos al abrirse (así no se pierde nada si se borra el teléfono).
function doGet() {
  try {
    const ss = libro();
    return salida({ ok: true, registros: leer(ss, 'Registros'), sso: leer(ss, 'SSO'), config: leerConfig(ss),
      tablas: { Perforacion: leer(ss, 'Perforacion'), Asana: leer(ss, 'Asana'), Estado: leer(ss, 'Estado'), Perfiles: leer(ss, 'Perfiles') } });
  // Las calificaciones solo se guardan; no se devuelven a los teléfonos.
  } catch (err) {
    return salida({ ok: false, error: String(err) });
  }
}

function salida(o) {
  o.v = 2.2;
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function hoja(ss, nombre, cols) {
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, cols.length).setFontWeight('bold').setBackground('#1f2a30').setFontColor('#ffffff');
    if (nombre === 'Registros') ['A:C', 'N:P'].forEach(r => sh.getRange(r).setNumberFormat('@'));
    if (nombre === 'SSO') sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}

function texto(v) {
  if (v instanceof Date) {
    const tz = Session.getScriptTimeZone();
    return v.getFullYear() < 1901 ? Utilities.formatDate(v, tz, 'HH:mm') : Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  }
  return v;
}

function leer(ss, nombre) {
  const sh = ss.getSheetByName(nombre);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues();
  const h = v[0];
  return v.slice(1).filter(r => r[0] !== '').map(r => {
    const o = {};
    h.forEach((k, i) => o[k] = k === 'actualizado' ? '' : texto(r[i]));
    return o;
  });
}

// Si la hoja viene de la versión anterior (sin columna "fotos"), la agrega antes de "actualizado".
function asegurarColumnas(sh) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  if (h.indexOf('fotos') < 0) {
    const i = h.indexOf('actualizado');
    if (i >= 0) sh.insertColumnBefore(i + 1);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
    sh.getRange('P:P').setNumberFormat('@');
  }
}

// Asegura que la fila 1 tenga todas las columnas; agrega al final las que falten.
function columnas(sh, claves) {
  const lc = Math.max(1, sh.getLastColumn());
  let h = sh.getRange(1, 1, 1, lc).getValues()[0].map(String).filter(x => x !== '');
  const falta = claves.filter(k => h.indexOf(k) < 0);
  if (falta.length) {
    sh.getRange(1, h.length + 1, 1, falta.length).setValues([falta]).setFontWeight('bold').setBackground('#1f2a30').setFontColor('#ffffff');
    h = h.concat(falta);
  }
  return h;
}

// Inserta o actualiza filas (objetos) usando la columna "clave".
function upsert(sh, filas, clave) {
  const claves = [];
  filas.forEach(f => Object.keys(f).forEach(k => { if (k !== 'sync' && claves.indexOf(k) < 0) claves.push(k); }));
  if (claves.indexOf('actualizado') < 0) claves.push('actualizado');
  const h = columnas(sh, claves), ci = h.indexOf(clave);
  const n = sh.getLastRow();
  const ids = n > 1 ? sh.getRange(2, ci + 1, n - 1, 1).getValues().map(r => String(texto(r[0]))) : [];
  const ahora = new Date(), nuevos = [];
  filas.forEach(f => {
    const fila = h.map(k => k === 'actualizado' ? ahora : (f[k] === undefined || f[k] === null ? '' : f[k]));
    const i = ids.indexOf(String(f[clave]));
    if (i >= 0) sh.getRange(i + 2, 1, 1, h.length).setValues([fila]);
    else { nuevos.push(fila); ids.push(String(f[clave])); }
  });
  if (nuevos.length) sh.getRange(sh.getLastRow() + 1, 1, nuevos.length, h.length).setValues(nuevos);
}

function borrarPorClave(sh, borrados, clave) {
  if (!sh || sh.getLastRow() < 2) return;
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String), ci = h.indexOf(clave);
  if (ci < 0) return;
  const set = {};
  borrados.forEach(id => set[String(id)] = 1);
  const ids = sh.getRange(2, ci + 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (set[String(texto(ids[i][0]))]) sh.deleteRow(i + 2);
}

function guardarRegistros(ss, regs) {
  const sh = hoja(ss, 'Registros', COLS);
  asegurarColumnas(sh);
  upsert(sh, regs, 'id');
}

// Perforación, ASANA y Estado: hojas con columnas libres (todo como texto).
function hojaTabla(ss, nombre) {
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1).setValue('id').setFontWeight('bold').setBackground('#1f2a30').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:AF').setNumberFormat('@');
  }
  return sh;
}
function guardarTablas(ss, tablas) {
  ['Perforacion', 'Asana', 'Estado', 'Perfiles', 'Calificaciones'].forEach(nombre => {
    const t = tablas[nombre];
    if (!t) return;
    const sh = hojaTabla(ss, nombre);
    if (t.filas && t.filas.length) upsert(sh, t.filas, 'id');
    if (t.borrados && t.borrados.length) borrarPorClave(sh, t.borrados, 'id');
  });
}

// Solicitud de usuario desde la pantalla de ingreso.
function enviarSolicitud(s) {
  const txt = 'Nueva solicitud de acceso a OreLog\n\n' +
    'Nombre: ' + (s.nombre || '') + '\nEmpresa / equipo: ' + (s.empresa || '') + '\nCorreo: ' + (s.correo || '') +
    '\nCelular: ' + (s.celular || '') + '\nMotivo: ' + (s.motivo || '') +
    '\n\nResponde a este correo con el usuario y la contraseña de su guardia.';
  const op = { to: CORREO_POR_DEFECTO, subject: 'Solicitud de acceso OreLog — ' + (s.nombre || 'sin nombre'), body: txt };
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s.correo || '')) op.replyTo = s.correo;
  MailApp.sendEmail(op);
  return 'Solicitud enviada';
}

function borrarRegistros(ss, borrados) {
  borrarPorClave(ss.getSheetByName('Registros'), borrados, 'id');
}

function guardarSSO(ss, lista) {
  const sh = hoja(ss, 'SSO', COLS_SSO);
  const n = sh.getLastRow();
  const fechas = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues().map(r => String(texto(r[0]))) : [];
  const ahora = new Date();
  lista.forEach(s => {
    const fila = [s.fecha, s.tema || '', s.resp || '', ahora];
    const i = fechas.indexOf(String(s.fecha));
    if (i >= 0) sh.getRange(i + 2, 1, 1, 4).setValues([fila]);
    else { sh.appendRow(fila); fechas.push(String(s.fecha)); }
  });
}

// Configuración compartida: personal, sondajes, actividades, metas, correos y código.
function guardarConfig(ss, cfg) {
  let sh = ss.getSheetByName('Config');
  if (!sh) { sh = ss.insertSheet('Config'); sh.getRange('A1').setValue('No editar: configuración de la app OreLog'); }
  const actual = leerConfig(ss);
  if (actual && (+actual.cfgAt || 0) > (+cfg.cfgAt || 0)) return;
  sh.getRange('A2').setValue(JSON.stringify(cfg));
  const lista = (t, arr) => [[t]].concat((arr || []).map(x => [x]));
  sh.getRange('C1:F300').clearContent();
  const p = lista('Personal (lista)', cfg.roster), s = lista('Sondajes', cfg.holes);
  sh.getRange(1, 3, p.length, 1).setValues(p);
  sh.getRange(1, 4, s.length, 1).setValues(s);
  const k = [['Actividad', 'Meta diaria', 'Meta semanal']].concat((cfg.kpis || []).map(x => [x.n, x.md || 0, x.ms || 0]));
  sh.getRange(1, 5, k.length, 3).setValues(k);
}

function leerConfig(ss) {
  const sh = ss.getSheetByName('Config');
  if (!sh) return null;
  const v = sh.getRange('A2').getValue();
  if (!v) return null;
  try { return JSON.parse(v); } catch (e) { return null; }
}

// ---------- fotos en Google Drive ----------
function carpetaFotos() {
  const it = DriveApp.getFoldersByName('OreLog fotos');
  return it.hasNext() ? it.next() : DriveApp.createFolder('OreLog fotos');
}
function guardarFoto(f) {
  const blob = Utilities.newBlob(Utilities.base64Decode(f.b64), 'image/jpeg', f.nombre || ('foto_' + Date.now() + '.jpg'));
  return carpetaFotos().createFile(blob).getUrl();
}

// ---------- utilidades de fechas (semana jueves a miércoles) ----------
function ymd(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function aFecha(s) { const p = String(s).split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }
function inicioSemana(d) { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); x.setDate(x.getDate() - ((x.getDay() + 3) % 7)); return x; }
function mas(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }
function dmyTxt(s) { const p = String(s).split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
function correos(cfg) { return ((cfg && cfg.mails && cfg.mails.length) ? cfg.mails : [CORREO_POR_DEFECTO]).join(','); }
function tabla(cab, filas) {
  const td = 'style="border:1px solid #ccd3d6;padding:5px 8px"';
  return '<table style="border-collapse:collapse;font-family:Arial;font-size:13px"><tr>' + cab.map(c => '<th ' + td + ' bgcolor="#1f2a30"><font color="#ffffff">' + c + '</font></th>').join('') + '</tr>' +
    filas.map(f => '<tr>' + f.map(c => '<td ' + td + '>' + c + '</td>').join('') + '</tr>').join('') + '</table>';
}

// ---------- aviso de ritmo (domingo, mitad de la semana) ----------
function avisoRitmo(forzar) {
  const ss = libro(), cfg = leerConfig(ss) || {}, regs = leer(ss, 'Registros');
  const hoy = new Date(), ini = inicioSemana(hoy), dia = Math.round((hoy - ini) / 864e5) + 1;
  const iniS = ymd(ini), hoyS = ymd(hoy), desde = ymd(mas(ini, -14));
  const kpis = (cfg.kpis || []).filter(k => k.ms > 0);
  const gente = [...new Set(regs.map(r => r.persona))];
  const filas = [];
  gente.forEach(p => {
    const mios = regs.filter(r => r.persona === p && r.fecha >= desde && r.fecha <= hoyS);
    kpis.filter(k => mios.some(r => r.kpi === k.n)).forEach(k => {
      const hecho = mios.filter(r => r.kpi === k.n && r.fecha >= iniS).reduce((a, r) => a + (+r.cantidad || 0), 0);
      const esperado = k.ms * dia / 7;
      if (hecho < esperado) filas.push([p, k.n, Math.round(hecho * 100) / 100, Math.ceil(esperado), k.ms, Math.round(hecho / k.ms * 100) + '%']);
    });
  });
  if (!filas.length && !forzar) return 'Todos al ritmo';
  const sem = dmyTxt(iniS) + ' a ' + dmyTxt(ymd(mas(ini, 6)));
  const html = '<p>Aviso de ritmo de la semana ' + sem + ' (día ' + dia + ' de 7).</p>' +
    (filas.length ? '<p>Personas por debajo del ritmo de su meta semanal:</p>' + tabla(['Persona', 'Actividad', 'Lleva', 'Debería llevar', 'Meta semana', '% meta'], filas)
                  : '<p>✅ Todos van al ritmo de su meta semanal.</p>') +
    '<p>Hoja: ' + ss.getUrl() + '</p>';
  MailApp.sendEmail({ to: correos(cfg), subject: 'Aviso de ritmo OreLog — semana ' + sem, htmlBody: html });
  return 'Aviso enviado (' + filas.length + ' alertas)';
}
function avisoDomingo() { avisoRitmo(false); }

// ---------- reporte mensual (día 1, mes anterior) ----------
function reporteMensual() {
  const ss = libro(), cfg = leerConfig(ss) || {}, regs = leer(ss, 'Registros');
  const hoy = new Date(), ini = new Date(hoy.getFullYear(), hoy.getMonth() - 1, 1), fin = new Date(hoy.getFullYear(), hoy.getMonth(), 0);
  const a = ymd(ini), b = ymd(fin), mes = Utilities.formatDate(ini, Session.getScriptTimeZone(), 'MM-yyyy');
  const rs = regs.filter(r => r.fecha >= a && r.fecha <= b);
  const tot = {};
  rs.forEach(r => { const k = r.persona + '|' + r.kpi + '|' + r.unidad; tot[k] = (tot[k] || 0) + (+r.cantidad || 0); });
  const res = Object.keys(tot).sort().map(k => { const p = k.split('|'); return [p[0], p[1], Math.round(tot[k] * 100) / 100, p[2]]; });
  const porU = {};
  rs.forEach(r => porU[r.unidad] = (porU[r.unidad] || 0) + (+r.cantidad || 0));
  // Excel temporal
  const tmp = SpreadsheetApp.create('Reporte mensual OreLog ' + mes);
  const h1 = tmp.getSheets()[0].setName('Resumen');
  h1.getRange(1, 1, 1, 4).setValues([['Persona', 'Actividad', 'Total', 'Unidad']]).setFontWeight('bold').setBackground('#1f2a30').setFontColor('#ffffff');
  if (res.length) h1.getRange(2, 1, res.length, 4).setValues(res);
  h1.autoResizeColumns(1, 4);
  const h2 = tmp.insertSheet('Registros');
  const cab = COLS.filter(c => c !== 'actualizado');
  h2.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#1f2a30').setFontColor('#ffffff');
  if (rs.length) h2.getRange(2, 1, rs.length, cab.length).setNumberFormat('@').setValues(rs.map(r => cab.map(c => r[c] === undefined ? '' : String(r[c]))));
  SpreadsheetApp.flush();
  const xlsx = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob().setName('Reporte_mensual_KPI_GEOLOGIA_' + mes + '.xlsx');
  DriveApp.getFileById(tmp.getId()).setTrashed(true);
  const html = '<p>Reporte mensual OreLog del ' + dmyTxt(a) + ' al ' + dmyTxt(b) + ': ' + rs.length + ' registros.</p>' +
    '<p>' + Object.keys(porU).map(u => '<b>' + Math.round(porU[u] * 100) / 100 + '</b> ' + u).join(' · ') + '</p>' +
    (res.length ? tabla(['Persona', 'Actividad', 'Total', 'Unidad'], res) : '<p>Sin registros en el mes.</p>') +
    '<p>Adjunto el Excel con el resumen y todos los registros del mes. Hoja: ' + ss.getUrl() + '</p>';
  MailApp.sendEmail({ to: correos(cfg), subject: 'Reporte mensual OreLog ' + mes, htmlBody: html, attachments: [xlsx] });
  return 'Reporte mensual ' + mes + ' enviado (' + rs.length + ' registros)';
}

// Crea (o vuelve a crear) los avisos automáticos.
function instalarAvisos() {
  ScriptApp.getProjectTriggers().filter(t => ['avisoDomingo', 'reporteMensual'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('avisoDomingo').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(18).create();
  ScriptApp.newTrigger('reporteMensual').timeBased().onMonthDay(1).atHour(7).create();
}

function enviarCorreo(c) {
  const adjuntos = (c.archivos || []).map(a => Utilities.newBlob(Utilities.base64Decode(a.b64), XLSX_MIME, a.nombre));
  MailApp.sendEmail({
    to: c.para || CORREO_POR_DEFECTO,
    subject: c.asunto || 'Reporte OreLog',
    body: (c.mensaje || 'Adjunto los reportes de OreLog.') + '\n\nHoja en la nube: ' + libro().getUrl(),
    attachments: adjuntos
  });
}

// Ejecutar UNA vez: crea las hojas y la hoja "Resumen" con tablas y gráficos editables.
function crearResumen() {
  const ss = libro();
  hoja(ss, 'Registros', COLS);
  hoja(ss, 'SSO', COLS_SSO);
  let sh = ss.getSheetByName('Resumen');
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet('Resumen', 0);
  const q = (col, titulo) => '=QUERY(Registros!A:Z,"select ' + col + ', sum(K) where L = \'m\' and ' + col + ' is not null group by ' + col + ' order by ' + col + ' label sum(K) \'' + titulo + '\'",1)';
  sh.getRange('A1').setFormula(q('D', 'Metros'));
  sh.getRange('D1').setFormula(q('C', 'Metros'));
  sh.getRange('G1').setFormula(q('F', 'Metros'));
  sh.getRange('J1').setFormula('=QUERY(Registros!A:Z,"select D, sum(K) where L = \'cajas\' and D is not null group by D order by D label sum(K) \'Cajas\'",1)');
  const graf = (rango, tipo, titulo, fila, col) => sh.insertChart(sh.newChart().setChartType(tipo)
    .addRange(sh.getRange(rango)).setPosition(fila, col, 0, 0)
    .setOption('title', titulo).setOption('legend', { position: 'none' })
    .setOption('width', 560).setOption('height', 340).build());
  graf('A1:B60', Charts.ChartType.BAR, 'Metros por persona', 1, 13);
  graf('D1:E60', Charts.ChartType.COLUMN, 'Metros por semana (jueves a miércoles)', 19, 13);
  graf('G1:H60', Charts.ChartType.BAR, 'Metros por KPI', 37, 13);
  graf('J1:K60', Charts.ChartType.BAR, 'Cajas por persona', 55, 13);
  ['Perforacion', 'Asana', 'Estado', 'Perfiles', 'Calificaciones'].forEach(n => hojaTabla(ss, n));
  carpetaFotos();
  instalarAvisos();
}
