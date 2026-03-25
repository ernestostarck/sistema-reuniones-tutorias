/*************************************************
 * Sistema de Reuniones Tutorías — UFT
 * Zona horaria: America/Santiago
 * Autor: Ernesto Starck
 *
 * ✅ Versión: todo se lee desde hoja TutoresPrograma
 * ✅ Roles (cargo): Tutor | Tutor de Tutores | Coordinador
 * ✅ Accesos:
 *    - Privileged (Tutor de Tutores / Coordinador): admin, modificar, ok-horarios, sin_horario
 *    - Correo oficial (Script Property EMAIL_OFICIAL): inscribir (y puede ver agendar/ok-agendar)
 *    - Otros: agendar y ok-agendar
 *
 * ✅ Restricciones:
 *    - No agendar feriados, fines de semana, fechas pasadas
 *    - En el día actual, no mostrar horas pasadas
 *    - No permitir double booking (reservadas)
 *************************************************/

var TZ = 'America/Santiago';

var SHEET_ID = '1Cml-pAfvgyLoh7jOJ3xzcjAPqa4-v8cRCaJQbmsaTOA';
var SHEET_RESPUESTAS      = 'Respuestas de formulario 1';
var SHEET_TUTORES         = 'TutoresPrograma';
var SHEET_HORARIOS        = 'HorariosTutores';
var SHEET_MODIFICACIONES  = 'ModificacionesHorarios';

var EMAIL_OFICIAL = String(PropertiesService.getScriptProperties().getProperty('EMAIL_OFICIAL') || '').trim().toLowerCase();

// ==============================
// === Roles / Cargos (canon) ===
// ==============================
var CARGO_TUTOR         = "Tutor";
var CARGO_TUTOR_TUTORES = "Tutor de Tutores";
var CARGO_COORDINADOR   = "Coordinador";

// Orden de días (laborales)
var DAY_ORDER = ['lunes','martes','miercoles','jueves','viernes'];

// =======================
// === Helpers básicos  ===
// =======================
function _pad2(n){ n = String(n); return n.length < 2 ? ('0'+n) : n; }

function _normStr_(s){
  s = String(s || '').trim().toLowerCase();
  var map = {'á':'a','é':'e','í':'i','ó':'o','ú':'u','ñ':'n'};
  return s.replace(/[áéíóúñ]/g, function(ch){ return map[ch] || ch; });
}

function _esc_(s){
  s = String(s || '');
  return s
    .replace(/&/g,'&amp;')
    .replace(/</g,'&lt;')
    .replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;')
    .replace(/'/g,'&#39;');
}

function normalizarCargoCanon_(cargoRaw){
  var c = _normStr_(cargoRaw);

  if (c === "tutor") return CARGO_TUTOR;

  // tolerante: “tutor de tutores”, “tutordetutores”, etc.
  if (c === "tutor de tutores" || c === "tutordetutores" || (c.indexOf("tutor") !== -1 && c.indexOf("tutores") !== -1)) {
    return CARGO_TUTOR_TUTORES;
  }

  if (c === "coordinador" || c === "coordinacion" || c.indexOf("coord") !== -1) {
    return CARGO_COORDINADOR;
  }

  return null;
}

function assertCargoValido_(cargoRaw){
  var canon = normalizarCargoCanon_(cargoRaw);
  if (!canon) throw new Error("Cargo inválido. Debe ser: Tutor, Tutor de Tutores o Coordinador.");
  return canon;
}

// =======================
// === Sheets helpers  ===
// =======================
function _getSS() { return SpreadsheetApp.openById(SHEET_ID); }

function _getSheet(name) {
  var ss = _getSS();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function _getHeaderIndexMap(sh) {
  var lastCol = Math.max(1, sh.getLastColumn());
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];

  // recorta al último header no vacío (evita arrastrar columnas “fantasma”)
  var lastNonEmpty = 0;
  for (var i = headers.length - 1; i >= 0; i--) {
    if (String(headers[i] || '').trim() !== '') { lastNonEmpty = i + 1; break; }
  }
  if (lastNonEmpty > 0) headers = headers.slice(0, lastNonEmpty);

  var map = {};
  for (var j = 0; j < headers.length; j++) {
    var key = _normStr_(headers[j]);
    if (!key) continue;                 // ignora headers vacíos
    if (!(key in map)) map[key] = j;    // si hay duplicados, respeta el primero
  }
  return map;
}


function _findCol_(idxMap, aliases){
  for (var i=0;i<aliases.length;i++){
    var k = _normStr_(aliases[i]);
    if (k in idxMap) return idxMap[k];
  }
  return -1;
}

function _ensureHeaders() {
  var shR = _getSheet(SHEET_RESPUESTAS);
  var shT = _getSheet(SHEET_TUTORES);
  var shH = _getSheet(SHEET_HORARIOS);
  var shM = _getSheet(SHEET_MODIFICACIONES);

  var headersR = ['Marca temporal','Dirección de correo electrónico','Nombre Agendador','Correo Tutor','Nombre Tutor','Fecha','Hora','Es urgente?','Enlace Meet'];
  var headersT = ['Marca Temporal','Nombre Tutor','Correo','Facultad','Carrera','Cargo','Semestre que es tutor'];
  var headersH = ['Marca Temporal','Nombre Tutor','Correo','Día','Hora'];
  var headersM = ['Marca Temporal','Nombre Tutor','Correo','Acción']; // Acción: "Mantener" o "Modificar"

  if (shR.getLastRow() === 0) shR.appendRow(headersR);
  if (shT.getLastRow() === 0) shT.appendRow(headersT);
  if (shH.getLastRow() === 0) shH.appendRow(headersH);
  if (shM.getLastRow() === 0) shM.appendRow(headersM);
}

// ===========================
// === Time / Day helpers  ===
// ===========================
function _hhmm(t) {
  if (!t) return '00:00';
  var s = String(t).trim();

  if (/^\d{1,2}:\d{2}$/.test(s)) {
    var parts = s.split(':');
    return _pad2(parts[0]) + ':' + _pad2(parts[1]);
  }
  if (Object.prototype.toString.call(t) === '[object Date]' && !isNaN(t)) {
    return Utilities.formatDate(t, TZ, 'HH:mm');
  }
  try {
    var d = new Date(s);
    if (!isNaN(d.getTime())) {
      return Utilities.formatDate(d, TZ, 'HH:mm');
    }
  } catch (e) {}
  return '00:00';
}

function _normalizeDia(d) {
  if (!d) return '';
  d = _normStr_(d);
  if (d === 'miércoles') d = 'miercoles';
  if (d === 'sábado') d = 'sabado';
  return d;
}

function __sinHorarios(horarios) {
  if (!horarios || typeof horarios !== 'object') return true;
  var keys = Object.keys(horarios);
  if (keys.length === 0) return true;
  for (var i=0;i<keys.length;i++){
    var k = keys[i];
    if (horarios[k] && horarios[k].length > 0) return false;
  }
  return true;
}

function _nowYMD_(){
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function _nowHHMM_(){
  return Utilities.formatDate(new Date(), TZ, 'HH:mm');
}

// ==============================
// === TutoresPrograma (DB)   ===
// ==============================
function _getTutorProgramaCols_(){
  var sh = _getSheet(SHEET_TUTORES);
  var idx = _getHeaderIndexMap(sh);

  var cNombre = _findCol_(idx, ['nombre tutor','nombre','tutor']);
  var cCorreo = _findCol_(idx, ['correo','email']);
  var cFac    = _findCol_(idx, ['facultad']);
  var cCar    = _findCol_(idx, ['carrera']);
  var cCargo  = _findCol_(idx, ['cargo','rol']);
  var cSem    = _findCol_(idx, ['semestre que es tutor','semestre']);

  return { sh:sh, cNombre:cNombre, cCorreo:cCorreo, cFac:cFac, cCar:cCar, cCargo:cCargo, cSem:cSem };
}

function _leerTutoresPrograma_(){
  var info = _getTutorProgramaCols_();
  var sh = info.sh;
  var last = sh.getLastRow();
  if (last < 2) return [];

  var data = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();

  var out = [];
  for (var i=0; i<data.length; i++){
    var r = data[i];

    var correo = String(r[info.cCorreo] || '').trim().toLowerCase();
    if (!correo) continue;

    var nombre = String(r[info.cNombre] || '').trim() || correo;
    var cargoRaw = String(r[info.cCargo] || '').trim();
    var cargoCanon = normalizarCargoCanon_(cargoRaw);
    if (!cargoCanon) continue;

    var facultad = (info.cFac >= 0) ? String(r[info.cFac] || '').trim() : '';
    var carrera  = (info.cCar >= 0) ? String(r[info.cCar] || '').trim() : '';
    var semestre = (info.cSem >= 0) ? String(r[info.cSem] || '').trim() : '';

    out.push({
      email: correo,
      nombre: nombre,
      cargo: cargoCanon,
      facultad: facultad,
      carrera: carrera,
      semestre: semestre
    });
  }
  return out;
}

function _buscarTutorPorCorreo_(correo){
  correo = String(correo || '').trim().toLowerCase();
  var list = _leerTutoresPrograma_();
  for (var i=0; i<list.length; i++){
    if (list[i].email === correo) return list[i];
  }
  return null;
}

function _listarPorCargo_(cargoCanon){
  var list = _leerTutoresPrograma_();
  return list.filter(function(x){ return x.cargo === cargoCanon; });
}

function _isPrivileged_(row){
  if (!row) return false;
  return row.cargo === CARGO_TUTOR_TUTORES || row.cargo === CARGO_COORDINADOR;
}

function _requirePrivileged_(){
  var em = Session.getActiveUser().getEmail();
  var row = _buscarTutorPorCorreo_(em);
  if (row && _isPrivileged_(row)) return em;
  throw new Error('Acceso denegado: solo Tutor de Tutores o Coordinador.');
}

// ==============================
// === Access: official email ===
// ==============================
function _isOfficial_(){
  if (!EMAIL_OFICIAL) return false;
  var em = Session.getActiveUser().getEmail();
  return String(em || '').trim().toLowerCase() === EMAIL_OFICIAL;
}

function _requireOfficial_(){
  if (!EMAIL_OFICIAL) {
    throw new Error('Falta configurar EMAIL_OFICIAL en Script Properties.');
  }
  if (_isOfficial_()) return true;
  throw new Error('Acceso denegado: solo correo oficial del programa.');
}

/**
 * Guard de rutas:
 * - privileged: SOLO admin/ok-horarios/modificar/sin_horario
 * - oficial: inscribir + agendar + ok-agendar
 * - otros: SOLO agendar + ok-agendar
 */
function _assertRouteAllowed_(page, isPrivileged, isOfficial){
  page = String(page || '').toLowerCase();

  var allowedPriv = { 'admin':1, 'ok-horarios':1, 'modificar':1, 'sin_horario':1 };
  var allowedOfficial = { 'inscribir':1, 'agendar':1, 'ok-agendar':1 };
  var allowedNormal = { 'agendar':1, 'ok-agendar':1 };

  if (isPrivileged) return !!allowedPriv[page];
  if (isOfficial) return !!allowedOfficial[page];
  return !!allowedNormal[page];
}

// =======================
// === Feriados / Fecha ===
// =======================
var HOLIDAYS_URL = 'https://api.boostr.cl/holidays.json';
var HOLIDAYS_CACHE_TTL_SEC = 6 * 60 * 60;

function _fmtYMD_(d){ return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function _todayYMD_(){ return _fmtYMD_(new Date()); }

function _parseISODateToLocal_(iso){
  if (!iso) return null;
  var y = parseInt(iso.slice(0,4),10);
  var m = parseInt(iso.slice(5,7),10) - 1;
  var d = parseInt(iso.slice(8,10),10);
  // mediodía para evitar edge cases TZ
  return new Date(y, m, d, 12, 0, 0, 0);
}

function _isWeekendLocal_(dateObj){
  var day = dateObj.getDay();
  return day === 0 || day === 6;
}

function _isPastLocal_(dateObj){
  return _fmtYMD_(dateObj) < _todayYMD_();
}

function _getHolidayMap_(year){
  var cache = CacheService.getScriptCache();
  var key = 'HOLIDAYS_'+year;
  var cached = cache.get(key);
  if (cached){ try { return JSON.parse(cached); } catch(_) {} }

  var map = {};
  try {
    var resp = UrlFetchApp.fetch(HOLIDAYS_URL, {
      method: 'get',
      muteHttpExceptions: true,
      headers: { 'accept':'application/json' }
    });
    if (resp.getResponseCode() !== 200) return map;

    var json = JSON.parse(resp.getContentText());
    if (json && json.length){
      for (var i=0;i<json.length;i++){
        var it = json[i];
        if (typeof it === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(it)) map[it] = true;
        else if (it && typeof it === 'object' && typeof it.date === 'string') map[it.date] = true;
      }
    }
  } catch(e){}

  try { cache.put(key, JSON.stringify(map), HOLIDAYS_CACHE_TTL_SEC); } catch(_){}
  return map;
}

function isFechaReservable(isoDate){
  var d = _parseISODateToLocal_(isoDate);
  if (!d) return { ok:false, reason:'Fecha inválida', detail:{} };

  var detail = {
    isPast: _isPastLocal_(d),
    isWeekend: _isWeekendLocal_(d),
    isHoliday: false,
    date: _fmtYMD_(d)
  };

  var feriados = _getHolidayMap_(d.getFullYear());
  detail.isHoliday = !!feriados[detail.date];

  var ok = !(detail.isPast || detail.isWeekend || detail.isHoliday);
  return { ok: ok, reason: ok?undefined:"Fecha no permitida", detail: detail };
}

function assertFechaReservable(isoDate){
  var r = isFechaReservable(isoDate);
  if (!r.ok) throw new Error(r.reason);
  return { date: r.detail.date };
}

// ==============================
// === Horarios (leer/guardar) ===
// ==============================
function getHorariosDeTutorPorCorreo(correoTutor){
  correoTutor = String(correoTutor || '').trim().toLowerCase();

  var sh = _getSheet(SHEET_HORARIOS);
  var last = sh.getLastRow();
  var horarios = {};
  if (last < 2) return horarios;

  var idxMap = _getHeaderIndexMap(sh);
  var cCorreo = _findCol_(idxMap, ['correo','email','correo tutor']);
  var cDia    = _findCol_(idxMap, ['dia','día']);
  var cHora   = _findCol_(idxMap, ['hora']);

  var data = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();

  data.forEach(function(r){
    var em = String(r[cCorreo] || '').trim().toLowerCase();
    if (em !== correoTutor) return;

    var dia  = _normalizeDia(r[cDia]);
    var hora = _hhmm(r[cHora]);

    if (!horarios[dia]) horarios[dia] = [];
    horarios[dia].push(hora);
  });

  for (var d in horarios){
    if (horarios[d] && horarios[d].length) horarios[d].sort();
  }
  return horarios;
}

// ==============================
// === Confirmar horarios (self) ===
// ==============================
function sendHorariosConfirm(nombreTutor, horarios){
  _requirePrivileged_();

  var viewerEmail = Session.getActiveUser().getEmail();
  var viewerRow = _buscarTutorPorCorreo_(viewerEmail);
  if (!viewerRow) return { ok:false, msg:'Tu correo no está inscrito en TutoresPrograma.' };

  var correoTutor = viewerRow.email;
  var nombreFinal = viewerRow.nombre || correoTutor;

  // Borrar horarios previos del usuario
  var sh = _getSheet(SHEET_HORARIOS);
  var last = sh.getLastRow();
  if (last >= 2){
    var idxMap = _getHeaderIndexMap(sh);
    var cCorreo= _findCol_(idxMap, ['correo','email','correo tutor']);
    for (var i = last; i >= 2; i--){
      var val = String(sh.getRange(i, cCorreo+1).getValue() || '').trim().toLowerCase();
      if (val === correoTutor) sh.deleteRow(i);
    }
  }

  // Insertar nuevos SOLO días laborales
  var rows = [];
  var total = 0;

  for (var dia in horarios){
    if (!horarios.hasOwnProperty(dia)) continue;

    var diaNorm = _normalizeDia(dia);
    if (DAY_ORDER.indexOf(diaNorm) === -1) continue;

    var listaHoras = horarios[dia] || [];
    listaHoras.forEach(function(hora){
      rows.push([ new Date(), nombreFinal, correoTutor, diaNorm, _hhmm(hora) ]);
      total++;
    });
  }

  if (rows.length) {
    sh.getRange(sh.getLastRow()+1, 1, rows.length, rows[0].length).setValues(rows);
  }

  // Email confirmación
  var partes = [];
  for (var j=0;j<DAY_ORDER.length;j++){
    var d = DAY_ORDER[j];
    var lista = horarios[d] || horarios[_normalizeDia(d)] || [];
    if (lista && lista.length){
      var horasOrdenadas = lista.map(_hhmm).sort();
      var diaCap = d.charAt(0).toUpperCase() + d.slice(1);
      partes.push("<b>" + diaCap + ":</b> " + horasOrdenadas.join(", "));
    }
  }
  var resumen = partes.length ? partes.join("<br/>") : "<i>No seleccionaste horarios.</i>";

  var html =
    "<div style='font-family:Arial,sans-serif'>" +
      "<h3>Confirmación de horarios — " + _esc_(nombreFinal) + "</h3>" +
      "<p>Estos son tus horarios disponibles ingresados en el sistema:</p>" +
      "<p>" + resumen + "</p>" +
      "<p>Saludos,<br/>Programa de Tutorías</p>" +
    "</div>";

  var mail1 = {
    to: correoTutor,
    subject: "Confirmación de horarios — " + nombreFinal,
    htmlBody: html
  };
  if (EMAIL_OFICIAL) mail1.cc = EMAIL_OFICIAL;
  MailApp.sendEmail(mail1);

  return { ok:true, nombre:nombreFinal, correo:correoTutor, count: total };
}

function sendHorariosConfirmSelf(horarios){
  return sendHorariosConfirm(null, horarios);
}

// ==============================
// === Reservas / Disponibilidad ===
// ==============================
function _normalizarFechaValor_(valFecha){
  if (Object.prototype.toString.call(valFecha) === '[object Date]' && !isNaN(valFecha)) {
    return Utilities.formatDate(valFecha, TZ, 'yyyy-MM-dd');
  }
  return String(valFecha || '').trim();
}

function _isTodayISO_(fechaISO){
  return String(fechaISO || '') === _nowYMD_();
}

/**
 * Devuelve horas disponibles del correoTutor para fechaISO:
 * - Filtra feriados / fines de semana / pasadas
 * - Quita reservadas
 * - Si fechaISO es hoy, quita horas pasadas (<= hora actual)
 */
function getDisponibilidad(correoTutor, fechaISO) {
  correoTutor = String(correoTutor || '').trim().toLowerCase();
  if (!correoTutor) return [];

  var v = isFechaReservable(fechaISO);
  if (!v.ok) return [];

  var d = _parseISODateToLocal_(fechaISO);
  var wd = d.getDay();
  var dia = ['domingo','lunes','martes','miercoles','jueves','viernes','sabado'][wd];

  // (extra) solo laboral
  if (DAY_ORDER.indexOf(dia) === -1) return [];

  // Horarios base
  var sh = _getSheet(SHEET_HORARIOS);
  var last = sh.getLastRow();
  if (last < 2) return [];

  var idxMap = _getHeaderIndexMap(sh);
  var cCorreo = _findCol_(idxMap, ['correo','email','correo tutor']);
  var cDia    = _findCol_(idxMap, ['dia','día']);
  var cHora   = _findCol_(idxMap, ['hora']);

  var rng = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();

  var horas = [];
  for (var i=0; i<rng.length; i++) {
    var r = rng[i];
    var em = String(r[cCorreo] || '').trim().toLowerCase();
    if (em !== correoTutor) continue;
    if (_normalizeDia(r[cDia]) !== dia) continue;
    horas.push(_hhmm(r[cHora]));
  }
  if (!horas.length) return [];

  // Reservas
  var shR = _getSheet(SHEET_RESPUESTAS);
  var lastR = shR.getLastRow();
  var reservadas = {};

  if (lastR >= 2) {
    var idxMapR = _getHeaderIndexMap(shR);
    var cCorreoR = _findCol_(idxMapR, ['correo tutor','correo']);
    var cFechaR  = _findCol_(idxMapR, ['fecha']);
    var cHoraR   = _findCol_(idxMapR, ['hora']);

    var dataR = shR.getRange(2, 1, lastR - 1, shR.getLastColumn()).getValues();
    dataR.forEach(function(r) {
      var cT = String(r[cCorreoR] || '').trim().toLowerCase();
      if (cT !== correoTutor) return;

      var fechaNorm = _normalizarFechaValor_(r[cFechaR]);
      if (fechaNorm !== fechaISO) return;

      var h = _hhmm(r[cHoraR]);
      reservadas[h] = true;
    });
  }

  // Quitar reservadas
  var libres = horas.filter(function(h) { return !reservadas[h]; });

  // Quitar horas pasadas si es hoy (<= ahora)
  if (_isTodayISO_(fechaISO)) {
    var now = _nowHHMM_();
    libres = libres.filter(function(h){ return h > now; });
  }

  libres.sort();
  return libres;
}

/**
 * Retorna lista de fechas ISO (yyyy-MM-dd) donde el destinatario tiene
 * al menos 1 hora libre (horarios - reservas - horas pasadas si hoy).
 *
 * Reglas:
 * - urgente=false: destinatario debe ser Tutor de Tutores
 * - urgente=true : destinatario debe ser Coordinador
 */
function getFechasDisponiblesParaDestinatario(correoDestinatario, urgente, diasAdelante){
  correoDestinatario = String(correoDestinatario || '').trim().toLowerCase();
  urgente = !!urgente;

  var n = parseInt(diasAdelante, 10);
  if (!n || n < 1) n = 30;
  if (n > 90) n = 90;

  if(!correoDestinatario) return [];

  // Seguridad: validar cargo
  var row = _buscarTutorPorCorreo_(correoDestinatario);
  if(!row) return [];

  if(urgente){
    if(row.cargo !== CARGO_COORDINADOR) return [];
  } else {
    if(row.cargo !== CARGO_TUTOR_TUTORES) return [];
  }

  // desde hoy (mediodía)
  var hoy = new Date();
  var start = new Date(hoy.getFullYear(), hoy.getMonth(), hoy.getDate(), 12, 0, 0, 0);

  var out = [];
  for (var i = 0; i <= n; i++){
    var d = new Date(start.getTime() + i * 24 * 60 * 60 * 1000);
    var iso = _fmtYMD_(d);

    var v = isFechaReservable(iso);
    if(!v.ok) continue;

    // solo laboral (redundante pero explícito)
    var wd = d.getDay();
    var dia = ['domingo','lunes','martes','miercoles','jueves','viernes','sabado'][wd];
    if (DAY_ORDER.indexOf(dia) === -1) continue;

    var libres = getDisponibilidad(correoDestinatario, iso);
    if(libres && libres.length) out.push(iso);
  }
  return out;
}

/**
 * OPTIMIZACIÓN: destinatarios con al menos 1 hora libre para fechaISO
 * - urgente=false => Tutor de Tutores
 * - urgente=true  => Coordinador
 */
function getDestinatariosDisponiblesPorFecha(fechaISO, urgente){
  var v = isFechaReservable(fechaISO);
  if (!v.ok) return [];

  var cargo = urgente ? CARGO_COORDINADOR : CARGO_TUTOR_TUTORES;
  var candidatos = _listarPorCargo_(cargo);
  if (!candidatos || !candidatos.length) return [];

  var out = [];
  for (var i=0;i<candidatos.length;i++){
    var c = candidatos[i];
    var libres = getDisponibilidad(c.email, fechaISO);
    if (libres && libres.length){
      out.push({ email: c.email, nombre: c.nombre });
    }
  }
  return out;
}

// ==============================
// === Modificaciones (log)   ===
// ==============================
function registrarDecisionSelf(accion){
  _requirePrivileged_(); // Seguridad: solo Staff

  accion = String(accion || '').trim();
  if (accion !== "Modificar" && accion !== "Mantener") accion = "Mantener";

  var viewer = Session.getActiveUser().getEmail();
  var viewerRow = _buscarTutorPorCorreo_(viewer);
  
  if (!viewerRow) return { ok:false, msg:'Tu correo no está inscrito.' };

  var shM = _getSheet(SHEET_MODIFICACIONES);
  // INSERTAR FILA: [Fecha, Nombre, Correo, Acción]
  shM.appendRow([ new Date(), viewerRow.nombre || viewer, viewer, accion ]);

  return { ok:true };
}

// ==============================
// === Inscripción + correos   ===
// ==============================
function _coordinadoresActuales_(){
  return _listarPorCargo_(CARGO_COORDINADOR).map(function(x){
    return { nombre: x.nombre, email: x.email };
  });
}

function _findTutorDeTutoresForFacultad_(facultad){
  var f = String(facultad || '').trim().toLowerCase();
  if (!f) return null;

  var all = _leerTutoresPrograma_();
  for (var i=0;i<all.length;i++){
    var x = all[i];
    if (x.cargo !== CARGO_TUTOR_TUTORES) continue;
    if (String(x.facultad || '').trim().toLowerCase() === f) return x;
  }
  return null;
}

function _tutoresEnFacultad_(facultad){
  var f = String(facultad || '').trim().toLowerCase();
  if (!f) return [];
  return _leerTutoresPrograma_().filter(function(x){
    return x.cargo === CARGO_TUTOR &&
      String(x.facultad || '').trim().toLowerCase() === f;
  }).map(function(x){ return { nombre:x.nombre, email:x.email }; });
}

function _sendWelcomeEmailByRole_(p){
  var nombre = p.nombre;
  var correo = p.correo;
  var facultad = p.facultad;
  var cargo = p.cargo;

  var coords = _coordinadoresActuales_();
  var coordHtml = coords.length
    ? ("<ul>" + coords.map(function(c){
        return "<li>" + _esc_(c.nombre) + " (" + _esc_(c.email) + ")</li>";
      }).join("") + "</ul>")
    : "<p><i>Coordinación: (aún no hay coordinadores inscritos en el sistema).</i></p>";

  var subject = "Bienvenido/a al Programa de Tutorías — UFT";

  var baseOpen = "<div style='font-family:Arial,sans-serif;line-height:1.4'>";
  var baseClose = "<p>Saludos,<br/>Programa de Tutorías — UFT</p></div>";

  if (cargo === CARGO_TUTOR) {
    var tdt = _findTutorDeTutoresForFacultad_(facultad);

    var html =
      baseOpen +
      "<p>Hola <b>" + _esc_(nombre) + "</b>,</p>" +
      "<p>Te damos la bienvenida al <b>Programa de Tutorías</b>.</p>" +
      "<p><b>Coordinación del programa:</b></p>" + coordHtml +
      "<p>Tu <b>Tutor/a de Tutores</b> será una persona de tu <b>misma facultad</b> (independiente de la carrera). " +
      "Su función se definirá acorde a lo que indique coordinación.</p>" +
      (tdt
        ? "<p><b>Tutor/a de Tutores (facultad):</b> " + _esc_(tdt.nombre) + " (" + _esc_(tdt.email) + ").</p>"
        : "<p><i>Nota:</i> Aún no hay Tutor/a de Tutores registrado/a para tu facultad. Coordinación lo asignará cuando corresponda.</p>"
      ) +
      baseClose;

    var mailTutor = { to: correo, subject: subject, htmlBody: html };
    if (EMAIL_OFICIAL) mailTutor.cc = EMAIL_OFICIAL;
    MailApp.sendEmail(mailTutor);
    return;
  }

  if (cargo === CARGO_TUTOR_TUTORES) {
    var tutores = _tutoresEnFacultad_(facultad);
    var lista = tutores.length
      ? ("<ul>" + tutores.map(function(t){
          return "<li>" + _esc_(t.nombre) + " (" + _esc_(t.email) + ")</li>";
        }).join("") + "</ul>")
      : "<p><i>No hay tutores registrados aún en esta facultad.</i></p>";

    var html2 =
      baseOpen +
      "<p>Hola <b>" + _esc_(nombre) + "</b>,</p>" +
      "<p>Te damos la bienvenida al <b>Programa de Tutorías</b>.</p>" +
      "<p><b>Coordinación del programa:</b></p>" + coordHtml +
      "<p>Tu rol principal es la <b>coordinación con los tutores</b> de tu facultad y participar en reuniones con coordinación, " +
      "además de otras reuniones que se definan según necesidades del programa.</p>" +
      "<p><b>Tutores registrados en tu facultad:</b></p>" +
      lista +
      baseClose;

    var mailTdt = { to: correo, subject: subject, htmlBody: html2 };
    if (EMAIL_OFICIAL) mailTdt.cc = EMAIL_OFICIAL;
    MailApp.sendEmail(mailTdt);
    return;
  }

  if (cargo === CARGO_COORDINADOR) {
    var html3 =
      baseOpen +
      "<p>Hola <b>" + _esc_(nombre) + "</b>,</p>" +
      "<p>Te estábamos esperando. <b>Bienvenido/a</b>.</p>" +
      baseClose;

    var mailCoord = { to: correo, subject: subject, htmlBody: html3 };
    if (EMAIL_OFICIAL) mailCoord.cc = EMAIL_OFICIAL;
    MailApp.sendEmail(mailCoord);
    return;
  }
}

function inscribirPersona(payload){
  _requireOfficial_();

  payload = payload || {};
  var nombre   = String(payload.nombre || '').trim();
  var correo   = String(payload.correo || '').trim().toLowerCase();
  var facultad = String(payload.facultad || '').trim();
  var carrera  = String(payload.carrera || '').trim();
  var cargoRaw = String(payload.cargo || '').trim();
  var semestre = String(payload.semestre || '').trim();

  if (!nombre) throw new Error('Falta Nombre.');
  if (!correo || correo.indexOf('@') === -1) throw new Error('Correo inválido.');

  var cargoCanon = assertCargoValido_(cargoRaw);

  // Si es Coordinador: forzamos facultad/carrera vacíos
  if (cargoCanon === CARGO_COORDINADOR) {
    facultad = '';
    carrera = '';
    semestre = '';
  }

  // evitar duplicados
  var existing = _buscarTutorPorCorreo_(correo);
  if (existing) throw new Error('Ese correo ya está inscrito en TutoresPrograma.');

  // Insertar fila
  var sh = _getSheet(SHEET_TUTORES);
  sh.appendRow([ new Date(), nombre, correo, facultad, carrera, cargoCanon, semestre ]);
  SpreadsheetApp.flush();

  _sendWelcomeEmailByRole_({
    nombre: nombre,
    correo: correo,
    facultad: facultad,
    carrera: carrera,
    cargo: cargoCanon
  });

  return { ok:true };
}

// ==============================
// === Routing / doGet        ===
// ==============================
function doGet(e) {
  _ensureHeaders();

  var viewerEmail  = Session.getActiveUser().getEmail();
  var viewerRow    = _buscarTutorPorCorreo_(viewerEmail);
  var isOfficial   = _isOfficial_();

  // --- VALIDACIÓN DE SEGURIDAD CON REDIRECCIÓN ---
  if (!isOfficial && !viewerRow) {
    var tErr = HtmlService.createTemplateFromFile('error_acceso');
    
    tErr.email = viewerEmail;
    tErr.year = new Date().getFullYear();
    // IMPORTANTE: Pasar appUrl para el AccountChooser
    tErr.appUrl = ScriptApp.getService().getUrl(); 
    
    tErr.colors = {
      base: "#f4f7f6",
      accent: "#e2401f",
      primary: "#0098bb"
    };
    
    return tErr.evaluate()
               .setTitle('Acceso denegado — UFT')
               .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  var params = (e && e.parameter) ? e.parameter : {};
  var page = params.page ? String(params.page).toLowerCase() : '';

  var viewerEmail  = Session.getActiveUser().getEmail();
  var viewerRow    = _buscarTutorPorCorreo_(viewerEmail);
  var viewerNombre = viewerRow ? (viewerRow.nombre || viewerEmail) : viewerEmail;
  var viewerCargo  = viewerRow ? (viewerRow.cargo || '') : '';
  var isPrivileged = _isPrivileged_(viewerRow);
  var isOfficial   = _isOfficial_();

  // --- LÓGICA DE REDIRECCIÓN AUTOMÁTICA ---
  if (!page) {
    if (isOfficial) {
      page = 'inscribir';
    } else if (isPrivileged) {
      // Para Coordinadores o T. de T., chequeamos si ya tienen horarios
      var horarios = getHorariosDeTutorPorCorreo(viewerEmail);
      page = __sinHorarios(horarios) ? 'sin_horario' : 'modificar';
    } else {
      // Si es Tutor o externo, va directo a agendar (index.html)
      page = 'agendar';
    }
  }

  // Guard global de rutas (evita que un Tutor entre a admin por URL)
  if (!_assertRouteAllowed_(page, isPrivileged, isOfficial)) {
    // Si intenta entrar a algo no permitido, lo devolvemos a su home natural
    if (isOfficial) page = 'inscribir';
    else if (isPrivileged) page = 'modificar';
    else page = 'agendar';
  }

  function tpl(name){ return HtmlService.createTemplateFromFile(name); }
  function errHtml(msg){ return HtmlService.createHtmlOutput('<h3>' + String(msg || 'Error') + '</h3>'); }

  var t;

  // --- RENDERIZADO DE PÁGINAS ---
  if (page === 'admin') {
    try { _requirePrivileged_(); } catch (err) { return errHtml(err.message); }
    t = tpl('admin');

  } else if (page === 'ok-horarios') {
    try { _requirePrivileged_(); } catch (err) { return errHtml(err.message); }
    t = tpl('confirm_horarios');
    t.nombre = viewerNombre;
    t.count  = Number(params.count || 0);

  } else if (page === 'modificar') {
    try { _requirePrivileged_(); } catch (err) { return errHtml(err.message); }
    var hrs = getHorariosDeTutorPorCorreo(viewerEmail);
    // Si por casualidad entra a /modificar pero borró sus horas, mandarlo a sin_horario
    if (__sinHorarios(hrs)) {
      t = tpl('sin_horario');
    } else {
      t = tpl('modificar');
      t.nombreTutor = viewerNombre;
      t.horarios = hrs;
      t.ordenDias = DAY_ORDER;
    }

  } else if (page === 'sin_horario') {
    try { _requirePrivileged_(); } catch (err) { return errHtml(err.message); }
    t = tpl('sin_horario');

  } else if (page === 'inscribir') {
    try { _requireOfficial_(); } catch (err) { return errHtml(err.message); }
    t = tpl('inscribir');
    t.inscritos = _leerTutoresPrograma_();

  } else if (page === 'ok-agendar') {
    t = tpl('confirm_agenda');
    t.params = params;

  } else { // 'agendar' o default
    t = tpl('index');
  }

  // --- VARIABLES GLOBALES PARA TODAS LAS PLANTILLAS ---
  t.colors = { base: '#fdfdfd', accent: '#e2401f', primary: '#0098bb' };
  t.year   = (new Date()).getFullYear();
  t.viewer = viewerEmail;
  t.viewerNombre = viewerNombre;
  t.viewerCargo  = viewerCargo;
  t.isPrivileged = isPrivileged;
  t.isOfficial   = isOfficial;
  t.supportEmail = EMAIL_OFICIAL;
  t.appUrl = ScriptApp.getService().getUrl();
  t.params = params;

  // Solo cargar estas listas si estamos en la página de agendar para no sobrecargar
  if (page === 'agendar' || page === '' || !page) {
    t.tutoresTutores = _listarPorCargo_(CARGO_TUTOR_TUTORES).map(function(x){ return { email:x.email, nombre:x.nombre }; });
    t.coordinadores  = _listarPorCargo_(CARGO_COORDINADOR).map(function(x){ return { email:x.email, nombre:x.nombre }; });
  }

  return t.evaluate()
    .setTitle('Programa de Tutorías — UFT')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==============================
// === Agendar reunión         ===
// ==============================
function _formatearFechaBonita(fechaISO, hora) {
  try {
    var partes = fechaISO.split('-');
    var y = parseInt(partes[0], 10);
    var m = parseInt(partes[1], 10) - 1;
    var d = parseInt(partes[2], 10);

    var h = parseInt(hora.split(':')[0], 10);
    var min = parseInt(hora.split(':')[1], 10);

    var localDate = new Date(y, m, d, h, min, 0, 0);
    return Utilities.formatDate(localDate, TZ, "EEEE, d 'de' MMMM 'de' yyyy, HH:mm 'hrs'");
  } catch (e) {
    return fechaISO + " " + hora;
  }
}

function scheduleMeeting(args){
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
  var agEmail = (args && args.agendadorEmail) ? String(args.agendadorEmail).trim().toLowerCase() : '';
  var agNombre= (args && args.agendadorNombre) ? String(args.agendadorNombre).trim() : '';
  var tutorElegido = (args && args.tutorElegido) ? String(args.tutorElegido).trim().toLowerCase() : '';
  var fechaISO = (args && args.fechaISO) ? String(args.fechaISO).trim() : '';
  var hora     = (args && args.hora) ? _hhmm(args.hora) : '';
  var urgente  = !!(args && args.urgente);

  if (!agEmail || !agNombre) return {ok:false, msg:'Faltan datos del agendador.'};
  if (!fechaISO || !hora)    return {ok:false, msg:'Faltan fecha u hora.'};
  if (!tutorElegido)         return {ok:false, msg:'Debes seleccionar un destinatario.'};

  try { assertFechaReservable(fechaISO); } catch(e){ return {ok:false, msg: e.message}; }

  // Validación por cargo
  var destinatario = _buscarTutorPorCorreo_(tutorElegido);
  if (!destinatario) return { ok:false, msg:'El correo seleccionado no está inscrito en TutoresPrograma.' };

  if (urgente) {
    if (destinatario.cargo !== CARGO_COORDINADOR) return { ok:false, msg:'En modo urgente debes seleccionar un Coordinador.' };
  } else {
    if (destinatario.cargo !== CARGO_TUTOR_TUTORES) return { ok:false, msg:'Debes seleccionar un Tutor de Tutores.' };
  }

  // Anti-carrera: validar slot aún disponible (incluye reservadas y horas pasadas si hoy)
  var libres = getDisponibilidad(destinatario.email, fechaISO);
  if (!libres || libres.indexOf(hora) === -1) {
    return { ok:false, msg:'Ese horario ya no está disponible. Actualiza y selecciona otra hora.' };
  }

  var correoTutor = destinatario.email;
  var nombreTutor = destinatario.nombre || destinatario.email;

  // Crear evento
  var start = new Date(fechaISO + 'T' + hora + ':00');
  var end   = new Date(start.getTime() + 30*60000);

  var event = {
    summary: "Reunión Tutorías — " + nombreTutor,
    description: "Agendador: " + agNombre + " (" + agEmail + ")" + (urgente ? "\n⚠️ Reunión URGENTE" : ""),
    start: { dateTime: start.toISOString(), timeZone: TZ },
    end:   { dateTime: end.toISOString(),   timeZone: TZ },
    attendees: [
      { email: agEmail, displayName: agNombre },
      { email: correoTutor, displayName: nombreTutor }
    ],
    conferenceData: {
      createRequest: {
        requestId: Utilities.getUuid(),
        conferenceSolutionKey: { type: "hangoutsMeet" }
      }
    }
  };

  var created = Calendar.Events.insert(event, "primary", { conferenceDataVersion: 1, sendUpdates: "all" });
  var meetLink = (created.conferenceData && created.conferenceData.entryPoints && created.conferenceData.entryPoints.length > 0)
    ? created.conferenceData.entryPoints[0].uri : '';

  // Guardar en Respuestas
  var shR = _getSheet(SHEET_RESPUESTAS);
  shR.appendRow([
    new Date(),
    agEmail,
    agNombre,
    correoTutor,
    nombreTutor,
    new Date(fechaISO),
    hora,
    urgente ? 'Sí' : 'No',
    meetLink
  ]);

  SpreadsheetApp.flush();

  // Correo confirmación
  var fechaBonita = _formatearFechaBonita(fechaISO, hora);
  var htmlBody =
    "<p>Hola " + _esc_(agNombre) + ",</p>" +
    "<p>Tu reunión ha sido agendada con <b>" + _esc_(nombreTutor) + "</b>.</p>" +
    "<p><b>Cuándo:</b> " + _esc_(fechaBonita) + "</p>" +
    (meetLink ? "<p><b>Enlace Meet:</b> <a href='" + meetLink + "' target='_blank'>" + meetLink + "</a></p>" : "") +
    "<p>Saludos,<br/>Programa de Tutorías</p>";

  var ccList = [correoTutor];
  if (EMAIL_OFICIAL) ccList.push(EMAIL_OFICIAL);

  MailApp.sendEmail({
    to: agEmail,
    cc: ccList.join(','),
    subject: "Confirmación de reunión — " + nombreTutor,
    htmlBody: htmlBody
  });

  return { ok: true, nombreTutor: nombreTutor, meetLink: meetLink };
  } catch (e) {
    return { ok:false, msg: (e && e.message) ? e.message : 'No se pudo agendar la reunión.' };
  } finally {
    lock.releaseLock();
  }
}
