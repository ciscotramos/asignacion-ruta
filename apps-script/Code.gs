/**
 * Asistencia y salida a reparto - v2 (roles: transportista / administrador)
 *
 * - Sin cuentas Google: se publica como "Ejecutar como: yo" y acceso "Cualquier persona".
 *   La seguridad es código + clave (cifrada) y un token de sesión que el servidor valida en cada llamada.
 * - Lo que marcan los transportistas durante el día vive en PropertiesService (no en el Sheet).
 * - Al pulsar INICIAR RUTA el administrador escribe en el Sheet: Registro, Cierres y la hoja "Dia yyyy-mm-dd".
 *
 * PRIMER USO: ejecuta una vez la función  inicializar()  y mira el "Registro de ejecución":
 * ahí salen las claves iniciales de ADM1, ADM2 y de cada transporte (luego se pueden restablecer desde el panel).
 */

const TZ = 'America/Lima';
const NOMBRE_SHEET = 'Asistencia_AR_base';
const SHEET_ID = '1qPh8_PIllsLEtJfs6ivp7R44OtGPNlUY1FpikrjKLI8';
const ADMINS = ['ADM1', 'ADM2'];
const MAX_AR = 5;

const CAB_ACCESOS = ['Codigo', 'Rol', 'Nombre', 'Salt', 'Hash', 'Activo', 'Clave'];
const CAB_REGISTRO = ['Fecha', 'Hora', 'Ruta', 'Rol', 'DNI', 'Nombre', 'Estado', 'Nota', 'Autorizo'];
const CAB_CIERRES = ['Fecha', 'Ruta', 'Responsable', 'AR_Presentes', 'AR_Requeridos', 'Hora_Finalizo', 'Hora_Inicio', 'Salida_Incompleta_Autorizada_Por', 'Iniciada_Por', 'Notas'];
const CAB_PADRON = ['DNI', 'Nombre', 'Fuente', 'Fecha'];
const CAB_PERSONAL = ['DNI', 'Nombre', 'Cargo', 'Ruta', 'Activo'];   // una sola hoja para todo el personal
const CAB_RUTAS = ['Ruta', 'AR_Requeridos'];
const ACERCAMIENTO = 'ACERCAMIENTO';   // función del conductor de la movilidad de personal (no es ruta de reparto)                           // solo datos del transporte
const CAB_DIA = ['RUTA', 'RESPONSABLE', 'AR 1', 'AR 2', 'AR 3', 'AR 4', 'AR 5', 'HORA SALIDA', 'OBSERVACION'];
const CAB_MES = ['FECHA'].concat(CAB_DIA);   // hoja «Mes aaaa-mm»: una fila por ruta que salió, todo el mes en una sola pestaña
const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SETIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
/** Hoja del mes (la crea del tamaño justo si no existe). */
function hojaMes_(fecha) {
  const nom = 'Mes ' + fecha.slice(0, 7);
  let sh = ss_().getSheetByName(nom);
  if (sh) return sh;
  sh = ss_().insertSheet(nom);
  const n = CAB_MES.length;
  if (sh.getMaxColumns() > n) sh.deleteColumns(n + 1, sh.getMaxColumns() - n);   // sin columnas de sobra
  if (sh.getMaxRows() > 60) sh.deleteRows(61, sh.getMaxRows() - 60);               // crece solo al agregar filas
  sh.getRange(1, 1, sh.getMaxRows(), n).setNumberFormat('@');
  sh.getRange(1, 1).setValue('ASISTENCIA DE AUXILIARES DE REPARTO - ' + MESES[Number(fecha.slice(5, 7)) - 1] + ' ' + fecha.slice(0, 4)).setFontWeight('bold').setFontSize(13);
  sh.getRange(2, 1, 1, n).setValues([CAB_MES]).setFontWeight('bold').setBackground('#D9E2F3');
  sh.setFrozenRows(2);
  return sh;
}

/* ===================== Acceso al Sheet ===================== */

let _ss = null;
function ss_() {
  if (_ss) return _ss;
  let s = null;
  try { s = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (!s && SHEET_ID) s = SpreadsheetApp.openById(SHEET_ID);
  if (!s) {
    const it = DriveApp.getFilesByName(NOMBRE_SHEET);
    while (it.hasNext()) {
      const f = it.next();
      if (f.getMimeType() === MimeType.GOOGLE_SHEETS) { s = SpreadsheetApp.openById(f.getId()); break; }
    }
  }
  if (!s) throw new Error('No encuentro el Google Sheet "' + NOMBRE_SHEET + '".');
  _ss = s;
  return s;
}

function leer_(nombre) {
  const sh = ss_().getSheetByName(nombre);
  if (!sh) return [];
  const v = sh.getDataRange().getDisplayValues();
  const cab = v[0];
  return v.slice(1).map((r, k) => [r, k + 2]).filter(x => x[0].some(c => c !== '')).map(x => {
    const r = x[0], o = { _fila: x[1] };
    cab.forEach((c, i) => o[c] = String(r[i]).trim());
    return o;
  });
}

/** Reescribe una hoja completa: fn recibe la matriz (con cabecera) y devuelve la nueva matriz. Todo como texto. */
function reescribir_(nombre, fn) {
  const sh = ss_().getSheetByName(nombre);
  let v = sh.getDataRange().getDisplayValues();
  let n = v[0].length;
  // En Rutas, las columnas «(auto)» son fórmulas: no se tocan (solo se reescriben las columnas anteriores).
  if (nombre === 'Rutas') { const k = v[0].findIndex(c => REF_RUTAS.indexOf(c) >= 0); if (k > 0) { n = k; v = v.map(r => r.slice(0, n)); } }
  v = fn(v).filter((r, i) => i === 0 || r.slice(0, n).some(c => c !== ''));
  v = v.map(r => { const x = r.slice(0, n); while (x.length < n) x.push(''); return x; });
  sh.getRange(1, 1, sh.getMaxRows(), n).clearContent();
  sh.getRange(1, 1, v.length, n).setNumberFormat('@').setValues(v);
}

function hoja_(nombre, cab) {
  let sh = ss_().getSheetByName(nombre);
  if (!sh) {
    sh = ss_().insertSheet(nombre);
    sh.getRange(1, 1, 1, cab.length).setNumberFormat('@').setValues([cab]).setFontWeight('bold').setBackground('#D9E2F3');
    sh.setFrozenRows(1);
  }
  return sh;
}

function agregar_(sh, filas) {
  if (!filas.length) return;
  const r = sh.getLastRow() + 1;
  const falta = r + filas.length - 1 - sh.getMaxRows();
  if (falta > 0) sh.insertRowsAfter(sh.getMaxRows(), falta);
  sh.getRange(r, 1, filas.length, filas[0].length).setNumberFormat('@').setValues(filas);
}

function quitarFilas_(sh, fecha, ruta, colFecha, colRuta) {
  if (sh.getLastRow() < 2) return;
  const v = sh.getDataRange().getDisplayValues();
  const keep = v.filter((r, i) => i === 0 || !(r[colFecha] === fecha && r[colRuta] === ruta));
  if (keep.length === v.length) return;
  sh.clearContents();
  sh.getRange(1, 1, keep.length, keep[0].length).setNumberFormat('@').setValues(keep);
}

/* ===================== Utilidades ===================== */

function hoy_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function hora_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm:ss'); }
function clave_(r) { const s = String(r || '').trim().toUpperCase(); return s === '6058' ? 'ANEXO' : s; }
function props_() { return PropertiesService.getScriptProperties(); }
function cache_() { return CacheService.getScriptCache(); }

function conLock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}

function hash_(salt, clave) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + clave, Utilities.Charset.UTF_8));
}
function claveAzar_() { return String(Math.floor(1000 + Math.random() * 9000)); }

/* ===================== Configuración (Sheet) con caché corta ===================== */

function cfg_() {
  const h = cache_().get('CFG');
  if (h) return JSON.parse(h);
  migrarUnificado_();
  migrarCargo_();
  const personal = {}, avisos = [];
  const rutas = [], rutaDe = {};
  leer_('Rutas').forEach(r => { if (!r.Ruta) return; rutas.push({ ruta: r.Ruta, chofer: '', req: Number(r.AR_Requeridos) || 0 }); rutaDe[clave_(r.Ruta)] = r.Ruta; });
  const habit = {};
  rutas.forEach(r => habit[r.ruta] = []);
  const porRuta = {};
  const filaDe = {};
  leer_('Personal').forEach((p, k) => {
    if (!p.DNI) return;
    if (filaDe[p.DNI]) { avisos.push('El DNI ' + p.DNI + ' (' + p.Nombre + ') está repetido en la hoja Personal (filas ' + filaDe[p.DNI] + ' y ' + p._fila + '). Se usa solo la fila ' + filaDe[p.DNI] + '; borra la otra.'); return; }
    filaDe[p.DNI] = p._fila;
    const cargo = String(p.Cargo || '').toUpperCase() === 'CHOFER' ? 'CONDUCTOR' : String(p.Cargo || '').toUpperCase();
    const o = { dni: p.DNI, nombre: p.Nombre, cargo: cargo, activo: String(p.Activo || '').toUpperCase() === 'SI' };
    personal[p.DNI] = o;
    const rt = String(p.Ruta || '').trim();
    if (!rt || !o.activo || clave_(rt) === 'RESERVA') return;
    if (clave_(rt) === ACERCAMIENTO) {
      if (cargo === 'CONDUCTOR') o.funcion = ACERCAMIENTO;
      else avisos.push(o.nombre + ' (DNI ' + o.dni + ') tiene «ACERCAMIENTO», que solo aplica a conductores.');
      return;
    }
    const ru = rutaDe[clave_(rt)];
    if (!ru && /[,;\/&]|\s\S/.test(rt)) { avisos.push(o.nombre + ' (DNI ' + o.dni + ') tiene más de una ruta («' + rt + '»). Cada colaborador solo puede tener una.'); return; }
    if (!ru) { avisos.push(o.nombre + ' (DNI ' + o.dni + ') tiene la ruta «' + rt + '», que no existe en la hoja Rutas.'); return; }
    if (cargo === 'AUXILIAR') habit[ru].push(o.dni);
    else if (cargo === 'CONDUCTOR' || cargo === 'SUPERVISOR') (porRuta[ru] = porRuta[ru] || []).push(o.dni);
  });
  rutas.forEach(r => {
    const l = porRuta[r.ruta] || [];
    const cond = l.filter(d => personal[d].cargo === 'CONDUCTOR');
    r.chofer = cond[0] || l[0] || '';
    if (!r.chofer) avisos.push('La ruta ' + r.ruta + ' no tiene conductor responsable (columna Ruta de la hoja Personal).');
    if (l.length > 1) avisos.push('La ruta ' + r.ruta + ' tiene ' + l.length + ' responsables en la hoja Personal; se usa ' + personal[r.chofer].nombre + '.');
    if (habit[r.ruta].length > r.req) avisos.push('La ruta ' + r.ruta + ' tiene ' + habit[r.ruta].length + ' auxiliares fijos y requiere ' + r.req + '.');
  });
  const o = { personal: personal, rutas: rutas, habit: habit, avisosCfg: avisos };
  try { refRutas_(rutas, personal); } catch (e) { Logger.log('refRutas: ' + e.message); }
  try { reglasHoja_(rutas); } catch (e) { Logger.log('reglasHoja: ' + e.message); }
  cache_().put('CFG', JSON.stringify(o), 600);
  return o;
}

/** Columnas de referencia en la hoja Rutas: son FÓRMULAS que leen la hoja Personal, así se actualizan solas
 *  al instante (al agregar un conductor, cambiar una ruta o crear un código), sin depender del sistema.
 *  Responsable = el CONDUCTOR activo con esa ruta; si no hay, el SUPERVISOR (caso ANEXO). En blanco si nadie la tiene. */
const REF_RUTAS = ['DNI responsable (auto)', 'Responsable (auto)'];
function refRutas_(rutas, personal, forzar) {
  if (!forzar && cache_().get('REF_OK')) return;   // ya verificadas hace poco
  const sh = ss_().getSheetByName('Rutas'); if (!sh) return;
  const shP = ss_().getSheetByName('Personal'); if (!shP) return;
  const cabP = shP.getRange(1, 1, 1, shP.getLastColumn()).getDisplayValues()[0];
  const L = n => { let s = '', x = cabP.indexOf(n) + 1; if (x < 1) return ''; while (x > 0) { const m = (x - 1) % 26; s = String.fromCharCode(65 + m) + s; x = Math.floor((x - 1) / 26); } return s; };
  const D = L('DNI'), N = L('Nombre'), C = L('Cargo'), R = L('Ruta'), A = L('Activo');
  if (!D || !N || !C || !R || !A) return;
  const cab = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0];
  const iR = cab.indexOf('Ruta'); if (iR < 0) return;
  let iD = cab.indexOf(REF_RUTAS[0]), iN = cab.indexOf(REF_RUTAS[1]);
  if (iD < 0 || iN !== iD + 1) {   // las dos columnas juntas, al final
    if (iD >= 0) sh.getRange(1, iD + 1, sh.getMaxRows(), 1).clearContent();
    if (iN >= 0) sh.getRange(1, iN + 1, sh.getMaxRows(), 1).clearContent();
    iD = Math.max(sh.getLastColumn(), iR + 2); iN = iD + 1;
  }
  if (iN + 1 > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), iN + 1 - sh.getMaxColumns());
  const col = n => { let s = '', x = n + 1; while (x > 0) { const m = (x - 1) % 26; s = String.fromCharCode(65 + m) + s; x = Math.floor((x - 1) / 26); } return s; };
  const RU = col(iR), DC = col(iD);
  const P = c => 'Personal!$' + c + '$2:$' + c;
  const fD = '={"' + REF_RUTAS[0] + '";BYROW(' + RU + '2:' + RU + ',LAMBDA(r,IF(TRIM(r)="","",IFERROR(INDEX(SORT(FILTER({' + P(D) + ',IF(' + P(C) + '="CONDUCTOR",1,2)},' +
    'TRIM(' + P(R) + ')=TRIM(r),UPPER(' + P(A) + ')="SI",(' + P(C) + '="CONDUCTOR")+(' + P(C) + '="SUPERVISOR")),2,TRUE),1,1),""))))}';
  const fN = '={"' + REF_RUTAS[1] + '";BYROW(' + DC + '2:' + DC + ',LAMBDA(d,IF(d="","",IFERROR(INDEX(FILTER(' + P(N) + ',' + P(D) + '=d),1),""))))}';
  const actual = sh.getRange(1, iD + 1, 1, 2).getFormulas()[0];
  const sig = fD + '|' + fN;
  if (!forzar && actual[0] && actual[1] && props_().getProperty('REF_RUTAS_F') === sig) { cache_().put('REF_OK', '1', 3600); return; }   // ya están puestas
  sh.getRange(1, iD + 1, sh.getMaxRows(), 2).clearContent();   // libera espacio para que las fórmulas se extiendan
  sh.getRange(1, iD + 1).setFormula(fD);
  sh.getRange(1, iN + 1).setFormula(fN);
  props_().setProperty('REF_RUTAS_F', sig);
  cache_().put('REF_OK', '1', 3600);
  try { sh.getRange(1, iD + 1, 1, 2).setFontWeight('bold').setBackground('#EEF1F3').setFontColor('#5A6A74'); sh.getRange(2, iD + 1, sh.getMaxRows() - 1, 2).setFontColor('#3D4D57'); } catch (e) {}
}

/* ===================== Controles en el Sheet ===================== *
 * Hoja Personal: listas desplegables (Ruta, Cargo, Activo) para no escribir rutas inexistentes ni dos rutas en una celda,
 * y colores automáticos: rojo = DNI repetido o dos responsables en la misma ruta; ámbar = más auxiliares fijos que los requeridos.
 * Hoja Rutas: código repetido en rojo. Se reaplica solo cuando cambia la lista de rutas. */
function reglasHoja_(rutas, forzar) {
  const lista = rutas.map(r => r.ruta);
  const sig = 'v1|' + lista.join(',');
  const pr = props_();
  if (!forzar && pr.getProperty('REGLAS_HOJA') === sig) return;
  const sh = ss_().getSheetByName('Personal'); if (!sh) return;
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  const col = n => cab.indexOf(n) + 1;
  const L = n => { let s = '', x = col(n); while (x > 0) { const m = (x - 1) % 26; s = String.fromCharCode(65 + m) + s; x = Math.floor((x - 1) / 26); } return s; };
  if (!col('DNI') || !col('Ruta') || !col('Cargo') || !col('Activo')) return;
  const filas = Math.max(1000, sh.getLastRow() + 500);
  if (sh.getMaxRows() < filas + 1) sh.insertRowsAfter(sh.getMaxRows(), filas + 1 - sh.getMaxRows());
  const dv = (vals, ayuda) => SpreadsheetApp.newDataValidation().requireValueInList(vals, true).setAllowInvalid(false).setHelpText(ayuda).build();
  sh.getRange(2, col('Ruta'), filas, 1).setDataValidation(dv(['Reserva'].concat(lista).concat([ACERCAMIENTO]),
    'Elige UNA ruta de la lista (o Reserva / ACERCAMIENTO). Cada colaborador solo puede tener una ruta.'));
  sh.getRange(2, col('Cargo'), filas, 1).setDataValidation(dv(['AUXILIAR', 'CONDUCTOR', 'SUPERVISOR'], 'AUXILIAR, CONDUCTOR o SUPERVISOR.'));
  sh.getRange(2, col('Activo'), filas, 1).setDataValidation(dv(['SI', 'NO'], 'SI o NO.'));
  // DNI como TEXTO: así no se pierden los ceros de adelante (00488463) al escribirlos a mano.
  sh.getRange(2, col('DNI'), filas, 1).setNumberFormat('@');
  arreglarDni_(sh, col('DNI'));

  const A = L('DNI'), C = L('Cargo'), D = L('Ruta'), E = L('Activo');
  const ult = L(cab[cab.length - 1]) ;
  const rango = sh.getRange('A2:' + ult + (filas + 1));
  const marca = 'N("TR")=0';   // identifica las reglas creadas por el sistema
  const ok = '$' + E + '2="SI"';
  const resp = 'COUNTIFS($' + D + '$2:$' + D + ',$' + D + '2,$' + C + '$2:$' + C + ',"CONDUCTOR",$' + E + '$2:$' + E + ',"SI")+COUNTIFS($' + D + '$2:$' + D + ',$' + D + '2,$' + C + '$2:$' + C + ',"SUPERVISOR",$' + E + '$2:$' + E + ',"SI")';
  const reglas = [
    ['=AND(' + marca + ',$' + A + '2<>"",COUNTIF($' + A + '$2:$' + A + ',$' + A + '2)>1)', '#F8CFCF', '#7A1F17'],
    ['=AND(' + marca + ',' + ok + ',$' + D + '2<>"",$' + D + '2<>"Reserva",$' + D + '2<>"' + ACERCAMIENTO + '",OR($' + C + '2="CONDUCTOR",$' + C + '2="SUPERVISOR"),' + resp + '>1)', '#F8CFCF', '#7A1F17'],
    ['=AND(' + marca + ',' + ok + ',$' + C + '2="AUXILIAR",$' + D + '2<>"",$' + D + '2<>"Reserva",COUNTIFS($' + D + '$2:$' + D + ',$' + D + '2,$' + C + '$2:$' + C + ',"AUXILIAR",$' + E + '$2:$' + E + ',"SI")>IFERROR(VLOOKUP($' + D + '2,INDIRECT("Rutas!A2:B"),2,FALSE),99))', '#FFE9C2', '#5C3A00']
  ].map(x => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(x[0]).setBackground(x[1]).setFontColor(x[2]).setRanges([rango]).build());
  const propias = r => { try { return (r.getBooleanCondition().getCriteriaValues()[0] || '').toString().indexOf('N("TR")') >= 0; } catch (e) { return false; } };
  sh.setConditionalFormatRules(sh.getConditionalFormatRules().filter(r => !propias(r)).concat(reglas));

  const shr = ss_().getSheetByName('Rutas');
  if (shr) {
    const rr = shr.getRange('A2:A' + Math.max(200, shr.getLastRow() + 100));
    const dup = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(' + marca + ',$A2<>"",COUNTIF($A$2:$A,$A2)>1)').setBackground('#F8CFCF').setFontColor('#7A1F17').setRanges([rr]).build();
    shr.setConditionalFormatRules(shr.getConditionalFormatRules().filter(r => !propias(r)).concat([dup]));
  }
  pr.setProperty('REGLAS_HOJA', sig);
}

/** DNI que el Sheet guardó como número (perdió los ceros de adelante): se completa a 8 dígitos como texto. */
function arreglarDni_(sh, c) {
  const n = sh.getLastRow() - 1; if (n < 1) return 0;
  const rg = sh.getRange(2, c, n, 1), v = rg.getValues();
  let k = 0;
  const out = v.map(r => { const x = r[0];
    if (typeof x === 'number' && x > 0 && String(x).length < 8) { k++; return [('00000000' + x).slice(-8)]; }
    return [x]; });
  if (k) { rg.setNumberFormat('@'); rg.setValues(out); }
  return k;
}

/** Al editar la hoja Personal: aviso emergente si la fila queda con un problema (no bloquea la edición). */
function avisoEdicionPersonal_(e) {
  const sh = e.range.getSheet();
  const v = sh.getDataRange().getDisplayValues(), cab = v[0];
  const iD = cab.indexOf('DNI'), iN = cab.indexOf('Nombre'), iC = cab.indexOf('Cargo'), iR = cab.indexOf('Ruta'), iA = cab.indexOf('Activo');
  if (iD < 0 || iR < 0) return;
  const req = {}; leer_('Rutas').forEach(r => req[clave_(r.Ruta)] = Number(r.AR_Requeridos) || 0);
  const msgs = [];
  for (let f = e.range.getRow(); f < e.range.getRow() + e.range.getNumRows() && f <= v.length; f++) {
    if (f < 2) continue;
    const r = v[f - 1], dni = String(r[iD]).trim(), cg = String(r[iC] || '').toUpperCase(), rt = String(r[iR] || '').trim(), act = String(r[iA] || '').toUpperCase() === 'SI';
    if (!dni) continue;
    const otras = v.map((x, k) => k + 1).filter(k => k > 1 && k !== f && String(v[k - 1][iD]).trim() === dni);
    if (otras.length) msgs.push('El DNI ' + dni + ' ya está en la fila ' + otras[0] + '. Cada colaborador debe aparecer una sola vez.');
    if (!act || !rt || clave_(rt) === 'RESERVA' || clave_(rt) === ACERCAMIENTO) continue;
    if (!(clave_(rt) in req)) { msgs.push('La ruta «' + rt + '» no existe en la hoja Rutas.'); continue; }
    const mismos = v.filter((x, k) => k > 0 && k !== f - 1 && clave_(x[iR]) === clave_(rt) && String(x[iA] || '').toUpperCase() === 'SI');
    if (cg === 'CONDUCTOR' || cg === 'SUPERVISOR') {
      const o = mismos.find(x => ['CONDUCTOR', 'SUPERVISOR'].indexOf(String(x[iC]).toUpperCase()) >= 0);
      if (o) msgs.push('La ruta ' + rt + ' ya tiene responsable: ' + o[iN] + '. Solo puede haber uno: quita la ruta a uno de los dos.');
    } else if (cg === 'AUXILIAR') {
      const n = mismos.filter(x => String(x[iC]).toUpperCase() === 'AUXILIAR').length + 1;
      if (n > req[clave_(rt)]) msgs.push('La ruta ' + rt + ' quedaría con ' + n + ' auxiliares fijos y requiere ' + req[clave_(rt)] + '.');
    }
  }
  if (msgs.length) ss_().toast(msgs.slice(0, 3).join('\n'), '⚠️ TuRuta: revisa la hoja Personal', 12);
}

/**
 * Migración automática (una sola vez): pasa la ruta fija de cada auxiliar (AR_Habitual) y el responsable de cada
 * transporte (Rutas.DNI_Chofer) a la nueva columna «Ruta» de la hoja Personal. Antes deja respaldos ocultos.
 */
function migrarUnificado_() {
  const ss = ss_(), shP = ss.getSheetByName('Personal'), shR = ss.getSheetByName('Rutas');
  if (!shP || !shR) return;
  if (cache_().get('MIG_OK')) return;   // ya revisado hace poco: no vuelve a leer las hojas
  const cabP = shP.getRange(1, 1, 1, Math.max(1, shP.getLastColumn())).getDisplayValues()[0];
  const cabR = shR.getRange(1, 1, 1, Math.max(1, shR.getLastColumn())).getDisplayValues()[0];
  if (cabP.indexOf('Ruta') >= 0 && cabR.indexOf('DNI_Chofer') < 0) { cache_().put('MIG_OK', '1', 21600); return; }
  const vP = shP.getDataRange().getDisplayValues(), vR = shR.getDataRange().getDisplayValues();
  const yaP = vP[0].indexOf('Ruta') >= 0, yaR = vR[0].indexOf('DNI_Chofer') < 0;
  if (yaP && yaR) return;
  conLockSiNo_(() => {
    const hoy = hoy_();
    const respaldo = (nombre, v) => {
      if (!v.length) return;
      let n = 'Respaldo ' + nombre + ' ' + hoy, k = 2;
      while (ss.getSheetByName(n)) n = 'Respaldo ' + nombre + ' ' + hoy + ' (' + (k++) + ')';
      const sh = ss.insertSheet(n);
      const w = Math.max.apply(null, v.map(r => r.length));
      sh.getRange(1, 1, v.length, w).setNumberFormat('@').setValues(v.map(r => { const x = r.slice(); while (x.length < w) x.push(''); return x; }));
      try { sh.hideSheet(); } catch (e) {}
    };
    const ruta = {};
    const cR = vR[0];
    if (!yaR) vR.slice(1).forEach(r => { const d = String(r[cR.indexOf('DNI_Chofer')] || '').trim(); if (d) ruta[d] = String(r[cR.indexOf('Ruta')]).trim(); });
    const shH = ss.getSheetByName('AR_Habitual');
    const vH = shH ? shH.getDataRange().getDisplayValues() : [];
    vH.slice(1).forEach(r => { const d = String(r[1] || '').trim(); if (d && !ruta[d]) ruta[d] = String(r[0]).trim(); });
    respaldo('Personal', vP); respaldo('Rutas', vR); if (vH.length) respaldo('AR_Habitual', vH);
    if (!yaP) {
      const c = vP[0], ix = n => c.indexOf(n);
      const filas = [CAB_PERSONAL].concat(vP.slice(1).filter(r => r.some(x => x !== '')).map(r =>
        [r[ix('DNI')], r[ix('Nombre')], r[ix('Cargo')], ruta[String(r[ix('DNI')]).trim()] || '', ix('Activo') >= 0 ? r[ix('Activo')] : 'SI']));
      shP.clearContents();
      shP.getRange(1, 1, filas.length, CAB_PERSONAL.length).setNumberFormat('@').setValues(filas);
      try { shP.getRange(1, 1, 1, CAB_PERSONAL.length).setFontWeight('bold').setBackground('#D9E2F3'); shP.setFrozenRows(1); } catch (e) {}
    }
    if (!yaR) {
      const filas = [CAB_RUTAS].concat(vR.slice(1).filter(r => r.some(x => x !== '')).map(r => [r[cR.indexOf('Ruta')], r[cR.indexOf('AR_Requeridos')]]));
      shR.clearContents();
      shR.getRange(1, 1, filas.length, CAB_RUTAS.length).setNumberFormat('@').setValues(filas);
      try { shR.getRange(1, 1, 1, CAB_RUTAS.length).setFontWeight('bold').setBackground('#D9E2F3'); } catch (e) {}
    }
    if (shH) { try { ss.deleteSheet(shH); } catch (e) { try { shH.setName('AR_Habitual (ya no se usa)'); shH.hideSheet(); } catch (e2) {} } }
    Logger.log('Migración: la hoja Personal ahora tiene la columna Ruta. Respaldos ocultos creados.');
  });
}
/** Usa el bloqueo si no lo tenemos ya (evita esperar por un bloqueo propio). */
function conLockSiNo_(fn) {
  const l = LockService.getScriptLock();
  if (l.hasLock && l.hasLock()) return fn();
  return conLock_(fn);
}
/** Cambia filas de la hoja Personal por nombre de columna. fn(fila, get, set) para cada fila.
 *  Rápido: solo se escriben las filas que cambiaron (y la nueva al final), no la hoja completa. */
function editarPersonal_(fn, nueva) {
  const sh = ss_().getSheetByName('Personal');
  const v = sh.getDataRange().getDisplayValues();
  const c = v[0], ix = n => c.indexOf(n);
  const get = (r, n) => ix(n) >= 0 ? String(r[ix(n)] || '').trim() : '';
  const set = (r, n, x) => { if (ix(n) >= 0) r[ix(n)] = x; };
  for (let i = 1; i < v.length; i++) {
    const antes = v[i].join('\u0001');
    fn(v[i], get, set);
    if (v[i].join('\u0001') !== antes) sh.getRange(i + 1, 1, 1, c.length).setNumberFormat('@').setValues([v[i]]);
  }
  if (nueva) {
    const r = c.map(() => ''); Object.keys(nueva).forEach(k => set(r, k, nueva[k]));
    let f = v.length + 1;
    while (f > 2 && !v[f - 2].some(x => x !== '')) f--;   // primera fila vacía al final
    if (f > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 10);
    sh.getRange(f, 1, 1, c.length).setNumberFormat('@').setValues([r]);
  }
}

// Renombra el cargo antiguo CHOFER a CONDUCTOR en la hoja Personal (una sola vez, automático).
function migrarCargo_() {
  if (cache_().get('CARGO_OK')) return;
  const sh = ss_().getSheetByName('Personal');
  if (!sh) return;
  cache_().put('CARGO_OK', '1', 21600);
  const v = sh.getDataRange().getDisplayValues();
  const k = v[0].indexOf('Cargo');
  if (k < 0) return;
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][k]).trim().toUpperCase() === 'CHOFER') {
      const cel = sh.getRange(i + 1, k + 1, 1, 1);
      cel.setNumberFormat('@'); cel.setValues([['CONDUCTOR']]);
    }
  }
}
function limpiarCfg_() { cache_().remove('CFG'); cambio_('', true); }
/**
 * Activador simple: si alguien edita a mano las hojas de configuración (Personal, Rutas, Accesos),
 * se borra la caché para que la app tome los cambios al instante (sin esperar 10 minutos).
 */
function onEdit(e) {
  try {
    const n = e && e.range ? e.range.getSheet().getName() : '';
    if (['Personal', 'Rutas', 'Accesos'].indexOf(n) >= 0) { limpiarCfg_(); if (n !== 'Accesos') cfg_(); else revisarSesiones_(); }
    if (n === 'Personal') { try { const sh = e.range.getSheet(), c = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].indexOf('DNI') + 1; if (c) { sh.getRange(2, c, sh.getMaxRows() - 1, 1).setNumberFormat('@'); arreglarDni_(sh, c); } } catch (x) {} avisoEdicionPersonal_(e); }   // relee y actualiza los nombres de referencia en Rutas
  } catch (err) { /* nunca interrumpir la edición */ }
}
/**
 * EJECUTAR UNA VEZ desde el editor: pasa las hojas antiguas «Dia aaaa-mm-dd» a su hoja «Mes aaaa-mm» y las elimina.
 * No se pierde nada: cada fila se copia con su fecha (y además todo sigue en Registro y Cierres).
 */
function unirHojasDia() {
  const ss = ss_();
  const dias = ss.getSheets().filter(s => /^Dia \d{4}-\d{2}-\d{2}$/.test(s.getName()))
    .sort((a, b) => a.getName().localeCompare(b.getName()));
  let filas = 0;
  dias.forEach(sh => {
    const fecha = sh.getName().slice(4);
    const v = sh.getLastRow() > 2 ? sh.getRange(3, 1, sh.getLastRow() - 2, CAB_DIA.length).getDisplayValues().filter(r => r.some(x => x !== '')) : [];
    if (v.length) { agregar_(hojaMes_(fecha), v.map(r => [fecha.split('-').reverse().join('/')].concat(r))); filas += v.length; }
    ss.deleteSheet(sh);
  });
  Logger.log('Listo: ' + dias.length + ' hojas «Dia» pasadas a su hoja «Mes» (' + filas + ' filas).');
}

/** Ejecutar desde el editor si cambiaste las hojas y no ves los cambios en la app. */
function aplicarCambiosHoja() {
  limpiarCfg_();
  props_().deleteProperty('REGLAS_HOJA');   // vuelve a poner listas desplegables y colores de control
  const c = cfg_();
  try { refRutas_(c.rutas, c.personal, true); } catch (e) { Logger.log('Rutas (auto): ' + e.message); }   // aquí también se hace la migración a la hoja única Personal (si falta)
  Logger.log('Listo. Personal: ' + Object.keys(c.personal).length + ' colaboradores | Rutas: ' + c.rutas.length + '.');
  (c.avisosCfg || []).forEach(t => Logger.log('Revisar: ' + t));
}
function rutaCfg_(c, ruta) {
  const r = c.rutas.find(x => x.ruta === ruta);
  if (!r) throw new Error(c.todas && c.todas.some(x => x.ruta === ruta) ? 'La ruta ' + ruta + ' no está programada hoy.' : 'Ruta no existe: ' + ruta);
  return r;
}
function nombre_(c, dni) { return c.personal[dni] ? c.personal[dni].nombre : dni; }

/* ===================== Estado del día (PropertiesService) ===================== */

function estadoInicial_(c, ruta) {
  const r = rutaCfg_(c, ruta);
  return { chofer: r.chofer, ar: (c.habit[ruta] || []).slice(), marca: {}, final: '', ini: '', aut: '', ingreso: '', quien: '', faltas: [], notas: [] };
}
function getEstado_(c, fecha, ruta) {
  const s = props_().getProperty('E_' + fecha + '_' + ruta);
  return s ? JSON.parse(s) : estadoInicial_(c, ruta);
}
function setEstado_(fecha, ruta, st) { props_().setProperty('E_' + fecha + '_' + ruta, JSON.stringify(st)); cambio_(ruta); }
function getAvisos_(fecha) { const s = props_().getProperty('AV_' + fecha); return s ? JSON.parse(s) : []; }
function setAvisos_(fecha, a) { props_().setProperty('AV_' + fecha, JSON.stringify(a.slice(-60))); cambio_(); }
function getAus_(fecha) { const s = props_().getProperty('AUS_' + fecha); return s ? JSON.parse(s) : {}; }
function setAus_(fecha, a) { props_().setProperty('AUS_' + fecha, JSON.stringify(a)); cambio_(); }

/* ===================== Actualización rápida (marcas de cambio) =====================
 * Cada cambio deja una marca nueva en la caché: VG (cualquier cambio, para el administrador),
 * VR_<ruta> (cambios de esa ruta, para su transportista) y VC (Personal, Rutas o programación, para todos).
 * Las pantallas preguntan con version() si su marca cambió: es una consulta liviana que no lee hojas
 * ni propiedades. Los datos completos se descargan solo cuando algo cambió. */
function cambio_(ruta, cfg) {
  try {
    const t = Date.now().toString(36) + Math.random().toString(36).slice(2, 6), o = { VG: t };
    if (ruta) o['VR_' + clave_(ruta)] = t;
    if (cfg) o.VC = t;
    cache_().putAll(o, 21600);
  } catch (e) { /* si falla, el respaldo periódico de la pantalla igual actualiza */ }
}
/** Consulta liviana: devuelve la marca de cambios que le corresponde a la sesión (incluye la fecha: al cambiar de día también cambia). */
function version(token) {
  const ch = cache_();
  const s = token ? ch.get('S_' + token) : null;
  const s2 = s || (token ? restaurarSesion_(token) : null);
  if (!s2) throw new Error('SESION: tu sesión venció, ingresa de nuevo.');
  const o = JSON.parse(s2), f = hoy_();
  if (o.rol === 'ADMIN') return f + '|' + (ch.get('VG') || '0');
  const k = 'VR_' + clave_(o.codigo), v = ch.getAll([k, 'VC']);
  return f + '|' + (v[k] || '0') + '|' + (v.VC || '0');
}

function aviso_(fecha, ruta, tipo, texto) {
  const a = getAvisos_(fecha);
  const id = a.length ? a[a.length - 1].id + 1 : 1;
  a.push({ id: id, hora: hora_().slice(0, 5), ruta: ruta, tipo: tipo, texto: texto, leido: tipo === 'INFO' });
  setAvisos_(fecha, a);
  if (tipo !== 'INFO' && fecha === hoy_()) enviarPush_('TuRuta | Ruta ' + ruta, texto);
}

/* ---------- Notificaciones push a los administradores (Firebase Cloud Messaging, gratuito) ----------
 * Configuración: en Apps Script > Configuración del proyecto > Propiedades del script, agrega
 *   FCM_CLAVE = todo el contenido del archivo JSON de la cuenta de servicio de Firebase.
 * Sin esa propiedad no se envía nada (el sistema funciona igual). Para probar: ejecuta probarPush() en el editor. */
function pushLista_() { try { return JSON.parse(props_().getProperty('PUSH_TOKENS') || '{}'); } catch (e) { return {}; } }
function pushGuardar_(l) {
  const ks = Object.keys(l).sort((a, b) => l[b].t - l[a].t);
  ks.slice(40).forEach(k => delete l[k]);   // como máximo 40 celulares
  props_().setProperty('PUSH_TOKENS', JSON.stringify(l));
}
/** La APK registra el celular del administrador para recibir avisos con la app cerrada. */
function registrarPush(token, fcm) {
  const s = sesion_(token, 'ADMIN');
  fcm = String(fcm || '');
  if (fcm.length < 20 || fcm.length > 400) return false;
  const l = pushLista_(); l[fcm] = { quien: s.codigo, t: Date.now() }; pushGuardar_(l);
  return true;
}
/** Al cerrar sesión ese celular deja de recibir avisos. */
function quitarPush(token, fcm) {
  const l = pushLista_(); if (l[fcm]) { delete l[fcm]; pushGuardar_(l); }
  return true;
}
function enviarPush_(titulo, texto) {
  const clave = props_().getProperty('FCM_CLAVE'); if (!clave) return 0;
  const l = pushLista_(), ks = Object.keys(l); if (!ks.length) return 0;
  try {
    const sa = JSON.parse(clave), at = tokenFcm_(sa);
    const url = 'https://fcm.googleapis.com/v1/projects/' + sa.project_id + '/messages:send';
    const rs = UrlFetchApp.fetchAll(ks.map(k => ({
      url: url, method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + at },
      payload: JSON.stringify({ message: { token: k, data: { titulo: titulo, texto: String(texto).slice(0, 300) }, android: { priority: 'HIGH', ttl: '3600s' } } })
    })));
    let ok = 0, borrar = false;
    rs.forEach((r, i) => {
      const c = r.getResponseCode();
      if (c === 200) ok++;
      else if (c === 404 || /UNREGISTERED|registration-token-not-registered/.test(r.getContentText())) { delete l[ks[i]]; borrar = true; }
      else console.warn('push ' + c + ': ' + r.getContentText().slice(0, 200));
    });
    if (borrar) pushGuardar_(l);
    return ok;
  } catch (e) { console.warn('push: ' + e); return 0; }
}
/** Token de acceso de Google para Firebase (se firma con la clave de la cuenta de servicio; dura 1 h). */
function tokenFcm_(sa) {
  const ch = cache_(), c = ch.get('FCM_AT'); if (c) return c;
  const ahora = Math.floor(Date.now() / 1000);
  const b64 = s => Utilities.base64EncodeWebSafe(s).replace(/=+$/, '');
  const cab = b64(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  const cue = b64(JSON.stringify({ iss: sa.client_email, scope: 'https://www.googleapis.com/auth/firebase.messaging', aud: 'https://oauth2.googleapis.com/token', iat: ahora, exp: ahora + 3600 }));
  const firma = b64(Utilities.computeRsaSha256Signature(cab + '.' + cue, sa.private_key));
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', { method: 'post', muteHttpExceptions: true,
    payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: cab + '.' + cue + '.' + firma } });
  const at = JSON.parse(r.getContentText()).access_token;
  if (!at) throw new Error('Firebase no aceptó la clave: ' + r.getContentText().slice(0, 200));
  ch.put('FCM_AT', at, 3000);
  return at;
}
/** Guarda la clave de Firebase (el panel de Propiedades queda en solo lectura cuando hay más de 50).
 *  1) Pega entre las comillas invertidas TODO el contenido del JSON de la cuenta de servicio.
 *  2) Ejecuta configurarFirebase.  3) Vuelve a dejar PEGA_AQUI y guarda: la clave no debe quedar en el código. */
function configurarFirebase() {
  const CLAVE = String.raw`PEGA_AQUI`;
  if (CLAVE.trim() === 'PEGA_AQUI') {
    const c = props_().getProperty('FCM_CLAVE');
    console.log(c ? 'Ya hay una clave guardada (proyecto ' + JSON.parse(c).project_id + ').' : 'Pega primero el contenido del JSON de Firebase entre las comillas invertidas.');
    return;
  }
  let sa;
  try { sa = JSON.parse(CLAVE); } catch (e) { throw new Error('El texto pegado no es el JSON completo de Firebase: ' + e.message); }
  if (!sa.private_key || !sa.client_email || !sa.project_id) throw new Error('Ese JSON no es una clave de cuenta de servicio (falta private_key, client_email o project_id).');
  props_().setProperty('FCM_CLAVE', JSON.stringify(sa));
  cache_().remove('FCM_AT');
  console.log('Listo: clave guardada para el proyecto ' + sa.project_id + '. Ahora borra la clave de esta función (deja PEGA_AQUI) y guarda.');
}
/** Ejecútala una vez desde el editor: autoriza el envío y manda un aviso de prueba a los celulares registrados. */
function probarPush() {
  if (!props_().getProperty('FCM_CLAVE')) { console.log('Falta la propiedad FCM_CLAVE.'); return; }
  const n = Object.keys(pushLista_()).length;
  console.log('Celulares registrados: ' + n + ' | enviados: ' + enviarPush_('TuRuta', 'Prueba de notificación: si ves esto, los avisos ya llegan con la app cerrada.'));
}

/** Todas las rutas del día (estado guardado o por defecto). */
function estadosDia_(c, fecha) {
  const all = props_().getProperties();
  const o = {};
  c.rutas.forEach(r => {
    const s = all['E_' + fecha + '_' + r.ruta];
    o[r.ruta] = s ? JSON.parse(s) : estadoInicial_(c, r.ruta);
  });
  return { estados: o, avisos: all['AV_' + fecha] ? JSON.parse(all['AV_' + fecha]) : [], aus: all['AUS_' + fecha] ? JSON.parse(all['AUS_' + fecha]) : {} };
}

function limpiarViejos_() {
  if (cache_().get('LIMPIO')) return;
  const lim = Utilities.formatDate(new Date(Date.now() - 4 * 86400000), TZ, 'yyyy-MM-dd');
  const limS = Utilities.formatDate(new Date(Date.now() - SES_DIAS * 86400000), TZ, 'yyyy-MM-dd');
  const p = props_(), all = p.getProperties();
  Object.keys(all).forEach(k => {
    const m = /^(?:E|AV|AUS|PG)_(\d{4}-\d{2}-\d{2})/.exec(k);
    if (m && m[1] < lim) p.deleteProperty(k);
    if (k.indexOf('T_') === 0) { try { if (JSON.parse(all[k]).u < limS) p.deleteProperty(k); } catch (e) { p.deleteProperty(k); } }
  });
  cache_().put('LIMPIO', '1', 21600);
}

function normNom_(t) { return String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().split(/[^A-Z0-9]+/).filter(w => w.length >= 3); }
function nombresCoinciden_(a, b) {
  const A = normNom_(a), B = normNom_(b);
  if (!A.length || !B.length) return true;
  const n = A.filter(x => B.some(y => x === y || (Math.min(x.length, y.length) >= 4 && (x.indexOf(y) === 0 || y.indexOf(x) === 0)))).length;
  return n >= Math.min(2, A.length);
}
/** Vista de una ruta para las pantallas. */
function vistaRuta_(c, ruta, st) {
  const r = rutaCfg_(c, ruta);
  const resp = { dni: st.chofer, nombre: nombre_(c, st.chofer), marca: st.marca[st.chofer] || '', reemplazo: st.chofer !== r.chofer };
  const ar = st.ar.map(d => ({ dni: d, nombre: nombre_(c, d), marca: st.marca[d] || '', habitual: (c.habit[ruta] || []).indexOf(d) >= 0 }));
  const presentes = ar.filter(a => a.marca === 'P').length;
  const faltan = Math.max(0, r.req - presentes);
  const completa = resp.marca === 'P' && faltan === 0;
  const hayFalta = resp.marca === 'F' || ar.some(a => a.marca === 'F');
  const todos = !!resp.marca && ar.every(a => a.marca);
  let estado;
  if (st.ini) estado = 'EN_RUTA';
  else if (st.final) estado = 'LISTA';
  else if (hayFalta || (todos && !completa) || (ar.length < r.req && todos)) estado = 'INCOMPLETA';
  else if (st.ingreso || Object.keys(st.marca).length) estado = 'MARCANDO';
  else estado = 'ESPERANDO';
  const ref = docRef_(c, ruta);
  const faltaReal = faltan > 0 && ar.every(a => a.marca);
  const sig = ar.filter(a => a.marca === 'F').map(a => a.dni).sort().join(',') + '|' + ar.length;
  const sol = faltaReal && st.sol && st.sol.n === faltan && st.sol.sig === sig ? st.sol : null;
  return {
    faltaReal: faltaReal, sol: sol,
    placa: ref.placa, docNombre: ref.nombre, docDifiere: !!ref.nombre && !nombresCoinciden_(ref.nombre, nombre_(c, r.chofer)),
    ruta: ruta, req: r.req, resp: resp, ar: ar, presentes: presentes, faltan: faltan,
    vacantes: Math.max(0, r.req - ar.length), completa: completa, estado: estado,
    final: st.final, ini: st.ini, aut: st.aut, quien: st.quien, notas: st.notas,
    bloqueada: !!(st.final || st.ini), max: MAX_AR
  };
}

function reservaDe_(c, estados, aus) {
  const usados = {};
  Object.keys(estados).forEach(k => { usados[estados[k].chofer] = true; estados[k].ar.forEach(d => { if (!(estados[k].lev && estados[k].lev[d])) usados[d] = true; }); });
  return Object.keys(c.personal).map(k => c.personal[k])
    .filter(p => p.activo && p.cargo === 'AUXILIAR' && !usados[p.dni] && !aus[p.dni])
    .map(p => ({ dni: p.dni, nombre: p.nombre }))
    .sort((a, b) => a.nombre.localeCompare(b.nombre));
}
/** Personal libre hoy: AR sin ruta, AR de transportes que no salen y conductores/supervisores sin ruta programada. */
function reservaPersonal_(c, estados, aus) {
  const usados = {};
  Object.keys(estados).forEach(k => { usados[estados[k].chofer] = true; estados[k].ar.forEach(d => { if (!(estados[k].lev && estados[k].lev[d])) usados[d] = true; }); });
  const prog = {};
  c.rutas.forEach(r => prog[r.ruta] = true);
  const origen = {};
  (c.todas || c.rutas).forEach(r => {
    origen[r.chofer] = r.ruta;
    (c.habit[r.ruta] || []).forEach(d => { if (!origen[d]) origen[d] = r.ruta; });
  });
  const ord = { AUXILIAR: 0, CONDUCTOR: 1 }; // los supervisores no figuran en la reserva
  return Object.keys(c.personal).map(k => c.personal[k])
    .filter(p => p.activo && ord[p.cargo] !== undefined && !usados[p.dni] && !aus[p.dni] && !p.funcion)
    .map(p => ({ dni: p.dni, nombre: p.nombre, cargo: p.cargo, origen: origen[p.dni] || '', sale: origen[p.dni] ? !!prog[origen[p.dni]] : false }))
    .sort((a, b) => ord[a.cargo] - ord[b.cargo] || a.nombre.localeCompare(b.nombre));
}
/** Faltas del día: los ya reemplazados (con quién y a qué hora) y los marcados con Falta que aún esperan reemplazo. */
function faltasDia_(c, estados) {
  const out = [], ubic = {};
  Object.keys(estados).forEach(k => { const e = estados[k]; ubic[e.chofer] = k; e.ar.forEach(d => { if (e.marca[d] !== 'F' && !(e.lev && e.lev[d])) ubic[d] = k; }); });
  c.rutas.forEach(r => {
    const st = estados[r.ruta]; if (!st) return;
    const per = dni => (c.personal[dni] || {});
    (st.faltas || []).forEach(f => {
      if (!f.lev && (f.dni === st.chofer || st.ar.indexOf(f.dni) >= 0)) return;   // volvió a su ruta: ya no figura como falta
      let por = f.por ? nombre_(c, f.por) : '', hora = f.hora || '';
      if (!por || !hora) {   // faltas guardadas antes de esta versión: se recupera de la nota «X reemplaza a Y (ADM1 HH:MM)»
        const pie = ' reemplaza a ' + nombre_(c, f.dni) + ' (';
        const n = (st.notas || []).find(x => x.indexOf(pie) > 0);
        if (n) {
          if (!por) por = n.slice(0, n.indexOf(pie)).replace(/^Responsable: /, '');
          const m = /(\d{2}:\d{2})\)\s*$/.exec(n); if (!hora && m) hora = m[1];
        }
      }
      out.push({ dni: f.dni, nombre: nombre_(c, f.dni), cargo: per(f.dni).cargo || '', rol: f.rol, ruta: r.ruta, salio: !!st.ini,
        estado: f.lev ? 'LEVANTADA' : 'REEMPLAZADO', por: por, hora: hora, llego: f.lev ? f.lev.hora : '', ahora: f.lev ? (ubic[f.dni] || '') : '' });
    });
    [[st.chofer, 'RESPONSABLE']].concat(st.ar.map(d => [d, 'AR'])).forEach(x => {
      if (st.marca[x[0]] !== 'F') return;
      const lv = st.lev && st.lev[x[0]];
      out.push({ dni: x[0], nombre: nombre_(c, x[0]), cargo: per(x[0]).cargo || '', rol: x[1], ruta: r.ruta, salio: !!st.ini,
        estado: lv ? 'LEVANTADA' : 'PENDIENTE', por: '', hora: '', llego: lv ? lv.hora : '', ahora: lv ? (ubic[x[0]] || '') : '' });
    });
  });
  const ord = { PENDIENTE: 0, REEMPLAZADO: 1, LEVANTADA: 2 };
  return out.sort((a, b) => ord[a.estado] - ord[b.estado] || a.ruta.localeCompare(b.ruta));
}
function candidatosChofer_(c, ruta, estados, aus) {
  const r = rutaCfg_(c, ruta);
  const usados = {};
  Object.keys(estados).forEach(k => { if (k !== ruta) usados[estados[k].chofer] = true; });
  return Object.keys(c.personal).map(k => c.personal[k])
    .filter(p => p.activo && (p.cargo === 'CONDUCTOR' || p.dni === r.chofer) && !usados[p.dni] && (!aus[p.dni] || p.dni === r.chofer) && p.dni !== estados[ruta].chofer)
    .map(p => ({ dni: p.dni, nombre: p.nombre, cargo: p.cargo, acerca: p.funcion === ACERCAMIENTO }))
    .sort((a, b) => (a.acerca ? 1 : 0) - (b.acerca ? 1 : 0) || a.nombre.localeCompare(b.nombre));
}

/* ===================== Accesos / sesión ===================== */

function accesos_() {
  if (!ss_().getSheetByName('Accesos')) throw new Error('Falta preparar el sistema: ejecuta la función inicializar() en Apps Script.');
  return leer_('Accesos');
}

/** Agrega la columna visible «Clave» a una hoja Accesos creada antes de esta versión. */
function asegurarColClave_(sh) {
  const cab = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0];
  if (cab.indexOf('Clave') >= 0) return;
  const c = cab.length + 1;
  if (c > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), c - sh.getMaxColumns());
  sh.getRange(1, c).setNumberFormat('@').setValue('Clave').setFontWeight('bold').setBackground('#D9E2F3');
  sh.getRange(2, c, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
}

function fijarClave_(codigo, rol, nombre, clave) {
  const sh = hoja_('Accesos', CAB_ACCESOS);
  asegurarColClave_(sh);
  const salt = Utilities.getUuid();
  const fila = [codigo, rol, nombre, salt, hash_(salt, clave), 'SI', String(clave)];
  let hallado = false;
  reescribir_('Accesos', v => {
    for (let i = 1; i < v.length; i++) if (String(v[i][0]).toUpperCase() === codigo.toUpperCase()) { v[i] = fila; hallado = true; }
    if (!hallado) v.push(fila);
    return v;
  });
}

/** EJECUTAR UNA VEZ desde el editor. Crea Accesos/Registro/Cierres y las claves iniciales (salen en el registro de ejecución). */
function inicializar() {
  hoja_('Accesos', CAB_ACCESOS); hoja_('Registro', CAB_REGISTRO); hoja_('Cierres', CAB_CIERRES);
  [['Accesos', CAB_ACCESOS], ['Registro', CAB_REGISTRO], ['Cierres', CAB_CIERRES]].forEach(x => {
    const sh = ss_().getSheetByName(x[0]);
    sh.getRange(1, 1, sh.getMaxRows(), x[1].length).setNumberFormat('@');
  });
  const existentes = {};
  leer_('Accesos').forEach(a => existentes[a.Codigo.toUpperCase()] = true);
  const salida = [];
  ADMINS.forEach((a, i) => { if (!existentes[a]) { const k = claveAzar_(); fijarClave_(a, 'ADMIN', 'Administrador ' + (i + 1), k); salida.push(a + ' -> ' + k); } });
  leer_('Rutas').forEach(r => {
    const cod = r.Ruta.toUpperCase();
    if (!existentes[cod]) { const k = claveAzar_(); fijarClave_(cod, 'TRANSPORTE', 'Transporte ' + r.Ruta, k); salida.push(cod + ' -> ' + k); }
  });
  asegurarColClave_(ss_().getSheetByName('Accesos'));
  limpiarCfg_();
  const txt = salida.length ? 'CLAVES INICIALES (anótalas; luego se pueden restablecer desde el panel):\n' + salida.join('\n') : 'Todo ya estaba creado. No se generaron claves nuevas.';
  Logger.log(txt);
  return txt;
}

function login(codigo, clave) {
  codigo = String(codigo || '').trim().toUpperCase();
  clave = String(clave || '');
  if (!codigo || !clave) throw new Error('Ingresa tu código y tu clave.');
  const kf = 'F_' + codigo;
  const f = Number(cache_().get(kf) || 0);
  if (f >= 5) throw new Error('Demasiados intentos fallidos. Espera 10 minutos o pide al administrador que restablezca tu clave.');
  const acc = accesos_().find(a => a.Codigo.toUpperCase() === codigo && a.Activo === 'SI');
  if (!acc || hash_(acc.Salt, clave) !== acc.Hash) {
    cache_().put(kf, String(f + 1), 600);
    throw new Error('Código o clave incorrectos.');
  }
  cache_().remove(kf);
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  cache_().put('S_' + token, JSON.stringify({ codigo: acc.Codigo.toUpperCase(), rol: acc.Rol }), 21600);
  guardarSesion_(token, acc);
  if (acc.Rol === 'ADMIN') limpiarViejos_();
  let nombre = acc.Nombre;
  if (acc.Rol === 'TRANSPORTE') {   // el nombre del responsable sale de la hoja (rápido) mientras se carga la ruta
    try { const c = cfg_(), r = c.rutas.find(x => clave_(x.ruta) === clave_(acc.Codigo)); if (r) nombre = nombre_(c, r.chofer); } catch (e) { /* se queda con el nombre de Accesos */ }
  }
  const res = { token: token, codigo: acc.Codigo.toUpperCase(), rol: acc.Rol, nombre: nombre };
  if (acc.Rol === 'TRANSPORTE') { try { res.inicio = miRutaCore_({ codigo: res.codigo }); } catch (e) { /* el cliente la pide aparte */ } }
  return res;
}

function logout(token) { cache_().remove('S_' + token); if (token) props_().deleteProperty('T_' + token); return true; }

/* ===================== Sesión recordada =====================
 * Al ingresar, la sesión se guarda también en las propiedades del script (T_<token>), así el colaborador
 * entra directo los días siguientes sin volver a escribir su clave (web o app instalada).
 * La sesión se cierra solo si: pulsa «Cerrar sesión», el administrador le restablece la clave,
 * se desactiva su código en Accesos, o pasan SES_DIAS días sin usar la app. */
const SES_DIAS = 60;
function guardarSesion_(token, acc) {
  try { props_().setProperty('T_' + token, JSON.stringify({ c: acc.Codigo.toUpperCase(), r: acc.Rol, s: String(acc.Salt).slice(0, 12), u: hoy_() })); }
  catch (e) { /* si falla, la sesión dura igual 6 h en caché */ }
}
/** Si la caché ya no tiene la sesión (pasaron más de 6 h), se recupera de lo guardado validando que la clave y el código sigan vigentes. */
function restaurarSesion_(token) {
  const p = props_(), raw = p.getProperty('T_' + token);
  if (!raw) return null;
  const t = JSON.parse(raw);
  const acc = accesos_().find(a => a.Codigo.toUpperCase() === t.c && a.Activo === 'SI');
  if (!acc || acc.Rol !== t.r || String(acc.Salt).slice(0, 12) !== t.s) { p.deleteProperty('T_' + token); return null; }
  if (t.u !== hoy_()) { t.u = hoy_(); p.setProperty('T_' + token, JSON.stringify(t)); }
  const s = JSON.stringify({ codigo: t.c, rol: t.r });
  cache_().put('S_' + token, s, 21600);
  return s;
}
/** Cierra en el acto las sesiones que ya no son válidas (clave restablecida o código desactivado). */
function revisarSesiones_() {
  const p = props_(), all = p.getProperties(), ch = cache_();
  const acc = {};
  accesos_().forEach(a => { if (a.Activo === 'SI') acc[a.Codigo.toUpperCase()] = a; });
  Object.keys(all).forEach(k => {
    if (k.indexOf('T_') !== 0) return;
    try {
      const t = JSON.parse(all[k]), a = acc[t.c];
      if (!a || a.Rol !== t.r || String(a.Salt).slice(0, 12) !== t.s) { p.deleteProperty(k); ch.remove('S_' + k.slice(2)); }
    } catch (e) { p.deleteProperty(k); }
  });
}

function sesion_(token, rol) {
  let s = token ? cache_().get('S_' + token) : null;
  if (!s && token) s = restaurarSesion_(token);
  if (!s) throw new Error('SESION: tu sesión venció, ingresa de nuevo.');
  const o = JSON.parse(s);
  if (rol && o.rol !== rol) throw new Error('No tienes permiso para esta acción.');
  cache_().put('S_' + token, s, 21600);
  return o;
}

/** Inserta otro archivo HTML del proyecto (Login.html) dentro de Index.html. */
function include_(nombre) { return HtmlService.createHtmlOutputFromFile(nombre).getContent(); }

/**
 * Ícono de la pestaña del navegador. Apps Script solo acepta un enlace público a una imagen .png.
 * Pega aquí el enlace de icono-64.png (o guárdalo con la función configurarIcono).
 */
const ICONO_URL = 'https://raw.githubusercontent.com/ciscotramos/asignacion-ruta/main/docs/icons/icono-64.png';   // ícono publicado en GitHub
function iconoUrl_() { return props_().getProperty('ICONO_URL') || ICONO_URL; }
/** EJECUTAR UNA VEZ: cambia el texto entre comillas por el enlace público de tu icono .png y ejecuta. */
function configurarIcono() {
  const url = 'PEGA_AQUI_EL_ENLACE.png';
  if (!/^https:\/\/.+/.test(url) || url.indexOf('PEGA_AQUI') >= 0) throw new Error('Pega el enlace público del icono (https://….png) dentro de la función configurarIcono.');
  props_().setProperty('ICONO_URL', url);
  Logger.log('Listo. Crea una versión nueva de la implementación para ver el icono en la pestaña.');
}

function doGet() {
  const out = HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('TuRuta')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // Permite abrir el sistema dentro de la página de GitHub Pages (sin el aviso gris de Google y con el ícono propio).
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  const ic = iconoUrl_();
  if (ic) { try { out.setFaviconUrl(ic); } catch (e) { Logger.log('Icono no válido: ' + e.message); } }
  return out;
}

/* ===================== Transportista ===================== */

function miRuta(token) {
  const s = sesion_(token, 'TRANSPORTE');
  return miRutaCore_(s);
}
function miRutaCore_(s) {
  const fecha = hoy_();
  const c = cfgDia_(fecha, true);
  if (!c.todas.find(x => clave_(x.ruta) === clave_(s.codigo))) throw new Error('El código ' + s.codigo + ' no tiene ruta asignada.');
  const r = c.rutas.find(x => clave_(x.ruta) === clave_(s.codigo));
  if (!r) {
    const motivo = c.pg.ok ? 'noEnDoc' : (c.pg.sinDoc ? 'sinDoc' : 'error');
    return { fecha: fecha, noProgramada: true, motivo: motivo, codigo: s.codigo,
      mensaje: motivo === 'noEnDoc' ? 'Tu ruta (' + s.codigo + ') no está programada para hoy.' : (motivo === 'sinDoc' ? 'Aún no hay programación del día. Si hoy hay reparto, avisa al administrador.' : 'No se pudo verificar la programación del día. Avisa al administrador.') };
  }
  let st = getEstado_(c, fecha, r.ruta);
  if (!st.ingreso) {
    st = conLock_(() => { const x = getEstado_(c, fecha, r.ruta); if (!x.ingreso) { x.ingreso = hora_(); setEstado_(fecha, r.ruta, x); } return x; });
  }
  return { fecha: fecha, vista: vistaRuta_(c, r.ruta, st) };
}

function marcarComun_(c, fecha, ruta, dni, val, esAdmin) {
  if (val !== 'P' && val !== 'F' && val !== '') throw new Error('Marca inválida');
  const st = getEstado_(c, fecha, ruta);
  if (st.ini) throw new Error('La ruta ya salió. Solo se cambia reabriéndola desde el panel de administración.');
  if (st.final && !esAdmin) throw new Error('La asistencia ya fue enviada. Solo el administrador puede modificarla.');
  if (dni !== st.chofer && st.ar.indexOf(dni) < 0) throw new Error('Ese colaborador no pertenece a la ruta hoy.');
  const antes = st.marca[dni] || '';
  if (val) st.marca[dni] = val; else delete st.marca[dni];
  setEstado_(fecha, ruta, st);
  if (!esAdmin && val === 'F' && antes !== 'F') aviso_(fecha, ruta, 'FALTA', 'Transp. ' + ruta + ': falta ' + nombre_(c, dni) + '. Requiere reemplazo.');
  return st;
}

function marcar(token, dni, val) {
  const s = sesion_(token, 'TRANSPORTE');
  return conLock_(() => {
    const fecha = hoy_(), c = cfgDia_(fecha, true);
    const ruta = rutaTransporte_(c, s.codigo);
    const st = marcarComun_(c, fecha, ruta, String(dni), val, false);
    return { fecha: fecha, vista: vistaRuta_(c, ruta, st) };
  });
}

/** El transportista pide AR de reemplazo: llega de inmediato al panel del administrador. */
function solicitarAr(token) {
  const s = sesion_(token, 'TRANSPORTE');
  return conLock_(() => {
    const fecha = hoy_(), c = cfgDia_(fecha, true);
    const ruta = rutaTransporte_(c, s.codigo);
    const st = getEstado_(c, fecha, ruta);
    if (st.final || st.ini) throw new Error('La asistencia ya fue enviada.');
    const v = vistaRuta_(c, ruta, st);
    if (!v.faltaReal) throw new Error(v.faltan > 0 ? 'Marca a todo el personal antes de solicitar reemplazo.' : 'No te falta personal.');
    if (v.sol) throw new Error('Ya enviaste la solicitud a las ' + v.sol.hora.slice(0, 5) + '. El administrador la está atendiendo.');
    const sig = v.ar.filter(a => a.marca === 'F').map(a => a.dni).sort().join(',') + '|' + v.ar.length;
    st.sol = { n: v.faltan, hora: hora_(), sig: sig };
    setEstado_(fecha, ruta, st);
    const quienes = v.ar.filter(a => a.marca === 'F').map(a => a.nombre);
    aviso_(fecha, ruta, 'SOLICITUD', 'Transp. ' + ruta + ' solicita ' + v.faltan + ' AR' + (quienes.length ? ' (falta: ' + quienes.join(', ') + ')' : '') + '.');
    return { fecha: fecha, vista: vistaRuta_(c, ruta, st) };
  });
}

function marcarTodosPresentes(token) {
  const s = sesion_(token, 'TRANSPORTE');
  return conLock_(() => {
    const fecha = hoy_(), c = cfgDia_(fecha, true);
    const ruta = rutaTransporte_(c, s.codigo);
    const st = getEstado_(c, fecha, ruta);
    if (st.final || st.ini) throw new Error('La asistencia ya fue enviada. Solo el administrador puede modificarla.');
    [st.chofer].concat(st.ar).forEach(d => { if (!st.marca[d]) st.marca[d] = 'P'; });
    setEstado_(fecha, ruta, st);
    return { fecha: fecha, vista: vistaRuta_(c, ruta, st) };
  });
}

function finalizarComun_(c, fecha, ruta, quien) {
  const st = getEstado_(c, fecha, ruta);
  if (st.ini) throw new Error('La ruta ya salió.');
  if (st.final) return st;
  const v = vistaRuta_(c, ruta, st);
  if (!v.completa) throw new Error('No se puede finalizar: ' + (v.resp.marca !== 'P' ? 'falta confirmar al responsable' : 'faltan ' + v.faltan + ' auxiliar(es)') + '.');
  st.final = hora_();
  st.quien = quien;
  setEstado_(fecha, ruta, st);
  aviso_(fecha, ruta, 'LISTA', 'Transp. ' + ruta + ': asistencia completada, esperando confirmación para salir a reparto.' + (quien.indexOf('ADM') === 0 ? ' (finalizada por ' + quien + ')' : ''));
  return st;
}

function finalizarAsistencia(token) {
  const s = sesion_(token, 'TRANSPORTE');
  return conLock_(() => {
    const fecha = hoy_(), c = cfgDia_(fecha, true);
    const ruta = rutaTransporte_(c, s.codigo);
    const st = finalizarComun_(c, fecha, ruta, s.codigo);
    return { fecha: fecha, vista: vistaRuta_(c, ruta, st) };
  });
}

/* ===================== Programación del día (documento «Doc_entregados» en Drive) ===================== */

const CARPETA_DOCS = '1MwV8WGnN-NFtiOt-iQzjavP8WyoZMNmn';   // RESPALDO DE FACTURACION
const ANEXO_RUTA = 'ANEXO';                                  // sale siempre que exista el documento del día

/** Nombre del archivo del día: yyyy-MM-dd -> Doc_entregados-ddMMyy.pdf */
function nombreDoc_(fecha) {
  const p = String(fecha).split('-');
  return 'Doc_entregados-' + p[2] + p[1] + p[0].slice(2) + '.pdf';
}

/* ---- descompresión zlib/deflate (sin librerías) ---- */
function inflar_(buf, pos0) {
  let pos = pos0, bitbuf = 0, bitcnt = 0, op = 0;
  let out = new Uint8Array(Math.max(4096, (buf.length - pos0) * 8));
  const LB = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
  const LE = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
  const DB = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
  const DE = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
  function bits(n) {
    while (bitcnt < n) { if (pos >= buf.length) throw new Error('PDF truncado'); bitbuf |= buf[pos++] << bitcnt; bitcnt += 8; }
    const v = bitbuf & ((1 << n) - 1); bitbuf >>>= n; bitcnt -= n; return v;
  }
  function tabla(len, n) {
    const count = new Array(16).fill(0), sym = new Array(n), offs = new Array(16);
    for (let i = 0; i < n; i++) count[len[i]]++;
    offs[1] = 0;
    for (let i = 1; i < 15; i++) offs[i + 1] = offs[i] + count[i];
    for (let i = 0; i < n; i++) if (len[i]) sym[offs[len[i]]++] = i;
    return { count: count, sym: sym };
  }
  function dec(t) {
    let code = 0, first = 0, index = 0;
    for (let l = 1; l <= 15; l++) {
      code |= bits(1);
      const c = t.count[l];
      if (code - c < first) return t.sym[index + (code - first)];
      index += c; first += c; first <<= 1; code <<= 1;
    }
    throw new Error('Código inválido');
  }
  function put(b) {
    if (op >= out.length) { const o = new Uint8Array(out.length * 2); o.set(out); out = o; }
    out[op++] = b;
  }
  let last;
  do {
    last = bits(1);
    const tipo = bits(2);
    if (tipo === 0) {
      bitbuf = 0; bitcnt = 0;
      const len = buf[pos] | (buf[pos + 1] << 8);
      pos += 4;
      for (let i = 0; i < len; i++) put(buf[pos++]);
    } else if (tipo === 1 || tipo === 2) {
      let tl, td;
      if (tipo === 1) {
        const l = new Array(288);
        for (let i = 0; i < 144; i++) l[i] = 8;
        for (let i = 144; i < 256; i++) l[i] = 9;
        for (let i = 256; i < 280; i++) l[i] = 7;
        for (let i = 280; i < 288; i++) l[i] = 8;
        tl = tabla(l, 288);
        td = tabla(new Array(30).fill(5), 30);
      } else {
        const nlen = bits(5) + 257, ndist = bits(5) + 1, ncode = bits(4) + 4;
        const orden = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];
        const lc = new Array(19).fill(0);
        for (let i = 0; i < ncode; i++) lc[orden[i]] = bits(3);
        const tc = tabla(lc, 19);
        const lens = [];
        while (lens.length < nlen + ndist) {
          const s = dec(tc);
          if (s < 16) lens.push(s);
          else {
            let rep, val = 0;
            if (s === 16) { if (!lens.length) throw new Error('Bloque inválido'); val = lens[lens.length - 1]; rep = 3 + bits(2); }
            else if (s === 17) rep = 3 + bits(3);
            else rep = 11 + bits(7);
            for (let i = 0; i < rep; i++) lens.push(val);
          }
        }
        tl = tabla(lens.slice(0, nlen), nlen);
        td = tabla(lens.slice(nlen, nlen + ndist), ndist);
      }
      for (;;) {
        let s = dec(tl);
        if (s < 256) put(s);
        else if (s === 256) break;
        else {
          s -= 257;
          if (s >= 29) throw new Error('Símbolo inválido');
          const len = LB[s] + bits(LE[s]);
          const ds = dec(td);
          const dist = DB[ds] + bits(DE[ds]);
          if (dist > op) throw new Error('Distancia inválida');
          for (let k = 0; k < len; k++) put(out[op - dist]);
        }
      }
    } else throw new Error('Bloque desconocido');
  } while (!last);
  return out.subarray(0, op);
}

/* ---- lectura del texto de un PDF (fuentes con ToUnicode, como las de iText) ---- */
function binStr_(arr) {
  let t = '';
  for (let i = 0; i < arr.length; i += 8192) t += String.fromCharCode.apply(null, Array.prototype.slice.call(arr.subarray(i, Math.min(arr.length, i + 8192))));
  return t;
}
function cmapLeer_(t) {
  const cm = { dos: true, mapa: {} };
  const cs = /begincodespacerange\s*<([0-9A-Fa-f]+)>/.exec(t);
  if (cs && cs[1].length <= 2) cm.dos = false;
  const uni = h => { let r = ''; for (let i = 0; i + 4 <= h.length; i += 4) r += String.fromCharCode(parseInt(h.substr(i, 4), 16)); return r; };
  let m, b;
  const rc = /beginbfchar([\s\S]*?)endbfchar/g;
  while ((b = rc.exec(t))) {
    const re = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g;
    while ((m = re.exec(b[1]))) cm.mapa[parseInt(m[1], 16)] = uni(m[2]);
  }
  const rr = /beginbfrange([\s\S]*?)endbfrange/g;
  while ((b = rr.exec(t))) {
    const re = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(?:<([0-9A-Fa-f]+)>|\[([^\]]*)\])/g;
    while ((m = re.exec(b[1]))) {
      const lo = parseInt(m[1], 16), hi = parseInt(m[2], 16);
      if (m[3] !== undefined) {
        const base = uni(m[3]);
        for (let c = lo; c <= hi && c - lo < 65536; c++) cm.mapa[c] = base ? base.slice(0, -1) + String.fromCharCode(base.charCodeAt(base.length - 1) + (c - lo)) : '';
      } else {
        const hs = m[4].match(/<[0-9A-Fa-f]+>/g) || [];
        hs.forEach((h, i) => { cm.mapa[lo + i] = uni(h.slice(1, -1)); });
      }
    }
  }
  return cm;
}
function pdfDecodificar_(s, cm) {
  if (!cm) return s.replace(/\u0000/g, '');
  let r = '';
  if (cm.dos) { for (let i = 0; i + 1 < s.length; i += 2) { const v = cm.mapa[(s.charCodeAt(i) << 8) | s.charCodeAt(i + 1)]; if (v !== undefined) r += v; } }
  else for (let i = 0; i < s.length; i++) { const v = cm.mapa[s.charCodeAt(i)]; r += v !== undefined ? v : s.charAt(i); }
  return r;
}
function pdfLiteral_(tok) {
  const t = tok.slice(1, -1);
  let r = '';
  for (let i = 0; i < t.length; i++) {
    const c = t.charAt(i);
    if (c !== '\\') { r += c; continue; }
    const d = t.charAt(++i);
    if (d === 'n') r += '\n'; else if (d === 'r') r += '\r'; else if (d === 't') r += '\t';
    else if (d === 'b') r += '\b'; else if (d === 'f') r += '\f';
    else if (d >= '0' && d <= '7') { let o = d; while (o.length < 3 && t.charAt(i + 1) >= '0' && t.charAt(i + 1) <= '7') o += t.charAt(++i); r += String.fromCharCode(parseInt(o, 8) & 255); }
    else if (d === '\r' || d === '\n') { /* continuación */ }
    else r += d;
  }
  return r;
}
function pdfContenido_(t, fuentes, cmDef) {
  const items = [];
  const re = /\((?:\\[\s\S]|[^\\)])*\)|<[0-9A-Fa-f\s]*>|\[|\]|\/[^\s\/\[\]()<>]*|[-+]?(?:\d+\.?\d*|\.\d+)|[A-Za-z'"*]+/g;
  let ops = [], enArr = null, x = 0, y = 0, fs = 8, cm = cmDef, m;
  const emitir = s => {
    const txt = pdfDecodificar_(s, cm);
    if (!txt) return;
    const w = fs * 0.6 * txt.length;
    items.push({ x: x, y: y, t: txt, w: w });
    x += w;
  };
  while ((m = re.exec(t))) {
    const k = m[0], c = k.charAt(0);
    if (c === '(') { (enArr || ops).push({ s: pdfLiteral_(k) }); }
    else if (c === '<') {
      const h = k.slice(1, -1).replace(/\s+/g, ''); let s = '';
      for (let i = 0; i + 1 < h.length; i += 2) s += String.fromCharCode(parseInt(h.substr(i, 2), 16));
      (enArr || ops).push({ s: s });
    }
    else if (c === '[') enArr = [];
    else if (c === ']') { if (enArr) ops.push({ a: enArr }); enArr = null; }
    else if (c === '/') ops.push({ n: k.slice(1) });
    else if (/[-+.\d]/.test(c)) { const v = parseFloat(k); if (enArr) enArr.push({ v: v }); else ops.push({ v: v }); }
    else {
      const num = i => ops[i] && ops[i].v !== undefined ? ops[i].v : 0;
      if (k === 'BT') { x = 0; y = 0; }
      else if (k === 'Tm') { x = num(4); y = num(5); }
      else if (k === 'Td' || k === 'TD') { x += num(0); y += num(1); }
      else if (k === 'Tf') {
        const nm = ops.find(o => o.n !== undefined);
        if (nm && fuentes && fuentes[nm.n]) cm = fuentes[nm.n]; else if (nm && fuentes) cm = cmDef;
        const sz = ops.filter(o => o.v !== undefined).pop(); if (sz && sz.v) fs = Math.abs(sz.v);
      }
      else if (k === 'Tj' || k === "'" || k === '"') { const s = ops.filter(o => o.s !== undefined).pop(); if (s) emitir(s.s); }
      else if (k === 'TJ') {
        const a = ops.find(o => o.a);
        if (a) a.a.forEach(e => { if (e.s !== undefined) emitir(e.s); else if (e.v !== undefined) { x -= e.v / 1000 * fs; } });
      }
      ops = [];
    }
  }
  return items;
}
/** Devuelve las líneas de texto del PDF (como las vería un lector), página por página. */
function pdfLineas_(bytes) {
  const n = bytes.length, u = new Uint8Array(n);
  for (let i = 0; i < n; i++) u[i] = bytes[i] & 255;
  const s = binStr_(u);
  const objs = {};
  const reO = /(\d+) 0 obj([\s\S]*?)endobj/g;
  let m;
  while ((m = reO.exec(s))) {
    const cuerpo = m[2], ini0 = m.index + m[1].length + 6, k = cuerpo.indexOf('stream');
    const o = { dict: k >= 0 ? cuerpo.slice(0, k) : cuerpo, ini: -1, fin: -1 };
    if (k >= 0) {
      let a = ini0 + k + 6;
      if (s.charAt(a) === '\r') a++;
      if (s.charAt(a) === '\n') a++;
      o.ini = a; o.fin = ini0 + cuerpo.lastIndexOf('endstream');
    }
    objs[m[1]] = o;
  }
  const datos = num => {
    const o = objs[num];
    if (!o || o.ini < 0 || o.fin <= o.ini) return null;
    const raw = u.subarray(o.ini, o.fin);
    if (/FlateDecode/.test(o.dict)) { try { return inflar_(raw, 2); } catch (e) { return null; } }
    return raw;
  };
  const cmaps = {};
  let cmDef = null;
  Object.keys(objs).forEach(k => {
    const tu = /\/ToUnicode\s+(\d+)\s+0\s+R/.exec(objs[k].dict);
    if (tu && /\/Type\s*\/Font/.test(objs[k].dict)) {
      const d = datos(tu[1]);
      if (d) { cmaps[k] = cmapLeer_(binStr_(d)); if (!cmDef) cmDef = cmaps[k]; }
    }
  });
  const paginas = [];
  Object.keys(objs).forEach(k => {
    const d = objs[k].dict;
    if (!/\/Type\s*\/Page(?![s\w])/.test(d)) return;
    let cont = [];
    const c1 = /\/Contents\s+(\d+)\s+0\s+R/.exec(d), c2 = /\/Contents\s*\[([^\]]*)\]/.exec(d);
    if (c1) cont = [c1[1]]; else if (c2) cont = (c2[1].match(/\d+(?=\s+0\s+R)/g) || []);
    const fuentes = {};
    const fd = /\/Font\s*<<([^>]*)>>/.exec(d);
    if (fd) { const rf = /\/([^\s\/]+)\s+(\d+)\s+0\s+R/g; let q; while ((q = rf.exec(fd[1]))) if (cmaps[q[2]]) fuentes[q[1]] = cmaps[q[2]]; }
    paginas.push({ cont: cont, fuentes: fuentes });
  });
  const hojas = [];
  if (paginas.length) {
    paginas.forEach(p => {
      let t = '';
      p.cont.forEach(c => { const d = datos(c); if (d) t += binStr_(d) + '\n'; });
      hojas.push(pdfContenido_(t, p.fuentes, cmDef));
    });
  } else {
    Object.keys(objs).forEach(k => { const d = datos(k); if (d) { const t = binStr_(d); if (/\bBT\b/.test(t) && /\bTj\b|\bTJ\b/.test(t)) hojas.push(pdfContenido_(t, null, cmDef)); } });
  }
  const lineas = [];
  hojas.forEach(items => {
    items.sort((a, b) => b.y - a.y || a.x - b.x);
    let grupo = [], yc = null;
    const cerrar = () => {
      if (!grupo.length) return;
      grupo.sort((a, b) => a.x - b.x);
      let t = '', fin = null, prev = null;
      grupo.forEach(it => {
        if (prev && prev.t === it.t && it.x - prev.x < 2.5) return;   // texto impreso dos veces para simular negrita
        prev = it;
        if (fin !== null) { const g = it.x - fin; if (g > 2.4) t += ' '.repeat(Math.min(40, Math.round(g / 4.8) || 1)); }
        t += it.t; fin = it.x + it.w;
      });
      lineas.push(t);
      grupo = [];
    };
    items.forEach(it => { if (yc !== null && Math.abs(it.y - yc) > 1.5) cerrar(); if (!grupo.length) yc = it.y; grupo.push(it); });
    cerrar();
  });
  return lineas;
}
/** Del texto del documento: fecha de reparto y los códigos de transporte con su placa y conductor. */
function docEntregados_(bytes) {
  const lineas = pdfLineas_(bytes);
  let fechaDoc = '';
  const codigos = {};
  lineas.forEach(l => {
    if (!fechaDoc) {
      // El día y el mes pueden venir con 1 o 2 dígitos (1/12/26 o 01/12/26) y el año con 2 o 4.
      const f = /FECHA\s*:\s*(?:FECHA\s*:\s*)?(\d{1,2})\/(\d{1,2})\/(\d{4}|\d{2})(?!\d)/.exec(l);
      if (f) fechaDoc = (f[3].length === 4 ? f[3] : '20' + f[3]) + '-' + ('0' + f[2]).slice(-2) + '-' + ('0' + f[1]).slice(-2);
    }
    const v = /VEHICULO\s*:\s*(\S+)\s+EMPR\.?\s*FLETERO\s*:\s*([A-Za-z0-9]+)\s*(.*)$/.exec(l);
    if (v) {
      const cod = clave_(v[2]), placa = v[1].trim().toUpperCase(), nombre = v[3].replace(/\s+/g, ' ').trim();
      const o = codigos[cod] || (codigos[cod] = { placa: placa, nombre: nombre, viajes: 0 });
      o.viajes++;
      if (placa && o.placa.split('/').indexOf(placa) < 0) o.placa += '/' + placa;
    }
  });
  return { fechaDoc: fechaDoc, codigos: codigos, lineas: lineas.length };
}

/* ---- búsqueda del archivo en Drive ---- */
function dentroDe_(f, raiz) {
  let nivel = [f];
  for (let d = 0; d < 6; d++) {
    const sig = [];
    for (let i = 0; i < nivel.length; i++) {
      const ps = nivel[i].getParents();
      while (ps.hasNext()) { const p = ps.next(); if (p.getId() === raiz) return true; sig.push(p); }
    }
    if (!sig.length) return false;
    nivel = sig;
  }
  return false;
}
function buscarArchivoDoc_(nombre) {
  const base = nombre.replace(/\.pdf$/i, '');
  const re = new RegExp('^' + base.replace(/[.*+?^${}()|[\]\\\-]/g, '\\$&') + '(?:[ ._(\\-][^]*)?\\.pdf$', 'i');
  const it = DriveApp.searchFiles("title contains '" + base + "' and trashed = false");
  const cand = [];
  while (it.hasNext() && cand.length < 12) { const f = it.next(); if (re.test(f.getName())) cand.push(f); }
  if (!cand.length) return null;
  const dentro = cand.filter(f => { try { return dentroDe_(f, CARPETA_DOCS); } catch (e) { return false; } });
  const lista = dentro.length ? dentro : cand;
  lista.sort((a, b) => b.getLastUpdated().getTime() - a.getLastUpdated().getTime());
  return lista[0];
}

/** Lee (o reutiliza) la programación de una fecha. previo = última lectura buena guardada. */
function leerDocDia_(fecha, previo) {
  const archivo = nombreDoc_(fecha);
  const f = buscarArchivoDoc_(archivo);
  if (!f) return { ok: false, sinDoc: true, archivo: archivo, fecha: fecha, leido: hora_().slice(0, 5) };
  const fid = f.getId(), mod = f.getLastUpdated().getTime();
  if (previo && previo.ok && previo.fid === fid && previo.mod === mod) { previo.leido = hora_().slice(0, 5); return previo; }
  const d = docEntregados_(f.getBlob().getBytes());
  if (!d.fechaDoc) return { ok: false, archivo: archivo, fecha: fecha, error: 'No pude leer la fecha de reparto dentro de ' + archivo + '.', leido: hora_().slice(0, 5) };
  if (d.fechaDoc !== fecha) return { ok: false, archivo: archivo, fecha: fecha, error: archivo + ' dice que es del ' + d.fechaDoc.split('-').reverse().join('/') + ', no coincide con la fecha del nombre.', leido: hora_().slice(0, 5) };
  if (!Object.keys(d.codigos).length) return { ok: false, archivo: archivo, fecha: fecha, error: 'No encontré códigos de transporte en ' + archivo + '.', leido: hora_().slice(0, 5) };
  return { ok: true, archivo: archivo, fecha: fecha, fid: fid, mod: mod, codigos: d.codigos, leido: hora_().slice(0, 5) };
}
function progDia_(fecha, forzar, rapido) {
  const ck = 'PG_' + fecha, ch = cache_();
  if (!forzar) { const h = ch.get(ck); if (h) return JSON.parse(h); }
  // Pantallas de transportistas: si ya hay una lectura buena guardada, se usa al instante (sin ir a Drive); el tablero del administrador la renueva.
  if (rapido && !forzar) {
    const g = props_().getProperty('PG_' + fecha);
    if (g) { const pv = JSON.parse(g); if (pv.ok) { ch.put(ck, g, 60); return pv; } }
  }
  const lk = LockService.getScriptLock(), tengo = lk.hasLock();
  if (!tengo) lk.waitLock(25000);
  try {
    if (!forzar) { const h2 = ch.get(ck); if (h2) return JSON.parse(h2); }
    const gs = props_().getProperty('PG_' + fecha);
    const previo = gs ? JSON.parse(gs) : null;
    let r;
    try { r = leerDocDia_(fecha, forzar ? null : previo); }
    catch (e) {
      if (previo && previo.ok) { r = previo; r.aviso = 'No se pudo consultar Drive ahora; se usa la última lectura (' + previo.leido + ').'; }
      else r = { ok: false, archivo: nombreDoc_(fecha), fecha: fecha, error: 'No se pudo leer la carpeta de Drive: ' + e.message, permiso: /autoriz|permission|permiso|access|DriveApp/i.test(String(e.message)) };
    }
    if (r.ok && !r.aviso) { try { props_().setProperty('PG_' + fecha, JSON.stringify(r)); } catch (e) { /* demasiado grande: solo caché */ } }
    ch.put(ck, JSON.stringify(r), r.ok ? 900 : (r.sinDoc ? 120 : 60));
    // Si la programación cambió (documento nuevo o modificado), se avisa a todas las pantallas.
    const sg = r.ok ? 'ok|' + (r.mod || '') + '|' + Object.keys(r.codigos || {}).sort().join(',') : (r.sinDoc ? 'sin' : 'err');
    if (ch.get('PGS_' + fecha) !== sg) { ch.put('PGS_' + fecha, sg, 21600); cambio_('', true); }
    return r;
  } finally { if (!tengo) lk.releaseLock(); }
}
/** Configuración del día: solo las rutas programadas (las del documento + ANEXO). Sin documento no hay rutas. */
function progRuta_(pg, ruta) { return !!(pg && pg.ok && (clave_(ruta) === ANEXO_RUTA || pg.codigos[clave_(ruta)])); }
function cfgDia_(fecha, rapido) {
  const c = cfg_(), pg = progDia_(fecha, false, rapido);
  const prog = r => progRuta_(pg, r.ruta);
  c.todas = c.rutas;
  c.rutas = pg.ok ? c.rutas.filter(prog) : [];
  c.pg = pg;
  return c;
}
function rutaTransporte_(c, codigo) {
  const r = c.rutas.find(x => clave_(x.ruta) === clave_(codigo));
  if (!r) throw new Error(c.pg && c.pg.ok ? 'Tu ruta no está programada para hoy.' : 'Aún no hay programación del día.');
  return r.ruta;
}
function docRef_(c, ruta) {
  const o = c.pg && c.pg.ok ? c.pg.codigos[clave_(ruta)] : null;
  return o ? { placa: o.placa, nombre: o.nombre } : { placa: '', nombre: '' };
}
/** Códigos que figuran en el documento pero no existen en la hoja Rutas. */
function sinRegistrar_(c) {
  if (!c.pg || !c.pg.ok) return [];
  const reg = {};
  (c.todas || c.rutas).forEach(r => reg[clave_(r.ruta)] = true);
  return Object.keys(c.pg.codigos).filter(k => !reg[k]).map(k => ({ codigo: k, placa: c.pg.codigos[k].placa, nombre: c.pg.codigos[k].nombre }));
}
function progInfo_(c) {
  const pg = c.pg;
  return { ok: !!pg.ok, archivo: pg.archivo, leido: pg.leido, sinDoc: !!pg.sinDoc, error: pg.error || '', permiso: !!pg.permiso, aviso: pg.aviso || '', total: c.rutas.length, sinRegistrar: sinRegistrar_(c) };
}

/** Se ejecuta sola cada pocos minutos: deja listos en memoria la hoja de configuración y el documento del día,
 *  así nadie espera cuando abre la app. Actívala una vez con activarPrecarga(). */
function precargar() {
  const h = Number(Utilities.formatDate(new Date(), TZ, 'H'));
  if (h < 4 || h >= 23) return;
  try { cache_().remove('CFG'); cfg_(); } catch (e) { Logger.log('cfg: ' + e.message); }
  try { cache_().remove('PG_' + hoy_()); progDia_(hoy_()); } catch (e) { Logger.log('doc: ' + e.message); }
}
function activarPrecarga() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'precargar') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('precargar').timeBased().everyMinutes(5).create();
  precargar();
  Logger.log('Listo: la precarga se ejecutará cada 5 minutos (de 4:00 a 23:00).');
}
function desactivarPrecarga() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'precargar') ScriptApp.deleteTrigger(t); });
  Logger.log('Precarga desactivada.');
}

/** Ejecútala una vez desde el editor: pide el permiso de Drive y muestra qué lee del documento de hoy. */
function probarDocumento() {
  const f = hoy_();
  const t0 = Date.now();
  const r = progDia_(f, true);
  Logger.log('Fecha: ' + f + ' | archivo esperado: ' + nombreDoc_(f));
  if (r.ok) Logger.log('OK | ' + Object.keys(r.codigos).length + ' códigos en ' + (Date.now() - t0) + ' ms: ' + Object.keys(r.codigos).join(', '));
  else Logger.log((r.sinDoc ? 'No encontré el archivo en Drive (si hoy es domingo es lo normal).' : 'PROBLEMA: ' + r.error));
}

/* ===================== Administrador: panel y rutas ===================== */

function panel(token) {
  sesion_(token, 'ADMIN');
  const fecha = hoy_(), c = cfgDia_(fecha);
  const d = estadosDia_(c, fecha);
  const vr = c.rutas.map(r => vistaRuta_(c, r.ruta, d.estados[r.ruta]));
  return {
    fecha: fecha, hora: hora_().slice(0, 5),
    rutas: vr,
    todasRutas: (c.todas || c.rutas).map(r => r.ruta),   // todas las de la hoja (para formularios), haya o no programación
    reqRutas: (c.todas || c.rutas).reduce((o, r) => { o[r.ruta] = r.req; return o; }, {}),   // AR requeridos por ruta (para mostrar 2/3 AR)
    cuenta: {
      rutas: c.rutas.length,
      iniciadas: vr.filter(x => x.estado === 'EN_RUTA').length,
      personal: Object.keys(c.personal).filter(k => c.personal[k].activo).length,
      transportes: c.todas.length
    },
    prog: progInfo_(c),
    avisos: d.avisos.slice(-40).reverse(),
    nuevos: d.avisos.filter(a => !a.leido).length,
    ultimoAviso: d.avisos.length ? d.avisos[d.avisos.length - 1].id : 0,
    reserva: c.pg.ok ? reservaPersonal_(c, d.estados, d.aus) : [],
    faltas: faltasDia_(c, d.estados),
    config: c.avisosCfg || [],
    urlSheet: ss_().getUrl()
  };
}

function releerProgramacion(token) {
  sesion_(token, 'ADMIN');
  progDia_(hoy_(), true);
  return panel(token);
}

function detalleRuta(token, ruta) {
  sesion_(token, 'ADMIN');
  const fecha = hoy_(), c = cfgDia_(hoy_());
  rutaCfg_(c, ruta);
  const d = estadosDia_(c, fecha);
  return {
    fecha: fecha, vista: vistaRuta_(c, ruta, d.estados[ruta]),
    reserva: reservaDe_(c, d.estados, d.aus),
    choferes: candidatosChofer_(c, ruta, d.estados, d.aus)
  };
}

function adminAccion_(token, ruta, fn) {
  const s = sesion_(token, 'ADMIN');
  return conLock_(() => {
    const fecha = hoy_(), c = cfgDia_(fecha);
    rutaCfg_(c, ruta);
    fn(c, fecha, s.codigo);
    return detalleRuta(token, ruta);
  });
}

function adminMarcar(token, ruta, dni, val) {
  return adminAccion_(token, ruta, (c, fecha) => marcarComun_(c, fecha, ruta, String(dni), val, true));
}

function asignarReserva(token, ruta, dniReserva, reemplazaDni) {
  return adminAccion_(token, ruta, (c, fecha, adm) => {
    const d = estadosDia_(c, fecha);
    const st = d.estados[ruta];
    if (st.ini) throw new Error('La ruta ya salió. Reábrela para cambiar el personal.');
    if (!reemplazaDni && st.ar.length >= MAX_AR) throw new Error('Máximo ' + MAX_AR + ' auxiliares por ruta.');
    if (!reservaDe_(c, d.estados, d.aus).some(p => p.dni === dniReserva)) throw new Error('Ese colaborador ya no está disponible en la reserva.');
    let falto = false;
    if (reemplazaDni) {
      const i = st.ar.indexOf(reemplazaDni);
      if (i < 0) throw new Error('El colaborador a reemplazar no está en la ruta.');
      st.ar.splice(i, 1, dniReserva);   // el reemplazo ocupa el mismo lugar (AR 1, AR 2...)
      // Solo es FALTA si estaba marcado con F; si no, solo se cambia y queda libre (personal disponible).
      falto = st.marca[reemplazaDni] === 'F';
      delete st.marca[reemplazaDni];
      if (falto) { st.faltas.push({ dni: reemplazaDni, rol: 'AR', hora: hora_().slice(0, 5), por: dniReserva, mf: 1 }); d.aus[reemplazaDni] = 1; }
      else delete d.aus[reemplazaDni];
    }
    volvioARuta_(c, st, dniReserva, hora_().slice(0, 5), adm);
    setAus_(fecha, d.aus);
    if (!reemplazaDni) st.ar.push(dniReserva);
    st.marca[dniReserva] = 'P';
    st.notas.push((reemplazaDni ? (falto ? nombre_(c, dniReserva) + ' reemplaza a ' + nombre_(c, reemplazaDni) : nombre_(c, dniReserva) + ' en lugar de ' + nombre_(c, reemplazaDni) + '; ' + nombre_(c, reemplazaDni) + ' queda disponible') : nombre_(c, dniReserva) + ' agregado desde reserva') + ' (' + adm + ' ' + hora_().slice(0, 5) + ')');
    setEstado_(fecha, ruta, st);
    cerrarAvisosSiCompleta_(c, fecha, ruta, st);
  });
}
/** Si a la ruta ya no le falta personal, se cierran sus avisos de falta y de solicitud. */
function cerrarAvisosSiCompleta_(c, fecha, ruta, st) {
  if (vistaRuta_(c, ruta, st).faltan !== 0) return;
  delete st.sol; setEstado_(fecha, ruta, st);
  const av = getAvisos_(fecha);
  av.forEach(x => { if (x.ruta === ruta && (x.tipo === 'FALTA' || x.tipo === 'SOLICITUD')) x.leido = true; });
  setAvisos_(fecha, av);
}

/**
 * El colaborador que faltó llegó tarde: se levanta su falta y queda libre (reserva).
 * Sirve si ya fue reemplazado, o si su ruta salió sin él. Opcional: asignarlo de una vez a otra ruta que aún no sale
 * (ocupa el lugar de un AR marcado con Falta en esa ruta; si no hay, se agrega).
 */
function levantarFalta(token, ruta, dni, destino) {
  return adminAccion_(token, ruta, (c, fecha, adm) => {
    dni = String(dni);
    const d = estadosDia_(c, fecha), st = d.estados[ruta], h = hora_().slice(0, 5);
    const f = (st.faltas || []).find(x => x.dni === dni && !x.lev);
    if (f) f.lev = { hora: h, por: adm };
    else if (st.ar.indexOf(dni) >= 0 && st.marca[dni] === 'F' && !(st.lev && st.lev[dni])) {
      if (!st.ini) throw new Error('La ruta ' + ruta + ' aún no sale: márcalo como Presente en esa ruta.');
      st.lev = st.lev || {}; st.lev[dni] = { hora: h, por: adm };
    } else throw new Error('Ese colaborador no tiene una falta por levantar en la ruta ' + ruta + '.');
    delete d.aus[dni];
    st.notas.push(nombre_(c, dni) + ' llegó tarde: falta levantada (' + adm + ' ' + h + ')');
    setEstado_(fecha, ruta, st);
    if (st.ini) tardanzaRegistro_(fecha, ruta, dni, h, adm);
    if (destino && clave_(destino) !== clave_(ruta)) {
      const rd = rutaCfg_(c, destino).ruta, dst = d.estados[rd];
      if ((c.personal[dni] || {}).cargo !== 'AUXILIAR') throw new Error('Solo los auxiliares se asignan a otra ruta desde aquí. La falta ya quedó levantada.');
      if (dst.ini) throw new Error('La ruta ' + rd + ' ya salió. La falta quedó levantada; asígnalo a otra ruta.');
      const iF = dst.ar.findIndex(x => dst.marca[x] === 'F');
      if (iF >= 0) {
        const old = dst.ar[iF];
        dst.ar.splice(iF, 1, dni); delete dst.marca[old];
        dst.faltas.push({ dni: old, rol: 'AR', hora: h, por: dni, mf: 1 });
        d.aus[old] = 1;
        dst.notas.push(nombre_(c, dni) + ' reemplaza a ' + nombre_(c, old) + ' (' + adm + ' ' + h + ')');
      } else {
        if (dst.ar.length >= MAX_AR) throw new Error('La ruta ' + rd + ' ya tiene ' + MAX_AR + ' auxiliares. La falta quedó levantada.');
        dst.ar.push(dni);
        dst.notas.push(nombre_(c, dni) + ' agregado desde reserva, llegó tarde (' + adm + ' ' + h + ')');
      }
      dst.marca[dni] = 'P';
      setEstado_(fecha, rd, dst);
      cerrarAvisosSiCompleta_(c, fecha, rd, dst);
    }
    setAus_(fecha, d.aus);
  });
}
/** Ruta ya iniciada: su fila FALTA en Registro pasa a TARDANZA con la hora de llegada. */
function tardanzaRegistro_(fecha, ruta, dni, h, adm) {
  const sh = ss_().getSheetByName('Registro'); if (!sh || sh.getLastRow() < 2) return;
  const v = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] === fecha && v[i][2] === ruta && v[i][4] === dni && v[i][6] === 'FALTA') {
      sh.getRange(i + 1, 7, 1, 2).setNumberFormat('@').setValues([['TARDANZA', (v[i][7] ? v[i][7] + '; ' : '') + 'Llegó ' + h + ' (falta levantada por ' + adm + ')']]);
    }
  }
}

function quitarAr(token, ruta, dni) {
  return adminAccion_(token, ruta, (c, fecha, adm) => {
    const st = getEstado_(c, fecha, ruta);
    if (st.ini) throw new Error('La ruta ya salió. Reábrela para cambiar el personal.');
    const i = st.ar.indexOf(String(dni));
    if (i < 0) throw new Error('Ese colaborador no está en la ruta.');
    st.ar.splice(i, 1);
    delete st.marca[dni];
    st.notas.push(nombre_(c, dni) + ' retirado de la ruta (' + adm + ' ' + hora_().slice(0, 5) + ')');
    setEstado_(fecha, ruta, st);
  });
}

/**
 * Alguien vuelve a una ruta de la que había salido hoy (p. ej. el conductor titular regresa).
 * Si había faltado (estaba marcado con F), su falta queda como «llegó tarde» (falta levantada); si solo se había cambiado, se borra.
 */
function volvioARuta_(c, st, dni, h, adm) {
  let tarde = false;
  st.faltas = (st.faltas || []).filter(f => {
    if (f.dni !== dni || f.lev) return true;
    if (f.mf) { f.lev = { hora: h, por: adm }; tarde = true; return true; }
    return false;   // cambio sin falta marcada (o registro antiguo): no cuenta como falta
  });
  if (tarde) st.notas.push(nombre_(c, dni) + ' llegó tarde: falta levantada (' + adm + ' ' + h + ')');
}

function cambiarChofer(token, ruta, dniNuevo) {
  return adminAccion_(token, ruta, (c, fecha, adm) => {
    const d = estadosDia_(c, fecha);
    const st = d.estados[ruta];
    if (st.ini) throw new Error('La ruta ya salió. Reábrela para cambiar el responsable.');
    if (!candidatosChofer_(c, ruta, d.estados, d.aus).some(p => p.dni === dniNuevo)) throw new Error('Ese conductor no puede ser responsable de esta ruta hoy.');
    const viejo = st.chofer, h = hora_().slice(0, 5);
    // Solo es FALTA si el que sale estaba marcado con F. Si no, solo se cambia y queda libre (personal disponible).
    const falto = st.marca[viejo] === 'F';
    if (falto) { st.faltas.push({ dni: viejo, rol: 'RESPONSABLE', hora: h, por: dniNuevo, mf: 1 }); d.aus[viejo] = 1; }
    else delete d.aus[viejo];
    delete st.marca[viejo];
    volvioARuta_(c, st, dniNuevo, h, adm);
    delete d.aus[dniNuevo];
    setAus_(fecha, d.aus);
    st.chofer = dniNuevo;
    st.marca[dniNuevo] = 'P';
    st.notas.push(falto ? 'Responsable: ' + nombre_(c, dniNuevo) + ' reemplaza a ' + nombre_(c, viejo) + ' (' + adm + ' ' + h + ')'
      : 'Responsable cambiado a ' + nombre_(c, dniNuevo) + '; ' + nombre_(c, viejo) + ' queda disponible (' + adm + ' ' + h + ')');
    setEstado_(fecha, ruta, st);
  });
}

function adminFinalizar(token, ruta) {
  return adminAccion_(token, ruta, (c, fecha, adm) => finalizarComun_(c, fecha, ruta, adm));
}

function reabrirRuta(token, ruta) {
  return adminAccion_(token, ruta, (c, fecha, adm) => {
    const st = getEstado_(c, fecha, ruta);
    if (st.ini) {
      quitarFilas_(hoja_('Registro', CAB_REGISTRO), fecha, ruta, 0, 2);
      quitarFilas_(hoja_('Cierres', CAB_CIERRES), fecha, ruta, 0, 1);
      const fd = fecha.split('-').reverse().join('/');
      [[ss_().getSheetByName('Mes ' + fecha.slice(0, 7)), r => r[0] === fd && r[1] === ruta],
       [ss_().getSheetByName('Dia ' + fecha), r => r[0] === ruta]].forEach(x => {   // 'Dia' = hojas antiguas
        const sh = x[0]; if (!sh || sh.getLastRow() <= 2) return;
        const v = sh.getDataRange().getDisplayValues();
        const keep = v.filter((r, i) => i < 2 || !x[1](r));
        if (keep.length < v.length) { sh.getRange(3, 1, Math.max(1, sh.getMaxRows() - 2), v[0].length).clearContent(); sh.getRange(1, 1, keep.length, keep[0].length).setNumberFormat('@').setValues(keep); }
      });
    }
    st.final = ''; st.ini = ''; st.aut = ''; st.quien = '';
    st.notas.push('Reabierta por ' + adm + ' ' + hora_().slice(0, 5));
    setEstado_(fecha, ruta, st);
    aviso_(fecha, ruta, 'INFO', 'Ruta ' + ruta + ' reabierta por ' + adm + '.');
  });
}

function iniciarRuta(token, ruta, autorizarIncompleta) {
  return adminAccion_(token, ruta, (c, fecha, adm) => {
    const st = getEstado_(c, fecha, ruta);
    if (st.ini) throw new Error('La ruta ya fue iniciada a las ' + st.ini + '.');
    const v = vistaRuta_(c, ruta, st);
    if (!st.final) {
      if (!autorizarIncompleta) throw new Error('El transportista aún no finaliza la asistencia.');
      if (v.completa) throw new Error('La asistencia está completa: finalízala primero (o por el transportista).');
      st.final = hora_();
    }
    if (!v.completa) {
      if (!autorizarIncompleta) throw new Error('Al personal le faltan ' + v.faltan + ' AR: autoriza la salida incompleta o completa el personal.');
      if (v.resp.marca !== 'P') throw new Error('No se puede salir sin responsable presente.');
      st.aut = adm;
    } else st.aut = '';
    st.ini = hora_();
    st.quien = adm;
    escribirInicio_(c, fecha, ruta, st, adm);
    setEstado_(fecha, ruta, st);
    aviso_(fecha, ruta, 'INFO', 'Ruta ' + ruta + ' iniciada por ' + adm + ' a las ' + st.ini.slice(0, 5) + '.');
    const a = getAvisos_(fecha);
    a.forEach(x => { if (x.ruta === ruta && x.tipo !== 'INFO') x.leido = true; });
    setAvisos_(fecha, a);
  });
}

/** Escribe en el Sheet: Registro (una fila por persona), Cierres (una por ruta) y la hoja del día. */
function escribirInicio_(c, fecha, ruta, st, adm) {
  const v = vistaRuta_(c, ruta, st);
  const r = rutaCfg_(c, ruta);
  const hora = st.ini || hora_();
  const aut = st.aut || '';
  const reg = hoja_('Registro', CAB_REGISTRO), cie = hoja_('Cierres', CAB_CIERRES);
  quitarFilas_(reg, fecha, ruta, 0, 2);
  quitarFilas_(cie, fecha, ruta, 0, 1);

  const filas = [];
  const nota = v.resp.reemplazo ? 'Reemplaza al titular ' + nombre_(c, r.chofer) : '';
  filas.push([fecha, hora, ruta, 'RESPONSABLE', st.chofer, nombre_(c, st.chofer), v.resp.marca === 'P' ? 'PRESENTE' : 'FALTA', nota, aut]);
  v.ar.forEach(a => filas.push([fecha, hora, ruta, 'AR', a.dni, a.nombre, a.marca === 'P' ? 'PRESENTE' : 'FALTA', a.habitual ? '' : 'Reserva', aut]));
  st.faltas.forEach(f => filas.push([fecha, hora, ruta, f.rol, f.dni, nombre_(c, f.dni), 'FALTA', 'Reemplazado', aut]));
  agregar_(reg, filas);

  agregar_(cie, [[fecha, ruta, nombre_(c, st.chofer), String(v.presentes), String(r.req), st.final, hora, aut, adm, st.notas.join(' | ')]]);

  const mes = hojaMes_(fecha);
  const ars = v.ar.filter(a => a.marca === 'P').map(a => a.nombre);
  const obs = [aut ? 'SALIDA INCOMPLETA AUTORIZADA POR ' + aut : ''].concat(st.notas).filter(x => x).join(' | ');
  const fila = [fecha.split('-').reverse().join('/'), ruta, nombre_(c, st.chofer)].concat([0, 1, 2, 3, 4].map(i => ars[i] || '')).concat([hora, obs]);
  agregar_(mes, [fila]);
}

function marcarAvisosLeidos(token, hastaId) {
  sesion_(token, 'ADMIN');
  return conLock_(() => {
    const fecha = hoy_();
    const a = getAvisos_(fecha);
    a.forEach(x => { if (x.id <= hastaId) x.leido = true; });
    setAvisos_(fecha, a);
    return true;
  });
}

/* ===================== Administrador: personal y transportes ===================== */

function listarPersonal(token) {
  sesion_(token, 'ADMIN');
  const c = cfg_();
  const hab = {};
  Object.keys(c.habit).forEach(r => c.habit[r].forEach(d => hab[d] = r));
  const resp = {};
  c.rutas.forEach(r => resp[r.chofer] = r.ruta);
  return Object.keys(c.personal).map(k => c.personal[k]).map(p => ({
    dni: p.dni, nombre: p.nombre, cargo: p.cargo, activo: p.activo,
    ruta: p.cargo === 'AUXILIAR' ? (hab[p.dni] || 'Reserva') : (resp[p.dni] || p.funcion || '')
  })).sort((a, b) => a.nombre.localeCompare(b.nombre));
}

/* ---------- Consulta de DNI (Decolecta) ---------- */
// El token se guarda en: Configuración del proyecto > Propiedades de la secuencia de comandos > DECOLECTA_TOKEN
const DNI_PRUEBA = '77052685';

function nombreDni_(o) {
  if (o && o.data && typeof o.data === 'object') o = o.data;
  o = o || {};
  const g = k => String(o[k] || '').trim();
  const ap = [g('first_last_name') || g('apellido_paterno') || g('apellidoPaterno'),
              g('second_last_name') || g('apellido_materno') || g('apellidoMaterno')].filter(Boolean).join(' ');
  const nom = g('first_name') || g('nombres') || g('nombre');
  let n = [ap, nom].filter(Boolean).join(' ');   // formato de la hoja Personal: APELLIDOS NOMBRES
  if (!n) n = g('full_name') || g('nombre_completo') || g('nombreCompleto');
  return n.replace(/\s+/g, ' ').trim().toUpperCase();
}

/** Hoja Padron_DNI: memoria permanente de nombres ya consultados (un DNI nunca gasta dos consultas). */
function padronBuscar_(dni) {
  const sh = ss_().getSheetByName('Padron_DNI');
  if (!sh || sh.getLastRow() < 2) return '';
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).trim() === dni) return String(v[i][1]).trim();
  return '';
}
function padronGuardar_(dni, nombre, fuente) {
  try {
    if (padronBuscar_(dni)) return;
    agregar_(hoja_('Padron_DNI', CAB_PADRON), [[dni, nombre, fuente, Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm')]]);
  } catch (e) {}
}

/** Devuelve {estado:'OK'|'NO_ENCONTRADO'|'SIN_TOKEN'|'ERROR', nombre, origen, mensaje}. forzar=true salta la memoria. */
function decolecta_(dni, forzar) {
  const ck = 'DNI_' + dni;
  if (!forzar) {
    const memo = padronBuscar_(dni) || cache_().get(ck);
    if (memo) return { estado: 'OK', nombre: memo, origen: 'padron' };
  }
  const tok = props_().getProperty('DECOLECTA_TOKEN');
  if (!tok) return { estado: 'SIN_TOKEN' };
  let r;
  try {
    r = UrlFetchApp.fetch('https://api.decolecta.com/v1/reniec/dni?numero=' + encodeURIComponent(dni), {
      method: 'get', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + tok, Accept: 'application/json' }
    });
  } catch (e) { return { estado: 'ERROR', mensaje: 'No se pudo conectar con el servicio de DNI.' }; }
  const code = r.getResponseCode();
  if (code === 200) {
    let nombre = '';
    try { nombre = nombreDni_(JSON.parse(r.getContentText())); } catch (e) {}
    if (!nombre) return { estado: 'NO_ENCONTRADO' };
    cache_().put(ck, nombre, 21600);
    padronGuardar_(dni, nombre, 'Decolecta');
    return { estado: 'OK', nombre: nombre, origen: 'api' };
  }
  if (code === 404 || code === 422) return { estado: 'NO_ENCONTRADO' };
  if (code === 401 || code === 403) return { estado: 'ERROR', mensaje: 'El token de Decolecta no es válido o está vencido.' };
  if (code === 429) return { estado: 'ERROR', mensaje: 'Se alcanzó el límite de consultas de Decolecta.' };
  return { estado: 'ERROR', mensaje: 'El servicio de DNI respondió con error (' + code + ').' };
}

/** Ejecútala una vez desde el editor para probar el token y aceptar el permiso de conexión externa. */
function probarDecolecta() {
  const r = decolecta_(DNI_PRUEBA, true);
  Logger.log(JSON.stringify(r));
  return r;
}

/** Al escribir un DNI: ¿ya existe en Personal? Si no, busca el nombre. */
function consultarDni(token, dni) {
  sesion_(token, 'ADMIN');
  dni = String(dni || '').trim();
  if (!/^\d{8}$/.test(dni)) throw new Error('El DNI debe tener 8 dígitos.');
  const p = cfg_().personal[dni];
  if (p) return { existe: true, nombre: p.nombre, cargo: p.cargo, activo: p.activo };
  const r = decolecta_(dni);
  return { existe: false, estado: r.estado, nombre: r.nombre || '', origen: r.origen || '', mensaje: r.mensaje || '' };
}

function guardarPersona(token, p) {
  sesion_(token, 'ADMIN');
  return conLock_(() => {
    const dni = String(p.dni || '').trim();
    const nombre = String(p.nombre || '').trim().replace(/\s+/g, ' ').toUpperCase();
    const cargo = String(p.cargo || '').trim().toUpperCase().replace('CHOFER', 'CONDUCTOR');
    const activo = p.activo === 'NO' ? 'NO' : 'SI';
    if (!/^\d{6,12}$/.test(dni)) throw new Error('DNI inválido (solo números).');
    if (!nombre) throw new Error('Falta el nombre.');
    if (['CONDUCTOR', 'AUXILIAR', 'SUPERVISOR'].indexOf(cargo) < 0) throw new Error('Cargo inválido.');
    const c = cfg_();
    const existe = !!c.personal[dni];
    if (p.nuevo && existe) throw new Error('Ya existe un colaborador con ese DNI.');
    if (!p.nuevo && !existe) throw new Error('El colaborador no existe.');
    const lidera = c.rutas.find(r => r.chofer === dni);
    if (activo === 'NO' && lidera) throw new Error('Es el responsable de la ruta ' + lidera.ruta + '. Primero asigna otro responsable a esa ruta (edita al nuevo conductor y elige la ruta ' + lidera.ruta + '); si solo falta hoy, usa el reemplazo en la ruta.');
    if (lidera && cargo === 'AUXILIAR') throw new Error('Es el responsable de la ruta ' + lidera.ruta + '. Primero asigna otro responsable a esa ruta.');

    // Ruta elegida en el formulario (una sola por colaborador)
    // Si no se envía la ruta (p. ej. dar de baja o reactivar), se conserva la que ya tenía.
    const prevRuta = lidera ? lidera.ruta : ((c.personal[dni] || {}).funcion || Object.keys(c.habit).find(r => c.habit[r].indexOf(dni) >= 0) || '');
    const pr = (p.ruta === undefined && p.asig === undefined) ? prevRuta : String(p.ruta || '').trim();
    const esAcerca = clave_(pr) === ACERCAMIENTO || String(p.asig || '').toUpperCase() === ACERCAMIENTO;
    const sinRuta = !pr || clave_(pr) === 'RESERVA' || esAcerca || activo === 'NO';
    const ruta = sinRuta ? null : c.rutas.find(r => clave_(r.ruta) === clave_(pr));
    if (!sinRuta && !ruta) throw new Error('La ruta ' + pr + ' no existe en la hoja Rutas.');
    if (esAcerca && cargo !== 'CONDUCTOR') throw new Error('Acercamiento solo aplica a conductores.');

    let quitarA = '';   // responsable anterior que queda sin ruta (si se confirma el reemplazo)
    if (ruta && cargo === 'AUXILIAR') {
      const fijos = (c.habit[ruta.ruta] || []).filter(d => d !== dni);
      if (fijos.length >= ruta.req) throw new Error('La ruta ' + ruta.ruta + ' ya tiene sus ' + ruta.req + ' AR fijos (' + fijos.map(d => nombre_(c, d)).join(', ') + '). Quita a uno o sube los AR requeridos en «Transportes y claves».');
    }
    if (cargo !== 'AUXILIAR') {
      const avisos = [];
      if (ruta && ruta.chofer && ruta.chofer !== dni) { avisos.push('La ruta ' + ruta.ruta + ' ya tiene responsable: ' + nombre_(c, ruta.chofer) + '. Si continúas, ' + nombre_(c, ruta.chofer) + ' quedará sin ruta.'); quitarA = ruta.chofer; }
      if (lidera && (!ruta || ruta.ruta !== lidera.ruta)) avisos.push('La ruta ' + lidera.ruta + ' quedará sin responsable.');
      if (avisos.length && !p.confirmado) throw new Error('CONFIRMAR|' + avisos.join(' '));
    }
    const rutaCol = ruta ? ruta.ruta : (cargo === 'CONDUCTOR' && esAcerca && activo === 'SI' ? ACERCAMIENTO : '');
    let hallado = false;
    editarPersonal_((r, get, set) => {
      const d = get(r, 'DNI');
      if (quitarA && d === quitarA) { set(r, 'Ruta', ''); return; }
      if (d !== dni) return;
      if (hallado) return;   // si el DNI estuviera repetido en la hoja, solo se usa la primera fila
      hallado = true;
      set(r, 'Nombre', nombre); set(r, 'Cargo', cargo); set(r, 'Ruta', rutaCol); set(r, 'Activo', activo);
    });
    if (!hallado) editarPersonal_(() => {}, { DNI: dni, Nombre: nombre, Cargo: cargo, Ruta: rutaCol, Activo: activo });
    limpiarCfg_();
    return listarPersonal(token);
  });
}

function listarTransportes(token) {
  sesion_(token, 'ADMIN');
  const c = cfg_();
  const con = {};
  accesos_().forEach(a => con[a.Codigo.toUpperCase()] = a.Activo === 'SI');
  const lider = {}; c.rutas.forEach(r => lider[r.chofer] = r.ruta);
  const habRuta = {}; Object.keys(c.habit).forEach(r => c.habit[r].forEach(d => habRuta[d] = r));
  // 'ruta' = transporte al que ya están asignados ('' = libres). El formulario solo ofrece libres (o los de la ruta que se edita).
  const choferes = Object.keys(c.personal).map(k => c.personal[k]).filter(p => p.activo && (p.cargo === 'CONDUCTOR' || p.cargo === 'SUPERVISOR'))
    .map(p => ({ dni: p.dni, nombre: p.nombre, cargo: p.cargo, ruta: lider[p.dni] || '', acerca: p.funcion === ACERCAMIENTO })).sort((a, b) => a.nombre.localeCompare(b.nombre));
  const auxiliares = Object.keys(c.personal).map(k => c.personal[k]).filter(p => p.activo && p.cargo === 'AUXILIAR')
    .map(p => ({ dni: p.dni, nombre: p.nombre, ruta: habRuta[p.dni] || '' })).sort((a, b) => a.nombre.localeCompare(b.nombre));
  return {
    transportes: c.rutas.map(r => ({
      ruta: r.ruta, chofer: r.chofer, choferNombre: nombre_(c, r.chofer), req: r.req,
      ar: (c.habit[r.ruta] || []).map(d => ({ dni: d, nombre: nombre_(c, d) })), clave: !!con[r.ruta.toUpperCase()]
    })),
    choferes: choferes, auxiliares: auxiliares,
    admins: ADMINS
  };
}

function guardarTransporte(token, t) {
  sesion_(token, 'ADMIN');
  return conLock_(() => {
    const ruta = String(t.ruta || '').trim().toUpperCase();
    if (!/^[A-Z0-9]{2,10}$/.test(ruta)) throw new Error('Código inválido (2 a 10 letras o números).');
    const c = cfg_();
    const existe = c.rutas.some(r => clave_(r.ruta) === clave_(ruta));
    if (t.nuevo && existe) throw new Error('Ese código de transporte ya existe.');
    if (!t.nuevo && !existe) throw new Error('El transporte no existe.');
    // Responsable y auxiliares se pueden elegir aquí mismo: se guardan en la columna Ruta de la hoja Personal
    // (el mismo dato que «Gestionar personal»; no hay que asignarlo dos veces).
    const req = Number(t.req);
    if (!(req >= 0 && req <= 5)) throw new Error('AR requeridos debe estar entre 0 y 5.');
    const real = existe ? c.rutas.find(r => clave_(r.ruta) === clave_(ruta)).ruta : ruta;
    const conPersonal = t.chofer !== undefined || t.ar !== undefined;
    const actuales = existe ? (c.habit[real] || []) : [];
    const ars = t.ar !== undefined ? (t.ar || []).map(String) : actuales.slice();
    if (new Set(ars).size !== ars.length) throw new Error('Hay un auxiliar repetido.');
    if (ars.length > req) throw new Error(t.ar !== undefined ? 'Elegiste ' + ars.length + ' auxiliares y la ruta requiere ' + req + '. Sube los AR requeridos o quita personal.'
      : 'La ruta ' + real + ' tiene ' + ars.length + ' auxiliares fijos. Para bajar a ' + req + ', primero quita auxiliares.');
    const lider = {}; c.rutas.forEach(r => { if (r.chofer) lider[r.chofer] = r.ruta; });
    const habDe = {}; Object.keys(c.habit).forEach(r => c.habit[r].forEach(d => habDe[d] = r));
    ars.forEach(d => {
      const p = c.personal[d];
      if (!p || !p.activo || p.cargo !== 'AUXILIAR') throw new Error('El DNI ' + d + ' no es un auxiliar activo.');
      if (habDe[d] && habDe[d] !== real) throw new Error(p.nombre + ' ya es auxiliar fijo de la ruta ' + habDe[d] + '.');
    });
    const ch = t.chofer !== undefined ? String(t.chofer || '') : (existe ? c.rutas.find(r => r.ruta === real).chofer : '');
    if (ch) {
      const p = c.personal[ch];
      if (!p || !p.activo || (p.cargo !== 'CONDUCTOR' && p.cargo !== 'SUPERVISOR')) throw new Error('El responsable debe ser un conductor o supervisor activo.');
      if (lider[ch] && lider[ch] !== real) throw new Error(p.nombre + ' ya es responsable de la ruta ' + lider[ch] + '.');
    }
    reescribir_('Rutas', v => {
      const c0 = v[0], iR = c0.indexOf('Ruta'), iQ = c0.indexOf('AR_Requeridos');
      const i = v.findIndex((r, k) => k > 0 && clave_(r[iR]) === clave_(real));
      const fila = c0.map(() => ''); fila[iR] = real; if (iQ >= 0) fila[iQ] = String(req);
      if (i > 0) { v[i][iR] = real; if (iQ >= 0) v[i][iQ] = String(req); } else v.push(fila);
      return v;
    });
    if (conPersonal) {
      const sel = {}; ars.forEach(d => sel[d] = 1);
      editarPersonal_((r, get, set) => {
        const d = get(r, 'DNI'), cg = get(r, 'Cargo').toUpperCase(), rt = clave_(get(r, 'Ruta'));
        if (d === ch) { set(r, 'Ruta', real); return; }                                   // nuevo responsable
        if (cg !== 'AUXILIAR' && rt === clave_(real) && d !== ch) { set(r, 'Ruta', ''); return; }   // responsable anterior: queda sin ruta
        if (cg === 'AUXILIAR' && sel[d]) { set(r, 'Ruta', real); return; }               // auxiliar elegido
        if (cg === 'AUXILIAR' && rt === clave_(real)) set(r, 'Ruta', '');                // auxiliar quitado: a la reserva
      });
    }
    limpiarCfg_();
    let claveNueva = '';
    if (t.nuevo) { claveNueva = claveAzar_(); fijarClave_(real, 'TRANSPORTE', 'Transporte ' + real, claveNueva); }
    return { lista: listarTransportes(token), claveNueva: claveNueva };
  });
}

/**
 * Elimina un código de transporte (p. ej. el conductor renunció y el código ya no se usa).
 * Sus AR habituales pasan a la reserva, el acceso se desactiva y el historial del Excel se conserva.
 * El reemplazo temporal (falta / vacaciones) NO usa esto: se hace desde la ruta con "Cambiar responsable".
 */
function eliminarTransporte(token, ruta, bajaChofer) {
  sesion_(token, 'ADMIN');
  return conLock_(() => {
    const c = cfg_();
    const rt = c.rutas.find(r => clave_(r.ruta) === clave_(ruta));
    if (!rt) throw new Error('El transporte no existe.');
    const fecha = hoy_();
    if (getEstado_(c, fecha, rt.ruta).ini) throw new Error('La ruta ' + rt.ruta + ' ya salió hoy. Reábrela antes de eliminarla.');
    reescribir_('Rutas', v => { const iR = v[0].indexOf('Ruta'); return v.filter((r, i) => i === 0 || clave_(r[iR]) !== clave_(rt.ruta)); });
    editarPersonal_((r, get, set) => {
      if (clave_(get(r, 'Ruta')) === clave_(rt.ruta)) set(r, 'Ruta', '');
      if (bajaChofer && rt.chofer && get(r, 'DNI') === rt.chofer) set(r, 'Activo', 'NO');
    });
    reescribir_('Accesos', v => { v.forEach((r, i) => { if (i > 0 && String(r[0]).toUpperCase() === rt.ruta.toUpperCase()) r[5] = 'NO'; }); return v; });
    props_().deleteProperty('E_' + fecha + '_' + rt.ruta);
    limpiarCfg_();
    revisarSesiones_();
    return listarTransportes(token);
  });
}

/**
 * EJECUTAR UNA VEZ desde el editor. Llena la columna «Clave» de la hoja Accesos para los usuarios que ya existían
 * (antes solo se guardaba el hash). Prueba las claves automáticas de 4 dígitos (1000-9999) contra cada hash.
 * Las claves que se eligieron a mano no se pueden recuperar: quedan vacías y salen en el registro; restablécelas desde el panel.
 * Si se acaba el tiempo, vuelve a ejecutarla: continúa donde quedó.
 */
function recuperarClaves() {
  const ini = Date.now();
  const sh = ss_().getSheetByName('Accesos');
  if (!sh) throw new Error('Falta preparar el sistema: ejecuta la función inicializar().');
  asegurarColClave_(sh);
  const r = conLock_(() => {
    const encontrado = [], sinHallar = [];
    let pendientes = 0, cortado = false;
    reescribir_('Accesos', v => {
      const cab = v[0], iC = cab.indexOf('Clave'), iS = cab.indexOf('Salt'), iH = cab.indexOf('Hash');
      for (let i = 1; i < v.length; i++) {
        if (String(v[i][iC] || '').trim()) continue;
        if (Date.now() - ini > 270000) { cortado = true; pendientes++; continue; }
        let k = null;
        for (let n = 1000; n <= 9999; n++) if (hash_(v[i][iS], String(n)) === v[i][iH]) { k = String(n); break; }
        if (k) { v[i][iC] = k; encontrado.push(v[i][0] + ' -> ' + k); } else sinHallar.push(v[i][0]);
      }
      return v;
    });
    return { encontrado: encontrado, sinHallar: sinHallar, pendientes: pendientes, cortado: cortado };
  });
  const txt = 'Claves recuperadas: ' + r.encontrado.length + '\n' + r.encontrado.join('\n') +
    (r.sinHallar.length ? '\n\nClave personalizada (no recuperable; restablécela desde el panel): ' + r.sinHallar.join(', ') : '') +
    (r.cortado ? '\n\nSe acabó el tiempo; faltan ' + r.pendientes + '. Ejecuta recuperarClaves otra vez.' : '');
  Logger.log(txt);
  return txt;
}

function restablecerClave(token, codigo, claveElegida) {
  sesion_(token, 'ADMIN');
  return conLock_(() => {
    codigo = String(codigo || '').trim().toUpperCase();
    let acc = accesos_().find(a => a.Codigo.toUpperCase() === codigo);
    // Código creado a mano en la hoja Rutas (sin acceso todavía): se le crea su acceso de transporte.
    if (!acc && cfg_().rutas.some(r => r.ruta.toUpperCase() === codigo)) acc = { Rol: 'TRANSPORTE', Nombre: 'Transporte ' + codigo };
    if (!acc) throw new Error('Código sin acceso: ' + codigo);
    let k = String(claveElegida || '').trim();
    if (k && !/^\d{4,8}$/.test(k)) throw new Error('La clave debe tener solo números (de 4 a 8 dígitos).');
    if (!k) k = claveAzar_();
    fijarClave_(codigo, acc.Rol, acc.Nombre, k);
    cache_().remove('F_' + codigo);
    revisarSesiones_();   // la clave anterior deja de servir: se cierra la sesión guardada de ese código
    return { codigo: codigo, clave: k };
  });
}

/* ===================== Reporte del día (hoy o fechas anteriores) ===================== */

/**
 * Reporte de una fecha. Para hoy incluye también las rutas aún no iniciadas (estado actual);
 * para días anteriores sale de lo escrito en el Sheet (Cierres + Registro).
 */
/** Personal que faltó en la fecha (hoy: estado en vivo; fechas pasadas: lo guardado en Registro/Cierres al iniciar cada ruta). */
function reporteFaltas(token, fecha) {
  sesion_(token, 'ADMIN');
  fecha = String(fecha || hoy_());
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error('Fecha inválida');
  if (fecha > hoy_()) throw new Error('No se puede consultar una fecha posterior a hoy.');
  const c = cfg_();
  let filas;
  if (fecha === hoy_()) {
    const cd = cfgDia_(fecha);
    filas = faltasDia_(cd, estadosDia_(cd, fecha).estados);
  } else {
    const notas = {};
    leer_('Cierres').filter(r => r.Fecha === fecha).forEach(r => notas[r.Ruta] = String(r.Notas || '').split(' | '));
    filas = leer_('Registro').filter(r => r.Fecha === fecha && (r.Estado === 'FALTA' || r.Estado === 'TARDANZA')).map(r => {
      const pie = ' reemplaza a ' + r.Nombre + ' (';
      const n = (notas[r.Ruta] || []).find(x => x.indexOf(pie) > 0);
      const por = n ? n.slice(0, n.indexOf(pie)).replace(/^Responsable: /, '') : '';
      const dep = /^Reemplazado/.test(r.Nota || ''), ll = /Llegó (\d{2}:\d{2})/.exec(r.Nota || '');
      const m = n ? /(\d{2}:\d{2})\)\s*$/.exec(n) : null;
      return { dni: r.DNI, nombre: r.Nombre, cargo: (c.personal[r.DNI] || {}).cargo || '', rol: r.Rol === 'AR' ? 'AR' : 'RESPONSABLE', ruta: r.Ruta, estado: ll ? 'LEVANTADA' : (dep ? 'REEMPLAZADO' : 'SIN REEMPLAZO'), por: por, hora: dep ? (m ? m[1] : r.Hora.slice(0, 5)) : '', llego: ll ? ll[1] : '', ahora: '' };
    }).sort((a, b) => a.ruta.localeCompare(b.ruta));
  }
  return { fecha: fecha, esHoy: fecha === hoy_(), filas: filas };
}

/** Faltas de una ruta para el reporte: conductor primero; cada una con su reemplazo en la misma posición. */
function cambiosOrden_(l) { return l.filter(x => x.cond).concat(l.filter(x => !x.cond)); }

function reporteDia(token, fecha) {
  sesion_(token, 'ADMIN');
  fecha = String(fecha || hoy_());
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error('Fecha inválida');
  if (fecha > hoy_()) throw new Error('No se puede consultar una fecha posterior a hoy.');
  const c = cfg_(), pg = progDia_(fecha);
  const reg = leer_('Registro').filter(r => r.Fecha === fecha);
  const cie = {};
  leer_('Cierres').filter(r => r.Fecha === fecha).forEach(r => cie[r.Ruta] = r);
  const porRuta = {};
  reg.forEach(r => { (porRuta[r.Ruta] = porRuta[r.Ruta] || []).push(r); });

  const filas = [];
  let cdia = null;
  const cdD = () => cdia || (cdia = cfgDia_(fecha));
  const lista = c.rutas.filter(r => progRuta_(pg, r.ruta)).map(r => ({ ruta: r.ruta, chofer: r.chofer }));
  Object.keys(cie).forEach(k => { if (!lista.some(x => x.ruta === k)) lista.push({ ruta: k, chofer: '' }); });
  lista.forEach(rt => {
    const ruta = rt.ruta, cr = cie[ruta], g = porRuta[ruta] || [];
    if (cr) {
      const resp = g.find(x => x.Rol === 'RESPONSABLE' && x.Nota !== 'Reemplazado' && x.Estado === 'PRESENTE') || g.find(x => x.Rol === 'RESPONSABLE' && x.Nota !== 'Reemplazado') || {};
      const ar = g.filter(x => x.Rol === 'AR' && x.Estado === 'PRESENTE').map(x => x.Nombre);
      const notasArr = String(cr.Notas || '').split(' | ').filter(Boolean);
      const reemp = cambiosOrden_(g.filter(x => x.Estado === 'FALTA' || x.Estado === 'TARDANZA').map(x => {
        const pie = ' reemplaza a ' + x.Nombre + ' (';
        const n = /^Reemplazado/.test(x.Nota || '') ? notasArr.find(y => y.indexOf(pie) > 0) : null;
        return { nombre: x.Nombre, cond: x.Rol !== 'AR', tarde: /Llegó \d{2}:\d{2}/.test(x.Nota || ''),
          por: n ? n.slice(0, n.indexOf(pie)).replace(/^Responsable: /, '') : (/^Reemplazado/.test(x.Nota || '') ? 'reemplazado' : 'sin reemplazo') };
      }));
      filas.push({
        placa: (pg.ok && pg.codigos[clave_(ruta)] || {}).placa || '',
        ruta: ruta, estado: 'EN RUTA', responsable: cr.Responsable, titular: rt.chofer ? nombre_(c, rt.chofer) : cr.Responsable, reemplazoResp: (resp.Nota || '').indexOf('Reemplaza') === 0,
        ar: ar, req: Number(cr.AR_Requeridos) || 0, presentes: Number(cr.AR_Presentes) || 0,
        finalizo: cr.Hora_Finalizo, inicio: cr.Hora_Inicio,
        incompleta: !!cr.Salida_Incompleta_Autorizada_Por, autorizo: cr.Salida_Incompleta_Autorizada_Por,
        iniciadaPor: cr.Iniciada_Por, faltas: reemp, notas: notasArr.filter(y => y.indexOf(' reemplaza a ') < 0).join(' | ')
      });
    } else if (fecha === hoy_()) {
      const cd = cdD(), d = estadosDia_(cd, fecha), v = vistaRuta_(cd, ruta, d.estados[ruta]);
      filas.push({
        placa: v.placa,
        ruta: ruta, estado: ({ ESPERANDO: 'SIN INGRESAR', MARCANDO: 'MARCANDO', INCOMPLETA: 'INCOMPLETA', LISTA: 'LISTO (sin iniciar)', EN_RUTA: 'EN RUTA' })[v.estado],
        responsable: v.resp.nombre, titular: nombre_(c, rt.chofer), reemplazoResp: v.resp.reemplazo,
        ar: v.ar.filter(a => a.marca === 'P').map(a => a.nombre), req: v.req, presentes: v.presentes,
        finalizo: v.final, inicio: '', incompleta: false, autorizo: '', iniciadaPor: '',
        faltas: cambiosOrden_(faltasDia_(cd, { [ruta]: d.estados[ruta] }).map(f => ({ nombre: f.nombre, cond: f.rol !== 'AR', tarde: f.estado === 'LEVANTADA',
          por: f.por || (f.estado === 'PENDIENTE' ? 'pendiente' : 'sin reemplazo') }))),
        notas: d.estados[ruta].notas.filter(y => y.indexOf(' reemplaza a ') < 0).join(' | ')
      });
    }
  });
  const iniciadas = filas.filter(f => f.estado === 'EN RUTA');
  return {
    fecha: fecha, esHoy: fecha === hoy_(), filas: filas,
    programacion: { ok: !!pg.ok, sinDoc: !!pg.sinDoc, archivo: pg.archivo, error: pg.error || '' },
    resumen: {
      rutas: lista.length, iniciadas: iniciadas.length,
      incompletas: iniciadas.filter(f => f.incompleta).length,
      personas: iniciadas.reduce((a, f) => a + 1 + f.ar.length, 0),
      reemplazos: iniciadas.filter(f => f.reemplazoResp).length
    }
  };
}
