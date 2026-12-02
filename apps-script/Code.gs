/**
 * Invitación: los 70 años de Esperanza (Panchita)
 * Conecta la invitación con dos hojas de Google en tu Drive:
 *   - "Fiesta 70 Panchita – Confirmaciones"  (pestañas Invitados, Confirmaciones y Resumen)
 *   - "Fiesta 70 Panchita – Mensajes"         (columna "Mostrar" para ocultar mensajes)
 *
 * Cómo instalarlo (una sola vez):
 *   1. Entra a https://script.google.com, crea un proyecto nuevo y pega este código.
 *   2. Arriba, elige la función "crearHojas" y pulsa "Ejecutar". Acepta los permisos.
 *      Se crean las dos hojas en tu Drive (los enlaces quedan en el registro de ejecución).
 *      Si ya la habías ejecutado con una versión anterior, ejecútala otra vez:
 *      no borra nada, solo agrega lo que falta (la pestaña Invitados).
 *   3. Implementar > Nueva implementación > tipo "Aplicación web".
 *        Ejecutar como: Yo
 *        Quién tiene acceso: Cualquier persona
 *      Pulsa "Implementar" y copia la URL que termina en /exec.
 *   4. Pega esa URL en la invitación (CONFIG.api) o envíasela a Claude.
 *
 * Invitaciones personalizadas:
 *   En la pestaña "Invitados" escribe el nombre como aparecerá en la invitación
 *   (por ejemplo "Familia Rodríguez") y cuántos puestos tiene. El código y el enlace
 *   para enviar se crean solos. Si algún código no aparece, ejecuta "generarCodigos".
 *
 * Si cambias este código después, usa Implementar > Gestionar implementaciones >
 * editar (lápiz) > Versión: "Nueva versión", para que la misma URL use el código nuevo.
 */

const NOMBRE_CONFIRMACIONES = 'Fiesta 70 Panchita – Confirmaciones';
const NOMBRE_MENSAJES = 'Fiesta 70 Panchita – Mensajes';
const URL_INVITACION = 'https://dflosadar1.github.io/esperanza70/';
const COLOR = '#b0125d';

function crearHojas() {
  const props = PropertiesService.getScriptProperties();

  let idA = props.getProperty('ID_CONFIRMACIONES');
  if (!idA) {
    const ss = SpreadsheetApp.create(NOMBRE_CONFIRMACIONES);
    const sh = ss.getSheets()[0].setName('Confirmaciones');
    sh.appendRow(['Fecha', 'Nombre', '¿Asiste?', 'Personas', 'Teléfono', 'Comentario', 'Código', 'Invitación']);
    encabezado(sh);
    sh.setColumnWidth(2, 200);
    sh.setColumnWidth(6, 320);
    sh.setColumnWidth(8, 200);
    sh.getRange('A2:A').setNumberFormat('dd/mm/yyyy hh:mm');

    const res = ss.insertSheet('Resumen');
    res.getRange('A1:B1').setValues([['Resumen', '']]);
    res.getRange('A2:A5').setValues([
      ['Confirmaciones recibidas'],
      ['Dijeron que sí'],
      ['Dijeron que no'],
      ['Total de personas que vienen']
    ]);
    res.getRange('B2').setFormula('=COUNTA(Confirmaciones!B2:B)');
    res.getRange('B3').setFormula('=COUNTIF(Confirmaciones!C2:C,"Sí")');
    res.getRange('B4').setFormula('=COUNTIF(Confirmaciones!C2:C,"No")');
    res.getRange('B5').setFormula('=SUMIF(Confirmaciones!C2:C,"Sí",Confirmaciones!D2:D)');
    res.getRange('A1').setFontWeight('bold').setFontSize(14).setFontColor(COLOR);
    res.getRange('A5:B5').setFontWeight('bold');
    res.setColumnWidth(1, 260);

    idA = ss.getId();
    props.setProperty('ID_CONFIRMACIONES', idA);
  }
  prepararInvitados(SpreadsheetApp.openById(idA));

  let idM = props.getProperty('ID_MENSAJES');
  if (!idM) {
    const ss = SpreadsheetApp.create(NOMBRE_MENSAJES);
    const sh = ss.getSheets()[0].setName('Mensajes');
    sh.appendRow(['Fecha', 'Nombre', 'Mensaje', 'Mostrar', 'Código']);
    encabezado(sh);
    sh.setColumnWidth(2, 180);
    sh.setColumnWidth(3, 460);
    sh.getRange('A2:A').setNumberFormat('dd/mm/yyyy hh:mm');
    sh.getRange('C2:C').setWrap(true);
    idM = ss.getId();
    props.setProperty('ID_MENSAJES', idM);
  }

  Logger.log('Confirmaciones e invitados: ' + SpreadsheetApp.openById(idA).getUrl());
  Logger.log('Mensajes: ' + SpreadsheetApp.openById(idM).getUrl());
}

/** Crea la pestaña Invitados y lo que necesita (se puede ejecutar varias veces). */
function prepararInvitados(ss) {
  const conf = ss.getSheetByName('Confirmaciones');
  if (!conf.getRange('G1').getValue()) {
    conf.getRange('G1:H1').setValues([['Código', 'Invitación']]);
    encabezado(conf);
  }

  let inv = ss.getSheetByName('Invitados');
  if (!inv) {
    inv = ss.insertSheet('Invitados', 0);
    inv.getRange('A1:C1').setValues([['Nombre en la invitación', 'Puestos', 'Código']]);
    inv.setColumnWidth(1, 240);
    inv.setColumnWidth(3, 90);
    inv.setColumnWidth(4, 380);
    inv.setColumnWidth(5, 110);
    inv.setColumnWidth(6, 170);
    inv.getRange('A1').setNote('Escribe el nombre como aparecerá en la invitación (por ejemplo "Familia Rodríguez") y en la columna B cuántos puestos tiene. El código y el enlace se crean solos.');
  }
  // Las fórmulas viven en el encabezado (fila 1): así no se pierden al borrar o copiar filas de invitados
  if (!inv.getRange('D1').getFormula()) {
    inv.getRange('D2:F2').clearContent();
    formulasInvitados(inv);
  }

  const res = ss.getSheetByName('Resumen');
  if (res && !res.getRange('A7').getValue()) {
    res.getRange('A7:A9').setValues([['Invitaciones creadas'], ['Invitaciones sin responder'], ['Puestos reservados en total']]);
    res.getRange('B7').setFormula('=COUNTA(Invitados!C2:C)');
    res.getRange('B8').setFormula('=COUNTIF(Invitados!E2:E,"Pendiente")');
    res.getRange('B9').setFormula('=SUM(Invitados!B2:B)');
  }

  const existe = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'alEditar');
  if (!existe) ScriptApp.newTrigger('alEditar').forSpreadsheet(ss).onEdit().create();

  completarCodigos(inv);
}

function formulasInvitados(inv) {
  inv.getRange('D1').setFormula('={"Enlace para enviar"; MAP(C2:C, LAMBDA(c, IF(c="", "", "' + URL_INVITACION + '?i=" & c)))}');
  inv.getRange('E1').setFormula('={"Respuesta"; MAP(C2:C, LAMBDA(c, IF(c="", "", IFERROR(INDEX(FILTER(Confirmaciones!C2:C, Confirmaciones!G2:G=c), COUNTIF(Confirmaciones!G2:G, c)), "Pendiente"))))}');
  inv.getRange('F1').setFormula('={"Personas confirmadas"; MAP(C2:C, LAMBDA(c, IF(c="", "", IFERROR(INDEX(FILTER(Confirmaciones!D2:D, Confirmaciones!G2:G=c), COUNTIF(Confirmaciones!G2:G, c)), ""))))}');
  encabezado(inv);
}

/** Se ejecuta sola al editar la hoja: crea los códigos que falten en Invitados. */
function alEditar(e) {
  const sh = e && e.range && e.range.getSheet();
  if (sh && sh.getName() === 'Invitados') completarCodigos(sh);
}

/** Por si hace falta a mano: crea los códigos que falten. */
function generarCodigos() {
  const id = PropertiesService.getScriptProperties().getProperty('ID_CONFIRMACIONES');
  completarCodigos(SpreadsheetApp.openById(id).getSheetByName('Invitados'));
}

function completarCodigos(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const filas = sh.getRange(2, 1, n, 3).getValues();
  const usados = new Set(filas.map(r => String(r[2]).trim().toUpperCase()).filter(Boolean));
  const vistos = new Set();
  let cambio = false;
  filas.forEach(r => {
    let c = String(r[2]).trim().toUpperCase();
    if (c && vistos.has(c)) c = ''; // fila copiada de otra: necesita su propio código
    if (String(r[0]).trim() && !c) {
      do { c = codigo(); } while (usados.has(c));
      usados.add(c);
    }
    if (c !== String(r[2])) { r[2] = c; cambio = true; }
    if (c) vistos.add(c);
  });
  if (cambio) sh.getRange(2, 3, n, 1).setValues(filas.map(r => [r[2]]));
}

function codigo() {
  const letras = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  let s = '';
  for (let i = 0; i < 5; i++) s += letras.charAt(Math.floor(Math.random() * letras.length));
  return s;
}

/** Busca un código en Invitados. Devuelve {nombre, puestos, codigo} o null. */
function buscarInvitado(props, cod) {
  const c = String(cod || '').toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 8);
  if (!c) return null;
  const sh = SpreadsheetApp.openById(props.getProperty('ID_CONFIRMACIONES')).getSheetByName('Invitados');
  if (!sh) return null;
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const fila = sh.getRange(2, 1, n, 3).getValues()
    .find(r => String(r[2]).trim().toUpperCase() === c && String(r[0]).trim());
  if (!fila) return null;
  return { nombre: String(fila[0]).trim(), puestos: Math.max(1, Math.min(20, parseInt(fila[1], 10) || 1)), codigo: c };
}

/** Última respuesta registrada para un código: {asiste, personas} o null. */
function respuestaDe(props, codigo) {
  if (!codigo) return null;
  const sh = SpreadsheetApp.openById(props.getProperty('ID_CONFIRMACIONES')).getSheetByName('Confirmaciones');
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const filas = sh.getRange(2, 3, n, 5).getValues(); // C ¿Asiste? ... G Código
  for (let i = filas.length - 1; i >= 0; i--) {
    if (String(filas[i][4]).trim().toUpperCase() === codigo) return { asiste: String(filas[i][0]), personas: filas[i][1] };
  }
  return null;
}

/** Recibe confirmaciones y mensajes desde la invitación. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.web) return json({ ok: true }); // campo trampa: solo lo llenan los robots

    const props = PropertiesService.getScriptProperties();
    const ahora = new Date();

    if (d.tipo === 'asistencia') {
      const nombre = limpiar(d.nombre, 80);
      if (!nombre) return json({ ok: false, error: 'Falta el nombre' });
      const asiste = d.asiste === 'no' ? 'No' : 'Sí';
      let personas = Math.max(0, Math.min(20, parseInt(d.personas, 10) || 0));
      if (asiste === 'Sí' && personas < 1) personas = 1;
      if (asiste === 'No') personas = 0;
      const inv = buscarInvitado(props, d.codigo);
      if (inv && personas > inv.puestos) personas = inv.puestos;
      const sh = SpreadsheetApp.openById(props.getProperty('ID_CONFIRMACIONES')).getSheetByName('Confirmaciones');
      sh.appendRow([ahora, texto(nombre), asiste, personas, texto(limpiar(d.telefono, 30)), texto(limpiar(d.comentario, 500, true)),
        inv ? inv.codigo : '', inv ? texto(inv.nombre) : '']);
      return json({ ok: true, personas: personas });
    }

    if (d.tipo === 'mensaje') {
      const nombre = limpiar(d.nombre, 60);
      const mensaje = limpiar(d.mensaje, 400, true);
      if (!mensaje) return json({ ok: false, error: 'Falta el mensaje' });
      const inv = buscarInvitado(props, d.codigo);
      const sh = SpreadsheetApp.openById(props.getProperty('ID_MENSAJES')).getSheetByName('Mensajes');
      sh.appendRow([ahora, texto(nombre), texto(mensaje), true, inv ? inv.codigo : '']);
      sh.getRange(sh.getLastRow(), 4).insertCheckboxes().check();
      return json({ ok: true });
    }

    return json({ ok: false, error: 'Tipo desconocido' });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Devuelve los mensajes marcados como "Mostrar" y, si el enlace trae ?i=CÓDIGO,
 * el nombre y los puestos de esa invitación y si ya respondió. Nunca devuelve los
 * datos de las confirmaciones ni la lista de invitados.
 */
function doGet(e) {
  try {
    const props = PropertiesService.getScriptProperties();
    const sh = SpreadsheetApp.openById(props.getProperty('ID_MENSAJES')).getSheetByName('Mensajes');
    const n = sh.getLastRow() - 1;
    const filas = n > 0 ? sh.getRange(2, 1, n, 4).getValues() : [];
    const salida = {
      ok: true,
      mensajes: filas
        .filter(r => r[3] === true && String(r[2]).trim())
        .map(r => ({ nombre: String(r[1]), texto: String(r[2]) }))
    };
    const cod = e && e.parameter && e.parameter.i;
    if (cod) {
      const inv = buscarInvitado(props, cod);
      if (inv) {
        const resp = respuestaDe(props, inv.codigo);
        salida.invitado = { nombre: inv.nombre, puestos: inv.puestos, respondio: !!resp, asiste: resp ? resp.asiste : '' };
      }
    }
    return json(salida);
  } catch (err) {
    return json({ ok: false, error: String(err), mensajes: [] });
  }
}

function encabezado(sh) {
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, sh.getLastColumn())
    .setFontWeight('bold').setBackground(COLOR).setFontColor('#ffffff');
}

function limpiar(v, max, multilinea) {
  let s = String(v == null ? '' : v);
  s = multilinea ? s.replace(/\r/g, '').replace(/\n{3,}/g, '\n\n') : s.replace(/\s+/g, ' ');
  return s.trim().slice(0, max);
}

// Evita que un texto que empieza con = + - @ se convierta en fórmula
function texto(s) {
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
