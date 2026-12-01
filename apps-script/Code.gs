/**
 * Invitación: los 70 años de Esperanza (Panchita)
 * Conecta la invitación con dos hojas de Google en tu Drive:
 *   - "Fiesta 70 Panchita – Confirmaciones"  (con una pestaña de Resumen)
 *   - "Fiesta 70 Panchita – Mensajes"         (columna "Mostrar" para ocultar mensajes)
 *
 * Cómo instalarlo (una sola vez):
 *   1. Entra a https://script.google.com, crea un proyecto nuevo y pega este código.
 *   2. Arriba, elige la función "crearHojas" y pulsa "Ejecutar". Acepta los permisos.
 *      Se crean las dos hojas en tu Drive (los enlaces quedan en el registro de ejecución).
 *   3. Implementar > Nueva implementación > tipo "Aplicación web".
 *        Ejecutar como: Yo
 *        Quién tiene acceso: Cualquier persona
 *      Pulsa "Implementar" y copia la URL que termina en /exec.
 *   4. Pega esa URL en la invitación (CONFIG.api) o envíasela a Claude.
 *
 * Si cambias este código después, usa Implementar > Gestionar implementaciones >
 * editar (lápiz) > Versión: "Nueva versión", para que la misma URL use el código nuevo.
 */

const NOMBRE_CONFIRMACIONES = 'Fiesta 70 Panchita – Confirmaciones';
const NOMBRE_MENSAJES = 'Fiesta 70 Panchita – Mensajes';
const COLOR = '#b0125d';

function crearHojas() {
  const props = PropertiesService.getScriptProperties();

  let idA = props.getProperty('ID_CONFIRMACIONES');
  if (!idA) {
    const ss = SpreadsheetApp.create(NOMBRE_CONFIRMACIONES);
    const sh = ss.getSheets()[0].setName('Confirmaciones');
    sh.appendRow(['Fecha', 'Nombre', '¿Asiste?', 'Personas', 'Teléfono', 'Comentario']);
    encabezado(sh);
    sh.setColumnWidth(2, 200);
    sh.setColumnWidth(6, 320);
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
    res.setColumnWidth(1, 240);

    idA = ss.getId();
    props.setProperty('ID_CONFIRMACIONES', idA);
  }

  let idM = props.getProperty('ID_MENSAJES');
  if (!idM) {
    const ss = SpreadsheetApp.create(NOMBRE_MENSAJES);
    const sh = ss.getSheets()[0].setName('Mensajes');
    sh.appendRow(['Fecha', 'Nombre', 'Mensaje', 'Mostrar']);
    encabezado(sh);
    sh.setColumnWidth(2, 180);
    sh.setColumnWidth(3, 460);
    sh.getRange('A2:A').setNumberFormat('dd/mm/yyyy hh:mm');
    sh.getRange('C2:C').setWrap(true);
    idM = ss.getId();
    props.setProperty('ID_MENSAJES', idM);
  }

  Logger.log('Confirmaciones: ' + SpreadsheetApp.openById(idA).getUrl());
  Logger.log('Mensajes: ' + SpreadsheetApp.openById(idM).getUrl());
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
      const sh = SpreadsheetApp.openById(props.getProperty('ID_CONFIRMACIONES')).getSheetByName('Confirmaciones');
      sh.appendRow([ahora, texto(nombre), asiste, personas, texto(limpiar(d.telefono, 30)), texto(limpiar(d.comentario, 500, true))]);
      return json({ ok: true });
    }

    if (d.tipo === 'mensaje') {
      const nombre = limpiar(d.nombre, 60);
      const mensaje = limpiar(d.mensaje, 400, true);
      if (!mensaje) return json({ ok: false, error: 'Falta el mensaje' });
      const sh = SpreadsheetApp.openById(props.getProperty('ID_MENSAJES')).getSheetByName('Mensajes');
      sh.appendRow([ahora, texto(nombre), texto(mensaje), true]);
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

/** Devuelve solo los mensajes marcados como "Mostrar". Nunca devuelve las confirmaciones. */
function doGet() {
  try {
    const id = PropertiesService.getScriptProperties().getProperty('ID_MENSAJES');
    const sh = SpreadsheetApp.openById(id).getSheetByName('Mensajes');
    const n = sh.getLastRow() - 1;
    const filas = n > 0 ? sh.getRange(2, 1, n, 4).getValues() : [];
    const mensajes = filas
      .filter(r => r[3] === true && String(r[2]).trim())
      .map(r => ({ nombre: String(r[1]), texto: String(r[2]) }));
    return json({ ok: true, mensajes: mensajes });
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
