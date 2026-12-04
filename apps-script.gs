// BUA · Confirmaciones de la cena
// Pegar en la hoja de Google: Extensiones > Apps Script. Cambiar CLAVE antes de implementar.

const CLAVE = 'cambia-esta-clave';          // contraseña de buaaa.es/admin
const AVISAR_A = 'coloraostudios@gmail.com'; // email que recibe un aviso con cada confirmación

function hoja() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Confirmaciones');
  if (!sh) {
    sh = ss.insertSheet('Confirmaciones');
    sh.appendRow(['Fecha', 'Nombre', 'Viene', 'Contacto', 'Alergias']);
  }
  return sh;
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents || '{}');
  if (d.web) return salida({ ok: true }); // trampa para bots
  const nombre = String(d.nombre || '').slice(0, 100);
  if (!nombre) return salida({ ok: false });
  const viene = d.viene === 'Sí' ? 'Sí' : 'No';
  const contacto = String(d.contacto || '').slice(0, 150);
  const alergias = String(d.alergias || '').slice(0, 500);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { hoja().appendRow([new Date(), nombre, viene, contacto, alergias]); }
  finally { lock.releaseLock(); }
  try {
    MailApp.sendEmail(AVISAR_A, (viene === 'Sí' ? 'Confirma: ' : 'No viene: ') + nombre,
      'Nombre: ' + nombre + '\nViene: ' + viene + '\nContacto: ' + contacto + '\nAlergias: ' + alergias +
      '\n\nTodas las respuestas: https://buaaa.es/admin');
  } catch (err) {}
  return salida({ ok: true });
}

function doGet(e) {
  if ((e.parameter.clave || '') !== CLAVE) return salida({ ok: false, error: 'clave' });
  const v = hoja().getDataRange().getValues();
  v.shift();
  return salida({ ok: true, filas: v.map(r => ({
    fecha: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
    nombre: String(r[1]), viene: String(r[2]), contacto: String(r[3]), alergias: String(r[4])
  })) });
}

function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
