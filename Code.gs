// ===== AMIGO SECRETO - Google Apps Script =====
// Pega este código en: Extensiones > Apps Script dentro de una hoja de cálculo de Google.

const PIN_ORGANIZADOR = 'cambia-este-pin';  // <-- Cámbialo por un PIN tuyo
const NOMBRE_HOJA = 'Participantes';
const REMITENTE = 'Amigo Secreto';

function doGet() {
  return respuesta({ ok: true, mensaje: 'API de Amigo Secreto activa' });
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const hoja = obtenerHoja_();
    switch (d.accion) {
      case 'lista':    return respuesta({
                         ok: true,
                         participantes: leer_(hoja).map(p => ({ nombre: p.nombre, registrado: p.correo !== '' }))
                       });
      case 'anadir':   return anadir_(hoja, d);
      case 'unirse':   return unirse_(hoja, d);
      case 'sortear':  return sortear_(hoja, d);
      case 'reiniciar': return reiniciar_(hoja, d);
      default:         return error_('Acción no válida');
    }
  } catch (err) {
    return error_(err.message);
  }
}

// ---------- Acciones ----------

function anadir_(hoja, d) {
  validarPin_(d);
  const nombre = (d.nombre || '').trim();
  if (!nombre) return error_('Escribe un nombre');
  if (leer_(hoja).some(p => p.nombre.toLowerCase() === nombre.toLowerCase())) {
    return error_('Ese nombre ya existe');
  }
  hoja.appendRow([nombre, '', '']);
  return respuesta({ ok: true });
}

function unirse_(hoja, d) {
  const nombre = (d.nombre || '').trim();
  const correo = (d.correo || '').trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo)) return error_('Correo no válido');
  if (sorteado_(hoja)) return error_('El sorteo ya se ha realizado');
  const p = leer_(hoja).find(x => x.nombre === nombre);
  if (!p) return error_('Nombre no encontrado');
  hoja.getRange(p.fila, 2).setValue(correo);
  return respuesta({ ok: true });
}

function sortear_(hoja, d) {
  validarPin_(d);
  const lista = leer_(hoja);
  if (lista.length < 3) return error_('Necesitas al menos 3 participantes');
  if (lista.some(p => !p.correo)) return error_('Faltan correos por registrar');
  if (sorteado_(hoja)) return error_('El sorteo ya se realizó. Usa "reiniciar" si quieres repetirlo');

  // Mezcla y forma un único ciclo: cada persona da a la siguiente de la lista.
  // Así nadie se toca a sí mismo y todos dan y reciben exactamente una vez.
  const orden = lista.slice();
  for (let i = orden.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [orden[i], orden[j]] = [orden[j], orden[i]];
  }
  const asignaciones = orden.map((p, i) => ({
    p: p,
    amigo: orden[(i + 1) % orden.length].nombre
  }));

  // Primero guardamos todo en la hoja y después enviamos los correos
  asignaciones.forEach(a => hoja.getRange(a.p.fila, 3).setValue(a.amigo));

  asignaciones.forEach(a => {
    MailApp.sendEmail({
      to: a.p.correo,
      subject: '🎁 Tu amigo secreto',
      body: 'Hola ' + a.p.nombre + '!\n\n' +
            'Tu amigo secreto es: ' + a.amigo + '\n\n' +
            '¡Feliz intercambio! 🎄',
      name: REMITENTE
    });
  });

  return respuesta({ ok: true, enviados: asignaciones.length });
}

function reiniciar_(hoja, d) {
  validarPin_(d);
  leer_(hoja).forEach(p => hoja.getRange(p.fila, 3).clearContent());
  return respuesta({ ok: true });
}

// ---------- Utilidades ----------

function obtenerHoja_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = ss.getSheetByName(NOMBRE_HOJA);
  if (!hoja) {
    hoja = ss.insertSheet(NOMBRE_HOJA);
    hoja.appendRow(['Nombre', 'Correo', 'Amigo']);
  }
  return hoja;
}

// Devuelve [{fila, nombre, correo, amigo}] sin contar la cabecera ni filas vacías
function leer_(hoja) {
  const filas = hoja.getDataRange().getValues().slice(1);
  return filas
    .map((r, i) => ({ fila: i + 2, nombre: String(r[0]).trim(), correo: String(r[1]).trim(), amigo: String(r[2]).trim() }))
    .filter(p => p.nombre !== '');
}

function sorteado_(hoja) {
  return leer_(hoja).some(p => p.amigo !== '');
}

function validarPin_(d) {
  if (d.pin !== PIN_ORGANIZADOR) throw new Error('PIN incorrecto');
}

function respuesta(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function error_(mensaje) {
  return respuesta({ ok: false, error: mensaje });
}
