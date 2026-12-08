/**
 * Conector de la agenda de Smit Coronado con Google Calendar.
 * Se pega en script.google.com y se publica como "Aplicación web".
 *
 * - GET  ?accion=ocupadas  -> devuelve las horas ocupadas de tu calendario (próximos 70 días)
 * - POST (JSON)            -> crea la cita en tu calendario con recordatorios,
 *                             invita a la persona a su correo y te manda un correo de aviso.
 */

const DURACION = 30;                       // minutos
const ZONA = 'America/Bogota';
const DIAS = [1, 2, 3, 4, 5];              // lunes a viernes
const BLOQUES = [['09:00', '12:00'], ['15:00', '18:00']];
const ANTICIPACION_HORAS = 3;
const RECORDATORIOS_MIN = [60, 10];        // te avisa 1 hora y 10 minutos antes

function doGet(e) {
  const cal = CalendarApp.getDefaultCalendar();
  const desde = new Date();
  const hasta = new Date(desde.getTime() + 70 * 864e5);
  const paso = DURACION * 60e3;
  const ocupadas = {};
  cal.getEvents(desde, hasta).forEach(function (ev) {
    if (ev.isAllDayEvent()) return;
    if (ev.getTransparency && String(ev.getTransparency()) === 'TRANSPARENT') return; // eventos marcados "Disponible"
    const fin = ev.getEndTime().getTime();
    for (let s = Math.floor(ev.getStartTime().getTime() / paso) * paso; s < fin; s += paso) {
      ocupadas[Utilities.formatDate(new Date(s), ZONA, 'yyyy-MM-dd HH:mm')] = 1;
    }
  });
  return json({ ok: true, ocupadas: Object.keys(ocupadas) });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, motivo: 'datos' }); }

  const limpio = function (s, max) { return String(s || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max); };
  const nombre = limpio(d.nombre, 80), whatsapp = limpio(d.whatsapp, 30), correo = limpio(d.correo, 120);
  const profesion = limpio(d.profesion, 80), tema = limpio(d.tema, 500);
  const fecha = limpio(d.fecha, 10), hora = limpio(d.hora, 5);

  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha) || !/^\d{2}:\d{2}$/.test(hora)) return json({ ok: false, motivo: 'fecha' });
  if (!nombre || !whatsapp || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo)) return json({ ok: false, motivo: 'datos' });

  const inicio = new Date(fecha + 'T' + hora + ':00-05:00');
  const fin = new Date(inicio.getTime() + DURACION * 60e3);
  if (isNaN(inicio)) return json({ ok: false, motivo: 'fecha' });

  // Validar que sea un horario de la agenda
  const dia = Number(Utilities.formatDate(inicio, ZONA, 'u')) % 7; // 1=lunes … 7=domingo -> 0
  const min = Number(hora.slice(0, 2)) * 60 + Number(hora.slice(3));
  const enBloque = BLOQUES.some(function (b) {
    const a = toMin(b[0]), z = toMin(b[1]);
    return min >= a && min + DURACION <= z && (min - a) % DURACION === 0;
  });
  if (DIAS.indexOf(dia) < 0 || !enBloque) return json({ ok: false, motivo: 'fuera' });
  if (inicio.getTime() < Date.now() + ANTICIPACION_HORAS * 3600e3) return json({ ok: false, motivo: 'pronto' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cal = CalendarApp.getDefaultCalendar();
    const choque = cal.getEvents(inicio, fin).some(function (ev) { return !ev.isAllDayEvent(); });
    if (choque) return json({ ok: false, motivo: 'ocupada' });

    const detalle =
      'Reunión agendada desde la página web.\n\n' +
      'Nombre: ' + nombre + '\n' +
      'WhatsApp: ' + whatsapp + '\n' +
      'Correo: ' + correo + '\n' +
      (profesion ? 'Se dedica a: ' + profesion + '\n' : '') +
      (tema ? 'Quiere hablar de: ' + tema + '\n' : '') +
      '\nEscríbele: https://wa.me/' + whatsapp.replace(/\D/g, '');

    const ev = cal.createEvent('Reunión con ' + nombre + ' (marca personal)', inicio, fin, {
      description: detalle,
      guests: correo,
      sendInvites: true
    });
    ev.removeAllReminders();
    RECORDATORIOS_MIN.forEach(function (m) { ev.addPopupReminder(m); });
    ev.addEmailReminder(60);

    const cuando = Utilities.formatDate(inicio, ZONA, "EEEE d 'de' MMMM, h:mm a");
    MailApp.sendEmail(
      Session.getEffectiveUser().getEmail(),
      'Nueva reunión agendada: ' + nombre + ' (' + cuando + ')',
      'Tienes una nueva reunión.\n\nCuándo: ' + cuando + ' (hora de Colombia)\n\n' + detalle
    );
    return json({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function toMin(t) { return Number(t.slice(0, 2)) * 60 + Number(t.slice(3)); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** Ejecuta esta función una vez desde el editor para dar los permisos. */
function probarPermisos() {
  Logger.log(CalendarApp.getDefaultCalendar().getName());
  Logger.log(Session.getEffectiveUser().getEmail());
}
