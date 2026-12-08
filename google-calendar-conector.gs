/**
 * Conector de la agenda de Smit Coronado con Google Calendar.
 * Se pega en script.google.com y se publica como "Aplicación web".
 *
 * - GET  ?accion=ocupadas  -> devuelve las horas ocupadas de tu calendario (próximos 70 días)
 * - POST (JSON)            -> crea la cita con enlace de Google Meet y recordatorios,
 *                             invita a la persona y les manda el enlace de Meet a los dos.
 *   Requiere: Servicios > Google Calendar API (identificador "Calendar") activado.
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

    // Crea el evento con videollamada de Google Meet (servicio avanzado "Calendar" activado).
    // sendUpdates:'all' hace que a la persona le llegue la invitación con el enlace de Meet.
    const evento = Calendar.Events.insert({
      summary: 'Reunión con ' + nombre + ' y Smit Coronado (marca personal)',
      description: detalle,
      start: { dateTime: inicio.toISOString(), timeZone: ZONA },
      end: { dateTime: fin.toISOString(), timeZone: ZONA },
      attendees: [{ email: correo, displayName: nombre }],
      reminders: {
        useDefault: false,
        overrides: RECORDATORIOS_MIN.map(function (m) { return { method: 'popup', minutes: m }; })
          .concat([{ method: 'email', minutes: 60 }])
      },
      conferenceData: {
        createRequest: { requestId: Utilities.getUuid(), conferenceSolutionKey: { type: 'hangoutsMeet' } }
      }
    }, 'primary', { conferenceDataVersion: 1, sendUpdates: 'all' });

    let meet = evento.hangoutLink || '';
    for (let i = 0; !meet && i < 4; i++) {      // a veces Meet tarda unos segundos en quedar listo
      Utilities.sleep(1500);
      meet = Calendar.Events.get('primary', evento.id).hangoutLink || '';
    }

    const cuando = Utilities.formatDate(inicio, ZONA, "EEEE d 'de' MMMM, h:mm a");
    const lineaMeet = meet ? 'Enlace de Google Meet: ' + meet + '\n\n' : '';

    // Correo para ti
    MailApp.sendEmail(
      Session.getEffectiveUser().getEmail(),
      'Nueva reunión agendada: ' + nombre + ' (' + cuando + ')',
      'Tienes una nueva reunión.\n\nCuándo: ' + cuando + ' (hora de Colombia)\n' + lineaMeet + detalle
    );
    // Correo para la persona que agendó
    MailApp.sendEmail(
      correo,
      'Tu reunión con Smit Coronado: ' + cuando,
      'Hola ' + nombre + ',\n\n' +
      'Tu reunión quedó agendada.\n\n' +
      'Cuándo: ' + cuando + ' (hora de Colombia), 30 minutos.\n' +
      lineaMeet +
      'Ese día solo entra al enlace a la hora de la reunión. También te llegó la invitación de Google Calendar.\n\n' +
      'Si no puedes asistir, escríbeme por WhatsApp: https://wa.me/573337668382\n\n' +
      'Smit Coronado\nMarca personal para expertos',
      { name: 'Smit Coronado' }
    );
    return json({ ok: true, meet: meet });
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
  Logger.log(Calendar.Calendars.get('primary').summary);
}
