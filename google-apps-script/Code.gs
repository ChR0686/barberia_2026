/**
 * Navaja & Corte — Backend en Google Apps Script
 * Conecta tu página web (GitHub Pages) con Google Calendar, Google Sheets y Gmail.
 *
 * Pasos de instalación:
 * 1. Crea una hoja de Google Sheets llamada "Control de Citas - Navaja y Corte"
 *    con una pestaña llamada exactamente "Citas".
 * 2. Abre Extensiones -> Apps Script y pega todo este archivo en Code.gs.
 * 3. Reemplaza OWNER_EMAIL y, si cada barbero tiene su propio calendario en Gmail,
 *    coloca su ID de calendario en CALENDAR_IDS. Si todos usan tu calendario principal,
 *    deja 'primary'.
 * 4. Haz clic en Implementar -> Nueva implementación -> Aplicación web:
 *    - Ejecutar como: Yo (tu correo de Gmail)
 *    - Quién tiene acceso: Cualquier persona
 * 5. Copia la URL /exec y pégala en CONFIG.APPS_SCRIPT_URL dentro de index.html.
 */

const SHEET_NAME = 'Citas';
const OWNER_EMAIL = 'christian.nanotec@gmail.com';
const BUFFER_MINUTES = 10;

// Mapea cada barbero al ID de su calendario de Google (o 'primary' para usar tu calendario principal).
const CALENDAR_IDS = {
  diego: 'primary',
  mateo: 'primary',
  santiago: 'primary'
};

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  const ss = SpreadsheetApp.openById('1KbmeBI2hiWMksmIL__vSL67E3NMTXQwNhT2-6oHQqmY'); // Control de Citas - Navaja y Corte
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Creado', 'Folio', 'Fecha', 'Hora', 'DuracionMin',
      'Servicio', 'Extra', 'BarberId', 'Barbero',
      'Cliente', 'Telefono', 'Correo', 'TotalMXN',
      'Notas', 'Estado', 'EventId'
    ]);
  }
  return sheet;
}

function getCalendarForBarber(barberId) {
  const calId = CALENDAR_IDS[barberId] || 'primary';
  return CalendarApp.getCalendarById(calId) || CalendarApp.getDefaultCalendar();
}

function doGet(e) {
  const action = (e.parameter.action || 'availability').toLowerCase();

  try {
    if (action === 'availability') {
      const dateStr = e.parameter.date; // YYYY-MM-DD
      if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
        return jsonResponse({ ok: false, error: 'INVALID_DATE' });
      }
      const tz = Session.getScriptTimeZone();
      const start = new Date(dateStr + 'T00:00:00');
      const end = new Date(dateStr + 'T23:59:59');
      const busy = [];
      const seenCalendars = {};

      Object.keys(CALENDAR_IDS).forEach(function (barberId) {
        const calId = CALENDAR_IDS[barberId] || 'primary';
        // Si varios barberos comparten el mismo calendario 'primary', evitar duplicar bloques
        const isShared = Object.values(CALENDAR_IDS).filter(id => id === calId).length > 1;
        if (isShared && seenCalendars[calId]) return;
        seenCalendars[calId] = true;

        const cal = getCalendarForBarber(barberId);
        const events = cal.getEvents(start, end);
        events.forEach(function (ev) {
          busy.push({
            barberId: isShared ? 'all' : barberId,
            start: Utilities.formatDate(ev.getStartTime(), tz, 'HH:mm'),
            end: Utilities.formatDate(ev.getEndTime(), tz, 'HH:mm'),
            title: ev.getTitle()
          });
        });
      });

      return jsonResponse({ ok: true, date: dateStr, busy: busy });
    }

    // La acción 'list' fue retirada: exponía las citas de los clientes sin autenticación.

    return jsonResponse({ ok: false, error: 'UNKNOWN_ACTION' });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const data = JSON.parse(e.postData.contents);
    const action = (data.action || 'create').toLowerCase();

    if (action === 'updateStatus') {
      const sheet = getSheet();
      const values = sheet.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][1]) === String(data.folio)) {
          sheet.getRange(i + 1, 15).setValue(data.status);
          const barberId = String(values[i][7]);
          const eventId = String(data.eventId || values[i][15] || '');
          if (data.status === 'Cancelada' && eventId) {
            try {
              const ev = getCalendarForBarber(barberId).getEventById(eventId);
              if (ev) ev.deleteEvent();
            } catch (e) {}
          }
          return jsonResponse({ ok: true });
        }
      }
      return jsonResponse({ ok: false, error: 'FOLIO_NOT_FOUND' });
    }

    // Validación en servidor: consentimiento y WhatsApp a 10 dígitos
    if (data.privacyConsent !== true) {
      return jsonResponse({ ok: false, error: 'CONSENT_REQUIRED' });
    }
    let phoneDigits = String(data.phone || '').replace(/\D/g, '');
    if (phoneDigits.startsWith('52') && phoneDigits.length === 12) phoneDigits = phoneDigits.slice(2);
    if (phoneDigits.startsWith('521') && phoneDigits.length === 13) phoneDigits = phoneDigits.slice(3);
    if (!/^[2-9]\d{9}$/.test(phoneDigits)) {
      return jsonResponse({ ok: false, error: 'INVALID_PHONE' });
    }
    data.phone = phoneDigits;
    const consentStamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    // Crear nueva cita
    const cal = getCalendarForBarber(data.barberId);
    const startDt = new Date(data.date + 'T' + data.time + ':00');
    const durationMin = Number(data.durationMin) || 40;
    const endDt = new Date(startDt.getTime() + durationMin * 60000);
    const bufferEnd = new Date(endDt.getTime() + BUFFER_MINUTES * 60000);

    // Verificar que el horario siga libre en Google Calendar
    const conflicts = cal.getEvents(startDt, bufferEnd);
    if (conflicts.length > 0) {
      return jsonResponse({ ok: false, error: 'SLOT_TAKEN' });
    }

    const description =
      'Folio: ' + data.folio +
      '\nBarbero: ' + data.barberName +
      '\nCliente: ' + data.clientName +
      '\nTeléfono: ' + data.phone +
      '\nCorreo: ' + data.email +
      '\nTotal est.: $' + data.total + ' MXN' +
      '\nNotas: ' + (data.notes || 'Sin notas') +
      '\nAviso de privacidad aceptado: Sí — ' + consentStamp;

    const event = cal.createEvent(
      '[' + data.folio + '] ' + data.service + ' - ' + data.clientName,
      startDt,
      endDt,
      {
        description: description,
        guests: data.email,
        sendInvites: true
      }
    );

    const sheet = getSheet();
    // Escribir en la primera fila libre del formato Control de Citas (desde la fila 5)
    let targetRow = 5;
    while (sheet.getRange(targetRow, 3).getValue() !== '') targetRow++;
    sheet.getRange(targetRow, 3, 1, 13).setValues([[
      data.date, data.time, data.clientName, data.phone, data.email || '',
      data.serviceName || data.service, data.barberName, data.extraName || 'Ninguno',
      'Presencial', (data.notes || '') + ' · Folio ' + data.folio,
      data.total, '', 'Confirmada'
    ]]);

    const recipient = OWNER_EMAIL || Session.getActiveUser().getEmail();
    if (recipient) {
      MailApp.sendEmail(
        recipient,
        'Nueva cita ' + data.folio + ' — ' + data.clientName,
        'Se registró una nueva cita en Navaja & Corte:\n\n' +
        'Folio: ' + data.folio + '\n' +
        'Fecha y hora: ' + data.date + ' a las ' + data.time + ' hrs\n' +
        'Servicio: ' + data.service + '\n' +
        'Barbero: ' + data.barberName + '\n' +
        'Cliente: ' + data.clientName + '\n' +
        'Teléfono: ' + data.phone + '\n' +
        'Correo: ' + data.email + '\n' +
        'Total estimado: $' + data.total + ' MXN\n' +
        'Notas: ' + (data.notes || 'Sin notas')
      );
    }

    return jsonResponse({ ok: true, eventId: event.getId(), folio: data.folio });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
