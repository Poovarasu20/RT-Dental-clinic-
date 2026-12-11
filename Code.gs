/**
 * RT Dental Clinic - Google Sheets form receiver
 * Deploy as a Web App (execute as: Me; Who has access: Anyone).
 * Whenever you edit this script, choose Deploy > Manage deployments > Edit (pencil) > New version > Deploy.
 */

const APPOINTMENT_HEADERS = [
  'Submitted At', 'Patient Name', 'Phone', 'Appointment Date', 'Preferred Day', 'Session', 'Treatment / Concern', 'Status'
];
const FEEDBACK_HEADERS = [
  'Submitted At', 'Patient Name (Private)', 'Rating', 'Treatment Visited For', 'Experience', 'Auto Publish (3–5 Stars)', 'Publication Status', 'Display Name Consent'
];
const DAILY_SESSION_LIMIT = 10;
const ALLOWED_SESSIONS = [
  'Morning (9:30 AM – 12:30 PM)',
  'Evening (5:30 PM – 8:30 PM)'
];

/** Run once from the spreadsheet-bound Apps Script editor. */
function setupClinicSheets() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) throw new Error('Open Apps Script from the Google Sheet: Extensions > Apps Script.');
  PropertiesService.getScriptProperties().setProperty('CLINIC_SPREADSHEET_ID', active.getId());
  ensureSheet_(active, 'Appointments', APPOINTMENT_HEADERS);
  ensureSheet_(active, 'Feedback', FEEDBACK_HEADERS);
  Logger.log('Setup complete. Spreadsheet: ' + active.getUrl());
}

function getClinicSpreadsheet_() {
  const ssId = PropertiesService.getScriptProperties().getProperty('CLINIC_SPREADSHEET_ID');
  if (ssId) return SpreadsheetApp.openById(ssId);
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    PropertiesService.getScriptProperties().setProperty('CLINIC_SPREADSHEET_ID', active.getId());
    return active;
  }
  throw new Error('Run setupClinicSheets() once in Apps Script before accepting submissions.');
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  const action = String(params.action || '');
  const callback = String(params.callback || '');

  if (action === 'publicReviews') return publicReviews_(callback);
  if (action === 'checkAvailability') return checkAvailabilityJsonp_(params, callback);
  if (action === 'submitAppointment') return handleAppointmentJsonp_(params, callback);
  if (action === 'submitFeedback') return handleFeedbackJsonp_(params, callback);

  return json_({ ok: true, service: 'RT Dental Clinic form receiver', message: 'Endpoint is online.' });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error('Empty request.');
    const data = JSON.parse(e.postData.contents);
    if (data.type === 'appointment') return json_(processAppointment_(data));
    if (data.type === 'feedback') return json_(processFeedback_(data));
    throw new Error('Unknown submission type.');
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function jsonpResponse_(callback, payload) {
  const safeCallback = /^[A-Za-z_$][0-9A-Za-z_$]{0,80}$/.test(callback) ? callback : '';
  if (!safeCallback) {
    return ContentService.createTextOutput('/* Invalid callback */').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(safeCallback + '(' + JSON.stringify(payload) + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

// Returns approved 3–5 star reviews (max 6 most recent).
function publicReviews_(callback) {
  try {
    const ss = getClinicSpreadsheet_();
    const sheet = ensureSheet_(ss, 'Feedback', FEEDBACK_HEADERS);
    const lastRow = sheet.getLastRow();
    const reviews = [];
    if (lastRow >= 2) {
      const rows = sheet.getRange(2, 1, lastRow - 1, FEEDBACK_HEADERS.length).getValues();
      rows.forEach(function(row) {
        const rating = Number(row[2]);
        const publication = String(row[6] || '').toLowerCase();
        if (rating >= 3 && rating <= 5 && publication === 'published') {
          const nameConsent = String(row[7] || '').toLowerCase() === 'true';
          const patientName = nameConsent ? String(row[1] || '').trim() : '';
          reviews.push({
            displayName: patientName || 'Anonymous Patient',
            rating: rating,
            treatment: String(row[3] || ''),
            experience: String(row[4] || '')
          });
        }
      });
    }
    const latestSix = reviews.slice(-6).reverse();
    return jsonpResponse_(callback, { ok: true, reviews: latestSix });
  } catch (err) {
    return jsonpResponse_(callback, { ok: false, reviews: [], error: 'Reviews unavailable' });
  }
}

function checkAvailabilityJsonp_(params, callback) {
  try {
    const ss = getClinicSpreadsheet_();
    const appointmentDate = clean_(params.appointmentDate, 10);
    if (!isValidClinicDate_(appointmentDate, ss.getSpreadsheetTimeZone())) {
      return jsonpResponse_(callback, { ok: false, error: 'Invalid date' });
    }
    const sheet = ensureSheet_(ss, 'Appointments', APPOINTMENT_HEADERS);
    const counts = countSessionBookings_(sheet, appointmentDate, ss.getSpreadsheetTimeZone());
    return jsonpResponse_(callback, {
      ok: true,
      appointmentDate: appointmentDate,
      slots: {
        morningBooked: counts.morning,
        morningRemaining: Math.max(0, DAILY_SESSION_LIMIT - counts.morning),
        eveningBooked: counts.evening,
        eveningRemaining: Math.max(0, DAILY_SESSION_LIMIT - counts.evening)
      }
    });
  } catch (err) {
    return jsonpResponse_(callback, { ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function handleAppointmentJsonp_(params, callback) {
  return jsonpResponse_(callback, processAppointment_(params));
}

function handleFeedbackJsonp_(params, callback) {
  return jsonpResponse_(callback, processFeedback_(params));
}

function processAppointment_(data) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    const ss = getClinicSpreadsheet_();
    const name = clean_(data.name, 100);
    const phone = clean_(data.phone, 24).replace(/\D/g, '');
    const appointmentDate = clean_(data.appointmentDate, 10);
    const session = clean_(data.session, 80);
    const treatment = clean_(data.treatment, 160);

    if (!name || !/^\d{10}$/.test(phone)) {
      throw new Error('Please provide your name and a valid 10-digit mobile number.');
    }
    if (!isValidClinicDate_(appointmentDate, ss.getSpreadsheetTimeZone())) {
      throw new Error('Choose a valid future date from Monday to Saturday.');
    }
    if (ALLOWED_SESSIONS.indexOf(session) === -1) {
      throw new Error('Choose a valid appointment session.');
    }

    lock.waitLock(15000);
    locked = true;

    const sheet = ensureSheet_(ss, 'Appointments', APPOINTMENT_HEADERS);
    const counts = countSessionBookings_(sheet, appointmentDate, ss.getSpreadsheetTimeZone());
    const currentCount = session === ALLOWED_SESSIONS[0] ? counts.morning : counts.evening;

    if (currentCount >= DAILY_SESSION_LIMIT) {
      return {
        ok: false,
        error: 'All 10 slots for ' + session + ' on ' + appointmentDate + ' are already booked. Please choose another session or date.'
      };
    }

    const dayName = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][new Date(appointmentDate + 'T00:00:00Z').getUTCDay()];
    const now = new Date();

    // Columns: 1=Submitted At, 2=Patient Name, 3=Phone, 4=Appointment Date, 5=Preferred Day, 6=Session, 7=Treatment / Concern, 8=Status
    sheet.appendRow([
      now,
      safeCell_(name),
      safeCell_(phone),
      appointmentDate,
      dayName,
      safeCell_(session),
      safeCell_(treatment),
      'Pending'
    ]);
    SpreadsheetApp.flush();

    return {
      ok: true,
      type: 'appointment',
      remaining: DAILY_SESSION_LIMIT - currentCount - 1
    };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  } finally {
    if (locked) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function processFeedback_(data) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    const ss = getClinicSpreadsheet_();
    const name = clean_(data.name, 100);
    const rating = Number(data.rating);
    const treatment = clean_(data.treatment, 160);
    const experience = clean_(data.experience, 2000);
    if (!name || !Number.isInteger(rating) || rating < 1 || rating > 5 || !experience) {
      throw new Error('Please provide a name, rating from 1 to 5, and feedback.');
    }

    lock.waitLock(15000);
    locked = true;

    const sheet = ensureSheet_(ss, 'Feedback', FEEDBACK_HEADERS);
    const autoPublish = rating >= 3;
    const publicationStatus = autoPublish ? 'Published' : 'Private';
    const displayNameConsent = String(data.displayNameConsent).toLowerCase() === 'true';
    sheet.appendRow([
      new Date(),
      safeCell_(name),
      rating,
      safeCell_(treatment),
      safeCell_(experience),
      autoPublish,
      publicationStatus,
      displayNameConsent
    ]);
    SpreadsheetApp.flush();

    return { ok: true, type: 'feedback', publicationStatus: publicationStatus };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  } finally {
    if (locked) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function countSessionBookings_(sheet, targetDate, timeZone) {
  let morning = 0;
  let evening = 0;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { morning: 0, evening: 0 };

  const numCols = Math.max(sheet.getLastColumn(), APPOINTMENT_HEADERS.length);
  const headers = sheet.getRange(1, 1, 1, numCols).getValues()[0].map(function(h) { return String(h || '').trim(); });
  const dateColIdx = headers.indexOf('Appointment Date');
  const sessionColIdx = headers.indexOf('Session');
  const statusColIdx = headers.indexOf('Status');

  const rows = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
  rows.forEach(function(row) {
    const rowDate = normalizeDate_(dateColIdx >= 0 ? row[dateColIdx] : row[3], timeZone);
    const rowSession = String((sessionColIdx >= 0 ? row[sessionColIdx] : row[5]) || '').trim();
    const status = String((statusColIdx >= 0 ? row[statusColIdx] : row[7]) || 'Pending').trim().toLowerCase();

    if (rowDate === targetDate && status !== 'cancelled') {
      if (rowSession === ALLOWED_SESSIONS[0]) morning++;
      else if (rowSession === ALLOWED_SESSIONS[1]) evening++;
    }
  });
  return { morning: morning, evening: evening };
}

function isValidClinicDate_(value, timeZone) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
  const parts = value.split('-').map(Number);
  const date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
  if (date.getUTCFullYear() !== parts[0] || date.getUTCMonth() !== parts[1] - 1 || date.getUTCDate() !== parts[2]) return false;
  if (date.getUTCDay() === 0) return false; // Sunday closed
  const today = Utilities.formatDate(new Date(), timeZone || Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return value >= today;
}

function normalizeDate_(value, timeZone) {
  if (!value) return '';
  if (value instanceof Date) return Utilities.formatDate(value, timeZone || Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const str = String(value).trim();
  if (str.includes('T')) return str.split('T')[0];
  return str.slice(0, 10);
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  } else {
    const existing = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), headers.length)).getValues()[0];
    headers.forEach(function(header, index) {
      if (existing[index] !== header) sheet.getRange(1, index + 1).setValue(header);
    });
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

function clean_(value, maxLength) {
  return String(value == null ? '' : value).trim().slice(0, maxLength);
}

function safeCell_(value) {
  const text = String(value == null ? '' : value);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}
