/**
 * RT Dental Clinic - Google Sheets form receiver
 * Deploy as a Web App (execute as you; access: anyone).
 * The spreadsheet itself must remain private to clinic staff.
 */

const APPOINTMENT_HEADERS = [
  'Submitted At', 'Patient Name', 'Phone', 'Preferred Day', 'Session', 'Treatment / Concern', 'Status', 'Appointment Date'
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

function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.action === 'publicReviews') return publicReviews_(params.callback || '');
  return json_({ ok: true, service: 'RT Dental Clinic form receiver', message: 'Endpoint is online.' });
}

// Only 3–5 star reviews are returned. Names are exposed only with explicit display consent.
function publicReviews_(callback) {
  const safeCallback = /^[A-Za-z_$][0-9A-Za-z_$]{0,80}$/.test(callback) ? callback : '';
  if (!safeCallback) return ContentService.createTextOutput('/* Invalid callback */').setMimeType(ContentService.MimeType.JAVASCRIPT);
  try {
    const ssId = PropertiesService.getScriptProperties().getProperty('CLINIC_SPREADSHEET_ID');
    if (!ssId) throw new Error('Spreadsheet is not configured.');
    const ss = SpreadsheetApp.openById(ssId);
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
          reviews.push({ displayName: patientName || 'Anonymous Patient', rating: rating,
            treatment: String(row[3] || ''), experience: String(row[4] || '') });
        }
      });
    }
    return ContentService.createTextOutput(safeCallback + '(' + JSON.stringify({ reviews: reviews }) + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  } catch (err) {
    return ContentService.createTextOutput(safeCallback + '(' + JSON.stringify({ reviews: [], error: 'Reviews unavailable' }) + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error('Empty request.');
    const data = JSON.parse(e.postData.contents);
    const ssId = PropertiesService.getScriptProperties().getProperty('CLINIC_SPREADSHEET_ID');
    if (!ssId) throw new Error('Run setupClinicSheets() before accepting submissions.');
    const ss = SpreadsheetApp.openById(ssId);
    const now = new Date();

    if (data.type === 'appointment') {
      const name = clean_(data.name, 100);
      const phone = clean_(data.phone, 24);
      const appointmentDate = clean_(data.appointmentDate, 10);
      const session = clean_(data.session, 80);
      const treatment = clean_(data.treatment, 160);
      if (!name || !/^\+?[0-9\s()\-]{10,18}$/.test(phone)) throw new Error('Please provide a valid name and phone number.');
      if (!isValidClinicDate_(appointmentDate, ss.getSpreadsheetTimeZone())) throw new Error('Choose a valid future date from Monday to Saturday.');
      if (ALLOWED_SESSIONS.indexOf(session) === -1) throw new Error('Choose a valid appointment session.');

      // The lock covers both the capacity check and row insertion so simultaneous
      // submissions cannot exceed the limit.
      lock.waitLock(15000);
      locked = true;
      const sheet = ensureSheet_(ss, 'Appointments', APPOINTMENT_HEADERS);
      const lastRow = sheet.getLastRow();
      let count = 0;
      if (lastRow >= 2) {
        const rows = sheet.getRange(2, 1, lastRow - 1, APPOINTMENT_HEADERS.length).getValues();
        rows.forEach(function(row) {
          const rowDate = normalizeDate_(row[7], ss.getSpreadsheetTimeZone());
          const rowSession = String(row[4] || '').trim();
          const status = String(row[6] || 'Pending').trim().toLowerCase();
          if (rowDate === appointmentDate && rowSession === session && status !== 'cancelled') count++;
        });
      }
      if (count >= DAILY_SESSION_LIMIT) {
        return json_({ ok: false, error: 'This session is full. Please choose the other session or another date.' });
      }
      const dayName = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][new Date(appointmentDate + 'T00:00:00Z').getUTCDay()];
      sheet.appendRow([now, safeCell_(name), safeCell_(phone), dayName, safeCell_(session), safeCell_(treatment), 'Pending', appointmentDate]);
      return json_({ ok: true, type: 'appointment', remaining: DAILY_SESSION_LIMIT - count - 1 });
    }

    if (data.type === 'feedback') {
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
      const displayNameConsent = data.displayNameConsent === true;
      sheet.appendRow([now, safeCell_(name), rating, safeCell_(treatment), safeCell_(experience), autoPublish, publicationStatus, displayNameConsent]);
      return json_({ ok: true, type: 'feedback', publicationStatus: publicationStatus });
    }
    throw new Error('Unknown submission type.');
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    if (locked) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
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
  if (value instanceof Date) return Utilities.formatDate(value, timeZone, 'yyyy-MM-dd');
  return String(value || '').trim().slice(0, 10);
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  } else {
    // Upgrade older test sheets without deleting existing records.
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

// Prevent user-entered text from being interpreted as a spreadsheet formula.
function safeCell_(value) {
  const text = String(value == null ? '' : value);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}
