/**
 * Villa Aura Blanca – Booking Backend
 * Google Apps Script (deploy as Web App)
 *
 * Setup:
 *   1. Open script.google.com → New project
 *   2. Paste this code
 *   3. Deploy → Web App → Execute as "Me", Access "Anyone"
 *   4. Copy the URL into index.html's API_URL constant
 *
 * NOTE: After pasting updated code, you must re-deploy:
 *   Deploy → Manage deployments → Edit (pencil icon) → Version: "New version" → Deploy
 */

const ADMIN_PASSWORD = 'villa-admin';
const CC_EMAIL = 'taylerfamily25@gmail.com';

function doGet(e)  { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

function handleRequest(e) {
  const p = e.parameter;
  let result;
  try {
    switch (p.action) {
      case 'getAvailability': result = getAvailability(); break;
      case 'book':            result = book(p);            break;
      case 'cancel':          result = cancel(p);          break;
      case 'getBookings':     result = getBookings(p);     break;
      default:                result = { error: 'Unknown action' };
    }
  } catch (err) {
    result = { error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ── Get availability (no guest details) ───────────────── */
function getAvailability() {
  const sheet = getOrCreateSheet('Bookings');
  const data  = sheet.getDataRange().getValues();
  const booked = {};
  for (let i = 1; i < data.length; i++) {        // skip header
    const key = 'room' + data[i][0] + '_' + dateToString(data[i][1]); // RoomID + Date
    booked[key] = true;
  }
  return { booked };
}

/* ── Book room(s) ──────────────────────────────────────── */
function book(p) {
  if (!p.roomId || !p.dates || !p.guestName || !p.guestEmail)
    return { error: 'Missing required fields' };

  const sheet = getOrCreateSheet('Bookings');
  const data  = sheet.getDataRange().getValues();
  const dates = p.dates.split(',');
  const now   = new Date().toISOString();

  // Check for conflicts
  const existing = new Set();
  for (let i = 1; i < data.length; i++) {
    existing.add('room' + data[i][0] + '_' + dateToString(data[i][1]));
  }
  const conflicts = dates.filter(d => existing.has('room' + p.roomId + '_' + d));
  if (conflicts.length > 0) {
    return { error: 'Some dates are already booked', conflicts };
  }

  // Add rows
  dates.forEach(d => {
    sheet.appendRow([p.roomId, d, p.guestName, p.guestEmail, now]);
  });

  // Send confirmation email
  try {
    sendConfirmationEmail(p.guestName, p.guestEmail, p.roomId, dates);
  } catch (emailErr) {
    // Don't fail the booking if email fails
    Logger.log('Email error: ' + emailErr.message);
  }

  return { success: true, booked: dates.length };
}

/* ── Send confirmation email ───────────────────────────── */
function sendConfirmationEmail(guestName, guestEmail, roomId, dates) {
  const roomNames = {
    '1': 'Bedroom 1 (Ground Floor)',
    '2': 'Bedroom 2 (Ground Floor)',
    '3': 'Master Suite (Ground Floor)',
    '4': 'Bedroom 4 (First Floor)',
    '5': 'Bedroom 5 (First Floor)',
    '6': 'Family / Kids Room (Lower Floor)',
    '7': 'Guest House (External Building)'
  };

  const roomName = roomNames[roomId] || 'Room ' + roomId;
  const sortedDates = dates.sort();
  const dateList = sortedDates.map(d => {
    const dt = new Date(d + 'T12:00:00');
    const days = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
    const months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    return days[dt.getDay()] + ' ' + dt.getDate() + ' ' + months[dt.getMonth()] + ' 2027';
  }).join('\n  ');

  const subject = 'Villa Aura Blanca – Booking Confirmation';
  const body =
    'Hi ' + guestName + ',\n\n' +
    'Your booking at Villa Aura Blanca has been confirmed!\n\n' +
    'Room: ' + roomName + '\n' +
    'Nights: ' + dates.length + '\n' +
    'Dates:\n  ' + dateList + '\n\n' +
    'Villa Aura Blanca is in Olivella, near Sitges, Catalonia, Spain.\n' +
    'It\'s about 45 minutes from Barcelona Airport (BCN) via the C-32.\n\n' +
    'See you there! ☀️\n\n' +
    '—\n' +
    'This is an automated confirmation from the Villa Aura Blanca booking site.\n' +
    'https://htayler.github.io/aurablanca/';

  MailApp.sendEmail({
    to: guestEmail,
    cc: CC_EMAIL,
    subject: subject,
    body: body
  });
}

/* ── Cancel booking ────────────────────────────────────── */
function cancel(p) {
  if (!p.roomId || !p.dates) return { error: 'Missing fields' };
  const sheet = getOrCreateSheet('Bookings');
  const data  = sheet.getDataRange().getValues();
  const dates = new Set(p.dates.split(','));
  const isAdmin = (p.password === ADMIN_PASSWORD);

  const rowsToDelete = [];
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]) === String(p.roomId) && dates.has(dateToString(data[i][1]))) {
      if (isAdmin || (data[i][2] === p.guestName && data[i][3] === p.guestEmail)) {
        rowsToDelete.push(i + 1);  // 1-indexed
      }
    }
  }
  rowsToDelete.forEach(r => sheet.deleteRow(r));
  return { success: true, cancelled: rowsToDelete.length };
}

/* ── Get all bookings (admin only) ─────────────────────── */
function getBookings(p) {
  if (p.password !== ADMIN_PASSWORD) return { error: 'Invalid password' };
  const sheet = getOrCreateSheet('Bookings');
  const data  = sheet.getDataRange().getValues();
  const bookings = [];
  for (let i = 1; i < data.length; i++) {
    bookings.push({
      roomId: String(data[i][0]),
      date: dateToString(data[i][1]),
      guestName: data[i][2],
      guestEmail: data[i][3],
      bookedAt: data[i][4]
    });
  }
  return { bookings };
}

/* ── Helpers ────────────────────────────────────────────── */

/**
 * Google Sheets auto-converts date-looking strings ("2027-08-19") into
 * native Date objects.  This helper normalises a cell value back to an
 * ISO date string so comparisons and JSON output are consistent.
 */
function dateToString(val) {
  if (val instanceof Date) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const d = String(val.getDate()).padStart(2, '0');
    return y + '-' + m + '-' + d;
  }
  return String(val);
}

function getOrCreateSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(['RoomID', 'Date', 'GuestName', 'GuestEmail', 'BookedAt']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}
