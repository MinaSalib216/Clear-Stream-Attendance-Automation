/**
 * Servants Meeting Check-In — server side.
 * Delete everything in your Code.gs and paste this whole file in its place.
 *
 * On each check-in this does two things:
 *   1. Appends a row to the Attendance tab (the source of truth).
 *   2. Adds the person to a Clearstream list called "Attended This Week"
 *      (best effort — if Clearstream is down, check-in still succeeds).
 *
 * SETUP: Project Settings (gear) > Script Properties > add
 * CLEARSTREAM_API_KEY. Never put the key in this file.
 */

// ---------- CONFIG ----------
// This project is standalone (not attached to the spreadsheet), so it opens
// the sheet by ID. The ID is the long string in the spreadsheet's URL.
const SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID_HERE';

const ATTENDED_LIST_NAME = 'Attended This Week';
const ROSTER_LIST_NAME = 'General Servants List';
const IM_NEW_URL = 'https://example.com/your-registration-form';
const CS_BASE = 'https://api.getclearstream.com/v1';
// ----------------------------

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setTitle('Servants Meeting Check-In');
}

function getImNewUrl() {
  return IM_NEW_URL;
}

/** Returns { status, message }. status: success | duplicate | not_found | name_mismatch | error */
function checkIn(phone, lastName) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (e) {
    return { status: 'error', message: 'Server is busy. Please try again in a moment.' };
  }

  try {
    const normalized = normalizePhone_(phone);
    if (!normalized) {
      return { status: 'error', message: 'That phone number doesn\'t look right. Please enter 10 digits.' };
    }

    let servant = findServantInSheet_(normalized);

    // Not in the sheet? They may have registered through the Clearstream form,
    // which never touches this spreadsheet. Check there and self-heal the roster.
    if (!servant) {
      servant = findServantInClearstream_(normalized);
      if (servant) appendToRoster_(servant, normalized);
    }

    if (!servant) {
      return {
        status: 'not_found',
        message: 'We couldn\'t find that number. If this is your first time, tap "I\'m new" below to register instead.'
      };
    }

    const entered = String(lastName || '').trim().toLowerCase();
    const onFile = String(servant.last || '').trim().toLowerCase();
    if (onFile && entered !== onFile) {
      return {
        status: 'name_mismatch',
        message: 'That last name doesn\'t match the number you entered. Please check the spelling.'
      };
    }

    if (hasCheckedInToday_(normalized)) {
      return { status: 'duplicate', message: 'You\'re already checked in today, ' + servant.first + '.' };
    }

    logAttendance_(servant, normalized);
    syncToClearstream_(normalized); // best effort, never blocks the check-in

    return { status: 'success', message: 'Checked in. Thanks, ' + servant.first + '!' };

  } catch (err) {
    console.error(err);
    return { status: 'error', message: 'Something went wrong on our end. Please tell a leader.' };
  } finally {
    lock.releaseLock();
  }
}

// ---------- sheet access ----------
// Tabs are found by their header row, not by name, so renaming a tab or
// reordering columns won't break anything.

function book_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function tz_() {
  return book_().getSpreadsheetTimeZone();
}

function findTabByHeaders_(requiredHeaders) {
  const sheets = book_().getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var lastCol = sheets[s].getLastColumn();
    if (lastCol < 1) continue;
    var headers = sheets[s].getRange(1, 1, 1, lastCol).getValues()[0]
      .map(function (h) { return String(h).trim().toLowerCase(); });

    var hasAll = requiredHeaders.every(function (r) { return headers.indexOf(r) !== -1; });
    if (hasAll) return { sheet: sheets[s], headers: headers };
  }
  throw new Error('No tab found with columns: ' + requiredHeaders.join(', '));
}

function rosterTab_() {
  return findTabByHeaders_(['first name', 'last name', 'phone']);
}

function attendanceTab_() {
  return findTabByHeaders_(['date', 'time', 'phone']);
}

function col_(headers, name) {
  return headers.indexOf(name);
}

function findServantInSheet_(normalized) {
  const t = rosterTab_();
  const rows = t.sheet.getDataRange().getValues();
  const firstCol = col_(t.headers, 'first name');
  const lastCol = col_(t.headers, 'last name');
  const phoneCol = col_(t.headers, 'phone');

  for (var i = 1; i < rows.length; i++) {
    if (normalizePhone_(rows[i][phoneCol]) === normalized) {
      return {
        first: String(rows[i][firstCol]).trim(),
        last: String(rows[i][lastCol]).trim()
      };
    }
  }
  return null;
}

function appendToRoster_(servant, normalized) {
  try {
    const t = rosterTab_();
    const row = new Array(t.headers.length).fill('');
    row[col_(t.headers, 'first name')] = servant.first;
    row[col_(t.headers, 'last name')] = servant.last;
    row[col_(t.headers, 'phone')] = formatPhoneForSheet_(normalized);
    t.sheet.appendRow(row);
  } catch (e) {
    console.error('Could not append to roster: ' + e.message);
  }
}

function hasCheckedInToday_(normalized) {
  const t = attendanceTab_();
  const rows = t.sheet.getDataRange().getValues();
  const phoneCol = col_(t.headers, 'phone');
  const dateCol = col_(t.headers, 'date');
  const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');

  for (var i = 1; i < rows.length; i++) {
    if (normalizePhone_(rows[i][phoneCol]) !== normalized) continue;
    if (dateKey_(rows[i][dateCol]) === today) return true;
  }
  return false;
}

function logAttendance_(servant, normalized) {
  const t = attendanceTab_();
  const now = new Date();
  const row = new Array(t.headers.length).fill('');

  // Matches the existing rows: Date | Time | Servant ID | Name | Phone | Grade
  row[col_(t.headers, 'date')] = Utilities.formatDate(now, tz_(), 'yyyy-MM-dd');
  row[col_(t.headers, 'time')] = Utilities.formatDate(now, tz_(), 'h:mm a');
  row[col_(t.headers, 'phone')] = normalized.replace('+1', ''); // existing rows are bare 10 digits

  const nameCol = col_(t.headers, 'name');
  if (nameCol !== -1) row[nameCol] = (servant.first + ' ' + servant.last).trim();

  t.sheet.appendRow(row);
}

/** '2026-07-30' whether the cell holds a real date or a text date. */
function dateKey_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, tz_(), 'yyyy-MM-dd');
  const str = String(value).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str; // already correct, don't reparse (avoids a timezone shift)
  const d = new Date(str);
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, tz_(), 'yyyy-MM-dd');
}

// ---------- Clearstream ----------

function csFetch_(method, path, payload) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('CLEARSTREAM_API_KEY');
  if (!apiKey) throw new Error('Missing CLEARSTREAM_API_KEY in Script Properties.');

  const options = { method: method, headers: { 'X-Api-Key': apiKey }, muteHttpExceptions: true };
  if (payload) options.payload = payload;

  const resp = UrlFetchApp.fetch(CS_BASE + path, options);
  const code = resp.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('Clearstream ' + code + ' on ' + method + ' ' + path + ': ' + resp.getContentText());
  }
  const body = resp.getContentText();
  return body ? JSON.parse(body) : {};
}

function findServantInClearstream_(normalized) {
  try {
    const sub = csFetch_('get', '/subscribers/' + encodeURIComponent(normalized)).data;
    if (!sub || sub.status !== 'ACTIVE') return null;

    const onRoster = (sub.lists || []).some(function (l) { return l.name === ROSTER_LIST_NAME; });
    if (!onRoster) return null;

    return { first: sub.first || '', last: sub.last || '' };
  } catch (e) {
    return null; // a 404 just means they aren't a subscriber
  }
}

/**
 * Adds the person to "Attended This Week", clearing the list first if this is
 * the first check-in of a new date. Never throws — a Clearstream outage must
 * not stop someone from checking in.
 */
function syncToClearstream_(normalized) {
  try {
    const props = PropertiesService.getScriptProperties();
    const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
    const lastMeeting = props.getProperty('LAST_MEETING_DATE');

    let listId;
    if (lastMeeting !== today) {
      listId = resetAttendedList_();
      props.setProperty('LAST_MEETING_DATE', today);
    } else {
      listId = findOrCreateList_(ATTENDED_LIST_NAME);
    }

    csFetch_('post', '/lists/' + listId + '/subscribers', { mobile_number: normalized });
  } catch (e) {
    console.error('Clearstream sync failed for ' + normalized + ': ' + e.message);
    // Deliberately swallowed. The Attendance tab is the source of truth, and
    // sendReminders rebuilds the no-show list from it, not from this list.
  }
}

/** Delete + recreate empties the list in 2 API calls instead of one per member. */
function resetAttendedList_() {
  const existing = csFetch_('get', '/lists?filter[name]=' + encodeURIComponent(ATTENDED_LIST_NAME));
  const exact = (existing.data || []).filter(function (l) { return l.name === ATTENDED_LIST_NAME; });
  if (exact.length) csFetch_('delete', '/lists/' + exact[0].id);
  return csFetch_('post', '/lists', { name: ATTENDED_LIST_NAME }).data.id;
}

function findOrCreateList_(name) {
  const data = csFetch_('get', '/lists?filter[name]=' + encodeURIComponent(name));
  const exact = (data.data || []).filter(function (l) { return l.name === name; });
  if (exact.length) return exact[0].id;
  return csFetch_('post', '/lists', { name: name }).data.id;
}

// ---------- phone ----------

/** Everything becomes +1XXXXXXXXXX so '(555) 123-4567' and '5551234567' match. */
function normalizePhone_(number) {
  if (number === null || number === undefined) return '';
  const digits = String(number).replace(/\D/g, '');
  if (digits.length === 10) return '+1' + digits;
  if (digits.length === 11 && digits.charAt(0) === '1') return '+' + digits;
  return '';
}

/** '(555) 123-4567' to match how the roster tab is already written. */
function formatPhoneForSheet_(normalized) {
  const d = normalized.replace('+1', '');
  return '(' + d.slice(0, 3) + ') ' + d.slice(3, 6) + '-' + d.slice(6);
}
