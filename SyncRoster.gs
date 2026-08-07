/**
 * Keeps the "Servants" tab mirroring the Clearstream "General Servants List".
 *
 * ADD THIS AS A NEW FILE. Don't paste it over Code.gs or SendReminders.gs.
 *
 * Clearstream is the source of truth. Each run rebuilds the tab from scratch,
 * which is how people who were removed or who opted out actually disappear
 * instead of lingering. Your Servant ID and Grade columns are preserved by
 * matching on phone number, since Clearstream doesn't know about those.
 *
 * Reuses csFetch_, normalizePhone_, formatPhoneForSheet_, rosterTab_ and col_
 * from Code.gs, plus findRosterListId_ and getListSubscribers_ from
 * SendReminders.gs. Don't copy those in again — redeclaring across files
 * throws "Identifier has already been declared".
 */

// ---------- CONFIG ----------
// true = log what would change, touch nothing. Run it this way first.
const ROSTER_SYNC_DRY_RUN = true;

// Refuses to rebuild if Clearstream returns fewer than this many people. Stops
// a bad API response or a half-empty list from wiping your roster tab.
const ROSTER_SYNC_MIN_COUNT = 50;
// ----------------------------

function syncRoster() {
  const listId = findRosterListId_();
  const subscribers = getListSubscribers_(listId);

  const t = rosterTab_();
  const sheet = t.sheet;
  const headers = t.headers;

  const firstCol = col_(headers, 'first name');
  const lastCol = col_(headers, 'last name');
  const phoneCol = col_(headers, 'phone');
  const idCol = col_(headers, 'servant id');
  const gradeCol = col_(headers, 'grade');

  // Keep whatever is only in the sheet (Servant ID, Grade), keyed by phone.
  const existing = sheet.getDataRange().getValues();
  const extras = {};
  for (var i = 1; i < existing.length; i++) {
    var key = normalizePhone_(existing[i][phoneCol]);
    if (!key) continue;
    extras[key] = {
      id: idCol !== -1 ? existing[i][idCol] : '',
      grade: gradeCol !== -1 ? existing[i][gradeCol] : ''
    };
  }

  // Only keep people with a usable phone number.
  const incoming = subscribers.filter(function (s) { return normalizePhone_(s.mobile_number); });

  Logger.log('Clearstream returned ' + subscribers.length + ' people ('
    + incoming.length + ' with usable numbers). Sheet currently has ' + (existing.length - 1) + ' rows.');

  if (incoming.length < ROSTER_SYNC_MIN_COUNT) {
    Logger.log('STOPPED: only ' + incoming.length + ' people came back, below the minimum of '
      + ROSTER_SYNC_MIN_COUNT + '. That usually means the API call failed rather than that the list '
      + 'shrank. Nothing was changed.');
    return;
  }

  // Report what's changing before doing it.
  const incomingKeys = {};
  incoming.forEach(function (s) { incomingKeys[normalizePhone_(s.mobile_number)] = true; });

  let addedCount = 0;
  incoming.forEach(function (s) {
    if (!extras[normalizePhone_(s.mobile_number)]) {
      addedCount++;
      Logger.log('  NEW: ' + s.first + ' ' + s.last + ' ' + s.mobile_number);
    }
  });

  let droppedCount = 0;
  Object.keys(extras).forEach(function (key) {
    if (!incomingKeys[key]) {
      droppedCount++;
      Logger.log('  REMOVING: ' + key + ' (no longer on the Clearstream list)');
    }
  });

  Logger.log('Summary: ' + addedCount + ' to add, ' + droppedCount + ' to remove, '
    + incoming.length + ' rows after sync.');

  if (ROSTER_SYNC_DRY_RUN) {
    Logger.log('ROSTER_SYNC_DRY_RUN is on. The sheet was not touched.');
    return;
  }

  // Sort by first then last name, matching how the tab is already ordered.
  incoming.sort(function (a, b) {
    var af = String(a.first || '').toLowerCase();
    var bf = String(b.first || '').toLowerCase();
    if (af !== bf) return af < bf ? -1 : 1;
    var al = String(a.last || '').toLowerCase();
    var bl = String(b.last || '').toLowerCase();
    return al < bl ? -1 : (al > bl ? 1 : 0);
  });

  const rows = incoming.map(function (s) {
    const key = normalizePhone_(s.mobile_number);
    const extra = extras[key] || { id: '', grade: '' };
    const row = new Array(headers.length).fill('');

    row[firstCol] = s.first || '';
    row[lastCol] = s.last || '';
    row[phoneCol] = formatPhoneForSheet_(key);
    if (idCol !== -1) row[idCol] = extra.id;
    if (gradeCol !== -1) row[gradeCol] = extra.grade;

    return row;
  });

  // Clear old rows, then write the new set in one go.
  const oldRowCount = sheet.getLastRow() - 1;
  if (oldRowCount > 0) {
    sheet.getRange(2, 1, oldRowCount, headers.length).clearContent();
  }

  // Force the phone column to plain text so "(714) 507-6661" isn't reinterpreted.
  sheet.getRange(2, phoneCol + 1, rows.length, 1).setNumberFormat('@');
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);

  Logger.log('DONE. Servants tab rebuilt with ' + rows.length + ' people.');
}
