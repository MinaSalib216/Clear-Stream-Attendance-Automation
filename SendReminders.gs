/**
 * "Send reminders" — builds the no-show list for the most recent meeting.
 *
 * THIS SCRIPT DOES NOT TEXT ANYONE. In SYNC_LIST mode its only job is to fill
 * a Clearstream list called "Missed This Week". You then open Clearstream,
 * pick that list, write your message with the name variables, and send.
 *
 * IMPORTANT: Apps Script treats every .gs file in a project as ONE shared
 * scope. This file reuses csFetch_, normalizePhone_, dateKey_, attendanceTab_,
 * col_, tz_ and ROSTER_LIST_NAME from Code.gs. Don't paste those in again here
 * — redeclaring across two files throws "Identifier has already been declared".
 *
 * THE SETTINGS YOU'LL TOUCH:
 *   DRY_RUN     true  = log only, change nothing. false = actually build the list.
 *   TEST_LIMIT  5     = only add the first 5 people, for a quick safe test.
 *                 0   = no limit, the real thing.
 */

// ---------- CONFIG ----------
const DRY_RUN = true;
const TEST_LIMIT = 5;

const MODE = 'SYNC_LIST';
const NOSHOW_LIST_NAME = 'Missed This Week';

// People who register through the Clearstream form have no attendance row for
// the week they first show up. Without this they'd get "we missed you" on
// their very first week. Skips anyone who joined the roster within N days.
const GRACE_DAYS = 10;

// Stops the run if almost the whole roster looks absent, which usually means
// the attendance data is wrong rather than that nobody came.
// NOTE: set this comfortably above your real roster size so it doesn't fire
// during normal use — drop it closer to your actual roster size to re-enable
// it as a meaningful safety net.
const MAX_NOSHOWS_SAFETY = 400;

// true  = add everyone to the list in one request (fast, a few seconds).
// false = add them one at a time (slow, minutes, but immediate and simpler).
// Only switch this off if the batch route stops working.
const USE_BATCH = true;
// ----------------------------

function sendReminders() {
  const rosterListId = findRosterListId_();
  const roster = getListSubscribers_(rosterListId);

  const meeting = getLatestMeetingAttendance_();
  Logger.log('Most recent meeting date in the sheet: ' + meeting.dateKey);

  const cutoff = new Date(Date.now() - GRACE_DAYS * 24 * 60 * 60 * 1000);

  const noShows = roster.filter(function (p) {
    if (p.status !== 'ACTIVE') return false; // opted-out can't be listed or texted
    if (p.joinedAt && p.joinedAt > cutoff) {
      Logger.log('Grace period, skipping new member: ' + p.first + ' ' + p.last);
      return false;
    }
    return !meeting.phones.has(normalizePhone_(p.mobile_number));
  });

  Logger.log('Roster ' + roster.length + ' | attended ' + meeting.phones.size + ' | no-shows ' + noShows.length);
  noShows.forEach(function (p) { Logger.log('  ' + p.first + ' ' + p.last + ' ' + p.mobile_number); });

  if (DRY_RUN) {
    Logger.log('DRY_RUN is on. Nothing was changed or sent.');
    return;
  }

  // The safety check only applies to full runs. If TEST_LIMIT is set you've
  // already capped the scope deliberately, so it would just get in the way.
  if (TEST_LIMIT === 0 && noShows.length > MAX_NOSHOWS_SAFETY) {
    Logger.log('STOPPED: ' + noShows.length + ' no-shows is above MAX_NOSHOWS_SAFETY (' + MAX_NOSHOWS_SAFETY
      + '). Check that the Attendance tab has this week\'s check-ins. Nothing was changed.');
    return;
  }

  const targets = TEST_LIMIT > 0 ? noShows.slice(0, TEST_LIMIT) : noShows;
  if (TEST_LIMIT > 0) {
    Logger.log('TEST_LIMIT is ' + TEST_LIMIT + '. Only the first ' + targets.length + ' will be processed.');
  }

  if (MODE === 'SYNC_LIST') {
    syncNoShowList_(targets);
  } else {
    targets.forEach(function (p) {
      sendReminderText_(p);
      Utilities.sleep(800); // the texts endpoint has tighter limits than the rest
    });
  }
}

/**
 * Finds the most recent date in the Attendance tab and returns every phone
 * that checked in on it. Auto-adapts if the meeting moves day to day, so
 * there's no meeting date to keep configured.
 */
function getLatestMeetingAttendance_() {
  const t = attendanceTab_();
  const rows = t.sheet.getDataRange().getValues();
  if (rows.length < 2) throw new Error('Attendance tab has no data rows.');

  const phoneCol = col_(t.headers, 'phone');
  const dateCol = col_(t.headers, 'date');
  const byDate = {};

  for (var i = 1; i < rows.length; i++) {
    var key = dateKey_(rows[i][dateCol]);
    if (!key) continue;
    if (!byDate[key]) byDate[key] = new Set();

    var phone = normalizePhone_(rows[i][phoneCol]);
    if (phone) byDate[key].add(phone);
  }

  const keys = Object.keys(byDate).sort();
  if (!keys.length) throw new Error('No readable dates on the Attendance tab.');

  const latest = keys[keys.length - 1];
  return { dateKey: latest, phones: byDate[latest] };
}

function findRosterListId_() {
  const data = csFetch_('get', '/lists?filter[name]=' + encodeURIComponent(ROSTER_LIST_NAME));
  if (!data.data || !data.data.length) throw new Error('No Clearstream list matching "' + ROSTER_LIST_NAME + '"');

  const exact = data.data.filter(function (l) { return l.name === ROSTER_LIST_NAME; });
  const chosen = exact.length ? exact[0] : data.data[0];

  if (data.data.length > 1 && !exact.length) {
    Logger.log('Warning: matched ' + data.data.length + ' lists. Using "' + chosen.name + '".');
  }
  return chosen.id;
}

function getListSubscribers_(listId) {
  let out = [];
  let page = 1;
  while (true) {
    const data = csFetch_('get', '/lists/' + listId + '/subscribers?limit=100&page=' + page);
    out = out.concat((data.data || []).map(function (s) {
      return {
        first: s.first,
        last: s.last,
        mobile_number: s.mobile_number,
        status: s.status,
        joinedAt: s.joined_at ? new Date(s.joined_at) : null
      };
    }));
    if (!data.pages || page >= data.pages) break;
    page++;
  }
  return out;
}

/** Empties the no-show list, then fills it with exactly this meeting's no-shows. */
function syncNoShowList_(noShows) {
  // Delete + recreate empties it in 2 calls instead of one per existing member.
  const found = csFetch_('get', '/lists?filter[name]=' + encodeURIComponent(NOSHOW_LIST_NAME));
  const exact = (found.data || []).filter(function (l) { return l.name === NOSHOW_LIST_NAME; });
  if (exact.length) csFetch_('delete', '/lists/' + exact[0].id);
  const listId = csFetch_('post', '/lists', { name: NOSHOW_LIST_NAME }).data.id;

  if (USE_BATCH) {
    batchAddToList_(listId, noShows);
  } else {
    oneByOneAddToList_(listId, noShows);
  }
}

/**
 * One request for up to 1000 people instead of one request each. Clearstream
 * processes it in the background, so the list fills in over the next minute or
 * two rather than instantly. Note there's no sync_lists flag here on purpose —
 * that would remove people from every other list they belong to.
 */
function batchAddToList_(listId, noShows) {
  const payload = {
    data: noShows.map(function (p) {
      return { mobile_number: p.mobile_number, lists: [listId] };
    }),
    override_optouts: false
  };

  const apiKey = PropertiesService.getScriptProperties().getProperty('CLEARSTREAM_API_KEY');
  const resp = UrlFetchApp.fetch(CS_BASE + '/subscribers/batch', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'X-Api-Key': apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = resp.getResponseCode();
  if (code < 200 || code >= 300) {
    Logger.log('Batch add failed (' + code + '): ' + resp.getContentText());
    Logger.log('Falling back to adding one at a time. This will take a few minutes.');
    oneByOneAddToList_(listId, noShows);
    return;
  }

  Logger.log('Sent ' + noShows.length + ' people to Clearstream in one batch. Clearstream processes '
    + 'these in the background, so give it a minute. Checking...');

  // Read the list back a couple of times so you can see it actually filling.
  for (var attempt = 1; attempt <= 3; attempt++) {
    Utilities.sleep(15000);
    var list = csFetch_('get', '/lists/' + listId);
    var count = list.data ? list.data.subscriber_count : 0;
    Logger.log('  after ' + (attempt * 15) + 's: ' + count + ' of ' + noShows.length + ' in the list');
    if (count >= noShows.length) break;
  }

  Logger.log('DONE. If the count above is still short, wait another minute and refresh the list in '
    + 'Clearstream. If it stays at 0, set USE_BATCH to false and run again.');
}

function oneByOneAddToList_(listId, noShows) {
  let added = 0;
  let failed = 0;
  noShows.forEach(function (p) {
    try {
      csFetch_('post', '/lists/' + listId + '/subscribers', { mobile_number: p.mobile_number });
      added++;
    } catch (e) {
      failed++;
      Logger.log('Could not add ' + p.first + ' ' + p.last + ' (' + p.mobile_number + '): ' + e.message);
    }
    Utilities.sleep(550); // keeps us under 120 requests/60s
  });

  Logger.log('DONE. "' + NOSHOW_LIST_NAME + '" now has ' + added + ' people' +
    (failed ? ', ' + failed + ' could not be added' : '') + '.');
}

function sendReminderText_(person) {
  const firstName = person.first || 'there';
  const body = 'Hi ' + firstName + ', we missed you this week! How\'s it been lately?';
  try {
    csFetch_('post', '/texts', {
      to: person.mobile_number,
      use_default_header: 'true',
      text_body: body
    });
  } catch (e) {
    Logger.log('Failed to text ' + person.mobile_number + ': ' + e.message);
  }
}
