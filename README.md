# Attendance Automation (Google Apps Script + Clearstream)

A Google Apps Script system for running phone-number-based attendance check-in at recurring meetings, backed by a Google Sheet and synced with [Clearstream](https://www.getclearstream.com/) (an SMS/texting platform popular with churches and community groups).

Someone checks in on their phone with their number and last name. The script logs it to a spreadsheet (the source of truth) and best-effort mirrors it into a Clearstream list, so anyone browsing the check-ins in Clearstream and anyone reading the sheet stay in sync. If Clearstream is down, check-in still succeeds — attendance never depends on a third-party API being up.

## What's included

| File | Purpose |
|---|---|
| `Code.gs` | Web app entry point + the `checkIn()` flow: look up the person, validate their name, log attendance, and best-effort sync to Clearstream. |
| `Index.html` | The check-in form served to whoever opens the web app link (phone). |
| `SendReminders.gs` | Builds a "no-shows from the last meeting" list in Clearstream so you can message people who missed it. Never sends anything itself in its default mode — it just fills a list you review and send from inside Clearstream. |
| `SyncRoster.gs` | Rebuilds the roster tab from Clearstream's list, so people who unsubscribe or get removed in Clearstream disappear from the sheet too — while preserving any sheet-only columns (like an internal ID or grade) by matching on phone number. |

## How it fits together

- **Google Sheet** is the source of truth for attendance history. It needs two tabs, matched by header row (not by tab name/position, so you can rename or reorder tabs freely):
  - A **roster** tab with columns: `First Name`, `Last Name`, `Phone` (optionally `Servant ID`, `Grade` — anything sheet-only that `SyncRoster.gs` should preserve).
  - An **attendance** tab with columns: `Date`, `Time`, `Phone` (optionally `Name`).
- **Clearstream** holds two lists this script manages automatically (`Attended This Week`, `Missed This Week`) plus one list you maintain yourself (the general roster list).
- If someone checks in but isn't on the roster tab yet — e.g. they signed up through a Clearstream form directly — the script looks them up in Clearstream and self-heals the roster tab.

## Setup

1. **Create the Google Sheet** with a roster tab and an attendance tab as described above.
2. **Create a standalone Apps Script project** (script.google.com → New project) — not one bound to the sheet, since `Code.gs` opens the sheet by ID.
3. Paste in `Code.gs`, `Index.html`, `SendReminders.gs`, `SyncRoster.gs` as separate files in that project.
4. In `Code.gs`, set:
   - `SPREADSHEET_ID` — the ID from your sheet's URL.
   - `IM_NEW_URL` — wherever new people should register (e.g. a Clearstream signup form link).
5. Set your Clearstream API key as a **Script Property**, not in the code: Project Settings (gear icon) → Script Properties → add `CLEARSTREAM_API_KEY`.
6. Deploy the project as a **Web App** (Deploy → New deployment → Web app), accessible to whoever needs to check in, and share that URL.

## Safety defaults worth knowing about

Both `SendReminders.gs` and `SyncRoster.gs` default to dry-run modes that log what *would* happen without changing anything:

- `DRY_RUN` / `ROSTER_SYNC_DRY_RUN` — flip to `false` once you've reviewed the logs and are ready to actually apply changes.
- `TEST_LIMIT` in `SendReminders.gs` — caps a live run to the first N people, for testing before a full send.
- `GRACE_DAYS` — new roster members aren't flagged as no-shows for their first N days, so someone's first week doesn't look like an absence.
- `MAX_NOSHOWS_SAFETY` / `ROSTER_SYNC_MIN_COUNT` — guard rails that abort a run if the numbers look implausible (e.g. almost everyone reads as absent, or Clearstream returns a suspiciously small list), which usually means an API call failed rather than that attendance actually cratered. Tune these to your actual roster size.

Run everything in dry-run mode first and check the Apps Script execution log before flipping any of these off.

## Notes

- All `.gs` files in an Apps Script project share one scope — functions like `csFetch_`, `normalizePhone_`, and `col_` are defined once in `Code.gs` and reused by the other files. Don't redeclare them.
- Phone numbers are normalized to `+1XXXXXXXXXX` internally for matching, and written back to the sheet as `(XXX) XXX-XXXX`.
- No API keys or credentials are stored in this code — the Clearstream key is read from Script Properties at runtime.
